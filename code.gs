/**
 * HTML Quiz & Assessment Creator
 * Google Apps Script backend
 *
 * Sheets:
 * ASSESSMENTS, RESPONSES
 *
 * Admin security:
 * Set Script Property ADMIN_PIN before deployment.
 * Optional ADMIN_EMAILS: comma-separated allow-list. If set, admin must
 * also be signed in with an allowed Google account (where email is available).
 */

const APP = {
  SHEET_ASSESSMENTS: 'ASSESSMENTS',
  SHEET_RESPONSES: 'RESPONSES',
  ASSESSMENT_HEADERS: ['id','title','description','instructions','status','createdAt','updatedAt','settingsJson','questionsJson'],
  RESPONSE_HEADERS: ['responseId','assessmentId','submittedAt','respondentName','respondentClass','respondentGroup','respondentAge','respondentGender','metadataJson','answersJson','categoryScoresJson','totalScore','completionSeconds']
};

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('index');
  t.appUrl = ScriptApp.getService().getUrl() || '';
  t.assessmentId = (e && e.parameter && e.parameter.assessmentId) ? String(e.parameter.assessmentId) : '';
  return t.evaluate()
    .setTitle('Quiz & Assessment Creator')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from a Google Spreadsheet, or set SPREADSHEET_ID in Script Properties.');
  ensureSheets_(ss);
  return { ok: true, message: 'Database sheets are ready.', spreadsheetUrl: ss.getUrl() };
}

function api_(fn) {
  try {
    return { ok: true, data: fn() };
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    return { ok: false, error: safeMessage_(err) };
  }
}

function getBootstrap() {
  return api_(() => {
    const ss = db_();
    ensureSheets_(ss);
    const assessments = readAssessments_().map(a => ({
      id:a.id, title:a.title, description:a.description, status:a.status,
      createdAt:a.createdAt, updatedAt:a.updatedAt, questionCount:a.questions.length
    }));
    return { assessments, appUrl: ScriptApp.getService().getUrl() || '' };
  });
}

function adminLogin(pin) {
  return api_(() => {
    verifyAdmin_(pin);
    return { authenticated:true };
  });
}

function saveAssessment(payload, pin) {
  return api_(() => {
    verifyAdmin_(pin);
    const p = payload || {};
    const title = clean_(p.title, 180);
    if (!title) throw new Error('Assessment title is required.');
    const questions = normalizeQuestions_(p.questions || []);
    if (!questions.length) throw new Error('Add at least one question before saving.');
    const id = clean_(p.id, 80) || Utilities.getUuid().replace(/-/g,'').slice(0,12);
    const now = new Date().toISOString();
    const existing = getAssessment_(id);
    const record = {
      id, title,
      description: clean_(p.description, 1000),
      instructions: clean_(p.instructions, 2000),
      status: p.status === 'closed' ? 'closed' : (p.status === 'draft' ? 'draft' : 'published'),
      createdAt: existing ? existing.createdAt : now,
      updatedAt: now,
      settings: normalizeSettings_(p.settings || {}),
      questions
    };
    const sh = db_().getSheetByName(APP.SHEET_ASSESSMENTS);
    const values = sh.getDataRange().getValues();
    let row = -1;
    for (let i=1;i<values.length;i++) if (String(values[i][0]) === id) { row=i+1; break; }
    const out = [record.id,record.title,record.description,record.instructions,record.status,
      record.createdAt,record.updatedAt,JSON.stringify(record.settings),JSON.stringify(record.questions)];
    if (row > 0) sh.getRange(row,1,1,out.length).setValues([out]);
    else sh.appendRow(out);
    return { assessment: publicAssessment_(record), appUrl: ScriptApp.getService().getUrl() || '' };
  });
}

function deleteAssessment(id, pin) {
  return api_(() => {
    verifyAdmin_(pin);
    const sh = db_().getSheetByName(APP.SHEET_ASSESSMENTS);
    const values = sh.getDataRange().getValues();
    for (let i=1;i<values.length;i++) {
      if (String(values[i][0]) === String(id)) {
        sh.deleteRow(i+1);
        return { deleted:true };
      }
    }
    throw new Error('Assessment not found.');
  });
}

function duplicateAssessment(id, pin) {
  return api_(() => {
    verifyAdmin_(pin);
    const source = getAssessment_(id);
    if (!source) throw new Error('Assessment not found.');
    const copy = JSON.parse(JSON.stringify(source));
    copy.id = '';
    copy.title = source.title + ' (Copy)';
    copy.status = 'draft';
    const result = saveAssessmentInternal_(copy);
    return { assessment: publicAssessment_(result), appUrl: ScriptApp.getService().getUrl() || '' };
  });
}

function getAssessmentForRespondent(id) {
  return api_(() => {
    const a = getAssessment_(id);
    if (!a) throw new Error('This assessment link is invalid or the assessment no longer exists.');
    if (a.status !== 'published') throw new Error('This assessment is not currently accepting responses.');
    return {
      id:a.id, title:a.title, description:a.description, instructions:a.instructions,
      settings:a.settings,
      questions:a.questions.map(q => ({
        id:q.id, type:q.type, text:q.text, required:q.required,
        options:q.options, min:q.min, max:q.max, minLabel:q.minLabel, maxLabel:q.maxLabel,
        category:q.category, allowOther:q.allowOther, rows:q.rows
      }))
    };
  });
}

function submitResponse(payload) {
  return api_(() => {
    const p = payload || {};
    const id = clean_(p.assessmentId, 80);
    const a = getAssessment_(id);
    if (!a || a.status !== 'published') throw new Error('This assessment is not available.');
    const answers = p.answers || {};
    const missing = [];
    a.questions.forEach(q => {
      if (q.required && isBlank_(answers[q.id])) missing.push(q.text);
    });
    if (missing.length) throw new Error('Please answer all required questions.');
    const metadata = p.metadata || {};
    if (a.settings.requireName && !clean_(metadata.name,120)) throw new Error('Please enter your name.');
    if (a.settings.requireClass && !clean_(metadata.className,80)) throw new Error('Please enter your class/group.');
    if (a.settings.accessMode === 'student_id' && !clean_(metadata.admissionNo,80)) throw new Error('Please enter your admission number.');
    const scores = calculateScores_(a.questions, answers);
    const responseId = Utilities.getUuid();
    const submittedAt = new Date().toISOString();
    const row = [
      responseId, id, submittedAt,
      clean_(metadata.name,120), clean_(metadata.className,80),
      clean_(metadata.group,80), clean_(metadata.age,20),
      clean_(metadata.gender,40), JSON.stringify(metadata),
      JSON.stringify(answers), JSON.stringify(scores.categories),
      scores.total, Math.max(0, Number(p.completionSeconds) || 0)
    ];
    const sh = db_().getSheetByName(APP.SHEET_RESPONSES);
    sh.appendRow(row);
    return { responseId, submittedAt, totalScore:scores.total, message:a.settings.thankYouMessage || 'Your response has been submitted successfully.' };
  });
}

function getReport(assessmentId, filters, pin) {
  return api_(() => {
    verifyAdmin_(pin);
    const a = getAssessment_(assessmentId);
    if (!a) throw new Error('Assessment not found.');
    const f = filters || {};
    const responses = readResponses_().filter(r => {
      if (r.assessmentId !== assessmentId) return false;
      if (f.className && r.metadata.className !== f.className) return false;
      if (f.gender && r.metadata.gender !== f.gender) return false;
      if (f.from && r.submittedAt.slice(0,10) < f.from) return false;
      if (f.to && r.submittedAt.slice(0,10) > f.to) return false;
      return true;
    });
    const categories = {};
    a.questions.forEach(q => { if (q.category) categories[q.category] = categories[q.category] || {sum:0,count:0}; });
    responses.forEach(r => Object.keys(r.categoryScores).forEach(k => {
      categories[k] = categories[k] || {sum:0,count:0};
      categories[k].sum += Number(r.categoryScores[k]) || 0;
      categories[k].count++;
    }));
    const categoryAverages = Object.keys(categories).sort().map(k => ({
      category:k, average: categories[k].count ? round_(categories[k].sum/categories[k].count,2) : 0,
      total:round_(categories[k].sum,2)
    }));
    const byDate = {};
    const genderCounts = {};
    const classCounts = {};
    responses.forEach(r => {
      const day = r.submittedAt.slice(0,10);
      byDate[day] = (byDate[day] || 0) + 1;
      const g = r.metadata.gender || 'Not specified';
      genderCounts[g] = (genderCounts[g] || 0) + 1;
      const c = r.metadata.className || 'Not specified';
      classCounts[c] = (classCounts[c] || 0) + 1;
    });
    const avgTotal = responses.length ? round_(responses.reduce((s,r)=>s+(Number(r.totalScore)||0),0)/responses.length,2) : 0;
    const top = categoryAverages.slice().sort((x,y)=>y.average-x.average)[0];
    const questionBreakdown = a.questions.map(q => {
      const counts = {};
      responses.forEach(r => {
        const v = r.answers[q.id];
        const vals = Array.isArray(v) ? v : [v];
        vals.forEach(x => { if (x !== undefined && x !== null && x !== '') counts[String(x)] = (counts[String(x)]||0)+1; });
      });
      return { id:q.id, text:q.text, type:q.type, counts };
    });
    return {
      assessment:publicAssessment_(a),
      summary:{totalResponses:responses.length, averageScore:avgTotal, topCategory:top ? top.category : '—'},
      categoryAverages, byDate:Object.keys(byDate).sort().map(date=>({date,count:byDate[date]})),
      genderCounts, classCounts, questionBreakdown,
      respondents:responses.map(r=>({
        responseId:r.responseId, submittedAt:r.submittedAt, name:r.metadata.name || 'Anonymous',
        className:r.metadata.className || '', group:r.metadata.group || '',
        age:r.metadata.age || '', gender:r.metadata.gender || '',
        totalScore:r.totalScore, categoryScores:r.categoryScores
      }))
    };
  });
}

function getIndividualReport(responseId, pin) {
  return api_(() => {
    verifyAdmin_(pin);
    const r = readResponses_().find(x => x.responseId === responseId);
    if (!r) throw new Error('Response not found.');
    const a = getAssessment_(r.assessmentId);
    if (!a) throw new Error('Assessment no longer exists.');
    return {
      assessment:publicAssessment_(a),
      respondent:{name:r.metadata.name || 'Anonymous',className:r.metadata.className || '',group:r.metadata.group || '',age:r.metadata.age || '',gender:r.metadata.gender || '',submittedAt:r.submittedAt,totalScore:r.totalScore},
      answers:a.questions.map(q=>({question:q.text,type:q.type,category:q.category,answer:r.answers[q.id] ?? ''})),
      categoryScores:r.categoryScores
    };
  });
}

function saveAssessmentInternal_(record) {
  const id = Utilities.getUuid().replace(/-/g,'').slice(0,12);
  const now = new Date().toISOString();
  record.id=id; record.createdAt=now; record.updatedAt=now;
  const sh=db_().getSheetByName(APP.SHEET_ASSESSMENTS);
  sh.appendRow([id,record.title,record.description,record.instructions,record.status,now,now,
    JSON.stringify(record.settings),JSON.stringify(record.questions)]);
  return record;
}

function db_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Database not configured. Run setup() from a spreadsheet-bound Apps Script project.');
  ensureSheets_(ss);
  return ss;
}

function ensureSheets_(ss) {
  let sh = ss.getSheetByName(APP.SHEET_ASSESSMENTS);
  if (!sh) sh = ss.insertSheet(APP.SHEET_ASSESSMENTS);
  if (sh.getLastRow() === 0) sh.appendRow(APP.ASSESSMENT_HEADERS);
  else if (sh.getRange(1,1,1,APP.ASSESSMENT_HEADERS.length).getValues()[0][0] !== 'id') sh.insertRowBefore(1).getRange(1,1,1,APP.ASSESSMENT_HEADERS.length).setValues([APP.ASSESSMENT_HEADERS]);
  let rh = ss.getSheetByName(APP.SHEET_RESPONSES);
  if (!rh) rh = ss.insertSheet(APP.SHEET_RESPONSES);
  if (rh.getLastRow() === 0) rh.appendRow(APP.RESPONSE_HEADERS);
  else if (rh.getRange(1,1,1,APP.RESPONSE_HEADERS.length).getValues()[0][0] !== 'responseId') rh.insertRowBefore(1).getRange(1,1,1,APP.RESPONSE_HEADERS.length).setValues([APP.RESPONSE_HEADERS]);
}

function verifyAdmin_(pin) {
  const expected = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!expected) throw new Error('Admin PIN is not configured. Add ADMIN_PIN in Script Properties.');
  if (String(pin || '') !== expected) throw new Error('Invalid admin PIN.');
  const allowed = PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS');
  if (allowed) {
    const email = Session.getActiveUser().getEmail();
    const list = allowed.split(',').map(x=>x.trim().toLowerCase()).filter(Boolean);
    if (!email || list.indexOf(email.toLowerCase()) < 0) throw new Error('This Google account is not authorized as an administrator.');
  }
}

function getAssessment_(id) {
  const sh=db_().getSheetByName(APP.SHEET_ASSESSMENTS);
  const v=sh.getDataRange().getValues();
  for(let i=1;i<v.length;i++) if(String(v[i][0])===String(id)) {
    let settings={}, questions=[];
    try{settings=JSON.parse(v[i][7]||'{}')}catch(e){}
    try{questions=JSON.parse(v[i][8]||'[]')}catch(e){}
    return {id:String(v[i][0]),title:String(v[i][1]),description:String(v[i][2]||''),instructions:String(v[i][3]||''),
      status:String(v[i][4]||'draft'),createdAt:String(v[i][5]||''),updatedAt:String(v[i][6]||''),
      settings:normalizeSettings_(settings),questions:normalizeQuestions_(questions)};
  }
  return null;
}

function readAssessments_() {
  const sh=db_().getSheetByName(APP.SHEET_ASSESSMENTS);
  return sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>{
    let settings={},questions=[];
    try{settings=JSON.parse(r[7]||'{}')}catch(e){}
    try{questions=JSON.parse(r[8]||'[]')}catch(e){}
    return {id:String(r[0]),title:String(r[1]),description:String(r[2]||''),status:String(r[4]||'draft'),
      createdAt:String(r[5]||''),updatedAt:String(r[6]||''),settings:normalizeSettings_(settings),questions:normalizeQuestions_(questions)};
  });
}

function readResponses_() {
  const sh=db_().getSheetByName(APP.SHEET_RESPONSES);
  return sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>{
    const parse=x=>{try{return JSON.parse(x||'{}')}catch(e){return {}}};
    return {responseId:String(r[0]),assessmentId:String(r[1]),submittedAt:String(r[2]),
      metadata:parse(r[8]),answers:parse(r[9]),categoryScores:parse(r[10]),totalScore:Number(r[11])||0};
  });
}

function normalizeSettings_(s) {
  s=s||{};
  return {
    requireName:!!s.requireName, requireClass:!!s.requireClass,
    collectAge:s.collectAge!==false, collectGender:s.collectGender!==false,
    allowAnonymous:s.allowAnonymous!==false,
    thankYouMessage:clean_(s.thankYouMessage,500)||'Your response has been submitted successfully.',
    allowMultiple:!!s.allowMultiple, accessMode:s.accessMode==='student_id'?'student_id':'public'
  };
}

function normalizeQuestions_(list) {
  if (!Array.isArray(list)) return [];
  return list.slice(0,200).map((q,i)=>{
    q=q||{};
    const types=['yesno','rating','short','choice','multi'];
    const type=types.includes(q.type)?q.type:'short';
    const options=Array.isArray(q.options)?q.options.slice(0,30).map((o,j)=>({
      label:clean_(typeof o==='string'?o:o.label,180),
      value:clean_(typeof o==='string'?o:(o.value||o.label),180),
      score:Number(typeof o==='string'?j:(o.score ?? j))||0
    })).filter(o=>o.label):[];
    return {
      id:clean_(q.id,80)||('q'+(i+1)+'_'+Utilities.getUuid().slice(0,5)),
      type, text:clean_(q.text,1500), required:q.required!==false,
      category:clean_(q.category,60), weight:Math.max(0,Number(q.weight)||1),
      options, min:Number.isFinite(Number(q.min))?Number(q.min):1,
      max:Number.isFinite(Number(q.max))?Number(q.max):5,
      minLabel:clean_(q.minLabel,80), maxLabel:clean_(q.maxLabel,80),
      allowOther:!!q.allowOther, rows:Math.max(2,Math.min(8,Number(q.rows)||3))
    };
  }).filter(q=>q.text);
}

function calculateScores_(questions, answers) {
  const categories={};
  let total=0;
  questions.forEach(q=>{
    if (!q.category) return;
    let score=0, value=answers[q.id];
    if (q.type==='rating' && value!=='' && value!==undefined) score=Number(value)||0;
    else if (q.type==='yesno') score=(String(value).toLowerCase()==='yes')?1:0;
    else if (q.type==='choice') {
      const o=q.options.find(x=>x.value===String(value));
      if(o) score=Number(o.score)||0;
    } else if(q.type==='multi' && Array.isArray(value)) {
      value.forEach(v=>{const o=q.options.find(x=>x.value===String(v));if(o)score+=Number(o.score)||0;});
    }
    score *= Number(q.weight||1);
    categories[q.category]=(categories[q.category]||0)+score;
    total+=score;
  });
  Object.keys(categories).forEach(k=>categories[k]=round_(categories[k],2));
  return {categories,total:round_(total,2)};
}

function publicAssessment_(a) {
  return {id:a.id,title:a.title,description:a.description,instructions:a.instructions,status:a.status,
    createdAt:a.createdAt,updatedAt:a.updatedAt,settings:a.settings,questions:a.questions};
}
function clean_(v,max) { return String(v==null?'':v).trim().replace(/\u0000/g,'').slice(0,max||500); }
function isBlank_(v) { return v===undefined || v===null || v==='' || (Array.isArray(v)&&!v.length); }
function round_(n,d) { const p=Math.pow(10,d||0); return Math.round((Number(n)||0)*p)/p; }
function safeMessage_(e) { return (e && e.message) ? String(e.message).slice(0,500) : 'An unexpected error occurred. Please try again.'; }


function getAssessmentForAdmin(id, pin) {
  return api_(() => {
    verifyAdmin_(pin);
    const a = getAssessment_(id);
    if (!a) throw new Error('Assessment not found.');
    return publicAssessment_(a);
  });
}
