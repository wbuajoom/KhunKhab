// Exams.gs — ระบบข้อสอบปรนัย (แกนกลาง E0): สร้างข้อสอบ ตั้งเฉลย เขียนคำถาม มอบหมายให้ห้อง บันทึกคำตอบ คำนวณคะแนน ตรวจใหม่ วิเคราะห์ข้อสอบ
//
// ใช้ร่วมกับช่องทางกระดาษ (OMR) และสอบออนไลน์ในรุ่นถัดไป — คำตอบทุกช่องทางเก็บเป็น "คำตอบดิบ" แล้วคำนวณคะแนนจากเฉลยฝั่งเซิร์ฟเวอร์
//
// ต้องมีไฟล์เหล่านี้อยู่ใน Apps Script แล้ว: Code.gs, Grades.gs, Worksheets.gs (ใช้ฟังก์ชันช่วย ws_* และ migrateWorksheetSchema ต้องรันมาก่อน)
//
// วิธีติดตั้ง:
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Exams วางโค้ดนี้ทั้งไฟล์
//  2. Code.gs (doPost) เพิ่มบรรทัดนี้ ต่อจากบรรทัด Worksheets:
//       if (EX_ACTIONS.indexOf(action) >= 0) return respond(examsApi(action, body, user));
//  3. เลือกฟังก์ชัน migrateExamSchema แล้วกด Run หนึ่งครั้ง (รันซ้ำได้ ไม่ทำซ้ำ/ไม่ลบข้อมูล)
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// โครงข้อมูล
//  - Exams: 1 แถวต่อข้อสอบ  keyJson = { items:[{pts,cancel}], keys:[ชุดข้อสอบ][ข้อ] = [ตัวเลือกที่ถูก (เลข 0..)] }
//    คะแนนรายข้อและการยกเลิกข้อใช้ร่วมกันทุกชุด (ตามลำดับข้อ) ส่วนเฉลยแยกตามชุดข้อสอบ A-D
//    questionsJson = [{ text, options:[...] }] ตามลำดับข้อ (ไม่บังคับ — ใช้เมื่อสอบออนไลน์/พิมพ์ข้อสอบ) เฉลยดูจาก keyJson ชุด A
//  - ExamResponses: 1 แถวต่อนักเรียนต่อข้อสอบ (บันทึกซ้ำ = ทับ และเพิ่ม attempt)
//    answers = สตริงยาวเท่าจำนวนข้อ: a b c d e = ตัวเลือกที่ 1-5, _ = ไม่ตอบ, * = ฝนหลายตัว (ไม่ใช้ตัวเลขเพื่อกันชีตตัดเลข 0 หน้า)
//  - มอบหมายให้ห้อง = สร้าง Assignment 1 แถวต่อห้อง (type=exam, examId) คะแนนเข้า Scores แบบเดียวกับใบงาน
//  - คะแนนเต็มของงาน = คะแนนรวมของข้อสอบ ; แก้เฉลย/คะแนนหลังมีคำตอบแล้ว ต้องกด "คำนวณคะแนนใหม่" (rescoreExam)

const EX_ACTIONS = ['getExamBootstrap', 'getExam', 'saveExam', 'deleteExam', 'duplicateExam', 'assignExam',
                    'getExamResults', 'saveExamResponses', 'deleteExamResponse', 'rescoreExam', 'getExamAnalysis', 'unassignExam'];

const EX_HEADERS = {
  Exams: ['examId', 'subjectId', 'title', 'instructions', 'ownerId', 'status', 'itemCount', 'choiceCount', 'labelStyle',
          'versionCount', 'keyJson', 'questionsJson', 'totalScore', 'createdAt', 'updatedAt'],
  ExamResponses: ['responseId', 'examId', 'courseSectionId', 'studentId', 'version', 'channel', 'answers', 'flags',
                  'score', 'scannedBy', 'scannedAt', 'attempt']
};
const EX_MAX_ITEMS = 100;
const EX_MIN_CHOICES = 2;
const EX_MAX_CHOICES = 5;
const EX_MAX_VERSIONS = 4;
const EX_MAX_JSON = 45000;            // ช่องชีตจุได้ ~50,000 ตัวอักษร
const EX_VERSIONS = ['A', 'B', 'C', 'D'];
const EX_LABEL_STYLES = ['thai', 'abc', 'num'];
const EX_CHANNELS = ['manual', 'omr'];   // ช่องทางที่ครูส่งมาเองได้ (online จะถูกตั้งโดยระบบสอบออนไลน์)

// ════════════════════════════════════════════════════════
// MIGRATION — รันครั้งเดียวจาก Apps Script editor (รันซ้ำได้)
// ════════════════════════════════════════════════════════
function migrateExamSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const log = [];
  ['Exams', 'ExamResponses'].forEach(n => {
    if (!ss.getSheetByName(n)) { getOrCreateSheet(ss, n, EX_HEADERS[n]); log.push('สร้างชีต ' + n); }
    else log.push(n + ': มีอยู่แล้ว');
  });

  // Assignments: เพิ่มคอลัมน์ examId ต่อท้าย (ไม่แตะข้อมูลเดิม) — ต้องมี worksheetId เป็นคอลัมน์ที่ 10 ก่อน
  const asg = getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments);
  const head = asg.getRange(1, 1, 1, asg.getLastColumn()).getValues()[0].map(String);
  if (head.indexOf('examId') < 0) {
    if (head.length !== 10 || head[9] !== 'worksheetId') {
      log.push('คำเตือน: Assignments มี ' + head.length + ' คอลัมน์ ควรรัน migrateWorksheetSchema ก่อน แล้วรันฟังก์ชันนี้อีกครั้ง');
    } else {
      if (asg.getMaxColumns() < 11) asg.insertColumnsAfter(asg.getMaxColumns(), 11 - asg.getMaxColumns());
      asg.getRange(1, 11).setValue('examId');
      log.push('Assignments: เพิ่มคอลัมน์ examId');
    }
  } else log.push('Assignments: มีคอลัมน์ examId แล้ว');

  Logger.log(log.join('\n'));
  return log;
}

// ════════════════════════════════════════════════════════
// DISPATCH
// ════════════════════════════════════════════════════════
function examsApi(action, body, user) {
  body = body || {};
  if (action === 'getExamBootstrap')   return ex_bootstrap_(body, user);
  if (action === 'getExam')            return ex_get_(body, user);
  if (action === 'saveExam')           return ex_save_(body, user);
  if (action === 'deleteExam')         return ex_delete_(body, user);
  if (action === 'duplicateExam')      return ex_duplicate_(body, user);
  if (action === 'assignExam')         return ex_assign_(body, user);
  if (action === 'unassignExam')       return ex_unassign_(body, user);
  if (action === 'getExamResults')     return ex_results_(body, user);
  if (action === 'saveExamResponses')  return ex_saveResponses_(body, user);
  if (action === 'deleteExamResponse') return ex_deleteResponse_(body, user);
  if (action === 'rescoreExam')        return ex_rescore_(body, user);
  if (action === 'getExamAnalysis')    return ex_analysis_(body, user);
  throw new Error('Unknown exams action: ' + action);
}

// ════════════════════════════════════════════════════════
// HELPERS
// ════════════════════════════════════════════════════════
function ex_lock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function ex_sheet_(ss) { return getOrCreateSheet(ss, 'Exams', EX_HEADERS.Exams); }
function ex_respSheet_(ss) { return getOrCreateSheet(ss, 'ExamResponses', EX_HEADERS.ExamResponses); }
function ex_round2_(n) { return Math.round(Number(n) * 100) / 100; }
function ex_int_(v) { const n = Number(v); return isFinite(n) ? Math.round(n) : NaN; }

// หาแถวของข้อสอบ — null ถ้าไม่เจอหรือถูกลบ
function ex_find_(sheet, examId) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;
  const h = data[0].map(String);
  const idIdx = h.indexOf('examId');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(examId)) {
      const obj = {};
      h.forEach((k, j) => { obj[k] = data[i][j] === null || data[i][j] === undefined ? '' : data[i][j]; });
      if (String(obj.status) === 'deleted') return null;
      return { row: i + 1, headers: h, obj: obj };
    }
  }
  return null;
}

// แปลงแถวชีตเป็นข้อสอบพร้อมใช้ (ตัวเลข/อาร์เรย์ครบ ไม่มีค่าว่างแปลก ๆ)
function ex_parse_(obj) {
  let kj = {}, qs = [];
  try { kj = JSON.parse(obj.keyJson || '{}') || {}; } catch (e) { kj = {}; }
  try { qs = JSON.parse(obj.questionsJson || '[]'); } catch (e) { qs = []; }
  if (!Array.isArray(qs)) qs = [];
  const itemCount = ex_int_(obj.itemCount) || 0;
  const choiceCount = ex_int_(obj.choiceCount) || 4;
  const versionCount = ex_int_(obj.versionCount) || 1;
  const items = [], keys = [], questions = [];
  for (let i = 0; i < itemCount; i++) {
    const it = (kj.items || [])[i] || {};
    const p = Number(it.pts);
    items.push({ pts: isFinite(p) && p >= 0 ? p : 1, cancel: !!it.cancel });
    const q = qs[i] || {};
    questions.push({ text: String(q.text || ''), options: Array.isArray(q.options) ? q.options.map(String) : [] });
  }
  for (let v = 0; v < versionCount; v++) {
    const row = [];
    for (let i = 0; i < itemCount; i++) {
      const k = ((kj.keys || [])[v] || [])[i];
      row.push(Array.isArray(k) ? k.map(Number).filter(x => isFinite(x) && x >= 0 && x < choiceCount) : []);
    }
    keys.push(row);
  }
  return {
    examId: String(obj.examId), subjectId: String(obj.subjectId), title: String(obj.title), instructions: String(obj.instructions || ''),
    itemCount: itemCount, choiceCount: choiceCount, labelStyle: EX_LABEL_STYLES.indexOf(String(obj.labelStyle)) >= 0 ? String(obj.labelStyle) : 'thai',
    versionCount: versionCount, items: items, keys: keys, questions: questions,
    totalScore: ex_total_(items), updatedAt: String(obj.updatedAt || '')
  };
}
function ex_total_(items) { return ex_round2_(items.reduce((a, it) => a + (Number(it.pts) || 0), 0)); }

// ตรวจและทำความสะอาดข้อมูลที่ครูส่งมา — throw ถ้าไม่ถูกต้อง
function ex_clean_(b) {
  const itemCount = ex_int_(b.itemCount), choiceCount = ex_int_(b.choiceCount), versionCount = ex_int_(b.versionCount || 1);
  if (!(itemCount >= 1 && itemCount <= EX_MAX_ITEMS)) throw new Error('จำนวนข้อต้องอยู่ระหว่าง 1–' + EX_MAX_ITEMS);
  if (!(choiceCount >= EX_MIN_CHOICES && choiceCount <= EX_MAX_CHOICES)) throw new Error('จำนวนตัวเลือกต้องอยู่ระหว่าง ' + EX_MIN_CHOICES + '–' + EX_MAX_CHOICES);
  if (!(versionCount >= 1 && versionCount <= EX_MAX_VERSIONS)) throw new Error('จำนวนชุดข้อสอบต้องอยู่ระหว่าง 1–' + EX_MAX_VERSIONS);
  const labelStyle = EX_LABEL_STYLES.indexOf(b.labelStyle) >= 0 ? b.labelStyle : 'thai';

  const rawItems = Array.isArray(b.items) ? b.items : [];
  const items = [];
  for (let i = 0; i < itemCount; i++) {
    const it = rawItems[i] || {};
    const p = it.pts === undefined || it.pts === '' ? 1 : Number(it.pts);
    if (!isFinite(p) || p < 0 || p > 100) throw new Error('คะแนนข้อ ' + (i + 1) + ' ไม่ถูกต้อง (0–100)');
    items.push({ pts: ex_round2_(p), cancel: !!it.cancel });
  }
  const rawKeys = Array.isArray(b.keys) ? b.keys : [];
  const keys = [];
  for (let v = 0; v < versionCount; v++) {
    const row = [];
    for (let i = 0; i < itemCount; i++) {
      const k = ((rawKeys[v] || [])[i]);
      const set = {};
      (Array.isArray(k) ? k : []).forEach(x => { const n = ex_int_(x); if (n >= 0 && n < choiceCount) set[n] = true; });
      row.push(Object.keys(set).map(Number).sort((a, c) => a - c));
    }
    keys.push(row);
  }
  const rawQ = Array.isArray(b.questions) ? b.questions : [];
  let last = -1;
  const qs = [];
  for (let i = 0; i < itemCount; i++) {
    const q = rawQ[i] || {};
    const text = ws_str_(q.text, 600);
    const opts = (Array.isArray(q.options) ? q.options : []).slice(0, choiceCount).map(x => ws_str_(x, 200));
    if (text.trim() || opts.some(o => o.trim())) last = i;
    qs.push({ text: text, options: opts });
  }
  const questions = qs.slice(0, last + 1);

  const keyJson = JSON.stringify({ items: items, keys: keys });
  const questionsJson = JSON.stringify(questions);
  if (keyJson.length > EX_MAX_JSON) throw new Error('เฉลยยาวเกินไป');
  if (questionsJson.length > EX_MAX_JSON) throw new Error('คำถามยาวเกินไป (เกินที่ชีตเก็บได้) ลดความยาวข้อความหรือแบ่งเป็นหลายชุด');
  return {
    itemCount: itemCount, choiceCount: choiceCount, versionCount: versionCount, labelStyle: labelStyle,
    items: items, keys: keys, questions: questions, keyJson: keyJson, questionsJson: questionsJson, total: ex_total_(items)
  };
}

// ข้อไหนยังไม่มีเฉลย (ข้อที่ยกเลิกไม่นับ) — คืนข้อความเตือน หรือ '' ถ้าครบ
function ex_missingKey_(ex) {
  for (let v = 0; v < ex.versionCount; v++) {
    const miss = [];
    for (let i = 0; i < ex.itemCount; i++) if (!ex.items[i].cancel && !(ex.keys[v][i] || []).length) miss.push(i + 1);
    if (miss.length) {
      return (ex.versionCount > 1 ? 'ชุด ' + EX_VERSIONS[v] + ' ' : '') + 'ยังไม่ได้ตั้งเฉลยข้อ ' + miss.slice(0, 8).join(', ') + (miss.length > 8 ? ' และอีก ' + (miss.length - 8) + ' ข้อ' : '');
    }
  }
  return '';
}

// ตรวจสตริงคำตอบ — คืน { ok, answers } หรือ { ok:false, error }
function ex_checkAnswers_(ex, s) {
  const a = String(s == null ? '' : s).trim().toLowerCase();
  if (a.length !== ex.itemCount) return { ok: false, error: 'คำตอบมี ' + a.length + ' ข้อ แต่ข้อสอบมี ' + ex.itemCount + ' ข้อ' };
  for (let i = 0; i < a.length; i++) {
    const c = a.charAt(i);
    if (c === '_' || c === '*') continue;
    const n = c.charCodeAt(0) - 97;
    if (!(n >= 0 && n < ex.choiceCount)) return { ok: false, error: 'ข้อ ' + (i + 1) + ' ตอบนอกช่วงตัวเลือก' };
  }
  return { ok: true, answers: a };
}
function ex_versionIdx_(ex, v) {
  if (ex.versionCount <= 1) return 0;
  const i = EX_VERSIONS.indexOf(String(v || 'A').toUpperCase());
  if (i < 0 || i >= ex.versionCount) return -1;
  return i;
}

// คำนวณคะแนน: ข้อที่ยกเลิก = ทุกคนได้เต็ม · ว่าง/ฝนหลายตัว = 0 · ข้อที่มีเฉลยหลายตัว = ตัวใดตัวหนึ่งถูก
// คืน { score, correct, blank, multi, wrong, per:[ 'c' ยกเลิก | '1' ถูก | '0' ผิด | '_' ว่าง | '*' หลายตัว ] }
function ex_grade_(ex, vIdx, answers) {
  const key = ex.keys[vIdx] || ex.keys[0];
  let score = 0, correct = 0, blank = 0, multi = 0, wrong = 0;
  const per = [];
  for (let i = 0; i < ex.itemCount; i++) {
    const pts = Number(ex.items[i].pts) || 0;
    if (ex.items[i].cancel) { score += pts; per.push('c'); continue; }
    const c = answers.charAt(i);
    if (c === '_') { blank++; per.push('_'); continue; }
    if (c === '*') { multi++; per.push('*'); continue; }
    const idx = c.charCodeAt(0) - 97;
    if ((key[i] || []).indexOf(idx) >= 0) { score += pts; correct++; per.push('1'); }
    else { wrong++; per.push('0'); }
  }
  return { score: ex_round2_(score), correct: correct, blank: blank, multi: multi, wrong: wrong, per: per };
}

function ex_sectionsFor_(ss, user) {
  const sections = ws_mySections_(ss, user);
  return { sections: sections, subjectIds: ws_subjectsOf_(sections).map(s => s.subjectId), secMap: toMap(sections, 'courseSectionId') };
}

// ห้องที่มอบหมายข้อสอบนี้ (เฉพาะห้องที่ครูคนนี้เข้าถึงได้) พร้อมแถว assignment
function ex_assignedRows_(ss, examId, secMap) {
  const seen = {}, out = [];
  sheetToObjects(getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments)).forEach(a => {
    if (a.examId !== examId || !secMap[a.courseSectionId] || seen[a.courseSectionId]) return;
    seen[a.courseSectionId] = true; out.push(a);
  });
  return out;
}

function ex_studentName_(st) { return ((st.prefix || '') + (st.firstName || '') + ' ' + (st.lastName || '')).trim(); }

// ════════════════════════════════════════════════════════
// BOOTSTRAP — โหลดครั้งเดียวต่อหน้า: วิชา ห้อง หมวดคะแนน และรายการข้อสอบพร้อมห้องที่มอบหมาย
// ════════════════════════════════════════════════════════
function ex_bootstrap_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sf = ex_sectionsFor_(ss, user);
  const subjects = ws_subjectsOf_(sf.sections);
  const subMap = toMap(subjects, 'subjectId');

  const rows = sheetToObjects(ex_sheet_(ss)).filter(e => e.status !== 'deleted' && ws_canAccess_(e, user, sf.subjectIds));
  const ids = new Set(rows.map(e => e.examId));

  const assigned = {};
  sheetToObjects(getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments)).forEach(a => {
    if (!a.examId || !ids.has(a.examId)) return;
    const sec = sf.secMap[a.courseSectionId];
    (assigned[a.examId] = assigned[a.examId] || []).push({
      assignmentId: a.assignmentId, courseSectionId: a.courseSectionId, sectionName: sec ? sec.sectionName : '',
      studentCount: sec ? sec.studentCount : 0, dueDate: a.dueDate || '', maxScore: Number(a.maxScore || 0), responded: 0
    });
  });
  sheetToObjects(ex_respSheet_(ss)).forEach(r => {
    const list = assigned[r.examId];
    if (!list) return;
    const a = list.filter(x => x.courseSectionId === r.courseSectionId)[0];
    if (a) a.responded++;
  });

  const cats = {};
  sheetToObjects(getOrCreateSheet(ss, 'ScoreCategories', GR_HEADERS.ScoreCategories)).forEach(c => {
    if (!sf.secMap[c.courseSectionId]) return;
    (cats[c.courseSectionId] = cats[c.courseSectionId] || []).push({ categoryId: c.categoryId, name: c.name, weight: Number(c.weight || 0), order: Number(c.order || 0) });
  });

  const exams = rows.map(e => {
    const sub = subMap[e.subjectId] || {};
    return {
      examId: e.examId, subjectId: e.subjectId, subjectCode: sub.subjectCode || '', subjectName: sub.subjectName || '',
      title: e.title, itemCount: Number(e.itemCount || 0), choiceCount: Number(e.choiceCount || 4), versionCount: Number(e.versionCount || 1),
      totalScore: Number(e.totalScore || 0), updatedAt: e.updatedAt, assigned: assigned[e.examId] || []
    };
  }).sort((a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt)));

  return { ok: true, user: { name: user.name, email: user.email }, subjects: subjects, sections: sf.sections, categories: cats, exams: exams, termLabel: ws_termLabel_(ss) };
}

// ════════════════════════════════════════════════════════
// GET / SAVE / DELETE / DUPLICATE
// ════════════════════════════════════════════════════════
function ex_loadForUser_(ss, examId, user) {
  if (!examId) throw new Error('ต้องระบุ examId');
  const f = ex_find_(ex_sheet_(ss), examId);
  if (!f) throw new Error('ไม่พบข้อสอบ');
  const sf = ex_sectionsFor_(ss, user);
  if (!ws_canAccess_(f.obj, user, sf.subjectIds)) throw new Error('ไม่มีสิทธิ์');
  return { f: f, ex: ex_parse_(f.obj), sf: sf };
}

function ex_get_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const ex = L.ex;
  const asg = ex_assignedRows_(ss, ex.examId, L.sf.secMap);
  let responseCount = 0, stale = 0;
  sheetToObjects(ex_respSheet_(ss)).forEach(r => {
    if (r.examId !== ex.examId) return;
    responseCount++;
    const vi = ex_versionIdx_(ex, r.version);
    if (vi >= 0 && ex_checkAnswers_(ex, r.answers).ok && Math.abs(ex_grade_(ex, vi, String(r.answers)).score - Number(r.score || 0)) > 0.001) stale++;
  });
  ex.assigned = asg.map(a => ({ assignmentId: a.assignmentId, courseSectionId: a.courseSectionId, sectionName: L.sf.secMap[a.courseSectionId].sectionName, dueDate: a.dueDate || '', maxScore: Number(a.maxScore || 0) }));
  ex.responseCount = responseCount;
  ex.stale = stale;
  return { ok: true, exam: ex };
}

function ex_save_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ex_sheet_(ss);
  const sf = ex_sectionsFor_(ss, user);
  const title = ws_str_(body.title, 200).trim();
  const subjectId = ws_str_(body.subjectId, 60);
  if (!title) throw new Error('กรุณาระบุชื่อข้อสอบ');
  if (!subjectId) throw new Error('กรุณาเลือกวิชา');
  if (user.role !== 'owner' && sf.subjectIds.indexOf(subjectId) < 0) throw new Error('ไม่มีสิทธิ์ในวิชานี้');
  const c = ex_clean_(body);
  const instructions = ws_str_(body.instructions, 1000);
  const now = new Date().toISOString();

  if (body.examId) {
    return ex_lock_(function () {
      const f = ex_find_(sheet, body.examId);
      if (!f) throw new Error('ไม่พบข้อสอบ');
      if (!ws_canAccess_(f.obj, user, sf.subjectIds)) throw new Error('ไม่มีสิทธิ์');
      const old = ex_parse_(f.obj);
      const asg = sheetToObjects(getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments)).filter(a => a.examId === old.examId);
      let responseCount = 0;
      sheetToObjects(ex_respSheet_(ss)).forEach(r => { if (r.examId === old.examId) responseCount++; });
      if (responseCount > 0 && (c.itemCount !== old.itemCount || c.choiceCount !== old.choiceCount || c.versionCount !== old.versionCount)) {
        throw new Error('มีคำตอบของนักเรียนแล้ว เปลี่ยนจำนวนข้อ จำนวนตัวเลือก หรือจำนวนชุดข้อสอบไม่ได้');
      }
      if (asg.length && String(f.obj.subjectId) !== subjectId) throw new Error('เปลี่ยนวิชาไม่ได้ เพราะมอบหมายให้ห้องแล้ว');
      const h = f.headers;
      const row = h.map(k => f.obj[k]);
      const set = (k, v) => { row[h.indexOf(k)] = v; };
      set('subjectId', subjectId); set('title', ws_cell_(title)); set('instructions', ws_cell_(instructions));
      set('itemCount', c.itemCount); set('choiceCount', c.choiceCount); set('labelStyle', c.labelStyle); set('versionCount', c.versionCount);
      set('keyJson', c.keyJson); set('questionsJson', c.questionsJson); set('totalScore', c.total); set('updatedAt', now);
      sheet.getRange(f.row, 1, 1, h.length).setValues([row]);
      // ยังไม่มีใครตอบ → ปรับคะแนนเต็มของงานที่มอบหมายแล้วให้ตรงกันทันที (ถ้ามีคำตอบแล้ว ปรับตอนกดคำนวณใหม่)
      if (responseCount === 0 && asg.length) ex_syncMaxScore_(ss, old.examId, c.total);
      return { ok: true, examId: old.examId, totalScore: c.total, updatedAt: now };
    });
  }

  const examId = ws_id_('ex_', 12);
  sheet.appendRow([examId, subjectId, ws_cell_(title), ws_cell_(instructions), user.memberId, 'active', c.itemCount, c.choiceCount, c.labelStyle,
                   c.versionCount, c.keyJson, c.questionsJson, c.total, now, now]);
  return { ok: true, examId: examId, totalScore: c.total, updatedAt: now, created: true };
}

// ตั้งคะแนนเต็ม (maxScore) ของทุก Assignment ที่ผูกกับข้อสอบนี้
function ex_syncMaxScore_(ss, examId, total) {
  const sheet = getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments);
  const data = sheet.getDataRange().getValues();
  const h = data[0].map(String);
  const exIdx = h.indexOf('examId'), mxIdx = h.indexOf('maxScore');
  if (exIdx < 0 || mxIdx < 0) return 0;
  let n = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][exIdx]) === String(examId) && Number(data[i][mxIdx]) !== total) { sheet.getRange(i + 1, mxIdx + 1).setValue(total); n++; }
  }
  return n;
}

function ex_delete_(body, user) {
  if (!body.examId) throw new Error('ต้องระบุ examId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ex_sheet_(ss);
  const f = ex_find_(sheet, body.examId);
  if (!f) return { ok: true };
  if (!ws_canAccess_(f.obj, user, ex_sectionsFor_(ss, user).subjectIds)) throw new Error('ไม่มีสิทธิ์');
  // ค่าเริ่มต้น: ลบแบบซ่อน (status=deleted) งานและคะแนนในสมุดคะแนนไม่ถูกแตะ
  // removeScores=true: ถอนงาน + ลบคะแนน/คำตอบทุกห้องก่อน (ถ้ามีรอบสอบออนไลน์เปิดอยู่จะหยุดและแจ้ง)
  let removed = [];
  if (body.removeScores === true) removed = ex_unassignCore_(ss, body.examId, null, 'delete', user).removed;
  sheet.getRange(f.row, f.headers.indexOf('status') + 1).setValue('deleted');
  sheet.getRange(f.row, f.headers.indexOf('updatedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, deleted: body.examId, removed: removed };
}

function ex_duplicate_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const now = new Date().toISOString();
  const examId = ws_id_('ex_', 12);
  const title = ws_str_('สำเนา ' + L.ex.title, 200);
  const o = L.f.obj;
  ex_sheet_(ss).appendRow([examId, o.subjectId, ws_cell_(title), ws_cell_(o.instructions), user.memberId, 'active', o.itemCount, o.choiceCount, o.labelStyle,
                           o.versionCount, o.keyJson, o.questionsJson, o.totalScore, now, now]);
  return { ok: true, examId: examId, title: title };
}

// ════════════════════════════════════════════════════════
// ASSIGN — มอบหมายให้หลายห้อง: สร้าง Assignment 1 แถวต่อห้อง (type=exam)
//  body: { examId, courseSectionIds:[...], categoryName, dueDate }
// ════════════════════════════════════════════════════════
function ex_assign_(body, user) {
  const ids = Array.isArray(body.courseSectionIds) ? body.courseSectionIds.map(String) : [];
  if (!body.examId) throw new Error('ต้องระบุ examId');
  if (!ids.length) throw new Error('กรุณาเลือกห้องอย่างน้อย 1 ห้อง');
  const dueDate = /^\d{4}-\d{2}-\d{2}$/.test(String(body.dueDate || '')) ? String(body.dueDate) : '';
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const ex = L.ex;
  if (!(ex.totalScore > 0)) throw new Error('ข้อสอบนี้ยังไม่มีคะแนนรวม — ตั้งคะแนนรายข้อก่อนมอบหมาย');
  const miss = ex_missingKey_(ex);
  if (miss) throw new Error(miss + ' — ตั้งเฉลยให้ครบ (หรือยกเลิกข้อ) ก่อนมอบหมาย');

  const targets = [];
  ids.forEach(id => {
    const s = L.sf.secMap[id];
    if (!s) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง: ' + id);
    if (String(s.subjectId) !== String(ex.subjectId)) throw new Error('ห้อง ' + s.sectionName + ' ไม่ใช่วิชาเดียวกับข้อสอบ');
    targets.push(s);
  });

  const asgSheet = getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments);
  const head = gr_ensureCountCol_(asgSheet);
  if (head.indexOf('examId') < 0) throw new Error('ยังไม่ได้รัน migrateExamSchema ใน Apps Script');
  const countScore = !(body.countScore === false || String(body.countScore).toLowerCase() === 'false');

  return ex_lock_(function () {
    const already = new Set(sheetToObjects(asgSheet).filter(a => a.examId === ex.examId).map(a => a.courseSectionId));
    const catRows = sheetToObjects(getOrCreateSheet(ss, 'ScoreCategories', GR_HEADERS.ScoreCategories));
    const catName = String(body.categoryName || '').trim();
    const now = new Date().toISOString();
    const created = [], skipped = [], noCategory = [], rows = [];
    targets.forEach(s => {
      if (already.has(s.courseSectionId)) { skipped.push(s.sectionName); return; }
      let catId = '';
      if (catName) {
        const c = catRows.filter(r => r.courseSectionId === s.courseSectionId && String(r.name).trim() === catName)[0];
        if (c) catId = c.categoryId; else noCategory.push(s.sectionName);
      }
      const assignmentId = ws_id_('asg_', 12);
      const row = {};
      row.assignmentId = assignmentId; row.courseSectionId = s.courseSectionId; row.scoreCategoryId = catId;
      row.title = ws_cell_(ex.title); row.maxScore = ex.totalScore; row.type = 'exam'; row.dueDate = dueDate;
      row.createdAt = now; row.targetSections = JSON.stringify([s.courseSectionId]); row.examId = ex.examId;
      if (!countScore) row.countScore = false;
      rows.push(head.map(h => row[h] === undefined ? '' : row[h]));
      created.push({ assignmentId: assignmentId, courseSectionId: s.courseSectionId, sectionName: s.sectionName });
    });
    if (rows.length) asgSheet.getRange(asgSheet.getLastRow() + 1, 1, rows.length, head.length).setValues(rows);
    // มอบหมายกลับให้ห้องที่เคยถอนไว้ (คำตอบเดิมยังอยู่): ใส่คะแนนเดิมกลับเข้าสมุดคะแนน
    const asgBySec = {};
    created.forEach(c => { asgBySec[c.courseSectionId] = c.assignmentId; });
    const restore = [];
    if (created.length) {
      sheetToObjects(ex_respSheet_(ss)).forEach(r => {
        if (r.examId === ex.examId && asgBySec[r.courseSectionId] && r.score !== '') restore.push({ assignmentId: asgBySec[r.courseSectionId], studentId: r.studentId, score: Number(r.score) });
      });
      if (restore.length) saveScoresBatch({ updates: restore }, user);
    }
    return { ok: true, created: created, skipped: skipped, noCategory: noCategory, maxScore: ex.totalScore, restored: restore.length };
  });
}

// ════════════════════════════════════════════════════════
// UNASSIGN — ถอนมอบหมายจากห้อง
//  body: { examId, courseSectionIds?:[...] (ไม่ส่ง = ทุกห้องที่มอบไว้), mode:'keep'|'delete', dryRun? }
//  keep   = เอางานออกจากสมุดคะแนน เก็บคำตอบสอบไว้ (มอบหมายกลับมาแล้วคะแนนกลับมาเอง)
//  delete = เอางานออก + ลบคะแนนในสมุดคะแนน + ลบคำตอบสอบของห้องนั้น (กู้คืนไม่ได้)
//  dryRun = ไม่แก้อะไร แค่บอกว่าแต่ละห้องมีงาน/คะแนน/คำตอบเท่าไร และมีรอบสอบออนไลน์เปิดอยู่ไหม
// ════════════════════════════════════════════════════════
function ex_unassign_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const mode = body.mode === 'delete' ? 'delete' : 'keep';
  const ids = Array.isArray(body.courseSectionIds) ? body.courseSectionIds.map(String) : null;
  if (body.dryRun === true) return { ok: true, rooms: ex_unassignScan_(ss, body.examId, ids, user) };
  return ex_unassignCore_(ss, body.examId, ids, mode, user);
}

// สำรวจห้องที่มอบไว้ (เฉพาะห้องที่ผู้ใช้เข้าถึงได้)
function ex_unassignScan_(ss, examId, ids, user) {
  const L = ex_loadForUser_(ss, examId, user), secMap = L.sf.secMap;
  const want = ids ? new Set(ids) : null;
  const asgRows = sheetToObjects(getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments))
    .filter(a => a.examId === L.ex.examId && secMap[a.courseSectionId] && (!want || want.has(a.courseSectionId)));
  const rooms = {};
  asgRows.forEach(a => {
    const r = rooms[a.courseSectionId] || (rooms[a.courseSectionId] = { courseSectionId: a.courseSectionId, sectionName: secMap[a.courseSectionId].sectionName, assignmentIds: [], gradebookScores: 0, responses: 0, openSession: false });
    r.assignmentIds.push(a.assignmentId);
  });
  if (want) want.forEach(id => { if (!rooms[id] && !secMap[id]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง: ' + id); });
  const asgToRoom = {};
  Object.keys(rooms).forEach(k => rooms[k].assignmentIds.forEach(id => { asgToRoom[id] = k; }));
  sheetToObjects(ss.getSheetByName('Scores')).forEach(r => { if (asgToRoom[r.assignmentId] && r.score !== '') rooms[asgToRoom[r.assignmentId]].gradebookScores++; });
  sheetToObjects(ex_respSheet_(ss)).forEach(r => { if (r.examId === L.ex.examId && rooms[r.courseSectionId]) rooms[r.courseSectionId].responses++; });
  Object.keys(rooms).forEach(k => { rooms[k].openSession = (typeof exo_hasOpenSession_ === 'function') && exo_hasOpenSession_(ss, L.ex.examId, k); });
  return Object.keys(rooms).map(k => rooms[k]).sort((a, b) => String(a.sectionName).localeCompare(String(b.sectionName), 'th'));
}

function ex_deleteRows_(sheet, rowNums) {
  if (!rowNums.length) return;
  const rs = rowNums.slice().sort((a, b) => b - a);          // ลบจากล่างขึ้นบน เป็นช่วงต่อเนื่อง
  let start = rs[0], count = 1;
  for (let i = 1; i < rs.length; i++) {
    if (rs[i] === start - 1) { start = rs[i]; count++; }
    else { sheet.deleteRows(start, count); start = rs[i]; count = 1; }
  }
  sheet.deleteRows(start, count);
}

function ex_unassignCore_(ss, examId, ids, mode, user) {
  const scan = ex_unassignScan_(ss, examId, ids, user);
  if (!scan.length) return { ok: true, removed: [] };
  const busy = scan.filter(r => r.openSession).map(r => r.sectionName);
  if (busy.length) throw new Error('ห้อง ' + busy.join(', ') + ' ยังมีรอบสอบออนไลน์เปิดอยู่ — ปิดรอบสอบก่อนจึงถอนมอบหมายได้');
  return ex_lock_(function () {
    const roomSet = {}, asgSet = {};
    scan.forEach(r => { roomSet[r.courseSectionId] = true; r.assignmentIds.forEach(id => { asgSet[id] = true; }); });
    // งานในสมุดคะแนน
    const asgSheet = getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments);
    const ad = asgSheet.getDataRange().getValues(), ah = ad[0].map(String), aI = ah.indexOf('assignmentId');
    const asgRows = [];
    for (let i = 1; i < ad.length; i++) if (asgSet[String(ad[i][aI])]) asgRows.push(i + 1);
    if (mode === 'delete') {
      // คะแนนในสมุดคะแนนของงานเหล่านี้
      const sc = ss.getSheetByName('Scores');
      if (sc) {
        const sd = sc.getDataRange().getValues(), sI = sd[0].map(String).indexOf('assignmentId'), rows = [];
        for (let i = 1; i < sd.length; i++) if (asgSet[String(sd[i][sI])]) rows.push(i + 1);
        ex_deleteRows_(sc, rows);
      }
      // คำตอบสอบของห้องเหล่านี้
      const rs = ex_respSheet_(ss), rd = rs.getDataRange().getValues(), rh = rd[0].map(String), eI = rh.indexOf('examId'), cI = rh.indexOf('courseSectionId'), rrows = [];
      for (let i = 1; i < rd.length; i++) if (String(rd[i][eI]) === String(examId) && roomSet[String(rd[i][cI])]) rrows.push(i + 1);
      ex_deleteRows_(rs, rrows);
    }
    ex_deleteRows_(asgSheet, asgRows);                       // ลบงานเป็นอันสุดท้าย (ถ้าพลาดกลางทางยังรันซ้ำได้)
    return { ok: true, mode: mode, removed: scan.map(r => ({ courseSectionId: r.courseSectionId, sectionName: r.sectionName, gradebookScores: r.gradebookScores, responses: r.responses })) };
  });
}

// ════════════════════════════════════════════════════════
// RESULTS — ผลสอบรายห้อง
//  body: { examId, courseSectionId? }  ไม่ส่งห้อง = ห้องแรกที่มอบหมาย
// ════════════════════════════════════════════════════════
function ex_results_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const ex = L.ex, secMap = L.sf.secMap;
  const asgs = ex_assignedRows_(ss, ex.examId, secMap);
  if (!asgs.length) return { ok: true, rooms: [], courseSectionId: '', students: [] };

  const csAll = sheetToObjects(getOrCreateSheet(ss, 'CourseStudents', GR_HEADERS.CourseStudents)).filter(r => r.active !== 'false');
  const stuMap = toMap(sheetToObjects(getOrCreateSheet(ss, 'Students', GR_HEADERS.Students)), 'studentId');
  const resp = {};
  sheetToObjects(ex_respSheet_(ss)).forEach(r => { if (r.examId === ex.examId) resp[r.courseSectionId + '|' + r.studentId] = r; });

  const rooms = asgs.map(a => {
    const roster = csAll.filter(r => r.courseSectionId === a.courseSectionId);
    let n = 0, sum = 0;
    roster.forEach(r => { const x = resp[a.courseSectionId + '|' + r.studentId]; if (x) { n++; sum += Number(x.score || 0); } });
    return {
      courseSectionId: a.courseSectionId, sectionName: secMap[a.courseSectionId].sectionName, assignmentId: a.assignmentId,
      maxScore: Number(a.maxScore || 0), studentCount: roster.length, responded: n, average: n ? ex_round2_(sum / n) : null
    };
  }).sort((a, b) => a.sectionName.localeCompare(b.sectionName, 'th', { numeric: true }));

  const sectionId = rooms.some(r => r.courseSectionId === body.courseSectionId) ? body.courseSectionId : rooms[0].courseSectionId;
  const room = rooms.filter(r => r.courseSectionId === sectionId)[0];
  let stale = 0;
  const students = csAll.filter(r => r.courseSectionId === sectionId).map(r => {
    const st = stuMap[r.studentId] || {};
    const x = resp[sectionId + '|' + r.studentId];
    let response = null;
    if (x) {
      const vi = ex_versionIdx_(ex, x.version);
      const ok = vi >= 0 && ex_checkAnswers_(ex, x.answers).ok;
      const g = ok ? ex_grade_(ex, vi, String(x.answers)) : null;
      const isStale = !!g && Math.abs(g.score - Number(x.score || 0)) > 0.001;
      if (isStale) stale++;
      response = {
        version: String(x.version || 'A'), answers: String(x.answers), channel: String(x.channel), score: Number(x.score || 0), flags: String(x.flags || ''),
        scannedAt: String(x.scannedAt || ''), attempt: Number(x.attempt || 1), stale: isStale,
        correct: g ? g.correct : null, blank: g ? g.blank : null, multi: g ? g.multi : null
      };
    }
    return {
      studentId: r.studentId, schoolStudentId: String(st.schoolStudentId || ''), number: r.studentNumber || '', name: ex_studentName_(st), nickname: st.nickname || '',
      response: response
    };
  }).sort((a, b) => Number(a.number) - Number(b.number));

  return { ok: true, rooms: rooms, courseSectionId: sectionId, assignmentId: room.assignmentId, maxScore: room.maxScore, students: students, stale: stale };
}

// ════════════════════════════════════════════════════════
// SAVE RESPONSES — บันทึกคำตอบของนักเรียน (ครูพิมพ์เอง / ผลสแกน OMR) แล้วคำนวณคะแนนเข้า Scores
//  body: { examId, courseSectionId, responses:[{ studentId, version, answers, channel?, flags? }] }
//  คืน saved (บันทึกได้) และ rejected (ข้อมูลไม่ถูกต้อง เช่น จำนวนข้อไม่ตรง/นักเรียนไม่ได้อยู่ในห้อง)
// ════════════════════════════════════════════════════════
function ex_saveResponses_(body, user) {
  if (!body.examId) throw new Error('ต้องระบุ examId');
  if (!body.courseSectionId) throw new Error('ต้องระบุห้อง');
  const list = Array.isArray(body.responses) ? body.responses : [];
  if (!list.length) throw new Error('ไม่มีคำตอบให้บันทึก');
  if (list.length > 100) throw new Error('บันทึกได้ครั้งละไม่เกิน 100 คน');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const ex = L.ex;
  if (!L.sf.secMap[body.courseSectionId]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  const asg = ex_assignedRows_(ss, ex.examId, L.sf.secMap).filter(a => a.courseSectionId === body.courseSectionId)[0];
  if (!asg) throw new Error('ยังไม่ได้มอบหมายข้อสอบนี้ให้ห้องนี้');
  const roster = new Set(sheetToObjects(getOrCreateSheet(ss, 'CourseStudents', GR_HEADERS.CourseStudents))
    .filter(r => r.courseSectionId === body.courseSectionId && r.active !== 'false').map(r => r.studentId));

  return ex_lock_(function () {
    const sheet = ex_respSheet_(ss);
    const data = sheet.getDataRange().getValues();
    const h = data[0].map(String);
    const col = k => h.indexOf(k);
    const rowOf = {};
    for (let i = 1; i < data.length; i++) if (String(data[i][col('examId')]) === ex.examId) rowOf[String(data[i][col('studentId')])] = i + 1;

    const now = new Date().toISOString();
    const saved = [], rejected = [], appendRows = [], scoreUpdates = [];
    const seen = {};
    list.forEach(item => {
      const sid = String((item && item.studentId) || '');
      if (!sid || !roster.has(sid)) { rejected.push({ studentId: sid, error: 'ไม่พบนักเรียนในห้องนี้' }); return; }
      if (seen[sid]) { rejected.push({ studentId: sid, error: 'ซ้ำในชุดเดียวกัน' }); return; }
      seen[sid] = true;
      const vi = ex_versionIdx_(ex, item.version);
      if (vi < 0) { rejected.push({ studentId: sid, error: 'ชุดข้อสอบไม่ถูกต้อง' }); return; }
      const chk = ex_checkAnswers_(ex, item.answers);
      if (!chk.ok) { rejected.push({ studentId: sid, error: chk.error }); return; }
      const g = ex_grade_(ex, vi, chk.answers);
      const channel = EX_CHANNELS.indexOf(item.channel) >= 0 ? item.channel : 'manual';
      const flags = ws_cell_(ws_str_(item.flags, 500));
      const existing = rowOf[sid];
      const row = h.map(() => '');
      row[col('examId')] = ex.examId; row[col('courseSectionId')] = body.courseSectionId; row[col('studentId')] = sid;
      row[col('version')] = EX_VERSIONS[vi]; row[col('channel')] = channel; row[col('answers')] = chk.answers; row[col('flags')] = flags;
      row[col('score')] = g.score; row[col('scannedBy')] = user.memberId; row[col('scannedAt')] = now;
      if (existing) {
        row[col('responseId')] = data[existing - 1][col('responseId')];
        row[col('attempt')] = (Number(data[existing - 1][col('attempt')]) || 1) + 1;
        sheet.getRange(existing, 1, 1, h.length).setValues([row]);
      } else {
        row[col('responseId')] = ws_id_('rsp_', 12); row[col('attempt')] = 1;
        appendRows.push(row);
      }
      scoreUpdates.push({ assignmentId: asg.assignmentId, studentId: sid, score: g.score });
      saved.push({ studentId: sid, version: EX_VERSIONS[vi], score: g.score, correct: g.correct, blank: g.blank, multi: g.multi, attempt: row[col('attempt')] });
    });
    if (appendRows.length) sheet.getRange(sheet.getLastRow() + 1, 1, appendRows.length, h.length).setValues(appendRows);
    if (scoreUpdates.length) saveScoresBatch({ updates: scoreUpdates }, user);
    return { ok: true, saved: saved, rejected: rejected, maxScore: ex.totalScore };
  });
}

function ex_deleteResponse_(body, user) {
  if (!body.examId || !body.studentId) throw new Error('ข้อมูลไม่ครบ');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  return ex_lock_(function () {
    const sheet = ex_respSheet_(ss);
    const data = sheet.getDataRange().getValues();
    const h = data[0].map(String);
    const eI = h.indexOf('examId'), sI = h.indexOf('studentId'), cI = h.indexOf('courseSectionId');
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][eI]) === L.ex.examId && String(data[i][sI]) === String(body.studentId)) {
        const secId = String(data[i][cI]);
        if (!L.sf.secMap[secId]) throw new Error('ไม่มีสิทธิ์');
        sheet.deleteRow(i + 1);
        const asg = ex_assignedRows_(ss, L.ex.examId, L.sf.secMap).filter(a => a.courseSectionId === secId)[0];
        if (asg) saveScoresBatch({ updates: [{ assignmentId: asg.assignmentId, studentId: String(body.studentId), score: null }] }, user);
        return { ok: true, deleted: true };
      }
    }
    return { ok: true, deleted: false };
  });
}

// ════════════════════════════════════════════════════════
// RESCORE — คำนวณคะแนนใหม่ทั้งข้อสอบจากเฉลยปัจจุบัน (ไม่ต้องสแกน/สอบซ้ำ) แล้วอัปเดต Scores และคะแนนเต็มของงาน
// ════════════════════════════════════════════════════════
function ex_rescore_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const ex = L.ex;
  const miss = ex_missingKey_(ex);
  if (miss) throw new Error(miss + ' — ตั้งเฉลยให้ครบก่อนคำนวณใหม่');
  return ex_lock_(function () {
    ex_syncMaxScore_(ss, ex.examId, ex.totalScore);
    const asgBySec = {};
    ex_assignedRows_(ss, ex.examId, L.sf.secMap).forEach(a => { asgBySec[a.courseSectionId] = a.assignmentId; });
    const sheet = ex_respSheet_(ss);
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return { ok: true, rescored: 0, changed: 0 };
    const h = data[0].map(String);
    const eI = h.indexOf('examId'), sI = h.indexOf('studentId'), cI = h.indexOf('courseSectionId'), vI = h.indexOf('version'), aI = h.indexOf('answers'), scI = h.indexOf('score');
    let rescored = 0, changed = 0, skipped = 0;
    const updates = [];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][eI]) !== ex.examId) continue;
      const vi = ex_versionIdx_(ex, data[i][vI]);
      const chk = ex_checkAnswers_(ex, data[i][aI]);
      if (vi < 0 || !chk.ok) { skipped++; continue; }
      const g = ex_grade_(ex, vi, chk.answers);
      rescored++;
      if (Math.abs(g.score - Number(data[i][scI] || 0)) > 0.001) changed++;
      data[i][scI] = g.score;
      const asgId = asgBySec[String(data[i][cI])];
      if (asgId) updates.push({ assignmentId: asgId, studentId: String(data[i][sI]), score: g.score });
    }
    if (rescored) sheet.getRange(2, scI + 1, data.length - 1, 1).setValues(data.slice(1).map(r => [r[scI]]));
    if (updates.length) saveScoresBatch({ updates: updates }, user);
    return { ok: true, rescored: rescored, changed: changed, skipped: skipped, maxScore: ex.totalScore };
  });
}

// ════════════════════════════════════════════════════════
// ANALYSIS — วิเคราะห์ข้อสอบ
//  body: { examId, courseSectionId?, version? }  ไม่ส่งห้อง = ทุกห้องที่ครูเข้าถึงได้ ; version เริ่มต้น A
//  รายข้อวิเคราะห์เฉพาะนักเรียนที่ทำชุดข้อสอบนั้น (ข้อที่ตำแหน่งเดียวกันในต่างชุดอาจเป็นคนละข้อ) ส่วนสถิติคะแนนรวมนับทุกชุด
//  อำนาจจำแนก D = สัดส่วนตอบถูกของกลุ่มสูง (27%) − กลุ่มต่ำ (27%) คิดเมื่อมีผู้สอบอย่างน้อย 10 คน
// ════════════════════════════════════════════════════════
function ex_analysis_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const ex = L.ex;
  const wantSec = body.courseSectionId ? String(body.courseSectionId) : '';
  if (wantSec && !L.sf.secMap[wantSec]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  const version = ex_versionIdx_(ex, body.version || 'A');
  if (version < 0) throw new Error('ชุดข้อสอบไม่ถูกต้อง');

  const rows = [];
  sheetToObjects(ex_respSheet_(ss)).forEach(r => {
    if (r.examId !== ex.examId || !L.sf.secMap[r.courseSectionId]) return;
    if (wantSec && r.courseSectionId !== wantSec) return;
    const vi = ex_versionIdx_(ex, r.version), chk = ex_checkAnswers_(ex, r.answers);
    if (vi < 0 || !chk.ok) return;
    const g = ex_grade_(ex, vi, chk.answers);
    rows.push({ vi: vi, answers: chk.answers, g: g });
  });
  const total = ex.totalScore;
  const n = rows.length;
  const scores = rows.map(r => r.g.score).sort((a, b) => a - b);
  let stats = null;
  if (n) {
    const mean = scores.reduce((a, b) => a + b, 0) / n;
    const sd = Math.sqrt(scores.reduce((a, b) => a + (b - mean) * (b - mean), 0) / n);
    const median = n % 2 ? scores[(n - 1) / 2] : (scores[n / 2 - 1] + scores[n / 2]) / 2;
    const bins = []; for (let b = 0; b < 10; b++) bins.push(0);
    scores.forEach(s => { const pct = total > 0 ? s / total : 0; bins[Math.min(9, Math.floor(pct * 10))]++; });
    stats = { n: n, mean: ex_round2_(mean), sd: ex_round2_(sd), median: ex_round2_(median), min: scores[0], max: scores[n - 1], bins: bins };
  }

  const vRows = rows.filter(r => r.vi === version);
  const nv = vRows.length;
  const sorted = vRows.slice().sort((a, b) => b.g.score - a.g.score);
  const k = nv >= 10 ? Math.max(1, Math.floor(nv * 0.27)) : 0;
  const upper = k ? sorted.slice(0, k) : [], lower = k ? sorted.slice(nv - k) : [];
  const key = ex.keys[version];
  const items = [];
  for (let i = 0; i < ex.itemCount; i++) {
    const it = { i: i + 1, cancel: ex.items[i].cancel, key: key[i] || [], pts: ex.items[i].pts, n: nv, counts: [], blank: 0, multi: 0, correct: 0, p: null, d: null };
    for (let c = 0; c < ex.choiceCount; c++) it.counts.push(0);
    if (!it.cancel) {
      vRows.forEach(r => {
        const ch = r.answers.charAt(i);
        if (ch === '_') it.blank++; else if (ch === '*') it.multi++;
        else { const idx = ch.charCodeAt(0) - 97; it.counts[idx]++; if (it.key.indexOf(idx) >= 0) it.correct++; }
      });
      if (nv) it.p = Math.round(it.correct / nv * 1000) / 1000;
      if (k) {
        const rate = grp => grp.filter(r => it.key.indexOf(r.answers.charCodeAt(i) - 97) >= 0).length / grp.length;
        it.d = Math.round((rate(upper) - rate(lower)) * 1000) / 1000;
      }
    }
    items.push(it);
  }
  return { ok: true, examId: ex.examId, version: EX_VERSIONS[version], courseSectionId: wantSec, totalScore: total, stats: stats, items: items, versionN: nv, groupSize: k };
}
