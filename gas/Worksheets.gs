// Worksheets.gs — ระบบสร้างใบงาน (เฟส 1: สร้าง/แก้ไข/พิมพ์ + มอบหมายให้ห้อง ผูกกับคะแนนรวม)
//
// วิธีติดตั้ง:
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Worksheets วางโค้ดนี้ทั้งไฟล์
//  2. Code.gs (doPost) เพิ่มบรรทัดนี้ ต่อจากบรรทัด Grades (หรือหลังบรรทัด getBootstrap):
//       if (WS_ACTIONS.indexOf(action) >= 0) return respond(worksheetsApi(action, body, user));
//  3. เลือกฟังก์ชัน migrateWorksheetSchema แล้วกด Run หนึ่งครั้ง (รันซ้ำได้ ไม่ทำซ้ำ/ไม่ลบข้อมูล)
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// โครงข้อมูล
//  - Worksheets: 1 แถวต่อใบงาน เนื้อหาทั้งหมดเก็บเป็น JSON ในช่อง content
//  - ใบงานเป็นของ "วิชา" (subjectId) ใช้ได้กับทุกห้องของวิชานั้น
//  - มอบหมายให้หลายห้อง = สร้าง Assignment 1 แถวต่อห้อง (type=worksheet, worksheetId เดียวกัน)
//    เพราะเกรดเอนจินจับคู่หมวดคะแนนตามห้อง (ScoreCategories เป็นของแต่ละ section)
//  - คะแนนเต็มของงาน = คะแนนรวมของใบงาน ณ ตอนมอบหมาย (ถ้าแก้ใบงานทีหลัง ระบบแจ้งให้ปรับคะแนนเต็มของงานเอง)

const WS_ACTIONS = ['getWorksheetBootstrap', 'getWorksheet', 'saveWorksheet', 'deleteWorksheet', 'duplicateWorksheet', 'assignWorksheet',
                    'getWorksheetCheck', 'getWorksheetRoster'];

const WS_HEADERS = {
  Worksheets: ['worksheetId', 'subjectId', 'title', 'instructions', 'content', 'totalScore', 'ownerId', 'status', 'createdAt', 'updatedAt'],
  Assignments: ['assignmentId', 'courseSectionId', 'scoreCategoryId', 'title', 'maxScore', 'type', 'dueDate', 'createdAt', 'targetSections', 'worksheetId']
};
const WS_BLOCK_TYPES = ['heading', 'text', 'mcq', 'tf', 'fill', 'match', 'essay', 'table'];
const WS_MAX_BLOCKS = 200;
const WS_MAX_CONTENT = 45000;   // ช่องชีตจุได้ ~50,000 ตัวอักษร

// ════════════════════════════════════════════════════════
// MIGRATION — รันครั้งเดียวจาก Apps Script editor (รันซ้ำได้)
// ════════════════════════════════════════════════════════
function migrateWorksheetSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const log = [];

  if (!ss.getSheetByName('Worksheets')) { getOrCreateSheet(ss, 'Worksheets', WS_HEADERS.Worksheets); log.push('สร้างชีต Worksheets'); }
  else log.push('Worksheets: มีอยู่แล้ว');

  // Assignments: เพิ่มคอลัมน์ worksheetId ต่อท้าย (ไม่แตะข้อมูลเดิม)
  const asg = getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments);
  const head = asg.getRange(1, 1, 1, asg.getLastColumn()).getValues()[0].map(String);
  if (head.indexOf('worksheetId') < 0) {
    if (head.indexOf('targetSections') < 0 || head.length !== 9) {
      log.push('คำเตือน: Assignments มี ' + head.length + ' คอลัมน์ ควรรัน migrateGradingSchema ก่อน แล้วรันฟังก์ชันนี้อีกครั้ง');
    } else {
      if (asg.getMaxColumns() < 10) asg.insertColumnsAfter(asg.getMaxColumns(), 10 - asg.getMaxColumns());
      asg.getRange(1, 10).setValue('worksheetId');
      log.push('Assignments: เพิ่มคอลัมน์ worksheetId');
    }
  } else log.push('Assignments: มีคอลัมน์ worksheetId แล้ว');

  Logger.log(log.join('\n'));
  return log;
}

// ════════════════════════════════════════════════════════
// DISPATCH
// ════════════════════════════════════════════════════════
function worksheetsApi(action, body, user) {
  body = body || {};
  if (action === 'getWorksheetBootstrap') return ws_bootstrap_(body, user);
  if (action === 'getWorksheet')          return ws_get_(body, user);
  if (action === 'saveWorksheet')         return ws_save_(body, user);
  if (action === 'deleteWorksheet')       return ws_delete_(body, user);
  if (action === 'duplicateWorksheet')    return ws_duplicate_(body, user);
  if (action === 'assignWorksheet')       return ws_assign_(body, user);
  if (action === 'getWorksheetCheck')     return ws_check_(body, user);
  if (action === 'getWorksheetRoster')    return ws_roster_(body, user);
  throw new Error('Unknown worksheets action: ' + action);
}

// ════════════════════════════════════════════════════════
// HELPERS
// ════════════════════════════════════════════════════════
function ws_id_(prefix, n) { return prefix + Utilities.getUuid().replace(/-/g, '').substring(0, n || 12); }
function ws_str_(v, max) { return String(v == null ? '' : v).replace(/\u0000/g, '').substring(0, max || 500); }
// ข้อความที่ขึ้นต้นด้วย = + - @ จะถูกชีตตีเป็นสูตร — นำหน้าด้วย ' ให้เก็บเป็นข้อความธรรมดา
function ws_cell_(v) { const s = String(v == null ? '' : v); return /^[=+\-@]/.test(s) ? "'" + s : s; }

// ห้องที่ครูคนนี้สอน (เทอมที่ active) พร้อมข้อมูลวิชา
function ws_mySections_(ss, user) {
  const rd = n => sheetToObjects(getOrCreateSheet(ss, n, GR_HEADERS[n]));
  const sems = rd('Semesters');
  const active = sems.filter(s => String(s.status).toLowerCase() === 'active')[0];
  const subjectMap = toMap(rd('Subjects'), 'subjectId');
  const teachers = rd('CourseTeachers');
  const all = rd('CourseSections').filter(s => s.status === 'active' && (!active || s.semesterId === active.semesterId));
  const owner = user.role === 'owner';
  const mine = new Set(owner ? all.map(s => s.courseSectionId)
    : teachers.filter(r => r.memberId === user.memberId || r.memberId === user.email).map(r => r.courseSectionId));
  const counts = {};
  rd('CourseStudents').forEach(r => { if (r.active !== 'false') counts[r.courseSectionId] = (counts[r.courseSectionId] || 0) + 1; });
  return all.filter(s => mine.has(s.courseSectionId)).map(s => {
    const sub = subjectMap[s.subjectId] || {};
    return {
      courseSectionId: s.courseSectionId, sectionName: s.sectionName, subjectId: s.subjectId,
      subjectCode: sub.subjectCode || '', subjectName: sub.subjectName || '',
      gradeLevel: sub.defaultGradeLevel || '', studentCount: counts[s.courseSectionId] || 0
    };
  });
}

function ws_subjectsOf_(sections) {
  const seen = {}, out = [];
  sections.forEach(s => {
    if (seen[s.subjectId]) return;
    seen[s.subjectId] = true;
    out.push({ subjectId: s.subjectId, subjectCode: s.subjectCode, subjectName: s.subjectName, gradeLevel: s.gradeLevel });
  });
  return out.sort((a, b) => String(a.subjectCode).localeCompare(String(b.subjectCode)));
}

function ws_readSheet_(ss) {
  return getOrCreateSheet(ss, 'Worksheets', WS_HEADERS.Worksheets);
}

// หาแถวของใบงาน (คืนเลขแถวในชีต 1-based และออบเจ็กต์) — null ถ้าไม่เจอหรือถูกลบ
function ws_find_(sheet, worksheetId) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;
  const h = data[0].map(String);
  const idIdx = h.indexOf('worksheetId');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(worksheetId)) {
      const obj = {};
      h.forEach((k, j) => { obj[k] = data[i][j] === null || data[i][j] === undefined ? '' : data[i][j]; });
      if (String(obj.status) === 'deleted') return null;
      return { row: i + 1, headers: h, obj: obj };
    }
  }
  return null;
}

// สิทธิ์: เจ้าของใบงาน, owner ระบบ, หรือครูที่สอนวิชานั้นอยู่
function ws_canAccess_(obj, user, mySubjectIds) {
  if (user.role === 'owner') return true;
  if (String(obj.ownerId) === String(user.memberId) || String(obj.ownerId) === String(user.email)) return true;
  return mySubjectIds.indexOf(String(obj.subjectId)) >= 0;
}

// ตรวจและทำความสะอาดเนื้อหา — คืน { blocks, total } ; throw ถ้าโครงสร้างผิด
function ws_cleanContent_(raw) {
  let blocks = raw;
  if (typeof raw === 'string') { try { blocks = JSON.parse(raw); } catch (e) { throw new Error('เนื้อหาใบงานไม่ถูกต้อง'); } }
  if (!Array.isArray(blocks)) throw new Error('เนื้อหาใบงานไม่ถูกต้อง');
  if (blocks.length > WS_MAX_BLOCKS) throw new Error('ใบงานยาวเกินไป (สูงสุด ' + WS_MAX_BLOCKS + ' บล็อก)');
  const out = [];
  let total = 0;
  blocks.forEach(b => {
    if (!b || WS_BLOCK_TYPES.indexOf(b.type) < 0) throw new Error('ชนิดบล็อกไม่รู้จัก');
    const o = { id: ws_str_(b.id || ws_id_('b_', 8), 40), type: b.type };
    if (b.type === 'heading' || b.type === 'text') {
      o.text = ws_str_(b.text, 2000);
    } else {
      o.text = ws_str_(b.text, 2000);
      const pts = Number(b.points);
      o.points = isFinite(pts) && pts >= 0 ? Math.round(pts * 100) / 100 : 0;
      total += o.points;
      if (b.type === 'mcq') {
        o.options = (Array.isArray(b.options) ? b.options : []).slice(0, 10).map(x => ws_str_(x, 300));
        const c = Number(b.correct);
        o.correct = isFinite(c) && c >= 0 && c < o.options.length ? c : -1;
      } else if (b.type === 'tf') {
        o.correct = b.correct === true || b.correct === false ? b.correct : null;
      } else if (b.type === 'fill') {
        o.answers = (Array.isArray(b.answers) ? b.answers : []).slice(0, 20).map(x => ws_str_(x, 200));
      } else if (b.type === 'match') {
        o.left = (Array.isArray(b.left) ? b.left : []).slice(0, 20).map(x => ws_str_(x, 300));
        o.right = (Array.isArray(b.right) ? b.right : []).slice(0, 20).map(x => ws_str_(x, 300));
        o.key = (Array.isArray(b.key) ? b.key : []).slice(0, 20).map(x => { const n = Number(x); return isFinite(n) ? n : -1; });
      } else if (b.type === 'essay') {
        const ln = Number(b.lines);
        o.lines = isFinite(ln) ? Math.max(1, Math.min(30, Math.round(ln))) : 4;
        o.answer = ws_str_(b.answer, 1000);
      } else if (b.type === 'table') {
        const r = Math.max(1, Math.min(30, Math.round(Number(b.rows) || 3)));
        const c = Math.max(1, Math.min(8, Math.round(Number(b.cols) || 3)));
        o.rows = r; o.cols = c;
        o.cells = (Array.isArray(b.cells) ? b.cells : []).slice(0, r).map(row => (Array.isArray(row) ? row : []).slice(0, c).map(x => ws_str_(x, 200)));
      }
    }
    out.push(o);
  });
  return { blocks: out, total: Math.round(total * 100) / 100 };
}

// ════════════════════════════════════════════════════════
// BOOTSTRAP — โหลดครั้งเดียวต่อหน้า: วิชา ห้อง รายการใบงาน และที่มอบหมายไปแล้ว
// ════════════════════════════════════════════════════════
function ws_bootstrap_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sections = ws_mySections_(ss, user);
  const subjects = ws_subjectsOf_(sections);
  const subjectIds = subjects.map(s => s.subjectId);
  const secMap = toMap(sections, 'courseSectionId');

  const wsRows = sheetToObjects(ws_readSheet_(ss)).filter(w => w.status !== 'deleted' && ws_canAccess_(w, user, subjectIds));
  const subMap = toMap(subjects, 'subjectId');

  const asgSheet = getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments);
  const wsIds = new Set(wsRows.map(w => w.worksheetId));
  const assigned = {};     // worksheetId -> [{assignmentId, courseSectionId, sectionName, dueDate, maxScore}]
  sheetToObjects(asgSheet).forEach(a => {
    if (!a.worksheetId || !wsIds.has(a.worksheetId)) return;
    const sec = secMap[a.courseSectionId];
    (assigned[a.worksheetId] = assigned[a.worksheetId] || []).push({
      assignmentId: a.assignmentId, courseSectionId: a.courseSectionId,
      sectionName: sec ? sec.sectionName : '', dueDate: a.dueDate || '', maxScore: Number(a.maxScore || 0)
    });
  });

  const catRows = sheetToObjects(getOrCreateSheet(ss, 'ScoreCategories', GR_HEADERS.ScoreCategories));
  const cats = {};
  catRows.forEach(c => {
    if (!secMap[c.courseSectionId]) return;
    (cats[c.courseSectionId] = cats[c.courseSectionId] || []).push({ categoryId: c.categoryId, name: c.name, weight: Number(c.weight || 0), order: Number(c.order || 0) });
  });

  const worksheets = wsRows.map(w => {
    let n = 0;
    try { n = JSON.parse(w.content || '[]').filter(b => b.type !== 'heading' && b.type !== 'text').length; } catch (e) {}
    const sub = subMap[w.subjectId] || {};
    return {
      worksheetId: w.worksheetId, subjectId: w.subjectId, subjectCode: sub.subjectCode || '', subjectName: sub.subjectName || '',
      title: w.title, totalScore: Number(w.totalScore || 0), questionCount: n,
      updatedAt: w.updatedAt, assigned: assigned[w.worksheetId] || []
    };
  }).sort((a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt)));

  const termInfo = ws_termLabel_(ss);
  return { ok: true, user: { name: user.name, email: user.email }, subjects, sections, categories: cats, worksheets, termLabel: termInfo };
}

function ws_termLabel_(ss) {
  try {
    const sems = sheetToObjects(getOrCreateSheet(ss, 'Semesters', GR_HEADERS.Semesters));
    const sem = sems.filter(s => String(s.status).toLowerCase() === 'active')[0];
    if (!sem) return '';
    const years = sheetToObjects(getOrCreateSheet(ss, 'AcademicYears', ['academicYearId', 'year', 'startDate', 'endDate', 'status']));
    const y = years.filter(r => r.academicYearId === sem.academicYearId)[0];
    return 'ภาคเรียนที่ ' + sem.semester + (y ? '/' + y.year : '');
  } catch (e) { return ''; }
}

// ════════════════════════════════════════════════════════
// GET / SAVE / DELETE / DUPLICATE
// ════════════════════════════════════════════════════════
function ws_mySubjectIds_(ss, user) {
  return ws_subjectsOf_(ws_mySections_(ss, user)).map(s => s.subjectId);
}

function ws_get_(body, user) {
  if (!body.worksheetId) throw new Error('ต้องระบุ worksheetId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const f = ws_find_(ws_readSheet_(ss), body.worksheetId);
  if (!f) throw new Error('ไม่พบใบงาน');
  if (!ws_canAccess_(f.obj, user, ws_mySubjectIds_(ss, user))) throw new Error('ไม่มีสิทธิ์');
  let blocks = [];
  try { blocks = JSON.parse(f.obj.content || '[]'); } catch (e) {}
  return {
    ok: true,
    worksheet: {
      worksheetId: f.obj.worksheetId, subjectId: f.obj.subjectId, title: f.obj.title, instructions: f.obj.instructions,
      blocks: blocks, totalScore: Number(f.obj.totalScore || 0), updatedAt: f.obj.updatedAt
    }
  };
}

function ws_save_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ws_readSheet_(ss);
  const mySubjects = ws_mySubjectIds_(ss, user);
  const title = ws_str_(body.title, 200).trim();
  const subjectId = ws_str_(body.subjectId, 60);
  if (!title) throw new Error('กรุณาระบุชื่อใบงาน');
  if (!subjectId) throw new Error('กรุณาเลือกวิชา');
  if (user.role !== 'owner' && mySubjects.indexOf(subjectId) < 0) throw new Error('ไม่มีสิทธิ์ในวิชานี้');
  const clean = ws_cleanContent_(body.blocks || []);
  const json = JSON.stringify(clean.blocks);
  if (json.length > WS_MAX_CONTENT) throw new Error('เนื้อหาใบงานยาวเกินไป');
  const instructions = ws_str_(body.instructions, 1000);
  const now = new Date().toISOString();

  if (body.worksheetId) {
    const f = ws_find_(sheet, body.worksheetId);
    if (!f) throw new Error('ไม่พบใบงาน');
    if (!ws_canAccess_(f.obj, user, mySubjects)) throw new Error('ไม่มีสิทธิ์');
    const h = f.headers;
    const set = (k, v) => sheet.getRange(f.row, h.indexOf(k) + 1).setValue(v);
    set('subjectId', subjectId); set('title', ws_cell_(title)); set('instructions', ws_cell_(instructions));
    set('content', json); set('totalScore', clean.total); set('updatedAt', now);
    return { ok: true, worksheetId: f.obj.worksheetId, totalScore: clean.total, updatedAt: now };
  }

  const worksheetId = ws_id_('ws_', 12);
  sheet.appendRow([worksheetId, subjectId, ws_cell_(title), ws_cell_(instructions), json, clean.total, user.memberId, 'active', now, now]);
  return { ok: true, worksheetId: worksheetId, totalScore: clean.total, updatedAt: now, created: true };
}

function ws_delete_(body, user) {
  if (!body.worksheetId) throw new Error('ต้องระบุ worksheetId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ws_readSheet_(ss);
  const f = ws_find_(sheet, body.worksheetId);
  if (!f) return { ok: true };
  if (!ws_canAccess_(f.obj, user, ws_mySubjectIds_(ss, user))) throw new Error('ไม่มีสิทธิ์');
  // ลบแบบซ่อน (status=deleted) เพื่อไม่ให้ Assignment ที่อ้างถึงใบงานนี้หลุดอ้างอิง
  sheet.getRange(f.row, f.headers.indexOf('status') + 1).setValue('deleted');
  sheet.getRange(f.row, f.headers.indexOf('updatedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, deleted: body.worksheetId };
}

function ws_duplicate_(body, user) {
  if (!body.worksheetId) throw new Error('ต้องระบุ worksheetId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ws_readSheet_(ss);
  const f = ws_find_(sheet, body.worksheetId);
  if (!f) throw new Error('ไม่พบใบงาน');
  if (!ws_canAccess_(f.obj, user, ws_mySubjectIds_(ss, user))) throw new Error('ไม่มีสิทธิ์');
  const now = new Date().toISOString();
  const worksheetId = ws_id_('ws_', 12);
  const title = ws_str_('สำเนา ' + f.obj.title, 200);
  sheet.appendRow([worksheetId, f.obj.subjectId, ws_cell_(title), ws_cell_(f.obj.instructions), f.obj.content, f.obj.totalScore, user.memberId, 'active', now, now]);
  return { ok: true, worksheetId: worksheetId, title: title };
}

// ════════════════════════════════════════════════════════
// ASSIGN — มอบหมายให้หลายห้อง: สร้าง Assignment 1 แถวต่อห้อง
//  body: { worksheetId, courseSectionIds:[...], categoryName, dueDate }
//  ถ้าห้องไหนยังไม่มีหมวดชื่อนั้น: ไม่ใส่หมวด (งานจะอยู่ "ไม่ระบุหมวด" ในผลการเรียน) และแจ้งกลับ
//  มอบซ้ำห้องเดิมไม่ได้ (กันสร้างงานซ้ำ) — ห้องที่มีอยู่แล้วจะถูกข้ามและแจ้งกลับ
// ════════════════════════════════════════════════════════
function ws_assign_(body, user) {
  const ids = Array.isArray(body.courseSectionIds) ? body.courseSectionIds.map(String) : [];
  if (!body.worksheetId) throw new Error('ต้องระบุ worksheetId');
  if (!ids.length) throw new Error('กรุณาเลือกห้องอย่างน้อย 1 ห้อง');
  const dueDate = /^\d{4}-\d{2}-\d{2}$/.test(String(body.dueDate || '')) ? String(body.dueDate) : '';

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const wsSheet = ws_readSheet_(ss);
  const f = ws_find_(wsSheet, body.worksheetId);
  if (!f) throw new Error('ไม่พบใบงาน');
  const sections = ws_mySections_(ss, user);
  const subjectIds = ws_subjectsOf_(sections).map(s => s.subjectId);
  if (!ws_canAccess_(f.obj, user, subjectIds)) throw new Error('ไม่มีสิทธิ์');
  const total = Number(f.obj.totalScore || 0);
  if (!(total > 0)) throw new Error('ใบงานนี้ยังไม่มีคะแนนรวม — ใส่คะแนนในแต่ละข้อก่อนมอบหมาย');

  const secMap = toMap(sections, 'courseSectionId');
  const targets = [];
  ids.forEach(id => {
    const s = secMap[id];
    if (!s) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง: ' + id);
    if (String(s.subjectId) !== String(f.obj.subjectId)) throw new Error('ห้อง ' + s.sectionName + ' ไม่ใช่วิชาเดียวกับใบงาน');
    targets.push(s);
  });

  const asgSheet = getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments);
  const head = gr_ensureCountCol_(asgSheet);
  if (head.indexOf('worksheetId') < 0) throw new Error('ยังไม่ได้รัน migrateWorksheetSchema ใน Apps Script');
  const countScore = !(body.countScore === false || String(body.countScore).toLowerCase() === 'false');

  const existing = sheetToObjects(asgSheet).filter(a => a.worksheetId === body.worksheetId);
  const already = new Set(existing.map(a => a.courseSectionId));

  const catRows = sheetToObjects(getOrCreateSheet(ss, 'ScoreCategories', GR_HEADERS.ScoreCategories));
  const catName = String(body.categoryName || '').trim();
  const now = new Date().toISOString();
  const created = [], skipped = [], noCategory = [];
  const rows = [];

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
    row.title = ws_cell_(f.obj.title); row.maxScore = total; row.type = 'worksheet'; row.dueDate = dueDate;
    row.createdAt = now; row.targetSections = JSON.stringify([s.courseSectionId]); row.worksheetId = body.worksheetId;
    if (!countScore) row.countScore = false;
    rows.push(head.map(h => row[h] === undefined ? '' : row[h]));
    created.push({ assignmentId: assignmentId, courseSectionId: s.courseSectionId, sectionName: s.sectionName });
  });

  if (rows.length) asgSheet.getRange(asgSheet.getLastRow() + 1, 1, rows.length, head.length).setValues(rows);
  return { ok: true, created: created, skipped: skipped, noCategory: noCategory, maxScore: total };
}

// ════════════════════════════════════════════════════════
// CHECK — หน้าตรวจใบงาน (เฟส 2)
//  body: { worksheetId, courseSectionId?, studentToken? }
//   - ไม่ส่ง courseSectionId = เปิดห้องแรกที่มอบหมาย
//   - ส่ง studentToken (จาก QR รายคน) แล้วไม่ส่งห้อง = เลือกห้องที่นักเรียนคนนั้นอยู่ให้เอง
//  คืนรายชื่อห้องที่มอบหมาย (พร้อมจำนวนที่ตรวจแล้ว) + รายชื่อนักเรียนและคะแนนของห้องที่เลือก
//  การบันทึกคะแนนใช้ saveScoresBatch เดิม (คะแนนเข้าสมุดคะแนนทันที)
// ════════════════════════════════════════════════════════
function ws_check_(body, user) {
  if (!body.worksheetId) throw new Error('ต้องระบุ worksheetId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const f = ws_find_(ws_readSheet_(ss), body.worksheetId);
  if (!f) throw new Error('ไม่พบใบงาน');
  const sections = ws_mySections_(ss, user);
  if (!ws_canAccess_(f.obj, user, ws_subjectsOf_(sections).map(s => s.subjectId))) throw new Error('ไม่มีสิทธิ์');
  const secMap = toMap(sections, 'courseSectionId');
  const worksheet = { worksheetId: f.obj.worksheetId, title: f.obj.title, totalScore: Number(f.obj.totalScore || 0) };

  const asgs = [];
  const seenSec = {};
  sheetToObjects(getOrCreateSheet(ss, 'Assignments', WS_HEADERS.Assignments)).forEach(a => {
    if (a.worksheetId !== body.worksheetId || !secMap[a.courseSectionId] || seenSec[a.courseSectionId]) return;
    seenSec[a.courseSectionId] = true; asgs.push(a);
  });
  if (!asgs.length) return { ok: true, worksheet, rooms: [], courseSectionId: '', students: [] };

  const csAll = sheetToObjects(getOrCreateSheet(ss, 'CourseStudents', GR_HEADERS.CourseStudents)).filter(r => r.active !== 'false');
  const stuMap = toMap(sheetToObjects(getOrCreateSheet(ss, 'Students', GR_HEADERS.Students)), 'studentId');
  const asgIds = new Set(asgs.map(a => a.assignmentId));
  const scoreMap = {};
  sheetToObjects(getOrCreateSheet(ss, 'Scores', GR_HEADERS.Scores)).forEach(r => {
    if (asgIds.has(r.assignmentId) && r.score !== '') scoreMap[r.assignmentId + '_' + r.studentId] = Number(r.score);
  });

  const rooms = asgs.map(a => {
    const roster = csAll.filter(r => r.courseSectionId === a.courseSectionId);
    return {
      courseSectionId: a.courseSectionId, sectionName: secMap[a.courseSectionId].sectionName, assignmentId: a.assignmentId,
      maxScore: Number(a.maxScore || 0), dueDate: a.dueDate || '', studentCount: roster.length,
      graded: roster.filter(r => scoreMap[a.assignmentId + '_' + r.studentId] !== undefined).length
    };
  }).sort((a, b) => a.sectionName.localeCompare(b.sectionName, 'th', { numeric: true }));

  let sectionId = rooms.some(r => r.courseSectionId === body.courseSectionId) ? body.courseSectionId : '';
  let focusStudentId = '';
  if (!sectionId && body.studentToken) {
    const tok = String(body.studentToken);
    const stu = Object.keys(stuMap).map(k => stuMap[k]).filter(s => s.qrToken && s.qrToken === tok)[0];
    if (!stu) throw new Error('ไม่พบนักเรียนจาก QR นี้');
    const cs = csAll.filter(r => r.studentId === stu.studentId && rooms.some(x => x.courseSectionId === r.courseSectionId))[0];
    if (!cs) throw new Error('นักเรียนคนนี้ไม่ได้อยู่ในห้องที่มอบหมายใบงานนี้');
    sectionId = cs.courseSectionId; focusStudentId = stu.studentId;
  }
  if (!sectionId) sectionId = rooms[0].courseSectionId;
  const room = rooms.filter(r => r.courseSectionId === sectionId)[0];

  const students = csAll.filter(r => r.courseSectionId === sectionId).map(r => {
    const st = stuMap[r.studentId] || {};
    const k = room.assignmentId + '_' + r.studentId;
    return {
      studentId: r.studentId, number: r.studentNumber || '', name: ((st.prefix || '') + (st.firstName || '') + ' ' + (st.lastName || '')).trim(),
      nickname: st.nickname || '', qrToken: st.qrToken || '', score: scoreMap[k] === undefined ? null : scoreMap[k]
    };
  }).sort((a, b) => Number(a.number) - Number(b.number));

  return { ok: true, worksheet, rooms, courseSectionId: sectionId, assignmentId: room.assignmentId, maxScore: room.maxScore, students, focusStudentId };
}

// ════════════════════════════════════════════════════════
// ROSTER — รายชื่อพร้อม QR token สำหรับพิมพ์ใบงานรายคน
//  body: { worksheetId, courseSectionIds:[...] }  (ต้องเป็นห้องของวิชาเดียวกับใบงาน และครูสอนอยู่)
// ════════════════════════════════════════════════════════
function ws_roster_(body, user) {
  const ids = Array.isArray(body.courseSectionIds) ? body.courseSectionIds.map(String) : [];
  if (!body.worksheetId) throw new Error('ต้องระบุ worksheetId');
  if (!ids.length) throw new Error('กรุณาเลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const f = ws_find_(ws_readSheet_(ss), body.worksheetId);
  if (!f) throw new Error('ไม่พบใบงาน');
  const sections = ws_mySections_(ss, user);
  if (!ws_canAccess_(f.obj, user, ws_subjectsOf_(sections).map(s => s.subjectId))) throw new Error('ไม่มีสิทธิ์');
  const secMap = toMap(sections, 'courseSectionId');
  ids.forEach(id => {
    if (!secMap[id]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง: ' + id);
    if (String(secMap[id].subjectId) !== String(f.obj.subjectId)) throw new Error('ห้อง ' + secMap[id].sectionName + ' ไม่ใช่วิชาเดียวกับใบงาน');
  });
  const csAll = sheetToObjects(getOrCreateSheet(ss, 'CourseStudents', GR_HEADERS.CourseStudents)).filter(r => r.active !== 'false');
  const stuMap = toMap(sheetToObjects(getOrCreateSheet(ss, 'Students', GR_HEADERS.Students)), 'studentId');
  const out = ids.map(id => ({
    courseSectionId: id, sectionName: secMap[id].sectionName,
    students: csAll.filter(r => r.courseSectionId === id).map(r => {
      const st = stuMap[r.studentId] || {};
      return { studentId: r.studentId, number: r.studentNumber || '', name: ((st.prefix || '') + (st.firstName || '') + ' ' + (st.lastName || '')).trim(), qrToken: st.qrToken || '' };
    }).sort((a, b) => Number(a.number) - Number(b.number))
  }));
  return { ok: true, sections: out };
}
