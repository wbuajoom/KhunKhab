// Grades.gs — ระบบตัดเกรด (เกรด 0–4 / ผ-มผ / ร / มส) รายวิชา และรายบุคคลทุกวิชา
//
// วิธีติดตั้ง:
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Grades วางโค้ดนี้ทั้งไฟล์
//  2. Code.gs (doPost) เพิ่มบรรทัดนี้ (ต่อจากบรรทัด getBootstrap):
//       if (GR_ACTIONS.indexOf(action) >= 0) return respond(gradesApi(action, body, user));
//  3. เลือกฟังก์ชัน migrateGradingSchema แล้วกด Run หนึ่งครั้ง (รันซ้ำได้ ไม่ทำซ้ำ/ไม่ลบข้อมูล)
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// กติกาการคำนวณ
//  - คะแนนรวมเป็นจำนวนเต็ม (ปัดครึ่งขึ้น) แล้วจึงหาเกรด — ตัวเลขที่เห็นคือตัวเลขที่ใช้ตัดเกรด
//  - เกรดแสดงเป็นตัวเลข 0 / 1 / 1.5 / 2 / 2.5 / 3 / 3.5 / 4 ; ค่าเฉลี่ยรายวิชาและ GPA แสดง 2 ตำแหน่ง
//  - วิชา passfail (กลุ่มพัฒนาผู้เรียน): ผ = คะแนนถึงเกณฑ์ และเวลาเรียนถึงเกณฑ์ ; ไม่เช่นนั้น มผ
//  - ร / มส / ผ / มผ ที่ครูกำหนดเอง (GradeOverrides) มีผลเหนือค่าที่คำนวณ ; มส ระบบแค่เสนอชื่อ ไม่ตัดเอง
//  - GPA รวม = Σ(เกรด × หน่วยกิต) / Σหน่วยกิต เฉพาะวิชาเกรดที่มีผลเกรดแล้ว (ไม่รวม ร, มส, ผ/มผ)

const GR_TZ = 'Asia/Bangkok';
const GR_ACTIONS = ['getGradeReport', 'getSubjectGradeStats', 'getStudentGradeBook', 'saveGradeOverride', 'saveSectionGradeSettings', 'saveSubjectGrading', 'updateAssignment', 'updateScoreCategory'];
const GR_DEFAULT_SCHEME = [
  { minScore: 80, gp: 4 }, { minScore: 75, gp: 3.5 }, { minScore: 70, gp: 3 }, { minScore: 65, gp: 2.5 },
  { minScore: 60, gp: 2 }, { minScore: 55, gp: 1.5 }, { minScore: 50, gp: 1 }, { minScore: 0, gp: 0 }
];
const GR_DEFAULTS = { passMin: 50, attendanceMinPct: 80, countLeaveAsAttended: false, rounding: 'integer' };
const GR_MS_MIN_SESSIONS = 5;                      // ต้องมีข้อมูลเช็กชื่ออย่างน้อยกี่คาบถึงเสนอ มส
const GR_OVERRIDE_STATUSES = ['ร', 'มส', 'ผ', 'มผ'];

const GR_HEADERS = {
  CourseTeachers: ['courseTeacherId','courseSectionId','memberId','role'],
  CourseSections: ['courseSectionId','subjectId','semesterId','academicYearId','classroomId','sectionName','status','createdAt'],
  Semesters: ['semesterId','academicYearId','semester','startDate','endDate','status'],
  Subjects: ['subjectId','subjectCode','subjectName','subjectType','defaultGradeLevel','credit','defaultHoursPerWeek','active','gradingType'],
  CourseStudents: ['courseStudentId','courseSectionId','studentId','enrollmentId','studentNumber','active'],
  Students: ['studentId','schoolStudentId','firstName','lastName','nickname','gender','birthDate','phone','parentPhone','qrToken','active','createdAt'],
  Enrollments: ['enrollmentId','studentId','classroomId','academicYearId','studentNumber','status','createdAt'],
  Classrooms: ['classroomId','gradeLevel','room','displayName','advisorId','academicYearId','active'],
  Assignments: ['assignmentId','courseSectionId','scoreCategoryId','title','maxScore','type','dueDate','createdAt','targetSections'],
  Scores: ['scoreId','assignmentId','studentId','score','updatedAt','updatedBy'],
  ScoreCategories: ['categoryId','courseSectionId','name','weight','order','createdAt'],
  GradeSchemes: ['schemeId','courseSectionId','grade','gradePoint','minScore','updatedAt'],
  AttendanceSessions: ['sessionId','courseSectionId','date','createdBy','createdAt'],
  AttendanceRecords: ['recordId','sessionId','studentId','status','method','note','updatedAt'],
  SectionGradeSettings: ['courseSectionId','passMin','attendanceMinPct','countLeaveAsAttended','rounding','updatedAt'],
  GradeOverrides: ['overrideId','courseSectionId','studentId','status','reason','updatedBy','updatedAt']
};

// วิชาที่ตั้งเป็น ผ/มผ ตอน migrate (ตั้งเมื่อช่อง gradingType ยังว่างเท่านั้น)
const GR_PASSFAIL_SUBJECT_IDS = ['sub_club', 'sub_scout', 'sub_honor'];

// ════════════════════════════════════════════════════════
// MIGRATION — รันครั้งเดียวจาก Apps Script editor (รันซ้ำได้)
// ════════════════════════════════════════════════════════
function migrateGradingSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const log = [];

  // 1) Assignments: ปรับหัวคอลัมน์ให้ครบและเรียงตามที่ createAssignment เขียน (appendRow ตามตำแหน่ง)
  const asg = ss.getSheetByName('Assignments');
  if (!asg) { getOrCreateSheet(ss, 'Assignments', GR_HEADERS.Assignments); log.push('สร้างชีต Assignments'); }
  else {
    const want = GR_HEADERS.Assignments;
    const vals = asg.getDataRange().getValues();
    const have = vals[0].map(String);
    if (have.join('|') !== want.join('|')) {
      const rows = vals.slice(1).filter(r => r.some(c => c !== '')).map(r => want.map(h => { const i = have.indexOf(h); return i >= 0 ? r[i] : ''; }));
      if (asg.getMaxColumns() < want.length) asg.insertColumnsAfter(asg.getMaxColumns(), want.length - asg.getMaxColumns());
      asg.getRange(1, 1, 1, want.length).setValues([want]);
      if (rows.length) {
        const need = rows.length + 1 - asg.getMaxRows();
        if (need > 0) asg.insertRowsAfter(asg.getMaxRows(), need);
        asg.getRange(2, 1, rows.length, want.length).setValues(rows);
      }
      log.push('Assignments: ปรับหัวคอลัมน์เป็น ' + want.length + ' ช่อง (' + rows.length + ' แถวข้อมูล)');
    } else log.push('Assignments: หัวคอลัมน์ถูกต้องอยู่แล้ว');
  }

  // 2) Subjects: เพิ่ม gradingType และตั้ง ผ/มผ ให้วิชากลุ่มพัฒนาผู้เรียน
  const sub = getOrCreateSheet(ss, 'Subjects', GR_HEADERS.Subjects);
  let sv = sub.getDataRange().getValues();
  let gi = sv[0].map(String).indexOf('gradingType');
  if (gi < 0) {
    gi = sv[0].length;
    if (sub.getMaxColumns() < gi + 1) sub.insertColumnsAfter(sub.getMaxColumns(), 1);
    sub.getRange(1, gi + 1).setValue('gradingType');
    sv = sub.getDataRange().getValues();
    log.push('Subjects: เพิ่มคอลัมน์ gradingType');
  }
  const idIdx = sv[0].map(String).indexOf('subjectId');
  let setN = 0;
  for (let i = 1; i < sv.length; i++) {
    const cur = String(sv[i][gi] || '').trim();
    if (cur) continue;
    const pf = GR_PASSFAIL_SUBJECT_IDS.indexOf(String(sv[i][idIdx])) >= 0;
    sub.getRange(i + 1, gi + 1).setValue(pf ? 'passfail' : 'graded');
    if (pf) setN++;
  }
  log.push('Subjects: ตั้งค่า gradingType ครบทุกแถว (ผ/มผ ' + setN + ' วิชา)');

  // 3) ชีตใหม่
  ['SectionGradeSettings', 'GradeOverrides'].forEach(n => {
    if (!ss.getSheetByName(n)) { getOrCreateSheet(ss, n, GR_HEADERS[n]); log.push('สร้างชีต ' + n); }
  });
  Logger.log(log.join('\n'));
  return log;
}

// ════════════════════════════════════════════════════════
// DISPATCH
// ════════════════════════════════════════════════════════
function gradesApi(action, body, user) {
  body = body || {};
  if (action === 'getGradeReport')           return gr_sectionReport_(body, user);
  if (action === 'getSubjectGradeStats')     return gr_subjectStats_(body, user);
  if (action === 'getStudentGradeBook')      return gr_gradeBook_(body, user);
  if (action === 'saveGradeOverride')        return gr_saveOverride_(body, user);
  if (action === 'saveSectionGradeSettings') return gr_saveSettings_(body, user);
  if (action === 'saveSubjectGrading')       return gr_saveSubjectGrading_(body, user);
  if (action === 'updateAssignment')         return gr_updateAssignment_(body, user);
  if (action === 'updateScoreCategory')      return gr_updateCategory_(body, user);
  throw new Error('Unknown grades action: ' + action);
}

// ════════════════════════════════════════════════════════
// ASSIGNMENT — คอลัมน์ countScore และการแก้งานที่มอบหมายแล้ว
//  countScore: ค่าว่าง/TRUE = นับเข้าคะแนน (งานเดิมทั้งหมด) ; FALSE = ไม่นับ (ยังเก็บคะแนนไว้ แต่ไม่รวมในผลรวม/เกรด)
//  คอลัมน์นี้เพิ่มเองอัตโนมัติเมื่อใช้งานครั้งแรก หรือรัน migrateCountScore ครั้งเดียวจาก Apps Script editor ก็ได้
// ════════════════════════════════════════════════════════
function migrateCountScore() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const head = gr_ensureCountCol_(getOrCreateSheet(ss, 'Assignments', GR_HEADERS.Assignments));
  const log = ['Assignments: ' + head.length + ' คอลัมน์ (มี countScore แล้ว)'];
  Logger.log(log.join('\n'));
  return log;
}

// คืนหัวคอลัมน์ของ Assignments (เพิ่ม countScore ต่อท้ายถ้ายังไม่มี ไม่แตะข้อมูลเดิม)
function gr_ensureCountCol_(sheet) {
  const lc = sheet.getLastColumn();
  const head = sheet.getRange(1, 1, 1, lc).getValues()[0].map(String);
  if (head.indexOf('countScore') < 0) {
    if (sheet.getMaxColumns() < lc + 1) sheet.insertColumnsAfter(sheet.getMaxColumns(), 1);
    sheet.getRange(1, lc + 1).setValue('countScore');
    head.push('countScore');
  }
  return head;
}

// updateAssignment  body: { assignmentId, countScore?, scoreCategoryId?, dueDate?, title?, maxScore?, allRooms? }
//  - allRooms (ใช้กับ countScore เท่านั้น): ใช้ค่าเดียวกันกับงานของใบงาน/ข้อสอบเดียวกันในทุกห้องที่ครูมีสิทธิ์
//  - งานที่มาจากใบงาน/ข้อสอบ แก้ชื่อและคะแนนเต็มที่นี่ไม่ได้ (ต้องแก้ที่ต้นทาง)
function gr_updateAssignment_(body, user) {
  const id = String(body.assignmentId || '');
  if (!id) throw new Error('ต้องระบุ assignmentId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Assignments');
  if (!sheet) throw new Error('ไม่พบชีต Assignments');
  const teachers = sheetToObjects(getOrCreateSheet(ss, 'CourseTeachers', GR_HEADERS.CourseTeachers));
  return ex_lock_(function () {
    const head = gr_ensureCountCol_(sheet);
    const data = sheet.getDataRange().getValues();
    const col = n => head.indexOf(n);
    const idC = col('assignmentId'), secC = col('courseSectionId');
    let ri = -1;
    for (let i = 1; i < data.length; i++) if (String(data[i][idC]) === id) { ri = i; break; }
    if (ri < 0) throw new Error('ไม่พบงาน');
    const row = data[ri];
    if (!userHasAccessToSection(teachers, String(row[secC]), user)) throw new Error('ไม่มีสิทธิ์');
    const wsC = col('worksheetId'), exC = col('examId');
    const linked = (wsC >= 0 && String(row[wsC] || '') !== '') || (exC >= 0 && String(row[exC] || '') !== '');

    const sets = {};                                                          // ชื่อคอลัมน์ → ค่าใหม่ (ของแถวนี้)
    if (body.title !== undefined || body.maxScore !== undefined) {
      if (linked) throw new Error('งานนี้มาจากใบงาน/ข้อสอบ — แก้ชื่อและคะแนนเต็มที่ใบงาน/ข้อสอบ');
      if (body.title !== undefined) {
        const t = String(body.title).trim();
        if (!t) throw new Error('กรุณาใส่ชื่องาน');
        sets.title = t.slice(0, 200);
      }
      if (body.maxScore !== undefined) {
        const m = Number(body.maxScore);
        if (!(m > 0) || m > 10000) throw new Error('คะแนนเต็มไม่ถูกต้อง');
        sets.maxScore = m;
      }
    }
    if (body.dueDate !== undefined) {
      const d = String(body.dueDate || '');
      if (d && !/^\d{4}-\d{2}-\d{2}$/.test(d)) throw new Error('วันที่ไม่ถูกต้อง');
      sets.dueDate = d;
    }
    if (body.scoreCategoryId !== undefined) {
      const cid = String(body.scoreCategoryId || '');
      if (cid) {
        // งานที่ใช้หลายห้อง: เลือกหมวดจากห้องไหนที่ใช้งานนี้ก็ได้ ห้องอื่นจับคู่ตามชื่อหมวด
        const tsC = col('targetSections');
        const rooms = parseTargetSections(tsC >= 0 ? row[tsC] : '', String(row[secC]));
        const ok = sheetToObjects(getOrCreateSheet(ss, 'ScoreCategories', GR_HEADERS.ScoreCategories))
          .some(c => c.categoryId === cid && rooms.indexOf(c.courseSectionId) >= 0 && userHasAccessToSection(teachers, c.courseSectionId, user));
        if (!ok) throw new Error('ไม่พบหมวดคะแนนนี้ในห้องนี้');
      }
      sets.scoreCategoryId = cid;
    }
    const hasCount = body.countScore !== undefined;
    const count = hasCount ? !(body.countScore === false || String(body.countScore).toLowerCase() === 'false') : null;
    if (!Object.keys(sets).length && !hasCount) throw new Error('ไม่มีข้อมูลที่จะแก้');

    const updated = [];
    const apply = (rowIdx, vals) => {
      Object.keys(vals).forEach(k => { if (col(k) >= 0) sheet.getRange(rowIdx + 1, col(k) + 1).setValue(vals[k]); });
    };
    if (Object.keys(sets).length) { apply(ri, sets); updated.push(id); }
    if (hasCount) {
      const targets = [ri];
      if (body.allRooms && linked) {
        const refC = (wsC >= 0 && String(row[wsC] || '') !== '') ? wsC : exC, ref = String(row[refC]);
        for (let i = 1; i < data.length; i++) {
          if (i !== ri && String(data[i][refC]) === ref && userHasAccessToSection(teachers, String(data[i][secC]), user)) targets.push(i);
        }
      }
      targets.forEach(i => { apply(i, { countScore: count }); if (updated.indexOf(String(data[i][idC])) < 0) updated.push(String(data[i][idC])); });
    }
    return { ok: true, updated: updated, countScore: count };
  });
}

// ════════════════════════════════════════════════════════
// HELPERS
// ════════════════════════════════════════════════════════
// แก้ชื่อ/น้ำหนักหมวดคะแนน — categoryId เดิม งานที่ผูกไว้จึงไม่หลุด
// alsoSections: ห้องอื่นที่จะแก้หมวด "ชื่อเดิมเดียวกัน" ไปพร้อมกัน
function gr_updateCategory_(body, user) {
  const id = String(body.categoryId || '');
  const name = String(body.name || '').trim().slice(0, 100);
  const weight = Number(body.weight);
  if (!id) throw new Error('ต้องระบุ categoryId');
  if (!name) throw new Error('ต้องระบุชื่อหมวด');
  if (!(weight > 0) || weight > 100) throw new Error('น้ำหนักต้องอยู่ระหว่าง 1–100');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('ScoreCategories');
  if (!sheet) throw new Error('ไม่พบหมวดคะแนน');
  const teachers = sheetToObjects(getOrCreateSheet(ss, 'CourseTeachers', GR_HEADERS.CourseTeachers));
  return gr_withLock_(function () {
    const data = sheet.getDataRange().getValues();
    const head = data[0];
    const idC = head.indexOf('categoryId'), secC = head.indexOf('courseSectionId'), nameC = head.indexOf('name'), wC = head.indexOf('weight');
    let ri = -1;
    for (let i = 1; i < data.length; i++) if (String(data[i][idC]) === id) { ri = i; break; }
    if (ri < 0) throw new Error('ไม่พบหมวดคะแนน');
    const secId = String(data[ri][secC]);
    if (!userHasAccessToSection(teachers, secId, user)) throw new Error('ไม่มีสิทธิ์');
    const oldName = String(data[ri][nameC]).trim();
    const taken = sec => data.some((r, i) => i > 0 && String(r[secC]) === sec && String(r[nameC]).trim() === name && String(r[nameC]).trim() !== oldName);
    if (taken(secId)) throw new Error('มีหมวดชื่อนี้อยู่แล้ว');
    const rows = [ri], updated = [], skipped = [];
    (Array.isArray(body.alsoSections) ? body.alsoSections.map(String) : []).forEach(sec => {
      if (sec === secId || !userHasAccessToSection(teachers, sec, user)) return;
      let found = -1;
      for (let i = 1; i < data.length; i++) if (String(data[i][secC]) === sec && String(data[i][nameC]).trim() === oldName) { found = i; break; }
      if (found < 0 || taken(sec)) { skipped.push(sec); return; }
      rows.push(found); updated.push(sec);
    });
    rows.forEach(i => {
      sheet.getRange(i + 1, nameC + 1).setValue(name);
      sheet.getRange(i + 1, wC + 1).setValue(weight);
    });
    return { ok: true, categoryId: id, name: name, weight: weight, updatedSections: updated, skippedSections: skipped };
  });
}

function gr_on_(v) { return String(v).toLowerCase() !== 'false'; }
function gr_round_(x) { return Math.floor(x + 0.5 + 1e-9); }                 // ปัดครึ่งขึ้น
function gr_fix2_(x) { return Math.round(x * 100 + 1e-9) / 100; }
function gr_num_(v) { const n = Number(v); return isFinite(n) ? n : NaN; }
function gr_gpText_(gp) { return String(gp); }                                // 4, 3.5, 3, 2.5, 2, 1.5, 1, 0

function gr_load_(ss, user) {
  const rd = n => sheetToObjects(getOrCreateSheet(ss, n, GR_HEADERS[n]));
  const teachers = rd('CourseTeachers');
  const sems = rd('Semesters');
  const active = sems.filter(s => String(s.status).toLowerCase() === 'active')[0];
  const subjectMap = toMap(rd('Subjects'), 'subjectId');
  const allSections = rd('CourseSections').filter(s => s.status === 'active' && (!active || s.semesterId === active.semesterId));
  const owner = user.role === 'owner';
  const mine = new Set(owner ? allSections.map(s => s.courseSectionId)
    : teachers.filter(r => r.memberId === user.memberId || r.memberId === user.email).map(r => r.courseSectionId));
  const sections = allSections.filter(s => mine.has(s.courseSectionId)).map(s => {
    const sub = subjectMap[s.subjectId] || {};
    const credit = gr_num_(sub.credit);
    return { courseSectionId: s.courseSectionId, sectionName: s.sectionName, subjectId: s.subjectId,
      subjectCode: sub.subjectCode || '', subjectName: sub.subjectName || '', credit: isFinite(credit) ? credit : 0,
      gradingType: sub.gradingType === 'passfail' ? 'passfail' : 'graded' };
  });
  return { rd: rd, sections: sections, activeYearId: active ? active.academicYearId : '' };
}

// สร้างดัชนีของข้อมูลที่ใช้คำนวณ (อ่านทุกชีตครั้งเดียว)
function gr_index_(L, sectionIds) {
  const ids = new Set(sectionIds);
  const I = { ids: ids };
  I.students = toMap(L.rd('Students'), 'studentId');
  I.roster = {};
  L.rd('CourseStudents').forEach(r => {
    if (!ids.has(r.courseSectionId) || !gr_on_(r.active)) return;
    const st = I.students[r.studentId];
    if (st && !gr_on_(st.active)) return;
    (I.roster[r.courseSectionId] = I.roster[r.courseSectionId] || []).push({ studentId: r.studentId, studentNumber: r.studentNumber || '', enrollmentId: r.enrollmentId || '' });
  });
  const allCats = L.rd('ScoreCategories');
  I.asg = {};
  L.rd('Assignments').forEach(a => {
    if (!gr_on_(a.countScore)) return;                                        // งานที่ตั้งเป็น "ไม่นับคะแนน" ไม่เข้าการคำนวณ (ค่าว่าง = นับ)
    parseTargetSections(a.targetSections, a.courseSectionId).forEach(sid => {
      if (ids.has(sid)) (I.asg[sid] = I.asg[sid] || []).push(Object.assign({}, a, { scoreCategoryId: gr_localCatId_(a.scoreCategoryId, sid, allCats) }));
    });
  });
  I.scores = {};                                                              // assignmentId → { studentId: number }
  L.rd('Scores').forEach(s => {
    if (s.score === '') return;
    const n = gr_num_(s.score); if (isNaN(n)) return;
    (I.scores[s.assignmentId] = I.scores[s.assignmentId] || {})[s.studentId] = n;
  });
  I.cats = {};
  allCats.forEach(c => { if (ids.has(c.courseSectionId)) (I.cats[c.courseSectionId] = I.cats[c.courseSectionId] || []).push(c); });
  Object.keys(I.cats).forEach(k => I.cats[k].sort((a, b) => Number(a.order || 999) - Number(b.order || 999)));
  I.scheme = {};
  L.rd('GradeSchemes').forEach(r => {
    if (!ids.has(r.courseSectionId)) return;
    const gp = gr_num_(r.gradePoint), min = gr_num_(r.minScore);
    if (isNaN(gp) || isNaN(min)) return;
    (I.scheme[r.courseSectionId] = I.scheme[r.courseSectionId] || []).push({ minScore: min, gp: gp });
  });
  I.settings = {};
  L.rd('SectionGradeSettings').forEach(r => { if (ids.has(r.courseSectionId)) I.settings[r.courseSectionId] = r; });
  I.over = {};
  L.rd('GradeOverrides').forEach(r => { if (ids.has(r.courseSectionId)) I.over[r.courseSectionId + '|' + r.studentId] = r; });
  I.sessions = {}; I.recs = {};
  const sessById = {};
  L.rd('AttendanceSessions').forEach(s => {
    if (!ids.has(s.courseSectionId)) return;
    (I.sessions[s.courseSectionId] = I.sessions[s.courseSectionId] || []).push(s);
    sessById[s.sessionId] = s;
  });
  L.rd('AttendanceRecords').forEach(r => {
    if (!sessById[r.sessionId]) return;
    (I.recs[r.sessionId] = I.recs[r.sessionId] || {})[r.studentId] = r.status;
  });
  return I;
}

// หมวดคะแนนเป็นของแต่ละห้อง แต่งานที่ใช้หลายห้องเก็บ categoryId ไว้ค่าเดียว
// คืน categoryId ของห้อง sectionId ที่ชื่อตรงกัน ('' = ห้องนี้ไม่มีหมวดชื่อนั้น)
function gr_localCatId_(categoryId, sectionId, cats) {
  if (!categoryId) return '';
  const src = cats.filter(c => c.categoryId === categoryId)[0];
  if (!src) return '';
  if (src.courseSectionId === sectionId) return categoryId;
  const name = String(src.name).trim();
  const local = cats.filter(c => c.courseSectionId === sectionId && String(c.name).trim() === name)[0];
  return local ? local.categoryId : '';
}

// ใช้จาก getScorebook ใน Code.gs
function gr_localCats_(ss, assignments, sectionId) {
  const cats = sheetToObjects(getOrCreateSheet(ss, 'ScoreCategories', GR_HEADERS.ScoreCategories));
  return assignments.map(a => Object.assign({}, a, { scoreCategoryId: gr_localCatId_(a.scoreCategoryId, sectionId, cats) }));
}

function gr_settingsOf_(I, secId) {
  const r = I.settings[secId] || {};
  const pm = gr_num_(r.passMin), am = gr_num_(r.attendanceMinPct);
  return {
    passMin: isFinite(pm) && r.passMin !== '' ? pm : GR_DEFAULTS.passMin,
    attendanceMinPct: isFinite(am) && r.attendanceMinPct !== '' ? am : GR_DEFAULTS.attendanceMinPct,
    countLeaveAsAttended: String(r.countLeaveAsAttended).toLowerCase() === 'true',
    rounding: r.rounding === 'none' ? 'none' : 'integer'
  };
}

function gr_gradeFor_(pct, scheme) {
  const sorted = scheme.slice().sort((a, b) => b.minScore - a.minScore);
  for (let i = 0; i < sorted.length; i++) if (pct >= sorted[i].minScore) return sorted[i].gp;
  return 0;
}

// คำนวณผลของ 1 กลุ่มเรียน
function gr_computeSection_(sec, I, opts) {
  const id = sec.courseSectionId, final = !!(opts && opts.final);
  const set = gr_settingsOf_(I, id);
  const scheme = (I.scheme[id] && I.scheme[id].length) ? I.scheme[id] : GR_DEFAULT_SCHEME;
  const stu = (I.roster[id] || []).slice().sort((a, b) => Number(a.studentNumber) - Number(b.studentNumber));
  const asgAll = (I.asg[id] || []).filter(a => gr_num_(a.maxScore) > 0);
  const cats = (I.cats[id] || []).map(c => ({ categoryId: c.categoryId, name: c.name, weight: Number(c.weight || 0) }));
  const hasCats = cats.length > 0;
  const catIds = new Set(cats.map(c => c.categoryId));
  const anyScored = a => !!I.scores[a.assignmentId] && Object.keys(I.scores[a.assignmentId]).length > 0;

  // งานที่นับ: โหมดระหว่างเทอม = เฉพาะงานที่มีคนได้คะแนนแล้ว ; โหมดตัดเกรด = ทุกงาน
  const counted = asgAll.filter(a => final || anyScored(a));
  const uncategorized = hasCats ? asgAll.filter(a => !catIds.has(a.scoreCategoryId)) : [];
  const byCat = {};
  if (hasCats) counted.forEach(a => { if (catIds.has(a.scoreCategoryId)) (byCat[a.scoreCategoryId] = byCat[a.scoreCategoryId] || []).push(a); });

  // เวลาเรียน
  const sessions = I.sessions[id] || [];
  const attOf = sid => {
    let att = 0, tot = 0, c = { present: 0, late: 0, absent: 0, leave: 0 };
    sessions.forEach(s => {
      const st = (I.recs[s.sessionId] || {})[sid];
      if (!st) return;
      tot++; if (c[st] !== undefined) c[st]++;
      if (st === 'present' || st === 'late' || (st === 'leave' && set.countLeaveAsAttended)) att++;
    });
    return { att: att, tot: tot, counts: c, pct: tot ? gr_round_(att * 100 / tot) : null };
  };

  const rows = stu.map(s => {
    const st = I.students[s.studentId] || {};
    // คะแนนต่อหมวด
    const catPct = {}; let wSum = 0, wAll = 0, acc = 0, rawSum = 0, rawMax = 0, missing = 0;
    counted.forEach(a => { if (I.scores[a.assignmentId] === undefined || I.scores[a.assignmentId][s.studentId] === undefined) missing++; });
    const sc = a => { const m = I.scores[a.assignmentId]; return m && m[s.studentId] !== undefined ? m[s.studentId] : 0; };
    if (hasCats) {
      cats.forEach(c => {
        wAll += c.weight;
        const list = byCat[c.categoryId] || [];
        if (!list.length) { catPct[c.categoryId] = null; return; }
        const sum = list.reduce((n, a) => n + sc(a), 0), max = list.reduce((n, a) => n + Number(a.maxScore), 0);
        const p = sum * 100 / max; catPct[c.categoryId] = p;
        acc += p * c.weight; wSum += c.weight;
      });
    } else {
      counted.forEach(a => { rawSum += sc(a); rawMax += Number(a.maxScore); });
    }
    let totalExact = null;
    if (hasCats) { const den = final ? wAll : wSum; if (den > 0 && wSum > 0) totalExact = acc / den; }
    else if (rawMax > 0) totalExact = rawSum * 100 / rawMax;
    const total = totalExact === null ? null : (set.rounding === 'none' ? Math.round(totalExact * 100) / 100 : gr_round_(totalExact));
    const catOut = {}; cats.forEach(c => { catOut[c.categoryId] = catPct[c.categoryId] === null || catPct[c.categoryId] === undefined ? null : gr_round_(catPct[c.categoryId]); });

    const at = attOf(s.studentId);
    const suggestMs = at.tot >= GR_MS_MIN_SESSIONS && at.pct < set.attendanceMinPct;
    const ov = I.over[id + '|' + s.studentId];
    const ovStatus = ov && GR_OVERRIDE_STATUSES.indexOf(ov.status) >= 0 ? ov.status : '';

    // ผลการเรียน
    let result;
    if (ovStatus) {
      result = { kind: 'status', display: ovStatus, gp: null, source: 'override' };
    } else if (total === null) {
      result = { kind: 'none', display: '–', gp: null, source: 'computed' };
    } else if (sec.gradingType === 'passfail') {
      const attOk = at.pct === null || at.pct >= set.attendanceMinPct;
      const pass = total >= set.passMin && attOk;
      result = { kind: 'passfail', display: pass ? 'ผ' : 'มผ', gp: null, pass: pass, source: 'computed' };
    } else {
      const gp = gr_gradeFor_(total, scheme);
      result = { kind: 'grade', display: gr_gpText_(gp), gp: gp, source: 'computed' };
    }
    return {
      studentId: s.studentId, schoolStudentId: st.schoolStudentId || '', name: ((st.firstName || '') + ' ' + (st.lastName || '')).trim(),
      studentNumber: s.studentNumber, enrollmentId: s.enrollmentId, cats: catOut, total: total, missing: missing,
      attPct: at.pct, attSessions: at.tot, att: at.counts, suggestMs: suggestMs,
      override: ovStatus ? { status: ovStatus, reason: ov.reason || '' } : null, result: result
    };
  });

  // คำเตือนก่อนตัดเกรด
  const warnings = [];
  const wTotal = cats.reduce((n, c) => n + c.weight, 0);
  if (!asgAll.length) warnings.push({ type: 'noAssignments', blocking: true, count: 0 });
  if (hasCats && Math.abs(wTotal - 100) > 0.001) warnings.push({ type: 'weightSum', blocking: true, count: wTotal });
  if (hasCats) {
    const empty = cats.filter(c => !asgAll.some(a => a.scoreCategoryId === c.categoryId));
    if (empty.length) warnings.push({ type: 'emptyCategory', blocking: true, count: empty.length, names: empty.map(c => c.name) });
  }
  if (uncategorized.length) warnings.push({ type: 'uncategorized', blocking: true, count: uncategorized.length, names: uncategorized.map(a => a.title) });
  const missingStu = rows.filter(r => r.missing > 0).length;
  if (missingStu) warnings.push({ type: 'unscored', blocking: false, count: missingStu });
  const msSuggest = rows.filter(r => r.suggestMs && !r.override).length;
  if (msSuggest) warnings.push({ type: 'suggestMs', blocking: false, count: msSuggest });

  return { section: sec, settings: set, scheme: scheme, categories: cats, assignmentCount: asgAll.length, countedAssignments: counted.length,
    final: final, students: rows, stats: gr_stats_(rows, sec), warnings: warnings, canFinalize: !warnings.some(w => w.blocking) };
}

function gr_emptyDist_() { return { '4': 0, '3.5': 0, '3': 0, '2.5': 0, '2': 0, '1.5': 0, '1': 0, '0': 0 }; }

function gr_stats_(rows, sec) {
  const st = { students: rows.length, scored: 0, graded: 0, avgGp: null, avgPct: null, maxPct: null, minPct: null, dist: gr_emptyDist_(),
    pass: 0, fail: 0, ro: 0, ms: 0, none: 0, suggestMs: 0, passRate: null };
  let gpSum = 0, pcts = [];
  rows.forEach(r => {
    const x = r.result;
    if (r.total !== null) pcts.push(r.total);
    if (x.kind === 'grade') { st.graded++; gpSum += x.gp; st.dist[String(x.gp)] = (st.dist[String(x.gp)] || 0) + 1; }
    else if (x.kind === 'passfail') { if (x.pass) st.pass++; else st.fail++; }
    else if (x.kind === 'status') { if (x.display === 'ร') st.ro++; else if (x.display === 'มส') st.ms++; else if (x.display === 'ผ') st.pass++; else if (x.display === 'มผ') st.fail++; }
    else st.none++;
    if (r.suggestMs && !r.override) st.suggestMs++;
  });
  if (st.graded) st.avgGp = gr_fix2_(gpSum / st.graded);
  st.scored = pcts.length;
  if (pcts.length) { st.avgPct = gr_round_(pcts.reduce((a, b) => a + b, 0) / pcts.length); st.maxPct = Math.max.apply(null, pcts); st.minPct = Math.min.apply(null, pcts); }
  if (sec.gradingType === 'graded' && st.graded) st.passRate = gr_round_((st.graded - st.dist['0']) * 100 / st.graded);
  if (sec.gradingType === 'passfail' && (st.pass + st.fail)) st.passRate = gr_round_(st.pass * 100 / (st.pass + st.fail));
  return st;
}

// ════════════════════════════════════════════════════════
// READ ACTIONS
// ════════════════════════════════════════════════════════
function gr_sectionReport_(body, user) {
  const secId = body.courseSectionId;
  if (!secId) throw new Error('ต้องระบุ courseSectionId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gr_load_(ss, user);
  const sec = L.sections.filter(s => s.courseSectionId === secId)[0];
  if (!sec) throw new Error('ไม่มีสิทธิ์');
  const I = gr_index_(L, [secId]);
  const out = gr_computeSection_(sec, I, { final: !!body.final });
  out.ok = true;
  return out;
}

function gr_subjectKey_(sec) { return sec.subjectCode || sec.subjectId || sec.courseSectionId; }

function gr_mergeStats_(list) {
  const t = { students: 0, scored: 0, graded: 0, avgGp: null, avgPct: null, maxPct: null, minPct: null, dist: gr_emptyDist_(), pass: 0, fail: 0, ro: 0, ms: 0, none: 0, suggestMs: 0, passRate: null };
  let gpSum = 0, pctSum = 0, pctN = 0;
  list.forEach(s => {
    t.students += s.students; t.scored += s.scored; t.graded += s.graded; t.pass += s.pass; t.fail += s.fail; t.ro += s.ro; t.ms += s.ms; t.none += s.none; t.suggestMs += s.suggestMs;
    Object.keys(t.dist).forEach(k => { t.dist[k] += s.dist[k] || 0; });
    if (s.avgGp !== null) gpSum += s.avgGp * s.graded;
    if (s.avgPct !== null) { pctSum += s.avgPct * s.scored; pctN += s.scored; }
    if (s.maxPct !== null) t.maxPct = t.maxPct === null ? s.maxPct : Math.max(t.maxPct, s.maxPct);
    if (s.minPct !== null) t.minPct = t.minPct === null ? s.minPct : Math.min(t.minPct, s.minPct);
  });
  if (t.graded) t.avgGp = gr_fix2_(Object.keys(t.dist).reduce((n, k) => n + Number(k) * t.dist[k], 0) / t.graded);
  if (pctN) t.avgPct = gr_round_(pctSum / pctN);
  return t;
}

function gr_subjectStats_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gr_load_(ss, user);
  const I = gr_index_(L, L.sections.map(s => s.courseSectionId));
  const subj = {}, order = [];
  L.sections.forEach(sec => {
    const r = gr_computeSection_(sec, I, { final: !!body.final });
    const k = gr_subjectKey_(sec);
    if (!subj[k]) { subj[k] = { key: k, subjectCode: sec.subjectCode, subjectName: sec.subjectName, credit: sec.credit, gradingType: sec.gradingType, rooms: [] }; order.push(k); }
    subj[k].rooms.push({ courseSectionId: sec.courseSectionId, sectionName: sec.sectionName, stats: r.stats, warnings: r.warnings, canFinalize: r.canFinalize });
  });
  const subjects = order.map(k => {
    const s = subj[k];
    s.stats = gr_mergeStats_(s.rooms.map(r => r.stats));
    if (s.gradingType === 'passfail' && (s.stats.pass + s.stats.fail)) s.stats.passRate = gr_round_(s.stats.pass * 100 / (s.stats.pass + s.stats.fail));
    if (s.gradingType === 'graded' && s.stats.graded) s.stats.passRate = gr_round_((s.stats.graded - s.stats.dist['0']) * 100 / s.stats.graded);
    s.canFinalize = s.rooms.every(r => r.canFinalize);
    return s;
  });
  return { ok: true, final: !!body.final, subjects: subjects };
}

// ตัดเกรดรายบุคคลทุกวิชา: นักเรียน × วิชา + GPA
function gr_gradeBook_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gr_load_(ss, user);
  const I = gr_index_(L, L.sections.map(s => s.courseSectionId));
  const classMap = toMap(L.rd('Classrooms'), 'classroomId');
  const enrMap = toMap(L.rd('Enrollments'), 'enrollmentId');
  const enrByStu = {};
  L.rd('Enrollments').forEach(e => { if (!L.activeYearId || e.academicYearId === L.activeYearId) enrByStu[e.studentId] = e; });

  const people = {}, reports = [];
  L.sections.forEach(sec => {
    const r = gr_computeSection_(sec, I, { final: !!body.final });
    reports.push({ sec: sec, rep: r });
    r.students.forEach(row => {
      if (!people[row.studentId]) {
        const enr = enrMap[row.enrollmentId] || enrByStu[row.studentId] || {};
        const cls = classMap[enr.classroomId] || {};
        people[row.studentId] = { studentId: row.studentId, schoolStudentId: row.schoolStudentId, name: row.name,
          classroom: cls.displayName || '', number: enr.studentNumber || row.studentNumber || '', results: {} };
      }
      people[row.studentId].results[sec.courseSectionId] = { display: row.result.display, kind: row.result.kind, gp: row.result.gp, source: row.result.source,
        total: row.total, attPct: row.attPct, missing: row.missing, suggestMs: row.suggestMs && !row.override, pass: row.result.pass };
    });
  });

  const subjects = L.sections.map(s => ({ courseSectionId: s.courseSectionId, sectionName: s.sectionName, subjectCode: s.subjectCode, subjectName: s.subjectName, credit: s.credit, gradingType: s.gradingType }));
  const secById = {}; L.sections.forEach(s => { secById[s.courseSectionId] = s; });
  const students = Object.keys(people).map(id => {
    const p = people[id];
    let w = 0, cr = 0, earned = 0, incomplete = false, ro = 0, ms = 0, mp = 0, activitiesPass = 0, activitiesFail = 0, suggest = 0, n = 0;
    Object.keys(p.results).forEach(secId => {
      const r = p.results[secId], sec = secById[secId];
      n++;
      if (r.suggestMs) suggest++;
      if (r.kind === 'status') {
        if (r.display === 'ร') ro++; else if (r.display === 'มส') ms++;
        else if (r.display === 'มผ') mp++; else if (r.display === 'ผ') activitiesPass++;
        if (sec.gradingType === 'graded') incomplete = true;
      } else if (r.kind === 'none') { incomplete = true; }
      else if (r.kind === 'passfail') { if (r.pass) activitiesPass++; else { mp++; activitiesFail++; } }
      else if (r.kind === 'grade' && sec.credit > 0) { w += r.gp * sec.credit; cr += sec.credit; if (r.gp > 0) earned += sec.credit; }
    });
    p.gpa = cr > 0 ? gr_fix2_(w / cr) : null;
    p.credits = cr; p.creditsEarned = earned; p.incomplete = incomplete || ro > 0 || ms > 0;
    p.counts = { subjects: n, ro: ro, ms: ms, mp: mp, activitiesPass: activitiesPass, suggestMs: suggest };
    return p;
  }).sort((a, b) => (a.classroom || '').localeCompare(b.classroom || '', 'th') || Number(a.number) - Number(b.number) || a.name.localeCompare(b.name, 'th'));
  return { ok: true, final: !!body.final, subjects: subjects, students: students, scopeNote: user.role === 'owner' ? 'all' : 'mine' };
}

// ════════════════════════════════════════════════════════
// WRITE ACTIONS
// ════════════════════════════════════════════════════════
function gr_assertAccess_(L, secId) {
  if (!L.sections.some(s => s.courseSectionId === secId)) throw new Error('ไม่มีสิทธิ์');
}

function gr_upsert_(sheet, keyCols, keyVals, record) {
  const data = sheet.getDataRange().getValues();
  const head = data[0].map(String);
  const idx = keyCols.map(c => head.indexOf(c));
  let row = -1;
  for (let i = 1; i < data.length; i++) {
    if (idx.every((ci, k) => String(data[i][ci]) === String(keyVals[k]))) { row = i + 1; break; }
  }
  const values = head.map(h => record[h] === undefined ? '' : record[h]);
  if (row > 0) {
    const old = data[row - 1];
    sheet.getRange(row, 1, 1, head.length).setValues([head.map((h, i) => record[h] === undefined ? old[i] : record[h])]);
    return 'updated';
  }
  sheet.appendRow(values);
  return 'created';
}

function gr_withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function gr_saveOverride_(body, user) {
  const secId = body.courseSectionId, stuId = body.studentId;
  const status = String(body.status || '').trim();
  if (!secId || !stuId) throw new Error('ข้อมูลไม่ครบ');
  if (status && GR_OVERRIDE_STATUSES.indexOf(status) < 0) throw new Error('สถานะต้องเป็น ร, มส, ผ หรือ มผ');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gr_load_(ss, user);
  gr_assertAccess_(L, secId);
  return gr_withLock_(() => {
    const sh = getOrCreateSheet(ss, 'GradeOverrides', GR_HEADERS.GradeOverrides);
    const now = new Date().toISOString();
    const key = secId + '|' + stuId;
    if (!status) {                                               // ล้างสถานะ = ใส่ค่าว่าง (ไม่ลบแถว เพื่อเก็บประวัติผู้แก้ไขล่าสุด)
      const r = gr_upsert_(sh, ['courseSectionId', 'studentId'], [secId, stuId], { courseSectionId: secId, studentId: stuId, status: '', reason: '', updatedBy: user.memberId || user.email || '', updatedAt: now });
      return { ok: true, cleared: true, result: r };
    }
    const r = gr_upsert_(sh, ['courseSectionId', 'studentId'], [secId, stuId], {
      overrideId: 'gov_' + Utilities.getUuid().replace(/-/g, '').substring(0, 10), courseSectionId: secId, studentId: stuId,
      status: status, reason: String(body.reason || '').slice(0, 200), updatedBy: user.memberId || user.email || '', updatedAt: now });
    return { ok: true, status: status, result: r };
  });
}

function gr_saveSettings_(body, user) {
  const secId = body.courseSectionId;
  if (!secId) throw new Error('ต้องระบุ courseSectionId');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gr_load_(ss, user);
  gr_assertAccess_(L, secId);
  const pm = Number(body.passMin), am = Number(body.attendanceMinPct);
  if (!(pm >= 0 && pm <= 100)) throw new Error('เกณฑ์ผ่านต้องอยู่ระหว่าง 0–100');
  if (!(am >= 0 && am <= 100)) throw new Error('เกณฑ์เวลาเรียนต้องอยู่ระหว่าง 0–100');
  const rounding = body.rounding === 'none' ? 'none' : 'integer';
  return gr_withLock_(() => {
    const sh = getOrCreateSheet(ss, 'SectionGradeSettings', GR_HEADERS.SectionGradeSettings);
    gr_upsert_(sh, ['courseSectionId'], [secId], { courseSectionId: secId, passMin: pm, attendanceMinPct: am,
      countLeaveAsAttended: body.countLeaveAsAttended ? 'true' : 'false', rounding: rounding, updatedAt: new Date().toISOString() });
    return { ok: true };
  });
}

function gr_saveSubjectGrading_(body, user) {
  const subjectId = body.subjectId, type = body.gradingType;
  if (!subjectId || (type !== 'graded' && type !== 'passfail')) throw new Error('ข้อมูลไม่ครบ');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gr_load_(ss, user);
  if (user.role !== 'owner' && !L.sections.some(s => s.subjectId === subjectId)) throw new Error('ไม่มีสิทธิ์');
  return gr_withLock_(() => {
    const sh = getOrCreateSheet(ss, 'Subjects', GR_HEADERS.Subjects);
    const data = sh.getDataRange().getValues();
    const head = data[0].map(String);
    let gi = head.indexOf('gradingType');
    if (gi < 0) throw new Error('ยังไม่ได้รัน migrateGradingSchema');
    const ii = head.indexOf('subjectId');
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][ii]) === String(subjectId)) { sh.getRange(i + 1, gi + 1).setValue(type); return { ok: true, subjectId: subjectId, gradingType: type }; }
    }
    throw new Error('ไม่พบวิชา');
  });
}
