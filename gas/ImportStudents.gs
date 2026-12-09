// ImportStudents.gs — นำเข้านักเรียนพร้อมห้องเรียนและเลขที่ (v2)
//
// วิธีติดตั้ง (ทำครั้งเดียว):
//  1. ใน Apps Script เพิ่มไฟล์ใหม่ชื่อ ImportStudents แล้ววางโค้ดนี้ทั้งไฟล์
//  2. ใน Code.gs (doPost) เปลี่ยนบรรทัด
//       if (action === 'importStudents') return respond(importStudents(body, user));
//     เป็น
//       if (action === 'importStudents') return respond(importStudentsV2(body, user));
//  3. เพิ่มอีกบรรทัดใน doPost (ใต้บรรทัดข้างบน) เพื่อเปิดฟีเจอร์ "เพิ่มทั้งห้อง / สร้างกลุ่มจากห้อง":
//       if (action === 'getClassrooms' || action === 'addClassroomsToSection' || action === 'createSectionsFromClassrooms') return respond(classroomApi(action, body, user));
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// ใช้ฟังก์ชันจาก Code.gs: sheetToObjects, getOrCreateSheet, userHasAccessToSection, SPREADSHEET_ID

const IMP_STUDENT_HEADERS = ['studentId','schoolStudentId','firstName','lastName','nickname','gender','birthDate','phone','parentPhone','qrToken','active','createdAt'];
const IMP_CLASSROOM_HEADERS = ['classroomId','gradeLevel','room','displayName','advisorId','academicYearId','active'];
const IMP_ENROLLMENT_HEADERS = ['enrollmentId','studentId','classroomId','academicYearId','studentNumber','status','createdAt'];

function impShortId_(prefix, len) {
  return prefix + Utilities.getUuid().replace(/-/g, '').substring(0, len);
}

// Excel ตัดเลข 0 นำหน้า — เติมกลับให้ครบ 5 หลัก
function impNormalizeSchoolId_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^\d{1,4}$/.test(s) ? ('00000' + s).slice(-5) : s;
}

// รับ "ม.1/1", "1/1", "ม1/1", "M.1-1" → { gradeLevel, roomName, displayName } ; ว่าง → null ; ผิดรูปแบบ → { error: true }
function impParseClassroom_(v) {
  const s = String(v == null ? '' : v).trim().replace(/\s+/g, '');
  if (!s) return null;
  const m = s.match(/^(?:ม|m)?\.?([1-6])[\/\-](\d{1,2})$/i);
  if (!m) return { error: true };
  const g = Number(m[1]), r = String(Number(m[2]));
  return { gradeLevel: 'ม.' + g, room: r, displayName: 'ม.' + g + '/' + r };
}

function impActiveYearId_(ss) {
  const years = sheetToObjects(getOrCreateSheet(ss, 'AcademicYears',
    ['academicYearId','year','startDate','endDate','status']));
  const y = years.find(r => r.status === 'active');
  return y ? y.academicYearId : '';
}

// เขียนแถวตามชื่อหัวคอลัมน์จริงของชีต (ไม่สนลำดับคอลัมน์) — คอลัมน์ที่ไม่รู้จักเว้นว่าง
function impEnsureRows_(sheet, extra) {
  const need = sheet.getLastRow() + extra;
  if (need > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), need - sheet.getMaxRows());
}

function impAppendObjects_(sheet, objs) {
  if (!objs.length) return;
  impEnsureRows_(sheet, objs.length);
  const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map(h => String(h).trim());
  const rows = objs.map(o => headers.map(h => (o[h] !== undefined ? o[h] : '')));
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
}

function importStudentsV2(body, user) {
  if (!body || !Array.isArray(body.students)) throw new Error('ข้อมูลไม่ถูกต้อง');
  if (!body.students.length) return { ok: true, v: 2, probe: true };   // ใช้ตรวจว่าเซิร์ฟเวอร์เป็นรุ่นนี้ ไม่เขียนข้อมูล
  if (body.students.length > 1500) throw new Error('นำเข้าครั้งละไม่เกิน 1,500 แถว');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return impRun_(body, user); }
  catch (e) { throw new Error((e && e.impStep ? '[' + e.impStep + '] ' : '') + (e && e.message ? e.message : e)); }
  finally { lock.releaseLock(); }
}

function impStep_(name, fn) {
  try { return fn(); } catch (e) { if (e && !e.impStep) e.impStep = name; throw e; }
}

function impRun_(body, user) {
  const students = body.students;
  const courseSectionId = body.courseSectionId || '';
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const now = new Date().toISOString();

  const stuSheet = getOrCreateSheet(ss, 'Students', IMP_STUDENT_HEADERS);
  const clsSheet = getOrCreateSheet(ss, 'Classrooms', IMP_CLASSROOM_HEADERS);
  const enrSheet = getOrCreateSheet(ss, 'Enrollments', IMP_ENROLLMENT_HEADERS);

  const needsClassroom = students.some(s => String(s.classroom || '').trim());
  const yearId = body.academicYearId || impActiveYearId_(ss);
  if (needsClassroom && !yearId) throw new Error('ยังไม่มีปีการศึกษาที่ใช้งานอยู่ ตั้งค่าปีการศึกษาก่อนนำเข้าพร้อมห้อง');

  let csSheet = null, existingCS = [];
  if (courseSectionId) {
    const ct = sheetToObjects(getOrCreateSheet(ss, 'CourseTeachers',
      ['courseTeacherId','courseSectionId','memberId','role']));
    if (!userHasAccessToSection(ct, courseSectionId, user)) { const e = new Error('ไม่มีสิทธิ์เข้าถึงวิชา/กลุ่มเรียนที่เลือก'); e.impStep = 'ตรวจสิทธิ์'; throw e; }
    csSheet = getOrCreateSheet(ss, 'CourseStudents',
      ['courseStudentId','courseSectionId','studentId','enrollmentId','studentNumber','active']);
    existingCS = sheetToObjects(csSheet);
  }

  // ── อ่านข้อมูลเดิมครั้งเดียว แล้วใช้ Map ──
  const stuBySchoolId = {};
  sheetToObjects(stuSheet).forEach(s => {
    const k = impNormalizeSchoolId_(s.schoolStudentId);
    if (k) stuBySchoolId[k] = s;
  });
  const clsByName = {};
  sheetToObjects(clsSheet).filter(c => c.academicYearId === yearId).forEach(c => {
    const g = String(c.gradeLevel || '').replace(/^ม\.?/, '');
    clsByName[c.displayName || ('ม.' + g + '/' + c.room)] = c;
  });

  const enrData = enrSheet.getDataRange().getValues();
  const eh = enrData[0].map(h => String(h).trim());
  const eStu = eh.indexOf('studentId'), eYear = eh.indexOf('academicYearId');
  const eCls = eh.indexOf('classroomId'), eNum = eh.indexOf('studentNumber');
  const enrRowByStudent = {};                         // studentId(internal) → index ใน enrData
  for (let i = 1; i < enrData.length; i++) {
    if (String(enrData[i][eYear]) === yearId) enrRowByStudent[String(enrData[i][eStu])] = i;
  }
  if (eStu < 0 || eYear < 0 || eCls < 0 || eNum < 0) throw new Error('ชีต Enrollments ขาดหัวคอลัมน์ studentId/academicYearId/classroomId/studentNumber');
  let enrChanged = false;

  const results = { added: 0, existing: 0, enrolled: 0, enrollmentUpdated: 0, skipped: 0, classroomsCreated: 0, errors: [] };
  const newStu = [], newCls = [], newEnr = [], newCS = [];
  const roomCount = {}, seen = {}, enrolledNow = {};

  students.forEach((s, idx) => {
    const tag = 'แถว ' + (idx + 1) + ': ';
    const sid = impNormalizeSchoolId_(s.studentId || s.schoolStudentId);
    const first = String(s.firstName || '').trim();
    const last = String(s.lastName || '').trim();
    if (!/^\d{5}$/.test(sid) || !first || !last) {
      results.errors.push(tag + 'ข้อมูลไม่ครบ หรือรหัสไม่ใช่ตัวเลข 5 หลัก'); results.skipped++; return;
    }
    if (seen[sid]) { results.errors.push(tag + 'รหัส ' + sid + ' ซ้ำในไฟล์'); results.skipped++; return; }
    seen[sid] = true;
    const room = impParseClassroom_(s.classroom);
    if (room && room.error) {
      results.errors.push(tag + 'รูปแบบห้องไม่ถูกต้อง (' + s.classroom + ') ตัวอย่าง ม.1/1'); results.skipped++; return;
    }

    let stu = stuBySchoolId[sid];
    if (stu) {
      results.existing++;                             // ใช้นักเรียนเดิม ไม่สร้างซ้ำ ไม่เขียนทับชื่อ
    } else {
      const internalId = impShortId_('stu_', 10);
      const qrToken = impShortId_('qr_', 16);
      newStu.push({ studentId: internalId, schoolStudentId: sid, firstName: first, lastName: last, nickname: String(s.nickname || '').trim(), gender: String(s.gender || '').trim(), qrToken: qrToken, active: 'true', createdAt: now });
      stu = { studentId: internalId, schoolStudentId: sid };
      stuBySchoolId[sid] = stu;
      results.added++;
    }

    const num = String(s.studentNumber || '').trim();
    if (room) {
      let cls = clsByName[room.displayName];
      if (!cls) {
        cls = { classroomId: impShortId_('cls_', 8) };
        clsByName[room.displayName] = cls;
        newCls.push({ classroomId: cls.classroomId, gradeLevel: room.gradeLevel, room: room.room, displayName: room.displayName, advisorId: '', academicYearId: yearId, active: 'true' });
        results.classroomsCreated++;
      }
      const row = enrRowByStudent[stu.studentId];
      if (row !== undefined) {                        // มี enrollment ปีนี้แล้ว → อัปเดตห้อง/เลขที่
        const curCls = String(enrData[row][eCls]), curNum = String(enrData[row][eNum]);
        if (curCls !== cls.classroomId || (num && curNum !== num)) {
          enrData[row][eCls] = cls.classroomId;
          if (num) enrData[row][eNum] = num;
          enrChanged = true; results.enrollmentUpdated++;
        }
      } else {
        const enrollmentId = impShortId_('enr_', 10);
        newEnr.push({ enrollmentId: enrollmentId, studentId: stu.studentId, classroomId: cls.classroomId, academicYearId: yearId, studentNumber: num, status: 'active', createdAt: now });
        enrolledNow[stu.studentId] = enrollmentId;
        results.enrolled++;
      }
      roomCount[room.displayName] = (roomCount[room.displayName] || 0) + 1;
    }

    if (csSheet) {
      const already = existingCS.find(r => r.courseSectionId === courseSectionId && r.studentId === stu.studentId && r.active !== 'false');
      if (!already) {
        newCS.push({ courseStudentId: impShortId_('cs_', 10), courseSectionId: courseSectionId, studentId: stu.studentId, enrollmentId: enrolledNow[stu.studentId] || '', studentNumber: num, active: 'true' });
      }
    }
  });

  // ── เขียนแบบ batch ──
  if (newStu.length) impStep_('เขียน Students', () => {
    impEnsureRows_(stuSheet, newStu.length);
    const sh = stuSheet.getRange(1, 1, 1, stuSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const idCol = sh.indexOf('schoolStudentId') + 1;
    if (idCol > 0) stuSheet.getRange(2, idCol, Math.max(stuSheet.getMaxRows() - 1, 1), 1).setNumberFormat('@'); // รหัส 5 หลักเป็นข้อความ
    impAppendObjects_(stuSheet, newStu);
  });
  impStep_('เขียน Classrooms', () => impAppendObjects_(clsSheet, newCls));
  impStep_('เขียน Enrollments', () => {
    impAppendObjects_(enrSheet, newEnr);
    if (enrChanged) {
      const n = enrData.length - 1;
      enrSheet.getRange(2, eCls + 1, n, 1).setValues(enrData.slice(1).map(r => [r[eCls]]));
      enrSheet.getRange(2, eNum + 1, n, 1).setValues(enrData.slice(1).map(r => [r[eNum]]));
    }
  });
  if (csSheet) impStep_('เขียน CourseStudents', () => impAppendObjects_(csSheet, newCS));

  return Object.assign({ ok: true, v: 2, academicYearId: yearId, updated: results.existing,
    addedToSection: newCS.length,
    classrooms: Object.keys(roomCount).sort().map(n => ({ displayName: n, count: roomCount[n] })) }, results);
}


// ═══════════════════════════════════════════════════════════════
//  จัดนักเรียนเข้ากลุ่มเรียนทั้งห้อง
//  ใน Code.gs (doPost) เพิ่มบรรทัดเดียว:
//    if (action === 'getClassrooms' || action === 'addClassroomsToSection' || action === 'createSectionsFromClassrooms') return respond(classroomApi(action, body, user));
// ═══════════════════════════════════════════════════════════════

function classroomApi(action, body, user) {
  body = body || {};
  if (action === 'getClassrooms') return impGetClassrooms_(body);
  const dry = !!body.dryRun;
  const run = () => {
    try {
      if (action === 'addClassroomsToSection') return impAddRooms_(body, user, dry);
      if (action === 'createSectionsFromClassrooms') return impCreateSections_(body, user, dry);
      throw new Error('ไม่รู้จักคำสั่ง ' + action);
    } catch (e) { throw new Error((e && e.impStep ? '[' + e.impStep + '] ' : '') + (e && e.message ? e.message : e)); }
  };
  if (dry) return run();                              // ดูตัวอย่างอย่างเดียว ไม่ต้องล็อก
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return run(); } finally { lock.releaseLock(); }
}

function impIsActive_(v) { return String(v).toLowerCase() !== 'false'; }

// ห้องของปีการศึกษา + รายชื่อนักเรียนที่ลงทะเบียนในแต่ละห้อง (อ่านชีตละครั้ง)
function impLoadRosters_(ss, yearId) {
  const clsRows = sheetToObjects(getOrCreateSheet(ss, 'Classrooms', IMP_CLASSROOM_HEADERS))
    .filter(c => c.academicYearId === yearId && impIsActive_(c.active));
  const stuById = {};
  sheetToObjects(getOrCreateSheet(ss, 'Students', IMP_STUDENT_HEADERS)).forEach(s => { if (impIsActive_(s.active)) stuById[s.studentId] = s; });
  const byClass = {};
  sheetToObjects(getOrCreateSheet(ss, 'Enrollments', IMP_ENROLLMENT_HEADERS)).forEach(e => {
    if (e.academicYearId !== yearId) return;
    const st = String(e.status || 'active').toLowerCase();
    if (st !== 'active') return;
    const stu = stuById[e.studentId];
    if (!stu) return;
    (byClass[e.classroomId] = byClass[e.classroomId] || []).push({
      studentId: e.studentId, enrollmentId: e.enrollmentId, num: String(e.studentNumber || '').trim(),
      schoolStudentId: String(stu.schoolStudentId || '')
    });
  });
  const key = m => (Number(m.num) > 0 ? Number(m.num) : 99999);
  Object.keys(byClass).forEach(k => byClass[k].sort((a, b) => key(a) - key(b) || a.schoolStudentId.localeCompare(b.schoolStudentId)));
  const classrooms = clsRows.map(c => {
    const g = Number(String(c.gradeLevel || '').replace(/^ม\.?/, '')) || 0;
    const r = Number(c.room) || 0;
    return { classroomId: c.classroomId, gradeLevel: c.gradeLevel, room: String(c.room || ''),
      displayName: c.displayName || ('ม.' + g + '/' + r), count: (byClass[c.classroomId] || []).length, _g: g, _r: r };
  }).sort((a, b) => a._g - b._g || a._r - b._r);
  classrooms.forEach(c => { delete c._g; delete c._r; });
  return { classrooms: classrooms, byClass: byClass };
}

function impGetClassrooms_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const yearId = body.academicYearId || impActiveYearId_(ss);
  if (!yearId) return { ok: true, academicYearId: '', classrooms: [] };
  return { ok: true, academicYearId: yearId, classrooms: impLoadRosters_(ss, yearId).classrooms };
}

function impCanUseSection_(ss, sectionId, user) {
  const ct = sheetToObjects(getOrCreateSheet(ss, 'CourseTeachers', ['courseTeacherId','courseSectionId','memberId','role']));
  return userHasAccessToSection(ct, sectionId, user);
}

// คำนวณว่าจะเพิ่มใคร เลขที่อะไร  keep=ใช้เลขที่ของห้อง, ไม่ใช่=ต่อจากเลขที่สูงสุดในกลุ่ม
function impPlanAdd_(members, currentActive, keep) {
  const have = {}; let max = 0;
  currentActive.forEach(r => { have[r.studentId] = true; const n = Number(r.studentNumber); if (n > max) max = n; });
  const add = []; let already = 0, next = max;
  members.forEach(m => {
    if (have[m.studentId]) { already++; return; }
    add.push({ m: m, num: keep ? m.num : String(++next) });
    have[m.studentId] = true;
  });
  return { add: add, already: already };
}

function impCSRows_(sectionId, plan) {
  return plan.add.map(a => ({ courseStudentId: impShortId_('cs_', 10), courseSectionId: sectionId, studentId: a.m.studentId,
    enrollmentId: a.m.enrollmentId, studentNumber: a.num, active: 'true' }));
}

function impAddRooms_(body, user, dry) {
  const sectionId = body.courseSectionId;
  const ids = Array.isArray(body.classroomIds) ? body.classroomIds.filter(Boolean) : [];
  if (!sectionId) throw new Error('ต้องระบุกลุ่มเรียน');
  if (!ids.length) throw new Error('ยังไม่ได้เลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!impCanUseSection_(ss, sectionId, user)) throw new Error('ไม่มีสิทธิ์เข้าถึงวิชา/กลุ่มเรียนที่เลือก');

  const sec = sheetToObjects(getOrCreateSheet(ss, 'CourseSections',
    ['courseSectionId','subjectId','semesterId','academicYearId','classroomId','sectionName','status','createdAt']))
    .find(s => s.courseSectionId === sectionId);
  if (!sec) throw new Error('ไม่พบกลุ่มเรียนนี้');
  const yearId = body.academicYearId || sec.academicYearId || impActiveYearId_(ss);
  if (!yearId) throw new Error('ยังไม่มีปีการศึกษาที่ใช้งานอยู่');

  const data = impStep_('อ่านรายชื่อห้อง', () => impLoadRosters_(ss, yearId));
  const names = {}; data.classrooms.forEach(c => { names[c.classroomId] = c.displayName; });
  ids.forEach(id => { if (!names[id]) throw new Error('ไม่พบห้องที่เลือกในปีการศึกษานี้'); });

  const csSheet = getOrCreateSheet(ss, 'CourseStudents', ['courseStudentId','courseSectionId','studentId','enrollmentId','studentNumber','active']);
  const current = sheetToObjects(csSheet).filter(r => r.courseSectionId === sectionId && impIsActive_(r.active));
  const keep = current.length === 0 && ids.length === 1;

  // รวมสมาชิกตามลำดับห้องที่เลือก แล้วคิดเลขที่ครั้งเดียว
  const rooms = [], members = [];
  ids.forEach(id => {
    const list = data.byClass[id] || [];
    const have = {}; current.forEach(r => { have[r.studentId] = true; });
    rooms.push({ classroomId: id, displayName: names[id], count: list.length, already: list.filter(m => have[m.studentId]).length });
    list.forEach(m => members.push(m));
  });
  const plan = impPlanAdd_(members, current, keep);
  rooms.forEach(r => { r.toAdd = r.count - r.already; });
  const out = { ok: true, dryRun: dry, academicYearId: yearId, rooms: rooms, total: members.length, already: plan.already,
    toAdd: plan.add.length, numbering: keep ? 'keep' : 'continue', emptyRooms: rooms.filter(r => !r.count).map(r => r.displayName) };
  if (dry) return out;
  if (plan.add.length > 1500) throw new Error('เพิ่มครั้งละไม่เกิน 1,500 คน');
  impStep_('เขียน CourseStudents', () => impAppendObjects_(csSheet, impCSRows_(sectionId, plan)));
  out.added = plan.add.length;
  return out;
}

function impCreateSections_(body, user, dry) {
  const subjectId = body.subjectId;
  const ids = Array.isArray(body.classroomIds) ? body.classroomIds.filter(Boolean) : [];
  if (!subjectId) throw new Error('ต้องเลือกวิชา');
  if (!ids.length) throw new Error('ยังไม่ได้เลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  const subj = sheetToObjects(getOrCreateSheet(ss, 'Subjects',
    ['subjectId','subjectCode','subjectName','subjectType','defaultGradeLevel','credit','defaultHoursPerWeek','active']))
    .find(s => s.subjectId === subjectId);
  if (!subj) throw new Error('ไม่พบวิชานี้');

  const yearId = body.academicYearId || impActiveYearId_(ss);
  if (!yearId) throw new Error('ยังไม่มีปีการศึกษาที่ใช้งานอยู่');
  let semesterId = body.semesterId || '';
  if (!semesterId) {
    const sem = sheetToObjects(getOrCreateSheet(ss, 'Semesters', ['semesterId','academicYearId','semester','startDate','endDate','status']))
      .find(s => s.academicYearId === yearId && s.status === 'active');
    if (!sem) throw new Error('ยังไม่มีภาคเรียนที่ใช้งานอยู่ เลือกภาคเรียนก่อน');
    semesterId = sem.semesterId;
  }

  const data = impStep_('อ่านรายชื่อห้อง', () => impLoadRosters_(ss, yearId));
  const byId = {}; data.classrooms.forEach(c => { byId[c.classroomId] = c; });
  ids.forEach(id => { if (!byId[id]) throw new Error('ไม่พบห้องที่เลือกในปีการศึกษานี้'); });

  const secSheet = getOrCreateSheet(ss, 'CourseSections',
    ['courseSectionId','subjectId','semesterId','academicYearId','classroomId','sectionName','status','createdAt']);
  const tchSheet = getOrCreateSheet(ss, 'CourseTeachers', ['courseTeacherId','courseSectionId','memberId','role']);
  const csSheet = getOrCreateSheet(ss, 'CourseStudents', ['courseStudentId','courseSectionId','studentId','enrollmentId','studentNumber','active']);
  const sections = sheetToObjects(secSheet);
  const teachers = sheetToObjects(tchSheet);
  const csAll = sheetToObjects(csSheet).filter(r => impIsActive_(r.active));
  const now = new Date().toISOString();

  const newSec = [], newTch = [], newCS = [], rooms = [], errors = [];
  ids.forEach(id => {
    const cls = byId[id];
    const members = data.byClass[id] || [];
    // กลุ่มเดิมของวิชา+ภาคเรียนนี้ที่เป็นห้องเดียวกัน (จับจาก classroomId หรือชื่อกลุ่ม) → ใช้ต่อ ไม่สร้างซ้ำ
    let sec = sections.find(s => s.subjectId === subjectId && s.semesterId === semesterId &&
      String(s.status) !== 'archived' && (s.classroomId === id || s.sectionName === cls.displayName));
    const row = { classroomId: id, displayName: cls.displayName, count: members.length };
    if (sec) {
      if (!userHasAccessToSection(teachers, sec.courseSectionId, user)) {
        errors.push(cls.displayName + ': มีกลุ่มเรียนนี้อยู่แล้วแต่คุณไม่มีสิทธิ์ ข้ามไป'); row.action = 'skipped'; row.toAdd = 0; row.already = 0; rooms.push(row); return;
      }
      row.action = 'existing';
    } else {
      sec = { courseSectionId: impShortId_('sec_', 10) };
      newSec.push({ courseSectionId: sec.courseSectionId, subjectId: subjectId, semesterId: semesterId, academicYearId: yearId,
        classroomId: id, sectionName: cls.displayName, status: 'active', createdAt: now });
      newTch.push({ courseTeacherId: impShortId_('ct_', 10), courseSectionId: sec.courseSectionId, memberId: user.memberId, role: 'owner' });
      row.action = 'create';
    }
    row.courseSectionId = sec.courseSectionId;
    const current = csAll.filter(r => r.courseSectionId === sec.courseSectionId);
    const plan = impPlanAdd_(members, current, current.length === 0);
    row.toAdd = plan.add.length; row.already = plan.already;
    impCSRows_(sec.courseSectionId, plan).forEach(r => newCS.push(r));
    rooms.push(row);
  });

  const out = { ok: true, dryRun: dry, academicYearId: yearId, semesterId: semesterId, rooms: rooms, errors: errors,
    created: newSec.length, toAdd: newCS.length, existing: rooms.filter(r => r.action === 'existing').length };
  if (dry) return out;
  impStep_('เขียน CourseSections', () => impAppendObjects_(secSheet, newSec));
  impStep_('เขียน CourseTeachers', () => impAppendObjects_(tchSheet, newTch));
  impStep_('เขียน CourseStudents', () => impAppendObjects_(csSheet, newCS));
  out.added = newCS.length;
  return out;
}
