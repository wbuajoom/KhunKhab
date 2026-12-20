// DashboardOverview.gs — สรุปภาพรวมสำหรับหน้าแรก (getDashboardOverview)
//
// วิธีติดตั้ง (ทำครั้งเดียว):
//  1. ใน Apps Script เพิ่มไฟล์ใหม่ชื่อ DashboardOverview แล้ววางโค้ดนี้ทั้งไฟล์
//  2. ใน Code.gs (doPost) เพิ่มบรรทัดนี้ (ต่อจากบรรทัด getBootstrap):
//       if (action === 'getDashboardOverview') return respond(getDashboardOverview(body, user));
//  3. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// ใช้ฟังก์ชันจาก Code.gs: sheetToObjects, getOrCreateSheet, toMap, parseTargetSections, SPREADSHEET_ID
// อ่านชีตครั้งเดียวต่อชีต (batch) ไม่เขียนข้อมูลใด ๆ

const DOV_TZ = 'Asia/Bangkok';
const DOV_RULES = {
  missedDays: 14,           // ย้อนดูคาบที่ลืมเช็กชื่อกี่วัน
  consecutiveAbsent: 3,     // ขาดติดกันกี่ครั้งถึงเตือน
  minAttendancePct: 80,     // มาเรียนต่ำกว่ากี่ % ถึงเตือน
  minRecordsForRate: 5,     // ต้องมีข้อมูลเช็กชื่ออย่างน้อยกี่ครั้งถึงคิด %
  groupWindowDays: 30,      // การ์ดกลุ่มเรียนคิด % มาเรียนย้อนหลังกี่วัน (แบบเลื่อน ไม่ใช่เดือนปฏิทิน เพื่อไม่ว่างช่วงต้นเดือน)
  rateWindowDays: 60,       // คิด % มาเรียนย้อนหลังกี่วัน
  missingScoresMin: 3,      // ยังไม่มีคะแนนกี่งานถึงเตือน
  dueWindowDays: 7,         // มองงานที่ครบกำหนดล่วงหน้ากี่วัน
  logDays: 28,              // ส่งประวัติการเช็กชื่อย้อนหลังกี่วันให้ปฏิทิน
  maxList: 8, maxRisks: 12
};

const DOV_HEADERS = {
  CourseTeachers: ['courseTeacherId','courseSectionId','memberId','role'],
  CourseSections: ['courseSectionId','subjectId','semesterId','academicYearId','classroomId','sectionName','status','createdAt'],
  Semesters: ['semesterId','academicYearId','semester','startDate','endDate','status'],
  Subjects: ['subjectId','subjectCode','subjectName','subjectType','defaultGradeLevel','credit','defaultHoursPerWeek','active'],
  TimeSlots: ['timeSlotId','name','startTime','endTime','order','active'],
  ScheduleEntries: ['scheduleEntryId','courseSectionId','dayOfWeek','timeSlotId','locationId','active'],
  ScheduleExceptions: ['exceptionId','date','type','sectionId','reason','createdBy','createdAt'],
  CourseStudents: ['courseStudentId','courseSectionId','studentId','enrollmentId','studentNumber','active'],
  Students: ['studentId','schoolStudentId','firstName','lastName','nickname','gender','birthDate','phone','parentPhone','qrToken','active','createdAt'],
  Assignments: ['assignmentId','courseSectionId','scoreCategoryId','title','maxScore','type','dueDate','createdAt','targetSections'],
  Scores: ['scoreId','assignmentId','studentId','score','updatedAt','updatedBy'],
  AttendanceSessions: ['sessionId','courseSectionId','date','createdBy','createdAt'],
  AttendanceRecords: ['recordId','sessionId','studentId','status','method','note','updatedAt']
};

// ── วันที่: ใช้เลขวันนับจาก epoch (UTC) เพื่อไม่ให้เขตเวลาทำวันเลื่อน ──
function dovDay_(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso || ''));
  return m ? Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86400000 : NaN;
}
function dovIso_(n) { return new Date(n * 86400000).toISOString().slice(0, 10); }
function dovDow_(n) { return new Date(n * 86400000).getUTCDay(); }   // 0=อาทิตย์ ตรงกับ ScheduleEntries.dayOfWeek
function dovOn_(v) { return String(v).toLowerCase() !== 'false'; }

function getDashboardOverview(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const now = new Date();
  const todayIso = Utilities.formatDate(now, DOV_TZ, 'yyyy-MM-dd');
  const nowHHmm = Utilities.formatDate(now, DOV_TZ, 'HH:mm');
  const today = dovDay_(todayIso);
  const R = DOV_RULES;
  const rd = name => sheetToObjects(getOrCreateSheet(ss, name, DOV_HEADERS[name]));

  // ── กลุ่มเรียนที่ครูคนนี้สอน (ตรงกับ getBootstrap) ──
  const teachers = rd('CourseTeachers');
  const subjectMap = toMap(rd('Subjects'), 'subjectId');
  const semesterMap = toMap(rd('Semesters'), 'semesterId');
  const mine = new Set(user.role === 'owner' ? rd('CourseSections').map(s => s.courseSectionId)
    : teachers.filter(r => r.memberId === user.memberId || r.memberId === user.email).map(r => r.courseSectionId));
  const sections = rd('CourseSections').filter(s => mine.has(s.courseSectionId) && s.status === 'active').map(s => {
    const sub = subjectMap[s.subjectId] || {};
    return { courseSectionId: s.courseSectionId, sectionName: s.sectionName, subjectName: sub.subjectName || '', subjectCode: sub.subjectCode || '',
      semesterStart: (semesterMap[s.semesterId] || {}).startDate || '', createdAt: s.createdAt || '' };
  });
  const secIds = new Set(sections.map(s => s.courseSectionId));
  const secById = {}; sections.forEach(s => { secById[s.courseSectionId] = s; });

  // ── อ่านข้อมูลทั้งหมดครั้งเดียว แล้วจัดดัชนี ──
  const studentMap = toMap(rd('Students'), 'studentId');
  const roster = {};                                   // secId → [{studentId, studentNumber}]
  rd('CourseStudents').forEach(r => {
    if (!secIds.has(r.courseSectionId) || !dovOn_(r.active)) return;
    const st = studentMap[r.studentId];
    if (st && !dovOn_(st.active)) return;
    (roster[r.courseSectionId] = roster[r.courseSectionId] || []).push({ studentId: r.studentId, studentNumber: r.studentNumber || '' });
  });

  const slotMap = toMap(rd('TimeSlots'), 'timeSlotId');
  const entriesBySec = {};
  rd('ScheduleEntries').forEach(e => {
    if (!secIds.has(e.courseSectionId) || !dovOn_(e.active)) return;
    const sl = slotMap[e.timeSlotId] || {};
    (entriesBySec[e.courseSectionId] = entriesBySec[e.courseSectionId] || []).push({
      dow: Number(e.dayOfWeek), startTime: sl.startTime || '', endTime: sl.endTime || '', order: Number(sl.order || 999) });
  });

  const holiday = {}, secOff = {};
  rd('ScheduleExceptions').forEach(e => { if (!e.sectionId) holiday[e.date] = e; else secOff[e.sectionId + '|' + e.date] = true; });

  const asgBySec = {};
  rd('Assignments').forEach(a => {
    parseTargetSections(a.targetSections, a.courseSectionId).forEach(sid => {
      if (secIds.has(sid)) (asgBySec[sid] = asgBySec[sid] || []).push(a);
    });
  });
  const scored = {};                                   // assignmentId → { studentId: true }
  rd('Scores').forEach(s => {
    if (s.score === '') return;
    (scored[s.assignmentId] = scored[s.assignmentId] || {})[s.studentId] = true;
  });

  const sessionsBySec = {}, sessById = {};
  rd('AttendanceSessions').forEach(s => {
    if (!secIds.has(s.courseSectionId) || !isFinite(dovDay_(s.date))) return;
    (sessionsBySec[s.courseSectionId] = sessionsBySec[s.courseSectionId] || []).push(s);
    sessById[s.sessionId] = s;
  });
  Object.keys(sessionsBySec).forEach(k => sessionsBySec[k].sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
  const recBySess = {};                                // sessionId → { studentId: status }
  rd('AttendanceRecords').forEach(r => {
    if (!sessById[r.sessionId]) return;
    (recBySess[r.sessionId] = recBySess[r.sessionId] || {})[r.studentId] = r.status;
  });
  const hasSession = {};
  Object.keys(sessionsBySec).forEach(k => sessionsBySec[k].forEach(s => { hasSession[k + '|' + s.date] = true; }));

  // ── 1) คาบที่ลืมเช็กชื่อ ──
  const missed = [];
  sections.forEach(sec => {
    const id = sec.courseSectionId, list = sessionsBySec[id], ents = entriesBySec[id];
    if (!list || !list.length || !ents) return;        // ยังไม่เคยเช็กชื่อเลย = ไม่มีประวัติให้เทียบ
    let from = Math.max(today - R.missedDays, dovDay_(list[0].date));
    const sd = dovDay_(sec.semesterStart); if (isFinite(sd)) from = Math.max(from, sd);
    const cd = dovDay_(sec.createdAt); if (isFinite(cd)) from = Math.max(from, cd);
    for (let d = from; d <= today; d++) {
      const iso = dovIso_(d);
      if (holiday[iso] || secOff[id + '|' + iso] || hasSession[id + '|' + iso]) continue;
      let day = ents.filter(e => e.dow === dovDow_(d)).sort((a, b) => a.order - b.order);
      if (d === today) day = day.filter(e => e.endTime && e.endTime <= nowHHmm);   // วันนี้นับเฉพาะคาบที่จบแล้ว
      if (!day.length) continue;
      missed.push({ courseSectionId: id, sectionName: sec.sectionName, subjectName: sec.subjectName, date: iso, daysAgo: today - d,
        startTime: day[0].startTime, endTime: day[0].endTime, slotOrder: day[0].order });
    }
  });
  missed.sort((a, b) => a.date < b.date ? 1 : a.date > b.date ? -1 : a.slotOrder - b.slotOrder);

  // ── 2) งานรอกรอกคะแนน / งานใกล้ครบกำหนด / สัปดาห์นี้ ──
  const grade = [], due = [], week = [];
  const groups = [];
  const winFrom = today - R.groupWindowDays;
  sections.forEach(sec => {
    const id = sec.courseSectionId, stu = roster[id] || [], total = stu.length;
    let scoreCells = 0, pending = 0;
    (asgBySec[id] || []).forEach(a => {
      const done = stu.filter(s => (scored[a.assignmentId] || {})[s.studentId]).length;
      scoreCells += done;
      const incomplete = total > 0 && done < total;
      if (incomplete) pending++;
      const item = { courseSectionId: id, sectionName: sec.sectionName, subjectName: sec.subjectName, assignmentId: a.assignmentId,
        title: a.title, scored: done, total: total, dueDate: a.dueDate || '', createdAt: a.createdAt || '' };
      const dd = dovDay_(a.dueDate);
      if (isFinite(dd) && dd >= today && dd <= today + R.dueWindowDays) {
        week.push({ date: a.dueDate.slice(0, 10), type: 'due', title: a.title, sectionName: sec.sectionName, courseSectionId: id, scored: done, total: total });
        if (incomplete) due.push(Object.assign({ daysLeft: dd - today }, item));
      } else if (incomplete) {
        grade.push(Object.assign({ overdueDays: isFinite(dd) && dd < today ? today - dd : 0 }, item));
      }
    });
    // ── 3) การ์ดกลุ่มเรียน ──
    const ses = (sessionsBySec[id] || []);
    let att = 0, all = 0, absentToday = 0;
    const inWin = ses.filter(s => dovDay_(s.date) > winFrom);
    inWin.forEach(s => {
      const recs = recBySess[s.sessionId] || {};
      Object.keys(recs).forEach(k => {
        if (recs[k] === 'present' || recs[k] === 'late') att++;
        if (recs[k] === 'present' || recs[k] === 'late' || recs[k] === 'absent' || recs[k] === 'leave') all++;
        if (s.date === todayIso && recs[k] === 'absent') absentToday++;
      });
    });
    const asgN = (asgBySec[id] || []).length;
    groups.push({ courseSectionId: id, sectionName: sec.sectionName, subjectName: sec.subjectName, subjectCode: sec.subjectCode,
      studentCount: total, attPresent: att, attTotal: all, scoreCells: scoreCells, scoreMax: asgN * total,
      attendanceRate: all ? Math.round(att * 100 / all) : null, sessionsInWindow: inWin.length,
      scoreFill: asgN && total ? Math.round(scoreCells * 100 / (asgN * total)) : null, assignmentCount: asgN, pendingAssignments: pending,
      absentToday: absentToday, checkedToday: !!hasSession[id + '|' + todayIso] });
  });
  grade.sort((a, b) => b.overdueDays - a.overdueDays || (a.createdAt < b.createdAt ? 1 : -1));
  due.sort((a, b) => a.daysLeft - b.daysLeft);

  for (let d = today; d < today + R.dueWindowDays; d++) {
    const h = holiday[dovIso_(d)];
    if (h) week.push({ date: h.date, type: 'holiday', exType: h.type || 'school_holiday', title: h.reason || '' });
  }
  week.sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : (a.type === 'holiday' ? -1 : 1));

  // ── 4) นักเรียนที่ควรดูแล ──
  const risks = [];
  sections.forEach(sec => {
    const id = sec.courseSectionId, stu = roster[id] || [], ses = sessionsBySec[id] || [];
    const asg = asgBySec[id] || [];
    const gradedAsg = asg.filter(a => stu.filter(s => (scored[a.assignmentId] || {})[s.studentId]).length * 2 >= stu.length && stu.length > 0);
    stu.forEach(s => {
      const reasons = [];
      let run = 0;
      for (let i = ses.length - 1; i >= 0; i--) {         // ขาดติดกันนับจากครั้งล่าสุดย้อนไป
        const st = (recBySess[ses[i].sessionId] || {})[s.studentId];
        if (st === undefined || st === '') continue;
        if (st === 'absent') run++; else break;
      }
      if (run >= R.consecutiveAbsent) reasons.push({ type: 'consecutiveAbsent', value: run });
      let att = 0, all = 0;
      ses.filter(x => dovDay_(x.date) >= today - R.rateWindowDays).forEach(x => {
        const st = (recBySess[x.sessionId] || {})[s.studentId];
        if (st === 'present' || st === 'late') { att++; all++; } else if (st === 'absent' || st === 'leave') all++;
      });
      if (all >= R.minRecordsForRate && att * 100 / all < R.minAttendancePct) reasons.push({ type: 'lowAttendance', value: Math.round(att * 100 / all) });
      const miss = gradedAsg.filter(a => !(scored[a.assignmentId] || {})[s.studentId]).length;
      if (miss >= R.missingScoresMin) reasons.push({ type: 'missingScores', value: miss });
      if (!reasons.length) return;
      const st = studentMap[s.studentId] || {};
      const weight = reasons.reduce((w, r) => w + (r.type === 'consecutiveAbsent' ? 3000 + r.value : r.type === 'lowAttendance' ? 2000 + (R.minAttendancePct - r.value) : 1000 + r.value), 0);
      risks.push({ studentId: s.studentId, schoolStudentId: st.schoolStudentId || '', name: ((st.firstName || '') + ' ' + (st.lastName || '')).trim(),
        courseSectionId: id, sectionName: sec.sectionName, studentNumber: s.studentNumber, reasons: reasons, weight: weight });
    });
  });
  risks.sort((a, b) => b.weight - a.weight);

  // ── 5) ประวัติการเช็กชื่อย้อนหลัง ให้ปฏิทินติดป้าย "เช็กแล้ว/ยังไม่ได้เช็ก" ──
  const logFrom = dovIso_(today - R.logDays);
  const log = [];
  Object.keys(sessionsBySec).forEach(k => sessionsBySec[k].forEach(s => { if (s.date >= logFrom) log.push(k + '|' + s.date); }));

  return {
    ok: true, today: todayIso, generatedAt: now.toISOString(), rules: R,
    todo: { missed: missed.slice(0, R.maxList), missedTotal: missed.length, grade: grade.slice(0, R.maxList), gradeTotal: grade.length, due: due.slice(0, R.maxList) },
    groups: groups, risks: risks.slice(0, R.maxRisks), risksTotal: risks.length, week: week,
    attendanceLog: { from: logFrom, to: todayIso, sessions: log, missed: missed.map(m => m.courseSectionId + '|' + m.date) }
  };
}
