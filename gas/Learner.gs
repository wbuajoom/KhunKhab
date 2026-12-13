// Learner.gs — เรียนออนไลน์ (Phase 1): นักเรียนที่มาโรงเรียนไม่ได้ลงทะเบียนเองผ่านลิงก์ → ครูอนุมัติ → ดูวิชา/คะแนนของตัวเอง
//
// หลักการ
//  - ผู้เรียนออนไลน์คือ "นักเรียนปกติ" (ชีต Students) ที่ถูกเพิ่มใน CourseStudents ของวิชา/ห้องที่ครูเปิดรับออนไลน์
//    → สมุดคะแนน เกรด การเช็กชื่อ ใช้ของเดิมทั้งหมด ไม่มีระบบคะแนนแยก
//  - รับเฉพาะอีเมลโรงเรียน (LRN_ALLOWED_DOMAINS) ที่ล็อกอินด้วย Google ; ตรวจ aud / email_verified / hd ฝั่งเซิร์ฟเวอร์
//  - 1 เลขประจำตัวผูกกับอีเมลได้ 1 อัน (และ 1 อีเมลผูกได้ 1 เลขประจำตัว) ; ผูกตอนครูอนุมัติ
//  - ครูอนุมัติทีละคนเป็นค่าเริ่มต้น ; โหมดอัตโนมัติใช้ได้เฉพาะอีเมลที่เคยผูกกับเลขประจำตัวนั้นแล้ว
//  - นักเรียนไม่เห็นชื่อ/ข้อมูลของคนอื่น และไม่ได้รับข้อมูลทะเบียนก่อนครูอนุมัติ
//
// วิธีติดตั้ง
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Learner วางโค้ดนี้ทั้งไฟล์ (หรือวาง Code.gs ฉบับเต็มที่ส่งให้แล้ว)
//  2. Code.gs (doPost) เพิ่ม 2 บรรทัด
//     - ก่อนบรรทัด  const user = verifyToken(token);  (ต่อจากบรรทัด EXO_PUBLIC_ACTIONS):
//           if (LRN_PUBLIC_ACTIONS.indexOf(action) >= 0) return respond(learnerPublicApi(action, body));
//     - ต่อจากบรรทัด EXO_ACTIONS:
//           if (LRN_ACTIONS.indexOf(action) >= 0) return respond(learnerTeacherApi(action, body, user));
//  3. (ไม่บังคับ) เลือกฟังก์ชัน migrateLearnerSchema แล้วกด Run หนึ่งครั้ง — ไม่รันก็ได้ ระบบสร้างชีตให้เองตอนใช้ครั้งแรก
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// โครงข้อมูล (ชีตใหม่)
//  - OnlineSections  : 1 แถวต่อห้อง/วิชาที่เปิดรับออนไลน์ (joinCode, open, approvalMode)
//  - LearnerAccounts : อีเมล ↔ studentId (ผูกเมื่อครูอนุมัติครั้งแรก)
//  - LearnerRequests : คำขอเข้าเรียน pending | approved | rejected | removed
//  - LearnerSessions : เก็บเฉพาะ hash ของโทเค็น kl_...

const LRN_ALLOWED_DOMAINS = ['bp-school.ac.th'];
const LRN_CLIENT_ID = '275550795528-l1ea3np27p8qfm0ls7mdc1tba2mct0dt.apps.googleusercontent.com';
const LRN_SESSION_DAYS = 30;
const LRN_CACHE_SEC = 600;
const LRN_MAX_FAIL_PER_HOUR = 12;       // เลขประจำตัว/รหัสผิดต่ออีเมลต่อชั่วโมง
const LRN_CODE_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

const LRN_ACTIONS = ['getOnlineSection', 'saveOnlineSection', 'decideLearnerRequest', 'removeOnlineLearner'];
const LRN_PUBLIC_ACTIONS = ['learnerLogin', 'learnerJoinInfo', 'learnerRequestJoin', 'learnerMe', 'learnerCourse', 'learnerLogout'];

const LRN_HEADERS = {
  OnlineSections: ['courseSectionId', 'joinCode', 'open', 'approvalMode', 'createdAt', 'updatedAt'],
  LearnerAccounts: ['email', 'studentId', 'name', 'active', 'createdAt', 'lastLoginAt'],
  LearnerRequests: ['requestId', 'email', 'googleName', 'schoolStudentId', 'studentId', 'courseSectionId', 'status', 'createdAt', 'decidedAt', 'decidedBy'],
  LearnerSessions: ['tokenHash', 'email', 'createdAt', 'expiresAt', 'lastUsedAt', 'revoked', 'device']
};

// ════════════════════════════════════════════════════════
// MIGRATION (ไม่บังคับ)
// ════════════════════════════════════════════════════════
function migrateLearnerSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const log = [];
  Object.keys(LRN_HEADERS).forEach(n => {
    if (!ss.getSheetByName(n)) { getOrCreateSheet(ss, n, LRN_HEADERS[n]); log.push('สร้างชีต ' + n); }
    else log.push(n + ': มีอยู่แล้ว');
  });
  Logger.log(log.join('\n'));
  return log;
}

// ════════════════════════════════════════════════════════
// DISPATCH
// ════════════════════════════════════════════════════════
function learnerTeacherApi(action, body, user) {
  body = body || {};
  if (action === 'getOnlineSection')     return lrn_getSection_(body, user);
  if (action === 'saveOnlineSection')    return lrn_saveSection_(body, user);
  if (action === 'decideLearnerRequest') return lrn_decide_(body, user);
  if (action === 'removeOnlineLearner')  return lrn_remove_(body, user);
  throw new Error('Unknown learner action: ' + action);
}
function learnerPublicApi(action, body) {
  body = body || {};
  if (action === 'learnerLogin')       return lrn_login_(body);
  if (action === 'learnerJoinInfo')    return lrn_joinInfo_(body);
  if (action === 'learnerRequestJoin') return lrn_requestJoin_(body);
  if (action === 'learnerMe')          return lrn_me_(body);
  if (action === 'learnerCourse')      return lrn_course_(body);
  if (action === 'learnerLogout')      return lrn_logout_(body);
  throw new Error('Unknown learner action: ' + action);
}

// ════════════════════════════════════════════════════════
// HELPERS
// ════════════════════════════════════════════════════════
function lrn_lock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function lrn_sheet_(ss, name) { return getOrCreateSheet(ss, name, LRN_HEADERS[name]); }
function lrn_rows_(ss, name) { return sheetToObjects(lrn_sheet_(ss, name)); }
function lrn_isFalse_(v) { return String(v).toLowerCase() === 'false'; }
function lrn_isTrue_(v) { return String(v).toLowerCase() === 'true'; }
function lrn_now_() { return new Date().getTime(); }
function lrn_iso_(ms) { return new Date(ms === undefined ? lrn_now_() : ms).toISOString(); }
function lrn_ms_(iso) { const t = Date.parse(String(iso || '')); return isFinite(t) ? t : 0; }
function lrn_id_(prefix) { return prefix + '_' + Utilities.getUuid().replace(/-/g, '').substring(0, 12); }
function lrn_hash_(s) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return d.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('');
}
function lrn_email_(v) { return String(v || '').trim().toLowerCase(); }
function lrn_normStudentCode_(v) {
  let s = String(v == null ? '' : v).replace(/\D/g, '');
  if (s.length > 0 && s.length < 5) s = ('00000' + s).slice(-5);
  return s;
}
function lrn_normCode_(v) { return String(v || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function lrn_showCode_(c) { c = lrn_normCode_(c); return c.length === 8 ? c.slice(0, 4) + '-' + c.slice(4) : c; }
function lrn_normName_(v) { return String(v || '').replace(/\s+/g, '').replace(/^(เด็กชาย|เด็กหญิง|ด\.ช\.|ด\.ญ\.|นาย|นางสาว|น\.ส\.|นาง)/, '').toLowerCase(); }
function lrn_emailAllowed_(email) {
  const at = String(email).lastIndexOf('@');
  if (at < 1) return false;
  const dom = email.slice(at + 1);
  return LRN_ALLOWED_DOMAINS.some(d => dom === d || dom.slice(-(d.length + 1)) === '.' + d);
}
function lrn_hdAllowed_(hd) {
  hd = String(hd || '').toLowerCase();
  return !!hd && LRN_ALLOWED_DOMAINS.some(d => hd === d || hd.slice(-(d.length + 1)) === '.' + d);
}
function lrn_targets_(raw, fallbackId) {
  try {
    const p = JSON.parse(String(raw || ''));
    if (Array.isArray(p) && p.length) return p.map(String);
  } catch (e) {}
  const s = String(raw || '').trim();
  if (s && s.charAt(0) !== '[') return s.split(',').map(x => x.trim()).filter(Boolean);
  return [String(fallbackId)];
}

// นับครั้งที่ผิดต่ออีเมล (กันเดาเลขประจำตัว/รหัสเชิญ)
function lrn_failCheck_(email) {
  const n = Number(CacheService.getScriptCache().get('lf:' + lrn_hash_(email)) || 0);
  if (n >= LRN_MAX_FAIL_PER_HOUR) throw new Error('ลองผิดหลายครั้งเกินไป กรุณารอสักครู่แล้วลองใหม่');
}
function lrn_failBump_(email) {
  const cache = CacheService.getScriptCache(), k = 'lf:' + lrn_hash_(email);
  cache.put(k, String(Number(cache.get(k) || 0) + 1), 3600);
}

// ── Google ID token → ข้อมูลผู้ใช้ (ต้องเป็นอีเมลโรงเรียน) ──
function lrn_googleInfo_(idToken) {
  if (!idToken) return null;
  try {
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken), { muteHttpExceptions: true });
    const info = JSON.parse(res.getContentText());
    if (info.error || info.error_description || !info.email) return null;
    if (info.aud !== LRN_CLIENT_ID) return null;
    if (String(info.email_verified) !== 'true') return null;
    if (info.exp && Number(info.exp) * 1000 < lrn_now_()) return null;
    return info;
  } catch (err) {
    Logger.log('lrn_googleInfo_ error: ' + err.message);
    return null;
  }
}

// ── session ──
function lrn_session_(token) {
  token = String(token || '');
  if (token.indexOf('kl_') !== 0) return null;
  const hash = lrn_hash_(token), cache = CacheService.getScriptCache();
  const hit = cache.get('ls:' + hash);
  if (hit) {
    try { const c = JSON.parse(hit); if (c.exp > lrn_now_()) return { email: c.email, hash: hash }; } catch (e) {}
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const row = lrn_rows_(ss, 'LearnerSessions').filter(r => r.tokenHash === hash)[0];
  if (!row || lrn_isTrue_(row.revoked) || lrn_ms_(row.expiresAt) < lrn_now_()) return null;
  if (!lrn_emailAllowed_(row.email)) return null;
  cache.put('ls:' + hash, JSON.stringify({ email: row.email, exp: Math.min(lrn_ms_(row.expiresAt), lrn_now_() + LRN_CACHE_SEC * 1000) }), LRN_CACHE_SEC);
  return { email: row.email, hash: hash };
}
function lrn_requireSession_(body) {
  const s = lrn_session_(body.token);
  if (!s) throw new Error('Unauthorized');
  return s;
}

// ── ครู: สิทธิ์ต่อห้อง ──
function lrn_requireTeacher_(ss, courseSectionId, user) {
  if (!courseSectionId) throw new Error('courseSectionId required');
  const teachers = sheetToObjects(getOrCreateSheet(ss, 'CourseTeachers', ['courseTeacherId', 'courseSectionId', 'memberId', 'role']));
  if (!userHasAccessToSection(teachers, String(courseSectionId), user)) throw new Error('ไม่มีสิทธิ์');
}

function lrn_sectionTitle_(ss, courseSectionId) {
  const sec = sheetToObjects(getOrCreateSheet(ss, 'CourseSections', ['courseSectionId', 'subjectId', 'semesterId', 'academicYearId', 'classroomId', 'sectionName', 'status', 'createdAt']))
    .filter(s => s.courseSectionId === courseSectionId)[0];
  if (!sec) return { subjectName: '', sectionName: '', gradeLevel: '' };
  const sub = sheetToObjects(getOrCreateSheet(ss, 'Subjects', ['subjectId', 'subjectCode', 'subjectName', 'subjectType', 'defaultGradeLevel']))
    .filter(s => s.subjectId === sec.subjectId)[0] || {};
  return { subjectName: sub.subjectName || '', sectionName: sec.sectionName || '', gradeLevel: sub.defaultGradeLevel || '' };
}

function lrn_findOnlineByCode_(ss, code) {
  code = lrn_normCode_(code);
  if (!code) return null;
  return lrn_rows_(ss, 'OnlineSections').filter(r => lrn_normCode_(r.joinCode) === code)[0] || null;
}

function lrn_newCode_(existing) {
  for (let t = 0; t < 50; t++) {
    let c = '';
    for (let i = 0; i < 8; i++) c += LRN_CODE_CHARS.charAt(Math.floor(Math.random() * LRN_CODE_CHARS.length));
    if (existing.indexOf(c) < 0) return c;
  }
  throw new Error('สร้างรหัสเชิญไม่สำเร็จ ลองใหม่อีกครั้ง');
}

// ค้นหาแถวในชีตด้วยคอลัมน์คีย์ → เลขแถวจริง (เริ่ม 1 = หัวตาราง)
function lrn_findRow_(sheet, keyHeader, keyValue) {
  const data = sheet.getDataRange().getValues();
  const h = data[0].map(String), idx = h.indexOf(keyHeader);
  for (let i = 1; i < data.length; i++) if (String(data[i][idx]) === String(keyValue)) return { row: i + 1, headers: h };
  return null;
}
function lrn_setCells_(sheet, found, patch) {
  Object.keys(patch).forEach(k => {
    const j = found.headers.indexOf(k);
    if (j >= 0) sheet.getRange(found.row, j + 1).setValue(patch[k]);
  });
}

function lrn_studentByCode_(ss, schoolStudentId) {
  const code = lrn_normStudentCode_(schoolStudentId);
  if (code.length !== 5) return null;
  const list = sheetToObjects(getOrCreateSheet(ss, 'Students', ['studentId', 'schoolStudentId', 'firstName', 'lastName', 'nickname', 'gender', 'birthDate', 'phone', 'parentPhone', 'qrToken', 'active', 'createdAt']));
  return list.filter(s => lrn_normStudentCode_(s.schoolStudentId) === code && !lrn_isFalse_(s.active))[0] || null;
}
function lrn_studentById_(ss, studentId) {
  const list = sheetToObjects(getOrCreateSheet(ss, 'Students', ['studentId', 'schoolStudentId', 'firstName', 'lastName', 'nickname', 'gender', 'birthDate', 'phone', 'parentPhone', 'qrToken', 'active', 'createdAt']));
  return list.filter(s => s.studentId === studentId)[0] || null;
}
function lrn_fullName_(stu) { return stu ? (String(stu.firstName || '') + ' ' + String(stu.lastName || '')).trim() : ''; }

function lrn_csSheet_(ss) { return getOrCreateSheet(ss, 'CourseStudents', ['courseStudentId', 'courseSectionId', 'studentId', 'enrollmentId', 'studentNumber', 'active']); }

// ════════════════════════════════════════════════════════
// PUBLIC (นักเรียน)
// ════════════════════════════════════════════════════════
function lrn_joinInfo_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const os = lrn_findOnlineByCode_(ss, body.code);
  if (!os) return { ok: false, error: 'ไม่พบลิงก์เชิญนี้ หรือครูเปลี่ยนรหัสใหม่แล้ว' };
  const t = lrn_sectionTitle_(ss, os.courseSectionId);
  return { ok: true, courseSectionId: os.courseSectionId, subjectName: t.subjectName, sectionName: t.sectionName, gradeLevel: t.gradeLevel, open: !lrn_isFalse_(os.open) };
}

function lrn_login_(body) {
  const info = lrn_googleInfo_(body.idToken);
  if (!info) return { ok: false, error: 'ล็อกอิน Google ไม่สำเร็จ ลองใหม่อีกครั้ง' };
  const email = lrn_email_(info.email);
  if (!lrn_emailAllowed_(email) || !lrn_hdAllowed_(info.hd)) {
    return { ok: false, error: 'ใช้ได้เฉพาะอีเมลของโรงเรียน (@' + LRN_ALLOWED_DOMAINS[0] + ') เท่านั้น' };
  }
  return lrn_lock_(() => {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const acc = lrn_rows_(ss, 'LearnerAccounts').filter(r => lrn_email_(r.email) === email)[0];
    if (acc && lrn_isFalse_(acc.active)) return { ok: false, error: 'บัญชีนี้ถูกปิดการใช้งาน กรุณาติดต่อครู' };
    const token = 'kl_' + (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    const now = lrn_now_();
    lrn_sheet_(ss, 'LearnerSessions').appendRow([lrn_hash_(token), email, lrn_iso_(now), lrn_iso_(now + LRN_SESSION_DAYS * 86400000), lrn_iso_(now), 'false', String(body.device || '').slice(0, 120)]);
    if (acc) {
      const sh = lrn_sheet_(ss, 'LearnerAccounts');
      const f = lrn_findRow_(sh, 'email', acc.email);
      if (f) lrn_setCells_(sh, f, { lastLoginAt: lrn_iso_(now) });
    }
    return { ok: true, token: token, email: email, name: String(info.name || email) };
  });
}

function lrn_logout_(body) {
  const s = lrn_session_(body.token);
  if (!s) return { ok: true };
  lrn_lock_(() => {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = lrn_sheet_(ss, 'LearnerSessions');
    const f = lrn_findRow_(sh, 'tokenHash', s.hash);
    if (f) lrn_setCells_(sh, f, { revoked: 'true' });
    CacheService.getScriptCache().remove('ls:' + s.hash);
  });
  return { ok: true };
}

// สถานะของผู้เรียน: new (ยังไม่เคยขอ) | pending | active
function lrn_me_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const email = lrn_email_(s.email);
  const acc = lrn_rows_(ss, 'LearnerAccounts').filter(r => lrn_email_(r.email) === email && !lrn_isFalse_(r.active))[0] || null;
  const reqs = lrn_rows_(ss, 'LearnerRequests').filter(r => lrn_email_(r.email) === email);
  const out = { ok: true, email: email, courses: [], pending: [] };
  let student = null;
  if (acc) {
    student = lrn_studentById_(ss, acc.studentId);
    out.name = lrn_fullName_(student) || acc.name || '';
    out.firstName = student ? student.firstName : '';
    const cs = lrn_csSheet_(ss);
    const mine = sheetToObjects(cs).filter(r => r.studentId === acc.studentId && !lrn_isFalse_(r.active));
    const onlineMap = {};
    lrn_rows_(ss, 'OnlineSections').forEach(o => { onlineMap[o.courseSectionId] = o; });
    mine.forEach(r => {
      if (!onlineMap[r.courseSectionId]) return;            // แสดงเฉพาะวิชาที่เปิดเป็นออนไลน์
      const t = lrn_sectionTitle_(ss, r.courseSectionId);
      const sc = lrn_scoreSummary_(ss, r.courseSectionId, acc.studentId);
      out.courses.push({ courseSectionId: r.courseSectionId, subjectName: t.subjectName, sectionName: t.sectionName, gradeLevel: t.gradeLevel,
        earned: sc.earned, max: sc.max, graded: sc.graded, total: sc.total, todo: sc.todo });
    });
  }
  reqs.filter(r => r.status === 'pending').forEach(r => {
    const t = lrn_sectionTitle_(ss, r.courseSectionId);
    out.pending.push({ requestId: r.requestId, courseSectionId: r.courseSectionId, subjectName: t.subjectName, sectionName: t.sectionName,
      schoolStudentId: lrn_normStudentCode_(r.schoolStudentId), createdAt: r.createdAt });
  });
  out.state = out.courses.length ? 'active' : (out.pending.length ? 'pending' : 'new');
  out.bound = !!acc;
  const rejected = reqs.filter(r => r.status === 'rejected').pop();
  if (rejected && out.state === 'new') out.lastRejected = { createdAt: rejected.createdAt, decidedAt: rejected.decidedAt };
  return out;
}

function lrn_requestJoin_(body) {
  const s = lrn_requireSession_(body);
  const email = lrn_email_(s.email);
  lrn_failCheck_(email);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const os = lrn_findOnlineByCode_(ss, body.code);
  if (!os) { lrn_failBump_(email); return { ok: false, error: 'ไม่พบลิงก์เชิญนี้ หรือครูเปลี่ยนรหัสใหม่แล้ว' }; }
  if (lrn_isFalse_(os.open)) return { ok: false, error: 'วิชานี้ปิดรับลงทะเบียนอยู่ กรุณาติดต่อครู' };
  const code = lrn_normStudentCode_(body.schoolStudentId);
  if (code.length !== 5) return { ok: false, error: 'เลขประจำตัวต้องมี 5 หลัก' };
  const stu = lrn_studentByCode_(ss, code);
  if (!stu) { lrn_failBump_(email); return { ok: false, error: 'ไม่พบเลขประจำตัวนี้ในทะเบียนโรงเรียน ตรวจสอบอีกครั้ง หรือติดต่อครู' }; }

  return lrn_lock_(() => {
    const accs = lrn_rows_(ss, 'LearnerAccounts').filter(r => !lrn_isFalse_(r.active));
    const mine = accs.filter(a => lrn_email_(a.email) === email)[0];
    const owner = accs.filter(a => a.studentId === stu.studentId)[0];
    if (mine && mine.studentId !== stu.studentId) { lrn_failBump_(email); return { ok: false, error: 'อีเมลนี้ผูกกับเลขประจำตัวอื่นแล้ว กรุณาใช้เลขเดิม หรือติดต่อครู' }; }
    if (owner && lrn_email_(owner.email) !== email) { lrn_failBump_(email); return { ok: false, error: 'เลขประจำตัวนี้ผูกกับอีเมลอื่นแล้ว กรุณาติดต่อครู' }; }

    const csAll = sheetToObjects(lrn_csSheet_(ss));
    if (csAll.some(r => r.courseSectionId === os.courseSectionId && r.studentId === stu.studentId && !lrn_isFalse_(r.active))) {
      return { ok: true, already: true, state: 'active' };
    }
    const reqSheet = lrn_sheet_(ss, 'LearnerRequests');
    const pend = sheetToObjects(reqSheet).filter(r => lrn_email_(r.email) === email && r.courseSectionId === os.courseSectionId && r.status === 'pending')[0];
    if (pend) return { ok: true, already: true, state: 'pending', requestId: pend.requestId };

    const now = lrn_iso_();
    const requestId = lrn_id_('lrq');
    const auto = String(os.approvalMode) === 'auto' && !!mine && mine.studentId === stu.studentId;   // อัตโนมัติ เฉพาะอีเมลที่ผูกแล้วเท่านั้น
    reqSheet.appendRow([requestId, email, String(body.googleName || '').slice(0, 120), code, stu.studentId, os.courseSectionId, 'pending', now, '', '']);
    if (auto) {
      lrn_approveCore_(ss, requestId, 'auto');
      return { ok: true, state: 'active', requestId: requestId };
    }
    return { ok: true, state: 'pending', requestId: requestId };
  });
}

// ผลคะแนนรวมของผู้เรียนในห้อง (เฉพาะงานที่ครูให้คะแนนแล้ว)
function lrn_scoreSummary_(ss, courseSectionId, studentId) {
  const asg = lrn_assignments_(ss, courseSectionId);
  const scoreMap = {};
  sheetToObjects(getOrCreateSheet(ss, 'Scores', ['scoreId', 'assignmentId', 'studentId', 'score', 'updatedAt', 'updatedBy']))
    .forEach(r => { if (r.studentId === studentId && r.score !== '' && r.score !== null && r.score !== undefined) scoreMap[r.assignmentId] = Number(r.score); });
  let earned = 0, max = 0, graded = 0;
  asg.forEach(a => {
    if (scoreMap[a.assignmentId] !== undefined && isFinite(scoreMap[a.assignmentId])) { earned += scoreMap[a.assignmentId]; max += a.maxScore; graded++; }
  });
  return { earned: Math.round(earned * 100) / 100, max: max, graded: graded, total: asg.length, todo: asg.length - graded, scoreMap: scoreMap, assignments: asg };
}
function lrn_assignments_(ss, courseSectionId) {
  const rows = sheetToObjects(getOrCreateSheet(ss, 'Assignments', ['assignmentId', 'courseSectionId', 'scoreCategoryId', 'title', 'maxScore', 'type', 'dueDate', 'createdAt', 'targetSections']));
  return rows.filter(a => lrn_targets_(a.targetSections, a.courseSectionId).indexOf(courseSectionId) >= 0)
    .map(a => ({ assignmentId: a.assignmentId, title: a.title, maxScore: Number(a.maxScore || 0), scoreCategoryId: a.scoreCategoryId || '', type: a.type || 'general', dueDate: a.dueDate || '' }));
}

function lrn_course_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const email = lrn_email_(s.email);
  const courseSectionId = String(body.courseSectionId || '');
  const acc = lrn_rows_(ss, 'LearnerAccounts').filter(r => lrn_email_(r.email) === email && !lrn_isFalse_(r.active))[0];
  if (!acc) return { ok: false, error: 'ยังไม่ได้รับอนุมัติ' };
  const inCourse = sheetToObjects(lrn_csSheet_(ss)).some(r => r.courseSectionId === courseSectionId && r.studentId === acc.studentId && !lrn_isFalse_(r.active));
  const online = lrn_rows_(ss, 'OnlineSections').some(o => o.courseSectionId === courseSectionId);
  if (!inCourse || !online) return { ok: false, error: 'ไม่พบวิชานี้ในบัญชีของคุณ' };

  const sc = lrn_scoreSummary_(ss, courseSectionId, acc.studentId);
  const cats = sheetToObjects(getOrCreateSheet(ss, 'ScoreCategories', ['categoryId', 'courseSectionId', 'name', 'weight', 'order', 'createdAt']))
    .filter(c => c.courseSectionId === courseSectionId).sort((a, b) => Number(a.order || 999) - Number(b.order || 999));
  const catName = {}; cats.forEach(c => { catName[c.categoryId] = c.name; });
  const byCat = {};
  const assignments = sc.assignments.map(a => {
    const has = sc.scoreMap[a.assignmentId] !== undefined && isFinite(sc.scoreMap[a.assignmentId]);
    const cn = catName[a.scoreCategoryId] || 'อื่น ๆ';
    if (has) { const c = byCat[cn] || (byCat[cn] = { name: cn, earned: 0, max: 0 }); c.earned += sc.scoreMap[a.assignmentId]; c.max += a.maxScore; }
    return { assignmentId: a.assignmentId, title: a.title, maxScore: a.maxScore, category: cn, dueDate: a.dueDate,
      score: has ? sc.scoreMap[a.assignmentId] : null, status: has ? 'graded' : 'waiting' };
  });
  const categories = Object.keys(byCat).map(k => ({ name: byCat[k].name, earned: Math.round(byCat[k].earned * 100) / 100, max: byCat[k].max }));
  const t = lrn_sectionTitle_(ss, courseSectionId);
  return { ok: true, courseSectionId: courseSectionId, subjectName: t.subjectName, sectionName: t.sectionName, gradeLevel: t.gradeLevel,
    earned: sc.earned, max: sc.max, graded: sc.graded, total: sc.total, categories: categories, assignments: assignments };
}

// ════════════════════════════════════════════════════════
// TEACHER
// ════════════════════════════════════════════════════════
function lrn_cfg_(os) {
  return { enabled: true, joinCode: lrn_showCode_(os.joinCode), open: !lrn_isFalse_(os.open),
    approvalMode: String(os.approvalMode) === 'auto' ? 'auto' : 'manual', domains: LRN_ALLOWED_DOMAINS.slice() };
}

function lrn_getSection_(body, user) {
  const courseSectionId = String(body.courseSectionId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  lrn_requireTeacher_(ss, courseSectionId, user);
  const t = lrn_sectionTitle_(ss, courseSectionId);
  const os = lrn_rows_(ss, 'OnlineSections').filter(o => o.courseSectionId === courseSectionId)[0];
  if (!os) return { ok: true, enabled: false, subjectName: t.subjectName, sectionName: t.sectionName, domains: LRN_ALLOWED_DOMAINS.slice() };

  const stuMap = toMap(sheetToObjects(getOrCreateSheet(ss, 'Students', ['studentId', 'schoolStudentId', 'firstName', 'lastName', 'nickname', 'gender', 'birthDate', 'phone', 'parentPhone', 'qrToken', 'active', 'createdAt'])), 'studentId');
  const pending = lrn_rows_(ss, 'LearnerRequests').filter(r => r.courseSectionId === courseSectionId && r.status === 'pending').map(r => {
    const stu = stuMap[r.studentId];
    const reg = lrn_fullName_(stu);
    const g = lrn_normName_(r.googleName), rn = lrn_normName_(reg);
    const match = !!g && !!rn && (g === rn || rn.indexOf(g) >= 0 || g.indexOf(rn) >= 0);
    return { requestId: r.requestId, email: r.email, googleName: r.googleName, schoolStudentId: lrn_normStudentCode_(r.schoolStudentId),
      registeredName: reg, nameMatch: match, createdAt: r.createdAt };
  }).sort((a, b) => lrn_ms_(a.createdAt) - lrn_ms_(b.createdAt));

  const accByStu = {};
  lrn_rows_(ss, 'LearnerAccounts').forEach(a => { if (!lrn_isFalse_(a.active)) accByStu[a.studentId] = a; });
  const learners = sheetToObjects(lrn_csSheet_(ss))
    .filter(r => r.courseSectionId === courseSectionId && !lrn_isFalse_(r.active) && accByStu[r.studentId])
    .map(r => { const stu = stuMap[r.studentId] || {}; const a = accByStu[r.studentId];
      return { studentId: r.studentId, courseStudentId: r.courseStudentId, name: lrn_fullName_(stu), schoolStudentId: lrn_normStudentCode_(stu.schoolStudentId), email: a.email, lastLoginAt: a.lastLoginAt || '' }; })
    .sort((a, b) => String(a.schoolStudentId).localeCompare(String(b.schoolStudentId)));
  const cfg = lrn_cfg_(os);
  cfg.ok = true; cfg.subjectName = t.subjectName; cfg.sectionName = t.sectionName; cfg.pending = pending; cfg.learners = learners;
  return cfg;
}

function lrn_saveSection_(body, user) {
  const courseSectionId = String(body.courseSectionId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  lrn_requireTeacher_(ss, courseSectionId, user);
  return lrn_lock_(() => {
    const sh = lrn_sheet_(ss, 'OnlineSections');
    const all = sheetToObjects(sh);
    const found = lrn_findRow_(sh, 'courseSectionId', courseSectionId);
    const now = lrn_iso_();
    if (body.enabled === false) {
      if (found) sh.deleteRow(found.row);          // ปิดระบบออนไลน์ของห้องนี้ (นักเรียนที่เข้าแล้วยังอยู่ใน CourseStudents)
      return { ok: true, enabled: false };
    }
    if (!found) {
      const code = lrn_newCode_(all.map(o => lrn_normCode_(o.joinCode)));
      sh.appendRow([courseSectionId, code, 'true', body.approvalMode === 'auto' ? 'auto' : 'manual', now, now]);
    } else {
      const patch = { updatedAt: now };
      if (body.open !== undefined) patch.open = body.open ? 'true' : 'false';
      if (body.approvalMode !== undefined) patch.approvalMode = body.approvalMode === 'auto' ? 'auto' : 'manual';
      if (body.regenerate) patch.joinCode = lrn_newCode_(all.map(o => lrn_normCode_(o.joinCode)));
      lrn_setCells_(sh, found, patch);
    }
    const os = lrn_rows_(ss, 'OnlineSections').filter(o => o.courseSectionId === courseSectionId)[0];
    return { ok: true, config: lrn_cfg_(os) };
  });
}

// อนุมัติจริง: ผูกบัญชี + เพิ่มเข้า CourseStudents (เรียกภายใน lock แล้ว)
function lrn_approveCore_(ss, requestId, decidedBy) {
  const reqSheet = lrn_sheet_(ss, 'LearnerRequests');
  const f = lrn_findRow_(reqSheet, 'requestId', requestId);
  if (!f) throw new Error('ไม่พบคำขอ');
  const req = sheetToObjects(reqSheet).filter(r => r.requestId === requestId)[0];
  if (req.status !== 'pending') throw new Error('คำขอนี้ถูกดำเนินการแล้ว');
  const email = lrn_email_(req.email);

  const accSheet = lrn_sheet_(ss, 'LearnerAccounts');
  const accs = sheetToObjects(accSheet).filter(a => !lrn_isFalse_(a.active));
  const mine = accs.filter(a => lrn_email_(a.email) === email)[0];
  const owner = accs.filter(a => a.studentId === req.studentId)[0];
  if (mine && mine.studentId !== req.studentId) throw new Error('อีเมลนี้ผูกกับนักเรียนคนอื่นแล้ว');
  if (owner && lrn_email_(owner.email) !== email) throw new Error('เลขประจำตัวนี้ผูกกับอีเมลอื่นแล้ว');
  if (!mine) {
    const stu = lrn_studentById_(ss, req.studentId);
    accSheet.appendRow([email, req.studentId, lrn_fullName_(stu), 'true', lrn_iso_(), '']);
  }

  const cs = lrn_csSheet_(ss);
  const exist = sheetToObjects(cs);
  const act = exist.filter(r => r.courseSectionId === req.courseSectionId && r.studentId === req.studentId);
  if (!act.some(r => !lrn_isFalse_(r.active))) {
    const old = act[0] ? lrn_findRow_(cs, 'courseStudentId', act[0].courseStudentId) : null;
    if (old) lrn_setCells_(cs, old, { active: 'true' });                // เคยถูกนำออก → เปิดกลับ
    else {
      const nums = exist.filter(r => r.courseSectionId === req.courseSectionId).map(r => Number(r.studentNumber) || 0);
      cs.appendRow([lrn_id_('cs'), req.courseSectionId, req.studentId, '', (nums.length ? Math.max.apply(null, nums) : 0) + 1, 'true']);
    }
  }
  lrn_setCells_(reqSheet, f, { status: 'approved', decidedAt: lrn_iso_(), decidedBy: decidedBy });
}

function lrn_decide_(body, user) {
  const requestId = String(body.requestId || '');
  const decision = body.decision === 'approve' ? 'approve' : (body.decision === 'reject' ? 'reject' : '');
  if (!requestId || !decision) throw new Error('ข้อมูลไม่ครบ');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const req = lrn_rows_(ss, 'LearnerRequests').filter(r => r.requestId === requestId)[0];
  if (!req) throw new Error('ไม่พบคำขอ');
  lrn_requireTeacher_(ss, req.courseSectionId, user);
  return lrn_lock_(() => {
    if (decision === 'approve') {
      lrn_approveCore_(ss, requestId, user.memberId || user.email);
      return { ok: true, status: 'approved' };
    }
    const sh = lrn_sheet_(ss, 'LearnerRequests');
    const f = lrn_findRow_(sh, 'requestId', requestId);
    const cur = sheetToObjects(sh).filter(r => r.requestId === requestId)[0];
    if (cur.status !== 'pending') throw new Error('คำขอนี้ถูกดำเนินการแล้ว');
    lrn_setCells_(sh, f, { status: 'rejected', decidedAt: lrn_iso_(), decidedBy: user.memberId || user.email });
    return { ok: true, status: 'rejected' };
  });
}

function lrn_remove_(body, user) {
  const courseSectionId = String(body.courseSectionId || ''), studentId = String(body.studentId || '');
  if (!courseSectionId || !studentId) throw new Error('ข้อมูลไม่ครบ');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  lrn_requireTeacher_(ss, courseSectionId, user);
  return lrn_lock_(() => {
    const cs = lrn_csSheet_(ss);
    const row = sheetToObjects(cs).filter(r => r.courseSectionId === courseSectionId && r.studentId === studentId && !lrn_isFalse_(r.active))[0];
    if (!row) return { ok: false, error: 'ไม่พบนักเรียนคนนี้ในห้อง' };
    lrn_setCells_(cs, lrn_findRow_(cs, 'courseStudentId', row.courseStudentId), { active: 'false' });
    // คำขอที่อนุมัติแล้วของห้องนี้ → removed (ขอใหม่ได้) ; บัญชีและการผูกอีเมลยังคงอยู่
    const rs = lrn_sheet_(ss, 'LearnerRequests');
    sheetToObjects(rs).filter(r => r.courseSectionId === courseSectionId && r.studentId === studentId && r.status === 'approved').forEach(r => {
      lrn_setCells_(rs, lrn_findRow_(rs, 'requestId', r.requestId), { status: 'removed', decidedAt: lrn_iso_(), decidedBy: user.memberId || user.email });
    });
    return { ok: true };
  });
}
