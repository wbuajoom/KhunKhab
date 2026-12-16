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
//  Phase 2 (เส้นทางการเรียน)
//  - OnlineUnits     : หน่วยเรียนของห้อง (ลำดับ, วันเปิด, กำหนดเรียนให้จบ, เผยแพร่/ฉบับร่าง)
//  - OnlineItems     : รายการในหน่วย (video | reading | link | live | note) ; ลิงก์ของหน่วยที่ยังไม่เปิดไม่ถูกส่งไปเครื่องนักเรียน
//  - OnlineProgress  : ความคืบหน้ารายการ (studentId + itemId) — done = เรียนแล้ว (ติ๊กเอง หรือเปิดเอกสาร/ลิงก์/ข้อความ), openedAt = เวลาที่เปิดดูครั้งแรก (ระบบบันทึกเอง)
//  Phase 3 (ส่งงาน)
//  - OnlineSubmissions      : การส่งงานของนักเรียน 1 แถวต่อ (ใบงาน, นักเรียน) สถานะ submitted | returned | graded
//  - OnlineSubmissionPhotos : รูปงาน (ไฟล์เก็บใน Google Drive โฟลเดอร์ส่วนตัว KhunKhab-OnlineWork) ; ต้องรัน lrnSetupStorage หนึ่งครั้งเพื่ออนุมัติสิทธิ์ Drive
//  ชีตเดิมที่ขาดคอลัมน์ใหม่ ระบบเติมหัวคอลัมน์ให้เองตอนใช้งาน (ไม่ต้องรัน migrate)

const LRN_ALLOWED_DOMAINS = ['bp-school.ac.th'];
const LRN_CLIENT_ID = '275550795528-l1ea3np27p8qfm0ls7mdc1tba2mct0dt.apps.googleusercontent.com';
const LRN_SESSION_DAYS = 30;
const LRN_CACHE_SEC = 600;
const LRN_MAX_FAIL_PER_HOUR = 12;       // เลขประจำตัว/รหัสผิดต่ออีเมลต่อชั่วโมง
const LRN_CODE_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

const LRN_ACTIONS = ['getOnlineSection', 'saveOnlineSection', 'decideLearnerRequest', 'removeOnlineLearner',
                     'getOnlineContent', 'saveOnlineUnit', 'deleteOnlineUnit', 'saveOnlineItem', 'deleteOnlineItem', 'reorderOnline', 'getOnlineProgress',
                     'getOnlineWork', 'getOnlineSubmissions', 'getOnlineSubmission', 'getOnlinePhoto', 'gradeOnlineSubmission', 'returnOnlineSubmission'];
const LRN_PUBLIC_ACTIONS = ['learnerLogin', 'learnerJoinInfo', 'learnerRequestJoin', 'learnerMe', 'learnerCourse', 'learnerLogout', 'learnerPath', 'learnerMarkItem', 'learnerOpenItems',
                             'learnerWorkList', 'learnerWork', 'learnerUploadPhoto', 'learnerRemovePhoto', 'learnerPhoto', 'learnerSubmitWork',
                             'learnerExamStart', 'learnerExamSave', 'learnerExamSubmit', 'learnerExamResult'];

const LRN_HEADERS = {
  OnlineSections: ['courseSectionId', 'joinCode', 'open', 'approvalMode', 'createdAt', 'updatedAt', 'sequential'],
  LearnerAccounts: ['email', 'studentId', 'name', 'active', 'createdAt', 'lastLoginAt'],
  LearnerRequests: ['requestId', 'email', 'googleName', 'schoolStudentId', 'studentId', 'courseSectionId', 'status', 'createdAt', 'decidedAt', 'decidedBy'],
  LearnerSessions: ['tokenHash', 'email', 'createdAt', 'expiresAt', 'lastUsedAt', 'revoked', 'device', 'name'],
  OnlineUnits: ['unitId', 'courseSectionId', 'order', 'title', 'description', 'openDate', 'dueDate', 'published', 'createdAt', 'updatedAt'],
  OnlineItems: ['itemId', 'unitId', 'courseSectionId', 'order', 'kind', 'title', 'url', 'note', 'startDate', 'startTime', 'required', 'createdAt', 'updatedAt', 'refId', 'config'],
  OnlineProgress: ['studentId', 'itemId', 'courseSectionId', 'done', 'doneAt', 'updatedAt', 'openedAt'],
  OnlineSubmissions: ['submissionId', 'assignmentId', 'courseSectionId', 'studentId', 'status', 'submittedAt', 'updatedAt', 'isLate', 'studentNote', 'teacherNote', 'gradedAt'],
  OnlineSubmissionPhotos: ['photoId', 'submissionId', 'studentId', 'assignmentId', 'fileId', 'order', 'bytes', 'createdAt'],
  OnlineExamAttempts: ['attemptId', 'itemId', 'courseSectionId', 'studentId', 'attemptNo', 'status', 'seed', 'startedAt', 'submittedAt', 'answers', 'score', 'updatedAt']
};
const LRN_PHOTO_MAX = 5;                  // รูปต่อการส่ง 1 ครั้ง
const LRN_PHOTO_BYTES = 1500000;          // ขนาดรูปหลังย่อ (ไบต์) ฝั่งนักเรียนย่อให้ ~300-500 KB
const LRN_UPLOADS_PER_HOUR = 60;
const LRN_KINDS = ['video', 'reading', 'link', 'live', 'note', 'worksheet', 'exam'];
const LRN_INACTIVE_DAYS = 7;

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
  if (action === 'getOnlineContent')     return lrn_getContent_(body, user);
  if (action === 'saveOnlineUnit')       return lrn_saveUnit_(body, user);
  if (action === 'deleteOnlineUnit')     return lrn_deleteUnit_(body, user);
  if (action === 'saveOnlineItem')       return lrn_saveItem_(body, user);
  if (action === 'deleteOnlineItem')     return lrn_deleteItem_(body, user);
  if (action === 'reorderOnline')        return lrn_reorder_(body, user);
  if (action === 'getOnlineProgress')    return lrn_getProgress_(body, user);
  if (action === 'getOnlineWork')           return lrn_getWork_(body, user);
  if (action === 'getOnlineSubmissions')    return lrn_getSubmissions_(body, user);
  if (action === 'getOnlineSubmission')     return lrn_getSubmission_(body, user);
  if (action === 'getOnlinePhoto')          return lrn_getPhoto_(body, user);
  if (action === 'gradeOnlineSubmission')   return lrn_gradeSubmission_(body, user);
  if (action === 'returnOnlineSubmission')  return lrn_returnSubmission_(body, user);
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
  if (action === 'learnerPath')        return lrn_path_(body);
  if (action === 'learnerMarkItem')    return lrn_markItem_(body);
  if (action === 'learnerOpenItems')   return lrn_openItems_(body);
  if (action === 'learnerWorkList')    return lrn_workList_(body);
  if (action === 'learnerWork')        return lrn_work_(body);
  if (action === 'learnerUploadPhoto') return lrn_uploadPhoto_(body);
  if (action === 'learnerRemovePhoto') return lrn_removePhoto_(body);
  if (action === 'learnerPhoto')       return lrn_studentPhoto_(body);
  if (action === 'learnerSubmitWork')  return lrn_submitWork_(body);
  if (action === 'learnerExamStart')   return lrn_examStart_(body);
  if (action === 'learnerExamSave')    return lrn_examSave_(body);
  if (action === 'learnerExamSubmit')  return lrn_examSubmit_(body);
  if (action === 'learnerExamResult')  return lrn_examResult_(body);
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
var LRN_HDR_OK = {};
function lrn_sheet_(ss, name) {
  const sh = getOrCreateSheet(ss, name, LRN_HEADERS[name]);
  if (!LRN_HDR_OK[name]) {                       // ชีตเก่าขาดคอลัมน์ใหม่ → เติมหัวคอลัมน์ต่อท้าย (ครั้งเดียวต่อการรัน)
    const want = LRN_HEADERS[name];
    const have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
    const miss = want.filter(h => have.indexOf(h) < 0);
    if (miss.length) {
      let col = have.length;
      while (col > 0 && have[col - 1] === '') col--;
      sh.getRange(1, col + 1, 1, miss.length).setValues([miss]);
    }
    LRN_HDR_OK[name] = true;
  }
  return sh;
}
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
// กันสูตรในชีต: ข้อความที่ขึ้นต้นด้วย = + - @ ให้เป็นข้อความธรรมดา
function lrn_cell_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function lrn_txt_(v, max, label, required) {
  v = String(v == null ? '' : v).trim();
  if (required && !v) throw new Error('กรุณาใส่' + label);
  if (v.length > max) throw new Error(label + 'ยาวเกินไป (ไม่เกิน ' + max + ' ตัวอักษร)');
  return v;
}
function lrn_validDate_(s) {
  s = String(s == null ? '' : s).trim();
  if (!s) return '';
  const d = /^\d{4}-\d{2}-\d{2}$/.test(s) ? new Date(s + 'T00:00:00Z') : null;
  if (!d || isNaN(d.getTime()) || d.toISOString().slice(0, 10) !== s) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
  return s;
}
function lrn_validTime_(s) {
  s = String(s == null ? '' : s).trim();
  if (!s) return '';
  if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(s)) throw new Error('เวลาต้องเป็นรูปแบบ 09:30');
  return s;
}
function lrn_validUrl_(s, required) {
  s = String(s == null ? '' : s).trim();
  if (!s) { if (required) throw new Error('กรุณาใส่ลิงก์'); return ''; }
  if (s.length > 500 || !/^https?:\/\/[^\s]+$/i.test(s)) throw new Error('ลิงก์ต้องขึ้นต้นด้วย https:// และไม่มีช่องว่าง');
  return s;
}
function lrn_todayStr_() { return new Date(lrn_now_() + 7 * 3600000).toISOString().slice(0, 10); }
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
    try { const c = JSON.parse(hit); if (c.exp > lrn_now_()) return { email: c.email, hash: hash, name: c.name || '' }; } catch (e) {}
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const row = lrn_rows_(ss, 'LearnerSessions').filter(r => r.tokenHash === hash)[0];
  if (!row || lrn_isTrue_(row.revoked) || lrn_ms_(row.expiresAt) < lrn_now_()) return null;
  if (!lrn_emailAllowed_(row.email)) return null;
  cache.put('ls:' + hash, JSON.stringify({ email: row.email, name: row.name || '', exp: Math.min(lrn_ms_(row.expiresAt), lrn_now_() + LRN_CACHE_SEC * 1000) }), LRN_CACHE_SEC);
  return { email: row.email, hash: hash, name: row.name || '' };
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
    lrn_sheet_(ss, 'LearnerSessions').appendRow([lrn_hash_(token), email, lrn_iso_(now), lrn_iso_(now + LRN_SESSION_DAYS * 86400000), lrn_iso_(now), 'false', String(body.device || '').slice(0, 120), lrn_cell_(String(info.name || '').slice(0, 120))]);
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
    const pathAll = lrn_pathLoad_(ss);
    const stState = lrn_studentState_(ss, acc.studentId);
    pathAll.work = stState.work;
    const doneSet = stState.doneSet;
    mine.forEach(r => {
      if (!onlineMap[r.courseSectionId]) return;            // แสดงเฉพาะวิชาที่เปิดเป็นออนไลน์
      const t = lrn_sectionTitle_(ss, r.courseSectionId);
      const sc = lrn_scoreSummary_(ss, r.courseSectionId, acc.studentId);
      const pc = lrn_pathCompute_(pathAll, r.courseSectionId, doneSet, lrn_isTrue_(onlineMap[r.courseSectionId].sequential));
      out.courses.push({ courseSectionId: r.courseSectionId, subjectName: t.subjectName, sectionName: t.sectionName, gradeLevel: t.gradeLevel,
        earned: sc.earned, max: sc.max, graded: sc.graded, total: sc.total, todo: sc.todo,
        hasPath: pc.units.length > 0, unitsTotal: pc.unitsTotal, unitsDone: pc.unitsDone, percent: pc.percent, next: pc.next,
        workTodo: lrn_workCounts_(stState.work, r.courseSectionId) });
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
    reqSheet.appendRow([requestId, email, lrn_cell_(s.name), code, stu.studentId, os.courseSectionId, 'pending', now, '', '']);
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
  return rows.filter(a => !lrn_isFalse_(a.countScore) && lrn_targets_(a.targetSections, a.courseSectionId).indexOf(courseSectionId) >= 0)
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
    approvalMode: String(os.approvalMode) === 'auto' ? 'auto' : 'manual', sequential: lrn_isTrue_(os.sequential), domains: LRN_ALLOWED_DOMAINS.slice() };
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
      sh.appendRow([courseSectionId, code, 'true', body.approvalMode === 'auto' ? 'auto' : 'manual', now, now, body.sequential ? 'true' : 'false']);
    } else {
      const patch = { updatedAt: now };
      if (body.open !== undefined) patch.open = body.open ? 'true' : 'false';
      if (body.approvalMode !== undefined) patch.approvalMode = body.approvalMode === 'auto' ? 'auto' : 'manual';
      if (body.sequential !== undefined) patch.sequential = body.sequential ? 'true' : 'false';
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

// ════════════════════════════════════════════════════════
// PHASE 2 — เส้นทางการเรียน (หน่วย / รายการ / ความคืบหน้า)
// ════════════════════════════════════════════════════════
function lrn_byOrder_(a, b) { return (Number(a.order) || 0) - (Number(b.order) || 0) || String(a.createdAt).localeCompare(String(b.createdAt)); }
function lrn_secKey_(r) { return String(r.courseSectionId); }

// อ่านหน่วย/รายการทั้งหมดครั้งเดียว จัดกลุ่มตามห้อง
function lrn_pathLoad_(ss) {
  const units = {}, items = {};
  lrn_rows_(ss, 'OnlineUnits').forEach(u => { (units[lrn_secKey_(u)] = units[lrn_secKey_(u)] || []).push(u); });
  lrn_rows_(ss, 'OnlineItems').forEach(i => { (items[i.unitId] = items[i.unitId] || []).push(i); });
  return { units: units, items: items };
}
function lrn_doneSet_(ss, studentId) {
  const set = {};
  lrn_rows_(ss, 'OnlineProgress').forEach(r => { if (r.studentId === studentId && lrn_isTrue_(r.done)) set[r.itemId] = r.doneAt || true; });
  return set;
}
// รายการที่ผู้เรียนเปิดดูแล้ว (ระบบบันทึกเอง) — รวมรายการที่ติ๊กเสร็จแล้วด้วย
function lrn_openedSet_(ss, studentId) {
  const set = {};
  lrn_rows_(ss, 'OnlineProgress').forEach(r => { if (r.studentId === studentId && (r.openedAt || lrn_isTrue_(r.done))) set[r.itemId] = true; });
  return set;
}
// คำนวณเส้นทางของผู้เรียนหนึ่งคนในห้องหนึ่ง
// หน่วยจะ "ล็อก" เมื่อ ยังไม่ถึงวันเปิด (date) หรือ (โหมดเรียนตามลำดับ) หน่วยก่อนหน้ายังเรียนไม่ครบ (prev)
// ลิงก์/เนื้อหาของหน่วยที่ล็อกไม่ถูกส่งออกไป
function lrn_pathCompute_(all, courseSectionId, doneSet, sequential) {
  const today = lrn_todayStr_();
  const us = (all.units[courseSectionId] || []).filter(u => !lrn_isFalse_(u.published)).sort(lrn_byOrder_);
  const out = { units: [], unitsTotal: 0, unitsDone: 0, percent: 0, next: null };
  let reqAll = 0, reqDone = 0, blocked = false;
  us.forEach(u => {
    const its = (all.items[u.unitId] || []).slice().sort(lrn_byOrder_);
    let req = its.filter(i => !lrn_isFalse_(i.required));
    if (!req.length) req = its;
    const rDone = req.filter(i => doneSet[i.itemId]).length;
    const complete = its.length > 0 && rDone === req.length;
    const dateLocked = !!u.openDate && String(u.openDate) > today;
    const locked = dateLocked ? 'date' : (sequential && blocked ? 'prev' : null);
    const overdue = !!u.dueDate && String(u.dueDate) < today && !complete && its.length > 0;
    const unit = { unitId: u.unitId, order: Number(u.order) || 0, title: u.title, description: u.description || '', openDate: u.openDate || '', dueDate: u.dueDate || '',
      locked: locked, complete: complete, overdue: overdue, itemCount: its.length, requiredCount: req.length, requiredDone: rDone };
    if (!locked) {
      unit.items = its.map(i => ({ itemId: i.itemId, kind: i.kind, title: i.title, url: i.url || '', note: i.note || '',
        startDate: i.startDate || '', startTime: i.startTime || '', required: !lrn_isFalse_(i.required), done: !!doneSet[i.itemId],
        opened: !!doneSet[i.itemId] || !!(all.opened && all.opened[i.itemId]), refId: i.refId || '', work: i.kind === 'worksheet' ? ((all.work && all.work[i.refId]) || null) : null,
        exam: i.kind === 'exam' ? lrn_examBrief_(i, all.exams && all.exams[i.itemId], all.examAsg && all.examAsg[i.refId]) : null }));
    }
    if (its.length > 0) {
      out.unitsTotal++; if (complete) out.unitsDone++;
      reqAll += req.length; reqDone += rDone;
      if (!complete) blocked = true;                       // หน่วยถัดไปจะล็อกในโหมดตามลำดับ
    }
    if (!locked && !complete && !out.next && its.length > 0) {
      const nx = its.filter(i => !doneSet[i.itemId])[0];
      if (nx) out.next = { unitId: u.unitId, unitTitle: u.title, itemId: nx.itemId, itemTitle: nx.title, kind: nx.kind };
    }
    out.units.push(unit);
  });
  out.percent = reqAll ? Math.round(reqDone / reqAll * 100) : 0;
  return out;
}

function lrn_memberCheck_(ss, email, courseSectionId) {
  const acc = lrn_rows_(ss, 'LearnerAccounts').filter(r => lrn_email_(r.email) === email && !lrn_isFalse_(r.active))[0];
  if (!acc) throw new Error('ยังไม่ได้รับอนุมัติ');
  const inCourse = sheetToObjects(lrn_csSheet_(ss)).some(r => r.courseSectionId === courseSectionId && r.studentId === acc.studentId && !lrn_isFalse_(r.active));
  const os = lrn_rows_(ss, 'OnlineSections').filter(o => o.courseSectionId === courseSectionId)[0];
  if (!inCourse || !os) throw new Error('ไม่พบวิชานี้ในบัญชีของคุณ');
  return { acc: acc, os: os };
}

function lrn_path_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const courseSectionId = String(body.courseSectionId || '');
  const m = lrn_memberCheck_(ss, lrn_email_(s.email), courseSectionId);
  return lrn_pathResponse_(ss, courseSectionId, m);
}
function lrn_pathResponse_(ss, courseSectionId, m) {
  const all = lrn_pathLoad_(ss), st = lrn_studentState_(ss, m.acc.studentId);
  all.work = st.work; all.opened = st.opened; all.exams = st.exams; all.examAsg = st.examAsg;
  const pc = lrn_pathCompute_(all, courseSectionId, st.doneSet, lrn_isTrue_(m.os.sequential));
  const t = lrn_sectionTitle_(ss, courseSectionId);
  pc.ok = true; pc.courseSectionId = courseSectionId; pc.subjectName = t.subjectName; pc.sectionName = t.sectionName; pc.gradeLevel = t.gradeLevel;
  pc.sequential = lrn_isTrue_(m.os.sequential); pc.today = lrn_todayStr_();
  return pc;
}

// ติ๊ก/ยกเลิกว่าเรียนรายการนี้แล้ว (ทำได้เฉพาะหน่วยที่เปิดอยู่)
function lrn_markItem_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const courseSectionId = String(body.courseSectionId || ''), itemId = String(body.itemId || '');
  const done = body.done !== false && String(body.done).toLowerCase() !== 'false';
  const m = lrn_memberCheck_(ss, lrn_email_(s.email), courseSectionId);
  return lrn_lock_(() => {
    const all = lrn_pathLoad_(ss);
    const item = lrn_rows_(ss, 'OnlineItems').filter(i => i.itemId === itemId && i.courseSectionId === courseSectionId)[0];
    if (!item) throw new Error('ไม่พบรายการนี้');
    const st = lrn_studentState_(ss, m.acc.studentId);
    all.work = st.work; all.opened = st.opened; all.exams = st.exams; all.examAsg = st.examAsg;
    if (item.kind === 'worksheet') throw new Error('ใบงานนับว่าเรียนแล้วเมื่อส่งงาน กดปุ่มส่งงานได้เลย');
    if (item.kind === 'exam') throw new Error('แบบทดสอบนับว่าเรียนแล้วเมื่อส่งคำตอบ กดปุ่มทำแบบทดสอบได้เลย');
    const pc = lrn_pathCompute_(all, courseSectionId, st.doneSet, lrn_isTrue_(m.os.sequential));
    const unit = pc.units.filter(u => u.unitId === item.unitId)[0];
    if (!unit) throw new Error('หน่วยนี้ยังไม่เปิดให้เรียน');
    if (unit.locked) throw new Error(unit.locked === 'date' ? 'หน่วยนี้ยังไม่ถึงวันเปิดเรียน' : 'ต้องเรียนหน่วยก่อนหน้าให้ครบก่อน');
    const sh = lrn_sheet_(ss, 'OnlineProgress');
    const data = sh.getDataRange().getValues();
    const h = data[0].map(String), iS = h.indexOf('studentId'), iI = h.indexOf('itemId');
    const now = lrn_iso_();
    let row = 0;
    for (let i = 1; i < data.length; i++) if (String(data[i][iS]) === m.acc.studentId && String(data[i][iI]) === itemId) { row = i + 1; break; }
    if (row) {
      lrn_setCells_(sh, { row: row, headers: h }, { done: done ? 'true' : 'false', doneAt: done ? now : '', updatedAt: now });
    } else if (done) {
      sh.appendRow([m.acc.studentId, itemId, courseSectionId, 'true', now, now, '']);
    }
    return lrn_pathResponse_(ss, courseSectionId, m);
  });
}

// ระบบบันทึกเองว่านักเรียนเปิดดูรายการ (กดลิงก์ หรือเปิดหน่วยที่มีข้อความ)
//  - เอกสารอ่าน / ลิงก์ / ข้อความ : นับว่าเรียนแล้วทันทีเมื่อเปิดครั้งแรก
//  - วิดีโอ / เรียนสด : บันทึกแค่ "เปิดแล้ว" นักเรียนต้องติ๊กเองเมื่อเรียนจบ (ระบบไม่รู้ว่าดูจบหรือไม่)
//  - ติ๊กออกเอง → ไม่ติ๊กกลับให้ซ้ำอัตโนมัติ (นับเฉพาะการเปิดครั้งแรก)
const LRN_AUTODONE_KINDS = ['reading', 'link', 'note'];
function lrn_openItems_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const courseSectionId = String(body.courseSectionId || '');
  let ids = Array.isArray(body.itemIds) ? body.itemIds : [body.itemId];
  ids = ids.map(x => String(x || '')).filter(x => x).slice(0, 30);
  const m = lrn_memberCheck_(ss, lrn_email_(s.email), courseSectionId);
  return lrn_lock_(() => {
    const all = lrn_pathLoad_(ss);
    const st = lrn_studentState_(ss, m.acc.studentId);
    all.work = st.work; all.opened = st.opened; all.exams = st.exams; all.examAsg = st.examAsg;
    const pc = lrn_pathCompute_(all, courseSectionId, st.doneSet, lrn_isTrue_(m.os.sequential));
    const openUnits = {}; pc.units.forEach(u => { if (!u.locked) openUnits[u.unitId] = true; });
    const items = lrn_rows_(ss, 'OnlineItems').filter(i => i.courseSectionId === courseSectionId && ids.indexOf(i.itemId) >= 0 && i.kind !== 'worksheet' && i.kind !== 'exam' && openUnits[i.unitId]);
    if (items.length) {
      const sh = lrn_sheet_(ss, 'OnlineProgress');
      const data = sh.getDataRange().getValues();
      const h = data[0].map(String), iS = h.indexOf('studentId'), iI = h.indexOf('itemId'), iD = h.indexOf('done'), iO = h.indexOf('openedAt');
      const rowOf = {};
      for (let i = 1; i < data.length; i++) if (String(data[i][iS]) === m.acc.studentId) rowOf[String(data[i][iI])] = i;
      const now = lrn_iso_();
      items.forEach(it => {
        const auto = LRN_AUTODONE_KINDS.indexOf(it.kind) >= 0;
        const ri = rowOf[it.itemId];
        if (ri === undefined) {
          sh.appendRow([m.acc.studentId, it.itemId, courseSectionId, auto ? 'true' : 'false', auto ? now : '', now, now]);
        } else if (!data[ri][iO]) {
          const found = { row: ri + 1, headers: h };
          const patch = { openedAt: now, updatedAt: now };
          if (auto && !lrn_isTrue_(data[ri][iD]) && String(data[ri][iD]) === '') { patch.done = 'true'; patch.doneAt = now; }
          lrn_setCells_(sh, found, patch);
        }
      });
    }
    return lrn_pathResponse_(ss, courseSectionId, m);
  });
}

// ════════════════════════════════════════════════════════
// TEACHER — เนื้อหา
// ════════════════════════════════════════════════════════
function lrn_unitOut_(u) {
  return { unitId: u.unitId, order: Number(u.order) || 0, title: u.title, description: u.description || '', openDate: u.openDate || '', dueDate: u.dueDate || '', published: !lrn_isFalse_(u.published) };
}
function lrn_itemOut_(i) {
  return { itemId: i.itemId, unitId: i.unitId, order: Number(i.order) || 0, kind: i.kind, title: i.title, url: i.url || '', note: i.note || '',
    startDate: i.startDate || '', startTime: i.startTime || '', required: !lrn_isFalse_(i.required), refId: i.refId || '',
    config: i.kind === 'exam' ? lrn_examCfg_(i.config) : null };
}

function lrn_getContent_(body, user) {
  const courseSectionId = String(body.courseSectionId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  lrn_requireTeacher_(ss, courseSectionId, user);
  const all = lrn_pathLoad_(ss);
  const os = lrn_rows_(ss, 'OnlineSections').filter(o => o.courseSectionId === courseSectionId)[0];
  const units = (all.units[courseSectionId] || []).slice().sort(lrn_byOrder_).map(u => {
    const o = lrn_unitOut_(u);
    o.items = (all.items[u.unitId] || []).slice().sort(lrn_byOrder_).map(lrn_itemOut_);
    return o;
  });
  return { ok: true, enabled: !!os, sequential: !!os && lrn_isTrue_(os.sequential), units: units, exams: lrn_sectionExams_(ss, courseSectionId) };
}

function lrn_saveUnit_(body, user) {
  const courseSectionId = String(body.courseSectionId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  lrn_requireTeacher_(ss, courseSectionId, user);
  const title = lrn_txt_(body.title, 120, 'ชื่อหน่วย', true);
  const description = lrn_txt_(body.description, 1000, 'คำอธิบาย', false);
  const openDate = lrn_validDate_(body.openDate), dueDate = lrn_validDate_(body.dueDate);
  if (openDate && dueDate && dueDate < openDate) throw new Error('กำหนดเรียนให้จบต้องไม่ก่อนวันเปิดหน่วย');
  const published = body.published === false || String(body.published).toLowerCase() === 'false' ? 'false' : 'true';
  return lrn_lock_(() => {
    const sh = lrn_sheet_(ss, 'OnlineUnits');
    const now = lrn_iso_();
    if (body.unitId) {
      const f = lrn_findRow_(sh, 'unitId', body.unitId);
      const cur = f && sheetToObjects(sh).filter(u => u.unitId === body.unitId)[0];
      if (!cur || cur.courseSectionId !== courseSectionId) throw new Error('ไม่พบหน่วยนี้');
      lrn_setCells_(sh, f, { title: lrn_cell_(title), description: lrn_cell_(description), openDate: openDate, dueDate: dueDate, published: published, updatedAt: now });
      return { ok: true, unitId: body.unitId };
    }
    const orders = sheetToObjects(sh).filter(u => u.courseSectionId === courseSectionId).map(u => Number(u.order) || 0);
    const unitId = lrn_id_('unt');
    sh.appendRow([unitId, courseSectionId, (orders.length ? Math.max.apply(null, orders) : 0) + 1, lrn_cell_(title), lrn_cell_(description), openDate, dueDate, published, now, now]);
    return { ok: true, unitId: unitId };
  });
}

// ลบแถวตามเงื่อนไข (จากล่างขึ้นบน)
function lrn_deleteWhere_(sheet, pred) {
  const data = sheet.getDataRange().getValues();
  const h = data[0].map(String);
  for (let i = data.length - 1; i >= 1; i--) {
    const o = {}; h.forEach((k, j) => { o[k] = data[i][j]; });
    if (pred(o)) sheet.deleteRow(i + 1);
  }
}
function lrn_progressCount_(ss, itemIds) {
  const set = {}; itemIds.forEach(i => { set[i] = 1; });
  const students = {};
  lrn_rows_(ss, 'OnlineProgress').forEach(r => { if (set[r.itemId] && lrn_isTrue_(r.done)) students[r.studentId] = 1; });
  lrn_rows_(ss, 'OnlineExamAttempts').forEach(r => { if (set[r.itemId] && r.status !== 'running') students[r.studentId] = 1; });
  return Object.keys(students).length;
}

function lrn_deleteUnit_(body, user) {
  const unitId = String(body.unitId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const unit = lrn_rows_(ss, 'OnlineUnits').filter(u => u.unitId === unitId)[0];
  if (!unit) throw new Error('ไม่พบหน่วยนี้');
  lrn_requireTeacher_(ss, unit.courseSectionId, user);
  return lrn_lock_(() => {
    const itemIds = lrn_rows_(ss, 'OnlineItems').filter(i => i.unitId === unitId).map(i => i.itemId);
    const n = lrn_progressCount_(ss, itemIds);
    if (n > 0 && !body.force) return { ok: false, needsConfirm: true, learnerCount: n, error: 'มีนักเรียน ' + n + ' คนเรียนหน่วยนี้แล้ว ถ้าลบ ความคืบหน้าของหน่วยนี้จะหายไป' };
    const idSet = {}; itemIds.forEach(i => { idSet[i] = 1; });
    lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineExamAttempts'), r => idSet[String(r.itemId)]);
    lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineProgress'), r => idSet[String(r.itemId)]);
    lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineItems'), r => String(r.unitId) === unitId);
    lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineUnits'), r => String(r.unitId) === unitId);
    return { ok: true };
  });
}

function lrn_saveItem_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let unitId = String(body.unitId || ''), existing = null;
  if (body.itemId) {
    existing = lrn_rows_(ss, 'OnlineItems').filter(i => i.itemId === body.itemId)[0];
    if (!existing) throw new Error('ไม่พบรายการนี้');
    unitId = existing.unitId;
  }
  const unit = lrn_rows_(ss, 'OnlineUnits').filter(u => u.unitId === unitId)[0];
  if (!unit) throw new Error('ไม่พบหน่วยนี้');
  lrn_requireTeacher_(ss, unit.courseSectionId, user);
  const kind = String(body.kind || '');
  if (LRN_KINDS.indexOf(kind) < 0) throw new Error('ชนิดรายการไม่ถูกต้อง');
  let refId = '', titleIn = body.title;
  if (kind === 'worksheet') {
    refId = String(body.refId || '');
    const wa = lrn_workAssignments_(ss).filter(a => a.assignmentId === refId && lrn_targets_(a.targetSections, a.courseSectionId).indexOf(unit.courseSectionId) >= 0)[0];
    if (!wa) throw new Error('ไม่พบใบงานที่มอบหมายให้ห้องนี้ — มอบหมายใบงานให้ห้องนี้ก่อน');
    if (!String(titleIn || '').trim()) titleIn = wa.title;
  }
  let config = '';
  if (kind === 'exam') {
    refId = String(body.refId || '');
    const ea = lrn_examAssignments_(ss).filter(a => a.assignmentId === refId && lrn_targets_(a.targetSections, a.courseSectionId).indexOf(unit.courseSectionId) >= 0)[0];
    if (!ea) throw new Error('ไม่พบข้อสอบที่มอบหมายให้ห้องนี้ — มอบหมายข้อสอบให้ห้องนี้ก่อน');
    const miss = exo_ready_(exo_loadExam_(ss, ea.examId));
    if (miss) throw new Error('ข้อสอบนี้ยังไม่พร้อมให้นักเรียนทำเอง: ' + miss);
    if (!String(titleIn || '').trim()) titleIn = ea.title;
    config = JSON.stringify(lrn_examCfgIn_(body.config));
  }
  const title = lrn_txt_(titleIn, 160, 'ชื่อรายการ', true);
  const note = lrn_txt_(body.note, 2000, 'ข้อความ', kind === 'note');
  const url = lrn_validUrl_(body.url, kind === 'video' || kind === 'reading' || kind === 'link');
  let startDate = '', startTime = '';
  if (kind === 'live') {
    startDate = lrn_validDate_(body.startDate); if (!startDate) throw new Error('กรุณาเลือกวันที่เรียนสด');
    startTime = lrn_validTime_(body.startTime); if (!startTime) throw new Error('กรุณาใส่เวลาเรียนสด เช่น 09:30');
  }
  const required = body.required === false || String(body.required).toLowerCase() === 'false' ? 'false' : 'true';
  return lrn_lock_(() => {
    const sh = lrn_sheet_(ss, 'OnlineItems');
    const now = lrn_iso_();
    if (existing) {
      lrn_setCells_(sh, lrn_findRow_(sh, 'itemId', existing.itemId), { kind: kind, title: lrn_cell_(title), url: url, note: lrn_cell_(note), startDate: startDate, startTime: startTime, required: required, refId: refId, config: config, updatedAt: now });
      return { ok: true, itemId: existing.itemId };
    }
    const orders = sheetToObjects(sh).filter(i => i.unitId === unitId).map(i => Number(i.order) || 0);
    const itemId = lrn_id_('itm');
    sh.appendRow([itemId, unitId, unit.courseSectionId, (orders.length ? Math.max.apply(null, orders) : 0) + 1, kind, lrn_cell_(title), url, lrn_cell_(note), startDate, startTime, required, now, now, refId, config]);
    return { ok: true, itemId: itemId };
  });
}

function lrn_deleteItem_(body, user) {
  const itemId = String(body.itemId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const item = lrn_rows_(ss, 'OnlineItems').filter(i => i.itemId === itemId)[0];
  if (!item) throw new Error('ไม่พบรายการนี้');
  lrn_requireTeacher_(ss, item.courseSectionId, user);
  return lrn_lock_(() => {
    const n = lrn_progressCount_(ss, [itemId]);
    if (n > 0 && !body.force) return { ok: false, needsConfirm: true, learnerCount: n, error: 'มีนักเรียน ' + n + ' คนติ๊กว่าเรียนรายการนี้แล้ว ถ้าลบ ความคืบหน้าส่วนนี้จะหายไป' };
    lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineExamAttempts'), r => String(r.itemId) === itemId);
    lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineProgress'), r => String(r.itemId) === itemId);
    lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineItems'), r => String(r.itemId) === itemId);
    return { ok: true };
  });
}

// ย้ายหน่วย/รายการขึ้น (dir = -1) หรือลง (dir = 1) โดยสลับลำดับกับตัวข้างเคียง
function lrn_reorder_(body, user) {
  const kind = body.kind === 'item' ? 'item' : 'unit';
  const dir = Number(body.dir) < 0 ? -1 : 1;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = kind === 'item' ? 'OnlineItems' : 'OnlineUnits', idField = kind === 'item' ? 'itemId' : 'unitId';
  const sh = lrn_sheet_(ss, sheetName);
  const all = sheetToObjects(sh);
  const me = all.filter(r => r[idField] === String(body.id || ''))[0];
  if (!me) throw new Error('ไม่พบรายการ');
  lrn_requireTeacher_(ss, me.courseSectionId, user);
  return lrn_lock_(() => {
    const sibs = sheetToObjects(sh).filter(r => kind === 'item' ? r.unitId === me.unitId : r.courseSectionId === me.courseSectionId).sort(lrn_byOrder_);
    const idx = sibs.findIndex(r => r[idField] === me[idField]);
    const other = sibs[idx + dir];
    if (!other) return { ok: true, moved: false };
    // กำหนดลำดับใหม่ให้เรียงต่อเนื่อง 1..n แล้วสลับ
    const seq = sibs.map(r => r[idField]);
    seq[idx] = other[idField]; seq[idx + dir] = me[idField];
    seq.forEach((id, k) => { const f = lrn_findRow_(sh, idField, id); lrn_setCells_(sh, f, { order: k + 1 }); });
    return { ok: true, moved: true };
  });
}

// ════════════════════════════════════════════════════════
// TEACHER — ความคืบหน้าของนักเรียนออนไลน์
// ════════════════════════════════════════════════════════
function lrn_getProgress_(body, user) {
  const courseSectionId = String(body.courseSectionId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  lrn_requireTeacher_(ss, courseSectionId, user);
  const all = lrn_pathLoad_(ss);
  const today = lrn_todayStr_();
  const us = (all.units[courseSectionId] || []).filter(u => !lrn_isFalse_(u.published)).sort(lrn_byOrder_)
    .filter(u => (all.items[u.unitId] || []).length > 0);
  const stuMap = toMap(sheetToObjects(getOrCreateSheet(ss, 'Students', ['studentId', 'schoolStudentId', 'firstName', 'lastName', 'nickname', 'gender', 'birthDate', 'phone', 'parentPhone', 'qrToken', 'active', 'createdAt'])), 'studentId');
  const accByStu = {};
  lrn_rows_(ss, 'LearnerAccounts').forEach(a => { if (!lrn_isFalse_(a.active)) accByStu[a.studentId] = a; });
  const learners = sheetToObjects(lrn_csSheet_(ss)).filter(r => r.courseSectionId === courseSectionId && !lrn_isFalse_(r.active) && accByStu[r.studentId]);
  const prog = lrn_rows_(ss, 'OnlineProgress').filter(r => r.courseSectionId === courseSectionId);
  const doneBy = {}, openBy = {}, lastBy = {};
  prog.forEach(r => {
    if (lrn_isTrue_(r.done)) (doneBy[r.studentId] = doneBy[r.studentId] || {})[r.itemId] = 1;
    if (r.openedAt || lrn_isTrue_(r.done)) (openBy[r.studentId] = openBy[r.studentId] || {})[r.itemId] = 1;
    const t = String(r.updatedAt || r.openedAt || '');
    if (t && (!lastBy[r.studentId] || t > lastBy[r.studentId])) lastBy[r.studentId] = t;
  });
  // แบบทดสอบในหน่วย: ส่งแล้ว (ไม่ว่าคะแนนเท่าใด) = เสร็จ
  const examItemSet = {};
  lrn_rows_(ss, 'OnlineItems').forEach(i => { if (i.courseSectionId === courseSectionId && i.kind === 'exam') examItemSet[i.itemId] = true; });
  lrn_rows_(ss, 'OnlineExamAttempts').forEach(r => {
    if (examItemSet[r.itemId] && r.status !== 'running') (doneBy[r.studentId] = doneBy[r.studentId] || {})[r.itemId] = 1;
  });
  // ใบงานที่แนบในหน่วย: นับว่าเรียนแล้วเมื่อส่งงานหรือมีคะแนน
  const wsItems = lrn_rows_(ss, 'OnlineItems').filter(i => i.courseSectionId === courseSectionId && i.kind === 'worksheet' && i.refId);
  const subsAll = lrn_rows_(ss, 'OnlineSubmissions').filter(r => r.courseSectionId === courseSectionId);
  let pendingReview = 0;
  if (wsItems.length || subsAll.length) {
    const lset = {}; learners.forEach(l => { lset[l.studentId] = true; });
    const refSet = {}; wsItems.forEach(i => { refSet[i.refId] = true; });
    const sc = lrn_scoresOf_(ss, r => lset[r.studentId] && refSet[r.assignmentId]);
    wsItems.forEach(i => learners.forEach(l => {
      const sub = subsAll.filter(x => x.assignmentId === i.refId && x.studentId === l.studentId)[0];
      const st = lrn_workStatus_(sub, sc[i.refId + '_' + l.studentId]);
      if (st === 'submitted' || st === 'graded') (doneBy[l.studentId] = doneBy[l.studentId] || {})[i.itemId] = 1;
    }));
    subsAll.forEach(r => { if (lset[r.studentId] && r.status === 'submitted') pendingReview++; });
  }
  const nowMs = lrn_now_();
  let sumPct = 0, overdueCells = 0, inactive = 0;
  const rows = learners.map(l => {
    const stu = stuMap[l.studentId] || {}, a = accByStu[l.studentId], done = doneBy[l.studentId] || {}, opened = openBy[l.studentId] || {};
    let reqAll = 0, reqDone = 0, firstOpen = true;
    const cells = us.map(u => {
      const its = all.items[u.unitId] || [];
      let req = its.filter(i => !lrn_isFalse_(i.required)); if (!req.length) req = its;
      const rd = req.filter(i => done[i.itemId]).length;
      reqAll += req.length; reqDone += rd;
      const complete = rd === req.length;
      const late = !complete && !!u.dueDate && String(u.dueDate) < today;
      const op = req.filter(i => done[i.itemId] || opened[i.itemId]).length;
      let st = 'todo';
      if (complete) st = 'done'; else if (late) st = 'late'; else if (op > 0) st = 'opened'; else if (firstOpen) st = 'current';
      if (!complete) firstOpen = false;
      if (late) overdueCells++;
      return { unitId: u.unitId, status: st, done: rd, opened: op, total: req.length };
    });
    const percent = reqAll ? Math.round(reqDone / reqAll * 100) : 0;
    const last = [a.lastLoginAt || '', lastBy[l.studentId] || ''].sort().pop();
    const days = last ? Math.floor((nowMs - lrn_ms_(last)) / 86400000) : null;
    const isInactive = days === null || days >= LRN_INACTIVE_DAYS;
    if (isInactive) inactive++;
    sumPct += percent;
    return { studentId: l.studentId, name: lrn_fullName_(stu), schoolStudentId: lrn_normStudentCode_(stu.schoolStudentId), email: a.email, percent: percent, cells: cells, lastActiveAt: last, inactiveDays: days, inactive: isInactive };
  }).sort((x, y) => String(x.schoolStudentId).localeCompare(String(y.schoolStudentId)));
  return { ok: true, units: us.map(u => ({ unitId: u.unitId, order: Number(u.order) || 0, title: u.title, dueDate: u.dueDate || '' })), rows: rows,
    stats: { learners: rows.length, avgPercent: rows.length ? Math.round(sumPct / rows.length) : 0, overdueCells: overdueCells, inactive: inactive, pendingReview: pendingReview } };
}


// ════════════════════════════════════════════════════════
// PHASE 3 — ส่งงาน (ถ่ายรูปงานเขียนมือ) และตรวจงาน
//  - ใบงาน = Assignment ที่มี worksheetId (มอบหมายจากหน้าใบงานเดิม) ; คะแนนอยู่ในชีต Scores เดิม
//  - รูปเก็บใน Google Drive โฟลเดอร์ส่วนตัว (ไม่แชร์) ; ครูดูผ่านฟังก์ชันนี้เท่านั้น
//  - สถานะที่นักเรียนเห็น: todo | submitted | returned | graded  (graded = มีคะแนนใน Scores)
// ════════════════════════════════════════════════════════

// เรียกจาก Apps Script editor หนึ่งครั้ง เพื่ออนุมัติสิทธิ์ Drive และสร้างโฟลเดอร์เก็บรูป
function lrnSetupStorage() {
  const f = lrn_folder_();
  Logger.log('โฟลเดอร์เก็บรูปงาน: ' + f.getUrl());
  return f.getUrl();
}

function lrn_folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('LRN_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* โฟลเดอร์ถูกลบ → สร้างใหม่ */ } }
  return lrn_lock_(() => {
    const again = props.getProperty('LRN_FOLDER_ID');
    if (again && again !== id) { try { return DriveApp.getFolderById(again); } catch (e) {} }
    const f = DriveApp.createFolder('KhunKhab-OnlineWork');
    props.setProperty('LRN_FOLDER_ID', f.getId());
    return f;
  });
}

function lrn_trashFile_(fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { /* ไฟล์หายไปแล้ว ไม่เป็นไร */ } }

function lrn_workAssignments_(ss) {
  return sheetToObjects(getOrCreateSheet(ss, 'Assignments', ['assignmentId', 'courseSectionId', 'scoreCategoryId', 'title', 'maxScore', 'type', 'dueDate', 'createdAt', 'targetSections', 'worksheetId']))
    .filter(a => a.worksheetId);
}

// ใบงานทั้งหมดที่มอบหมายให้ห้องนี้
function lrn_sectionWork_(asgAll, courseSectionId) {
  return asgAll.filter(a => lrn_targets_(a.targetSections, a.courseSectionId).indexOf(courseSectionId) >= 0);
}

function lrn_scoresOf_(ss, pred) {
  const map = {};
  sheetToObjects(getOrCreateSheet(ss, 'Scores', ['scoreId', 'assignmentId', 'studentId', 'score', 'updatedAt', 'updatedBy'])).forEach(r => {
    if (r.score === '' || r.score === null || r.score === undefined || !isFinite(Number(r.score))) return;
    if (pred(r)) map[r.assignmentId + '_' + r.studentId] = Number(r.score);
  });
  return map;
}

function lrn_workStatus_(sub, score) {
  if (score !== undefined) return 'graded';
  if (sub) return sub.status === 'returned' ? 'returned' : 'submitted';
  return 'todo';
}

// สถานะงานของผู้เรียนหนึ่งคน : map assignmentId → ข้อมูลงาน (อ่านชีตครั้งเดียว)
function lrn_workMapFor_(ss, studentId, asgAll) {
  const subs = {};
  lrn_rows_(ss, 'OnlineSubmissions').forEach(r => { if (r.studentId === studentId) subs[r.assignmentId] = r; });
  const sc = lrn_scoresOf_(ss, r => r.studentId === studentId);
  const map = {};
  asgAll.forEach(a => {
    const sub = subs[a.assignmentId], score = sc[a.assignmentId + '_' + studentId];
    map[a.assignmentId] = {
      assignmentId: a.assignmentId, courseSectionId: a.courseSectionId, title: a.title, maxScore: Number(a.maxScore || 0), dueDate: a.dueDate || '',
      status: lrn_workStatus_(sub, score), score: score === undefined ? null : score, isLate: !!sub && lrn_isTrue_(sub.isLate),
      submittedAt: sub ? String(sub.submittedAt || '') : '', teacherNote: sub ? String(sub.teacherNote || '') : '', _targets: lrn_targets_(a.targetSections, a.courseSectionId)
    };
  });
  return { map: map, subs: subs };
}

// สถานะรวมของผู้เรียน: ติ๊กเอง + ใบงานที่ส่งแล้ว
function lrn_studentState_(ss, studentId) {
  const doneSet = lrn_doneSet_(ss, studentId);
  const asgAll = lrn_workAssignments_(ss);
  const w = lrn_workMapFor_(ss, studentId, asgAll);
  lrn_rows_(ss, 'OnlineItems').forEach(i => {
    if (i.kind !== 'worksheet' || !i.refId) return;
    const st = w.map[i.refId];
    if (st && (st.status === 'submitted' || st.status === 'graded')) doneSet[i.itemId] = true;
  });
  const ex = lrn_examStates_(ss, studentId);
  Object.keys(ex.byItem).forEach(id => { if (ex.byItem[id].used > 0) doneSet[id] = true; });
  const work = {};
  Object.keys(w.map).forEach(k => { const o = w.map[k]; work[k] = { assignmentId: o.assignmentId, title: o.title, maxScore: o.maxScore, dueDate: o.dueDate, status: o.status, score: o.score, isLate: o.isLate, targets: o._targets }; });
  return { doneSet: doneSet, work: work, workFull: w.map, opened: lrn_openedSet_(ss, studentId), exams: ex.byItem, examAsg: ex.asg };
}

// จำนวนงานที่ยังต้องส่ง (todo + returned) ในห้องนี้
function lrn_workCounts_(work, courseSectionId) {
  let n = 0;
  Object.keys(work).forEach(k => { const o = work[k]; if (o.targets.indexOf(courseSectionId) >= 0 && (o.status === 'todo' || o.status === 'returned')) n++; });
  return n;
}

// ตรวจว่านักเรียนคนนี้เป็นสมาชิกห้องของใบงานนี้ และดึงใบงาน
function lrn_workCtx_(ss, s, assignmentId) {
  const asg = lrn_workAssignments_(ss).filter(a => a.assignmentId === String(assignmentId || ''))[0];
  if (!asg) throw new Error('ไม่พบงานนี้');
  const email = lrn_email_(s.email);
  const acc = lrn_rows_(ss, 'LearnerAccounts').filter(r => lrn_email_(r.email) === email && !lrn_isFalse_(r.active))[0];
  if (!acc) throw new Error('ยังไม่ได้รับอนุมัติ');
  const targets = lrn_targets_(asg.targetSections, asg.courseSectionId);
  const sections = lrn_rows_(ss, 'OnlineSections').map(o => o.courseSectionId);
  const mine = sheetToObjects(lrn_csSheet_(ss)).filter(r => r.studentId === acc.studentId && !lrn_isFalse_(r.active) && targets.indexOf(r.courseSectionId) >= 0 && sections.indexOf(r.courseSectionId) >= 0)[0];
  if (!mine) throw new Error('ไม่พบงานนี้ในวิชาของคุณ');
  return { ss: ss, asg: asg, acc: acc, courseSectionId: mine.courseSectionId };
}

function lrn_photosOf_(ss, studentId, assignmentId) {
  return lrn_rows_(ss, 'OnlineSubmissionPhotos').filter(p => p.studentId === studentId && p.assignmentId === assignmentId)
    .sort((a, b) => (a.submissionId ? 0 : 1) - (b.submissionId ? 0 : 1) || (Number(a.order) || 0) - (Number(b.order) || 0) || String(a.createdAt).localeCompare(String(b.createdAt)));
}

// โจทย์ใบงานสำหรับนักเรียน — ตัดเฉลยทุกชนิดออกก่อนส่ง
function lrn_safeBlocks_(ss, worksheetId) {
  const ws = sheetToObjects(getOrCreateSheet(ss, 'Worksheets', ['worksheetId', 'subjectId', 'title', 'instructions', 'content', 'totalScore', 'ownerId', 'status', 'createdAt', 'updatedAt']))
    .filter(w => w.worksheetId === worksheetId)[0];
  if (!ws) return { instructions: '', blocks: [] };
  let raw = ws.content, blocks = [];
  try { blocks = typeof raw === 'string' ? JSON.parse(raw) : raw; } catch (e) { blocks = []; }
  if (!Array.isArray(blocks)) blocks = [];
  const out = blocks.map(b => {
    if (!b || typeof b !== 'object') return null;
    const o = { id: String(b.id || ''), type: String(b.type || ''), text: String(b.text || '') };
    if (o.type !== 'heading' && o.type !== 'text') o.points = Number(b.points) || 0;
    if (o.type === 'mcq') o.options = Array.isArray(b.options) ? b.options.map(String) : [];
    else if (o.type === 'match') { o.left = Array.isArray(b.left) ? b.left.map(String) : []; o.right = Array.isArray(b.right) ? b.right.map(String) : []; }
    else if (o.type === 'essay') o.lines = Number(b.lines) || 4;
    else if (o.type === 'table') { o.rows = Number(b.rows) || 0; o.cols = Number(b.cols) || 0; o.cells = Array.isArray(b.cells) ? b.cells.map(r => (Array.isArray(r) ? r.map(String) : [])) : []; }
    return o;      // correct / answers / key / answer ไม่ถูกคัดลอก
  }).filter(Boolean);
  return { instructions: String(ws.instructions || ''), blocks: out };
}

function lrn_workDetail_(ss, ctx) {
  const asg = ctx.asg, sid = ctx.acc.studentId;
  const sub = lrn_rows_(ss, 'OnlineSubmissions').filter(r => r.studentId === sid && r.assignmentId === asg.assignmentId)[0] || null;
  const sc = lrn_scoresOf_(ss, r => r.studentId === sid && r.assignmentId === asg.assignmentId)[asg.assignmentId + '_' + sid];
  const status = lrn_workStatus_(sub, sc);
  const t = lrn_sectionTitle_(ss, ctx.courseSectionId);
  const content = lrn_safeBlocks_(ss, asg.worksheetId);
  const photos = lrn_photosOf_(ss, sid, asg.assignmentId).map(p => ({ photoId: p.photoId, attached: !!p.submissionId, bytes: Number(p.bytes) || 0 }));
  return { ok: true, assignmentId: asg.assignmentId, courseSectionId: ctx.courseSectionId, subjectName: t.subjectName, sectionName: t.sectionName,
    title: asg.title, maxScore: Number(asg.maxScore || 0), dueDate: asg.dueDate || '', today: lrn_todayStr_(),
    instructions: content.instructions, blocks: content.blocks, status: status, score: sc === undefined ? null : sc,
    canSubmit: status !== 'graded', photos: photos, maxPhotos: LRN_PHOTO_MAX,
    submission: sub ? { submittedAt: String(sub.submittedAt || ''), isLate: lrn_isTrue_(sub.isLate), studentNote: String(sub.studentNote || ''), teacherNote: String(sub.teacherNote || '') } : null };
}

function lrn_workList_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const email = lrn_email_(s.email);
  const acc = lrn_rows_(ss, 'LearnerAccounts').filter(r => lrn_email_(r.email) === email && !lrn_isFalse_(r.active))[0];
  if (!acc) return { ok: true, items: [], today: lrn_todayStr_() };
  const online = {};
  lrn_rows_(ss, 'OnlineSections').forEach(o => { online[o.courseSectionId] = true; });
  const mine = sheetToObjects(lrn_csSheet_(ss)).filter(r => r.studentId === acc.studentId && !lrn_isFalse_(r.active) && online[r.courseSectionId]).map(r => r.courseSectionId);
  const w = lrn_workMapFor_(ss, acc.studentId, lrn_workAssignments_(ss));
  const today = lrn_todayStr_();
  const items = [];
  Object.keys(w.map).forEach(k => {
    const o = w.map[k];
    const sec = o._targets.filter(x => mine.indexOf(x) >= 0)[0];
    if (!sec) return;
    const t = lrn_sectionTitle_(ss, sec);
    items.push({ assignmentId: o.assignmentId, courseSectionId: sec, subjectName: t.subjectName, title: o.title, maxScore: o.maxScore, dueDate: o.dueDate,
      status: o.status, score: o.score, isLate: o.isLate, submittedAt: o.submittedAt, teacherNote: o.teacherNote,
      overdue: !!o.dueDate && o.dueDate < today && (o.status === 'todo' || o.status === 'returned') });
  });
  return { ok: true, items: items, today: today };
}

function lrn_work_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return lrn_workDetail_(ss, lrn_workCtx_(ss, s, body.assignmentId));
}

function lrn_rateOk_(email) {
  const cache = CacheService.getScriptCache(), key = 'lu:' + lrn_hash_(email);
  const n = Number(cache.get(key) || 0);
  if (n >= LRN_UPLOADS_PER_HOUR) return false;
  cache.put(key, String(n + 1), 3600);
  return true;
}

function lrn_uploadPhoto_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const ctx = lrn_workCtx_(ss, s, body.assignmentId);
  const sid = ctx.acc.studentId, aid = ctx.asg.assignmentId;
  const detail = lrn_workDetail_(ss, ctx);
  if (!detail.canSubmit) throw new Error('งานนี้ครูให้คะแนนแล้ว ส่งเพิ่มไม่ได้');
  if (!lrn_rateOk_(lrn_email_(s.email))) throw new Error('อัปโหลดรูปถี่เกินไป กรุณารอสักครู่');
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(body.image || ''));
  if (!m || m[1].length > Math.ceil(LRN_PHOTO_BYTES * 4 / 3) + 8) throw new Error('รูปไม่ถูกต้องหรือใหญ่เกินไป');
  const bytes = Utilities.base64Decode(m[1]);
  if (bytes.length < 200 || bytes.length > LRN_PHOTO_BYTES || bytes[0] !== -1 || bytes[1] !== -40) throw new Error('รูปต้องเป็นไฟล์ JPEG ขนาดไม่เกิน ' + Math.round(LRN_PHOTO_BYTES / 1000) + ' KB');
  if (detail.photos.length >= LRN_PHOTO_MAX + 3) throw new Error('มีรูปค้างเยอะเกินไป ลบรูปที่ไม่ใช้ก่อน');
  const folder = lrn_folder_();
  const photoId = lrn_id_('pho');
  const file = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', photoId + '.jpg'));
  lrn_lock_(() => {
    lrn_sheet_(ss, 'OnlineSubmissionPhotos').appendRow([photoId, '', sid, aid, file.getId(), 0, bytes.length, lrn_iso_()]);
  });
  return { ok: true, photoId: photoId, bytes: bytes.length };
}

function lrn_removePhoto_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const photoId = String(body.photoId || '');
  const p = lrn_rows_(ss, 'OnlineSubmissionPhotos').filter(x => x.photoId === photoId)[0];
  if (!p) return { ok: true };
  const ctx = lrn_workCtx_(ss, s, p.assignmentId);
  if (p.studentId !== ctx.acc.studentId) throw new Error('ไม่มีสิทธิ์');
  if (p.submissionId) throw new Error('รูปที่ส่งแล้วลบได้เฉพาะตอนส่งงานใหม่');
  lrn_lock_(() => { lrn_deleteWhere_(lrn_sheet_(ss, 'OnlineSubmissionPhotos'), r => r.photoId === photoId); });
  lrn_trashFile_(p.fileId);
  return { ok: true };
}

function lrn_readPhoto_(fileId) {
  const blob = DriveApp.getFileById(fileId).getBlob();
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(blob.getBytes());
}

function lrn_studentPhoto_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const p = lrn_rows_(ss, 'OnlineSubmissionPhotos').filter(x => x.photoId === String(body.photoId || ''))[0];
  if (!p) throw new Error('ไม่พบรูป');
  const ctx = lrn_workCtx_(ss, s, p.assignmentId);
  if (p.studentId !== ctx.acc.studentId) throw new Error('ไม่มีสิทธิ์');
  return { ok: true, dataUrl: lrn_readPhoto_(p.fileId) };
}

function lrn_submitWork_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const ctx = lrn_workCtx_(ss, s, body.assignmentId);
  const sid = ctx.acc.studentId, aid = ctx.asg.assignmentId;
  const ids = (Array.isArray(body.photoIds) ? body.photoIds : []).map(String).filter((v, i, a) => a.indexOf(v) === i);
  if (!ids.length) throw new Error('กรุณาแนบรูปงานอย่างน้อย 1 รูป');
  if (ids.length > LRN_PHOTO_MAX) throw new Error('แนบรูปได้ไม่เกิน ' + LRN_PHOTO_MAX + ' รูป');
  const note = lrn_txt_(body.note, 500, 'ข้อความถึงครู', false);
  const removed = [];
  lrn_lock_(() => {
    const cur = lrn_workDetail_(ss, ctx);
    if (!cur.canSubmit) throw new Error('งานนี้ครูให้คะแนนแล้ว แก้ไม่ได้');
    const mine = lrn_photosOf_(ss, sid, aid);
    ids.forEach(id => { if (!mine.some(p => p.photoId === id)) throw new Error('ไม่พบรูปที่แนบ กรุณาอัปโหลดใหม่'); });
    const now = lrn_iso_(), late = !!ctx.asg.dueDate && lrn_todayStr_() > String(ctx.asg.dueDate);
    const subSh = lrn_sheet_(ss, 'OnlineSubmissions');
    const existing = lrn_rows_(ss, 'OnlineSubmissions').filter(r => r.studentId === sid && r.assignmentId === aid)[0];
    let submissionId;
    if (existing) {
      submissionId = existing.submissionId;
      lrn_setCells_(subSh, lrn_findRow_(subSh, 'submissionId', submissionId), { status: 'submitted', submittedAt: now, updatedAt: now, isLate: late ? 'true' : 'false', studentNote: lrn_cell_(note) });
    } else {
      submissionId = lrn_id_('sub');
      subSh.appendRow([submissionId, aid, ctx.courseSectionId, sid, 'submitted', now, now, late ? 'true' : 'false', lrn_cell_(note), '', '']);
    }
    const phSh = lrn_sheet_(ss, 'OnlineSubmissionPhotos');
    mine.forEach(p => {
      const k = ids.indexOf(p.photoId);
      if (k >= 0) lrn_setCells_(phSh, lrn_findRow_(phSh, 'photoId', p.photoId), { submissionId: submissionId, order: k + 1 });
      else { removed.push(p.fileId); }
    });
    if (removed.length) lrn_deleteWhere_(phSh, r => r.studentId === sid && r.assignmentId === aid && ids.indexOf(r.photoId) < 0);
  });
  removed.forEach(lrn_trashFile_);
  return lrn_workDetail_(ss, ctx);
}

// ════════════════════════════════════════════════════════
// TEACHER — งานที่ส่ง / ตรวจ
// ════════════════════════════════════════════════════════
function lrn_learnersOf_(ss, courseSectionId) {
  const stuMap = toMap(sheetToObjects(getOrCreateSheet(ss, 'Students', ['studentId', 'schoolStudentId', 'firstName', 'lastName', 'nickname', 'gender', 'birthDate', 'phone', 'parentPhone', 'qrToken'])), 'studentId');
  const accByStu = {};
  lrn_rows_(ss, 'LearnerAccounts').forEach(a => { if (!lrn_isFalse_(a.active)) accByStu[a.studentId] = a; });
  return sheetToObjects(lrn_csSheet_(ss)).filter(r => r.courseSectionId === courseSectionId && !lrn_isFalse_(r.active) && accByStu[r.studentId]).map(r => {
    const stu = stuMap[r.studentId] || {};
    return { studentId: r.studentId, name: lrn_fullName_(stu), schoolStudentId: lrn_normStudentCode_(stu.schoolStudentId), email: accByStu[r.studentId].email };
  }).sort((a, b) => String(a.schoolStudentId).localeCompare(String(b.schoolStudentId)));
}

// รายการใบงานของห้อง + จำนวนตามสถานะ (ใช้ทั้งหน้า "งานที่ส่ง" และตัวเลือกแนบใบงานในหน่วย)
function lrn_getWork_(body, user) {
  const courseSectionId = String(body.courseSectionId || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  lrn_requireTeacher_(ss, courseSectionId, user);
  const learners = lrn_learnersOf_(ss, courseSectionId), ids = {};
  learners.forEach(l => { ids[l.studentId] = true; });
  const asgs = lrn_sectionWork_(lrn_workAssignments_(ss), courseSectionId);
  const subs = lrn_rows_(ss, 'OnlineSubmissions').filter(r => r.courseSectionId === courseSectionId && ids[r.studentId]);
  const aset = {}; asgs.forEach(a => { aset[a.assignmentId] = true; });
  const sc = lrn_scoresOf_(ss, r => aset[r.assignmentId] && ids[r.studentId]);
  const today = lrn_todayStr_();
  let pendingReview = 0;
  const out = asgs.map(a => {
    const c = { learners: learners.length, todo: 0, submitted: 0, returned: 0, graded: 0 };
    learners.forEach(l => {
      const sub = subs.filter(x => x.assignmentId === a.assignmentId && x.studentId === l.studentId)[0];
      c[lrn_workStatus_(sub, sc[a.assignmentId + '_' + l.studentId])]++;
    });
    pendingReview += c.submitted;
    return { assignmentId: a.assignmentId, title: a.title, maxScore: Number(a.maxScore || 0), dueDate: a.dueDate || '', overdue: !!a.dueDate && String(a.dueDate) < today, counts: c };
  }).sort((x, y) => String(x.dueDate || '9999').localeCompare(String(y.dueDate || '9999')) || String(x.title).localeCompare(String(y.title), 'th'));
  return { ok: true, assignments: out, learners: learners.length, pendingReview: pendingReview, today: today };
}

function lrn_getSubmissions_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const a = lrn_workAssignments_(ss).filter(x => x.assignmentId === String(body.assignmentId || ''))[0];
  if (!a) throw new Error('ไม่พบงานนี้');
  const courseSectionId = String(body.courseSectionId || a.courseSectionId);
  if (lrn_targets_(a.targetSections, a.courseSectionId).indexOf(courseSectionId) < 0) throw new Error('ไม่พบงานนี้ในห้องนี้');
  lrn_requireTeacher_(ss, courseSectionId, user);
  const learners = lrn_learnersOf_(ss, courseSectionId);
  const subs = lrn_rows_(ss, 'OnlineSubmissions').filter(r => r.assignmentId === a.assignmentId);
  const photoCnt = {};
  lrn_rows_(ss, 'OnlineSubmissionPhotos').forEach(p => { if (p.submissionId) photoCnt[p.submissionId] = (photoCnt[p.submissionId] || 0) + 1; });
  const sc = lrn_scoresOf_(ss, r => r.assignmentId === a.assignmentId);
  const rows = learners.map(l => {
    const sub = subs.filter(x => x.studentId === l.studentId)[0] || null, score = sc[a.assignmentId + '_' + l.studentId];
    return { studentId: l.studentId, name: l.name, schoolStudentId: l.schoolStudentId, status: lrn_workStatus_(sub, score), score: score === undefined ? null : score,
      submissionId: sub ? sub.submissionId : '', submittedAt: sub ? String(sub.submittedAt || '') : '', isLate: !!sub && lrn_isTrue_(sub.isLate), photoCount: sub ? (photoCnt[sub.submissionId] || 0) : 0 };
  });
  const rank = { submitted: 0, returned: 1, todo: 2, graded: 3 };
  rows.sort((x, y) => rank[x.status] - rank[y.status] || String(x.submittedAt).localeCompare(String(y.submittedAt)) || String(x.schoolStudentId).localeCompare(String(y.schoolStudentId)));
  return { ok: true, assignment: { assignmentId: a.assignmentId, title: a.title, maxScore: Number(a.maxScore || 0), dueDate: a.dueDate || '' }, courseSectionId: courseSectionId, rows: rows };
}

function lrn_subCtx_(ss, submissionId, user) {
  const sub = lrn_rows_(ss, 'OnlineSubmissions').filter(r => r.submissionId === String(submissionId || ''))[0];
  if (!sub) throw new Error('ไม่พบงานที่ส่ง');
  lrn_requireTeacher_(ss, sub.courseSectionId, user);
  const asg = lrn_workAssignments_(ss).filter(a => a.assignmentId === sub.assignmentId)[0];
  if (!asg) throw new Error('ไม่พบงานนี้');
  return { sub: sub, asg: asg };
}

function lrn_getSubmission_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const c = lrn_subCtx_(ss, body.submissionId, user), sub = c.sub;
  const stu = lrn_studentById_(ss, sub.studentId);
  const photos = lrn_rows_(ss, 'OnlineSubmissionPhotos').filter(p => p.submissionId === sub.submissionId).sort((a, b) => (Number(a.order) || 0) - (Number(b.order) || 0)).map(p => ({ photoId: p.photoId, bytes: Number(p.bytes) || 0 }));
  const sc = lrn_scoresOf_(ss, r => r.studentId === sub.studentId && r.assignmentId === sub.assignmentId)[sub.assignmentId + '_' + sub.studentId];
  return { ok: true, submissionId: sub.submissionId, assignmentId: sub.assignmentId, title: c.asg.title, maxScore: Number(c.asg.maxScore || 0), dueDate: c.asg.dueDate || '',
    studentId: sub.studentId, name: lrn_fullName_(stu), schoolStudentId: lrn_normStudentCode_(stu && stu.schoolStudentId), status: lrn_workStatus_(sub, sc), score: sc === undefined ? null : sc,
    submittedAt: String(sub.submittedAt || ''), isLate: lrn_isTrue_(sub.isLate), studentNote: String(sub.studentNote || ''), teacherNote: String(sub.teacherNote || ''), photos: photos };
}

function lrn_getPhoto_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const p = lrn_rows_(ss, 'OnlineSubmissionPhotos').filter(x => x.photoId === String(body.photoId || ''))[0];
  if (!p || !p.submissionId) throw new Error('ไม่พบรูป');
  lrn_subCtx_(ss, p.submissionId, user);                       // ตรวจสิทธิ์ครูของห้องนี้
  return { ok: true, dataUrl: lrn_readPhoto_(p.fileId) };
}

function lrn_gradeSubmission_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const c = lrn_subCtx_(ss, body.submissionId, user), sub = c.sub;
  const max = Number(c.asg.maxScore || 0);
  const raw = body.score;
  if (raw === '' || raw === null || raw === undefined) throw new Error('กรุณาใส่คะแนน');
  const score = Math.round(Number(raw) * 100) / 100;
  if (!isFinite(score) || score < 0 || score > max) throw new Error('คะแนนต้องอยู่ระหว่าง 0 ถึง ' + max);
  const note = lrn_txt_(body.teacherNote, 500, 'ข้อความถึงนักเรียน', false);
  return lrn_lock_(() => {
    saveScoresBatch({ updates: [{ assignmentId: sub.assignmentId, studentId: sub.studentId, score: score }] }, user);
    const sh = lrn_sheet_(ss, 'OnlineSubmissions'), now = lrn_iso_();
    lrn_setCells_(sh, lrn_findRow_(sh, 'submissionId', sub.submissionId), { status: 'graded', gradedAt: now, updatedAt: now, teacherNote: lrn_cell_(note) });
    return { ok: true, status: 'graded', score: score };
  });
}

function lrn_returnSubmission_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const c = lrn_subCtx_(ss, body.submissionId, user), sub = c.sub;
  const note = lrn_txt_(body.teacherNote, 500, 'ข้อความถึงนักเรียน', true);
  return lrn_lock_(() => {
    const had = lrn_scoresOf_(ss, r => r.studentId === sub.studentId && r.assignmentId === sub.assignmentId)[sub.assignmentId + '_' + sub.studentId];
    if (had !== undefined) saveScoresBatch({ updates: [{ assignmentId: sub.assignmentId, studentId: sub.studentId, score: null }] }, user);
    const sh = lrn_sheet_(ss, 'OnlineSubmissions'), now = lrn_iso_();
    lrn_setCells_(sh, lrn_findRow_(sh, 'submissionId', sub.submissionId), { status: 'returned', gradedAt: '', updatedAt: now, teacherNote: lrn_cell_(note) });
    return { ok: true, status: 'returned' };
  });
}

// ════════════════════════════════════════════════════════
// PHASE 3.2 — แบบทดสอบในหน่วยเรียนออนไลน์ (รายการชนิด 'exam')
//  - ใช้ข้อสอบเดิม (Exams) ที่มอบหมายให้ห้องแล้ว: OnlineItems.refId = assignmentId (แถวใน Assignments ที่มี examId)
//  - นักเรียนทำเองในหน้า learn.html ไม่ต้องมีรอบสอบ/รหัสเข้าห้อง — ตัวตนมาจาก session ; ความพยายามเก็บใน OnlineExamAttempts
//  - ตรวจฝั่งเซิร์ฟเวอร์ด้วย ex_grade_ ; เฉลยไม่ถูกส่งออกจนกว่าจะใช้สิทธิ์ทำครบทุกครั้งและครูเปิด "แสดงเฉลย"
//  - ส่งแล้วถือว่าเสร็จ (ไม่ว่าคะแนนเท่าใด) ไม่บล็อกการปลดล็อกหน่วย ; คะแนนครั้งล่าสุดเข้า Scores + ExamResponses (channel online)
//  - ตั้งค่าต่อรายการ (OnlineItems.config JSON): attempts 1–5 (เริ่มต้น 1), timeMin 0 หรือ 5–180 (เริ่มต้น 0 = ไม่จำกัด),
//    showScore (เริ่มต้น true), showKey (เริ่มต้น false)
//  - ต้องวาง Exams.gs / ExamOnline.gs ไว้ในโปรเจกต์ด้วย (ใช้ ex_grade_, exo_presented_, exo_ready_ ฯลฯ)
// ════════════════════════════════════════════════════════
const LRN_EXAM_GRACE_SEC = 45;            // ยอมให้ส่งหลังหมดเวลาได้ไม่เกินกี่วินาที (เน็ตช้า)

function lrn_examCfg_(raw) {
  let o = {}; try { o = JSON.parse(String(raw || '{}')) || {}; } catch (e) { o = {}; }
  const a = Math.round(Number(o.attempts)), t = Math.round(Number(o.timeMin));
  return { attempts: a >= 1 && a <= 5 ? a : 1, timeMin: t >= 5 && t <= 180 ? t : 0, showScore: o.showScore !== false, showKey: o.showKey === true };
}
function lrn_examCfgIn_(raw) {
  raw = raw && typeof raw === 'object' ? raw : {};
  const a = raw.attempts === undefined || raw.attempts === '' ? 1 : Math.round(Number(raw.attempts));
  if (!(a >= 1 && a <= 5)) throw new Error('จำนวนครั้งที่ทำได้ต้องอยู่ระหว่าง 1–5');
  const t = raw.timeMin === undefined || raw.timeMin === '' || raw.timeMin === null ? 0 : Math.round(Number(raw.timeMin));
  if (t !== 0 && !(t >= 5 && t <= 180)) throw new Error('เวลาทำต้องเป็น 5–180 นาที หรือไม่จำกัดเวลา');
  const yes = v => v === true || String(v).toLowerCase() === 'true';
  return { attempts: a, timeMin: t, showScore: raw.showScore === undefined ? true : yes(raw.showScore), showKey: yes(raw.showKey) };
}

function lrn_examAssignments_(ss) {
  return sheetToObjects(getOrCreateSheet(ss, 'Assignments', ['assignmentId', 'courseSectionId', 'scoreCategoryId', 'title', 'maxScore', 'type', 'dueDate', 'createdAt', 'targetSections', 'worksheetId', 'examId']))
    .filter(a => a.examId);
}

// ข้อสอบที่มอบหมายให้ห้องนี้ (ให้ครูเลือกใส่ในหน่วย) พร้อมบอกว่านักเรียนทำเองได้หรือยัง
function lrn_sectionExams_(ss, courseSectionId) {
  return lrn_examAssignments_(ss).filter(a => lrn_targets_(a.targetSections, a.courseSectionId).indexOf(courseSectionId) >= 0).map(a => {
    let ready = '';
    try { ready = exo_ready_(exo_loadExam_(ss, a.examId)); } catch (e) { ready = 'ไม่พบข้อสอบ'; }
    return { assignmentId: a.assignmentId, title: a.title, maxScore: Number(a.maxScore || 0), examId: a.examId, countScore: !lrn_isFalse_(a.countScore), ready: ready };
  });
}

// สถานะการทำแบบทดสอบของนักเรียนหนึ่งคน: itemId → { used, running, last }
function lrn_examStates_(ss, studentId) {
  const byItem = {}, asg = {};
  lrn_examAssignments_(ss).forEach(a => { asg[a.assignmentId] = { assignmentId: a.assignmentId, maxScore: Number(a.maxScore || 0), examId: a.examId }; });
  lrn_rows_(ss, 'OnlineExamAttempts').forEach(r => {
    if (r.studentId !== studentId) return;
    const o = byItem[r.itemId] = byItem[r.itemId] || { used: 0, running: null, last: null };
    if (r.status === 'running') o.running = r;
    else { o.used++; if (!o.last || Number(r.attemptNo) > Number(o.last.attemptNo)) o.last = r; }
  });
  return { byItem: byItem, asg: asg };
}
// ข้อมูลย่อของรายการแบบทดสอบที่ส่งให้นักเรียนในเส้นทาง (ไม่มีเฉลย/ข้อสอบ)
function lrn_examBrief_(i, st, asg) {
  const cfg = lrn_examCfg_(i.config);
  st = st || { used: 0, running: null, last: null };
  const left = Math.max(0, cfg.attempts - st.used);
  const status = st.running ? 'running' : (st.used === 0 ? 'todo' : (left > 0 ? 'again' : 'done'));
  return { attempts: cfg.attempts, timeMin: cfg.timeMin, showScore: cfg.showScore, used: st.used, left: left, status: status,
    maxScore: asg ? asg.maxScore : null, missing: !asg,
    score: cfg.showScore && st.last && st.last.score !== '' ? Number(st.last.score) : null };
}

function lrn_examCtx_(body) {
  const s = lrn_requireSession_(body);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const courseSectionId = String(body.courseSectionId || ''), itemId = String(body.itemId || '');
  const m = lrn_memberCheck_(ss, lrn_email_(s.email), courseSectionId);
  const item = lrn_rows_(ss, 'OnlineItems').filter(i => i.itemId === itemId && i.courseSectionId === courseSectionId && i.kind === 'exam')[0];
  if (!item) throw new Error('ไม่พบแบบทดสอบนี้');
  const pc = lrn_pathResponse_(ss, courseSectionId, m);
  const unit = pc.units.filter(u => u.unitId === item.unitId)[0];
  if (!unit) throw new Error('หน่วยนี้ยังไม่เปิดให้เรียน');
  if (unit.locked) throw new Error(unit.locked === 'date' ? 'หน่วยนี้ยังไม่ถึงวันเปิดเรียน' : 'ต้องเรียนหน่วยก่อนหน้าให้ครบก่อน');
  const asg = lrn_examAssignments_(ss).filter(a => a.assignmentId === item.refId && lrn_targets_(a.targetSections, a.courseSectionId).indexOf(courseSectionId) >= 0)[0];
  if (!asg) throw new Error('ข้อสอบนี้ถูกถอนการมอบหมายแล้ว — แจ้งครู');
  const ex = exo_loadExam_(ss, asg.examId);
  if (exo_ready_(ex)) throw new Error('ข้อสอบนี้ยังไม่พร้อม — แจ้งครู');
  return { ss: ss, courseSectionId: courseSectionId, itemId: itemId, studentId: m.acc.studentId, item: item, asg: asg, ex: ex, cfg: lrn_examCfg_(item.config) };
}
function lrn_examRows_(c) {
  return lrn_rows_(c.ss, 'OnlineExamAttempts').filter(r => r.itemId === c.itemId && r.studentId === c.studentId)
    .sort((a, b) => Number(a.attemptNo) - Number(b.attemptNo));
}
function lrn_examEndMs_(c, a) { return c.cfg.timeMin > 0 ? lrn_ms_(a.startedAt) + c.cfg.timeMin * 60000 : 0; }
function lrn_examExpired_(c, a) { return c.cfg.timeMin > 0 && lrn_now_() > lrn_examEndMs_(c, a) + LRN_EXAM_GRACE_SEC * 1000; }
function lrn_examBlank_(ex) { return new Array(ex.itemCount + 1).join('_'); }

// ตรวจและบันทึกผล: ความพยายาม + ExamResponses (ครั้งล่าสุด) + Scores — เรียกภายใน lock เท่านั้น
function lrn_examFinalize_(c, a, answers, how) {
  const ex = c.ex;
  let ans = String(answers == null ? '' : answers);
  if (!ex_checkAnswers_(ex, ans).ok) ans = lrn_examBlank_(ex);
  ans = ex_checkAnswers_(ex, ans).answers;
  const g = ex_grade_(ex, 0, ans), nowIso = lrn_iso_();
  const resp = ex_respSheet_(c.ss), data = resp.getDataRange().getValues(), h = data[0].map(String), col = k => h.indexOf(k);
  let existing = 0;
  for (let i = 1; i < data.length; i++) if (String(data[i][col('examId')]) === ex.examId && String(data[i][col('studentId')]) === c.studentId) { existing = i + 1; break; }
  const row = h.map(() => '');
  row[col('examId')] = ex.examId; row[col('courseSectionId')] = c.courseSectionId; row[col('studentId')] = c.studentId;
  row[col('version')] = 'A'; row[col('channel')] = 'online'; row[col('answers')] = ans; row[col('flags')] = 'online self-paced' + (how === 'forced' ? ' forced' : '');
  row[col('score')] = g.score; row[col('scannedBy')] = 'online'; row[col('scannedAt')] = nowIso;
  if (existing) {
    row[col('responseId')] = data[existing - 1][col('responseId')];
    row[col('attempt')] = (Number(data[existing - 1][col('attempt')]) || 1) + 1;
    resp.getRange(existing, 1, 1, h.length).setValues([row]);
  } else {
    row[col('responseId')] = lrn_id_('rsp'); row[col('attempt')] = 1;
    resp.getRange(resp.getLastRow() + 1, 1, 1, h.length).setValues([row]);
  }
  saveScoresBatch({ updates: [{ assignmentId: c.asg.assignmentId, studentId: c.studentId, score: g.score }] }, { memberId: 'online', email: '', role: 'online' });
  const sh = lrn_sheet_(c.ss, 'OnlineExamAttempts');
  lrn_setCells_(sh, lrn_findRow_(sh, 'attemptId', a.attemptId), { status: how, submittedAt: nowIso, answers: ans, score: g.score, updatedAt: nowIso });
  a.status = how; a.answers = ans; a.score = g.score; a.submittedAt = nowIso;
  return g;
}

// ทบทวนข้อสอบหลังทำครบทุกครั้ง (เมื่อครูเปิดแสดงเฉลย) — ลำดับข้อตามต้นฉบับ
function lrn_examReview_(c, answers) {
  const ex = c.ex, key = ex.keys[0], out = [];
  let n = 0;
  for (let i = 0; i < ex.itemCount; i++) {
    if (ex.items[i].cancel) continue;
    n++;
    const ch = String(answers || '').charAt(i), chosen = ch && ch !== '_' && ch !== '*' ? ch.charCodeAt(0) - 97 : -1;
    out.push({ n: n, text: String(ex.questions[i].text), options: ex.questions[i].options.slice(0, ex.choiceCount).map(String), key: key[i] || [], chosen: chosen, ok: chosen >= 0 && (key[i] || []).indexOf(chosen) >= 0 });
  }
  return out;
}
function lrn_examResultOf_(c, rows) {
  const done = rows.filter(r => r.status !== 'running');
  const la = done[done.length - 1];
  if (!la) throw new Error('ยังไม่ได้ทำแบบทดสอบนี้');
  const left = Math.max(0, c.cfg.attempts - done.length);
  const out = { ok: true, mode: 'done', title: c.ex.title, attempts: c.cfg.attempts, used: done.length, left: left, canRetry: left > 0,
    showScore: c.cfg.showScore, labelStyle: c.ex.labelStyle, forced: la.status === 'forced', submittedAt: String(la.submittedAt || ''), total: exo_shownCount_(c.ex) };
  if (c.cfg.showScore) {
    const g = ex_grade_(c.ex, 0, String(la.answers || lrn_examBlank_(c.ex)));
    out.score = Number(la.score); out.maxScore = c.ex.totalScore; out.correct = g.correct;
  }
  if (c.cfg.showKey && left === 0) out.review = lrn_examReview_(c, String(la.answers || ''));
  return out;
}

function lrn_examRunPayload_(c, a) {
  const ex = c.ex;
  let saved = String(a.answers || '');
  if (!ex_checkAnswers_(ex, saved).ok) saved = lrn_examBlank_(ex);
  const endMs = lrn_examEndMs_(c, a);
  return { ok: true, mode: 'run', attemptId: a.attemptId, attemptNo: Number(a.attemptNo), attempts: c.cfg.attempts, title: ex.title, instructions: ex.instructions,
    labelStyle: ex.labelStyle, itemCount: ex.itemCount, questions: exo_presented_(ex, { shuffle: true }, Number(a.seed)), saved: saved,
    timeMin: c.cfg.timeMin, startedAt: String(a.startedAt), endAt: endMs ? lrn_iso_(endMs) : '', serverNow: lrn_iso_(), showScore: c.cfg.showScore };
}

// เริ่มทำ / ทำต่อ  body: { token, courseSectionId, itemId }
function lrn_examStart_(body) {
  const c = lrn_examCtx_(body);
  return lrn_lock_(() => {
    let rows = lrn_examRows_(c);
    let run = rows.filter(r => r.status === 'running')[0];
    if (run && lrn_examExpired_(c, run)) { lrn_examFinalize_(c, run, String(run.answers || ''), 'forced'); rows = lrn_examRows_(c); run = null; }
    if (run) return lrn_examRunPayload_(c, run);
    if (rows.length >= c.cfg.attempts) return lrn_examResultOf_(c, rows);
    const now = lrn_iso_();
    const a = { attemptId: lrn_id_('exa'), itemId: c.itemId, courseSectionId: c.courseSectionId, studentId: c.studentId, attemptNo: rows.length + 1, status: 'running',
      seed: Math.floor(Math.random() * 2147483646) + 1, startedAt: now, submittedAt: '', answers: '', score: '', updatedAt: now };
    lrn_sheet_(c.ss, 'OnlineExamAttempts').appendRow([a.attemptId, a.itemId, a.courseSectionId, a.studentId, a.attemptNo, a.status, a.seed, a.startedAt, '', '', '', now]);
    return lrn_examRunPayload_(c, a);
  });
}
// บันทึกคำตอบระหว่างทำ  body: { token, courseSectionId, itemId, attemptId, answers }
function lrn_examSave_(body) {
  const c = lrn_examCtx_(body);
  return lrn_lock_(() => {
    const a = lrn_examRows_(c).filter(r => r.attemptId === String(body.attemptId || ''))[0];
    if (!a) throw new Error('ไม่พบการทำแบบทดสอบนี้');
    if (a.status !== 'running') return { ok: true, finished: true };
    if (lrn_examExpired_(c, a)) { lrn_examFinalize_(c, a, String(a.answers || ''), 'forced'); return { ok: true, finished: true, forced: true }; }
    const ans = exo_cleanAnswers_(c.ex, body.answers);
    const sh = lrn_sheet_(c.ss, 'OnlineExamAttempts');
    lrn_setCells_(sh, lrn_findRow_(sh, 'attemptId', a.attemptId), { answers: ans, updatedAt: lrn_iso_() });
    return { ok: true, serverNow: lrn_iso_() };
  });
}
// ส่งคำตอบ  body: { token, courseSectionId, itemId, attemptId, answers }
function lrn_examSubmit_(body) {
  const c = lrn_examCtx_(body);
  const mine = exo_cleanAnswers_(c.ex, body.answers);
  return lrn_lock_(() => {
    const a = lrn_examRows_(c).filter(r => r.attemptId === String(body.attemptId || ''))[0];
    if (!a) throw new Error('ไม่พบการทำแบบทดสอบนี้');
    if (a.status === 'running') {
      if (lrn_examExpired_(c, a)) lrn_examFinalize_(c, a, String(a.answers || ''), 'forced');
      else lrn_examFinalize_(c, a, mine, 'submitted');
    }
    return lrn_examResultOf_(c, lrn_examRows_(c));
  });
}
// ดูผลครั้งล่าสุด  body: { token, courseSectionId, itemId }
function lrn_examResult_(body) {
  const c = lrn_examCtx_(body);
  return lrn_lock_(() => {
    let rows = lrn_examRows_(c);
    const run = rows.filter(r => r.status === 'running')[0];
    if (run && lrn_examExpired_(c, run)) { lrn_examFinalize_(c, run, String(run.answers || ''), 'forced'); rows = lrn_examRows_(c); }
    return lrn_examResultOf_(c, rows);
  });
}
