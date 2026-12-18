// ExamOnline.gs — สอบออนไลน์ในห้องที่ครูควบคุม (O1): เปิดรอบสอบ → นักเรียนเข้าห้องด้วยรหัส + เลขประจำตัว → ครูกดเริ่ม → ทำข้อสอบ → ส่ง → เซิร์ฟเวอร์ตรวจ
//
// ต้องมี Exams.gs ติดตั้งและรัน migrateExamSchema แล้ว (ใช้ฟังก์ชัน ex_* ร่วมกัน เฉลยและการตรวจคะแนนอยู่ที่เดียวกัน)
//
// วิธีติดตั้ง
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ ExamOnline วางโค้ดนี้ทั้งไฟล์
//  2. Code.gs (doPost) เพิ่ม 2 บรรทัด
//     - ก่อนบรรทัด  const user = verifyToken(token);  (ต่อจากบรรทัด login) — นักเรียนไม่มีบัญชี Google จึงต้องมาก่อนการตรวจ token ของครู:
//           if (EXO_PUBLIC_ACTIONS.indexOf(action) >= 0) return respond(examOnlineStudentApi(action, body));
//     - ต่อจากบรรทัด EX_ACTIONS:
//           if (EXO_ACTIONS.indexOf(action) >= 0) return respond(examOnlineApi(action, body, user));
//  3. เลือกฟังก์ชัน migrateExamOnlineSchema แล้วกด Run หนึ่งครั้ง (รันซ้ำได้)
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// ความปลอดภัย (สรุป)
//  - เฉลยไม่เคยถูกส่งไปเครื่องนักเรียน ; เซิร์ฟเวอร์ตรวจคะแนนเอง
//  - นักเรียนเข้าห้องด้วย รหัสห้อง 6 หลัก + เลขประจำตัว 5 หลัก ได้โทเค็นสุ่มผูกกับเครื่อง (เก็บเฉพาะ hash) ;
//    เลขประจำตัวเดียวกันเข้าซ้ำจากอีกเครื่องไม่ได้ จนกว่าครูกด "ให้เข้าใหม่"
//  - ลองเลขประจำตัวผิดเกิน EXO_MAX_LOOKUP_FAIL ครั้งต่อรอบ จะถูกล็อก (กันเดาเลขประจำตัวเพื่อดูชื่อ)
//  - เวลาสอบนับจากนาฬิกาเซิร์ฟเวอร์ ; ส่งหลังหมดเวลา (เกิน EXO_GRACE_SEC) ใช้คำตอบที่บันทึกล่าสุดแทน
//
// โครงข้อมูล
//  - ExamSessions: 1 แถวต่อรอบสอบ (ต่อห้อง) status = lobby | running | closed
//  - ExamAttempts: 1 แถวต่อนักเรียนต่อรอบ  answers = สตริงยาวเท่าจำนวนข้อ (a-e / _) ตามลำดับข้อ "ต้นฉบับ" ไม่ใช่ลำดับที่นักเรียนเห็น
//    status = joined | running | submitted | forced   forced = ระบบส่งให้ (ออกจากหน้าเกินกำหนด / หมดเวลา / ครูปิดรอบ)
//  - ผลตรวจเขียนลง ExamResponses (channel=online) และ Scores เหมือนช่องทางอื่น
//  - ข้อสอบหลายชุด: สอบออนไลน์ใช้ "ชุด A" เสมอ (สลับลำดับข้อ/ตัวเลือกต่อคนแทน) ข้อที่ยกเลิกไม่แสดงและทุกคนได้เต็ม

const EXO_ACTIONS = ['openExamSession', 'getExamSessions', 'getExamSessionLive', 'startExamSession', 'closeExamSession',
                     'resetExamAttempt', 'extendExamSession', 'getOpenExamSessions'];
const EXO_PUBLIC_ACTIONS = ['examLookup', 'examJoin', 'examState', 'examBegin', 'examSave', 'examSubmit'];

const EXO_HEADERS = {
  ExamSessions: ['sessionId', 'examId', 'courseSectionId', 'assignmentId', 'joinCode', 'status', 'durationMin', 'startAt', 'endAt',
                 'settingsJson', 'createdBy', 'createdAt', 'closedAt'],
  ExamAttempts: ['attemptId', 'sessionId', 'studentId', 'tokenHash', 'status', 'seed', 'joinedAt', 'startedAt', 'submittedAt',
                 'answers', 'exits', 'lastSeenAt', 'score', 'device']
};
const EXO_MIN_MINUTES = 5;
const EXO_MAX_MINUTES = 300;
const EXO_GRACE_SEC = 45;             // ยอมให้ส่งหลังหมดเวลาได้ไม่เกินกี่วินาที (เน็ตช้า)
const EXO_MAX_LOOKUP_FAIL = 150;      // เลขประจำตัวผิดสะสมต่อรอบ
const EXO_CACHE_SEC = 3600;
const EXO_DEFAULTS = { allowBack: true, shuffle: true, exitLimit: 2, showScore: true, watermark: false };

// ════════════════════════════════════════════════════════
// MIGRATION
// ════════════════════════════════════════════════════════
function migrateExamOnlineSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const log = [];
  ['ExamSessions', 'ExamAttempts'].forEach(n => {
    if (!ss.getSheetByName(n)) { getOrCreateSheet(ss, n, EXO_HEADERS[n]); log.push('สร้างชีต ' + n); }
    else log.push(n + ': มีอยู่แล้ว');
  });
  Logger.log(log.join('\n'));
  return log;
}

// ════════════════════════════════════════════════════════
// DISPATCH
// ════════════════════════════════════════════════════════
function examOnlineApi(action, body, user) {
  body = body || {};
  if (action === 'openExamSession')    return exo_open_(body, user);
  if (action === 'getExamSessions')    return exo_sessions_(body, user);
  if (action === 'getExamSessionLive') return exo_live_(body, user);
  if (action === 'startExamSession')   return exo_start_(body, user);
  if (action === 'closeExamSession')   return exo_close_(body, user);
  if (action === 'resetExamAttempt')   return exo_reset_(body, user);
  if (action === 'extendExamSession')  return exo_extend_(body, user);
  if (action === 'getOpenExamSessions') return exo_openList_(body, user);
  throw new Error('Unknown exam online action: ' + action);
}
function examOnlineStudentApi(action, body) {
  body = body || {};
  if (action === 'examLookup') return exo_lookup_(body);
  if (action === 'examJoin')   return exo_join_(body);
  if (action === 'examState')  return exo_state_(body);
  if (action === 'examBegin')  return exo_begin_(body);
  if (action === 'examSave')   return exo_save_(body);
  if (action === 'examSubmit') return exo_submit_(body);
  throw new Error('Unknown exam online action: ' + action);
}

// ════════════════════════════════════════════════════════
// HELPERS
// ════════════════════════════════════════════════════════
function exo_sessSheet_(ss) { return getOrCreateSheet(ss, 'ExamSessions', EXO_HEADERS.ExamSessions); }
function exo_attSheet_(ss) { return getOrCreateSheet(ss, 'ExamAttempts', EXO_HEADERS.ExamAttempts); }
function exo_now_() { return new Date().getTime(); }
function exo_iso_(ms) { return new Date(ms).toISOString(); }
function exo_ms_(iso) { const t = Date.parse(String(iso || '')); return isFinite(t) ? t : 0; }
// มีรอบสอบออนไลน์ของข้อสอบ+ห้องนี้ที่ยังไม่ปิดอยู่ไหม (Exams.gs ใช้กันถอนมอบหมาย/ลบคะแนนระหว่างสอบ)
function exo_hasOpenSession_(ss, examId, courseSectionId) {
  const sh = ss.getSheetByName('ExamSessions');
  if (!sh) return false;
  return sheetToObjects(sh).some(r => r.examId === String(examId) && r.courseSectionId === String(courseSectionId) && r.status !== 'closed');
}

function exo_cache_() { return CacheService.getScriptCache(); }
function exo_hash_(s) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return d.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('');
}
function exo_token_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }

function exo_settings_(raw) {
  let s = {};
  try { s = JSON.parse(String(raw || '{}')) || {}; } catch (e) { s = {}; }
  const out = {};
  out.allowBack = s.allowBack === undefined ? EXO_DEFAULTS.allowBack : !!s.allowBack;
  out.shuffle = s.shuffle === undefined ? EXO_DEFAULTS.shuffle : !!s.shuffle;
  out.showScore = s.showScore === undefined ? EXO_DEFAULTS.showScore : !!s.showScore;
  out.watermark = s.watermark === undefined ? EXO_DEFAULTS.watermark : !!s.watermark;
  const lim = Number(s.exitLimit);
  out.exitLimit = isFinite(lim) && lim >= 0 && lim <= 20 ? Math.round(lim) : EXO_DEFAULTS.exitLimit;   // 0 = ไม่จำกัด (แค่บันทึก)
  return out;
}

function exo_sessObj_(h, row) {
  const o = {};
  h.forEach((k, j) => { o[k] = row[j] === null || row[j] === undefined ? '' : row[j]; });
  return o;
}
// หารอบสอบจาก sessionId — { row, obj } หรือ null
function exo_findSession_(ss, sessionId) {
  const data = exo_sessSheet_(ss).getDataRange().getValues();
  const h = data[0].map(String), idIdx = h.indexOf('sessionId');
  for (let i = 1; i < data.length; i++) if (String(data[i][idIdx]) === String(sessionId)) return { row: i + 1, obj: exo_sessObj_(h, data[i]), headers: h };
  return null;
}
function exo_findSessionByCode_(ss, code) {
  const data = exo_sessSheet_(ss).getDataRange().getValues();
  const h = data[0].map(String), cIdx = h.indexOf('joinCode'), sIdx = h.indexOf('status');
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][cIdx]) === String(code) && String(data[i][sIdx]) !== 'closed') return { row: i + 1, obj: exo_sessObj_(h, data[i]), headers: h };
  }
  return null;
}
function exo_writeSession_(ss, found, patch) {
  const sheet = exo_sessSheet_(ss);
  const h = found.headers, row = h.map(k => (patch[k] !== undefined ? patch[k] : found.obj[k]));
  sheet.getRange(found.row, 1, 1, h.length).setValues([row]);
  Object.keys(patch).forEach(k => { found.obj[k] = patch[k]; });
  exo_cachePut_(found.obj);
}
// ข้อมูลรอบสอบที่นักเรียนเรียกบ่อย (poll) เก็บในแคช ไม่ต้องอ่านชีตทุกครั้ง
function exo_cachePut_(s, joined) {
  const key = 'exs_' + s.joinCode;
  let prev = null;
  try { prev = JSON.parse(exo_cache_().get(key) || 'null'); } catch (e) { prev = null; }
  const info = { sessionId: s.sessionId, examId: s.examId, courseSectionId: s.courseSectionId, assignmentId: s.assignmentId,
                 status: String(s.status), startAt: String(s.startAt || ''), endAt: String(s.endAt || ''), settingsJson: String(s.settingsJson || ''),
                 durationMin: Number(s.durationMin) || 0, joined: joined !== undefined ? joined : (prev ? prev.joined : 0) };
  exo_cache_().put(key, JSON.stringify(info), EXO_CACHE_SEC);
  return info;
}
function exo_sessionInfo_(ss, code) {
  code = String(code || '').replace(/\D/g, '');
  if (code.length !== 6) throw new Error('รหัสห้องสอบต้องมี 6 หลัก');
  let info = null;
  try { info = JSON.parse(exo_cache_().get('exs_' + code) || 'null'); } catch (e) { info = null; }
  if (!info) {
    const f = exo_findSessionByCode_(ss, code);
    if (!f) throw new Error('ไม่พบรหัสห้องสอบนี้ หรือรอบสอบปิดไปแล้ว');
    let joined = 0;
    sheetToObjects(exo_attSheet_(ss)).forEach(a => { if (a.sessionId === f.obj.sessionId) joined++; });
    info = exo_cachePut_(f.obj, joined);
  }
  if (info.status === 'closed') throw new Error('รอบสอบนี้ปิดแล้ว');
  info.code = code;
  return info;
}
// สถานะที่นักเรียนเห็น: running แต่เลยเวลา = ended
function exo_effStatus_(info) {
  if (info.status === 'running' && exo_ms_(info.endAt) && exo_now_() > exo_ms_(info.endAt)) return 'ended';
  return info.status;
}

function exo_normStudentCode_(v) {
  let s = String(v == null ? '' : v).replace(/\D/g, '');
  if (s.length > 0 && s.length < 5) s = ('00000' + s).slice(-5);
  return s;
}

function exo_loadExam_(ss, examId) {
  const f = ex_find_(ex_sheet_(ss), examId);
  if (!f) throw new Error('ไม่พบข้อสอบ');
  return ex_parse_(f.obj);
}

// ข้อสอบพร้อมสอบออนไลน์หรือยัง (ชุด A เท่านั้น) — คืนข้อความปัญหา หรือ '' ถ้าพร้อม
function exo_ready_(ex) {
  const miss = [], blank = [];
  for (let i = 0; i < ex.itemCount; i++) {
    if (ex.items[i].cancel) continue;
    if (!(ex.keys[0][i] || []).length) miss.push(i + 1);
    const q = ex.questions[i];
    let ok = String(q.text || '').trim() !== '';
    for (let c = 0; c < ex.choiceCount && ok; c++) if (!String((q.options || [])[c] || '').trim()) ok = false;
    if (!ok) blank.push(i + 1);
  }
  const list = a => a.slice(0, 8).join(', ') + (a.length > 8 ? ' และอีก ' + (a.length - 8) + ' ข้อ' : '');
  if (miss.length) return 'ยังไม่ได้ตั้งเฉลยข้อ ' + list(miss);
  if (blank.length) return 'ยังไม่ได้พิมพ์คำถามหรือตัวเลือกให้ครบ ข้อ ' + list(blank) + ' (แท็บ “คำถาม”)';
  if (ex.items.every(it => it.cancel)) return 'ข้อสอบไม่มีข้อที่ใช้สอบ';
  return '';
}

function exo_attObj_(h, row, rowNum) {
  const o = { _row: rowNum };
  h.forEach((k, j) => { o[k] = row[j] === null || row[j] === undefined ? '' : row[j]; });
  return o;
}
function exo_attempts_(ss, sessionId) {
  const data = exo_attSheet_(ss).getDataRange().getValues();
  const h = data[0].map(String), sIdx = h.indexOf('sessionId'), out = [];
  for (let i = 1; i < data.length; i++) if (String(data[i][sIdx]) === String(sessionId)) out.push(exo_attObj_(h, data[i], i + 1));
  return out;
}
function exo_writeAttempt_(ss, a, patch) {
  const h = EXO_HEADERS.ExamAttempts;
  const row = h.map(k => (patch[k] !== undefined ? patch[k] : a[k]));
  exo_attSheet_(ss).getRange(a._row, 1, 1, h.length).setValues([row]);
  Object.keys(patch).forEach(k => { a[k] = patch[k]; });
}
// หาแถวความพยายามจากโทเค็นของนักเรียน — ตรวจ session ตรงกัน ; ใช้แคช row ก่อนเพื่อไม่ต้องสแกนชีต
function exo_attemptByToken_(ss, info, token) {
  if (!token) throw new Error('ไม่พบข้อมูลการเข้าห้อง กรุณาเข้าห้องสอบใหม่');
  const hash = exo_hash_(token), sheet = exo_attSheet_(ss), h = EXO_HEADERS.ExamAttempts, ck = 'exa_' + hash;
  const rowOk = r => {
    if (!(r >= 2)) return null;
    const v = sheet.getRange(r, 1, 1, h.length).getValues()[0];
    const a = exo_attObj_(h, v, r);
    return String(a.tokenHash) === hash && String(a.sessionId) === String(info.sessionId) ? a : null;
  };
  const cached = Number(exo_cache_().get(ck));
  let a = cached ? rowOk(cached) : null;
  if (!a) {
    const data = sheet.getDataRange().getValues();
    const tIdx = h.indexOf('tokenHash');
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][tIdx]) === hash && String(data[i][h.indexOf('sessionId')]) === String(info.sessionId)) { a = exo_attObj_(h, data[i], i + 1); break; }
    }
  }
  if (!a) throw new Error('เข้าห้องสอบใหม่อีกครั้ง — ข้อมูลการเข้าห้องนี้ใช้ไม่ได้แล้ว (ให้ครูกด “ให้เข้าใหม่” ถ้าเปลี่ยนเครื่อง)');
  exo_cache_().put(ck, String(a._row), EXO_CACHE_SEC);
  return a;
}

// สุ่มแบบกำหนดเมล็ด (ผลซ้ำได้) สำหรับสลับข้อ/ตัวเลือกต่อคน
function exo_rng_(seed) {
  let a = (Number(seed) >>> 0) || 1;
  return function () {
    a = (a + 0x6D2B79F5) >>> 0;
    let t = a; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
function exo_shuffle_(arr, rand) {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(rand() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; }
  return a;
}

// ข้อสอบที่นักเรียนเห็น: ไม่มีเฉลย ไม่มีข้อที่ยกเลิก ; orig = ลำดับ/ตัวเลือกต้นฉบับ (ใช้ส่งคำตอบกลับ)
function exo_presented_(ex, settings, seed) {
  const idx = [];
  for (let i = 0; i < ex.itemCount; i++) if (!ex.items[i].cancel) idx.push(i);
  const rand = exo_rng_(seed);
  const order = settings.shuffle ? exo_shuffle_(idx, rand) : idx;
  return order.map(i => {
    const q = ex.questions[i];
    const opts = []; for (let c = 0; c < ex.choiceCount; c++) opts.push(c);
    const co = settings.shuffle ? exo_shuffle_(opts, rand) : opts;
    return { orig: i, text: String(q.text), options: co.map(c => ({ orig: c, text: String(q.options[c] || '') })) };
  });
}

// ตรวจและแปลงคำตอบจากเครื่องนักเรียนเป็นสตริงมาตรฐาน — ข้อที่ยกเลิก/ไม่ตอบ = '_' ; ไม่รับ '*'
function exo_cleanAnswers_(ex, raw) {
  let s = String(raw == null ? '' : raw).trim().toLowerCase();
  if (s.length !== ex.itemCount) throw new Error('ข้อมูลคำตอบไม่ครบ กรุณาลองใหม่');
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const c = s.charAt(i);
    if (ex.items[i].cancel || c === '_' || c === '*') { out += '_'; continue; }
    const n = c.charCodeAt(0) - 97;
    if (!(n >= 0 && n < ex.choiceCount)) throw new Error('คำตอบข้อ ' + (i + 1) + ' ไม่ถูกต้อง');
    out += c;
  }
  return out;
}
function exo_answeredCount_(ex, s) {
  let n = 0; s = String(s || '');
  for (let i = 0; i < ex.itemCount; i++) if (!ex.items[i].cancel && s.charAt(i) && s.charAt(i) !== '_') n++;
  return n;
}
function exo_shownCount_(ex) { return ex.items.filter(it => !it.cancel).length; }

// ตรวจและบันทึกผลของหลายคนพร้อมกัน: อัปเดตความพยายาม + ExamResponses + Scores — เรียกภายใน lock เท่านั้น
//  list: [{ a: attempt, answers, how: 'submitted'|'forced' }]  คืน map attemptId → { score, correct }
function exo_finalizeMany_(ss, session, ex, list) {
  if (!list.length) return {};
  const asgId = String(session.assignmentId), secId = String(session.courseSectionId);
  const respSheet = ex_respSheet_(ss);
  const data = respSheet.getDataRange().getValues();
  const h = data[0].map(String), col = k => h.indexOf(k);
  const rowOf = {};
  for (let i = 1; i < data.length; i++) if (String(data[i][col('examId')]) === ex.examId) rowOf[String(data[i][col('studentId')])] = i + 1;
  const nowIso = exo_iso_(exo_now_());
  const appendRows = [], scoreUpdates = [], result = {};
  list.forEach(it => {
    const a = it.a, g = ex_grade_(ex, 0, it.answers);
    const exits = Number(a.exits) || 0;
    const flags = 'online' + (exits ? ' exits=' + exits : '') + (it.how === 'forced' ? ' forced' : '');
    const row = h.map(() => '');
    row[col('examId')] = ex.examId; row[col('courseSectionId')] = secId; row[col('studentId')] = String(a.studentId);
    row[col('version')] = 'A'; row[col('channel')] = 'online'; row[col('answers')] = it.answers; row[col('flags')] = flags;
    row[col('score')] = g.score; row[col('scannedBy')] = 'online'; row[col('scannedAt')] = nowIso;
    const existing = rowOf[String(a.studentId)];
    if (existing) {
      row[col('responseId')] = data[existing - 1][col('responseId')];
      row[col('attempt')] = (Number(data[existing - 1][col('attempt')]) || 1) + 1;
      respSheet.getRange(existing, 1, 1, h.length).setValues([row]);
    } else {
      row[col('responseId')] = ws_id_('rsp_', 12); row[col('attempt')] = 1;
      appendRows.push(row);
    }
    scoreUpdates.push({ assignmentId: asgId, studentId: String(a.studentId), score: g.score });
    exo_writeAttempt_(ss, a, { status: it.how, submittedAt: nowIso, answers: it.answers, score: g.score });
    result[a.attemptId] = { score: g.score, correct: g.correct };
  });
  if (appendRows.length) respSheet.getRange(respSheet.getLastRow() + 1, 1, appendRows.length, h.length).setValues(appendRows);
  if (scoreUpdates.length) saveScoresBatch({ updates: scoreUpdates }, { memberId: 'online', email: '', role: 'online' });
  return result;
}

// ปิดรอบ: ส่งให้ทุกคนที่ยังทำอยู่ด้วยคำตอบที่บันทึกล่าสุด (ภายใน lock)
function exo_closeInternal_(ss, found) {
  const s = found.obj;
  const ex = exo_loadExam_(ss, s.examId);
  const pending = exo_attempts_(ss, s.sessionId).filter(a => a.status === 'joined' || a.status === 'running');
  const list = pending.filter(a => a.status === 'running' || String(a.answers)).map(a => ({
    a: a, how: 'forced', answers: ex_checkAnswers_(ex, String(a.answers || '')).ok ? String(a.answers) : new Array(ex.itemCount + 1).join('_')
  }));
  exo_finalizeMany_(ss, s, ex, list);
  // ที่เข้าห้องแล้วแต่ไม่เคยเริ่ม ไม่มีผลสอบ — ปิดสถานะไว้เฉย ๆ
  pending.filter(a => a.status === 'joined').forEach(a => exo_writeAttempt_(ss, a, { status: 'forced', submittedAt: exo_iso_(exo_now_()) }));
  exo_writeSession_(ss, found, { status: 'closed', closedAt: exo_iso_(exo_now_()) });
  return list.length;
}

// ถึงเวลาแล้วปิดรอบอัตโนมัติ (เรียกตอนครูเปิดจอสด) — หมดเวลา + เผื่อ grace
function exo_tick_(ss, found) {
  const s = found.obj;
  if (s.status === 'running' && exo_now_() > exo_ms_(s.endAt) + EXO_GRACE_SEC * 1000) {
    ex_lock_(function () {
      const again = exo_findSession_(ss, s.sessionId);
      if (again && again.obj.status === 'running') { exo_closeInternal_(ss, again); found.obj = again.obj; }
    });
    const fresh = exo_findSession_(ss, s.sessionId); if (fresh) { found.obj = fresh.obj; found.row = fresh.row; }
  }
}

// ════════════════════════════════════════════════════════
// ครู: เปิดรอบสอบ
//  body: { examId, courseSectionId, durationMin, settings:{ allowBack, shuffle, exitLimit, showScore, watermark } }
//  ถ้าห้องนี้มีรอบที่ยังไม่ปิดของข้อสอบนี้อยู่แล้ว คืนรอบเดิม (reused: true) ไม่สร้างซ้ำ
// ════════════════════════════════════════════════════════
function exo_open_(body, user) {
  if (!body.courseSectionId) throw new Error('ต้องเลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const ex = L.ex;
  if (!L.sf.secMap[body.courseSectionId]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  const asg = ex_assignedRows_(ss, ex.examId, L.sf.secMap).filter(a => a.courseSectionId === body.courseSectionId)[0];
  if (!asg) throw new Error('ยังไม่ได้มอบหมายข้อสอบนี้ให้ห้องนี้');
  const problem = exo_ready_(ex);
  if (problem) throw new Error(problem);
  const dur = Math.round(Number(body.durationMin));
  if (!(dur >= EXO_MIN_MINUTES && dur <= EXO_MAX_MINUTES)) throw new Error('เวลาสอบต้องอยู่ระหว่าง ' + EXO_MIN_MINUTES + '–' + EXO_MAX_MINUTES + ' นาที');
  const settings = exo_settings_(JSON.stringify(body.settings || {}));

  return ex_lock_(function () {
    const sheet = exo_sessSheet_(ss);
    const data = sheet.getDataRange().getValues();
    const h = data[0].map(String), col = k => h.indexOf(k);
    const used = {};
    for (let i = 1; i < data.length; i++) {
      const st = String(data[i][col('status')]);
      if (st === 'closed') continue;
      if (String(data[i][col('examId')]) === ex.examId && String(data[i][col('courseSectionId')]) === String(body.courseSectionId)) {
        return { ok: true, reused: true, session: exo_pub_(exo_sessObj_(h, data[i]), L.sf.secMap) };
      }
      used[String(data[i][col('joinCode')])] = true;
    }
    let code = '';
    for (let t = 0; t < 50; t++) {
      code = ('000000' + Math.floor(Math.random() * 1000000)).slice(-6);
      if (!used[code] && code.charAt(0) !== '0') break;
      code = '';
    }
    if (!code) throw new Error('สร้างรหัสห้องสอบไม่สำเร็จ ลองใหม่อีกครั้ง');
    const now = exo_iso_(exo_now_());
    const obj = { sessionId: ws_id_('exs_', 12), examId: ex.examId, courseSectionId: String(body.courseSectionId), assignmentId: asg.assignmentId,
                  joinCode: code, status: 'lobby', durationMin: dur, startAt: '', endAt: '', settingsJson: JSON.stringify(settings),
                  createdBy: user.memberId, createdAt: now, closedAt: '' };
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, h.length).setValues([h.map(k => obj[k] === undefined ? '' : obj[k])]);
    exo_cachePut_(obj, 0);
    return { ok: true, reused: false, session: exo_pub_(obj, L.sf.secMap) };
  });
}
function exo_pub_(o, secMap) {
  const sec = secMap && secMap[o.courseSectionId];
  return { sessionId: String(o.sessionId), examId: String(o.examId), courseSectionId: String(o.courseSectionId), sectionName: sec ? sec.sectionName : '',
           joinCode: String(o.joinCode), status: String(o.status), durationMin: Number(o.durationMin) || 0, startAt: String(o.startAt || ''),
           endAt: String(o.endAt || ''), settings: exo_settings_(o.settingsJson), createdAt: String(o.createdAt || ''), closedAt: String(o.closedAt || '') };
}
// โหลดรอบสอบพร้อมตรวจสิทธิ์ของครู
function exo_loadSession_(ss, sessionId, user) {
  const found = exo_findSession_(ss, sessionId);
  if (!found) throw new Error('ไม่พบรอบสอบ');
  const L = ex_loadForUser_(ss, found.obj.examId, user);
  if (!L.sf.secMap[found.obj.courseSectionId]) throw new Error('ไม่มีสิทธิ์ดูรอบสอบนี้');
  return { found: found, L: L };
}

function exo_sessions_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = ex_loadForUser_(ss, body.examId, user);
  const rows = sheetToObjects(exo_sessSheet_(ss)).filter(s => s.examId === L.ex.examId && L.sf.secMap[s.courseSectionId]);
  const att = sheetToObjects(exo_attSheet_(ss));
  const out = rows.map(s => {
    const mine = att.filter(a => a.sessionId === s.sessionId);
    const p = exo_pub_(s, L.sf.secMap);
    p.attemptCount = mine.length; p.submittedCount = mine.filter(a => a.status === 'submitted' || a.status === 'forced').length;
    return p;
  }).sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));
  return { ok: true, sessions: out };
}

// ครู: รอบสอบที่ยังไม่ปิดของทุกห้องที่สอน (ใช้แสดงป้าย "กำลังสอบอยู่" ที่หน้าวันนี้และหน้าห้องเรียน)
//  body: {}  →  { ok, sessions: [{ sessionId, examId, examTitle, courseSectionId, sectionName, joinCode, status, durationMin, startAt, endAt }] }
function exo_openList_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sf = ex_sectionsFor_(ss, user);
  const rows = sheetToObjects(exo_sessSheet_(ss)).filter(s => s.status !== 'closed' && sf.secMap[s.courseSectionId]);
  if (!rows.length) return { ok: true, sessions: [] };
  const titles = {};
  sheetToObjects(ex_sheet_(ss)).forEach(e => { titles[e.examId] = e.title; });
  const now = exo_now_();
  const out = [];
  rows.forEach(r => {
    // รอบที่หมดเวลาเกินช่วงผ่อนผันแล้ว ถือว่าปิด (ตัวปิดจริงทำที่จอสด/นักเรียน) — ไม่แสดงเป็นกำลังสอบ
    if (r.status === 'running' && now > exo_ms_(r.endAt) + EXO_GRACE_SEC * 1000) return;
    const p = exo_pub_(r, sf.secMap);
    p.examTitle = String(titles[r.examId] || '');
    out.push(p);
  });
  out.sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));
  return { ok: true, sessions: out.map(p => ({ sessionId: p.sessionId, examId: p.examId, examTitle: p.examTitle, courseSectionId: p.courseSectionId,
    sectionName: p.sectionName, joinCode: p.joinCode, status: p.status, durationMin: p.durationMin, startAt: p.startAt, endAt: p.endAt })) };
}

// ครู: จอสด — รายชื่อทั้งห้องกับสถานะ
function exo_live_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const S = exo_loadSession_(ss, body.sessionId, user);
  const found = S.found;
  exo_tick_(ss, found);
  const s = found.obj, ex = S.L.ex;
  const attempts = exo_attempts_(ss, s.sessionId), byStu = {};
  attempts.forEach(a => { byStu[a.studentId] = a; });
  const csAll = sheetToObjects(getOrCreateSheet(ss, 'CourseStudents', GR_HEADERS.CourseStudents)).filter(r => r.courseSectionId === s.courseSectionId && r.active !== 'false');
  const stuMap = toMap(sheetToObjects(getOrCreateSheet(ss, 'Students', GR_HEADERS.Students)), 'studentId');
  const shown = exo_shownCount_(ex);
  const students = csAll.map(r => {
    const st = stuMap[r.studentId] || {}, a = byStu[r.studentId];
    return {
      studentId: r.studentId, number: r.studentNumber || '', schoolStudentId: String(st.schoolStudentId || ''), name: ex_studentName_(st),
      status: a ? String(a.status) : 'absent', answered: a ? exo_answeredCount_(ex, a.answers) : 0, exits: a ? Number(a.exits) || 0 : 0,
      lastSeenAt: a ? String(a.lastSeenAt || '') : '', score: a && (a.status === 'submitted' || a.status === 'forced') && a.score !== '' ? Number(a.score) : null
    };
  }).sort((x, y) => Number(x.number) - Number(y.number));
  const c = { absent: 0, joined: 0, running: 0, submitted: 0 };
  students.forEach(x => { if (x.status === 'forced' || x.status === 'submitted') c.submitted++; else c[x.status] = (c[x.status] || 0) + 1; });
  return { ok: true, session: exo_pub_(s, S.L.sf.secMap), examTitle: ex.title, itemCount: shown, totalScore: ex.totalScore, serverNow: exo_iso_(exo_now_()), students: students, counts: c };
}

function exo_start_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const S = exo_loadSession_(ss, body.sessionId, user);
  return ex_lock_(function () {
    const found = exo_findSession_(ss, body.sessionId);
    const s = found.obj;
    if (s.status === 'running') return { ok: true, already: true, session: exo_pub_(s, S.L.sf.secMap) };
    if (s.status !== 'lobby') throw new Error('รอบสอบนี้ปิดแล้ว');
    const now = exo_now_();
    exo_writeSession_(ss, found, { status: 'running', startAt: exo_iso_(now), endAt: exo_iso_(now + Number(s.durationMin) * 60000) });
    return { ok: true, session: exo_pub_(found.obj, S.L.sf.secMap) };
  });
}
function exo_extend_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const S = exo_loadSession_(ss, body.sessionId, user);
  const m = Math.round(Number(body.minutes));
  if (!(m >= 1 && m <= 60)) throw new Error('เพิ่มเวลาได้ครั้งละ 1–60 นาที');
  return ex_lock_(function () {
    const found = exo_findSession_(ss, body.sessionId);
    if (found.obj.status !== 'running') throw new Error('เพิ่มเวลาได้เฉพาะรอบที่กำลังสอบ');
    exo_writeSession_(ss, found, { endAt: exo_iso_(exo_ms_(found.obj.endAt) + m * 60000), durationMin: Number(found.obj.durationMin) + m });
    return { ok: true, session: exo_pub_(found.obj, S.L.sf.secMap) };
  });
}
function exo_close_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const S = exo_loadSession_(ss, body.sessionId, user);
  return ex_lock_(function () {
    const found = exo_findSession_(ss, body.sessionId);
    if (found.obj.status === 'closed') return { ok: true, already: true, finalized: 0, session: exo_pub_(found.obj, S.L.sf.secMap) };
    const n = exo_closeInternal_(ss, found);
    return { ok: true, finalized: n, session: exo_pub_(found.obj, S.L.sf.secMap) };
  });
}
// ให้นักเรียนเข้าห้องใหม่ (เปลี่ยนเครื่อง/เครื่องดับ) — เก็บคำตอบที่ทำไว้ ล้างการผูกเครื่องเดิม
function exo_reset_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const S = exo_loadSession_(ss, body.sessionId, user);
  return ex_lock_(function () {
    if (S.found.obj.status === 'closed') throw new Error('รอบสอบนี้ปิดแล้ว');
    const a = exo_attempts_(ss, body.sessionId).filter(x => x.studentId === String(body.studentId))[0];
    if (!a) throw new Error('นักเรียนคนนี้ยังไม่ได้เข้าห้อง');
    if (a.status === 'submitted' || a.status === 'forced') throw new Error('นักเรียนคนนี้ส่งข้อสอบแล้ว');
    exo_writeAttempt_(ss, a, { tokenHash: '' });
    return { ok: true };
  });
}

// ════════════════════════════════════════════════════════
// นักเรียน (ไม่มีบัญชี Google — ยืนยันด้วยรหัสห้อง + เลขประจำตัว + โทเค็นของเครื่อง)
// ════════════════════════════════════════════════════════
function exo_failCount_(info, bump) {
  const key = 'exf_' + info.sessionId, c = exo_cache_();
  const n = Number(c.get(key)) || 0;
  if (bump) c.put(key, String(n + 1), EXO_CACHE_SEC);
  return n + (bump ? 1 : 0);
}
// รายชื่อห้องที่สอบ (แคชไว้ต่อรอบ — นักเรียนทั้งห้องเข้าพร้อมกัน ไม่ต้องอ่านชีตซ้ำ) byCode: เลขประจำตัว 5 หลัก → นักเรียน
function exo_roster_(ss, info) {
  const key = 'exr_' + info.sessionId;
  try { const c = JSON.parse(exo_cache_().get(key) || 'null'); if (c) return c; } catch (e) {}
  const csRows = sheetToObjects(getOrCreateSheet(ss, 'CourseStudents', GR_HEADERS.CourseStudents)).filter(r => r.courseSectionId === info.courseSectionId && r.active !== 'false');
  const num = {}; csRows.forEach(r => { num[r.studentId] = String(r.studentNumber || ''); });
  const byCode = {}, byId = {};
  sheetToObjects(getOrCreateSheet(ss, 'Students', GR_HEADERS.Students)).forEach(st => {
    if (num[st.studentId] === undefined) return;
    const o = { studentId: String(st.studentId), name: ex_studentName_(st), number: num[st.studentId], schoolStudentId: exo_normStudentCode_(st.schoolStudentId) };
    byId[o.studentId] = o; if (o.schoolStudentId.length === 5) byCode[o.schoolStudentId] = o;
  });
  const ex = exo_loadExam_(ss, info.examId);
  const out = { title: ex.title, sectionName: exo_sectionName_(ss, info.courseSectionId), byCode: byCode, byId: byId };
  exo_cache_().put(key, JSON.stringify(out), 1800);
  return out;
}
function exo_findStudent_(ss, info, studentCode) {
  const code = exo_normStudentCode_(studentCode);
  if (code.length !== 5) { exo_failCount_(info, true); throw new Error('เลขประจำตัวต้องเป็นตัวเลข 5 หลัก'); }
  if (exo_failCount_(info, false) >= EXO_MAX_LOOKUP_FAIL) throw new Error('กรอกเลขประจำตัวผิดหลายครั้งเกินไป กรุณาแจ้งครู');
  const R = exo_roster_(ss, info), st = R.byCode[code];
  if (!st) { exo_failCount_(info, true); throw new Error('ไม่พบเลขประจำตัวนี้ในห้องที่สอบ ตรวจสอบเลขอีกครั้ง'); }
  return { st: st, roster: R };
}
function exo_sectionName_(ss, id) {
  const s = sheetToObjects(getOrCreateSheet(ss, 'CourseSections', GR_HEADERS.CourseSections)).filter(x => x.courseSectionId === id)[0];
  return s ? String(s.sectionName) : '';
}

function exo_lookup_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const info = exo_sessionInfo_(ss, body.code);
  const f = exo_findStudent_(ss, info, body.studentCode);
  return { ok: true, name: f.st.name, number: f.st.number, sectionName: f.roster.sectionName, examTitle: f.roster.title,
           status: exo_effStatus_(info), durationMin: Number(info.durationMin) || 0,
           settings: { exitLimit: exo_settings_(info.settingsJson).exitLimit, allowBack: exo_settings_(info.settingsJson).allowBack } };
}

// เข้าห้อง: สร้างความพยายามใหม่ หรือกลับเข้าด้วยโทเค็นเดิม
function exo_join_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const info0 = exo_sessionInfo_(ss, body.code);
  if (exo_effStatus_(info0) === 'ended') throw new Error('หมดเวลาสอบแล้ว');
  const f = exo_findStudent_(ss, info0, body.studentCode), st = f.st;
  return ex_lock_(function () {
    const info = exo_sessionInfo_(ss, body.code);   // อ่านใหม่ใน lock (ครูอาจกดเริ่ม/ปิดระหว่างนี้)
    const mine = exo_attempts_(ss, info.sessionId).filter(a => a.studentId === st.studentId)[0];
    const token = exo_token_(), hash = exo_hash_(token);
    const device = ws_str_(body.device, 120);
    const nowIso = exo_iso_(exo_now_());
    if (mine) {
      if (mine.status === 'submitted' || mine.status === 'forced') throw new Error('คุณส่งข้อสอบนี้แล้ว');
      const hasToken = String(mine.tokenHash) !== '';
      const sameDevice = hasToken && body.token && exo_hash_(body.token) === String(mine.tokenHash);
      if (hasToken && !sameDevice) throw new Error('เลขประจำตัวนี้เข้าห้องสอบแล้วจากอีกเครื่อง ถ้าต้องการเปลี่ยนเครื่อง ให้แจ้งครูกด “ให้เข้าใหม่”');
      if (sameDevice) {
        exo_writeAttempt_(ss, mine, { lastSeenAt: nowIso });
        return { ok: true, token: String(body.token), name: st.name, number: st.number, status: String(mine.status), resumed: true };
      }
      exo_writeAttempt_(ss, mine, { tokenHash: hash, device: device, lastSeenAt: nowIso });   // ครูอนุญาตให้เข้าใหม่ (เก็บคำตอบเดิม)
      exo_cache_().put('exa_' + hash, String(mine._row), EXO_CACHE_SEC);
      return { ok: true, token: token, name: st.name, number: st.number, status: String(mine.status), resumed: true };
    }
    const sheet = exo_attSheet_(ss), h = EXO_HEADERS.ExamAttempts;
    const obj = { attemptId: ws_id_('eat_', 12), sessionId: info.sessionId, studentId: st.studentId, tokenHash: hash, status: 'joined',
                  seed: Math.floor(Math.random() * 2147483646) + 1, joinedAt: nowIso, startedAt: '', submittedAt: '', answers: '', exits: 0, lastSeenAt: nowIso, score: '', device: device };
    const rowNum = sheet.getLastRow() + 1;
    sheet.getRange(rowNum, 1, 1, h.length).setValues([h.map(k => obj[k])]);
    exo_cache_().put('exa_' + hash, String(rowNum), EXO_CACHE_SEC);
    exo_cachePut_({ sessionId: info.sessionId, examId: info.examId, courseSectionId: info.courseSectionId, assignmentId: info.assignmentId, joinCode: info.code,
                    status: info.status, startAt: info.startAt, endAt: info.endAt, settingsJson: info.settingsJson, durationMin: info.durationMin }, (info.joined || 0) + 1);
    return { ok: true, token: token, name: st.name, number: st.number, status: 'joined', resumed: false };
  });
}

// poll: สถานะรอบ + ของตัวเอง — ช่วงห้องรอใช้แคชล้วน ๆ
function exo_state_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let info;
  try { info = exo_sessionInfo_(ss, body.code); }
  catch (e) { return { ok: true, status: 'closed', serverNow: exo_iso_(exo_now_()), attemptStatus: 'forced' }; }
  const out = { ok: true, status: exo_effStatus_(info), serverNow: exo_iso_(exo_now_()), endAt: info.endAt, joined: info.joined || 0 };
  if (out.status !== 'lobby') { const a = exo_attemptByToken_(ss, info, body.token); out.attemptStatus = String(a.status); }
  return out;
}

// เริ่มทำ: ส่งข้อสอบ (ไม่มีเฉลย) ตามลำดับที่สลับของนักเรียนคนนี้ + คำตอบที่เคยบันทึกไว้
function exo_begin_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const info = exo_sessionInfo_(ss, body.code);
  const a = exo_attemptByToken_(ss, info, body.token);
  const ex = exo_loadExam_(ss, info.examId), settings = exo_settings_(info.settingsJson);
  const eff = exo_effStatus_(info);
  if (a.status === 'submitted' || a.status === 'forced') return exo_doneResult_(ss, info, ex, settings, a);
  if (eff === 'lobby') throw new Error('ยังไม่เริ่มสอบ กรุณารอครู');
  if (eff === 'ended') return exo_forceOne_(ss, info, ex, settings, a, null);
  const who = exo_roster_(ss, info).byId[String(a.studentId)] || { name: '', number: '', schoolStudentId: '' };
  const patch = { lastSeenAt: exo_iso_(exo_now_()) };
  if (a.status === 'joined') { patch.status = 'running'; patch.startedAt = exo_iso_(exo_now_()); }
  else if (body.reload) {
    // โหลดหน้าใหม่ระหว่างสอบ นับเป็นการออกหนึ่งครั้ง — ยกเว้นเครื่องที่เพิ่งได้รับข้อสอบแล้วยังไม่เคยบันทึกอะไรเลย
    // (หน้าค้างตอนเริ่มสอบ แล้วนักเรียนรีเฟรช) ไม่ใช่การแอบออกจากหน้า
    const neverSynced = Math.abs(exo_ms_(a.lastSeenAt) - exo_ms_(a.startedAt)) <= 2000 && String(a.answers || '').replace(/_/g, '') === '';
    if (!neverSynced) patch.exits = (Number(a.exits) || 0) + 1;
  }
  exo_writeAttempt_(ss, a, patch);
  if (body.reload && settings.exitLimit > 0 && (Number(a.exits) || 0) >= settings.exitLimit) {
    return exo_forceOne_(ss, info, ex, settings, a, String(a.answers || ''));
  }
  let saved = String(a.answers || '');
  if (!ex_checkAnswers_(ex, saved).ok) saved = new Array(ex.itemCount + 1).join('_');
  return {
    ok: true, questions: exo_presented_(ex, settings, a.seed), saved: saved, itemCount: ex.itemCount, exits: Number(a.exits) || 0,
    settings: { allowBack: settings.allowBack, showScore: settings.showScore, watermark: settings.watermark, exitLimit: settings.exitLimit },
    title: ex.title, instructions: ex.instructions, labelStyle: ex.labelStyle, who: { name: who.name, number: who.number, schoolStudentId: who.schoolStudentId },
    endAt: info.endAt, serverNow: exo_iso_(exo_now_())
  };
}
function exo_doneResult_(ss, info, ex, settings, a) {
  const out = { ok: true, done: true, how: String(a.status), exits: Number(a.exits) || 0 };
  if (settings.showScore && a.score !== '') { out.score = Number(a.score); out.maxScore = ex.totalScore; }
  return out;
}
// ส่งให้นักเรียนคนเดียว (หมดเวลา / ออกเกินกำหนด) ด้วยคำตอบที่กำหนด หรือที่บันทึกล่าสุด
function exo_forceOne_(ss, info, ex, settings, a, answersOrNull) {
  return ex_lock_(function () {
    const f = exo_findSession_(ss, info.sessionId);
    const fresh = exo_attempts_(ss, info.sessionId).filter(x => x.attemptId === a.attemptId)[0] || a;
    if (fresh.status === 'submitted' || fresh.status === 'forced') return exo_doneResult_(ss, info, ex, settings, fresh);
    let ans = answersOrNull !== null && answersOrNull !== undefined ? answersOrNull : String(fresh.answers || '');
    if (!ex_checkAnswers_(ex, ans).ok) ans = new Array(ex.itemCount + 1).join('_');
    const r = exo_finalizeMany_(ss, f.obj, ex, [{ a: fresh, how: 'forced', answers: ans }]);
    fresh.score = r[fresh.attemptId].score;
    return exo_doneResult_(ss, info, ex, settings, fresh);
  });
}

// บันทึกความคืบหน้า (heartbeat ทุก ~25 วินาทีและเมื่อออกจากหน้า)  body: { code, token, answers, exits }
function exo_save_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const info = exo_sessionInfo_(ss, body.code);
  const a = exo_attemptByToken_(ss, info, body.token);
  const settings = exo_settings_(info.settingsJson);
  if (a.status === 'submitted' || a.status === 'forced') {
    const ex0 = exo_loadExam_(ss, info.examId);
    return exo_doneResult_(ss, info, ex0, settings, a);
  }
  const ex = exo_loadExam_(ss, info.examId);
  const eff = exo_effStatus_(info);
  const withinGrace = exo_now_() <= exo_ms_(info.endAt) + EXO_GRACE_SEC * 1000;
  let answers = null;
  if (body.answers !== undefined && body.answers !== null && (eff === 'running' || withinGrace)) answers = exo_cleanAnswers_(ex, body.answers);
  const exitsIn = Math.max(0, Math.min(999, Math.round(Number(body.exits) || 0)));
  const exits = Math.max(Number(a.exits) || 0, exitsIn);
  const patch = { lastSeenAt: exo_iso_(exo_now_()), exits: exits };
  if (answers !== null && eff === 'running') patch.answers = answers;
  exo_writeAttempt_(ss, a, patch);
  if (eff === 'ended') return exo_forceOne_(ss, info, ex, settings, a, answers);
  if (settings.exitLimit > 0 && exits >= settings.exitLimit) return exo_forceOne_(ss, info, ex, settings, a, answers !== null ? answers : String(a.answers || ''));
  return { ok: true, serverNow: exo_iso_(exo_now_()), endAt: info.endAt, status: eff, exits: exits };
}

// ส่งข้อสอบ  body: { code, token, answers }
function exo_submit_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const info = exo_sessionInfo_(ss, body.code);
  const a = exo_attemptByToken_(ss, info, body.token);
  const ex = exo_loadExam_(ss, info.examId), settings = exo_settings_(info.settingsJson);
  if (a.status === 'submitted' || a.status === 'forced') return exo_doneResult_(ss, info, ex, settings, a);
  const eff = exo_effStatus_(info);
  if (eff === 'lobby') throw new Error('ยังไม่เริ่มสอบ');
  const withinGrace = exo_now_() <= exo_ms_(info.endAt) + EXO_GRACE_SEC * 1000;
  const mine = exo_cleanAnswers_(ex, body.answers);
  return ex_lock_(function () {
    const f = exo_findSession_(ss, info.sessionId);
    const fresh = exo_attempts_(ss, info.sessionId).filter(x => x.attemptId === a.attemptId)[0] || a;
    if (fresh.status === 'submitted' || fresh.status === 'forced') return exo_doneResult_(ss, info, ex, settings, fresh);
    const exitsIn = Math.max(0, Math.min(999, Math.round(Number(body.exits) || 0)));
    if (exitsIn > (Number(fresh.exits) || 0)) fresh.exits = exitsIn;
    let ans = mine, how = 'submitted';
    if (!withinGrace) { ans = ex_checkAnswers_(ex, String(fresh.answers || '')).ok ? String(fresh.answers) : new Array(ex.itemCount + 1).join('_'); how = 'forced'; }
    const r = exo_finalizeMany_(ss, f.obj, ex, [{ a: fresh, how: how, answers: ans }]);
    fresh.score = r[fresh.attemptId].score;
    return exo_doneResult_(ss, info, ex, settings, fresh);
  });
}
