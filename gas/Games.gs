// Games.gs — เกมในคาบที่นักเรียนใช้มือถือ: Word cloud, โพลสด, ถูกหรือผิด, กระดานคำถาม, แบบทดสอบเร็ว
//
// ใช้โครงเดียวกันทุกเกม: ครูเปิดรอบ → ระบบให้รหัสห้อง 6 หลัก (+QR) → นักเรียนเข้าด้วยรหัส ไม่ต้องล็อกอิน ไม่ต้องกรอกชื่อ
// → ส่งคำ/โหวต/คำถาม → จอครูเห็นผลสด → ครูปิดรอบ
//
// วิธีติดตั้ง
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Games วางโค้ดนี้ทั้งไฟล์ (ต้องมี Worksheets.gs และ Exams.gs ติดตั้งอยู่แล้ว ใช้ฟังก์ชัน ws_* / ex_* ร่วมกัน)
//  2. Code.gs (doPost) เพิ่ม 2 บรรทัด
//     - ก่อนบรรทัด  const user = verifyToken(token);  (ต่อจากบรรทัด EXO_PUBLIC_ACTIONS) — นักเรียนไม่มีบัญชี จึงต้องมาก่อนการตรวจ token ของครู:
//           if (GM_PUBLIC_ACTIONS.indexOf(action) >= 0) return respond(gamesStudentApi(action, body));
//     - ต่อจากบรรทัด EXO_ACTIONS:
//           if (GM_ACTIONS.indexOf(action) >= 0) return respond(gamesApi(action, body, user));
//  3. เลือกฟังก์ชัน migrateGamesSchema แล้วกด Run หนึ่งครั้ง (รันซ้ำได้)
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// ความเป็นส่วนตัว / ความปลอดภัย
//  - นักเรียนไม่ถูกระบุตัวตน: เครื่องสร้างรหัสสุ่ม (clientId) เก็บในเครื่อง เซิร์ฟเวอร์เก็บเฉพาะ hash ย่อ ใช้จำกัดจำนวนที่ส่งต่อคน
//  - เฉลยข้อถูก/ผิดไม่ถูกส่งไปเครื่องนักเรียนจนกว่าครูกด "เฉลย"
//  - ข้อความทุกอย่างผ่าน gm_text_ (ตัดอักขระควบคุม จำกัดความยาว) และ ws_cell_ ก่อนลงชีต (กันสูตร) ; หน้าเว็บ escape ทุกครั้งที่แสดง
//  - ครูซ่อนคำ/คำถามได้ และเปิด "ตรวจก่อนแสดง" ได้ (คำใหม่ไม่ขึ้นจอจนกว่าครูอนุมัติ)
//  - เพดาน GM_MAX_ENTRIES รายการต่อรอบ ; รอบเก่ากว่า GM_MAX_AGE_H ชั่วโมงถือว่าปิดแล้ว
//
// โครงข้อมูล
//  - GameSessions: 1 แถวต่อรอบ  type = cloud | poll | tf | board | quiz | match  status = open | closed
//    คอลัมน์ revealed: poll/tf = '1' เมื่อเฉลยแล้ว ; quiz = สถานะเกม "idx|phase|startAtMs" (phase = lobby | q | r | end)
//  - GameEntries : 1 แถวต่อรายการ  kind = w (คำ) | v (โหวต) | q (คำถาม) | u (กดเห็นด้วยกับคำถาม, value = entryId ของคำถาม)
//    match (จับคู่คำเป็นทีม): kind = t (เลือกทีม value = ลำดับทีม) | m (จับคู่ถูก value = ข้อ|ทีม|มิลลิวินาทีนับจากเริ่ม); สถานะใช้รูปแบบเดียวกับ quiz (lobby | q | end)
//    quiz: kind = n (ชื่อเล่น) | a (คำตอบ value = ข้อ|ตัวเลือก|คะแนน) | x (ครูซ่อนชื่อ value = รหัสผู้เล่น)
//    status = '' (แสดง) | pending (รอครูอนุมัติ) | hidden (ครูซ่อน) | answered (ตอบแล้ว)
//  - แคช gms_<sessionId> เก็บรายการทั้งหมดของรอบแบบย่อ + rev (เพิ่มทุกครั้งที่เปลี่ยน) ให้จอครูโพลโดยไม่อ่านชีต

const GM_ACTIONS = ['openGameSession', 'getGameSessions', 'getGameLive', 'moderateGame', 'revealGame', 'closeGameSession', 'stepGame'];
const GM_PUBLIC_ACTIONS = ['gameInfo', 'gameState', 'gameSubmit'];

const GM_HEADERS = {
  GameSessions: ['sessionId', 'courseSectionId', 'type', 'title', 'joinCode', 'status', 'configJson', 'revealed', 'createdBy', 'createdAt', 'closedAt'],
  GameEntries: ['entryId', 'sessionId', 'kind', 'clientHash', 'value', 'status', 'createdAt']
};
const GM_TYPES = ['cloud', 'poll', 'tf', 'board', 'quiz', 'match'];
const GM_TEAM_NAMES = ['ทีมแดง', 'ทีมน้ำเงิน', 'ทีมเหลือง', 'ทีมเขียว', 'ทีมม่วง', 'ทีมส้ม'];
const GM_MATCH_WRONG_WAIT_MS = 2000;
const GM_QUIZ_MAX_Q = 20;
const GM_QUIZ_MAX_PLAYERS = 150;
const GM_MAX_ENTRIES = 800;
const GM_MAX_AGE_H = 12;
const GM_CLOSED_KEEP_H = 2;
const GM_CACHE_SEC = 21600;

// ════════════════════════════════════════════════════════
// MIGRATION
// ════════════════════════════════════════════════════════
function migrateGamesSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const log = [];
  ['GameSessions', 'GameEntries'].forEach(n => {
    if (!ss.getSheetByName(n)) { getOrCreateSheet(ss, n, GM_HEADERS[n]); log.push('สร้างชีต ' + n); }
    else log.push(n + ': มีอยู่แล้ว');
  });
  Logger.log(log.join('\n'));
  return log;
}

// ════════════════════════════════════════════════════════
// DISPATCH
// ════════════════════════════════════════════════════════
function gamesApi(action, body, user) {
  body = body || {};
  if (action === 'openGameSession')   return gm_open_(body, user);
  if (action === 'getGameSessions')   return gm_list_(body, user);
  if (action === 'getGameLive')       return gm_live_(body, user);
  if (action === 'moderateGame')      return gm_moderate_(body, user);
  if (action === 'revealGame')        return gm_reveal_(body, user);
  if (action === 'closeGameSession')  return gm_close_(body, user);
  if (action === 'stepGame')          return gm_step_(body, user);
  throw new Error('Unknown games action: ' + action);
}
function gamesStudentApi(action, body) {
  body = body || {};
  if (action === 'gameInfo')   return gm_info_(body);
  if (action === 'gameState')  return gm_state_(body);
  if (action === 'gameSubmit') return gm_submit_(body);
  throw new Error('Unknown games action: ' + action);
}

// ════════════════════════════════════════════════════════
// HELPERS
// ════════════════════════════════════════════════════════
function gm_sessSheet_(ss) { return getOrCreateSheet(ss, 'GameSessions', GM_HEADERS.GameSessions); }
function gm_entSheet_(ss) { return getOrCreateSheet(ss, 'GameEntries', GM_HEADERS.GameEntries); }
function gm_lock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function gm_cache_() { return CacheService.getScriptCache(); }
function gm_nowIso_() { return new Date().toISOString(); }
function gm_hash_(s) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return d.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('').slice(0, 12);
}
// ข้อความจากผู้ใช้: ตัดอักขระควบคุม/ศูนย์ความกว้าง ย่อช่องว่าง จำกัดความยาว
function gm_text_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u2028-\u202e\u2060-\u206f\ufeff]/g, ' ').replace(/\s+/g, ' ').trim().substring(0, max || 100);
}
function gm_wordKey_(w) { return w.toLowerCase(); }
function gm_int_(v, lo, hi, dflt) { const n = Math.round(Number(v)); return isFinite(n) && n >= lo && n <= hi ? n : dflt; }

function gm_config_(type, raw) {
  const c = raw || {};
  const prompt = gm_text_(c.prompt, 140);
  if (type === 'cloud') {
    if (!prompt) throw new Error('ใส่คำถามหรือหัวข้อก่อน');
    return { prompt: prompt, perPerson: gm_int_(c.perPerson, 1, 5, 3), maxLen: gm_int_(c.maxLen, 6, 40, 24), review: !!c.review };
  }
  if (type === 'poll') {
    if (!prompt) throw new Error('ใส่คำถามก่อน');
    const opts = (Array.isArray(c.options) ? c.options : []).map(o => gm_text_(o, 60)).filter(Boolean).slice(0, 6);
    if (opts.length < 2) throw new Error('ต้องมีตัวเลือกอย่างน้อย 2 ข้อ');
    const cor = Number(c.correct);
    return { prompt: prompt, options: opts, correct: isFinite(cor) && cor >= 0 && cor < opts.length ? Math.round(cor) : -1 };
  }
  if (type === 'tf') {
    if (!prompt) throw new Error('ใส่ข้อความที่จะให้ตอบถูกหรือผิด');
    const cor = Number(c.correct);
    return { prompt: prompt, options: ['ถูก', 'ผิด'], correct: cor === 0 || cor === 1 ? cor : -1, explain: gm_text_(c.explain, 200) };
  }
  if (type === 'board') {
    return { prompt: prompt || 'มีอะไรสงสัยไหม', perPerson: gm_int_(c.perPerson, 1, 5, 3), maxLen: gm_int_(c.maxLen, 20, 200, 140), review: !!c.review };
  }
  if (type === 'quiz') {
    const qs = (Array.isArray(c.questions) ? c.questions : []).slice(0, GM_QUIZ_MAX_Q).map(function (q) {
      q = q || {};
      const raw = Array.isArray(q.options) ? q.options : [];
      const opts = [];
      let cor = -1;
      raw.slice(0, 4).forEach(function (o, i) {
        const t = gm_text_(o, 80);
        if (!t) return;
        if (Number(q.correct) === i) cor = opts.length;
        opts.push(t);
      });
      const text = gm_text_(q.q, 200);
      if (!text) throw new Error('มีข้อที่ยังไม่ได้พิมพ์คำถาม');
      if (opts.length < 2) throw new Error('ทุกข้อต้องมีตัวเลือกอย่างน้อย 2 ข้อ');
      if (cor < 0) throw new Error('ทุกข้อต้องเลือกข้อที่ถูก');
      return { q: text, options: opts, correct: cor, sec: gm_int_(q.sec, 5, 120, 20) };
    });
    if (!qs.length) throw new Error('ต้องมีอย่างน้อย 1 ข้อ');
    return { prompt: prompt || 'แบบทดสอบเร็ว', questions: qs };
  }
  if (type === 'match') {
    const pairs = (Array.isArray(c.pairs) ? c.pairs : []).slice(0, 12).map(function (x) { x = x || {}; return { a: gm_text_(x.a, 40), b: gm_text_(x.b, 40) }; }).filter(function (x) { return x.a || x.b; });
    pairs.forEach(function (x) { if (!x.a || !x.b) throw new Error('ทุกคู่ต้องมีทั้งสองฝั่ง'); });
    if (pairs.length < 3) throw new Error('ต้องมีอย่างน้อย 3 คู่');
    return { prompt: prompt || 'จับคู่คำเป็นทีม', pairs: pairs, teams: gm_int_(c.teams, 2, 6, 3), sec: gm_int_(c.sec, 30, 600, 180) };
  }
  throw new Error('ไม่รู้จักชนิดเกม');
}
function gm_pubSession_(o, secMap) {
  const sec = secMap && secMap[o.courseSectionId];
  return { sessionId: String(o.sessionId), courseSectionId: String(o.courseSectionId), sectionName: sec ? sec.sectionName : '', type: String(o.type), title: String(o.title || ''),
           joinCode: String(o.joinCode), status: gm_effStatus_(o), config: gm_parse_(o.configJson), revealed: String(o.revealed) === '1', state: (String(o.type) === 'quiz' || String(o.type) === 'match') ? gm_qstate_(o.revealed) : null,
           createdAt: String(o.createdAt || ''), closedAt: String(o.closedAt || '') };
}
function gm_parse_(s) { try { return JSON.parse(String(s || '{}')) || {}; } catch (e) { return {}; } }
function gm_effStatus_(o) {
  if (String(o.status) === 'closed') return 'closed';
  const t = Date.parse(String(o.createdAt || ''));
  return isFinite(t) && Date.now() - t > GM_MAX_AGE_H * 3600000 ? 'closed' : 'open';
}
function gm_rowObj_(h, row) { const o = {}; h.forEach((k, j) => { o[k] = row[j] === null || row[j] === undefined ? '' : row[j]; }); return o; }
function gm_findSession_(ss, sessionId) {
  const data = gm_sessSheet_(ss).getDataRange().getValues();
  const h = data[0].map(String), idx = h.indexOf('sessionId');
  for (let i = data.length - 1; i >= 1; i--) if (String(data[i][idx]) === String(sessionId)) return { row: i + 1, obj: gm_rowObj_(h, data[i]), headers: h };
  return null;
}
function gm_findByCode_(ss, code) {
  const data = gm_sessSheet_(ss).getDataRange().getValues();
  const h = data[0].map(String), ci = h.indexOf('joinCode'), cl = h.indexOf('closedAt');
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][ci]) !== String(code)) continue;
    const o = gm_rowObj_(h, data[i]);
    if (gm_effStatus_(o) === 'open') return { row: i + 1, obj: o, headers: h };
    // รอบที่เพิ่งปิด (ไม่เกิน GM_CLOSED_KEEP_H ชม.) ให้นักเรียนยังเห็นผลสุดท้าย แทนที่จะขึ้นว่าไม่พบห้อง
    const t = Date.parse(String(data[i][cl] || '')) || Date.parse(String(o.createdAt || '')) + GM_MAX_AGE_H * 3600000;
    if (isFinite(t) && Date.now() - t < GM_CLOSED_KEEP_H * 3600000) return { row: i + 1, obj: o, headers: h };
    return null;
  }
  return null;
}
// รอบของนักเรียนจากรหัสห้อง (แคช 60 วินาทีกันอ่านชีตทุกคำขอ; ครูปิด/เฉลยแล้วล้างแคช)
function gm_sessionByCode_(code) {
  const c = gm_cache_(), key = 'gmc_' + code;
  const hit = c.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const f = gm_findByCode_(ss, code);
  if (!f) return null;
  const o = f.obj;
  const out = { sessionId: String(o.sessionId), courseSectionId: String(o.courseSectionId), type: String(o.type), joinCode: String(o.joinCode), status: gm_effStatus_(o),
                config: gm_parse_(o.configJson), revealed: String(o.revealed) === '1', state: (String(o.type) === 'quiz' || String(o.type) === 'match') ? gm_qstate_(o.revealed) : null, createdAt: String(o.createdAt) };
  c.put(key, JSON.stringify(out), 60);
  return out;
}
function gm_dropCode_(code) { gm_cache_().remove('gmc_' + code); }

// สถานะแบบทดสอบเร็ว เก็บเป็นข้อความ "idx|phase|startAtMs" ในคอลัมน์ revealed
function gm_qstate_(raw) {
  const m = String(raw || '').match(/^(-?\d+)\|(lobby|q|r|end)\|(\d+)$/);
  return m ? { idx: Number(m[1]), phase: m[2], startAt: Number(m[3]) } : { idx: -1, phase: 'lobby', startAt: 0 };
}
function gm_qstr_(st) { return st.idx + '|' + st.phase + '|' + st.startAt; }

// ── รายการของรอบ (แคช + ชีต) ──
// เก็บแบบย่อ: { i: entryId, k: kind, h: clientHash, v: value, s: status }
function gm_loadEntries_(ss, sessionId) {
  const key = 'gms_' + sessionId, c = gm_cache_(), hit = c.get(key);
  if (hit) { try { const o = JSON.parse(hit); if (o && Array.isArray(o.rows)) { if (!o.qz) o.qz = { p: {} }; if (!o.mt) o.mt = { t: {}, m: {}, w: {} }; return o; } } catch (e) {} }
  const data = gm_entSheet_(ss).getDataRange().getValues();
  const h = data[0].map(String), col = k => h.indexOf(k);
  const rows = [], mineVote = {}, qz = { p: {} }, mt = { t: {}, m: {}, w: {} };
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][col('sessionId')]) !== String(sessionId)) continue;
    const kind = String(data[i][col('kind')]);
    if (kind === 't' || kind === 'm') { gm_mtApply_(mt, kind, String(data[i][col('clientHash')]), String(data[i][col('value')])); continue; }
    if (kind === 'n' || kind === 'a' || kind === 'x') { gm_qzApply_(qz, kind, String(data[i][col('clientHash')]), String(data[i][col('value')])); continue; }
    const r = { i: String(data[i][col('entryId')]), k: String(data[i][col('kind')]), h: String(data[i][col('clientHash')]), v: String(data[i][col('value')]), s: String(data[i][col('status')]) };
    if (r.k === 'v') { if (mineVote[r.h] !== undefined) rows[mineVote[r.h]] = r; else { mineVote[r.h] = rows.length; rows.push(r); } }   // โหวตซ้ำ: ใช้ล่าสุด
    else rows.push(r);
  }
  return { rev: Math.floor(Date.now() / 1000), rows: rows, qz: qz, mt: mt };
}
// ผู้เล่นแบบทดสอบ: p[hash] = { n: ชื่อเล่น, a: { ข้อ: [ตัวเลือก, คะแนน] }, x: 1 ถ้าครูซ่อนชื่อ }
function gm_qzApply_(qz, kind, h, v) {
  if (kind === 'x') { if (qz.p[v]) qz.p[v].x = 1; return; }
  const p = qz.p[h] || (qz.p[h] = { n: '', a: {}, x: 0 });
  if (kind === 'n') p.n = v;
  else { const m = v.split('|'); if (!p.a[m[0]]) p.a[m[0]] = [Number(m[1]), Number(m[2])]; }
}
function gm_saveEntries_(sessionId, st) {
  st.rev = (st.rev || 0) + 1;
  try { gm_cache_().put('gms_' + sessionId, JSON.stringify(st), GM_CACHE_SEC); } catch (e) { gm_cache_().remove('gms_' + sessionId); }
}
function gm_appendEntry_(ss, sessionId, r) {
  gm_entSheet_(ss).appendRow([r.i, sessionId, r.k, r.h, ws_cell_(r.v), r.s, gm_nowIso_()]);
}
function gm_visible_(r) { return r.s === '' || r.s === 'answered'; }

// ── สรุปผลตามชนิดเกม ──
function gm_aggregate_(type, cfg, rows, forTeacher) {
  const people = {};
  rows.forEach(r => { people[r.h] = true; });
  const out = { participants: Object.keys(people).length, total: rows.length };
  if (type === 'cloud') {
    const map = {};
    let pending = 0;
    rows.forEach(r => {
      if (r.k !== 'w') return;
      const key = gm_wordKey_(r.v);
      const m = map[key] || (map[key] = { word: r.v, key: key, n: 0, np: 0, hidden: false });
      if (r.s === 'pending') { m.np++; pending++; }
      else if (r.s === 'hidden') m.hidden = true;
      else m.n++;
    });
    const list = Object.keys(map).map(k => map[k]);
    out.words = list.filter(m => m.n > 0 && !m.hidden).sort((a, b) => b.n - a.n || (a.word < b.word ? -1 : 1)).slice(0, 80).map(m => ({ word: m.word, key: m.key, n: m.n }));
    if (forTeacher) {
      out.pending = list.filter(m => m.np > 0).map(m => ({ word: m.word, key: m.key, n: m.np })).slice(0, 60);
      out.hiddenWords = list.filter(m => m.hidden).map(m => ({ word: m.word, key: m.key })).slice(0, 40);
    }
    out.pendingCount = pending;
  } else if (type === 'poll' || type === 'tf') {
    const counts = cfg.options.map(() => 0);
    rows.forEach(r => { if (r.k === 'v') { const n = Number(r.v); if (n >= 0 && n < counts.length) counts[n]++; } });
    out.counts = counts; out.votes = counts.reduce((a, b) => a + b, 0);
  } else if (type === 'board') {
    const up = {};
    rows.forEach(r => { if (r.k === 'u') up[r.v] = (up[r.v] || 0) + 1; });
    const qs = rows.filter(r => r.k === 'q' && (gm_visible_(r) || (forTeacher && (r.s === 'pending' || r.s === 'hidden'))))
      .map(r => ({ id: r.i, text: r.v, votes: up[r.i] || 0, status: r.s }));
    qs.sort((a, b) => (a.status === 'answered') - (b.status === 'answered') || b.votes - a.votes);
    out.questions = qs.slice(0, 150);
    out.pendingCount = rows.filter(r => r.k === 'q' && r.s === 'pending').length;
  }
  return out;
}

// ════════════════════════════════════════════════════════
// ครู
// ════════════════════════════════════════════════════════
function gm_sectionMap_(ss, user) { return ex_sectionsFor_(ss, user).secMap; }
function gm_loadForTeacher_(ss, sessionId, user) {
  const f = gm_findSession_(ss, sessionId);
  if (!f) throw new Error('ไม่พบรอบเกม');
  const secMap = gm_sectionMap_(ss, user);
  if (!secMap[f.obj.courseSectionId]) throw new Error('ไม่มีสิทธิ์ดูรอบเกมนี้');
  return { f: f, secMap: secMap };
}

function gm_open_(body, user) {
  const type = String(body.type || '');
  if (GM_TYPES.indexOf(type) < 0) throw new Error('ไม่รู้จักชนิดเกม');
  if (!body.courseSectionId) throw new Error('ต้องเลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const secMap = gm_sectionMap_(ss, user);
  if (!secMap[body.courseSectionId]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  const cfg = gm_config_(type, body.config);
  return gm_lock_(function () {
    const sheet = gm_sessSheet_(ss);
    const data = sheet.getDataRange().getValues();
    const h = data[0].map(String), col = k => h.indexOf(k);
    const used = {};
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][col('status')]) === 'closed') continue;
      const o = gm_rowObj_(h, data[i]);
      if (gm_effStatus_(o) === 'open') used[String(o.joinCode)] = true;
    }
    let code = '';
    for (let t = 0; t < 60; t++) {
      code = ('000000' + Math.floor(Math.random() * 1000000)).slice(-6);
      if (!used[code] && code.charAt(0) !== '0') break;
      code = '';
    }
    if (!code) throw new Error('สร้างรหัสห้องไม่สำเร็จ ลองใหม่อีกครั้ง');
    const obj = { sessionId: ws_id_('gms_', 12), courseSectionId: String(body.courseSectionId), type: type, title: gm_text_(body.title || cfg.prompt, 80), joinCode: code,
                  status: 'open', configJson: JSON.stringify(cfg), revealed: '', createdBy: user.memberId, createdAt: gm_nowIso_(), closedAt: '' };
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, h.length).setValues([h.map(k => obj[k] === undefined ? '' : (k === 'title' ? ws_cell_(obj[k]) : obj[k]))]);
    return { ok: true, session: gm_pubSession_(obj, secMap), serverNow: gm_nowIso_() };
  });
}

function gm_list_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const secMap = gm_sectionMap_(ss, user);
  const sid = String(body.courseSectionId || '');
  if (sid && !secMap[sid]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  const rows = sheetToObjects(gm_sessSheet_(ss)).filter(o => (sid ? o.courseSectionId === sid : !!secMap[o.courseSectionId]));
  rows.sort((a, b) => (a.createdAt < b.createdAt ? 1 : -1));
  return { ok: true, sessions: rows.slice(0, 20).map(o => gm_pubSession_(o, secMap)), serverNow: gm_nowIso_() };
}

function gm_live_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gm_loadForTeacher_(ss, body.sessionId, user);
  const sess = gm_pubSession_(L.f.obj, L.secMap);
  const st = gm_loadEntries_(ss, sess.sessionId);
  if (sess.type !== 'match' && body.rev !== undefined && Number(body.rev) === st.rev && String(body.status || '') === sess.status && !!body.revealed === sess.revealed) {
    return { ok: true, unchanged: true, rev: st.rev, serverNow: gm_nowIso_() };
  }
  const data = sess.type === 'match' ? gm_matchView_(sess, st.mt) : sess.type === 'quiz' ? gm_quizView_(sess.config, sess.state, st.qz, true) : gm_aggregate_(sess.type, sess.config, st.rows, true);
  return { ok: true, session: sess, rev: st.rev, data: data, serverNow: gm_nowIso_() };
}

// op: approve | hide | unhide | answered | unanswered  ; target: { word } (cloud) หรือ { id } (board)
function gm_moderate_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gm_loadForTeacher_(ss, body.sessionId, user);
  const op = String(body.op || '');
  const next = { approve: '', unhide: '', hide: 'hidden', answered: 'answered', unanswered: '' }[op];
  if (next === undefined) throw new Error('คำสั่งไม่ถูกต้อง');
  const type = String(L.f.obj.type);
  const sessionId = String(L.f.obj.sessionId);
  if (type === 'quiz') {
    if (op !== 'hide') throw new Error('คำสั่งไม่ถูกต้อง');
    const pid = String(body.id || '');
    return gm_lock_(function () {
      const st = gm_loadEntries_(ss, sessionId);
      if (!st.qz.p[pid]) throw new Error('ไม่พบผู้เล่น');
      gm_qzApply_(st.qz, 'x', '', pid);
      gm_appendEntry_(ss, sessionId, { i: ws_id_('gme_', 12), k: 'x', h: 'teacher', v: pid, s: '' });
      gm_saveEntries_(sessionId, st);
      return { ok: true, changed: 1, rev: st.rev };
    });
  }
  if (type !== 'cloud' && type !== 'board') throw new Error('เกมนี้ไม่มีการจัดการรายการ');
  const wordKey = body.word !== undefined ? gm_wordKey_(gm_text_(body.word, 60)) : null, id = body.id !== undefined ? String(body.id) : null;
  if (wordKey === null && id === null) throw new Error('ไม่ระบุรายการ');
  return gm_lock_(function () {
    const st = gm_loadEntries_(ss, sessionId);
    const hit = {};
    let n = 0;
    st.rows.forEach(r => {
      const match = wordKey !== null ? (r.k === 'w' && gm_wordKey_(r.v) === wordKey) : (r.k === 'q' && r.i === id);
      if (!match) return;
      if (op === 'approve' && r.s !== 'pending') return;
      if (op === 'unhide' && r.s !== 'hidden') return;
      r.s = next; hit[r.i] = true; n++;
    });
    if (n) {
      const sh = gm_entSheet_(ss), data = sh.getDataRange().getValues(), h = data[0].map(String), ii = h.indexOf('entryId'), si = h.indexOf('status');
      for (let i = 1; i < data.length; i++) if (hit[String(data[i][ii])]) sh.getRange(i + 1, si + 1).setValue(next);
      gm_saveEntries_(sessionId, st);
    }
    return { ok: true, changed: n, rev: st.rev };
  });
}

// เฉลย (poll ที่ตั้งข้อถูก / tf) — นักเรียนเห็นข้อถูกและผลรวม
function gm_reveal_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gm_loadForTeacher_(ss, body.sessionId, user);
  const o = L.f.obj;
  if (o.type !== 'poll' && o.type !== 'tf') throw new Error('เกมนี้ไม่มีการเฉลย');
  const cfg = gm_parse_(o.configJson);
  if (!(cfg.correct >= 0)) throw new Error('ยังไม่ได้ตั้งข้อที่ถูก');
  const val = body.reveal === false ? '' : '1';
  gm_lock_(function () {
    const sh = gm_sessSheet_(ss), ci = L.f.headers.indexOf('revealed');
    sh.getRange(L.f.row, ci + 1).setValue(val);
  });
  gm_dropCode_(String(o.joinCode));
  return { ok: true, revealed: val === '1' };
}

function gm_close_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gm_loadForTeacher_(ss, body.sessionId, user);
  const o = L.f.obj;
  if (String(o.status) !== 'closed') {
    gm_lock_(function () {
      const sh = gm_sessSheet_(ss), h = L.f.headers;
      sh.getRange(L.f.row, h.indexOf('status') + 1).setValue('closed');
      sh.getRange(L.f.row, h.indexOf('closedAt') + 1).setValue(gm_nowIso_());
    });
    gm_dropCode_(String(o.joinCode));
  }
  return { ok: true };
}

// ════════════════════════════════════════════════════════
// นักเรียน (ไม่ต้องล็อกอิน)
// ════════════════════════════════════════════════════════
function gm_code_(v) { return String(v || '').replace(/\D/g, '').slice(0, 6); }
function gm_client_(v) {
  const s = String(v || '');
  if (!/^[A-Za-z0-9_-]{12,64}$/.test(s)) throw new Error('เครื่องนี้ยังไม่พร้อม รีเฟรชหน้าแล้วลองใหม่');
  return gm_hash_(s);
}
function gm_stuSession_(code) {
  code = gm_code_(code);
  if (code.length !== 6) throw new Error('รหัสห้องต้องมี 6 หลัก');
  const s = gm_sessionByCode_(code);
  if (!s) throw new Error('ไม่พบห้องนี้ หรือครูปิดแล้ว');
  return s;
}
// ข้อมูลของรอบที่ส่งให้นักเรียน — ไม่มีเฉลยจนกว่าจะเฉลย
function gm_stuPub_(s) {
  const c = s.config, cfg = { prompt: c.prompt };
  if (s.type === 'cloud' || s.type === 'board') { cfg.perPerson = c.perPerson; cfg.maxLen = c.maxLen; cfg.review = !!c.review; }
  if (s.type === 'poll' || s.type === 'tf') { cfg.options = c.options; }
  if (s.type === 'quiz') { cfg.total = c.questions.length; }
  if (s.type === 'match') { cfg.n = c.pairs.length; cfg.teams = c.teams; cfg.sec = c.sec; }
  const out = { type: s.type, status: s.status, config: cfg, revealed: !!s.revealed };
  if ((s.type === 'poll' || s.type === 'tf') && s.revealed) { out.correct = c.correct; if (c.explain) out.explain = c.explain; }
  return out;
}
function gm_info_(body) {
  const s = gm_stuSession_(body.code);
  return { ok: true, game: gm_stuPub_(s), serverNow: gm_nowIso_() };
}
function gm_state_(body) {
  const s = gm_stuSession_(body.code);
  const me = gm_client_(body.clientId);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const st = gm_loadEntries_(ss, s.sessionId);
  if (s.type !== 'match' && body.rev !== undefined && Number(body.rev) === st.rev && String(body.status || '') === s.status && !!body.revealed === !!s.revealed) {
    return { ok: true, unchanged: true, rev: st.rev, serverNow: gm_nowIso_() };
  }
  const out = { ok: true, game: gm_stuPub_(s), rev: st.rev, serverNow: gm_nowIso_(), mine: {} };
  if (s.type === 'quiz') {
    out.quiz = gm_quizStu_(s, st.qz, me);
    return out;
  }
  if (s.type === 'match') {
    out.match = gm_matchStu_(s, st.mt, me);
    return out;
  }
  if (s.type === 'cloud') {
    out.mine.words = st.rows.filter(r => r.k === 'w' && r.h === me && r.s !== 'hidden').map(r => ({ word: r.v, pending: r.s === 'pending' }));
  } else if (s.type === 'poll' || s.type === 'tf') {
    const v = st.rows.filter(r => r.k === 'v' && r.h === me)[0];
    out.mine.vote = v ? Number(v.v) : -1;
    if (s.revealed || s.status === 'closed') out.counts = gm_aggregate_(s.type, s.config, st.rows, false).counts;
  } else if (s.type === 'board') {
    const agg = gm_aggregate_('board', s.config, st.rows, false);
    const upd = {};
    st.rows.forEach(r => { if (r.k === 'u' && r.h === me) upd[r.v] = true; });
    out.questions = agg.questions.map(q => ({ id: q.id, text: q.text, votes: q.votes, answered: q.status === 'answered', up: !!upd[q.id] }));
    out.mine.asked = st.rows.filter(r => r.k === 'q' && r.h === me).map(r => ({ id: r.i, text: r.v, pending: r.s === 'pending', hidden: r.s === 'hidden' }));
  }
  return out;
}

function gm_submit_(body) {
  const s = gm_stuSession_(body.code);
  if (s.status !== 'open') throw new Error('ครูปิดรอบนี้แล้ว');
  const me = gm_client_(body.clientId);
  const op = String(body.op || '');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return gm_lock_(function () {
    const st = gm_loadEntries_(ss, s.sessionId);
    if (st.rows.length >= GM_MAX_ENTRIES) throw new Error('รอบนี้รับครบจำนวนแล้ว');
    const c = s.config;
    const add = (kind, value, status) => {
      const r = { i: ws_id_('gme_', 12), k: kind, h: me, v: value, s: status || '' };
      st.rows.push(r); gm_appendEntry_(ss, s.sessionId, r); return r;
    };
    if (s.type === 'quiz') return gm_quizSubmit_(ss, s, st, me, op, body);
    if (s.type === 'match') return gm_matchSubmit_(ss, s, st, me, op, body);
    if (op === 'word' && s.type === 'cloud') {
      const w = gm_text_(body.word, c.maxLen);
      if (!w) throw new Error('พิมพ์คำก่อนส่ง');
      const mine = st.rows.filter(r => r.k === 'w' && r.h === me);
      if (mine.length >= c.perPerson) throw new Error('ส่งได้คนละ ' + c.perPerson + ' คำ');
      if (mine.some(r => gm_wordKey_(r.v) === gm_wordKey_(w))) throw new Error('คุณส่งคำนี้ไปแล้ว');
      // คำที่ครูซ่อนไว้ ไม่ขึ้นจอ (เก็บเป็น hidden ทันที)
      const hiddenBefore = st.rows.some(r => r.k === 'w' && r.s === 'hidden' && gm_wordKey_(r.v) === gm_wordKey_(w));
      add('w', w, hiddenBefore ? 'hidden' : (c.review ? 'pending' : ''));
    } else if (op === 'vote' && (s.type === 'poll' || s.type === 'tf')) {
      const n = Math.round(Number(body.option));
      if (!(n >= 0 && n < c.options.length)) throw new Error('ตัวเลือกไม่ถูกต้อง');
      const ix = st.rows.findIndex(r => r.k === 'v' && r.h === me);
      if (ix >= 0) {
        if (String(st.rows[ix].v) === String(n)) return { ok: true, same: true };
        st.rows[ix].v = String(n);
        gm_appendEntry_(ss, s.sessionId, st.rows[ix]);    // เก็บประวัติเป็นแถวใหม่ ; ตอนโหลดจากชีตใช้แถวล่าสุด
      } else add('v', String(n));
    } else if (op === 'ask' && s.type === 'board') {
      const q = gm_text_(body.text, c.maxLen);
      if (q.length < 3) throw new Error('พิมพ์คำถามให้ยาวขึ้นอีกนิด');
      if (st.rows.filter(r => r.k === 'q' && r.h === me).length >= c.perPerson) throw new Error('ถามได้คนละ ' + c.perPerson + ' ข้อ');
      add('q', q, c.review ? 'pending' : '');
    } else if (op === 'upvote' && s.type === 'board') {
      const id = String(body.id || '');
      const q = st.rows.filter(r => r.k === 'q' && r.i === id && gm_visible_(r))[0];
      if (!q) throw new Error('ไม่พบคำถามนี้');
      if (q.h === me) throw new Error('กดเห็นด้วยกับคำถามของตัวเองไม่ได้');
      if (st.rows.some(r => r.k === 'u' && r.h === me && r.v === id)) throw new Error('กดไปแล้ว');
      add('u', id);
    } else throw new Error('คำสั่งไม่ถูกต้อง');
    gm_saveEntries_(s.sessionId, st);
    return { ok: true, rev: st.rev };
  });
}


// ════════════════════════════════════════════════════════
// แบบทดสอบเร็ว (quiz)
// ════════════════════════════════════════════════════════
function gm_qzScore_(p) { let t = 0; Object.keys(p.a).forEach(k => { t += p.a[k][1] || 0; }); return t; }
// อันดับของทุกคน เรียงคะแนนมากไปน้อย (เสมอกัน: ตอบถูกมากกว่าก่อน แล้วตามชื่อ)
function gm_qzRank_(qz) {
  const arr = Object.keys(qz.p).filter(h => qz.p[h].n).map(h => {
    const p = qz.p[h];
    let right = 0; Object.keys(p.a).forEach(k => { if (p.a[k][1] > 0) right++; });
    return { pid: h, nick: p.x ? 'ชื่อถูกซ่อน' : p.n, hidden: !!p.x, score: gm_qzScore_(p), right: right };
  });
  arr.sort((a, b) => b.score - a.score || b.right - a.right || (a.nick < b.nick ? -1 : 1));
  arr.forEach((r, i) => { r.rank = i > 0 && arr[i - 1].score === r.score && arr[i - 1].right === r.right ? arr[i - 1].rank : i + 1; });
  return arr;
}
function gm_qzCounts_(cfg, qz, idx) {
  const q = cfg.questions[idx]; if (!q) return { counts: [], answered: 0 };
  const counts = q.options.map(() => 0); let n = 0;
  Object.keys(qz.p).forEach(h => { const a = qz.p[h].a[idx]; if (a && a[0] >= 0 && a[0] < counts.length) { counts[a[0]]++; n++; } });
  return { counts: counts, answered: n };
}
// มุมมองของครู (เห็นเฉลยข้อปัจจุบันได้เสมอ)
function gm_quizView_(cfg, state, qz, forTeacher) {
  const rank = gm_qzRank_(qz), out = { phase: state.phase, idx: state.idx, startAt: state.startAt, total: cfg.questions.length, joined: rank.length, participants: rank.length };
  const q = cfg.questions[state.idx];
  if (q) {
    out.question = { q: q.q, options: q.options, correct: q.correct, sec: q.sec };
    const c = gm_qzCounts_(cfg, qz, state.idx); out.counts = c.counts; out.answered = c.answered;
  }
  out.board = rank.slice(0, 10).map(r => ({ pid: r.pid, nick: r.nick, score: r.score, rank: r.rank, hidden: r.hidden }));
  out.names = state.phase === 'lobby' ? rank.slice(0, 60).map(r => ({ pid: r.pid, nick: r.nick, hidden: r.hidden })) : [];
  return out;
}
// มุมมองของนักเรียน — ไม่มีเฉลยจนกว่าครูกดเฉลยข้อนั้น
function gm_quizStu_(s, qz, me) {
  const cfg = s.config, state = s.state || gm_qstate_(''), rank = gm_qzRank_(qz);
  const mine = qz.p[me], meRank = rank.filter(r => r.pid === me)[0];
  const out = { phase: state.phase, idx: state.idx, startAt: state.startAt, total: cfg.questions.length, nick: mine ? mine.n : '', score: mine ? gm_qzScore_(mine) : 0, rank: meRank ? meRank.rank : 0, players: rank.length };
  const q = cfg.questions[state.idx];
  if (q && (state.phase === 'q' || state.phase === 'r')) {
    out.question = { q: q.q, options: q.options, sec: q.sec };
    const a = mine && mine.a[state.idx];
    out.answered = a ? a[0] : -1;
    if (state.phase === 'r') { out.correct = q.correct; out.counts = gm_qzCounts_(cfg, qz, state.idx).counts; out.pts = a ? a[1] : 0; }
  }
  if (state.phase === 'end') out.board = rank.slice(0, 10).map(r => ({ nick: r.nick, score: r.score, rank: r.rank, me: r.pid === me }));
  return out;
}
function gm_quizSubmit_(ss, s, st, me, op, body) {
  const qz = st.qz, state = s.state || gm_qstate_(''), cfg = s.config;
  const add = (kind, value) => gm_appendEntry_(ss, s.sessionId, { i: ws_id_('gme_', 12), k: kind, h: me, v: value, s: '' });
  if (op === 'nick') {
    const nick = gm_text_(body.nick, 16);
    if (!nick) throw new Error('พิมพ์ชื่อเล่นก่อน');
    if (!qz.p[me] && Object.keys(qz.p).length >= GM_QUIZ_MAX_PLAYERS) throw new Error('ห้องนี้เต็มแล้ว');
    if (qz.p[me] && qz.p[me].n === nick) return { ok: true, same: true };
    if (state.phase !== 'lobby' && !qz.p[me]) { /* เข้าห้องทีหลังได้ แต่เริ่มนับคะแนนจากข้อที่เหลือ */ }
    gm_qzApply_(qz, 'n', me, nick); add('n', nick);
  } else if (op === 'answer') {
    if (state.phase !== 'q') throw new Error('ยังไม่เปิดให้ตอบ หรือหมดเวลาแล้ว');
    const qi = state.idx, q = cfg.questions[qi];
    if (Math.round(Number(body.q)) !== qi || !q) throw new Error('ข้อนี้ปิดไปแล้ว');
    const p = qz.p[me];
    if (!p || !p.n) throw new Error('ใส่ชื่อเล่นก่อน');
    if (p.a[qi]) throw new Error('ตอบข้อนี้ไปแล้ว');
    const el = Date.now() - state.startAt;
    if (el > q.sec * 1000 + 2000) throw new Error('หมดเวลาแล้ว');
    const opt = Math.round(Number(body.option));
    if (!(opt >= 0 && opt < q.options.length)) throw new Error('ตัวเลือกไม่ถูกต้อง');
    const pts = opt === q.correct ? 1000 - Math.floor(500 * Math.min(1, Math.max(0, el) / (q.sec * 1000))) : 0;
    p.a[qi] = [opt, pts]; add('a', qi + '|' + opt + '|' + pts);
  } else throw new Error('คำสั่งไม่ถูกต้อง');
  gm_saveEntries_(s.sessionId, st);
  return { ok: true, rev: st.rev };
}

// ครูควบคุมจังหวะ: start (จากห้องรอ → ข้อ 1) | reveal (เฉลยข้อนี้) | next (ข้อถัดไป หรือจบถ้าหมดข้อ) | end (จบเกมเลย)
function gm_step_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const L = gm_loadForTeacher_(ss, body.sessionId, user);
  const o = L.f.obj;
  const isMatch = String(o.type) === 'match';
  if (String(o.type) !== 'quiz' && !isMatch) throw new Error('เกมนี้ไม่มีการเดินทีละข้อ');
  if (gm_effStatus_(o) !== 'open') throw new Error('รอบนี้ปิดแล้ว');
  const cfg = gm_parse_(o.configJson), step = String(body.step || '');
  return gm_lock_(function () {
    const sheet = gm_sessSheet_(ss), cur = gm_findSession_(ss, o.sessionId);
    const state = gm_qstate_(cur.obj.revealed), now = Date.now(), n = isMatch ? 1 : cfg.questions.length;
    let next = null;
    if (isMatch) {
      if (step === 'start' && state.phase === 'lobby') next = { idx: 0, phase: 'q', startAt: now };
      else if (step === 'end' && state.phase !== 'end') next = { idx: 0, phase: 'end', startAt: state.startAt };
      if (!next) throw new Error('ทำขั้นนี้ตอนนี้ไม่ได้');
      sheet.getRange(cur.row, cur.headers.indexOf('revealed') + 1).setValue(gm_qstr_(next));
      const st0 = gm_loadEntries_(ss, o.sessionId); gm_saveEntries_(o.sessionId, st0);
      gm_dropCode_(String(o.joinCode));
      return { ok: true, state: next, serverNow: gm_nowIso_() };
    }
    if (step === 'start' && state.phase === 'lobby') next = { idx: 0, phase: 'q', startAt: now };
    else if (step === 'reveal' && state.phase === 'q') next = { idx: state.idx, phase: 'r', startAt: state.startAt };
    else if (step === 'next' && state.phase === 'r') next = state.idx + 1 >= n ? { idx: state.idx, phase: 'end', startAt: 0 } : { idx: state.idx + 1, phase: 'q', startAt: now };
    else if (step === 'end' && state.phase !== 'end') next = { idx: Math.max(0, state.idx), phase: 'end', startAt: 0 };
    if (!next) throw new Error('ทำขั้นนี้ตอนนี้ไม่ได้');
    sheet.getRange(cur.row, cur.headers.indexOf('revealed') + 1).setValue(gm_qstr_(next));
    const st = gm_loadEntries_(ss, o.sessionId); gm_saveEntries_(o.sessionId, st);
    gm_dropCode_(String(o.joinCode));
    return { ok: true, state: next, serverNow: gm_nowIso_() };
  });
}


// ════════════════════════════════════════════════════════
// จับคู่คำเป็นทีม (match)
// ════════════════════════════════════════════════════════
// mt = { t: {hash: ทีม}, m: { ทีม: { ข้อ: มิลลิวินาที } }, w: {hash: เวลาที่ตอบผิดล่าสุด} }
function gm_mtApply_(mt, kind, h, v) {
  if (kind === 't') { mt.t[h] = Number(v); return; }
  const x = v.split('|'), a = x[0], tm = x[1];
  if (!mt.m[tm]) mt.m[tm] = {};
  if (mt.m[tm][a] === undefined) mt.m[tm][a] = Number(x[2]);
}
// ลำดับฝั่งขวาสลับแบบคงที่ตามรหัสรอบ (ไม่ต้องเก็บ) ตำแหน่ง p แสดง pairs[perm[p]].b
function gm_perm_(sid, n) {
  let h = 2166136261;
  const t = String(sid);
  for (let i = 0; i < t.length; i++) h = Math.imul(h ^ t.charCodeAt(i), 16777619) >>> 0;
  const a = []; for (let i = 0; i < n; i++) a.push(i);
  for (let i = n - 1; i > 0; i--) { h = (Math.imul(h, 1664525) + 1013904223) >>> 0; const j = h % (i + 1); const x = a[i]; a[i] = a[j]; a[j] = x; }
  if (a.every(function (v, i) { return v === i; })) a.push(a.shift());
  return a;
}
function gm_mTeamRank_(cfg, mt) {
  const arr = [];
  for (let i = 0; i < cfg.teams; i++) {
    const m = mt.m[i] || {}, ks = Object.keys(m);
    let last = 0; ks.forEach(function (k) { if (m[k] > last) last = m[k]; });
    let players = 0; Object.keys(mt.t).forEach(function (h) { if (mt.t[h] === i) players++; });
    arr.push({ i: i, name: GM_TEAM_NAMES[i], count: ks.length, last: last, players: players });
  }
  const order = arr.slice().sort(function (a, b) { return b.count - a.count || (a.count ? a.last - b.last : 0) || a.i - b.i; });
  order.forEach(function (r, k) { r.rank = k > 0 && order[k - 1].count === r.count && order[k - 1].last === r.last ? order[k - 1].rank : k + 1; });
  return { teams: arr, order: order };
}
// เกมจบเมื่อ ครูกดจบ / หมดเวลา / มีทีมจับคู่ครบแล้ว
function gm_mPhase_(cfg, state, mt) {
  if (state.phase !== 'q') return state.phase;
  if (Date.now() > state.startAt + cfg.sec * 1000 + 1500) return 'end';
  for (let i = 0; i < cfg.teams; i++) if (mt.m[i] && Object.keys(mt.m[i]).length >= cfg.pairs.length) return 'end';
  return 'q';
}
function gm_matchView_(sess, mt) {
  const cfg = sess.config, state = sess.state, ph = gm_mPhase_(cfg, state, mt), rk = gm_mTeamRank_(cfg, mt);
  const out = { phase: ph, startAt: state.startAt, sec: cfg.sec, n: cfg.pairs.length, joined: Object.keys(mt.t).length, participants: Object.keys(mt.t).length, teams: rk.teams, order: rk.order };
  if (ph === 'end') out.pairs = cfg.pairs;
  return out;
}
function gm_matchStu_(s, mt, me) {
  const cfg = s.config, state = s.state || gm_qstate_(''), ph = gm_mPhase_(cfg, state, mt), rk = gm_mTeamRank_(cfg, mt);
  const team = mt.t[me] === undefined ? -1 : mt.t[me];
  const out = { phase: ph, startAt: state.startAt, sec: cfg.sec, n: cfg.pairs.length, team: team, teams: rk.teams.map(function (t) { return { i: t.i, name: t.name, count: t.count, players: t.players }; }) };
  if (ph === 'q' || ph === 'end') {
    const perm = gm_perm_(s.sessionId, cfg.pairs.length), solved = team >= 0 && mt.m[team] ? mt.m[team] : {};
    out.left = cfg.pairs.map(function (x) { return x.a; });
    out.right = perm.map(function (a) { return cfg.pairs[a].b; });
    out.doneLeft = Object.keys(solved).map(Number);
    out.doneRight = []; perm.forEach(function (a, p) { if (solved[a] !== undefined) out.doneRight.push(p); });
  }
  if (ph === 'end') { out.order = rk.order.map(function (t) { return { i: t.i, name: t.name, count: t.count, rank: t.rank }; }); }
  return out;
}
function gm_matchSubmit_(ss, s, st, me, op, body) {
  const mt = st.mt, state = s.state || gm_qstate_(''), cfg = s.config;
  const add = function (kind, value) { gm_appendEntry_(ss, s.sessionId, { i: ws_id_('gme_', 12), k: kind, h: me, v: value, s: '' }); };
  if (op === 'team') {
    const tm = Math.round(Number(body.team));
    if (!(tm >= 0 && tm < cfg.teams)) throw new Error('เลือกทีมไม่ถูกต้อง');
    if (mt.t[me] !== undefined && gm_mPhase_(cfg, state, mt) !== 'lobby') throw new Error('เริ่มเล่นแล้ว เปลี่ยนทีมไม่ได้');
    if (gm_mPhase_(cfg, state, mt) === 'end') throw new Error('เกมจบแล้ว');
    if (Object.keys(mt.t).length >= GM_QUIZ_MAX_PLAYERS && mt.t[me] === undefined) throw new Error('ห้องนี้เต็มแล้ว');
    if (mt.t[me] === tm) return { ok: true, same: true };
    mt.t[me] = tm; add('t', String(tm));
    gm_saveEntries_(s.sessionId, st);
    return { ok: true, rev: st.rev };
  }
  if (op === 'pair') {
    if (gm_mPhase_(cfg, state, mt) !== 'q') throw new Error('ยังไม่เปิดให้เล่น หรือจบเกมแล้ว');
    const tm = mt.t[me];
    if (tm === undefined) throw new Error('เลือกทีมก่อน');
    const a = Math.round(Number(body.a)), p = Math.round(Number(body.p)), n = cfg.pairs.length;
    if (!(a >= 0 && a < n && p >= 0 && p < n)) throw new Error('ตัวเลือกไม่ถูกต้อง');
    if (mt.m[tm] && mt.m[tm][a] !== undefined) return { ok: true, correct: true, already: true, rev: st.rev };
    const now = Date.now();
    if (mt.w[me] && now - mt.w[me] < GM_MATCH_WRONG_WAIT_MS) throw new Error('ตอบผิดไป รอสักครู่แล้วลองใหม่');
    const perm = gm_perm_(s.sessionId, n);
    if (perm[p] !== a) {
      mt.w[me] = now; gm_saveEntries_(s.sessionId, st);
      return { ok: true, correct: false };
    }
    const ms = Math.max(0, now - state.startAt);
    gm_mtApply_(mt, 'm', me, a + '|' + tm + '|' + ms); add('m', a + '|' + tm + '|' + ms);
    gm_saveEntries_(s.sessionId, st);
    return { ok: true, correct: true, rev: st.rev };
  }
  throw new Error('คำสั่งไม่ถูกต้อง');
}
