// ═══════════════════════════════════════════════════════════
// Draw.gs — เกมวาดภาพทายคำ (นักเรียนวาดบนมือถือ ลายเส้นขึ้นจอครู)
// โหมด: solo (ผลัดกันวาด ทั้งห้องทาย) / team (แต่ละทีมวาด ทีมอื่นแข่งทาย)
// ทาย: พิมพ์บนมือถือ (ระบบตรวจ) หรือทายออกเสียงแล้วครูกดให้คะแนน
//
// ติดตั้ง: วางเป็นไฟล์ Draw ใน Apps Script → รัน migrateDrawSchema() ครั้งเดียว
// เพิ่ม 2 บรรทัดใน Code.gs (ตรวจ typeof ก่อน):
//   routePublic_ : if (typeof DW_PUBLIC_ACTIONS !== 'undefined' && DW_PUBLIC_ACTIONS.indexOf(action) >= 0) return drawStudentApi(action, body);
//   routeModules_: if (typeof DW_ACTIONS !== 'undefined' && DW_ACTIONS.indexOf(action) >= 0) return drawApi(action, body, user);
// พึ่งพา: Exams.gs (ex_sectionsFor_), Worksheets.gs (ws_id_, ws_cell_), getOrCreateSheet, sheetToObjects
//
// หลักการ: สถานะเกมทั้งหมด (ผู้เล่น คะแนน ตา) เก็บเป็น JSON ใน DrawSessions.stateJson + แคช แก้ไขใต้ล็อกเท่านั้น
// ลายเส้นเก็บในแคชอย่างเดียว (ชั่วคราว) เป็นชิ้น ๆ ตามลำดับ คนวาดเขียนคนเดียว ไม่ต้องล็อก
// ═══════════════════════════════════════════════════════════

const DW_ACTIONS = ['openDrawSession', 'getOpenDraw', 'getDrawLive', 'stepDraw', 'closeDrawSession'];
const DW_PUBLIC_ACTIONS = ['drawInfo', 'drawJoin', 'drawState', 'drawStrokes', 'drawGuess'];
const DW_HEADERS = {
  DrawSessions: ['sessionId', 'courseSectionId', 'code', 'status', 'configJson', 'stateJson', 'createdBy', 'createdAt', 'closedAt']
};
const DW_TEAM_NAMES = ['ทีมแดง', 'ทีมน้ำเงิน', 'ทีมเหลือง', 'ทีมเขียว', 'ทีมม่วง', 'ทีมส้ม'];
const DW_MAX_PLAYERS = 60, DW_MAX_WORDS = 60, DW_MAX_AGE_H = 12, DW_CLOSED_KEEP_H = 2, DW_CACHE_SEC = 21600;
const DW_SEEN_MS = 25000, DW_MAX_SEQ = 400, DW_GUESS_GAP_MS = 1200;

function migrateDrawSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  Object.keys(DW_HEADERS).forEach(function (n) { getOrCreateSheet(ss, n, DW_HEADERS[n]); });
  return 'ok';
}

function drawApi(action, body, user) {
  switch (action) {
    case 'openDrawSession': return dw_open_(body, user);
    case 'getOpenDraw': return dw_getOpen_(body, user);
    case 'getDrawLive': return dw_live_(body, user);
    case 'stepDraw': return dw_step_(body, user);
    case 'closeDrawSession': return dw_close_(body, user);
  }
  return { ok: false, error: 'Unknown action: ' + action };
}
function drawStudentApi(action, body) {
  try {
    switch (action) {
      case 'drawInfo': return dw_info_(body);
      case 'drawJoin': return dw_join_(body);
      case 'drawState': return dw_stateApi_(body);
      case 'drawStrokes': return dw_strokes_(body);
      case 'drawGuess': return dw_guess_(body);
    }
  } catch (e) { return { ok: false, error: e.message }; }
  return { ok: false, error: 'Unknown action: ' + action };
}

// ─── helpers ─────────────────────────────────────────────────
function dw_cache_() { return CacheService.getScriptCache(); }
function dw_now_() { return new Date().getTime(); }
function dw_iso_(ms) { return new Date(ms === undefined ? dw_now_() : ms).toISOString(); }
function dw_lock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function dw_sheet_(ss) { return getOrCreateSheet(ss, 'DrawSessions', DW_HEADERS.DrawSessions); }
function dw_hash_(s) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2); }).join('').slice(0, 12);
}
function dw_text_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u2028-\u202e\u2060-\u206f\ufeff]/g, ' ').replace(/\s+/g, ' ').trim().substring(0, max || 100);
}
function dw_clamp_(v, lo, hi) { const n = Math.round(Number(v)); return isFinite(n) ? Math.max(lo, Math.min(hi, n)) : lo; }
function dw_int_(v, lo, hi, d) { const n = Math.round(Number(v)); return isFinite(n) && n >= lo && n <= hi ? n : d; }
function dw_parse_(s) { try { return JSON.parse(String(s || '{}')) || {}; } catch (e) { return {}; } }
function dw_code_(v) { return String(v || '').replace(/\D/g, '').slice(0, 6); }
function dw_cid_(v) { const s = String(v || ''); if (!/^[A-Za-z0-9_-]{12,64}$/.test(s)) throw new Error('เครื่องนี้ใช้งานไม่ได้ ลองรีเฟรชหน้า'); return dw_hash_(s); }
// ปรับคำให้เทียบกัน: ตัวพิมพ์เล็ก ตัดช่องว่าง/เครื่องหมาย/อักขระล่องหน
function dw_norm_(s) {
  return String(s == null ? '' : s).normalize('NFC').toLowerCase().replace(/[\s\u200b-\u200f\ufeff.,!?;:'"“”‘’()\[\]{}\-_\/\\]/g, '');
}
function dw_rowObj_(h, row) { const o = {}; h.forEach(function (k, j) { o[k] = row[j] === null || row[j] === undefined ? '' : row[j]; }); return o; }
function dw_effStatus_(o) {
  if (String(o.status) === 'closed') return 'closed';
  const t = Date.parse(String(o.createdAt || ''));
  return isFinite(t) && dw_now_() - t > DW_MAX_AGE_H * 3600000 ? 'closed' : 'open';
}

function dw_config_(raw) {
  raw = raw || {};
  const mode = raw.mode === 'team' ? 'team' : 'solo';
  const words = [];
  (Array.isArray(raw.words) ? raw.words : []).forEach(function (w) {
    const t = dw_text_(w, 60); if (!t || words.length >= DW_MAX_WORDS) return;
    const alts = t.split('/').map(function (x) { return dw_text_(x, 30); }).filter(Boolean).slice(0, 5);
    if (alts.length) words.push(alts.join('/'));
  });
  if (!words.length) throw new Error('ใส่คำให้วาดอย่างน้อย 1 คำ');
  return { mode: mode, teams: dw_int_(raw.teams, 2, 6, 2), sec: dw_int_(raw.sec, 30, 180, 90), words: words, title: dw_text_(raw.title, 60) };
}
function dw_newState_(cfg) {
  const teams = []; if (cfg.mode === 'team') for (let i = 0; i < cfg.teams; i++) teams.push(0);
  return { players: [], scores: {}, draws: {}, teamScores: teams, turn: 0, phase: 'idle', drawer: '', word: '', startAt: 0, sec: cfg.sec, used: [], teamTurn: 0, result: null };
}

// ─── ชีตและแคช ───────────────────────────────────────────────
function dw_find_(ss, sessionId) {
  const sheet = dw_sheet_(ss), data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;
  const h = data[0].map(String), idx = h.indexOf('sessionId');
  for (let i = data.length - 1; i >= 1; i--) if (String(data[i][idx]) === String(sessionId)) return { row: i + 1, obj: dw_rowObj_(h, data[i]), headers: h };
  return null;
}
function dw_idByCode_(ss, code) {
  const c = dw_cache_(), k = 'dwc_' + code, hit = c.get(k);
  if (hit) return hit;
  const sheet = dw_sheet_(ss), data = sheet.getDataRange().getValues();
  if (data.length < 2) return '';
  const h = data[0].map(String), ci = h.indexOf('code'), ii = h.indexOf('sessionId');
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][ci]) === code) { const o = dw_rowObj_(h, data[i]); if (dw_effStatus_(o) === 'open' || dw_closedRecent_(o)) { c.put(k, String(o.sessionId), 300); return String(o.sessionId); } return ''; }
  }
  return '';
}
function dw_closedRecent_(o) { const t = Date.parse(String(o.closedAt || o.createdAt || '')); return isFinite(t) && dw_now_() - t < DW_CLOSED_KEEP_H * 3600000; }
// เซสชัน + config + state (แคชก่อน)
function dw_load_(ss, sessionId) {
  const c = dw_cache_(), k = 'dws_' + sessionId, hit = c.get(k);
  if (hit) { try { const m = JSON.parse(hit); if (m && m.cfg && m.st) return m; } catch (e) {} }
  const f = dw_find_(ss, sessionId); if (!f) throw new Error('ไม่พบเกม');
  const o = f.obj, cfg = dw_parse_(o.configJson), st = dw_parse_(o.stateJson);
  const m = { id: String(o.sessionId), sec: String(o.courseSectionId), code: String(o.code), status: dw_effStatus_(o), closedAt: String(o.closedAt || ''), createdAt: String(o.createdAt), cfg: cfg, st: st };
  if (!st.players) m.st = dw_newState_(cfg);
  c.put(k, JSON.stringify(m), DW_CACHE_SEC);
  return m;
}
function dw_save_(ss, m) {
  dw_cache_().put('dws_' + m.id, JSON.stringify(m), DW_CACHE_SEC);
  const f = dw_find_(ss, m.id); if (!f) return;
  const sh = dw_sheet_(ss), ci = f.headers.indexOf('stateJson'), si = f.headers.indexOf('status'), xi = f.headers.indexOf('closedAt');
  sh.getRange(f.row, ci + 1).setValue(JSON.stringify(m.st));
  sh.getRange(f.row, si + 1).setValue(m.status);
  if (m.closedAt) sh.getRange(f.row, xi + 1).setValue(m.closedAt);
}
function dw_sectionMap_(ss, user) { return ex_sectionsFor_(ss, user).secMap; }
function dw_loadT_(ss, sessionId, user) {
  const m = dw_load_(ss, sessionId);
  if (!dw_sectionMap_(ss, user)[m.sec]) throw new Error('ไม่มีสิทธิ์ดูเกมนี้');
  m.status = m.status === 'closed' ? 'closed' : dw_effStatus_({ status: m.status, createdAt: m.createdAt });
  return m;
}
function dw_pubSession_(m) { return { sessionId: m.id, courseSectionId: m.sec, code: m.code, status: m.status, config: m.cfg, createdAt: m.createdAt }; }

// ตาหมดเวลา → เฉลย (คำนวณตอนมีคนเรียกอ่าน)
function dw_expired_(st, now) { return st.phase === 'draw' && now > st.startAt + st.sec * 1000 + 1500; }
function dw_tick_(ss, m) {
  if (!dw_expired_(m.st, dw_now_())) return m;
  return dw_lock_(function () {
    const fresh = dw_load_(ss, m.id); const now = dw_now_();
    if (dw_expired_(fresh.st, now)) { fresh.st.phase = 'reveal'; fresh.st.result = { word: fresh.st.word, none: true }; dw_save_(ss, fresh); }
    return fresh;
  });
}

// ─── ครู ─────────────────────────────────────────────────────
function dw_open_(body, user) {
  if (!body.courseSectionId) throw new Error('ต้องเลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!dw_sectionMap_(ss, user)[body.courseSectionId]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  const cfg = dw_config_(body.config);
  return dw_lock_(function () {
    const sheet = dw_sheet_(ss), data = sheet.getDataRange().getValues();
    if (data.length > 1) {
      const h = data[0].map(String);
      for (let i = 1; i < data.length; i++) {
        const o = dw_rowObj_(h, data[i]);
        if (String(o.courseSectionId) === String(body.courseSectionId) && dw_effStatus_(o) === 'open') {
          sheet.getRange(i + 1, h.indexOf('status') + 1).setValue('closed'); sheet.getRange(i + 1, h.indexOf('closedAt') + 1).setValue(dw_iso_());
          dw_cache_().remove('dws_' + o.sessionId); dw_cache_().remove('dwc_' + o.code);
        }
      }
    }
    let code = '';
    for (let t = 0; t < 20; t++) {
      const c = String(100000 + Math.floor(Math.random() * 900000));
      let clash = false;
      if (data.length > 1) { const ci = data[0].map(String).indexOf('code'); for (let i = 1; i < data.length; i++) if (String(data[i][ci]) === c) { const o = dw_rowObj_(data[0].map(String), data[i]); if (dw_effStatus_(o) === 'open') { clash = true; break; } } }
      if (!clash) { code = c; break; }
    }
    if (!code) throw new Error('สร้างรหัสห้องไม่สำเร็จ ลองใหม่');
    const id = ws_id_('dw_', 12), st = dw_newState_(cfg), now = dw_iso_();
    sheet.appendRow([id, body.courseSectionId, code, 'open', JSON.stringify(cfg), JSON.stringify(st), user.memberId || user.email || '', now, '']);
    const m = { id: id, sec: String(body.courseSectionId), code: code, status: 'open', closedAt: '', createdAt: now, cfg: cfg, st: st };
    dw_cache_().put('dws_' + id, JSON.stringify(m), DW_CACHE_SEC); dw_cache_().put('dwc_' + code, id, 300);
    return { ok: true, session: dw_pubSession_(m), serverNow: now };
  });
}
function dw_getOpen_(body, user) {
  if (!body.courseSectionId) throw new Error('ต้องเลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!dw_sectionMap_(ss, user)[body.courseSectionId]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  const sheet = dw_sheet_(ss), data = sheet.getDataRange().getValues();
  if (data.length > 1) {
    const h = data[0].map(String);
    for (let i = data.length - 1; i >= 1; i--) {
      const o = dw_rowObj_(h, data[i]);
      if (String(o.courseSectionId) === String(body.courseSectionId) && dw_effStatus_(o) === 'open') return { ok: true, session: dw_pubSession_(dw_load_(ss, String(o.sessionId))) };
    }
  }
  return { ok: true, session: null };
}

function dw_seen_(m, hs) {
  const keys = hs.map(function (h) { return 'dwl_' + m.id + '_' + h; }), got = keys.length ? dw_cache_().getAll(keys) : {}, now = dw_now_(), out = {};
  hs.forEach(function (h, i) { const v = got[keys[i]]; out[h] = v ? now - Number(v) : -1; });
  return out;
}
function dw_scoreboard_(st, cfg) {
  const list = st.players.map(function (p) { return { h: p.h, n: p.n, t: p.t, s: st.scores[p.h] || 0 }; }).sort(function (a, b) { return b.s - a.s; });
  return list;
}
function dw_feed_(m) { try { return JSON.parse(dw_cache_().get('dwg_' + m.id) || '[]'); } catch (e) { return []; } }

function dw_live_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let m = dw_loadT_(ss, body.sessionId, user);
  if (m.status === 'open') m = dw_tick_(ss, m);
  const st = m.st, seen = dw_seen_(m, st.players.map(function (p) { return p.h; }));
  const drawer = st.players.filter(function (p) { return p.h === st.drawer; })[0] || null;
  const out = { ok: true, session: dw_pubSession_(m), serverNow: dw_iso_(), now: dw_now_(),
    state: { phase: st.phase, turn: st.turn, sec: st.sec, startAt: st.startAt, word: st.word, drawer: drawer ? { h: drawer.h, n: drawer.n, t: drawer.t } : null, result: st.result, teamScores: st.teamScores },
    players: st.players.map(function (p) { return { h: p.h, n: p.n, t: p.t, s: st.scores[p.h] || 0, seenAgo: seen[p.h], draws: st.draws[p.h] || 0 }; }),
    board: dw_scoreboard_(st, m.cfg), feed: dw_feed_(m), strokes: [], seq: 0 };
  if (st.turn > 0 && Number(body.turn) === st.turn) {
    const after = Math.max(0, dw_int_(body.after, 0, DW_MAX_SEQ, 0)), top = Number(dw_cache_().get('dwn_' + m.id + '_' + st.turn) || 0);
    if (top > after) {
      const ks = []; for (let i = after + 1; i <= top; i++) ks.push('dwk_' + m.id + '_' + st.turn + '_' + i);
      const got = dw_cache_().getAll(ks);
      for (let i = after + 1; i <= top; i++) { const v = got['dwk_' + m.id + '_' + st.turn + '_' + i]; if (v) { try { out.strokes.push({ i: i, d: JSON.parse(v) }); } catch (e) {} } }
    }
    out.seq = top;
  }
  return out;
}

function dw_pickWord_(cfg, st) {
  let free = []; cfg.words.forEach(function (w, i) { if (st.used.indexOf(i) < 0) free.push(i); });
  if (!free.length) { st.used = []; cfg.words.forEach(function (w, i) { free.push(i); }); }
  const i = free[Math.floor(Math.random() * free.length)]; st.used.push(i);
  return cfg.words[i];
}
function dw_pickDrawer_(m) {
  const st = m.st, cfg = m.cfg, seen = dw_seen_(m, st.players.map(function (p) { return p.h; }));
  let pool = st.players;
  if (cfg.mode === 'team') {
    const withPl = []; for (let t = 0; t < cfg.teams; t++) if (st.players.some(function (p) { return p.t === t; })) withPl.push(t);
    if (withPl.length < 2) throw new Error('ต้องมีอย่างน้อย 2 ทีมที่มีผู้เล่น');
    const team = withPl[st.teamTurn % withPl.length]; st.teamTurn++;
    pool = st.players.filter(function (p) { return p.t === team; });
  } else if (st.players.length < 2) throw new Error('ต้องมีผู้เล่นอย่างน้อย 2 คน');
  const live = pool.filter(function (p) { return seen[p.h] >= 0 && seen[p.h] < DW_SEEN_MS; });
  if (live.length) pool = live;
  let min = 1e9; pool.forEach(function (p) { min = Math.min(min, st.draws[p.h] || 0); });
  const cand = pool.filter(function (p) { return (st.draws[p.h] || 0) === min; });
  return cand[Math.floor(Math.random() * cand.length)];
}
function dw_award_(m, guesser, now) {
  const st = m.st, el = Math.max(0, Math.min(1, (now - st.startAt) / (st.sec * 1000))), pts = 50 + Math.round(50 * (1 - el));
  st.scores[guesser.h] = (st.scores[guesser.h] || 0) + pts;
  const drawer = st.players.filter(function (p) { return p.h === st.drawer; })[0];
  if (m.cfg.mode === 'team') { st.teamScores[guesser.t] += pts; if (drawer) st.teamScores[drawer.t] += 30; }
  if (drawer) st.scores[drawer.h] = (st.scores[drawer.h] || 0) + 40;
  st.phase = 'reveal'; st.result = { word: st.word, winner: { h: guesser.h, n: guesser.n, t: guesser.t }, pts: pts };
  return pts;
}

function dw_step_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), step = String(body.step || '');
  dw_loadT_(ss, body.sessionId, user);
  return dw_lock_(function () {
    const m = dw_load_(ss, body.sessionId), st = m.st, now = dw_now_();
    if (m.status !== 'open' || dw_effStatus_({ status: m.status, createdAt: m.createdAt }) !== 'open') throw new Error('เกมนี้ปิดแล้ว');
    if (dw_expired_(st, now)) { st.phase = 'reveal'; st.result = { word: st.word, none: true }; }
    if (step === 'start') {
      const dr = dw_pickDrawer_(m), word = dw_pickWord_(m.cfg, st);
      st.turn++; st.phase = 'draw'; st.drawer = dr.h; st.word = word; st.startAt = now; st.sec = m.cfg.sec; st.result = null;
      st.draws[dr.h] = (st.draws[dr.h] || 0) + 1;
      dw_cache_().remove('dwg_' + m.id);
    } else if (step === 'award') {
      if (st.phase !== 'draw') throw new Error('ยังไม่ได้เริ่มตา');
      const g = st.players.filter(function (p) { return p.h === String(body.hash || ''); })[0];
      if (!g) throw new Error('ไม่พบผู้เล่น');
      if (g.h === st.drawer) throw new Error('คนวาดให้คะแนนตัวเองไม่ได้');
      const dr = st.players.filter(function (p) { return p.h === st.drawer; })[0];
      if (m.cfg.mode === 'team' && dr && g.t === dr.t) throw new Error('ทีมเดียวกับคนวาด');
      dw_award_(m, g, now);
    } else if (step === 'end') {
      if (st.phase === 'draw') { st.phase = 'reveal'; st.result = { word: st.word, none: true }; }
    } else throw new Error('คำสั่งไม่ถูกต้อง');
    dw_save_(ss, m);
    return { ok: true };
  });
}
function dw_close_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  dw_loadT_(ss, body.sessionId, user);
  return dw_lock_(function () {
    const m = dw_load_(ss, body.sessionId);
    if (m.st.phase === 'draw') { m.st.phase = 'reveal'; m.st.result = { word: m.st.word, none: true }; }
    m.status = 'closed'; m.closedAt = dw_iso_(); dw_save_(ss, m); dw_cache_().remove('dwc_' + m.code);
    return { ok: true };
  });
}

// ─── นักเรียน ─────────────────────────────────────────────────
function dw_byCode_(code) {
  code = dw_code_(code); if (code.length !== 6) throw new Error('รหัสห้องต้องมี 6 หลัก');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), id = dw_idByCode_(ss, code);
  if (!id) throw new Error('ไม่พบเกมรหัสนี้ หรือครูปิดแล้ว');
  const m = dw_load_(ss, id);
  m.status = dw_effStatus_({ status: m.status, createdAt: m.createdAt });
  if (m.status === 'closed' && !dw_closedRecent_({ closedAt: m.closedAt, createdAt: m.createdAt })) throw new Error('ไม่พบเกมรหัสนี้ หรือครูปิดแล้ว');
  return { ss: ss, m: m };
}
function dw_info_(body) { const r = dw_byCode_(body.code); return { ok: true, status: r.m.status, mode: r.m.cfg.mode, teams: r.m.cfg.mode === 'team' ? DW_TEAM_NAMES.slice(0, r.m.cfg.teams) : [], title: r.m.cfg.title }; }

function dw_join_(body) {
  const r = dw_byCode_(body.code), h = dw_cid_(body.cid);
  const nick = dw_text_(body.nick, 16); if (!nick) throw new Error('ใส่ชื่อเล่นก่อน');
  return dw_lock_(function () {
    const m = dw_load_(r.ss, r.m.id), st = m.st;
    if (dw_effStatus_({ status: m.status, createdAt: m.createdAt }) !== 'open') throw new Error('ครูปิดเกมแล้ว');
    const me = st.players.filter(function (p) { return p.h === h; })[0];
    if (me) return { ok: true, resumed: true, nick: me.n, team: me.t };
    if (st.players.length >= DW_MAX_PLAYERS) throw new Error('ห้องเต็มแล้ว');
    let team = -1;
    if (m.cfg.mode === 'team') { team = dw_int_(body.team, 0, m.cfg.teams - 1, -1); if (team < 0) throw new Error('เลือกทีมก่อน'); }
    if (st.players.some(function (p) { return dw_norm_(p.n) === dw_norm_(nick); })) throw new Error('ชื่อนี้มีคนใช้แล้ว ลองชื่ออื่น');
    st.players.push({ h: h, n: nick, t: team }); dw_save_(r.ss, m);
    return { ok: true, resumed: false, nick: nick, team: team };
  });
}

function dw_stateApi_(body) {
  const r = dw_byCode_(body.code), h = dw_cid_(body.cid);
  let m = r.m; const cache = dw_cache_(); cache.put('dwl_' + m.id + '_' + h, String(dw_now_()), 120);
  if (m.status === 'open') m = dw_tick_(r.ss, m);
  const st = m.st, me = st.players.filter(function (p) { return p.h === h; })[0];
  if (!me) return { ok: true, joined: false, status: m.status };
  const drawer = st.players.filter(function (p) { return p.h === st.drawer; })[0] || null;
  const isDrawer = !!drawer && drawer.h === h && st.phase === 'draw';
  const board = dw_scoreboard_(st, m.cfg).slice(0, 10).map(function (p) { return { n: p.n, t: p.t, s: p.s, me: p.h === h }; });
  const out = { ok: true, joined: true, status: m.status, mode: m.cfg.mode, teams: m.cfg.mode === 'team' ? DW_TEAM_NAMES.slice(0, m.cfg.teams) : [],
    you: { nick: me.n, team: me.t, score: st.scores[h] || 0, drawing: isDrawer, sameTeam: m.cfg.mode === 'team' && !!drawer && drawer.t === me.t && drawer.h !== h },
    phase: st.phase, turn: st.turn, sec: st.sec, startAt: st.startAt, now: dw_now_(), drawer: drawer ? { n: drawer.n, t: drawer.t } : null,
    word: isDrawer ? st.word.split('/')[0] : '', board: board, teamScores: st.teamScores };
  if (st.phase === 'reveal' && st.result) out.result = { word: st.result.word.split('/')[0], none: !!st.result.none, winner: st.result.winner ? { n: st.result.winner.n, t: st.result.winner.t } : null, pts: st.result.pts || 0, youWon: !!(st.result.winner && st.result.winner.h === h) };
  return out;
}

function dw_strokes_(body) {
  const r = dw_byCode_(body.code), h = dw_cid_(body.cid), m = r.m, st = m.st;
  if (m.status !== 'open') throw new Error('ครูปิดเกมแล้ว');
  if (st.phase !== 'draw' || st.drawer !== h || Number(body.turn) !== st.turn) throw new Error('ไม่ใช่ตาของคุณ');
  const seq = dw_int_(body.seq, 1, DW_MAX_SEQ, 0); if (!seq) throw new Error('ลายเส้นเยอะเกินไป');
  const list = Array.isArray(body.strokes) ? body.strokes.slice(0, 40) : [], clean = [];
  list.forEach(function (s) {
    if (!s) return;
    if (s.x) { clean.push({ x: 1 }); return; }
    if (s.u) { clean.push({ u: 1 }); return; }
    if (!Array.isArray(s.p) || s.p.length < 2) return;
    const p = []; for (let i = 0; i < s.p.length && p.length < 3000; i++) p.push(dw_clamp_(s.p[i], 0, 1000));
    if (p.length % 2) p.pop();
    clean.push({ k: dw_clamp_(s.k, 0, 100000), c: dw_clamp_(s.c, 0, 7), w: dw_clamp_(s.w, 1, 4), p: p });
  });
  const c = dw_cache_(), base = 'dwk_' + m.id + '_' + st.turn + '_' + seq;
  c.put(base, JSON.stringify(clean), DW_CACHE_SEC);
  const nk = 'dwn_' + m.id + '_' + st.turn, cur = Number(c.get(nk) || 0);
  if (seq > cur) c.put(nk, String(seq), DW_CACHE_SEC);
  return { ok: true };
}

function dw_guess_(body) {
  const r = dw_byCode_(body.code), h = dw_cid_(body.cid); let m = r.m;
  if (m.status !== 'open') throw new Error('ครูปิดเกมแล้ว');
  m = dw_tick_(r.ss, m); let st = m.st;
  const me = st.players.filter(function (p) { return p.h === h; })[0]; if (!me) throw new Error('ยังไม่ได้เข้าเกม');
  if (st.phase !== 'draw') throw new Error('ตานี้จบแล้ว รอตาถัดไป');
  const dr = st.players.filter(function (p) { return p.h === st.drawer; })[0];
  if (me.h === st.drawer) throw new Error('คุณเป็นคนวาด');
  if (m.cfg.mode === 'team' && dr && dr.t === me.t) throw new Error('ทีมคุณเป็นฝ่ายวาด ห้ามทาย');
  const text = dw_text_(body.text, 40); if (!text) throw new Error('พิมพ์คำทายก่อน');
  const c = dw_cache_(), rk = 'dwr_' + m.id + '_' + h, last = Number(c.get(rk) || 0), now = dw_now_();
  if (now - last < DW_GUESS_GAP_MS) throw new Error('ช้าลงนิดนึง');
  c.put(rk, String(now), 30);
  const ok = st.word.split('/').some(function (a) { return dw_norm_(a) === dw_norm_(text); });
  if (!ok) {
    let feed = []; try { feed = JSON.parse(c.get('dwg_' + m.id) || '[]'); } catch (e) {}
    feed.unshift({ n: me.n, t: text, at: now }); c.put('dwg_' + m.id, JSON.stringify(feed.slice(0, 12)), DW_CACHE_SEC);
    return { ok: true, correct: false };
  }
  return dw_lock_(function () {
    const fresh = dw_load_(r.ss, m.id);
    if (fresh.st.phase !== 'draw' || fresh.st.turn !== st.turn) return { ok: true, correct: false, late: true };
    const pts = dw_award_(fresh, me, dw_now_()); dw_save_(r.ss, fresh);
    return { ok: true, correct: true, pts: pts };
  });
}
