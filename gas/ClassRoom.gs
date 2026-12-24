// ClassRoom.gs — ห้องเรียนสด: เช็กอินเข้าห้องด้วย QR + เลขประจำตัว, จอครูเห็นสถานะสด,
// ตรวจจับการออกจากหน้าจอ, สุ่มเรียกชื่อ, ถามคำถามให้ส่งคำตอบ, แล้วยืนยันเขียนลงเช็กชื่อรายวิชา
//
// วิธีติดตั้ง
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ ClassRoom วางโค้ดนี้ทั้งไฟล์ (ต้องมี Exams.gs และ Grades.gs ติดตั้งอยู่แล้ว)
//  2. ใช้ Code.gs ฉบับใหม่ที่ส่งให้ (มีการส่งต่อ action ของไฟล์นี้แล้ว: CR_PUBLIC_ACTIONS ก่อน verifyToken, CR_ACTIONS หลัง)
//  3. เลือกฟังก์ชัน migrateClassRoomSchema แล้วกด Run หนึ่งครั้ง (รันซ้ำได้)
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//
// โครงสร้างและข้อจำกัดที่ควรรู้
//  - นักเรียนไม่มีบัญชี Google: เข้าห้องด้วยรหัสห้อง 6 หลัก (จาก QR) + เลขประจำตัว 5 หลัก ตรวจกับรายชื่อของห้องนั้น
//  - เครื่องหนึ่งเช็กอินได้คนเดียว และเลขหนึ่งเข้าได้เครื่องเดียว (ครูกด "รีเซ็ต" เพื่อให้เข้าใหม่จากเครื่องอื่น)
//  - สถานะสด (อยู่ในห้อง/ออกจากหน้า/ขาดสัญญาณ) เก็บใน CacheService ต่อคนต่อคน ไม่แย่งเขียนกัน ไม่แตะชีตทุกครั้งที่ ping
//    ชีตได้ข้อมูลตอนเข้าห้อง ตอนรีเซ็ต และตอนครูปิดห้อง (สรุปจำนวนครั้งที่ออกและเวลารวม)
//  - "ห้ามออก" ทำได้แค่ตรวจจับและแจ้งครู: เว็บบล็อกการออกจากแอปไม่ได้จริง
//  - ข้อความจากนักเรียนผ่าน cr_text_ + ws_cell_ ก่อนลงชีต และฝั่งหน้าเว็บ escape ตอนแสดง
//  - ตอน lookup แสดงเฉพาะคำนำหน้า+ชื่อจริง+เลขที่ (ไม่แสดงนามสกุล) และจำกัดการเดาเลขต่อรอบ

const CR_ACTIONS = ['openRoom', 'getRoomLive', 'setRoomJoin', 'closeRoom', 'createRoomPrompt', 'closeRoomPrompt', 'pickRoomStudent', 'resetRoomMember'];
const CR_PUBLIC_ACTIONS = ['roomLookup', 'roomJoin', 'roomPing', 'roomAnswer'];

const CR_HEADERS = {
  RoomSessions: ['roomId', 'courseSectionId', 'joinCode', 'status', 'joinOpen', 'picked', 'createdBy', 'createdAt', 'closedAt'],
  RoomMembers:  ['roomId', 'studentId', 'tokenHash', 'deviceHash', 'joinedAt', 'lastSeenAt', 'exits', 'awaySec'],
  RoomPrompts:  ['promptId', 'roomId', 'kind', 'text', 'optionsJson', 'status', 'createdAt', 'closedAt'],
  RoomAnswers:  ['promptId', 'roomId', 'studentId', 'value', 'createdAt']
};
const CR_MAX_HOURS = 12;            // ห้องที่เปิดค้างเกินนี้ถือว่าปิด
const CR_CLOSED_KEEP_H = 2;         // ห้องที่เพิ่งปิด นักเรียนยังเห็นข้อความปิดห้องได้อีกกี่ชั่วโมง
const CR_LOST_MS = 25000;           // ไม่มีสัญญาณเกินนี้ = ขาดสัญญาณ
const CR_CACHE_SEC = 21600;         // CacheService สูงสุด 6 ชั่วโมง
const CR_MAX_LOOKUP_FAIL = 200;     // เลขประจำตัวผิดสะสมต่อห้อง
const CR_MAX_AWAY_SEC = 21600;

function migrateClassRoomSchema() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const log = [];
  Object.keys(CR_HEADERS).forEach(n => {
    if (!ss.getSheetByName(n)) { getOrCreateSheet(ss, n, CR_HEADERS[n]); log.push('สร้างชีต ' + n); }
    else log.push(n + ': มีอยู่แล้ว');
  });
  Logger.log(log.join('\n'));
  return log;
}

function classRoomApi(action, body, user) {
  if (action === 'openRoom')         return cr_open_(body, user);
  if (action === 'getRoomLive')      return cr_live_(body, user);
  if (action === 'setRoomJoin')      return cr_setJoin_(body, user);
  if (action === 'closeRoom')        return cr_close_(body, user);
  if (action === 'createRoomPrompt') return cr_prompt_(body, user);
  if (action === 'closeRoomPrompt')  return cr_promptClose_(body, user);
  if (action === 'pickRoomStudent')  return cr_pick_(body, user);
  if (action === 'resetRoomMember')  return cr_reset_(body, user);
  throw new Error('ไม่รู้จัก action');
}
function classRoomStudentApi(action, body) {
  if (action === 'roomLookup') return cr_lookup_(body);
  if (action === 'roomJoin')   return cr_join_(body);
  if (action === 'roomPing')   return cr_ping_(body);
  if (action === 'roomAnswer') return cr_answer_(body);
  throw new Error('ไม่รู้จัก action');
}

// ── ตัวช่วย ─────────────────────────────────────────────
function cr_sheet_(ss, n) { return getOrCreateSheet(ss, n, CR_HEADERS[n]); }
function cr_lock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function cr_cache_() { return CacheService.getScriptCache(); }
function cr_now_() { return new Date().getTime(); }
function cr_iso_(ms) { return new Date(ms === undefined ? cr_now_() : ms).toISOString(); }
function cr_ms_(iso) { const t = Date.parse(String(iso || '')); return isFinite(t) ? t : 0; }
function cr_hash_(s) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return d.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('').slice(0, 16);
}
function cr_token_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function cr_text_(v, max) {
  let s = String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u0008\u000B-\u001F\u007F\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, '').replace(/\s+/g, ' ').trim();
  return s.length > max ? s.slice(0, max) : s;
}
function cr_code6_(v) { return String(v || '').replace(/\D/g, '').slice(0, 6); }
function cr_code5_(v) { return String(v || '').replace(/\D/g, ''); }
function cr_obj_(h, row) { const o = {}; h.forEach((k, i) => { o[k] = row[i]; }); return o; }
function cr_sectionMap_(ss, user) { return ex_sectionsFor_(ss, user).secMap; }

function cr_expired_(o) {
  const t = cr_ms_(o.createdAt);
  return t > 0 && cr_now_() - t > CR_MAX_HOURS * 3600000;
}
function cr_effStatus_(o) {
  if (String(o.status) === 'closed') return 'closed';
  return cr_expired_(o) ? 'closed' : 'open';
}
function cr_pubRoom_(o) {
  const pk = String(o.picked || '').split('|');
  return { roomId: String(o.roomId), courseSectionId: String(o.courseSectionId), joinCode: String(o.joinCode), status: cr_effStatus_(o),
           joinOpen: String(o.joinOpen) !== '0', picked: pk[0] ? { studentId: pk[0], at: Number(pk[1]) || 0 } : null, createdAt: String(o.createdAt) };
}
function cr_findRoom_(ss, roomId) {
  const data = cr_sheet_(ss, 'RoomSessions').getDataRange().getValues();
  const h = data[0].map(String), idx = h.indexOf('roomId');
  for (let i = data.length - 1; i >= 1; i--) if (String(data[i][idx]) === String(roomId)) return { row: i + 1, obj: cr_obj_(h, data[i]), headers: h };
  return null;
}
function cr_findByCode_(ss, code) {
  const data = cr_sheet_(ss, 'RoomSessions').getDataRange().getValues();
  const h = data[0].map(String), ci = h.indexOf('joinCode'), cut = cr_now_() - CR_CLOSED_KEEP_H * 3600000;
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][ci]) !== String(code)) continue;
    const o = cr_obj_(h, data[i]);
    if (cr_effStatus_(o) === 'open') return o;
    const t = cr_ms_(o.closedAt) || (cr_ms_(o.createdAt) + CR_MAX_HOURS * 3600000);
    if (t >= cut) return o;
  }
  return null;
}
function cr_writeRoom_(ss, found, patch) {
  const sheet = cr_sheet_(ss, 'RoomSessions');
  Object.keys(patch).forEach(k => { const i = found.headers.indexOf(k); if (i >= 0) sheet.getRange(found.row, i + 1).setValue(k === 'picked' ? ws_cell_(String(patch[k])) : patch[k]); });
  cr_cache_().remove('crc_' + found.obj.joinCode);
}
// ห้องตามรหัส (แคช 60 วินาที; ทุกการแก้ไขของครูล้างแคชทันที)
function cr_roomByCode_(ss, code) {
  code = cr_code6_(code);
  if (code.length !== 6) throw new Error('รหัสห้องต้องมี 6 หลัก');
  const c = cr_cache_(), key = 'crc_' + code, hit = c.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const o = cr_findByCode_(ss, code);
  if (!o) throw new Error('ไม่พบห้องนี้ หรือครูปิดแล้ว');
  const out = { roomId: String(o.roomId), courseSectionId: String(o.courseSectionId), joinCode: code, status: cr_effStatus_(o), joinOpen: String(o.joinOpen) !== '0', picked: String(o.picked || '') };
  c.put(key, JSON.stringify(out), 60);
  return out;
}

// รายชื่อห้อง (แคชต่อห้อง)
function cr_roster_(ss, room) {
  const key = 'crr_' + room.roomId;
  try { const c = JSON.parse(cr_cache_().get(key) || 'null'); if (c) return c; } catch (e) {}
  const num = {};
  sheetToObjects(getOrCreateSheet(ss, 'CourseStudents', GR_HEADERS.CourseStudents)).forEach(r => { if (r.courseSectionId === room.courseSectionId && r.active !== 'false') num[r.studentId] = String(r.studentNumber || ''); });
  const byCode = {}, list = [];
  sheetToObjects(getOrCreateSheet(ss, 'Students', GR_HEADERS.Students)).forEach(st => {
    if (num[st.studentId] === undefined) return;
    const code = cr_code5_(st.schoolStudentId);
    const o = { studentId: String(st.studentId), name: ex_studentName_(st), first: ((st.prefix || '') + (st.firstName || '')).trim(), nick: String(st.nickname || ''), number: num[st.studentId], code: code };
    list.push(o); if (code.length === 5) byCode[code] = o;
  });
  list.sort((a, b) => (Number(a.number) || 9999) - (Number(b.number) || 9999));
  const out = { list: list, byCode: byCode };
  cr_cache_().put(key, JSON.stringify(out), 1800);
  return out;
}

// รายชื่อคนที่เข้าห้องแล้ว: [{s: studentId, d: deviceHash, t: tokenHash}] (แคช; สร้างใหม่จากชีตถ้าแคชหาย)
function cr_members_(ss, roomId) {
  const key = 'crj_' + roomId, c = cr_cache_();
  try { const hit = JSON.parse(c.get(key) || 'null'); if (hit) return hit; } catch (e) {}
  const data = cr_sheet_(ss, 'RoomMembers').getDataRange().getValues();
  const h = data[0].map(String), out = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][h.indexOf('roomId')]) !== String(roomId)) continue;
    out.push({ s: String(data[i][h.indexOf('studentId')]), d: String(data[i][h.indexOf('deviceHash')]), t: String(data[i][h.indexOf('tokenHash')]) });
  }
  c.put(key, JSON.stringify(out), CR_CACHE_SEC);
  return out;
}
function cr_memKey_(roomId, studentId) { return 'crm_' + roomId + '_' + studentId; }
function cr_getMem_(roomId, studentId) { try { return JSON.parse(cr_cache_().get(cr_memKey_(roomId, studentId)) || 'null'); } catch (e) { return null; } }
// สถานะของคนนี้: แคชก่อน ถ้าแคชหายอ่านยอดสะสมจากชีต (บันทึกไว้ทุกครั้งที่กลับเข้าหน้า)
function cr_loadMem_(ss, roomId, studentId, now) {
  const hit = cr_getMem_(roomId, studentId);
  if (hit) return hit;
  const data = cr_sheet_(ss, 'RoomMembers').getDataRange().getValues(), h = data[0].map(String);
  for (let i = 1; i < data.length; i++) if (String(data[i][h.indexOf('roomId')]) === String(roomId) && String(data[i][h.indexOf('studentId')]) === String(studentId))
    return { st: 'in', ex: Number(data[i][h.indexOf('exits')]) || 0, aw: Number(data[i][h.indexOf('awaySec')]) || 0, as: 0, j: cr_ms_(data[i][h.indexOf('joinedAt')]) || now, ls: now };
  return { st: 'in', ex: 0, aw: 0, as: 0, j: now, ls: now };
}
function cr_persistMem_(ss, roomId, studentId, m) {
  const sheet = cr_sheet_(ss, 'RoomMembers'), data = sheet.getDataRange().getValues(), h = data[0].map(String);
  for (let i = data.length - 1; i >= 1; i--) if (String(data[i][h.indexOf('roomId')]) === String(roomId) && String(data[i][h.indexOf('studentId')]) === String(studentId)) {
    sheet.getRange(i + 1, h.indexOf('exits') + 1).setValue(m.ex || 0);
    sheet.getRange(i + 1, h.indexOf('awaySec') + 1).setValue(Math.round(m.aw || 0));
    sheet.getRange(i + 1, h.indexOf('lastSeenAt') + 1).setValue(cr_iso_(m.ls));
    return;
  }
}
function cr_putMem_(roomId, studentId, m) { cr_cache_().put(cr_memKey_(roomId, studentId), JSON.stringify(m), CR_CACHE_SEC); }

// ── ครู ──────────────────────────────────────────────────
function cr_load_(ss, roomId, user) {
  const f = cr_findRoom_(ss, roomId);
  if (!f) throw new Error('ไม่พบห้อง');
  if (!cr_sectionMap_(ss, user)[f.obj.courseSectionId]) throw new Error('ไม่มีสิทธิ์ดูห้องนี้');
  return f;
}

// เปิดห้องของรายวิชา — ถ้ามีห้องที่ยังเปิดอยู่จะคืนห้องเดิม (เปิดหน้าซ้ำ/เปลี่ยนเครื่องแล้วทำต่อได้)
function cr_open_(body, user) {
  if (!body.courseSectionId) throw new Error('ต้องเลือกห้อง');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!cr_sectionMap_(ss, user)[body.courseSectionId]) throw new Error('ไม่มีสิทธิ์หรือไม่พบห้อง');
  return cr_lock_(function () {
    const sheet = cr_sheet_(ss, 'RoomSessions');
    const data = sheet.getDataRange().getValues(), h = data[0].map(String), used = {};
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][h.indexOf('status')]) === 'closed') continue;
      const o = cr_obj_(h, data[i]);
      if (cr_effStatus_(o) !== 'open') continue;
      if (String(o.courseSectionId) === String(body.courseSectionId)) return { ok: true, resumed: true, room: cr_pubRoom_(o), serverNow: cr_iso_() };
      used[String(o.joinCode)] = true;
    }
    let code = '';
    for (let t = 0; t < 60; t++) {
      code = ('000000' + Math.floor(Math.random() * 1000000)).slice(-6);
      if (!used[code] && code.charAt(0) !== '0') break;
      code = '';
    }
    if (!code) throw new Error('สร้างรหัสห้องไม่สำเร็จ ลองใหม่อีกครั้ง');
    const obj = { roomId: ws_id_('rm_', 12), courseSectionId: String(body.courseSectionId), joinCode: code, status: 'open', joinOpen: '1', picked: '', createdBy: user.memberId, createdAt: cr_iso_(), closedAt: '' };
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, h.length).setValues([h.map(k => obj[k] === undefined ? '' : obj[k])]);
    return { ok: true, resumed: false, room: cr_pubRoom_(obj), serverNow: cr_iso_() };
  });
}

function cr_promptRow_(ss, roomId) {
  const data = cr_sheet_(ss, 'RoomPrompts').getDataRange().getValues(), h = data[0].map(String), out = [];
  for (let i = 1; i < data.length; i++) if (String(data[i][h.indexOf('roomId')]) === String(roomId)) out.push(cr_obj_(h, data[i]));
  return out;
}
function cr_pubPrompt_(p) {
  let opts = []; try { opts = JSON.parse(String(p.optionsJson || '[]')); } catch (e) {}
  return { promptId: String(p.promptId), kind: String(p.kind), text: String(p.text), options: opts, status: String(p.status), createdAt: String(p.createdAt) };
}
// คำถามล่าสุดของห้อง (แคช — ล้างเมื่อครูสร้าง/ปิดคำถาม)
function cr_curPrompt_(ss, roomId) {
  const key = 'crp_' + roomId, c = cr_cache_(), hit = c.get(key);
  if (hit) { try { const o = JSON.parse(hit); return o.none ? null : o; } catch (e) {} }
  const rows = cr_promptRow_(ss, roomId), last = rows[rows.length - 1];
  if (!last) { c.put(key, JSON.stringify({ none: true }), 120); return null; }
  const out = cr_pubPrompt_(last); c.put(key, JSON.stringify(out), CR_CACHE_SEC);
  return out;
}
function cr_ansKey_(promptId, studentId) { return 'crq_' + promptId + '_' + studentId; }

function cr_live_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const f = cr_load_(ss, body.roomId, user), room = cr_pubRoom_(f.obj);
  const R = cr_roster_(ss, { roomId: room.roomId, courseSectionId: room.courseSectionId });
  const mem = cr_members_(ss, room.roomId), c = cr_cache_(), now = cr_now_();
  const keys = mem.map(m => cr_memKey_(room.roomId, m.s)), got = keys.length ? c.getAll(keys) : {};
  const byS = {}; mem.forEach(m => { byS[m.s] = true; });
  const counts = { total: R.list.length, in: 0, away: 0, lost: 0, none: 0 };
  const students = R.list.map(st => {
    const o = { studentId: st.studentId, number: st.number, name: st.name, nick: st.nick, state: 'none', exits: 0, awaySec: 0, seenAgo: -1 };
    if (byS[st.studentId]) {
      let m = null; try { m = JSON.parse(got[cr_memKey_(room.roomId, st.studentId)] || 'null'); } catch (e) {}
      if (!m) { o.state = 'lost'; }
      else {
        o.exits = m.ex || 0; o.awaySec = m.aw || 0; o.joinedAt = m.j || 0; o.seenAgo = Math.max(0, Math.round((now - m.ls) / 1000));
        const stale = now - m.ls > CR_LOST_MS;
        o.state = m.st === 'away' ? 'away' : (stale ? 'lost' : 'in');
        if (m.st === 'away') o.awaySec += Math.round((now - (m.as || now)) / 1000);
        else if (stale) o.awaySec += 0;
      }
    }
    counts[o.state]++; return o;
  });
  const out = { ok: true, room: room, students: students, counts: counts, serverNow: cr_iso_(now), prompt: null };
  const p = cr_curPrompt_(ss, room.roomId);
  if (p) {
    const ak = students.filter(s => s.state !== 'none').map(s => cr_ansKey_(p.promptId, s.studentId)), ag = ak.length ? c.getAll(ak) : {};
    const answers = [];
    students.forEach(s => { const v = ag[cr_ansKey_(p.promptId, s.studentId)]; if (v) { try { const a = JSON.parse(v); answers.push({ studentId: s.studentId, value: a.v, at: a.t }); } catch (e) {} } });
    out.prompt = p; out.prompt.answers = answers;
  }
  return out;
}

function cr_setJoin_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), f = cr_load_(ss, body.roomId, user);
  if (cr_effStatus_(f.obj) !== 'open') throw new Error('ห้องนี้ปิดแล้ว');
  cr_writeRoom_(ss, f, { joinOpen: body.open ? '1' : '0' });
  return { ok: true, joinOpen: !!body.open };
}

function cr_close_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), f = cr_load_(ss, body.roomId, user), roomId = String(f.obj.roomId);
  const mem = cr_members_(ss, roomId), c = cr_cache_();
  const keys = mem.map(m => cr_memKey_(roomId, m.s)), got = keys.length ? c.getAll(keys) : {};
  cr_lock_(function () {
    // สรุปจำนวนครั้งที่ออกและเวลารวมลงชีตครั้งเดียว
    const sheet = cr_sheet_(ss, 'RoomMembers'), data = sheet.getDataRange().getValues(), h = data[0].map(String);
    const ri = h.indexOf('roomId'), si = h.indexOf('studentId'), li = h.indexOf('lastSeenAt'), ei = h.indexOf('exits'), ai = h.indexOf('awaySec');
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][ri]) !== roomId) continue;
      let m = null; try { m = JSON.parse(got[cr_memKey_(roomId, String(data[i][si]))] || 'null'); } catch (e) {}
      if (!m) continue;
      data[i][li] = cr_iso_(m.ls); data[i][ei] = m.ex || 0; data[i][ai] = Math.round((m.aw || 0) + (m.st === 'away' ? (cr_now_() - (m.as || cr_now_())) / 1000 : 0));
    }
    if (data.length > 1) sheet.getRange(1, 1, data.length, h.length).setValues(data);
    const pr = cr_promptRow_(ss, roomId).filter(p => String(p.status) === 'open');
    pr.forEach(p => cr_setPromptStatus_(ss, p.promptId, 'closed'));
    cr_writeRoom_(ss, f, { status: 'closed', closedAt: cr_iso_() });
    c.remove('crp_' + roomId);
  });
  return { ok: true };
}

function cr_prompt_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), f = cr_load_(ss, body.roomId, user), roomId = String(f.obj.roomId);
  if (cr_effStatus_(f.obj) !== 'open') throw new Error('ห้องนี้ปิดแล้ว');
  const kind = String(body.kind) === 'choice' ? 'choice' : 'text';
  const text = cr_text_(body.text, 300);
  if (!text) throw new Error('พิมพ์คำถามก่อน');
  let opts = [];
  if (kind === 'choice') {
    opts = (Array.isArray(body.options) ? body.options : []).map(o => cr_text_(o, 80)).filter(Boolean).slice(0, 6);
    if (opts.length < 2) throw new Error('ต้องมีตัวเลือกอย่างน้อย 2 ข้อ');
  }
  return cr_lock_(function () {
    cr_promptRow_(ss, roomId).filter(p => String(p.status) === 'open').forEach(p => cr_setPromptStatus_(ss, p.promptId, 'closed'));
    const o = { promptId: ws_id_('rp_', 12), roomId: roomId, kind: kind, text: text, optionsJson: JSON.stringify(opts), status: 'open', createdAt: cr_iso_(), closedAt: '' };
    const sheet = cr_sheet_(ss, 'RoomPrompts'), h = CR_HEADERS.RoomPrompts;
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, h.length).setValues([h.map(k => (k === 'text' || k === 'optionsJson') ? ws_cell_(o[k]) : o[k])]);
    const pub = cr_pubPrompt_(o);
    cr_cache_().put('crp_' + roomId, JSON.stringify(pub), CR_CACHE_SEC);
    return { ok: true, prompt: pub };
  });
}
function cr_setPromptStatus_(ss, promptId, status) {
  const sheet = cr_sheet_(ss, 'RoomPrompts'), data = sheet.getDataRange().getValues(), h = data[0].map(String);
  for (let i = data.length - 1; i >= 1; i--) if (String(data[i][h.indexOf('promptId')]) === String(promptId)) {
    sheet.getRange(i + 1, h.indexOf('status') + 1).setValue(status);
    sheet.getRange(i + 1, h.indexOf('closedAt') + 1).setValue(status === 'closed' ? cr_iso_() : '');
    return;
  }
}
function cr_promptClose_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), f = cr_load_(ss, body.roomId, user), roomId = String(f.obj.roomId);
  cr_lock_(function () {
    const open = cr_promptRow_(ss, roomId).filter(p => String(p.status) === 'open');
    open.forEach(p => cr_setPromptStatus_(ss, p.promptId, 'closed'));
    cr_cache_().remove('crp_' + roomId);
  });
  return { ok: true };
}

function cr_pick_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), f = cr_load_(ss, body.roomId, user), roomId = String(f.obj.roomId);
  if (cr_effStatus_(f.obj) !== 'open') throw new Error('ห้องนี้ปิดแล้ว');
  const sid = String(body.studentId || '');
  if (sid) {
    const mem = cr_members_(ss, roomId).filter(m => m.s === sid)[0];
    if (!mem) throw new Error('นักเรียนคนนี้ยังไม่ได้เข้าห้อง');
    cr_writeRoom_(ss, f, { picked: sid + '|' + cr_now_() });
  } else cr_writeRoom_(ss, f, { picked: '' });
  return { ok: true };
}

// ให้เลขประจำตัวนี้เข้าห้องใหม่จากเครื่องอื่นได้ (ลบการผูกเครื่องเดิม)
function cr_reset_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), f = cr_load_(ss, body.roomId, user), roomId = String(f.obj.roomId), sid = String(body.studentId || '');
  return cr_lock_(function () {
    const sheet = cr_sheet_(ss, 'RoomMembers'), data = sheet.getDataRange().getValues(), h = data[0].map(String);
    let hit = false;
    for (let i = data.length - 1; i >= 1; i--) if (String(data[i][h.indexOf('roomId')]) === roomId && String(data[i][h.indexOf('studentId')]) === sid) {
      sheet.deleteRow(i + 1); hit = true;
    }
    if (!hit) throw new Error('นักเรียนคนนี้ยังไม่ได้เข้าห้อง');
    cr_cache_().remove('crj_' + roomId); cr_cache_().remove(cr_memKey_(roomId, sid));
    return { ok: true };
  });
}

// ── นักเรียน ─────────────────────────────────────────────
function cr_failCount_(roomId, bump) {
  const key = 'crf_' + roomId, c = cr_cache_(), n = Number(c.get(key)) || 0;
  if (bump) c.put(key, String(n + 1), 3600);
  return n + (bump ? 1 : 0);
}
function cr_find_(ss, room, studentCode) {
  const code = cr_code5_(studentCode);
  if (code.length !== 5) { cr_failCount_(room.roomId, true); throw new Error('เลขประจำตัวต้องเป็นตัวเลข 5 หลัก'); }
  if (cr_failCount_(room.roomId, false) >= CR_MAX_LOOKUP_FAIL) throw new Error('กรอกเลขประจำตัวผิดหลายครั้งเกินไป กรุณาแจ้งครู');
  const st = cr_roster_(ss, room).byCode[code];
  if (!st) { cr_failCount_(room.roomId, true); throw new Error('ไม่พบเลขประจำตัวนี้ในห้องนี้ ตรวจสอบเลขอีกครั้ง'); }
  return st;
}
function cr_lookup_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), room = cr_roomByCode_(ss, body.code);
  if (room.status !== 'open') throw new Error('ครูปิดห้องนี้แล้ว');
  const st = cr_find_(ss, room, body.studentCode);
  return { ok: true, name: st.first, number: st.number, joinOpen: room.joinOpen };
}

function cr_join_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), room0 = cr_roomByCode_(ss, body.code);
  if (room0.status !== 'open') throw new Error('ครูปิดห้องนี้แล้ว');
  const st = cr_find_(ss, room0, body.studentCode);
  const dev = String(body.deviceId || '');
  if (!/^[A-Za-z0-9_-]{12,64}$/.test(dev)) throw new Error('เครื่องนี้ยังไม่พร้อม รีเฟรชหน้าแล้วลองใหม่');
  const devHash = cr_hash_(dev), roomId = room0.roomId;
  return cr_lock_(function () {
    const room = cr_roomByCode_(ss, body.code);   // ครูอาจปิดรับ/ปิดห้องระหว่างนี้ (แคชถูกล้างแล้ว)
    if (room.status !== 'open') throw new Error('ครูปิดห้องนี้แล้ว');
    const mem = cr_members_(ss, roomId), mine = mem.filter(m => m.s === st.studentId)[0], now = cr_now_();
    if (mine) {
      const same = body.token && cr_hash_(body.token) === mine.t;
      if (!same) throw new Error('เลขประจำตัวนี้เข้าห้องแล้วจากอีกเครื่อง ถ้าต้องการเปลี่ยนเครื่อง แจ้งครูให้กดรีเซ็ต');
      const m = cr_loadMem_(ss, roomId, st.studentId, now);
      m.ls = now; cr_putMem_(roomId, st.studentId, m);
      return { ok: true, token: String(body.token), name: st.first, number: st.number, resumed: true };
    }
    if (!room.joinOpen) throw new Error('ครูปิดรับการเข้าห้องแล้ว แจ้งครูถ้ามาสาย');
    if (mem.some(m => m.d === devHash)) throw new Error('เครื่องนี้เช็กอินให้เลขประจำตัวอื่นไปแล้ว ถ้าเป็นความผิดพลาด แจ้งครู');
    const token = cr_token_(), th = cr_hash_(token);
    const sheet = cr_sheet_(ss, 'RoomMembers'), h = CR_HEADERS.RoomMembers;
    const row = { roomId: roomId, studentId: st.studentId, tokenHash: th, deviceHash: devHash, joinedAt: cr_iso_(now), lastSeenAt: cr_iso_(now), exits: 0, awaySec: 0 };
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, h.length).setValues([h.map(k => row[k])]);
    mem.push({ s: st.studentId, d: devHash, t: th });
    cr_cache_().put('crj_' + roomId, JSON.stringify(mem), CR_CACHE_SEC);
    cr_putMem_(roomId, st.studentId, { st: 'in', ex: 0, aw: 0, as: 0, ls: now, j: now });
    return { ok: true, token: token, name: st.first, number: st.number, resumed: false };
  });
}

function cr_me_(ss, room, token) {
  if (!token) throw new Error('ไม่พบเครื่องนี้ในห้อง กรุณาเข้าห้องใหม่');
  const th = cr_hash_(token), mine = cr_members_(ss, room.roomId).filter(m => m.t === th)[0];
  if (!mine) throw new Error('ไม่พบเครื่องนี้ในห้อง กรุณาเข้าห้องใหม่');
  return mine.s;
}

// ping: ทุก ~6 วินาทีตอนหน้าจออยู่ และทันทีที่ออก/กลับมา — ตอบสถานะห้อง คำถาม และการถูกสุ่ม
function cr_ping_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), room = cr_roomByCode_(ss, body.code), me = cr_me_(ss, room, body.token), now = cr_now_();
  const out = { ok: true, serverNow: cr_iso_(now), roomStatus: room.status, joinOpen: room.joinOpen };
  const m = cr_loadMem_(ss, room.roomId, me, now);
  if (room.status === 'open') {
    const vis = String(body.vis) !== '0';
    if (!vis) {
      if (m.st === 'in') { m.st = 'away'; m.ex = (m.ex || 0) + 1; m.as = now; }
    } else {
      if (m.st === 'away') { m.aw = Math.min(CR_MAX_AWAY_SEC, (m.aw || 0) + Math.round((now - (m.as || now)) / 1000)); m.st = 'in'; m.as = 0; out.returned = true; }
      else if (m.ls && now - m.ls > CR_LOST_MS) { m.ex = (m.ex || 0) + 1; m.aw = Math.min(CR_MAX_AWAY_SEC, (m.aw || 0) + Math.round((now - m.ls) / 1000)); out.returned = true; }
    }
    m.ls = now; cr_putMem_(room.roomId, me, m);
    if (out.returned) cr_persistMem_(ss, room.roomId, me, m);
  }
  out.you = { exits: m.ex || 0, awaySec: m.aw || 0 };
  if (room.status === 'open') {
    const pk = String(room.picked || '').split('|');
    out.picked = pk[0] === me ? { at: Number(pk[1]) || 0 } : null;
    const p = cr_curPrompt_(ss, room.roomId);
    if (p) {
      out.prompt = { promptId: p.promptId, kind: p.kind, text: p.text, options: p.options, status: p.status };
      const a = cr_cache_().get(cr_ansKey_(p.promptId, me));
      if (a) { try { out.prompt.mine = JSON.parse(a).v; } catch (e) {} }
    }
  }
  return out;
}

function cr_answer_(body) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID), room = cr_roomByCode_(ss, body.code);
  if (room.status !== 'open') throw new Error('ครูปิดห้องแล้ว');
  const me = cr_me_(ss, room, body.token), p = cr_curPrompt_(ss, room.roomId);
  if (!p || p.promptId !== String(body.promptId) || p.status !== 'open') throw new Error('คำถามนี้ปิดไปแล้ว');
  let v;
  if (p.kind === 'choice') {
    v = Math.round(Number(body.value));
    if (!(v >= 0 && v < p.options.length)) throw new Error('ตัวเลือกไม่ถูกต้อง');
  } else {
    v = cr_text_(body.value, 300);
    if (!v) throw new Error('พิมพ์คำตอบก่อน');
  }
  const now = cr_now_();
  cr_cache_().put(cr_ansKey_(p.promptId, me), JSON.stringify({ v: v, t: now }), CR_CACHE_SEC);
  const sheet = cr_sheet_(ss, 'RoomAnswers');
  sheet.appendRow([p.promptId, room.roomId, me, ws_cell_(String(v)), cr_iso_(now)]);
  return { ok: true };
}
