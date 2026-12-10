// Auth.gs — เข้าสู่ระบบด้วย Google ครั้งเดียว แล้วใช้ session token ของระบบเอง
//
// ปัญหาเดิม: โทเค็น Google (ID token) หมดอายุใน ~1 ชั่วโมง ครูต้องล็อกอินใหม่บ่อย
// ทางแก้: ล็อกอิน Google → หลังบ้านตรวจ 1 ครั้ง → ออก session token (ขึ้นต้น ks_) ให้หน้าเว็บเก็บไว้ใช้
//   - ไม่ใช้งานเกิน AUTH_IDLE_DAYS วัน หรือครบ AUTH_MAX_DAYS วัน → ต้องล็อกอินใหม่
//   - ในชีต Sessions เก็บเฉพาะค่า hash (SHA-256) ของโทเค็น ไม่เก็บตัวโทเค็นจริง
//   - กดออกจากระบบ = ยกเลิก session ทันที ; logoutAll ยกเลิกทุกเครื่องของบัญชีนี้
//   - ไม่ต้องเรียก Google ตรวจทุก request อีก (เร็วขึ้นและไม่กินโควตา)
//
// วิธีติดตั้ง
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Auth วางโค้ดนี้ทั้งไฟล์
//  2. Code.gs: แทนที่ฟังก์ชัน verifyToken เดิมทั้งฟังก์ชัน ด้วย
//       function verifyToken(token) { return authVerify(token); }
//  3. Code.gs (doPost): เพิ่ม 2 ส่วน
//       - ก่อนบรรทัด  const user = verifyToken(token);  ให้ใส่
//           if (action === 'login') return respond(authLogin(body));
//       - ต่อจากบรรทัด  if (!user) return respond({ ok: false, error: 'Unauthorized' });  ให้ใส่
//           if (action === 'logout' || action === 'logoutAll') return respond(authLogout(action, body, user));
//  4. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//     (ชีต Sessions จะถูกสร้างเองตอนมีคนล็อกอินครั้งแรก)
//
// หมายเหตุความปลอดภัย
//  - AUTH_ALLOW_UNLISTED_OWNER = false : อีเมลที่ไม่อยู่ในชีต Members หรือ active=FALSE เข้าไม่ได้
//    (ของเดิม ใครมีบัญชี Google ก็ได้สิทธิ์ owner) ก่อนเชิญครูคนอื่น ให้เพิ่มอีเมลในชีต Members ก่อน
//  - ตรวจ aud ของโทเค็น Google ให้ตรงกับ Client ID ของแอปนี้
//  - เมื่อทุกเครื่องล็อกอินแบบใหม่แล้ว ตั้ง AUTH_ACCEPT_GOOGLE_TOKEN = false เพื่อไม่รับโทเค็น Google ตรง ๆ อีก

const AUTH_CLIENT_ID = '275550795528-l1ea3np27p8qfm0ls7mdc1tba2mct0dt.apps.googleusercontent.com';
const AUTH_IDLE_DAYS = 7;                 // ไม่ใช้งานเกินกี่วันแล้วหมดอายุ
const AUTH_MAX_DAYS = 30;                 // อายุสูงสุดนับจากล็อกอิน
const AUTH_ACCEPT_GOOGLE_TOKEN = true;    // ช่วงเปลี่ยนผ่าน: ยังรับโทเค็น Google ตรง ๆ (หมดอายุ ~1 ชม. ตามเดิม)
const AUTH_ALLOW_UNLISTED_OWNER = false;  // true = พฤติกรรมเดิม (อีเมลไม่อยู่ใน Members ได้สิทธิ์ owner)
const AUTH_CACHE_SEC = 300;               // แคชผลตรวจ session (ยกเลิก session มีผลช้าสุดเท่านี้ ยกเว้นเครื่องที่กดออกเอง)
const AUTH_TOUCH_MIN = 60;                // อัปเดตเวลาใช้งานล่าสุดในชีตอย่างมากทุกกี่นาที
const AUTH_SHEET = 'Sessions';
const AUTH_HEADERS = ['sessionHash', 'email', 'device', 'createdAt', 'lastUsedAt', 'expiresAt', 'revokedAt'];
const AUTH_DAY_MS = 86400000;

// ─── Entry: ใช้แทน verifyToken ───────────────────────────────
function authVerify(token) {
  if (!token) return null;
  token = String(token);
  if (token.indexOf('ks_') === 0) return auth_verifySession_(token);
  if (AUTH_ACCEPT_GOOGLE_TOKEN) return auth_verifyGoogle_(token);
  return null;
}

// ─── login: แลกโทเค็น Google เป็น session ────────────────────
function authLogin(body) {
  const info = auth_googleInfo_(body && body.idToken);
  if (!info) return { ok: false, error: 'เข้าสู่ระบบ Google ไม่สำเร็จ หรือหมดเวลา กรุณาลองใหม่' };

  const user = auth_resolveMember_(info.email, info.name);
  if (!user) return { ok: false, error: 'อีเมลนี้ยังไม่ได้รับสิทธิ์ใช้งานคุณคาบ' };

  const token = 'ks_' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const now = Date.now();
  const device = String((body && body.device) || '').slice(0, 120);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = getOrCreateSheet(ss, AUTH_SHEET, AUTH_HEADERS);
    sh.appendRow([auth_hash_(token), user.email, device, now, now, now + AUTH_MAX_DAYS * AUTH_DAY_MS, '']);
    auth_purge_(sh, now);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, token: token, user: { email: user.email, name: user.name, role: user.role },
           idleDays: AUTH_IDLE_DAYS, maxDays: AUTH_MAX_DAYS };
}

// ─── logout / logoutAll (เรียกหลังตรวจ session แล้ว) ──────────
function authLogout(action, body, user) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName(AUTH_SHEET);
    if (!sh || sh.getLastRow() < 2) return { ok: true, revoked: 0 };
    const now = Date.now();
    const cache = CacheService.getScriptCache();
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, AUTH_HEADERS.length).getValues();
    const myHash = auth_hash_(String(body && body.token || ''));
    let n = 0;
    rows.forEach(function (r, i) {
      if (r[6]) return;                                      // ยกเลิกไปแล้ว
      const mine = action === 'logoutAll' ? String(r[1]).toLowerCase() === String(user.email).toLowerCase()
                                          : r[0] === myHash;
      if (!mine) return;
      sh.getRange(i + 2, 7).setValue(now);
      cache.remove('ks:' + r[0]);
      n++;
    });
    return { ok: true, revoked: n };
  } finally {
    lock.releaseLock();
  }
}

// ─── ภายใน ─────────────────────────────────────────────────
function auth_hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2); }).join('');
}

function auth_verifySession_(token) {
  if (token.length < 40 || token.length > 100) return null;
  const hash = auth_hash_(token);
  const cache = CacheService.getScriptCache();
  const hit = cache.get('ks:' + hash);
  if (hit) {
    try {
      const c = JSON.parse(hit);
      if (c.exp > Date.now()) return c.user;
    } catch (e) { /* ตกไปอ่านชีต */ }
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(AUTH_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const cell = sh.createTextFinder(hash).matchEntireCell(true).matchCase(true).findNext();
  if (!cell || cell.getColumn() !== 1) return null;

  const rowNum = cell.getRow();
  const r = sh.getRange(rowNum, 1, 1, AUTH_HEADERS.length).getValues()[0];
  const now = Date.now();
  const lastUsed = Number(r[4]), expiresAt = Number(r[5]);
  if (r[6]) return null;                                      // ถูกยกเลิก
  if (!(expiresAt > now)) return null;                        // ครบอายุสูงสุด
  if (!(lastUsed + AUTH_IDLE_DAYS * AUTH_DAY_MS > now)) return null;   // ไม่ได้ใช้งานนานเกินไป

  const user = auth_resolveMember_(String(r[1]), '');
  if (!user) return null;                                     // ถูกปิดสิทธิ์ใน Members

  if (now - lastUsed > AUTH_TOUCH_MIN * 60000) sh.getRange(rowNum, 5).setValue(now);
  cache.put('ks:' + hash, JSON.stringify({ user: user, exp: Math.min(expiresAt, now + AUTH_CACHE_SEC * 1000) }), AUTH_CACHE_SEC);
  return user;
}

// ตรวจโทเค็น Google กับ tokeninfo; คืน info หรือ null
function auth_googleInfo_(idToken) {
  if (!idToken) return null;
  try {
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
      { muteHttpExceptions: true });
    const info = JSON.parse(res.getContentText());
    if (info.error || info.error_description || !info.email) return null;
    if (info.aud !== AUTH_CLIENT_ID) return null;
    if (String(info.email_verified) !== 'true') return null;
    if (info.exp && Number(info.exp) * 1000 < Date.now()) return null;
    return info;
  } catch (err) {
    Logger.log('auth_googleInfo_ error: ' + err.message);
    return null;
  }
}

// โหมดเปลี่ยนผ่าน: โทเค็น Google ตรง ๆ (แคชผลตรวจ เพื่อไม่ต้องเรียก Google ทุกครั้ง)
function auth_verifyGoogle_(token) {
  const key = 'gt:' + auth_hash_(token);
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit) {
    try { const c = JSON.parse(hit); if (c.exp > Date.now()) return c.user; } catch (e) {}
  }
  const info = auth_googleInfo_(token);
  if (!info) return null;
  const user = auth_resolveMember_(info.email, info.name);
  if (!user) return null;
  const exp = Math.min(Number(info.exp) * 1000 || 0, Date.now() + AUTH_CACHE_SEC * 1000);
  cache.put(key, JSON.stringify({ user: user, exp: exp }), AUTH_CACHE_SEC);
  return user;
}

// หาสมาชิกจากอีเมลในชีต Members ; คืน {email,name,memberId,role} หรือ null
function auth_resolveMember_(email, fallbackName) {
  if (!email) return null;
  const want = String(email).toLowerCase();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName('Members');
  const members = sh ? sheetToObjects(sh) : [];
  const row = members.find(function (m) { return String(m.email || '').toLowerCase() === want; });
  if (row) {
    if (String(row.active).toLowerCase() === 'false') return null;   // ปิดสิทธิ์แล้ว
    return { email: String(email), name: row.name || fallbackName || email, memberId: row.memberId, role: row.role };
  }
  if (AUTH_ALLOW_UNLISTED_OWNER) return { email: String(email), name: fallbackName || email, memberId: String(email), role: 'owner' };
  return null;
}

// ลบ session ที่หมดอายุ/ถูกยกเลิกเกิน 7 วัน (ทำตอนล็อกอิน และเมื่อชีตเริ่มยาว)
function auth_purge_(sh, now) {
  const last = sh.getLastRow();
  if (last < 200) return;
  const rows = sh.getRange(2, 1, last - 1, AUTH_HEADERS.length).getValues();
  const grace = 7 * AUTH_DAY_MS;
  const keep = rows.filter(function (r) {
    if (r[6] && Number(r[6]) < now - grace) return false;
    if (Number(r[5]) < now - grace) return false;
    return true;
  });
  if (keep.length === rows.length) return;
  sh.getRange(2, 1, rows.length, AUTH_HEADERS.length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, AUTH_HEADERS.length).setValues(keep);
}
