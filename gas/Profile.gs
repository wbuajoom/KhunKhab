// Profile.gs — ค่าส่วนตัวของครูที่ตามไปทุกเครื่อง (ตอนนี้: ตัวละครครูในฉากห้องเรียนต้อนรับ)
//
// ครูเลือกตัวละครครั้งเดียว ระบบจำไว้ที่บัญชี ไม่ต้องเลือกซ้ำเมื่อเปิดจากเครื่องอื่น
//
// วิธีติดตั้ง
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Profile วางโค้ดนี้ทั้งไฟล์ (ใช้ getOrCreateSheet / sheetToObjects จาก Code.gs)
//  2. Code.gs ฟังก์ชัน routeModules_ เพิ่มหนึ่งบรรทัด (ต่อจากบรรทัดของ GM_ACTIONS):
//       if (typeof PROFILE_ACTIONS !== 'undefined' && PROFILE_ACTIONS.indexOf(action) >= 0) return profileApi(action, body, user);
//  3. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//     (ชีต UserPrefs จะถูกสร้างเองตอนมีคนบันทึกครั้งแรก — ไม่ต้อง migrate ไม่แตะชีตเดิม)
//
// ความเป็นส่วนตัว / ความปลอดภัย
//  - อ่าน/เขียนได้เฉพาะแถวของอีเมลที่ผ่าน verifyToken เท่านั้น (ไม่รับอีเมลจากหน้าเว็บ)
//  - ค่าถูกตรวจรูปแบบที่ฝั่งนี้ (แบบตัวละครต้องอยู่ในรายการ สีต้องเป็น #RRGGBB) ก่อนลงชีต ไม่เก็บข้อความอิสระ
//  - ไม่มีข้อมูลนักเรียน คะแนน หรือข้อมูลโรงเรียนอยู่ในค่านี้

const PROFILE_ACTIONS = ['getTeacherAvatar', 'saveTeacherAvatar'];
const PROFILE_SHEET = 'UserPrefs';
const PROFILE_HEADERS = ['email', 'key', 'value', 'updatedAt'];
const PROFILE_AVATAR_KEY = 'teacherAvatar';
const PROFILE_AVATAR_STYLES = ['f-bun', 'f-long', 'm-short', 'm-curly'];

function profileApi(action, body, user) {
  if (!user || !user.email) throw new Error('Unauthorized');
  if (action === 'getTeacherAvatar')  return prof_getAvatar_(user);
  if (action === 'saveTeacherAvatar') return prof_saveAvatar_(body, user);
  return { ok: false, error: 'Unknown action: ' + action };
}

function prof_getAvatar_(user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(PROFILE_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true, avatar: null };
  const row = prof_findRow_(sh, user.email);
  if (!row) return { ok: true, avatar: null };
  const raw = sh.getRange(row, 3).getValue();
  try { return { ok: true, avatar: prof_cleanAvatar_(JSON.parse(raw)) }; }
  catch (e) { return { ok: true, avatar: null }; }   // ค่าเสียให้ถือว่ายังไม่เคยเลือก
}

function prof_saveAvatar_(body, user) {
  const avatar = prof_cleanAvatar_(body && body.avatar);
  if (!avatar) return { ok: false, error: 'ข้อมูลตัวละครไม่ถูกต้อง' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = getOrCreateSheet(ss, PROFILE_SHEET, PROFILE_HEADERS);
    const row = prof_findRow_(sh, user.email);
    const value = JSON.stringify(avatar);
    const now = new Date().toISOString();
    if (row) sh.getRange(row, 3, 1, 2).setValues([[value, now]]);
    else sh.appendRow([String(user.email).toLowerCase(), PROFILE_AVATAR_KEY, value, now]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, avatar: avatar };
}

// หาเลขแถวของ (อีเมล, teacherAvatar) — อ่านคอลัมน์ A:B ครั้งเดียว ; คืน 0 ถ้าไม่พบ
function prof_findRow_(sh, email) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const want = String(email).toLowerCase();
  const keys = sh.getRange(2, 1, last - 1, 2).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).toLowerCase() === want && keys[i][1] === PROFILE_AVATAR_KEY) return i + 2;
  }
  return 0;
}

// ตรวจและทำความสะอาดค่าตัวละคร ; คืน null ถ้ารูปแบบไม่ถูกต้อง
function prof_cleanAvatar_(a) {
  if (!a || typeof a !== 'object') return null;
  const hex = function (v) { return typeof v === 'string' && /^#[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : null; };
  const style = PROFILE_AVATAR_STYLES.indexOf(a.style) >= 0 ? a.style : null;
  const skin = hex(a.skin), hair = hex(a.hair), shirt = hex(a.shirt);
  if (!style || !skin || !hair || !shirt) return null;
  const t = Number(a.t);
  return { style: style, skin: skin, hair: hair, shirt: shirt, glasses: a.glasses === true,
           t: isFinite(t) && t > 0 && t < 4102444800000 ? Math.floor(t) : 0 };
}
