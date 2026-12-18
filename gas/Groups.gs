// Groups.gs — แบ่งกลุ่มนักเรียน: สุ่มทีม / จัดกลุ่มเก่ง-กลาง-อ่อน (รอบที่ 2 ของระบบจัดกลุ่ม)
//
// วิธีติดตั้ง:
//  1. Apps Script: เพิ่มไฟล์ใหม่ชื่อ Groups วางโค้ดนี้ทั้งไฟล์
//  2. Code.gs (doPost) เพิ่มบรรทัดนี้ ต่อจากบรรทัด LRN_ACTIONS:
//       if (GRP_ACTIONS.indexOf(action) >= 0)  return respond(groupsApi(action, body, user));
//  3. Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//  ไม่ต้อง migrate: ชีต StudentGroupSets / StudentGroupMembers สร้างเองตอนใช้ครั้งแรก
//
// แนวคิด
//  - 1 "ชุดการแบ่งกลุ่ม" (set) ต่อกลุ่มเรียน มีหลายกลุ่ม (group) แต่ละกลุ่มมีสมาชิก
//  - kind = team (สุ่มทีม) | ability (เก่ง/กลาง/อ่อน — ครูเห็นเท่านั้น ห้ามนำไปแสดงให้นักเรียน)
//  - previewGroups คำนวณอย่างเดียว ไม่เขียนชีต → สุ่มใหม่กี่ครั้งก็ได้ แล้วค่อยกดบันทึก (saveGroupSet)
//  - ระดับ (เก่ง/กลาง/อ่อน) คิดจากคะแนน: รวมทุกงานที่ "นับเข้าคะแนน" หรืองาน/ข้อสอบชิ้นเดียว (เช่น แบบทดสอบก่อนเรียน)
//    นักเรียนที่ยังไม่มีคะแนนในเกณฑ์ที่เลือกจะถูกจัดเป็น "กลาง" และมีธง noData ให้ครูเห็น

const GRP_ACTIONS = ['getGroupSets', 'getGroupSet', 'previewGroups', 'saveGroupSet', 'deleteGroupSet', 'getGroupScoring', 'saveGroupScores', 'getPresentNotes', 'savePresentNotes'];
const GRP_HEADERS = {
  StudentGroupSets: ['setId', 'courseSectionId', 'name', 'kind', 'note', 'config', 'createdBy', 'createdAt', 'updatedAt'],
  StudentGroupMembers: ['setId', 'groupNo', 'groupName', 'tier', 'studentId', 'sortOrder'],
  // คะแนนกลุ่ม: 1 แถวต่อ (ชุด, งาน, กลุ่ม) — adjust = JSON {studentId: คะแนนที่ปรับรายคน}, memberIds = JSON สมาชิกตอนบันทึก
  StudentGroupScores: ['setId', 'assignmentId', 'groupNo', 'groupScore', 'adjust', 'memberIds', 'updatedAt', 'updatedBy'],
  // โน้ตระหว่างนำเสนอ (ครูเห็นเท่านั้น): 1 แถวต่อ 1 โน้ต
  //  kind = text | ink   tag = note | ask | error | good   phase = pres | qa   atSec = วินาทีที่ผ่านไปในช่วงนั้น
  //  ink = ลายมือแบบย่อ (JSON ตัวเลขจำนวนเต็ม — ดู pnt_ink_)   asked = 1 เมื่อครูถามคำถามข้อนี้แล้ว (ช่วงถามตอบ)
  PresentationNotes: ['noteId', 'setId', 'groupNo', 'kind', 'tag', 'phase', 'atSec', 'text', 'ink', 'createdAt', 'updatedAt', 'updatedBy', 'asked']
};
const GRP_MAX_SETS = 50;        // ต่อกลุ่มเรียน
const GRP_MAX_GROUPS = 60;     // ทีมละ 1 คน (นำเสนอเดี่ยว) ต้องรองรับทั้งห้อง
const GRP_TIERS = ['high', 'mid', 'low'];
const GRP_TIER_NAME = { high: 'เก่ง', mid: 'กลาง', low: 'อ่อน' };

function groupsApi(action, body, user) {
  if (action === 'getGroupSets')  return grp_getSets_(body, user);
  if (action === 'getGroupSet')   return grp_getSet_(body, user);
  if (action === 'previewGroups') return grp_preview_(body, user);
  if (action === 'saveGroupSet')  return grp_withLock_(function () { return grp_save_(body, user); });
  if (action === 'deleteGroupSet') return grp_withLock_(function () { return grp_delete_(body, user); });
  if (action === 'getGroupScoring') return grp_getScoring_(body, user);
  if (action === 'saveGroupScores') return grp_withLock_(function () { return grp_saveScores_(body, user); });
  if (action === 'getPresentNotes') return pnt_get_(body, user);
  if (action === 'savePresentNotes') return grp_withLock_(function () { return pnt_save_(body, user); });
  throw new Error('Unknown action: ' + action);
}

// ─── ตัวช่วยพื้นฐาน ─────────────────────────────────────────
function grp_withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
var GRP_HDR_OK = {};
function grp_sheet_(ss, name) {
  const sh = getOrCreateSheet(ss, name, GRP_HEADERS[name]);
  if (!GRP_HDR_OK[name]) {
    const want = GRP_HEADERS[name];
    const have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
    const miss = want.filter(function (h) { return have.indexOf(h) < 0; });
    if (miss.length) {
      let col = have.length;
      while (col > 0 && have[col - 1] === '') col--;
      sh.getRange(1, col + 1, 1, miss.length).setValues([miss]);
    }
    GRP_HDR_OK[name] = true;
  }
  return sh;
}
function grp_rows_(ss, name) { return sheetToObjects(grp_sheet_(ss, name)); }
function grp_id_(p) { return p + '_' + Utilities.getUuid().replace(/-/g, '').substring(0, 12); }
function grp_cell_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function grp_txt_(v, max, label, required) {
  v = String(v == null ? '' : v).trim();
  if (required && !v) throw new Error('กรุณาใส่' + label);
  if (v.length > max) throw new Error(label + 'ยาวเกินไป (ไม่เกิน ' + max + ' ตัวอักษร)');
  return v;
}
function grp_on_(v) { return String(v).toLowerCase() !== 'false'; }
function grp_shuffle_(a) {
  a = a.slice();
  for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; }
  return a;
}
function grp_assert_(ss, secId, user) {
  if (!secId) throw new Error('courseSectionId required');
  const ct = sheetToObjects(ss.getSheetByName('CourseTeachers') ||
    getOrCreateSheet(ss, 'CourseTeachers', ['courseTeacherId', 'courseSectionId', 'memberId', 'role']));
  if (!userHasAccessToSection(ct, secId, user)) throw new Error('ไม่มีสิทธิ์เข้าถึงวิชานี้');
}
function grp_roster_(ss, secId) {
  const cs = sheetToObjects(ss.getSheetByName('CourseStudents') ||
    getOrCreateSheet(ss, 'CourseStudents', ['courseStudentId', 'courseSectionId', 'studentId', 'enrollmentId', 'studentNumber', 'active']));
  const stu = sheetToObjects(ss.getSheetByName('Students') ||
    getOrCreateSheet(ss, 'Students', ['studentId', 'schoolStudentId', 'firstName', 'lastName', 'nickname', 'gender', 'birthDate', 'phone', 'parentPhone', 'qrToken', 'active', 'createdAt']));
  const map = {}; stu.forEach(function (s) { map[s.studentId] = s; });
  const seen = {}, out = [];
  cs.forEach(function (r) {
    if (r.courseSectionId !== secId || String(r.active).toLowerCase() === 'false' || seen[r.studentId]) return;
    seen[r.studentId] = 1;
    const s = map[r.studentId] || {};
    out.push({
      studentId: r.studentId, studentNumber: String(r.studentNumber || ''),
      firstName: s.firstName || '', lastName: s.lastName || '', nickname: s.nickname || '', prefix: s.prefix || ''
    });
  });
  out.sort(function (a, b) { return Number(a.studentNumber) - Number(b.studentNumber); });
  return out;
}

// ─── คะแนน → เปอร์เซ็นต์ต่อคน ───────────────────────────────
// metric = { type:'total' } | { type:'assignment', assignmentId }
function grp_metric_(ss, secId, metric, roster) {
  metric = metric || { type: 'total' };
  const asg = sheetToObjects(ss.getSheetByName('Assignments') || getOrCreateSheet(ss, 'Assignments', ['assignmentId', 'courseSectionId', 'scoreCategoryId', 'title', 'maxScore', 'type', 'dueDate', 'createdAt', 'targetSections']))
    .filter(function (a) {
      if (a.courseSectionId === secId) return true;
      return parseTargetSections(a.targetSections, a.courseSectionId).indexOf(secId) >= 0;
    });
  const byAsg = {}; asg.forEach(function (a) { byAsg[a.assignmentId] = a; });
  let use, label;
  if (metric.type === 'assignment') {
    const a = byAsg[metric.assignmentId];
    if (!a) throw new Error('ไม่พบงานหรือข้อสอบนี้ในห้อง');
    use = [a]; label = a.title;
  } else {
    use = asg.filter(function (a) { return grp_on_(a.countScore); });
    label = 'คะแนนรวมทุกงานที่นับเข้าคะแนน';
  }
  use = use.filter(function (a) { return Number(a.maxScore) > 0; });
  const useSet = {}; use.forEach(function (a) { useSet[a.assignmentId] = a; });
  const sums = {};
  sheetToObjects(ss.getSheetByName('Scores') || getOrCreateSheet(ss, 'Scores', ['scoreId', 'assignmentId', 'studentId', 'score', 'updatedAt', 'updatedBy']))
    .forEach(function (r) {
      const a = useSet[r.assignmentId]; if (!a) return;
      if (r.score === '' || r.score == null) return;
      const v = Number(r.score); if (!isFinite(v)) return;
      const o = sums[r.studentId] || (sums[r.studentId] = { got: 0, max: 0 });
      o.got += v; o.max += Number(a.maxScore);
    });
  const byId = {}, noData = [];
  roster.forEach(function (s) {
    const o = sums[s.studentId];
    if (o && o.max > 0) byId[s.studentId] = Math.round(o.got / o.max * 1000) / 10;   // 1 ตำแหน่ง
    else { byId[s.studentId] = null; noData.push(s.studentId); }
  });
  return { label: label, byId: byId, noData: noData, assignmentCount: use.length };
}

// ─── แบ่งระดับ เก่ง/กลาง/อ่อน ──────────────────────────────
function grp_tiers_(ids, pct, tiers) {
  tiers = tiers || {};
  const method = tiers.method === 'cutoff' ? 'cutoff' : 'thirds';
  const res = {};
  const withData = ids.filter(function (id) { return pct[id] != null; });
  ids.forEach(function (id) { if (pct[id] == null) res[id] = 'mid'; });
  if (method === 'cutoff') {
    const hi = Number(tiers.high), lo = Number(tiers.low);
    const H = isFinite(hi) ? hi : 70, L = isFinite(lo) ? lo : 50;
    if (L > H) throw new Error('เกณฑ์ "อ่อน" ต้องไม่สูงกว่าเกณฑ์ "เก่ง"');
    withData.forEach(function (id) { res[id] = pct[id] >= H ? 'high' : pct[id] < L ? 'low' : 'mid'; });
  } else {
    const arr = grp_shuffle_(withData).sort(function (a, b) { return pct[b] - pct[a]; });   // เสมอกัน = สุ่มลำดับ
    const n = arr.length, h = Math.round(n / 3), l = Math.round(n / 3);
    arr.forEach(function (id, i) { res[id] = i < h ? 'high' : i >= n - l ? 'low' : 'mid'; });
  }
  return res;
}

// ─── สุ่มทีม ────────────────────────────────────────────────
// students: [{id, pct}]  K: จำนวนทีม  opts: { mix:'none'|'ability', locked:{id:groupNo}, avoid:{ 'a|b':1 } }
function grp_teams_(students, K, opts) {
  opts = opts || {};
  const n = students.length;
  const locked = opts.locked || {};
  const floorCap = Math.floor(n / K), ceilCap = Math.ceil(n / K);
  const numCeil = n % K;                       // 0 = ทุกทีมเท่ากัน
  const pinned = []; for (let g = 0; g < K; g++) pinned.push([]);
  const free = [];
  students.forEach(function (s) {
    const g = locked[s.id];
    if (g >= 1 && g <= K) pinned[g - 1].push(s); else free.push(s);
  });
  pinned.forEach(function (p) { if (p.length > ceilCap) throw new Error('ล็อกคนไว้ในทีมเดียวกันมากเกินไป (ทีมละไม่เกิน ' + ceilCap + ' คน)'); });
  const forced = [];
  if (numCeil > 0) pinned.forEach(function (p, g) { if (p.length === ceilCap) forced.push(g); });
  if (forced.length > numCeil) throw new Error('ล็อกคนไว้เต็มทีมมากเกินไป ลองลดจำนวนที่ล็อก');
  const known = students.filter(function (s) { return s.pct != null; });
  const avg = known.length ? known.reduce(function (a, s) { return a + s.pct; }, 0) / known.length : 50;
  const val = function (s) { return s.pct == null ? avg : s.pct; };

  const attempts = (opts.avoid && Object.keys(opts.avoid).length) || opts.mix === 'ability' ? 150 : 1;
  let best = null, bestScore = Infinity;
  for (let t = 0; t < attempts; t++) {
    // ความจุแต่ละทีม
    const cap = []; for (let g = 0; g < K; g++) cap.push(numCeil > 0 ? floorCap : ceilCap);
    if (numCeil > 0) {
      const chosen = {}; forced.forEach(function (g) { chosen[g] = 1; });
      const others = grp_shuffle_(Array.apply(null, Array(K)).map(function (_, i) { return i; }).filter(function (g) { return !chosen[g]; }));
      const need = numCeil - forced.length;
      for (let i = 0; i < need; i++) chosen[others[i]] = 1;
      Object.keys(chosen).forEach(function (g) { cap[g] = ceilCap; });
    }
    const teams = pinned.map(function (p) { return p.slice(); });
    const sum = teams.map(function (tm) { return tm.reduce(function (a, s) { return a + val(s); }, 0); });
    let order;
    if (opts.mix === 'ability') {
      const sorted = grp_shuffle_(free).sort(function (a, b) { return val(b) - val(a); });
      order = [];
      for (let i = 0; i < sorted.length; i += K) order = order.concat(grp_shuffle_(sorted.slice(i, i + K)));   // สุ่มในแต่ละแถบ
    } else order = grp_shuffle_(free);
    order.forEach(function (s) {
      let cand = [];
      for (let g = 0; g < K; g++) if (teams[g].length < cap[g]) cand.push(g);
      let pick;
      if (opts.mix === 'ability') {
        let lo = Infinity; cand.forEach(function (g) { if (sum[g] < lo) lo = sum[g]; });
        const ties = cand.filter(function (g) { return sum[g] <= lo + 1e-9; });
        pick = ties[Math.floor(Math.random() * ties.length)];
      } else pick = cand[Math.floor(Math.random() * cand.length)];
      teams[pick].push(s); sum[pick] += val(s);
    });
    // คะแนนความเหมาะสม: คู่ที่เคยอยู่ด้วยกันมาก่อน (หนักกว่า) + ความต่างของความแข็งแรงเฉลี่ยของทีม
    let score = 0;
    if (opts.avoid) teams.forEach(function (tm) {
      for (let i = 0; i < tm.length; i++) for (let j = i + 1; j < tm.length; j++) {
        const a = tm[i].id < tm[j].id ? tm[i].id + '|' + tm[j].id : tm[j].id + '|' + tm[i].id;
        if (opts.avoid[a]) score += 100;
      }
    });
    if (opts.mix === 'ability') {
      const means = teams.map(function (tm, g) { return tm.length ? sum[g] / tm.length : avg; });
      const mm = means.reduce(function (a, b) { return a + b; }, 0) / means.length;
      score += means.reduce(function (a, m) { return a + (m - mm) * (m - mm); }, 0);
    }
    if (score < bestScore) { bestScore = score; best = teams; if (score === 0) break; }
  }
  return best;
}

// ─── previewGroups ─────────────────────────────────────────
function grp_preview_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const secId = body.courseSectionId;
  grp_assert_(ss, secId, user);
  const roster = grp_roster_(ss, secId);
  const rmap = {}; roster.forEach(function (s) { rmap[s.studentId] = s; });
  let ids = roster.map(function (s) { return s.studentId; });
  if (Array.isArray(body.studentIds)) {
    const want = {}; body.studentIds.forEach(function (i) { want[String(i)] = 1; });
    ids = ids.filter(function (i) { return want[i]; });
  }
  if (ids.length < 2) throw new Error('ต้องมีนักเรียนอย่างน้อย 2 คนจึงจะแบ่งกลุ่มได้');
  const mode = body.mode === 'ability' ? 'ability' : 'team';
  const needMetric = mode === 'ability' || body.mix === 'ability' || body.withMetric === true;
  const metric = needMetric ? grp_metric_(ss, secId, body.metric, roster) : null;
  const pct = metric ? metric.byId : {};
  let groups = [];

  if (mode === 'ability') {
    const tier = grp_tiers_(ids, pct, body.tiers);
    GRP_TIERS.forEach(function (t, i) {
      groups.push({ groupNo: i + 1, name: GRP_TIER_NAME[t], tier: t, members: ids.filter(function (id) { return tier[id] === t; }) });
    });
  } else {
    let K = Number(body.teamCount);
    const size = Number(body.teamSize);
    if (!(K >= 1) && size >= 1) K = Math.ceil(ids.length / size);
    K = Math.floor(K);
    if (!(K >= 2)) throw new Error('กำหนดจำนวนทีม (อย่างน้อย 2) หรือจำนวนคนต่อทีม');
    if (K > GRP_MAX_GROUPS) throw new Error('แบ่งได้ไม่เกิน ' + GRP_MAX_GROUPS + ' ทีม');
    if (K > ids.length) throw new Error('จำนวนทีมมากกว่าจำนวนนักเรียน');
    const locked = {};
    (Array.isArray(body.locked) ? body.locked : []).forEach(function (l) {
      if (l && rmap[l.studentId] && ids.indexOf(l.studentId) >= 0) locked[l.studentId] = Math.floor(Number(l.groupNo));
    });
    let avoid = null;
    if (body.avoidSetId) {
      const st = grp_rows_(ss, 'StudentGroupSets').filter(function (r) { return r.setId === body.avoidSetId && r.courseSectionId === secId; })[0];
      if (st) {
        const byG = {};
        grp_rows_(ss, 'StudentGroupMembers').forEach(function (m) { if (m.setId === st.setId) (byG[m.groupNo] = byG[m.groupNo] || []).push(m.studentId); });
        avoid = {};
        Object.keys(byG).forEach(function (g) {
          const a = byG[g];
          for (let i = 0; i < a.length; i++) for (let j = i + 1; j < a.length; j++) avoid[a[i] < a[j] ? a[i] + '|' + a[j] : a[j] + '|' + a[i]] = 1;
        });
      }
    }
    const teams = grp_teams_(ids.map(function (id) { return { id: id, pct: pct[id] == null ? null : pct[id] }; }), K,
      { mix: body.mix === 'ability' ? 'ability' : 'none', locked: locked, avoid: avoid });
    // ทีมละ 1 คน (นำเสนอเดี่ยว): ใช้ชื่อเล่นนักเรียนเป็นชื่อทีม ชื่อซ้ำให้ต่อท้ายด้วยเลขที่
    const solo = K === ids.length;
    const base = teams.map(function (tm) { const s = solo ? rmap[tm[0].id] : null; return s ? String(s.nickname || s.firstName || '').trim() : ''; });
    const cnt = {}; base.forEach(function (n) { if (n) cnt[n] = (cnt[n] || 0) + 1; });
    teams.forEach(function (tm, g) {
      let name = 'ทีม ' + (g + 1);
      if (solo && base[g]) name = (cnt[base[g]] > 1 ? base[g] + ' (เลขที่ ' + rmap[tm[0].id].studentNumber + ')' : base[g]).substring(0, 40);
      groups.push({ groupNo: g + 1, name: name, tier: '', members: tm.map(function (s) { return s.id; }) });
    });
  }
  groups.forEach(function (g) {
    g.members.sort(function (a, b) { return Number(rmap[a].studentNumber) - Number(rmap[b].studentNumber); });
  });
  return {
    ok: true, kind: mode, groups: groups, students: roster,
    metric: metric ? { label: metric.label, byId: metric.byId, noData: metric.noData, assignmentCount: metric.assignmentCount } : null,
    sizes: groups.map(function (g) { return g.members.length; })
  };
}

// ─── บันทึก / อ่าน / ลบ ─────────────────────────────────────
function grp_save_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const secId = body.courseSectionId;
  grp_assert_(ss, secId, user);
  const name = grp_txt_(body.name, 60, 'ชื่อชุดกลุ่ม', true);
  const note = grp_txt_(body.note, 300, 'บันทึก', false);
  const kind = body.kind === 'ability' ? 'ability' : 'team';
  if (!Array.isArray(body.groups) || !body.groups.length) throw new Error('ไม่มีกลุ่มให้บันทึก');
  if (body.groups.length > GRP_MAX_GROUPS) throw new Error('บันทึกได้ไม่เกิน ' + GRP_MAX_GROUPS + ' กลุ่ม');
  const roster = grp_roster_(ss, secId);
  const inRoster = {}; roster.forEach(function (s) { inRoster[s.studentId] = 1; });
  const used = {}, noSeen = {}, rows = [];
  body.groups.forEach(function (g) {
    const no = Math.floor(Number(g.groupNo));
    if (!(no >= 1 && no <= GRP_MAX_GROUPS) || noSeen[no]) throw new Error('ลำดับกลุ่มไม่ถูกต้อง');
    noSeen[no] = 1;
    const gname = grp_txt_(g.name || ('กลุ่ม ' + no), 40, 'ชื่อกลุ่ม', true);
    const tier = GRP_TIERS.indexOf(g.tier) >= 0 ? g.tier : '';
    (Array.isArray(g.members) ? g.members : []).forEach(function (sid, mi) {
      sid = String(sid);
      if (!inRoster[sid]) throw new Error('มีนักเรียนที่ไม่ได้อยู่ในห้องนี้');
      if (used[sid]) throw new Error('มีนักเรียนอยู่ซ้ำหลายกลุ่ม');
      used[sid] = 1;
      rows.push([null, no, grp_cell_(gname), tier, sid, mi + 1]);
    });
    if (!(Array.isArray(g.members) && g.members.length)) rows.push([null, no, grp_cell_(gname), tier, '', 0]);   // กลุ่มว่างยังต้องคงอยู่
  });
  let cfg = '';
  try { cfg = JSON.stringify(body.config || {}); } catch (e) { cfg = ''; }
  if (cfg.length > 2000) cfg = '';
  const now = new Date().toISOString();
  const sets = grp_sheet_(ss, 'StudentGroupSets');
  const mem = grp_sheet_(ss, 'StudentGroupMembers');
  let setId = String(body.setId || '');
  if (setId) {
    const found = grp_findSet_(sets, setId);
    if (!found || found.obj.courseSectionId !== secId) throw new Error('ไม่พบชุดกลุ่มนี้');
    const H = found.h;
    sets.getRange(found.row, H.indexOf('name') + 1).setValue(grp_cell_(name));
    sets.getRange(found.row, H.indexOf('note') + 1).setValue(grp_cell_(note));
    sets.getRange(found.row, H.indexOf('config') + 1).setValue(cfg);
    sets.getRange(found.row, H.indexOf('updatedAt') + 1).setValue(now);
    grp_deleteWhere_(mem, function (m) { return m.setId === setId; });
  } else {
    const count = grp_rows_(ss, 'StudentGroupSets').filter(function (r) { return r.courseSectionId === secId; }).length;
    if (count >= GRP_MAX_SETS) throw new Error('มีชุดกลุ่มครบ ' + GRP_MAX_SETS + ' ชุดแล้ว ลบชุดเก่าก่อน');
    setId = grp_id_('grs');
    const h = sets.getRange(1, 1, 1, sets.getLastColumn()).getValues()[0].map(String);
    const rec = { setId: setId, courseSectionId: secId, name: grp_cell_(name), kind: kind, note: grp_cell_(note), config: cfg, createdBy: user.memberId || user.email || '', createdAt: now, updatedAt: now };
    sets.appendRow(h.map(function (k) { return rec[k] === undefined ? '' : rec[k]; }));
  }
  const mh = mem.getRange(1, 1, 1, mem.getLastColumn()).getValues()[0].map(String);
  const out = rows.map(function (r) {
    const rec = { setId: setId, groupNo: r[1], groupName: r[2], tier: r[3], studentId: r[4], sortOrder: r[5] };
    return mh.map(function (k) { return rec[k] === undefined ? '' : rec[k]; });
  });
  if (out.length) mem.getRange(mem.getLastRow() + 1, 1, out.length, mh.length).setValues(out);
  return { ok: true, setId: setId };
}
function grp_findSet_(sheet, setId) {
  const data = sheet.getDataRange().getValues();
  const h = data[0].map(String);
  const ix = h.indexOf('setId');
  for (let i = 1; i < data.length; i++) {
    if (data[i][ix] === setId) {
      const o = {}; h.forEach(function (k, j) { o[k] = data[i][j]; });
      return { row: i + 1, obj: o, h: h };
    }
  }
  return null;
}
function grp_deleteWhere_(sheet, pred) {
  const data = sheet.getDataRange().getValues();
  const h = data[0].map(String);
  for (let i = data.length - 1; i >= 1; i--) {
    const o = {}; h.forEach(function (k, j) { o[k] = data[i][j]; });
    if (pred(o)) sheet.deleteRow(i + 1);
  }
}
function grp_getSets_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const secId = body.courseSectionId;
  grp_assert_(ss, secId, user);
  const sets = grp_rows_(ss, 'StudentGroupSets').filter(function (r) { return r.courseSectionId === secId; });
  const ids = {}; sets.forEach(function (s) { ids[s.setId] = { groups: {}, members: 0 }; });
  grp_rows_(ss, 'StudentGroupMembers').forEach(function (m) {
    const o = ids[m.setId]; if (!o) return;
    o.groups[m.groupNo] = 1; if (m.studentId) o.members++;
  });
  const scoredBy = grp_scoredCount_(ss);
  const list = sets.map(function (s) {
    return { setId: s.setId, name: s.name, kind: s.kind, note: s.note, createdAt: s.createdAt, updatedAt: s.updatedAt || s.createdAt, groupCount: Object.keys(ids[s.setId].groups).length, memberCount: ids[s.setId].members, scoredCount: scoredBy[s.setId] || 0 };
  }).sort(function (a, b) { return String(b.updatedAt).localeCompare(String(a.updatedAt)); });
  return { ok: true, sets: list };
}
function grp_getSet_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const set = grp_rows_(ss, 'StudentGroupSets').filter(function (r) { return r.setId === body.setId; })[0];
  if (!set) throw new Error('ไม่พบชุดกลุ่มนี้');
  grp_assert_(ss, set.courseSectionId, user);
  const roster = grp_roster_(ss, set.courseSectionId);
  const inRoster = {}; roster.forEach(function (s) { inRoster[s.studentId] = 1; });
  const byG = {}; let removed = 0;
  grp_rows_(ss, 'StudentGroupMembers').filter(function (m) { return m.setId === set.setId; })
    .sort(function (a, b) { return Number(a.sortOrder) - Number(b.sortOrder); })
    .forEach(function (m) {
      const g = byG[m.groupNo] || (byG[m.groupNo] = { groupNo: Number(m.groupNo), name: m.groupName, tier: m.tier || '', members: [] });
      if (!m.studentId) return;
      if (inRoster[m.studentId]) g.members.push(m.studentId); else removed++;     // นักเรียนที่ถูกนำออกจากห้องแล้ว
    });
  const groups = Object.keys(byG).map(function (k) { return byG[k]; }).sort(function (a, b) { return a.groupNo - b.groupNo; });
  const placed = {}; groups.forEach(function (g) { g.members.forEach(function (i) { placed[i] = 1; }); });
  let config = {}; try { config = JSON.parse(set.config || '{}'); } catch (e) {}
  return {
    ok: true,
    set: { setId: set.setId, courseSectionId: set.courseSectionId, name: set.name, kind: set.kind, note: set.note, config: config, createdAt: set.createdAt, updatedAt: set.updatedAt },
    groups: groups, students: roster,
    unassigned: roster.filter(function (s) { return !placed[s.studentId]; }).map(function (s) { return s.studentId; }),
    removedCount: removed,
    scoredCount: grp_scoredCount_(ss)[set.setId] || 0
  };
}
function grp_delete_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sets = grp_sheet_(ss, 'StudentGroupSets');
  const found = grp_findSet_(sets, String(body.setId || ''));
  if (!found) throw new Error('ไม่พบชุดกลุ่มนี้');
  grp_assert_(ss, found.obj.courseSectionId, user);
  grp_deleteWhere_(grp_sheet_(ss, 'StudentGroupMembers'), function (m) { return m.setId === found.obj.setId; });
  // ลบเฉพาะบันทึกการให้คะแนนกลุ่ม คะแนนที่กระจายลงสมุดคะแนนแล้วยังอยู่ (ไม่แตะ Scores)
  grp_deleteWhere_(grp_sheet_(ss, 'StudentGroupScores'), function (m) { return m.setId === found.obj.setId; });
  sets.deleteRow(found.row);
  return { ok: true };
}

// ─── ให้คะแนนงานกลุ่ม (กรอกครั้งเดียว กระจายให้ทุกคนในกลุ่ม) ─────────────
// getGroupScoring  { setId, assignmentId? } → ชุด/กลุ่ม/สมาชิก + รายการงานที่เคยให้คะแนนกลุ่มของชุดนี้
//                                          + (ถ้าระบุงาน) saved {groupNo:{groupScore,adjust,memberIds}} และ scores {studentId: คะแนนในสมุดตอนนี้}
// saveGroupScores  { setId, assignmentId, groups:[{groupNo, score, adjust:{studentId: คะแนนรายคน}}] }
//   - score ว่าง = ข้ามกลุ่มนั้น (ไม่แตะคะแนนเดิม)
//   - สมาชิกทุกคนได้ score ของกลุ่ม ยกเว้นคนที่อยู่ใน adjust (คะแนนรายคนที่ครูปรับ)
//   - เขียนผ่าน saveScoresBatch เดิม จึงไปอยู่ในสมุดคะแนน/ผลการเรียนตามปกติ
//   - คนที่เคยอยู่กลุ่มนี้แต่ย้ายออกแล้ว ไม่ถูกแตะ (คะแนนเดิมคงอยู่) — คืนรายชื่อใน leftBehind ให้ครูตรวจ
function grp_scoredCount_(ss) {
  const seen = {}, out = {};
  grp_rows_(ss, 'StudentGroupScores').forEach(function (r) {
    const k = r.setId + '|' + r.assignmentId;
    if (seen[k]) return; seen[k] = 1; out[r.setId] = (out[r.setId] || 0) + 1;
  });
  return out;
}
function grp_asgOf_(ss, secId, assignmentId) {
  const asg = sheetToObjects(ss.getSheetByName('Assignments') ||
    getOrCreateSheet(ss, 'Assignments', ['assignmentId', 'courseSectionId', 'scoreCategoryId', 'title', 'maxScore', 'type', 'dueDate', 'createdAt', 'targetSections']));
  const a = asg.filter(function (x) { return x.assignmentId === assignmentId; })[0];
  if (!a) throw new Error('ไม่พบงานนี้');
  if (a.courseSectionId !== secId && parseTargetSections(a.targetSections, a.courseSectionId).indexOf(secId) < 0) throw new Error('งานนี้ไม่ได้อยู่ในห้องนี้');
  return a;
}
function grp_score_(v, max, label) {
  const n = Number(v);
  if (v === '' || v === null || !isFinite(n)) throw new Error(label + ' ต้องเป็นตัวเลข');
  if (n < 0 || n > max) throw new Error(label + ' ต้องอยู่ระหว่าง 0 ถึง ' + max);
  return Math.round(n * 100) / 100;
}
function grp_json_(v, fallback) { try { const o = JSON.parse(v); return o == null ? fallback : o; } catch (e) { return fallback; } }
function grp_getScoring_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const base = grp_getSet_({ setId: body.setId }, user);          // ตรวจสิทธิ์ + โหลดชุดให้แล้ว
  if (base.set.kind !== 'team') throw new Error('ให้คะแนนกลุ่มได้เฉพาะชุดทีม');
  const recs = grp_rows_(ss, 'StudentGroupScores').filter(function (r) { return r.setId === base.set.setId; });
  const asgAll = sheetToObjects(ss.getSheetByName('Assignments') || getOrCreateSheet(ss, 'Assignments', ['assignmentId', 'courseSectionId', 'scoreCategoryId', 'title', 'maxScore', 'type', 'dueDate', 'createdAt', 'targetSections']));
  const byA = {}; asgAll.forEach(function (a) { byA[a.assignmentId] = a; });
  const seen = {}, scored = [];
  recs.forEach(function (r) {
    const a = byA[r.assignmentId]; if (!a) return;                 // งานถูกลบไปแล้ว
    const o = seen[r.assignmentId] || (seen[r.assignmentId] = { assignmentId: r.assignmentId, title: a.title, maxScore: Number(a.maxScore) || 0, groupCount: 0, updatedAt: '' });
    o.groupCount++; if (String(r.updatedAt) > o.updatedAt) o.updatedAt = String(r.updatedAt);
  });
  Object.keys(seen).forEach(function (k) { scored.push(seen[k]); });
  scored.sort(function (a, b) { return String(b.updatedAt).localeCompare(String(a.updatedAt)); });
  const out = { ok: true, set: base.set, groups: base.groups, students: base.students, unassigned: base.unassigned, scored: scored };
  if (body.assignmentId) {
    const a = grp_asgOf_(ss, base.set.courseSectionId, body.assignmentId);
    out.assignment = { assignmentId: a.assignmentId, title: a.title, maxScore: Number(a.maxScore) || 0 };
    out.saved = {};
    recs.filter(function (r) { return r.assignmentId === a.assignmentId; }).forEach(function (r) {
      out.saved[r.groupNo] = { groupScore: Number(r.groupScore), adjust: grp_json_(r.adjust, {}), memberIds: grp_json_(r.memberIds, []), updatedAt: r.updatedAt };
    });
    const mine = {}; base.groups.forEach(function (g) { g.members.forEach(function (id) { mine[id] = 1; }); });
    Object.keys(out.saved).forEach(function (k) { (out.saved[k].memberIds || []).forEach(function (id) { mine[id] = 1; }); });
    out.scores = {};
    sheetToObjects(ss.getSheetByName('Scores') || getOrCreateSheet(ss, 'Scores', ['scoreId', 'assignmentId', 'studentId', 'score', 'updatedAt', 'updatedBy']))
      .forEach(function (r) {
        if (r.assignmentId !== a.assignmentId || !mine[r.studentId]) return;
        out.scores[r.studentId] = (r.score === '' || r.score == null) ? null : Number(r.score);
      });
  }
  return out;
}
function grp_saveScores_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const set = grp_rows_(ss, 'StudentGroupSets').filter(function (r) { return r.setId === String(body.setId || ''); })[0];
  if (!set) throw new Error('ไม่พบชุดกลุ่มนี้');
  grp_assert_(ss, set.courseSectionId, user);
  if (set.kind !== 'team') throw new Error('ให้คะแนนกลุ่มได้เฉพาะชุดทีม');
  const a = grp_asgOf_(ss, set.courseSectionId, String(body.assignmentId || ''));
  const max = Number(a.maxScore) || 0;
  if (!(max > 0)) throw new Error('งานนี้ไม่มีคะแนนเต็ม');
  if (!Array.isArray(body.groups) || !body.groups.length) throw new Error('ไม่มีคะแนนให้บันทึก');
  const roster = grp_roster_(ss, set.courseSectionId), inRoster = {};
  roster.forEach(function (s) { inRoster[s.studentId] = 1; });
  const byG = {};
  grp_rows_(ss, 'StudentGroupMembers').filter(function (m) { return m.setId === set.setId; }).forEach(function (m) {
    const g = byG[m.groupNo] || (byG[m.groupNo] = []);
    if (m.studentId && inRoster[m.studentId]) g.push(m.studentId);
  });
  const updates = [], recs = [], seenNo = {};
  body.groups.forEach(function (g) {
    const no = Math.floor(Number(g.groupNo));
    if (!byG[no]) throw new Error('ไม่พบกลุ่มที่ ' + no);
    if (seenNo[no]) throw new Error('ส่งกลุ่มที่ ' + no + ' ซ้ำ');
    seenNo[no] = 1;
    if (g.score === '' || g.score === null || g.score === undefined) return;       // ข้าม
    const gs = grp_score_(g.score, max, 'คะแนนกลุ่มที่ ' + no);
    const mem = byG[no], adj = {};
    Object.keys(g.adjust || {}).forEach(function (sid) {
      if (g.adjust[sid] === '' || g.adjust[sid] === null) return;
      if (mem.indexOf(sid) < 0) throw new Error('มีคนที่ไม่ได้อยู่ในกลุ่มที่ ' + no);
      const v = grp_score_(g.adjust[sid], max, 'คะแนนรายคน');
      if (v !== gs) adj[sid] = v;
    });
    mem.forEach(function (sid) { updates.push({ assignmentId: a.assignmentId, studentId: sid, score: Object.prototype.hasOwnProperty.call(adj, sid) ? adj[sid] : gs }); });
    recs.push({ no: no, gs: gs, adj: adj, mem: mem });
  });
  if (!recs.length) throw new Error('ยังไม่ได้กรอกคะแนนของกลุ่มใดเลย');
  const sheet = grp_sheet_(ss, 'StudentGroupScores');
  const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
  const data = sheet.getDataRange().getValues();
  const rowOf = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][h.indexOf('setId')] === set.setId && data[i][h.indexOf('assignmentId')] === a.assignmentId) rowOf[data[i][h.indexOf('groupNo')]] = i + 1;
  }
  const now = new Date().toISOString(), leftBehind = [], toAppend = [];
  recs.forEach(function (r) {
    const prevRow = rowOf[r.no];
    if (prevRow) {
      const old = grp_json_(data[prevRow - 1][h.indexOf('memberIds')], []);
      old.forEach(function (sid) { if (r.mem.indexOf(sid) < 0 && leftBehind.indexOf(sid) < 0) leftBehind.push(sid); });
    }
    const rec = { setId: set.setId, assignmentId: a.assignmentId, groupNo: r.no, groupScore: r.gs, adjust: JSON.stringify(r.adj), memberIds: JSON.stringify(r.mem), updatedAt: now, updatedBy: user.memberId || user.email || '' };
    const row = h.map(function (k) { return rec[k] === undefined ? '' : rec[k]; });
    if (prevRow) sheet.getRange(prevRow, 1, 1, h.length).setValues([row]); else toAppend.push(row);
  });
  if (toAppend.length) sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, h.length).setValues(toAppend);
  saveScoresBatch({ updates: updates }, user);                                     // กระจายลงสมุดคะแนนเดิม
  return { ok: true, groups: recs.length, students: updates.length, leftBehind: leftBehind };
}

// ─── โน้ตระหว่างนำเสนอ (รอบที่ 5) ───────────────────────────────
// ครูเท่านั้น: ผ่าน grp_assert_ (ต้องเป็นครูของวิชา) และไม่มี action ฝั่งนักเรียนที่อ่านชีตนี้
const PNT_TAGS = ['note', 'ask', 'error', 'good'];
const PNT_MAX_TEXT = 2000;
const PNT_MAX_INK = 45000;       // เซลล์ชีตเก็บได้ไม่เกิน 50,000 ตัวอักษร
const PNT_MAX_PER_REQ = 60;
const PNT_MAX_PER_SET = 1500;

function pnt_set_(ss, setId) {
  const set = grp_rows_(ss, 'StudentGroupSets').filter(function (r) { return r.setId === String(setId || ''); })[0];
  if (!set) throw new Error('ไม่พบชุดกลุ่มนี้');
  return set;
}
// ตรวจรูปแบบลายมือ: {"v":1,"w":W,"h":H,"s":[[style,x0,y0,dx,dy,...],...]} เป็นจำนวนเต็มทั้งหมด
function pnt_ink_(v) {
  v = String(v == null ? '' : v);
  if (!v) return '';
  if (v.length > PNT_MAX_INK) throw new Error('ลายมือยาวเกินไป ให้จดแยกเป็นหลายโน้ต');
  let o;
  try { o = JSON.parse(v); } catch (e) { throw new Error('ลายมือไม่ถูกต้อง'); }
  if (!o || o.v !== 1 || !Array.isArray(o.s) || o.s.length > 800) throw new Error('ลายมือไม่ถูกต้อง');
  for (let i = 0; i < o.s.length; i++) {
    const st = o.s[i];
    if (!Array.isArray(st) || st.length < 3 || st.length > 6000) throw new Error('ลายมือไม่ถูกต้อง');
    for (let j = 0; j < st.length; j++) if (typeof st[j] !== 'number' || st[j] % 1 !== 0) throw new Error('ลายมือไม่ถูกต้อง');
  }
  return JSON.stringify(o);
}
function pnt_get_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const set = pnt_set_(ss, body.setId);
  grp_assert_(ss, set.courseSectionId, user);
  const notes = grp_rows_(ss, 'PresentationNotes').filter(function (r) { return r.setId === set.setId; })
    .sort(function (a, b) { return String(a.createdAt).localeCompare(String(b.createdAt)); })
    .map(function (r) {
      return { noteId: r.noteId, groupNo: Number(r.groupNo), kind: r.kind, tag: r.tag, phase: r.phase, atSec: Number(r.atSec) || 0, text: r.text, ink: r.ink, createdAt: r.createdAt, asked: Number(r.asked) === 1 };
    });
  return { ok: true, notes: notes };
}
// body: { setId, notes:[{noteId, groupNo, kind, tag, phase, atSec, text, ink, createdAt}], deleted:[noteId] }
function pnt_save_(body, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const set = pnt_set_(ss, body.setId);
  grp_assert_(ss, set.courseSectionId, user);
  const notes = Array.isArray(body.notes) ? body.notes : [];
  const del = Array.isArray(body.deleted) ? body.deleted : [];
  if (notes.length + del.length > PNT_MAX_PER_REQ) throw new Error('ส่งโน้ตครั้งละไม่เกิน ' + PNT_MAX_PER_REQ + ' รายการ');
  const idOk = function (id) { return /^pn_[a-z0-9]{6,24}$/.test(String(id)); };
  const sheet = grp_sheet_(ss, 'PresentationNotes');
  const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
  const data = sheet.getDataRange().getValues();
  const iId = h.indexOf('noteId'), iSet = h.indexOf('setId');
  const rowOf = {}; let inSet = 0;
  for (let i = 1; i < data.length; i++) {
    rowOf[data[i][iId]] = i + 1;
    if (data[i][iSet] === set.setId) inSet++;
  }
  const now = new Date().toISOString(), who = user.memberId || user.email || '';
  const toAppend = [], toWrite = [], toDelete = [];
  notes.forEach(function (n) {
    if (!idOk(n.noteId)) throw new Error('รหัสโน้ตไม่ถูกต้อง');
    const kind = n.kind === 'ink' ? 'ink' : 'text';
    const text = grp_txt_(n.text, PNT_MAX_TEXT, 'โน้ต', false);
    const ink = kind === 'ink' ? pnt_ink_(n.ink) : '';
    if (kind === 'text' && !text) throw new Error('โน้ตว่างเปล่า');
    if (kind === 'ink' && !ink) throw new Error('ลายมือว่างเปล่า');
    const no = Math.floor(Number(n.groupNo));
    if (!(no >= 1 && no <= GRP_MAX_GROUPS)) throw new Error('หมายเลขกลุ่มไม่ถูกต้อง');
    const at = Math.max(0, Math.min(36000, Math.floor(Number(n.atSec) || 0)));
    const rec = {
      noteId: n.noteId, setId: set.setId, groupNo: no, kind: kind,
      tag: PNT_TAGS.indexOf(n.tag) >= 0 ? n.tag : 'note', phase: n.phase === 'qa' ? 'qa' : 'pres', atSec: at,
      asked: (n.asked === true || Number(n.asked) === 1) ? 1 : 0,
      text: grp_cell_(text), ink: ink, createdAt: String(n.createdAt || now).substring(0, 30), updatedAt: now, updatedBy: who
    };
    const row = rowOf[rec.noteId];
    if (row) {
      if (data[row - 1][iSet] !== set.setId) throw new Error('โน้ตนี้เป็นของชุดอื่น');
      toWrite.push({ row: row, vals: h.map(function (k) { return rec[k] === undefined ? '' : rec[k]; }) });
    } else toAppend.push(h.map(function (k) { return rec[k] === undefined ? '' : rec[k]; }));
  });
  del.forEach(function (id) {
    const row = rowOf[id];
    if (!row) return;                                    // ไม่มีในชีต = ลบไปแล้ว
    if (data[row - 1][iSet] !== set.setId) throw new Error('โน้ตนี้เป็นของชุดอื่น');
    toDelete.push(row);
  });
  if (inSet + toAppend.length > PNT_MAX_PER_SET) throw new Error('โน้ตของชุดนี้มากเกินไป (ไม่เกิน ' + PNT_MAX_PER_SET + ')');
  toWrite.forEach(function (w) { sheet.getRange(w.row, 1, 1, h.length).setValues([w.vals]); });
  if (toAppend.length) sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, h.length).setValues(toAppend);
  toDelete.sort(function (a, b) { return b - a; }).forEach(function (r) { sheet.deleteRow(r); });   // ลบจากล่างขึ้นบนไม่ให้เลขแถวเลื่อน
  return { ok: true, saved: notes.length, deleted: toDelete.length };
}
