/* คุณคาบ — สลับลำดับข้อของข้อสอบหลายชุด (ใช้ร่วมกันระหว่าง exams.html และ exam-print.html)
   ชุด A = ลำดับเดิม; ชุด B–D = สลับลำดับข้อ "เฉพาะในกลุ่มข้อที่คะแนนเท่ากัน" ข้อที่ยกเลิกอยู่ที่เดิม
   ตำแหน่งข้อที่ n ของชุดนั้น = ข้อต้นฉบับ perm[n] ผลเหมือนกันทุกครั้ง (สุ่มจากรหัสข้อสอบ+ชุด) ตัวเลือกไม่ถูกสลับ */
(function (g) {
  function seedOf(str) { var h = 2166136261; for (var i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 16777619); } return h >>> 0; }
  function rng(seed) { var a = seed >>> 0; return function () { a = (a + 0x6D2B79F5) >>> 0; var t = a; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
  // items = [{pts, cancel}], verIdx = 0..3 → perm[] ความยาว = items.length
  g.kkExamPerm = function (examId, verIdx, items) {
    var n = items.length, perm = []; for (var i = 0; i < n; i++) perm.push(i);
    if (!verIdx) return perm;
    var groups = {};
    items.forEach(function (it, i) { if (it.cancel) return; var k = String(Number(it.pts) || 0); (groups[k] = groups[k] || []).push(i); });
    var rand = rng(seedOf(String(examId) + '|' + verIdx));
    Object.keys(groups).sort().forEach(function (k) {
      var pos = groups[k], src = pos.slice();
      for (var i = src.length - 1; i > 0; i--) { var j = Math.floor(rand() * (i + 1)); var t = src[i]; src[i] = src[j]; src[j] = t; }
      // กันกรณีสลับแล้วเหมือนเดิมทุกข้อ (กลุ่มเล็ก) — เลื่อนวนหนึ่งตำแหน่งเพื่อให้ต่างจากชุด A จริง
      if (src.length > 1 && src.every(function (v, i) { return v === pos[i]; })) src.push(src.shift());
      pos.forEach(function (p, i) { perm[p] = src[i]; });
    });
    return perm;
  };
})(typeof window !== 'undefined' ? window : globalThis);
