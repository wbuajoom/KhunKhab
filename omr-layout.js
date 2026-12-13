// omr-layout.js — ผังกระดาษคำตอบ (หน่วย mm) ใช้ร่วมกันทั้งตอนพิมพ์และตอนอ่านภาพ ไม่แตะ DOM (ทดสอบด้วย Node ได้)
// ขนาด: A4 (สูงสุด 100 ข้อ) และ A5 (สูงสุด 42 ข้อ) — วงกลม/ระยะห่างเท่ากัน ต่างกันที่จำนวนคอลัมน์และตำแหน่งบล็อก
(function (root) {
  var LABELS = { thai: ['ก','ข','ค','ง','จ'], abc: ['A','B','C','D','E'], num: ['1','2','3','4','5'] };
  var R = 2.2;                                  // รัศมีวงกลม (วงกว้าง 4.4 มม.)
  var CFG = {
    A4: {
      page: { w: 210, h: 297 },
      fid: [[7,7],[195,7],[7,282],[195,282]],   // มุมซ้ายบนของสี่เหลี่ยมดำ 8x8 (ซ้ายบนมีจุดขาวกลาง)
      qr: { x: 164, y: 13, s: 23 },
      head: { x: 17, y: 21, fs: 6.2, y2: 27.5, y3: 32.5, max: 72 },
      fields: [[40,'ชื่อ-สกุล',17,118], [52,'ชั้น',17,62], [52,'เลขที่',70,118], [63.5,'วันที่สอบ',17,118]],
      id: { x0: 133, pitch: 9.5, boxY: 46, boxW: 8, boxH: 8, y0: 61.2, rowPitch: 5.35, titleY: 42 },
      ver: { x0: 62, y: 75.6, pitch: 9, label: 'ชุดข้อสอบ (ฝนวงกลม)', lx: 17, ly: 76.8 },
      ins: { x: 17, y: 87, w: 101, h: 20, lines: ['1. ใช้ดินสอ 2B ระบายให้เข้มเต็มวง  ฝนข้อละ 1 ตัวเลือก', '2. ต้องการเปลี่ยนคำตอบ ให้ลบรอยเดิมให้สะอาด', '3. ห้ามพับ ขีดเขียน หรือทำให้สี่เหลี่ยมดำที่มุมเสียหาย'] },
      ans: { y0: 125, rowPitch: 6.0, rows: 25, maxCols: 4, left: 17, right: 193, numW: 9, choicePitch: 6.6, headY: 119, titleY: 115.5 },
      foot: { x: 105, y: 290.5 }
    },
    A5: {
      page: { w: 148, h: 210 },
      fid: [[7,7],[133,7],[7,195],[133,195]],
      qr: { x: 108, y: 11, s: 20 },
      head: { x: 15, y: 21, fs: 5.4, y2: 26.5, y3: 31, max: 48 },
      fields: [[42,'ชื่อ-สกุล',15,86], [52,'ชั้น',15,48], [52,'เลขที่',54,86], [62,'วันที่สอบ',15,86]],
      id: { x0: 94, pitch: 9.5, boxY: 41, boxW: 8, boxH: 8, y0: 56.2, rowPitch: 5.2, titleY: 37 },
      ver: { x0: 56, y: 71.4, pitch: 8, label: 'ชุดข้อสอบ', lx: 15, ly: 72.6 },
      ins: { x: 15, y: 78, w: 71, h: 22, lines: ['1. ใช้ดินสอ 2B ระบายให้เข้มเต็มวง', '    ฝนข้อละ 1 ตัวเลือก', '2. ต้องการเปลี่ยนคำตอบ ให้ลบให้สะอาด', '3. ห้ามพับหรือทำให้สี่เหลี่ยมดำเสียหาย'] },
      ans: { y0: 116, rowPitch: 5.4, rows: 14, maxCols: 3, left: 12, right: 136, numW: 8, choicePitch: 6.6, headY: 110, titleY: 104.6 },
      foot: { x: 74, y: 206.5 }
    }
  };
  var SIZES = ['A4', 'A5'];
  function cfgOf(size) { return CFG[size] || CFG.A4; }
  function capacity(size) { var a = cfgOf(size).ans; return a.rows * a.maxCols; }

  // ข้อมูลใน QR มุมกระดาษ: KHUNKHAB:E:<examId>:<ขนาด> (ตัวอ่านใช้บอกว่าต้องใช้ผังขนาดไหน)
  function payload(examId, size) { return 'KHUNKHAB:E:' + examId + ':' + (CFG[size] ? size : 'A4'); }
  function parsePayload(s) {
    var m = /^KHUNKHAB:E:([^:]+)(?::(A4|A5))?$/.exec(String(s || '').trim());
    return m ? { examId: m[1], size: m[2] || 'A4' } : null;
  }

  // o: {size, itemCount, choiceCount, labelStyle, versions}
  function layout(o) {
    var size = CFG[o.size] ? o.size : 'A4', C = CFG[size], A = C.ans;
    var k = Math.max(2, Math.min(5, o.choiceCount || 4));
    var n = Math.max(1, Math.min(capacity(size), o.itemCount || 50));
    var labels = LABELS[o.labelStyle || 'thai'].slice(0, k);
    var cols = Math.ceil(n / A.rows);
    var blockW = A.numW + k * A.choicePitch;
    var span = A.right - A.left;
    // ล็อกคอลัมน์ไว้ที่เดิมเสมอ (คำนวณจากจำนวนคอลัมน์เต็ม) ชิดซ้าย — ข้อ 1 อยู่ตำแหน่งเดียวกันทุกแผ่น ที่ว่างเหลือด้านขวา
    var gap = Math.min(14, (span - A.maxCols * blockW) / (A.maxCols - 1));
    var startX = A.left;
    var L = { size: size, page: C.page, opt: { k: k, n: n, versions: o.versions || 1 }, labels: labels, cols: cols, blockW: blockW, gap: gap, blocks: [], bubbles: [], R: R };
    var I = C.id;
    for (var d = 0; d < 5; d++) for (var v = 0; v < 10; v++)
      L.bubbles.push({ kind: 'id', col: d, digit: v, x: I.x0 + d * I.pitch, y: I.y0 + v * I.rowPitch });
    for (var j = 0; L.opt.versions > 1 && j < L.opt.versions; j++) L.bubbles.push({ kind: 'ver', ver: j, x: C.ver.x0 + j * C.ver.pitch, y: C.ver.y });
    for (var i = 0; i < n; i++) {
      var c = Math.floor(i / A.rows), r = i % A.rows;
      var bx = startX + c * (blockW + gap);
      if (r === 0) L.blocks.push({ x: bx, firstItem: i + 1 });
      for (var q = 0; q < k; q++)
        L.bubbles.push({ kind: 'ans', item: i + 1, choice: q, x: bx + A.numW + (q + .5) * A.choicePitch, y: A.y0 + r * A.rowPitch, numX: bx + A.numW - 1.2 });
    }
    return L;
  }

  function esc(s) { return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
  function clip(s, max) { s = String(s || ''); return s.length > max ? s.slice(0, max - 1) + '…' : s; }

  // o: {examTitle, subject, qr:{n, d}}  qr.d = path ของโมดูลสีดำ (หน่วยโมดูล)
  function svg(L, o) {
    o = o || {};
    var C = cfgOf(L.size), P = C.page, f = [];
    var FONT = 'font-family="\'Noto Sans Thai\',\'Sarabun\',sans-serif"';
    f.push('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + P.w + ' ' + P.h + '" width="' + P.w + 'mm" height="' + P.h + 'mm" ' + FONT + '>');
    f.push('<rect width="' + P.w + '" height="' + P.h + '" fill="#fff"/>');
    C.fid.forEach(function (p, i) {
      f.push('<rect x="' + p[0] + '" y="' + p[1] + '" width="8" height="8" fill="#000"/>');
      if (i === 0) f.push('<circle cx="' + (p[0] + 4) + '" cy="' + (p[1] + 4) + '" r="1.5" fill="#fff"/>');
    });
    var H = C.head;
    f.push('<text x="' + H.x + '" y="' + H.y + '" font-size="' + H.fs + '" font-weight="700" fill="#111">กระดาษคำตอบ</text>');
    f.push('<text x="' + H.x + '" y="' + H.y2 + '" font-size="3.6" fill="#333">' + esc(clip(o.examTitle, H.max)) + '</text>');
    f.push('<text x="' + H.x + '" y="' + H.y3 + '" font-size="3" fill="#666">' + esc(clip(o.subject, H.max + 8)) + '</text>');
    var Q = C.qr;
    if (o.qr) f.push('<g transform="translate(' + Q.x + ',' + Q.y + ') scale(' + (Q.s / o.qr.n) + ')"><path d="' + o.qr.d + '" fill="#000" shape-rendering="crispEdges"/></g>');
    else f.push('<rect x="' + Q.x + '" y="' + Q.y + '" width="' + Q.s + '" height="' + Q.s + '" fill="none" stroke="#000"/>');
    f.push('<text x="' + (Q.x + Q.s / 2) + '" y="' + (Q.y + Q.s + 1.9) + '" font-size="1.9" fill="#777" text-anchor="middle">รหัสข้อสอบ</text>');
    // ช่องเขียน (ครูอ่านเอง)
    C.fields.forEach(function (l) {
      f.push('<text x="' + l[2] + '" y="' + l[0] + '" font-size="3.4" fill="#111">' + l[1] + '</text>');
      var tx = l[2] + l[1].length * 2.1 + 2;
      f.push('<line x1="' + tx + '" y1="' + (l[0] + 0.8) + '" x2="' + l[3] + '" y2="' + (l[0] + 0.8) + '" stroke="#555" stroke-width=".25" stroke-dasharray=".8 .8"/>');
    });
    if (L.opt.versions > 1) f.push('<text x="' + C.ver.lx + '" y="' + C.ver.ly + '" font-size="3.4" fill="#111">' + C.ver.label + '</text>');
    // คำชี้แจง
    var N = C.ins;
    f.push('<rect x="' + N.x + '" y="' + N.y + '" width="' + N.w + '" height="' + N.h + '" rx="1.5" fill="#f5f5f5" stroke="#bbb" stroke-width=".25"/>');
    f.push('<text x="' + (N.x + 3) + '" y="' + (N.y + 5) + '" font-size="3" font-weight="700" fill="#111">คำชี้แจง</text>');
    N.lines.forEach(function (t, i) { f.push('<text x="' + (N.x + 3) + '" y="' + (N.y + 9.2 + i * 3.7) + '" font-size="2.7" fill="#333" xml:space="preserve">' + esc(t) + '</text>'); });
    // เลขประจำตัว
    var I = C.id, cx0 = I.x0 + 2 * I.pitch;
    f.push('<text x="' + cx0 + '" y="' + I.titleY + '" font-size="3.4" font-weight="700" text-anchor="middle" fill="#111">เลขประจำตัวนักเรียน</text><text x="' + cx0 + '" y="' + (I.titleY + 2.6) + '" font-size="2.2" text-anchor="middle" fill="#666">เขียนตัวเลขในช่อง แล้วฝนวงกลมใต้ช่อง</text>');
    for (var d = 0; d < 5; d++) f.push('<rect x="' + (I.x0 + d * I.pitch - I.boxW / 2) + '" y="' + I.boxY + '" width="' + I.boxW + '" height="' + I.boxH + '" fill="none" stroke="#555" stroke-width=".3"/>');
    // แถบสีแถวคำตอบ (วาดก่อนวง)
    var A = C.ans;
    f.push('<text x="' + A.left + '" y="' + A.titleY + '" font-size="3.4" font-weight="700" fill="#111">คำตอบ</text>');
    L.blocks.forEach(function (bl) {
      var rows = Math.min(A.rows, L.opt.n - bl.firstItem + 1);
      for (var r = 0; r < rows; r++) if (Math.floor(r / 5) % 2 === 0) f.push('<rect x="' + (bl.x - .5) + '" y="' + (A.y0 + r * A.rowPitch - A.rowPitch / 2) + '" width="' + (L.blockW + 1) + '" height="' + A.rowPitch + '" fill="#f3f3f3"/>');
    });
    L.bubbles.forEach(function (bb) {
      var lab = bb.kind === 'id' ? String(bb.digit) : bb.kind === 'ver' ? 'ABCD'.charAt(bb.ver) : L.labels[bb.choice];
      f.push('<circle cx="' + bb.x.toFixed(2) + '" cy="' + bb.y.toFixed(2) + '" r="' + R + '" fill="#fff" stroke="#444" stroke-width=".3"/>');
      f.push('<text x="' + bb.x.toFixed(2) + '" y="' + (bb.y + 1).toFixed(2) + '" font-size="2.6" fill="#aaa" text-anchor="middle">' + lab + '</text>');
      if (bb.kind === 'ans' && bb.choice === 0) f.push('<text x="' + bb.numX.toFixed(2) + '" y="' + (bb.y + 1.2).toFixed(2) + '" font-size="3" font-weight="700" fill="#111" text-anchor="end">' + bb.item + '</text>');
    });
    L.blocks.forEach(function (bl) {
      for (var q = 0; q < L.opt.k; q++) f.push('<text x="' + (bl.x + A.numW + (q + .5) * A.choicePitch).toFixed(2) + '" y="' + A.headY + '" font-size="3.2" font-weight="700" fill="#111" text-anchor="middle">' + L.labels[q] + '</text>');
      f.push('<text x="' + (bl.x + A.numW - 1.2).toFixed(2) + '" y="' + A.headY + '" font-size="2.6" fill="#666" text-anchor="end">ข้อ</text>');
    });
    f.push('<text x="' + C.foot.x + '" y="' + C.foot.y + '" font-size="2.4" fill="#888" text-anchor="middle">KhunKhab · คุณคาบ · ตรวจด้วยกล้อง · ใช้ดินสอ 2B</text>');
    f.push('</svg>');
    return f.join('\n');
  }

  // path ของ QR (หน่วยโมดูล) จากอ็อบเจ็กต์ qrcode-generator ที่ make() แล้ว — มีโซนเงียบ 1 โมดูลรอบนอก
  function qrPath(qr) {
    var n = qr.getModuleCount(), d = [], q = 1;
    for (var r = 0; r < n; r++) for (var c = 0; c < n; c++) if (qr.isDark(r, c)) d.push('M' + (c + q) + ' ' + (r + q) + 'h1v1h-1z');
    return { n: n + 2 * q, d: d.join('') };
  }

  var api = { CFG: CFG, SIZES: SIZES, LABELS: LABELS, R: R, capacity: capacity, payload: payload, parsePayload: parsePayload, layout: layout, svg: svg, qrPath: qrPath };
  if (typeof module !== 'undefined') module.exports = api; else root.OMRLayout = api;
})(this);
