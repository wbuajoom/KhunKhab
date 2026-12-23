/* คุณคาบ — เลือกห้องอื่นของวิชาเดียวกัน และเพิ่มหมวดคะแนนให้หลายห้อง (ใช้ร่วม scorebook.html, section.html) */
(function () {
  var css = document.createElement('style');
  css.textContent =
    '.kk-rooms{font-size:13px}' +
    '.kk-rooms-title{font-size:12px;font-weight:700;color:#6B7280;margin-bottom:4px}' +
    '.kk-rooms-list{display:flex;flex-wrap:wrap;column-gap:16px}' +
    '.kk-rooms label{display:inline-flex;align-items:center;gap:8px;min-height:32px;margin:0;font-size:13px;font-weight:500;color:#111827;text-transform:none;letter-spacing:0;cursor:pointer;white-space:nowrap}' +
    '.kk-rooms input[type=checkbox]{flex:none;width:16px;height:16px;margin:0;padding:0;accent-color:#0D9488;cursor:pointer}';
  document.head.appendChild(css);

  function esc(s) {
    return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
  }

  // ห้องอื่นของวิชาเดียวกัน ภาคเรียนเดียวกัน
  window.kkSiblingRooms = function (sections, currentId) {
    var cur = (sections || []).find(function (s) { return s.courseSectionId === currentId; });
    if (!cur || !cur.subjectId) return [];
    return sections.filter(function (s) {
      return s.courseSectionId !== currentId && s.subjectId === cur.subjectId &&
        (s.semesterId || '') === (cur.semesterId || '') && s.status !== 'inactive';
    });
  };

  window.kkRenderRooms = function (box, rooms, title) {
    box.innerHTML = rooms.length ? '<div class="kk-rooms"><div class="kk-rooms-title">' + esc(title) + '</div><div class="kk-rooms-list">' +
      (rooms.length > 1 ? '<label><input type="checkbox" data-all>ทุกห้อง</label>' : '') +
      rooms.map(function (s) {
        return '<label><input type="checkbox" data-room value="' + esc(s.courseSectionId) + '" data-name="' + esc(s.sectionName || s.courseSectionId) + '">' + esc(s.sectionName || s.courseSectionId) + '</label>';
      }).join('') + '</div></div>' : '';
    box.onchange = function (e) {
      var all = box.querySelector('[data-all]'), each = Array.from(box.querySelectorAll('[data-room]'));
      if (e.target === all) each.forEach(function (c) { c.checked = all.checked; });
      else if (all) all.checked = each.every(function (c) { return c.checked; });
    };
  };

  window.kkCheckedRooms = function (box) {
    return Array.from(box.querySelectorAll('[data-room]:checked')).map(function (c) { return { id: c.value, name: c.dataset.name }; });
  };

  // เพิ่มหมวดให้ห้องที่เลือกทีละห้อง — ห้องที่มีหมวดชื่อเดียวกันแล้วจะข้าม (ไม่สร้างซ้ำ ไม่แก้น้ำหนักเดิม)
  window.kkAddCategoriesToRooms = async function (callAPI, rooms, cats, onProgress) {
    var out = { done: [], skipped: [], failed: [] };
    for (var i = 0; i < rooms.length; i++) {
      var room = rooms[i];
      if (onProgress) onProgress(i + 1, rooms.length);
      try {
        var book = await callAPI('getScorebook', { courseSectionId: room.id });
        if (!book.ok) { out.failed.push(room.name); continue; }
        var have = (book.categories || []).map(function (c) { return String(c.name).trim(); });
        var added = 0, bad = false;
        for (var j = 0; j < cats.length; j++) {
          if (have.indexOf(String(cats[j].name).trim()) >= 0) continue;
          var r = await callAPI('saveScoreCategory', { courseSectionId: room.id, name: cats[j].name, weight: Number(cats[j].weight) });
          if (r.ok) added++; else bad = true;
        }
        (bad ? out.failed : added ? out.done : out.skipped).push(room.name);
      } catch (e) { out.failed.push(room.name); }
    }
    return out;
  };

  window.kkRoomsSummary = function (out) {
    var parts = [];
    if (out.done.length) parts.push('เพิ่มให้ ' + out.done.join(', '));
    if (out.skipped.length) parts.push('มีอยู่แล้ว ' + out.skipped.join(', '));
    if (out.failed.length) parts.push('ไม่สำเร็จ ' + out.failed.join(', '));
    return parts.join(' · ');
  };
})();
