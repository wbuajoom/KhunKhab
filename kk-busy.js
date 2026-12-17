/* คุณคาบ — บอกผู้ใช้ว่าระบบกำลังทำงาน (ใช้ร่วมกันทุกหน้า)
 * ใช้: วาง <script src="kk-busy.js"></script> ก่อน kk-nav.js
 * 1) แถบบาง ๆ ที่ขอบบนของจอ ขึ้นเมื่อมีคำสั่งไปเซิร์ฟเวอร์ค้างเกิน ~0.15 วินาที (ดัก fetch ให้เอง ไม่ต้องแก้โค้ดเดิม)
 * 2) kkPend(el, 'กำลังลบ…')  → แถว/การ์ดจางลง มีสปินเนอร์และข้อความ กดซ้ำไม่ได้;  kkPend(el, false) ยกเลิก
 * 3) kkBtn(btn, 'กำลังลบ…')   → ปุ่มเปลี่ยนข้อความ ปิดการกด คืนค่าด้วยฟังก์ชันที่ได้กลับมา
 */
(function () {
  if (window.kkPend) return;
  var css = document.createElement('style');
  css.textContent =
    '#kk-busybar{position:fixed;left:0;right:0;top:0;height:3px;z-index:100000;background:rgba(15,118,110,.18);opacity:0;transition:opacity .2s;pointer-events:none;overflow:hidden}' +
    '#kk-busybar.on{opacity:1}' +
    '#kk-busybar i{position:absolute;top:0;bottom:0;width:38%;background:#0F766E;border-radius:2px;animation:kkbusy 1.1s ease-in-out infinite}' +
    '@keyframes kkbusy{0%{left:-40%}100%{left:102%}}' +
    '@keyframes kkspin{to{transform:rotate(360deg)}}' +
    '[data-kk-pend]{position:relative;pointer-events:none;user-select:none}' +
    '[data-kk-pend]>*:not(.kk-pill){opacity:.45;transition:opacity .15s}' +
    '.kk-pill{position:absolute;right:12px;top:50%;transform:translateY(-50%);display:flex;align-items:center;gap:8px;padding:6px 14px 6px 10px;background:#fff;border:1px solid #CBD5E1;border-radius:999px;font:600 13px/1.2 "Noto Sans Thai",system-ui,sans-serif;color:#0F172A;box-shadow:0 1px 3px rgba(15,23,42,.08);z-index:2;white-space:nowrap}' +
    '.kk-pill::before{content:"";width:14px;height:14px;border:2px solid #CBD5E1;border-top-color:#0F766E;border-radius:50%;animation:kkspin .8s linear infinite;flex-shrink:0}' +
    '.kk-btnbusy{position:relative}' +
    '.kk-btnbusy::before{content:"";display:inline-block;width:14px;height:14px;margin-right:8px;vertical-align:-2px;border:2px solid currentColor;border-right-color:transparent;border-radius:50%;animation:kkspin .8s linear infinite}' +
    '@media (prefers-reduced-motion:reduce){#kk-busybar i{animation:none;left:0;width:100%;opacity:.7}[data-kk-pend]::before,.kk-btnbusy::before,.kk-pill::before{animation:none}}';
  document.head.appendChild(css);

  var bar, n = 0, showT = null, hideT = null, shownAt = 0;
  function ensure() {
    if (bar) return bar;
    bar = document.createElement('div'); bar.id = 'kk-busybar'; bar.setAttribute('aria-hidden', 'true'); bar.innerHTML = '<i></i>';
    (document.body || document.documentElement).appendChild(bar); return bar;
  }
  function start() {
    n++; clearTimeout(hideT);
    if (n === 1) showT = setTimeout(function () { ensure().classList.add('on'); shownAt = Date.now(); document.documentElement.setAttribute('aria-busy', 'true'); }, 150);
  }
  function done() {
    n = Math.max(0, n - 1);
    if (n) return;
    clearTimeout(showT);
    if (!bar || !bar.classList.contains('on')) { document.documentElement.removeAttribute('aria-busy'); return; }
    hideT = setTimeout(function () { bar.classList.remove('on'); document.documentElement.removeAttribute('aria-busy'); }, Math.max(0, 350 - (Date.now() - shownAt)));
  }
  var of = window.fetch;
  if (of) window.fetch = function (input) {
    var u = typeof input === 'string' ? input : (input && input.url) || '';
    if (u.indexOf('script.google.com') < 0 && u.indexOf('script.googleusercontent.com') < 0) return of.apply(this, arguments);
    start();
    var p = of.apply(this, arguments);
    p.then(done, done);
    return p;
  };

  /* แถว/การ์ดที่กำลังถูกดำเนินการ: ใส่ data-kk-pend="ข้อความ" (หรือเรียก kkPend) แล้วระบบเติมป้ายสปินเนอร์ให้เอง
   * หน้าที่วาด HTML ใหม่ทั้งก้อน (innerHTML) ใส่ attribute ในสตริงได้เลย */
  function sync() {
    var els = document.querySelectorAll('[data-kk-pend]');
    for (var i = 0; i < els.length; i++) {
      var e = els[i], t = e.getAttribute('data-kk-pend'), pill = null, k = e.children;
      for (var j = 0; j < k.length; j++) if (k[j].className === 'kk-pill') { pill = k[j]; break; }
      if (!pill) { pill = document.createElement('span'); pill.className = 'kk-pill'; pill.setAttribute('role', 'status'); e.appendChild(pill); }
      if (pill.textContent !== t) pill.textContent = t;
    }
    var old = document.querySelectorAll('.kk-pill');
    for (var m = 0; m < old.length; m++) if (!old[m].parentNode.hasAttribute('data-kk-pend')) old[m].remove();
  }
  if (window.MutationObserver) {
    var mo = new MutationObserver(function () { sync(); });
    var go = function () { mo.observe(document.documentElement, { childList: true, subtree: true, attributes: true, attributeFilter: ['data-kk-pend'] }); };
    if (document.documentElement) go();
  }
  window.kkPend = function (el, label) {
    if (!el) return;
    if (label === false) { el.removeAttribute('data-kk-pend'); el.removeAttribute('aria-busy'); sync(); return; }
    el.setAttribute('data-kk-pend', label || 'กำลังดำเนินการ…'); el.setAttribute('aria-busy', 'true'); sync();
  };
  /* ปุ่มที่กำลังทำงาน คืนฟังก์ชันสำหรับกลับเป็นปกติ */
  window.kkBtn = function (btn, label) {
    if (!btn) return function () {};
    var old = btn.textContent, was = btn.disabled;
    btn.disabled = true; btn.classList.add('kk-btnbusy'); btn.textContent = label || 'กำลังดำเนินการ…';
    return function () { btn.disabled = was; btn.classList.remove('kk-btnbusy'); btn.textContent = old; };
  };

  /* หน้ายืนยันของเรา (แทน confirm() ของเบราว์เซอร์) ระหว่างทำงานปุ่มจะเปลี่ยนเป็น "กำลังลบ…" และกดซ้ำไม่ได้
   * kkConfirm({ title, msg, okText, busyText, danger }, async function () { ...ทำงาน... return true/false })
   * ฟังก์ชันที่ส่งเข้าไปควรแจ้ง toast ผลลัพธ์เอง; หน้าต่างปิดเมื่อทำเสร็จ (คืนค่า true) ถ้าคืน false จะเปิดไว้ให้ลองใหม่ */
  window.kkConfirm = function (o, run) {
    o = o || {};
    var prev = document.activeElement;
    var bg = document.createElement('div');
    bg.style.cssText = 'position:fixed;inset:0;z-index:100001;background:rgba(15,23,42,.45);display:flex;align-items:center;justify-content:center;padding:16px';
    var bx = document.createElement('div');
    bx.setAttribute('role', 'alertdialog'); bx.setAttribute('aria-modal', 'true');
    bx.style.cssText = 'background:#fff;border-radius:12px;max-width:420px;width:100%;padding:20px;display:flex;flex-direction:column;gap:12px;box-shadow:0 10px 30px rgba(15,23,42,.25);font-family:"Noto Sans Thai",system-ui,sans-serif;color:#0F172A';
    var h = document.createElement('div'); h.style.cssText = 'font-size:17px;font-weight:700'; h.textContent = o.title || 'ยืนยัน';
    var m = document.createElement('div'); m.style.cssText = 'font-size:14.5px;line-height:1.6;color:#334155;white-space:pre-wrap'; m.textContent = o.msg || '';
    var row = document.createElement('div'); row.style.cssText = 'display:flex;gap:8px;justify-content:flex-end';
    var mk = function (t, bgc, fg, bd) { var b = document.createElement('button'); b.type = 'button'; b.textContent = t; b.style.cssText = 'min-height:44px;padding:0 18px;border-radius:10px;font:600 14.5px "Noto Sans Thai",system-ui,sans-serif;cursor:pointer;background:' + bgc + ';color:' + fg + ';border:1px solid ' + bd; return b; };
    var cancel = mk('ยกเลิก', '#fff', '#334155', '#CBD5E1');
    var ok = mk(o.okText || 'ยืนยัน', o.danger === false ? '#0F766E' : '#B91C1C', '#fff', o.danger === false ? '#0F766E' : '#B91C1C');
    row.appendChild(cancel); row.appendChild(ok); bx.appendChild(h); bx.appendChild(m); bx.appendChild(row); bg.appendChild(bx);
    var busy = false;
    function close() { document.removeEventListener('keydown', onKey, true); bg.remove(); if (prev && prev.focus) try { prev.focus(); } catch (e) {} }
    function onKey(e) { if (e.key === 'Escape' && !busy) close(); }
    cancel.onclick = function () { if (!busy) close(); };
    bg.onclick = function (e) { if (e.target === bg && !busy) close(); };
    ok.onclick = function () {
      if (busy) return; busy = true; cancel.disabled = true;
      var restore = window.kkBtn(ok, o.busyText || 'กำลังดำเนินการ…');
      Promise.resolve().then(run).then(function (r) { busy = false; if (r === false) { restore(); cancel.disabled = false; } else close(); },
        function () { busy = false; restore(); cancel.disabled = false; });
    };
    document.addEventListener('keydown', onKey, true);
    document.body.appendChild(bg); cancel.focus();
  };
})();
