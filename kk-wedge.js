/* kk-wedge.js — รับสัญญาณจากเครื่องอ่าน QR/บาร์โค้ด USB (ทำตัวเป็นคีย์บอร์ด)
 *
 * ปัญหาที่แก้:
 *  - ต้องวางเคอร์เซอร์ในช่องก่อนถึงจะรับได้ → ฟังทั้งหน้า ไม่ต้องคลิกช่องใด
 *  - แป้นพิมพ์ภาษาไทย/ภาษาอื่นทำให้ตัวอักษรเพี้ยน → อ่านจากตำแหน่งปุ่ม (event.code) ไม่ใช่ตัวอักษรที่ได้
 *  - ตัวอักษรที่หลุดเข้าช่องที่โฟกัสอยู่ → คืนค่าเดิมของช่องให้หลังรับ QR
 *
 * ใช้: kkWedge.on(function (text) { ... });   // text ขึ้นต้น "KHUNKHAB:" เสมอ
 * ตัวสแกนส่งอักขระเร็วมาก (< ~40 ms/ตัว) แล้วปิดด้วย Enter หรือ Tab; ถ้าไม่มีตัวปิดจะรับเองเมื่อหยุดส่ง 180 ms
 */
(function () {
  'use strict';
  if (window.kkWedge) return;
  var PREFIX = 'KHUNKHAB:', MIN_LEN = 12, GAP_RESET = 150, FAST_MS = 45, IDLE_FLUSH = 180;
  var handlers = [], buf = '', lastT = 0, fast = false, startEl = null, startVal = null, idleT = null, toastT = null;

  var PUNCT = { Minus: ['-', '_'], Semicolon: [';', ':'], Slash: ['/', '?'], Period: ['.', '>'], Comma: [',', '<'], Equal: ['=', '+'], Backslash: ['\\', '|'], Quote: ["'", '"'], Backquote: ['`', '~'], BracketLeft: ['[', '{'], BracketRight: [']', '}'], Space: [' ', ' '] };
  var NUMSYM = { NumpadSubtract: '-', NumpadDecimal: '.', NumpadDivide: '/', NumpadMultiply: '*', NumpadAdd: '+' };
  var SHIFT_DIGIT = [')', '!', '@', '#', '$', '%', '^', '&', '*', '('];
  var MODS = { ShiftLeft: 1, ShiftRight: 1, CapsLock: 1, ControlLeft: 1, ControlRight: 1, AltLeft: 1, AltRight: 1, MetaLeft: 1, MetaRight: 1, NumLock: 1, ContextMenu: 1, AltGraph: 1 };

  function charOf(e) {
    var c = e.code || '', m;
    if ((m = /^Key([A-Z])$/.exec(c))) {
      var up = !!e.shiftKey !== !!(e.getModifierState && e.getModifierState('CapsLock'));
      return up ? m[1] : m[1].toLowerCase();
    }
    if ((m = /^Digit([0-9])$/.exec(c))) return e.shiftKey ? SHIFT_DIGIT[+m[1]] : m[1];
    if ((m = /^Numpad([0-9])$/.exec(c))) return m[1];
    if (NUMSYM[c]) return NUMSYM[c];
    if (PUNCT[c]) return PUNCT[c][e.shiftKey ? 1 : 0];
    return null;
  }
  function reset() { buf = ''; fast = false; startEl = null; startVal = null; clearTimeout(idleT); }
  function say(msg, bad) {
    var t = document.getElementById('kk-wedge-toast');
    if (!t) {
      t = document.createElement('div'); t.id = 'kk-wedge-toast'; t.setAttribute('role', 'status'); t.setAttribute('aria-live', 'polite');
      t.style.cssText = 'position:fixed;right:16px;top:72px;z-index:2147483000;max-width:min(92vw,340px);padding:9px 14px;border-radius:10px;font:600 13px/1.4 "Noto Sans Thai",system-ui,sans-serif;color:#fff;box-shadow:0 6px 20px rgba(0,0,0,.25);pointer-events:none;transition:opacity .15s';
      document.body.appendChild(t);
    }
    t.textContent = msg; t.style.background = bad ? '#b91c1c' : '#0f766e'; t.style.opacity = '1';
    clearTimeout(toastT); toastT = setTimeout(function () { t.style.opacity = '0'; }, bad ? 2800 : 1400);
  }
  function restoreField() {
    if (startEl && startVal !== null && 'value' in startEl && startEl.value !== startVal) {
      startEl.value = startVal;
      try { startEl.dispatchEvent(new Event('input', { bubbles: true })); } catch (e) {}
    }
  }
  function accept(text) {
    var ok = text.indexOf(PREFIX) === 0 && text.length >= MIN_LEN && /^KHUNKHAB:[A-Za-z0-9_:\-]+$/.test(text);
    restoreField(); reset();
    if (!ok) { say('เครื่องอ่านส่งข้อมูลที่ไม่ใช่ QR ของคุณคาบ', true); return false; }
    say('รับสัญญาณจากเครื่องอ่าน QR');
    handlers.forEach(function (h) { try { h(text); } catch (err) { if (window.console) console.error(err); } });
    return true;
  }
  function onKey(e) {
    if (e.ctrlKey || e.altKey || e.metaKey || e.isComposing && !e.code) return;
    var now = performance.now();
    if (e.key === 'Enter' || e.key === 'Tab') {
      if (buf.length >= 6 && fast) { e.preventDefault(); e.stopImmediatePropagation(); accept(buf); return; }
      reset(); return;
    }
    if (MODS[e.code]) return;
    var ch = charOf(e);
    if (ch === null) { reset(); return; }
    if (buf && now - lastT > GAP_RESET) reset();
    if (!buf) { startEl = document.activeElement; startVal = (startEl && 'value' in startEl) ? startEl.value : null; }
    else if (now - lastT < FAST_MS) fast = true;
    buf += ch; lastT = now;
    if (fast || buf.indexOf(PREFIX) === 0 && buf.length > PREFIX.length) { e.preventDefault(); e.stopImmediatePropagation(); }
    clearTimeout(idleT);
    if (fast && buf.indexOf(PREFIX) === 0) idleT = setTimeout(function () { if (buf.length >= MIN_LEN) accept(buf); else reset(); }, IDLE_FLUSH);
  }
  window.addEventListener('keydown', onKey, true);
  window.kkWedge = { on: function (fn) { if (typeof fn === 'function') handlers.push(fn); }, _charOf: charOf };
})();
