/* คุณคาบ — จัดการการเข้าสู่ระบบฝั่งหน้าเว็บ (ใช้ร่วมกันทุกหน้า)
 * วาง <script src="kk-auth.js"></script> ใน <head> ก่อนสคริปต์ของหน้า
 *
 * - ดักทุก fetch ไปหลังบ้าน ถ้าตอบ Unauthorized (โทเค็นหมดอายุ/ถูกยกเลิก):
 *     • ไม่มีข้อมูลค้างบันทึก  → ล้างโทเค็นแล้วพาไป index.html?expired=1
 *     • มีข้อมูลค้างบันทึก     → ขึ้นแถบให้ล็อกอินซ้ำในหน้าเดิม งานที่กรอกไม่หาย
 *   หน้าที่มีข้อมูลค้างให้ประกาศ window.kkHasUnsaved = () => true/false
 * - kkAuth.login(credential): แลก Google ID token เป็น session token ของระบบ
 * - kkAuth.logout(): ยกเลิก session ที่หลังบ้านแล้วออกจากระบบ
 */
(function () {
  var API_URL = 'https://script.google.com/macros/s/AKfycbzzjcklOEs2uKhuV198lVSwkvC3qbQx5HLpF5MucP1rI4AVzLfDYCOna514md5Y5tLL/exec';
  var CLIENT_ID = '275550795528-l1ea3np27p8qfm0ls7mdc1tba2mct0dt.apps.googleusercontent.com';
  var origFetch = window.fetch.bind(window);
  var handling = false;

  function clearSession() {
    ['kk_token', 'kk_bootstrap', 'kk_overview'].forEach(function (k) {
      try { localStorage.removeItem(k); } catch (e) {}
    });
  }

  // แลก Google credential เป็น session token — คืนค่า {ok, error?}
  // หลังบ้านรุ่นเก่ายังไม่มี action login: ใช้ credential ตรง ๆ เหมือนเดิม (โหมดสำรอง)
  function login(credential) {
    var device = (navigator.userAgent || '').slice(0, 120);
    return origFetch(API_URL, {
      method: 'POST', headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify({ action: 'login', idToken: credential, device: device })
    }).then(function (r) { return r.json(); }).then(function (res) {
      if (res && res.ok && res.token) {
        localStorage.setItem('kk_token', res.token);
        if (res.user) {
          localStorage.setItem('kk_name', res.user.name || res.user.email || '');
          localStorage.setItem('kk_email', res.user.email || '');
        }
        return { ok: true };
      }
      if (res && res.error && res.error !== 'Unauthorized' && res.error.indexOf('Unknown action') < 0) {
        return { ok: false, error: res.error };       // หลังบ้านใหม่ปฏิเสธ (เช่น อีเมลไม่ได้รับเชิญ)
      }
      return legacy(credential);
    }).catch(function () { return legacy(credential); });
  }
  function legacy(credential) {
    localStorage.setItem('kk_token', credential);
    try {
      var p = JSON.parse(atob(credential.split('.')[1].replace(/-/g, '+').replace(/_/g, '/')));
      localStorage.setItem('kk_name', p.name || p.email || '');
      localStorage.setItem('kk_email', p.email || '');
    } catch (e) {}
    return { ok: true, legacy: true };
  }

  function logout() {
    var token = localStorage.getItem('kk_token');
    var done = function () { clearSession(); location.href = 'index.html'; };
    if (!token) return done();
    var t = setTimeout(done, 1500);
    origFetch(API_URL, {
      method: 'POST', headers: { 'Content-Type': 'text/plain' }, keepalive: true,
      body: JSON.stringify({ action: 'logout', token: token })
    }).then(function () { clearTimeout(t); done(); }, function () { clearTimeout(t); done(); });
  }

  /* ── แถบล็อกอินซ้ำ (กรณีมีข้อมูลค้างบันทึก) ── */
  function injectStyle() {
    if (document.getElementById('kk-auth-style')) return;
    var st = document.createElement('style');
    st.id = 'kk-auth-style';
    st.textContent = [
      '.kk-auth-bar{position:fixed;top:0;left:0;right:0;z-index:9000;background:#fffbeb;border-bottom:2px solid #f59e0b;color:#78350f;font-family:"Noto Sans Thai",system-ui,sans-serif;padding:12px 16px;display:flex;flex-wrap:wrap;align-items:center;gap:10px 16px;box-shadow:0 4px 16px rgba(15,23,42,.14)}',
      '.kk-auth-bar b{font-size:14px}',
      '.kk-auth-bar p{font-size:13px;line-height:1.5;flex:1;min-width:220px;margin:0}',
      '.kk-auth-bar .kk-auth-btn{min-height:40px;display:flex;align-items:center}',
      '.kk-auth-bar a{font-size:13px;font-weight:600;color:#92400e}',
      '.kk-auth-ok{background:#f0fdfa;border-bottom-color:#0d9488;color:#0f766e}'
    ].join('\n');
    document.head.appendChild(st);
  }
  function loadGsi(cb) {
    if (window.google && google.accounts && google.accounts.id) return cb();
    var s = document.createElement('script');
    s.src = 'https://accounts.google.com/gsi/client'; s.async = true; s.onload = cb;
    document.head.appendChild(s);
  }
  function showRelogin() {
    injectStyle();
    var bar = document.createElement('div');
    bar.className = 'kk-auth-bar'; bar.setAttribute('role', 'alert');
    bar.innerHTML = '<div style="flex:1;min-width:220px"><b>หมดอายุการเข้าสู่ระบบ</b>' +
      '<p style="margin:2px 0 0">ข้อมูลที่ยังไม่บันทึกยังอยู่ในหน้านี้ เข้าสู่ระบบอีกครั้ง แล้วกดบันทึกใหม่</p></div>' +
      '<div class="kk-auth-btn" id="kk-auth-btn"></div>' +
      '<a href="index.html?expired=1" onclick="localStorage.removeItem(\'kk_token\')">ไปหน้าเข้าสู่ระบบ</a>';
    document.body.appendChild(bar);
    loadGsi(function () {
      google.accounts.id.initialize({
        client_id: CLIENT_ID, ux_mode: 'popup',
        callback: function (resp) {
          login(resp.credential).then(function (r) {
            if (r.ok) {
              handling = false;
              bar.className = 'kk-auth-bar kk-auth-ok';
              bar.innerHTML = '<div><b>เข้าสู่ระบบแล้ว</b><p style="margin:2px 0 0">กดบันทึกอีกครั้งได้เลย</p></div>';
              setTimeout(function () { bar.remove(); }, 4000);
            } else {
              var p = bar.querySelector('p'); if (p) p.textContent = r.error || 'เข้าสู่ระบบไม่สำเร็จ';
            }
          });
        }
      });
      google.accounts.id.renderButton(document.getElementById('kk-auth-btn'),
        { theme: 'outline', size: 'large', text: 'signin_with', locale: 'th' });
    });
  }

  function onExpired() {
    if (handling) return;
    handling = true;
    var unsaved = false;
    try { unsaved = typeof window.kkHasUnsaved === 'function' && !!window.kkHasUnsaved(); } catch (e) {}
    if (unsaved) { clearSession(); showRelogin(); return; }
    clearSession();
    location.href = 'index.html?expired=1';
  }

  window.fetch = function (input, init) {
    var p = origFetch(input, init);
    var url = typeof input === 'string' ? input : (input && input.url) || '';
    if (url.indexOf('script.google.com') < 0) return p;
    return p.then(function (res) {
      try {
        res.clone().text().then(function (t) {
          if (t.length < 400 && t.indexOf('"Unauthorized"') >= 0 && localStorage.getItem('kk_token') !== null) onExpired();
          else if (t.length < 400 && t.indexOf('"Unauthorized"') >= 0 && handling) { /* รอผู้ใช้ล็อกอินซ้ำ */ }
        }).catch(function () {});
      } catch (e) {}
      return res;
    });
  };

  window.kkAuth = { login: login, logout: logout, clear: clearSession };
})();
