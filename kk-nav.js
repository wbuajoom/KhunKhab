/* คุณคาบ — แถบเมนูหลักที่ใช้ร่วมกันทุกหน้า
 * ใช้: วาง <script src="kk-nav.js"></script> ต่อจาก <body> ทันที
 * ระบุเมนูที่เน้นเองได้ด้วย data-active="today|courses|students|scores|worksheets|exams|grades"
 * ปกติจะดูจากชื่อไฟล์ของหน้าให้เอง
 */
(function () {
  var self = document.currentScript;

  var I = {
    today:   '<path d="M8 2v4"/><path d="M16 2v4"/><rect width="18" height="18" x="3" y="4" rx="2"/><path d="M3 10h18"/><path d="m9 16 2 2 4-4"/>',
    courses: '<path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"/><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"/><path d="M6 8h2"/><path d="M6 12h2"/><path d="M16 8h2"/><path d="M16 12h2"/>',
    students:'<path d="M18 21a8 8 0 0 0-16 0"/><circle cx="10" cy="8" r="5"/><path d="M22 20c0-3.37-2-6.5-4-8a5 5 0 0 0-.45-8.3"/>',
    scores:  '<circle cx="10" cy="8" r="4"/><path d="M10.3 15H7a4 4 0 0 0-4 4v1"/><path d="m15.2 11.3 1.3 2.6 2.9.4-2.1 2 .5 2.9-2.6-1.4-2.6 1.4.5-2.9-2.1-2 2.9-.4Z"/>',
    worksheets:'<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M8 13h8"/><path d="M8 17h8"/>',
    exams:   '<rect width="8" height="4" x="8" y="2" rx="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="m9 14 2 2 4-4"/>',
    games:   '<line x1="6" x2="10" y1="11" y2="11"/><line x1="8" x2="8" y1="9" y2="13"/><line x1="15" x2="15.01" y1="12" y2="12"/><line x1="18" x2="18.01" y1="10" y2="10"/><path d="M17.32 5H6.68a4 4 0 0 0-3.978 3.59c-.006.052-.01.101-.017.152C2.604 9.416 2 14.456 2 16a3 3 0 0 0 3 3c1 0 1.5-.5 2-1l1.414-1.414A2 2 0 0 1 9.828 16h4.344a2 2 0 0 1 1.414.586L17 18c.5.5 1 1 2 1a3 3 0 0 0 3-3c0-1.545-.604-6.584-.685-7.258-.007-.05-.011-.1-.017-.151A4 4 0 0 0 17.32 5z"/>',
    grades:  '<circle cx="12" cy="8" r="6"/><path d="M15.477 12.89 17 22l-5-3-5 3 1.523-9.11"/>',
    scan:    '<rect x="3" y="3" width="5" height="5" rx="1"/><rect x="16" y="3" width="5" height="5" rx="1"/><rect x="3" y="16" width="5" height="5" rx="1"/><path d="M21 16h-3a2 2 0 0 0-2 2v3"/><path d="M21 21v.01"/><path d="M12 7v3a2 2 0 0 1-2 2H7"/><path d="M3 12h.01"/><path d="M12 3h.01"/><path d="M12 16v.01"/><path d="M16 12h1"/><path d="M21 12v.01"/><path d="M12 21v-1"/>',
    more:    '<line x1="4" y1="8" x2="20" y2="8"/><line x1="4" y1="16" x2="20" y2="16"/>',
    settings:'<circle cx="12" cy="12" r="3"/><path d="M19.07 4.93l-1.41 1.41M4.93 19.07l-1.41 1.41M4.93 4.93l1.41 1.41M19.07 19.07l-1.41-1.41M2 12h2M20 12h2M12 2v2M12 20v2"/>',
    logout:  '<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/>'
  };
  function svg(k) {
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + I[k] + '</svg>';
  }

  var TOP = [
    { k: 'today',    href: 'dashboard.html', t: 'วันนี้' },
    { k: 'courses',  href: 'courses.html',   t: 'รายวิชา' },
    { k: 'students', href: 'students.html',  t: 'นักเรียน' },
    { k: 'scores',   href: 'scorebook.html', t: 'งาน &amp; คะแนน' },
    { k: 'worksheets', href: 'worksheets.html', t: 'ใบงาน' },
    { k: 'exams',    href: 'exams.html',     t: 'ข้อสอบ' },
    { k: 'grades',   href: 'grades.html',    t: 'ผลการเรียน' },
    { k: 'games',    href: 'games.html',     t: 'เกม' }
  ];
  var MORE = [
    { k: 'scores',   href: 'scorebook.html', t: 'งาน &amp; คะแนน' },
    { k: 'worksheets', href: 'worksheets.html', t: 'ใบงาน' },
    { k: 'exams',    href: 'exams.html',     t: 'ข้อสอบ' },
    { k: 'grades',   href: 'grades.html',    t: 'ผลการเรียน' },
    { k: 'games',    href: 'games.html',     t: 'เกม' },
    { k: 'settings', href: 'setup.html',     t: 'ตั้งค่า' }
  ];

  var file = (location.pathname.split('/').pop() || 'index.html').toLowerCase();
  var FILE_ACTIVE = {
    'dashboard.html': 'today', 'section.html': 'today', 'picker.html': 'today', 'groups.html': 'today', 'group-score.html': 'today', 'present.html': 'today', 'games.html': 'games', 'game-live.html': 'games', 'noise.html': 'games', 'timer.html': 'games',
    'attendance.html': 'today', 'attendance-history.html': 'today',
    'courses.html': 'courses', 'setup.html': 'settings', 'students.html': 'students',
    'scorebook.html': 'scores', 'worksheets.html': 'worksheets', 'worksheet-check.html': 'worksheets', 'exams.html': 'exams', 'grades.html': 'grades'
  };
  var active = (self && self.getAttribute('data-active')) || FILE_ACTIVE[file] || '';
  var bottomActive = file === 'attendance.html' ? 'scan'
    : (active === 'scores' || active === 'worksheets' || active === 'exams' || active === 'grades' || active === 'games' || active === 'settings') ? 'more' : active;

  var css = [
    ':root{--kk-nav-h:52px;--kk-bnav-h:84px}',
    '.kk-topnav,.kk-bnav,.kk-more{font-family:"Noto Sans Thai",system-ui,sans-serif;-webkit-tap-highlight-color:transparent}',
    '.kk-topnav{position:sticky;top:0;z-index:80;background:#fff;border-bottom:1px solid #e2e8f0;display:flex;align-items:center;gap:10px;padding:0 16px;height:var(--kk-nav-h);box-sizing:border-box}',
    '.kk-brand{display:flex;align-items:center;gap:7px;font-size:15px;font-weight:800;color:#0f766e;letter-spacing:-.01em;text-decoration:none;white-space:nowrap}',
    '.kk-brand img{width:32px;height:auto;display:block}',
    '.kk-links{display:flex;gap:2px;flex:1}',
    '.kk-link{display:flex;align-items:center;gap:5px;padding:6px 10px;border-radius:7px;font-size:12px;font-weight:600;color:#64748b;text-decoration:none;transition:all 150ms ease;white-space:nowrap}',
    '.kk-link:hover{background:#f1f5f9;color:#334155}',
    '.kk-link.active{background:#f0fdfa;color:#0f766e}',
    '.kk-link svg{width:14px;height:14px}',
    '.kk-right{display:flex;align-items:center;gap:4px;margin-left:auto}',
    '.kk-icon{display:flex;align-items:center;justify-content:center;width:34px;height:34px;border-radius:8px;color:#64748b;transition:all 150ms ease;text-decoration:none;border:none;background:none;cursor:pointer;padding:0}',
    '.kk-icon:hover{background:#f1f5f9;color:#334155}',
    '.kk-icon.out:hover{background:#fee2e2;color:#ef4444}',
    '.kk-icon svg{width:18px;height:18px}',
    '.kk-bnav{display:none;position:fixed;left:12px;right:12px;bottom:calc(12px + env(safe-area-inset-bottom,0px));max-width:520px;margin:0 auto;z-index:80;background:rgba(255,255,255,.96);-webkit-backdrop-filter:blur(12px);backdrop-filter:blur(12px);border:1px solid #e2e8f0;border-radius:32px;box-shadow:0 10px 30px rgba(15,23,42,.16)}',
    '.kk-bnav nav{display:flex;justify-content:space-between;align-items:center;gap:2px;height:64px;padding:0 8px;box-sizing:border-box}',
    '.kk-b{flex:1 1 0;min-width:0;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;height:48px;padding:0 2px;border-radius:24px;font-size:10px;font-weight:600;font-family:inherit;color:#64748b;text-decoration:none;transition:color 150ms ease,background-color 150ms ease;border:none;background:none;cursor:pointer}',
    '.kk-b svg{width:22px;height:22px;flex:none}',
    '.kk-b span{display:block;white-space:nowrap;line-height:1.25}',
    '.kk-b:not(.active):hover{color:#0d9488}',
    '.kk-b:focus-visible{outline:2px solid #0f766e;outline-offset:2px}',
    '.kk-b.active{flex:0 0 auto;flex-direction:row;gap:7px;height:44px;padding:0 16px;background:#0f766e;color:#fff;font-size:13px;font-weight:700}',
    '.kk-b.active span{overflow:hidden;max-width:96px;animation:kk-b-in 220ms ease both}',
    '@keyframes kk-b-in{from{max-width:0;opacity:0}to{max-width:96px;opacity:1}}',
    '@media (max-width:359px){.kk-b.active{padding:0 12px;gap:5px;font-size:12px}.kk-bnav{left:8px;right:8px}}',
    '@media (prefers-reduced-motion:reduce){.kk-b.active span{animation:none}}',
    '.kk-more-bg{display:none;position:fixed;inset:0;z-index:84}',
    '.kk-more{display:none;position:fixed;right:12px;bottom:calc(var(--kk-bnav-h) + env(safe-area-inset-bottom,0px) - 2px);z-index:85;min-width:190px;background:#fff;border:1px solid #e2e8f0;border-radius:16px;box-shadow:0 8px 28px rgba(15,23,42,.16);padding:6px}',
    '.kk-more.open,.kk-more-bg.open{display:block}',
    '.kk-more a,.kk-more button{display:flex;align-items:center;gap:10px;width:100%;padding:11px 12px;border-radius:8px;font-size:14px;font-weight:600;font-family:inherit;color:#334155;text-decoration:none;border:none;background:none;cursor:pointer;text-align:left}',
    '.kk-more a:hover,.kk-more button:hover{background:#f1f5f9}',
    '.kk-more a.active{background:#f0fdfa;color:#0f766e}',
    '.kk-more .out{color:#dc2626}',
    '.kk-more .out:hover{background:#fee2e2}',
    '.kk-more svg{width:18px;height:18px;flex-shrink:0}',
    '@media (min-width:768px) and (max-width:899px){.kk-link{padding:6px 7px;gap:4px}.kk-links{gap:0}}',
    '@media (min-width:768px) and (max-width:979px){.kk-link svg{display:none}.kk-topnav{gap:6px;padding:0 12px}}',
    '@media (max-width:767px){.kk-links{display:none}.kk-bnav{display:block}}',
    '@media print{.kk-topnav,.kk-bnav,.kk-more,.kk-more-bg{display:none!important}}'
  ].join('\n');

  var html = '';
  html += '<nav class="kk-topnav" aria-label="เมนูหลัก">' +
    '<a href="dashboard.html" class="kk-brand"><img src="assets/logo-icon.png?v=4" alt="" width="32" height="26">คุณคาบ</a>' +
    '<div class="kk-links">' + TOP.map(function (x) {
      return '<a href="' + x.href + '" class="kk-link' + (x.k === active ? ' active' : '') + '"' +
        (x.k === active ? ' aria-current="page"' : '') + '>' + svg(x.k) + x.t + '</a>';
    }).join('') + '</div>' +
    '<div class="kk-right">' +
    '<a href="setup.html" class="kk-icon" title="ตั้งค่า" aria-label="ตั้งค่า"' + (active === 'settings' ? ' aria-current="page" style="color:#0f766e;background:#f0fdfa"' : '') + '>' + svg('settings') + '</a>' +
    '<button type="button" class="kk-icon out" data-kk="logout" title="ออกจากระบบ" aria-label="ออกจากระบบ">' + svg('logout') + '</button>' +
    '</div></nav>';

  function b(k, href, t) {
    return '<a href="' + href + '" class="kk-b' + (bottomActive === k ? ' active' : '') + (bottomActive === k ? '" aria-current="page' : '') + '">' + svg(k) + '<span>' + t + '</span></a>';
  }
  html += '<div class="kk-bnav"><nav aria-label="เมนูหลักบนมือถือ">' +
    b('today', 'dashboard.html', 'วันนี้') +
    b('courses', 'courses.html', 'รายวิชา') +
    b('scan', 'attendance.html', 'สแกน') +
    b('students', 'students.html', 'นักเรียน') +
    '<button type="button" class="kk-b' + (bottomActive === 'more' ? ' active' : '') + '" data-kk="more" aria-haspopup="true" aria-expanded="false">' + svg('more') + '<span>เพิ่มเติม</span></button>' +
    '</nav></div>';
  html += '<div class="kk-more-bg" data-kk="close"></div>';
  html += '<div class="kk-more" role="menu">' + MORE.map(function (x) {
    return '<a href="' + x.href + '" role="menuitem"' + (x.k === active ? ' class="active"' : '') + '>' + svg(x.k) + x.t + '</a>';
  }).join('') +
    '<button type="button" class="out" role="menuitem" data-kk="logout">' + svg('logout') + 'ออกจากระบบ</button></div>';

  var st = document.createElement('style');
  st.id = 'kk-nav-style';
  st.textContent = css;
  document.head.appendChild(st);

  var host = document.createElement('div');
  host.innerHTML = html;
  var anchor = self && self.parentNode ? self : null;
  while (host.firstChild) {
    if (anchor) anchor.parentNode.insertBefore(host.firstChild, anchor);
    else document.body.insertBefore(host.firstChild, document.body.firstChild);
  }

  function setMore(open) {
    var m = document.querySelector('.kk-more'), bg = document.querySelector('.kk-more-bg'),
        btn = document.querySelector('.kk-b[data-kk="more"]');
    if (!m) return;
    m.classList.toggle('open', open);
    bg.classList.toggle('open', open);
    if (btn) btn.setAttribute('aria-expanded', open ? 'true' : 'false');
  }
  function logout() {
    if (window.kkAuth) return window.kkAuth.logout();   // ยกเลิก session ที่หลังบ้านด้วย
    ['kk_token', 'kk_bootstrap', 'kk_overview'].forEach(function (k) { try { localStorage.removeItem(k); } catch (e) {} });
    location.href = 'index.html';
  }
  document.addEventListener('click', function (e) {
    var el = e.target.closest ? e.target.closest('[data-kk]') : null;
    if (!el) return;
    var a = el.getAttribute('data-kk');
    if (a === 'more') setMore(!document.querySelector('.kk-more').classList.contains('open'));
    else if (a === 'close') setMore(false);
    else if (a === 'logout') logout();
  });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') setMore(false); });
})();
