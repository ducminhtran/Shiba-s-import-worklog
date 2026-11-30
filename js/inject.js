/*
 * Bookmarklet loader: runs inside a Redmine page (same origin => no CORS problem).
 * Loads SheetJS + app, then shows the import UI as an overlay on top of Redmine.
 */
(function () {
  'use strict';

  var existing = document.getElementById('swi-overlay');
  if (existing) {
    existing.style.display = existing.style.display === 'none' ? '' : 'none';
    return;
  }

  var XLSX_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  var me = (document.currentScript && document.currentScript.src) || '';
  var base = me ? me.replace(/js\/inject\.js(?:[?#].*)?$/, '') : 'https://ducminhtran.github.io/Shiba-s-import-worklog/';
  var ver = '?v=' + Date.now();

  var looksLikeRedmine = document.querySelector('#top-menu') && document.querySelector('#main, #content');
  if (!looksLikeRedmine) {
    window.alert('Shiba Import Worklog: hãy mở một trang Redmine (đã đăng nhập) rồi bấm lại bookmark này.');
    return;
  }

  // Redmine root URL (handles Redmine installed under a sub-path, e.g. https://host/redmine)
  var home = document.querySelector('#top-menu a.home');
  var redmineBase = home && home.href ? home.href : window.location.origin + '/';

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = src;
      s.onload = resolve;
      s.onerror = function () { reject(new Error('Không tải được ' + src)); };
      document.head.appendChild(s);
    });
  }

  function loadCss(href) {
    return new Promise(function (resolve, reject) {
      var l = document.createElement('link');
      l.rel = 'stylesheet';
      l.href = href;
      l.onload = resolve;
      l.onerror = function () { reject(new Error('Không tải được ' + href)); };
      document.head.appendChild(l);
    });
  }

  var overlay = document.createElement('div');
  overlay.id = 'swi-overlay';
  overlay.className = 'swi-overlay';
  var box = document.createElement('div');
  box.className = 'swi-overlay-box';
  box.textContent = 'Đang tải Shiba Import Worklog…';
  overlay.appendChild(box);
  document.body.appendChild(overlay);

  function hide() { overlay.style.display = 'none'; }
  document.addEventListener('keydown', function (ev) {
    if (ev.key === 'Escape' && overlay.style.display !== 'none') hide();
  });

  loadCss(base + 'css/style.css' + ver)
    .then(function () { return window.XLSX ? null : loadScript(XLSX_URL); })
    .then(function () { return window.SWICore ? null : loadScript(base + 'js/core.js' + ver); })
    .then(function () { return window.SWIForms ? null : loadScript(base + 'js/forms.js' + ver); })
    .then(function () { return window.SWIApp ? null : loadScript(base + 'js/app.js' + ver); })
    .then(function () {
      box.textContent = '';
      window.SWIApp.mount(box, { mode: 'inject', baseUrl: redmineBase, onClose: hide });
    })
    .catch(function (e) {
      box.innerHTML = '';
      var p = document.createElement('p');
      p.textContent = 'Lỗi: ' + e.message + '. Có thể Redmine chặn tải script từ bên ngoài (Content-Security-Policy). Hãy báo admin hoặc dùng cách kết nối trực tiếp.';
      var b = document.createElement('button');
      b.textContent = 'Đóng';
      b.onclick = function () { overlay.parentNode.removeChild(overlay); };
      box.appendChild(p);
      box.appendChild(b);
    });
})();
