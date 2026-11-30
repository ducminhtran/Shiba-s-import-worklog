/*
 * Shiba Import Worklog - UI + Redmine FIS calls.
 * Runs INSIDE a Redmine page (loaded by js/inject.js): requests are same-origin and use the
 * logged-in session + Rails CSRF token, exactly like the Redmine forms do.
 *
 * Worklog (FIS Worklogs plugin):
 *   GET  /issues/:id/fis_worklogs/new   -> HTML form (authenticity_token, Phase + Type of work options)
 *   POST /issues/:id/fis_worklogs       -> 200 JSON on success, 422 JSON on error
 * New issue (standard Redmine form):
 *   GET  /projects/:p/issues/new[?issue[tracker_id]=X] -> HTML form with defaults
 *   POST /projects/:p/issues            -> 302 to /issues/:newId on success, form with #errorExplanation on error
 * Rows with blank Issue ID + same Subject + same Start date share ONE new issue.
 * The REST API key (optional) is only used to read time entries for duplicate checks.
 *
 * Requires: window.XLSX (SheetJS), window.SWICore (core.js), window.SWIForms (forms.js, only for new issues).
 */
(function () {
  'use strict';

  var C = window.SWICore;
  var MAX_DAY_HOURS = 8;
  var SAMPLE_PHASES = ['Daily Activity', 'Training', 'Meeting', 'Seminar', 'Presales', 'Research', 'Others'];
  var SAMPLE_ACTIVITIES = ['Create', 'Correct', 'Study', 'Review', 'Test'];

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function todayYMD() {
    var d = new Date();
    return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
  }

  function addDays(ymdStr, n) {
    var p = ymdStr.split('-');
    var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n));
    return d.toISOString().slice(0, 10);
  }

  function rowHours(r) {
    return isNaN(r.hours) ? 0 : r.hours * (r.days || 1);
  }

  function sumHours(rows) {
    return C.round2(rows.reduce(function (s, r) { return s + rowHours(r); }, 0));
  }

  function unique(arr) {
    var seen = {};
    return arr.filter(function (x) {
      var k = String(x);
      if (seen[k]) return false;
      seen[k] = true;
      return true;
    });
  }

  function seq(items, fn) {
    return items.reduce(function (p, item) {
      return p.then(function () { return fn(item); });
    }, Promise.resolve());
  }

  function isLoginUrl(url) {
    return /\/login(\?|$)/.test(String(url || ''));
  }

  /* ---------- Template (also used by index.html) ---------- */
  function downloadTemplate(phases, activities) {
    var XLSX = window.XLSX;
    if (!XLSX) return;
    var ph = phases && phases.length ? phases.map(function (o) { return o.name; }) : SAMPLE_PHASES;
    var ac = activities && activities.length ? activities.map(function (o) { return o.name; }) : SAMPLE_ACTIVITIES;
    var t = todayYMD();
    var d = C.fmtDMY(t);
    var d1 = C.fmtDMY(addDays(t, -1));
    var first = C.fmtDMY(t.slice(0, 8) + '01');
    var data = [
      ['Issue ID', 'Dự án', 'Tracker', 'Subject', 'Mô tả issue', 'Start date', 'Due date', 'Assignee', 'Component', 'Original Estimate',
        'Ngày', 'Đến ngày', 'Số giờ', 'Phase', 'Type of work', 'Mô tả', 'OT', 'X-Jobs'],
      [186611, '', '', '', '', '', '', '', '', '',
        d, '', 4, ph[0], ac[0], 'Log vào issue có sẵn: chỉ cần Issue ID', '', ''],
      ['', 'pqa_activity_2020', 'Task', 'Review báo cáo tuần của dự án', '', first, '', '', '', '',
        d1, '', 2, ph[0], ac[Math.min(3, ac.length - 1)], 'Dòng 1 của issue mới', '', ''],
      ['', 'pqa_activity_2020', 'Task', 'Review báo cáo tuần của dự án', '', first, '', '', '', '',
        d, '', 1.5, ph[0], ac[Math.min(3, ac.length - 1)], 'Cùng Subject + Start date nên log chung issue với dòng trên', '', ''],
      ['', 'pqa_activity_2020', 'Task', 'Họp giao ban', '', '', '', '', '', '',
        C.fmtDMY(addDays(t, -4)), C.fmtDMY(addDays(t, -2)), 1, ph[Math.min(2, ph.length - 1)], ac[0], 'Subject khác nên tạo issue khác; log 3 ngày (Period)', '', '']
    ];
    var ws = XLSX.utils.aoa_to_sheet(data);
    ws['!cols'] = [{ wch: 9 }, { wch: 18 }, { wch: 8 }, { wch: 32 }, { wch: 20 }, { wch: 11 }, { wch: 11 }, { wch: 12 }, { wch: 14 }, { wch: 9 },
      { wch: 11 }, { wch: 11 }, { wch: 7 }, { wch: 15 }, { wch: 12 }, { wch: 45 }, { wch: 4 }, { wch: 6 }];

    var guide = [
      ['HƯỚNG DẪN NHẬP (Redmine FIS)'],
      [''],
      ['A. LOG VÀO ISSUE CÓ SẴN', '', 'Điền Issue ID, bỏ trống các cột issue (Dự án … Original Estimate).'],
      ['B. TẠO ISSUE MỚI', '', 'Bỏ trống Issue ID, điền Subject. Các dòng cùng Dự án + Subject + Start date sẽ dùng CHUNG một issue (tạo ở dòng đầu tiên).'],
      [''],
      ['Cột issue', 'Bắt buộc', 'Cách nhập'],
      ['Dự án', 'Có*', 'Identifier trên URL (vd pqa_activity_2020) hoặc tên dự án. *Bỏ trống = dự án của trang đang mở khi bấm bookmark'],
      ['Tracker', 'Không', 'Bỏ trống = tracker mặc định của form (thường là Task)'],
      ['Subject', 'Có', 'Tên issue'],
      ['Mô tả issue', 'Không', 'Bỏ trống = dùng Subject'],
      ['Start date', 'Không', 'Bỏ trống = ngày log sớm nhất của issue'],
      ['Due date', 'Không', 'Bỏ trống = ngày log muộn nhất của issue'],
      ['Assignee', 'Không', 'Bỏ trống = giao cho chính bạn (Assign to me)'],
      ['Component', 'Tùy dự án', 'Tên Component đúng như trong form tạo issue'],
      ['Original Estimate', 'Không', 'Bỏ trống = tổng số giờ log của issue'],
      ['(cột khác)', '', 'Có thể thêm cột trùng TÊN NHÃN trong form tạo issue (vd Status, Priority, Security Level, Module…). Bỏ trống = giữ mặc định của form'],
      [''],
      ['Cột worklog', 'Bắt buộc', 'Cách nhập'],
      ['Ngày', 'Có', 'dd/mm/yyyy (vd 30/11/2026) hoặc ô kiểu Date của Excel'],
      ['Đến ngày', 'Không', 'Chỉ điền khi log theo khoảng ngày (Period). Số giờ khi đó là số giờ MỖI NGÀY'],
      ['Số giờ', 'Có', 'Hour per day: 4 | 1,5 | 1.5 | 1:30 | 1h30 | 90p'],
      ['Phase', 'Có', 'Tên Phase đúng như trong form Log Work (mỗi dự án có thể khác nhau)'],
      ['Type of work', 'Có', 'Tên Type of work đúng như trong form Log Work'],
      ['Mô tả', 'Có', 'Description của worklog'],
      ['OT', 'Không', 'Ghi x nếu là làm thêm giờ'],
      ['X-Jobs', 'Không', 'Ghi x nếu là X-Jobs'],
      [''],
      ['Ghi chú', '', 'Web đọc sheet tên "Worklogs" (nếu có), nếu không thì đọc sheet đầu tiên. Dòng tiêu đề có thể nằm trong 10 dòng đầu.']
    ];
    var wsGuide = XLSX.utils.aoa_to_sheet(guide);
    wsGuide['!cols'] = [{ wch: 26 }, { wch: 10 }, { wch: 110 }];

    var lists = [['Phase', 'Type of work']];
    for (var i = 0; i < Math.max(ph.length, ac.length); i++) lists.push([ph[i] || '', ac[i] || '']);
    var wsList = XLSX.utils.aoa_to_sheet(lists);
    wsList['!cols'] = [{ wch: 24 }, { wch: 24 }];

    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Worklogs');
    XLSX.utils.book_append_sheet(wb, wsGuide, 'Huong dan');
    XLSX.utils.book_append_sheet(wb, wsList, 'Danh muc');
    XLSX.writeFile(wb, 'mau-import-worklog.xlsx');
  }

  function template() {
    return '' +
      '<div class="swi-root">' +
      '<div class="swi-head">' +
      '  <div class="swi-title">🐕 Shiba Import Worklog</div>' +
      '  <button type="button" class="swi-btn" data-act="close" title="Đóng (Esc)">✕ Đóng</button>' +
      '</div>' +

      '<section class="swi-card">' +
      '  <h2>1. Tài khoản</h2>' +
      '  <div class="swi-msg" data-el="connMsg"></div>' +
      '  <details class="swi-details" data-el="keyBox">' +
      '    <summary>API key (không bắt buộc, dùng để kiểm tra worklog trùng)</summary>' +
      '    <div class="swi-inline"><input type="password" data-el="key" placeholder="My account → API access key" autocomplete="off">' +
      '    <button type="button" class="swi-btn" data-act="usekey">Dùng key này</button></div>' +
      '  </details>' +
      '</section>' +

      '<section class="swi-card" data-el="step2">' +
      '  <h2>2. Chọn file Excel</h2>' +
      '  <div class="swi-actions"><button type="button" class="swi-btn" data-act="template">⬇ Tải file mẫu</button></div>' +
      '  <div class="swi-form">' +
      '    <label>① Trạng thái để log work (ngay sau khi tạo issue mới)' +
      '      <input type="text" data-el="newStatus" placeholder="In Progress"></label>' +
      '    <label>② Các trạng thái chuyển tiếp sau khi log xong (theo thứ tự, cách nhau bởi dấu phẩy)' +
      '      <input type="text" data-el="finalStatus" placeholder="Completed, Closed"></label>' +
      '  </div>' +
      '  <div class="swi-sub">Issue mới tạo ở trạng thái Open không nhận worklog. Vì vậy web chuyển issue sang trạng thái ① rồi log work. Khi mọi dòng của issue đã log xong, web chuyển issue lần lượt qua các trạng thái ② (ví dụ Completed rồi Closed). Để trống ô nào thì bỏ qua bước đó.</div>' +
      '  <label class="swi-drop" data-el="drop">' +
      '    <input type="file" accept=".xlsx,.xls,.xlsm,.csv" data-el="file">' +
      '    <span>Kéo thả file Excel vào đây hoặc <u>bấm để chọn file</u></span>' +
      '  </label>' +
      '  <div class="swi-msg" data-el="fileMsg"></div>' +
      '</section>' +

      '<section class="swi-card" data-el="step3" hidden>' +
      '  <h2>3. Kiểm tra &amp; Import</h2>' +
      '  <div class="swi-summary" data-el="summary"></div>' +
      '  <label class="swi-check"><input type="checkbox" data-el="skipDup" checked> Bỏ qua dòng đã có trên Redmine (trùng issue, ngày, số giờ, mô tả)</label>' +
      '  <div class="swi-actions">' +
      '    <button type="button" class="swi-btn swi-primary" data-act="import">⬆ Import lên Redmine</button>' +
      '    <button type="button" class="swi-btn swi-danger" data-act="stop" hidden>■ Dừng</button>' +
      '    <button type="button" class="swi-btn" data-act="revalidate">↻ Kiểm tra lại</button>' +
      '    <button type="button" class="swi-btn" data-act="export">⬇ Tải file kết quả</button>' +
      '  </div>' +
      '  <div class="swi-progress" data-el="progressWrap" hidden><div data-el="bar"></div></div>' +
      '  <div class="swi-table-wrap"><table class="swi-table">' +
      '    <thead><tr>' +
      '      <th><input type="checkbox" data-el="selAll" title="Chọn tất cả"></th>' +
      '      <th>Dòng</th><th>Issue</th><th>Ngày</th><th>Giờ</th><th>Phase</th><th>Type of work</th><th>Mô tả</th><th>OT/XJ</th><th>Trạng thái</th>' +
      '    </tr></thead>' +
      '    <tbody data-el="tbody"></tbody>' +
      '  </table></div>' +
      '</section>' +
      '</div>';
  }

  function mount(root, opts) {
    opts = opts || {};
    var pm = window.location.pathname.match(/\/projects\/([^\/?#]+)/);
    var S = {
      baseUrl: String(opts.baseUrl || window.location.origin).replace(/[?#].*$/, '').replace(/\/+$/, ''),
      csrf: (document.querySelector('meta[name="csrf-token"]') || {}).content || '',
      pageProject: pm ? decodeURIComponent(pm[1]) : '',
      apiKey: '',
      user: null,
      forms: {},        // issueId -> worklog form { phases, activities, token, subject } | { error }
      issueForms: {},   // "project|tracker" -> parsed new-issue form | { error }
      samples: {},      // project -> sample issue id (to read Phase/Type lists) | 0
      projectList: null,
      groups: [],
      lastForm: null,
      rows: [],
      fileName: '',
      date1904: false,
      validating: false,
      running: false,
      stop: false,
      notes: []
    };

    root.innerHTML = template();
    var el = {};
    Array.prototype.forEach.call(root.querySelectorAll('[data-el]'), function (n) {
      el[n.getAttribute('data-el')] = n;
    });

    function setMsg(node, type, html) {
      node.className = 'swi-msg' + (type ? ' swi-' + type : '');
      node.innerHTML = html || '';
    }

    function rememberInput(input, key, fallback) {
      var saved = null;
      try { saved = window.localStorage.getItem(key); } catch (e) { saved = null; }
      input.value = saved == null ? fallback : saved;
      input.addEventListener('change', function () {
        try { window.localStorage.setItem(key, input.value.trim()); } catch (e) { /* storage blocked */ }
      });
    }
    rememberInput(el.newStatus, 'swi.newStatus', 'In Progress');
    rememberInput(el.finalStatus, 'swi.finalStatuses', 'Completed, Closed');

    /* ---------- Account / optional API key ---------- */
    var loggedAs = document.querySelector('#loggedas a');
    // Themes may hide #loggedas, so only treat the page as logged-out when a login form / login link is visible.
    var loggedIn = !!(loggedAs || document.querySelector('a.logout, a[href$="/logout"]')) ||
      !document.querySelector('#login-form, a.login, a[href$="/login"]');
    var loginName = loggedAs ? loggedAs.textContent.trim() : '';

    function showAccount() {
      if (!loggedIn) {
        setMsg(el.connMsg, 'err', 'Bạn chưa đăng nhập Redmine. Hãy đăng nhập rồi bấm lại bookmark.');
        return;
      }
      var html = 'Đang dùng tài khoản <b>' + esc(loginName || '(đã đăng nhập)') + '</b> trên ' + esc(S.baseUrl) + '.';
      if (S.pageProject) html += '<br>Dự án mặc định cho issue mới: <b>' + esc(S.pageProject) + '</b> (dự án của trang đang mở).';
      html += S.user
        ? '<br>Kiểm tra trùng: <b>bật</b> (đã có API key).'
        : '<br>Kiểm tra trùng: <b>tắt</b>, vì chưa có API key. Bạn vẫn import bình thường được.';
      setMsg(el.connMsg, 'ok', html);
    }

    function useKey(key) {
      S.apiKey = String(key || '').trim();
      if (!S.apiKey) { S.user = null; showAccount(); return Promise.resolve(); }
      return fetch(S.baseUrl + '/users/current.json', {
        headers: { 'X-Redmine-API-Key': S.apiKey, 'Accept': 'application/json' },
        credentials: 'same-origin', cache: 'no-store'
      }).then(function (res) {
        if (!res.ok) throw new Error('HTTP ' + res.status);
        return res.json();
      }).then(function (d) {
        S.user = d.user;
        el.keyBox.open = false;
        showAccount();
      }).catch(function () {
        S.user = null;
        S.apiKey = '';
        showAccount();
        el.connMsg.innerHTML += '<br>API key không dùng được.';
      });
    }

    function autoKey() {
      return fetch(S.baseUrl + '/my/api_key', { credentials: 'same-origin', cache: 'no-store' })
        .then(function (res) { return res.text(); })
        .then(function (html) {
          var doc = new DOMParser().parseFromString(html, 'text/html');
          var node = doc.querySelector('#api-access-key') || doc.querySelector('#content pre') || doc.querySelector('pre');
          var key = node ? node.textContent.trim() : '';
          if (!/^[0-9a-f]{20,}$/i.test(key)) throw new Error('not found');
          el.key.value = key;
          return useKey(key);
        })
        .catch(function () { showAccount(); });
    }

    function getHtml(url) {
      return fetch(url, {
        credentials: 'same-origin',
        cache: 'no-store',
        headers: { 'Accept': 'text/html, */*' }
      }).then(function (res) {
        return res.text().then(function (text) { return { res: res, text: text }; });
      }, function (e) {
        var err = new Error('Không gọi được Redmine: ' + e.message);
        err.fatal = true;
        throw err;
      });
    }

    function sessionExpired() {
      var e = new Error('Phiên đăng nhập đã hết hạn, hãy đăng nhập lại Redmine');
      e.fatal = true;
      return e;
    }

    /* ---------- FIS worklog form ---------- */
    function loadForm(issueId) {
      if (S.forms[issueId]) return Promise.resolve(S.forms[issueId]);
      return fetch(S.baseUrl + '/issues/' + issueId + '/fis_worklogs/new', {
        credentials: 'same-origin',
        cache: 'no-store',
        headers: { 'X-Requested-With': 'XMLHttpRequest', 'Accept': 'text/html, */*' }
      }).then(function (res) {
        if (isLoginUrl(res.url)) return { error: 'Phiên đăng nhập đã hết hạn, hãy đăng nhập lại Redmine', fatal: true };
        if (res.status === 404) return { error: 'Không tìm thấy issue #' + issueId };
        if (res.status === 403) return { error: 'Bạn không có quyền log work vào issue #' + issueId };
        if (!res.ok) return { error: 'Không mở được form Log Work của issue #' + issueId + ' (HTTP ' + res.status + ')' };
        return res.text().then(function (html) {
          var doc = new DOMParser().parseFromString(html, 'text/html');
          var optsOf = function (name) {
            var sel = doc.querySelector('select[name="' + name + '"]');
            if (!sel) return null;
            return Array.prototype.filter.call(sel.options, function (o) { return o.value !== ''; })
              .map(function (o) { return { id: o.value, name: o.textContent.trim() }; });
          };
          var phases = optsOf('worklog[phase]');
          var activities = optsOf('worklog[activity_id]');
          if (!phases || !activities) return { error: 'Không đọc được form Log Work của issue #' + issueId };
          var tokenInput = doc.querySelector('input[name="authenticity_token"]');
          var subj = doc.querySelector('[data-field="issue"] .fis-wl-static');
          return {
            phases: phases,
            activities: activities,
            token: tokenInput ? tokenInput.value : '',
            subject: subj ? (subj.getAttribute('title') || subj.textContent.trim()) : ''
          };
        });
      }, function (e) {
        return { error: 'Không gọi được Redmine: ' + e.message, fatal: true };
      }).then(function (f) {
        if (!f.fatal) S.forms[issueId] = f;
        if (f.phases) S.lastForm = f;
        return f;
      });
    }

    function matchWorklogOptions(r, f) {
      var errs = [];
      var p = C.matchOption(r.phaseText, f.phases);
      var a = C.matchOption(r.actText, f.activities);
      if (p) { r.phaseId = p.id; r.phaseName = p.name; }
      else errs.push('Không có Phase "' + r.phaseText + '". Phase hợp lệ: ' + f.phases.map(function (o) { return o.name; }).join(', '));
      if (a) { r.activityId = a.id; r.activityName = a.name; }
      else errs.push('Không có Type of work "' + r.actText + '". Hợp lệ: ' + f.activities.map(function (o) { return o.name; }).join(', '));
      return errs;
    }

    function postWorklog(r) {
      var form = S.forms[r.issueId] || {};
      var body = new URLSearchParams();
      body.append('authenticity_token', form.token || S.csrf);
      body.append('worklog[period]', r.endDate ? '1' : '0');
      body.append('worklog[start_date]', r.date);
      if (r.endDate) body.append('worklog[end_date]', r.endDate);
      body.append('worklog[hours]', String(r.hours));
      body.append('worklog[overtime]', r.ot ? '1' : '0');
      body.append('worklog[xjob]', r.xjob ? '1' : '0');
      body.append('worklog[phase]', r.phaseId);
      body.append('worklog[activity_id]', r.activityId);
      body.append('worklog[comments]', r.comment);
      return fetch(S.baseUrl + '/issues/' + r.issueId + '/fis_worklogs', {
        method: 'POST',
        credentials: 'same-origin',
        cache: 'no-store',
        headers: { 'X-CSRF-Token': S.csrf, 'X-Requested-With': 'XMLHttpRequest', 'Accept': 'application/json' },
        body: body
      }).then(function (res) {
        return res.text().then(function (text) {
          var data = null;
          try { data = text ? JSON.parse(text) : null; } catch (e) { data = null; }
          if (isLoginUrl(res.url)) throw sessionExpired();
          var failed = !res.ok || (data && (data.success === false || data.ok === false || (data.errors && C.flattenErrors(data.errors))));
          if (failed) {
            var msg = C.flattenErrors(data);
            if (!msg && res.status === 422 && !data) {
              msg = 'Token bảo mật hết hạn, hãy tải lại trang Redmine rồi bấm lại bookmark';
            }
            throw new Error(msg || ('Lỗi HTTP ' + res.status));
          }
          var id = data && (data.id || (data.worklog && data.worklog.id));
          return { id: id || null };
        });
      }, function (e) {
        var err = new Error('Không gọi được Redmine: ' + e.message);
        err.fatal = true;
        throw err;
      });
    }

    /* ---------- New-issue form ---------- */
    function projectSegment(ref) {
      var v = String(ref || '').trim();
      if (/^[a-z0-9][a-z0-9_\-]*$/.test(v)) return Promise.resolve(v);  // identifier or numeric id
      var list = S.projectList ? Promise.resolve(S.projectList) : getHtml(S.baseUrl + '/issues/new').then(function (x) {
        if (isLoginUrl(x.res.url)) throw sessionExpired();
        var parsed = x.res.ok ? window.SWIForms.parseIssueForm(x.text) : null;
        S.projectList = parsed ? parsed.projects : [];
        return S.projectList;
      });
      return list.then(function (projects) {
        var p = C.matchOption(v, projects);
        if (!p) throw new Error('Không tìm thấy dự án "' + v + '". Hãy ghi identifier của dự án (phần sau /projects/ trên URL)');
        return p.id;
      });
    }

    function loadIssueForm(seg, trackerId) {
      var key = seg + '|' + (trackerId || '');
      if (S.issueForms[key]) return Promise.resolve(S.issueForms[key]);
      var url = S.baseUrl + '/projects/' + encodeURIComponent(seg) + '/issues/new' +
        (trackerId ? '?issue%5Btracker_id%5D=' + encodeURIComponent(trackerId) : '');
      return getHtml(url).then(function (x) {
        if (isLoginUrl(x.res.url)) throw sessionExpired();
        var f;
        if (x.res.status === 404) f = { error: 'Không tìm thấy dự án "' + seg + '"' };
        else if (x.res.status === 403) f = { error: 'Bạn không có quyền tạo issue trong dự án "' + seg + '"' };
        else if (!x.res.ok) f = { error: 'Không mở được form tạo issue của dự án "' + seg + '" (HTTP ' + x.res.status + ')' };
        else f = window.SWIForms.parseIssueForm(x.text) || { error: 'Không đọc được form tạo issue của dự án "' + seg + '"' };
        S.issueForms[key] = f;
        return f;
      });
    }

    // Any issue of the project, to read the project's Phase / Type of work lists before creating issues.
    function sampleIssue(seg) {
      if (Object.prototype.hasOwnProperty.call(S.samples, seg)) return Promise.resolve(S.samples[seg]);
      var url = S.baseUrl + '/projects/' + encodeURIComponent(seg) +
        '/issues?set_filter=1&f%5B%5D=status_id&op%5Bstatus_id%5D=*&sort=id%3Adesc&per_page=25';
      return getHtml(url).then(function (x) {
        var id = 0;
        if (x.res.ok) {
          var doc = new DOMParser().parseFromString(x.text, 'text/html');
          var tr = doc.querySelector('tr[id^="issue-"]');
          var m = tr && tr.id.match(/^issue-(\d+)$/);
          if (m) id = +m[1];
        }
        S.samples[seg] = id;
        return id;
      }, function () { S.samples[seg] = 0; return 0; });
    }

    function prepareGroup(g) {
      var first = g.rows[0];
      var F = window.SWIForms;
      if (!F) {
        g.errors.push('Thiếu module forms.js. Hãy tải lại trang Redmine rồi bấm lại bookmark');
        return Promise.resolve();
      }
      return projectSegment(g.projectRef).then(function (seg) {
        g.seg = seg;
        return loadIssueForm(seg, '');
      }).then(function (form) {
        if (form.error) throw new Error(form.error);
        if (C.isBlank(first.tracker)) return form;
        var tf = form.fields['issue[tracker_id]'];
        var t = tf && C.matchOption(first.tracker, tf.options || []);
        if (!t) {
          throw new Error('Không có Tracker "' + first.tracker + '"' + (tf ? '. Hợp lệ: ' + tf.options.map(function (o) { return o.name; }).join(', ') : ''));
        }
        if (String(t.id) === String(F.defaultValue(form, 'issue[tracker_id]'))) return form;
        return loadIssueForm(g.seg, t.id).then(function (f2) {
          if (f2.error) throw new Error(f2.error);
          return f2;
        });
      }).then(function (form) {
        g.form = form;
        var vals = {};
        var errs = [];
        var setField = function (name, raw) {
          var f = form.fields[name];
          if (!f) return false;
          var res = F.resolveValue(form, f, raw, S.date1904);
          if (res.error) errs.push(res.error);
          else vals[name] = res.value;
          return true;
        };

        var dates = g.rows.filter(function (r) { return r.date; });
        var minDate = dates.map(function (r) { return r.date; }).sort()[0] || '';
        var maxDate = dates.map(function (r) { return r.endDate || r.date; }).sort().pop() || '';

        setField('issue[subject]', first.newSubject);
        setField('issue[description]', C.isBlank(first.issueDesc) ? first.newSubject : first.issueDesc);

        var start = first.startParsed || minDate;
        if (start && form.fields['issue[start_date]']) vals['issue[start_date]'] = start;
        if (!C.isBlank(first.dueRaw) && !first.dueParsed) errs.push('Due date không hợp lệ: "' + first.dueRaw + '"');
        var due = first.dueParsed || maxDate;
        if (due && start && due < start) due = start;
        if (due && form.fields['issue[due_date]']) vals['issue[due_date]'] = due;

        if (!C.isBlank(first.assigneeRaw)) {
          if (!setField('issue[assigned_to_id]', first.assigneeRaw)) errs.push('Form tạo issue không có trường Assignee');
        } else if (form.fields['issue[assigned_to_id]'] && C.isBlank(F.defaultValue(form, 'issue[assigned_to_id]'))) {
          var af = form.fields['issue[assigned_to_id]'];
          var meOpt = (af.options || []).filter(function (o) { return /<<\s*me\s*>>/i.test(o.name); })[0];
          var meId = form.meId || (meOpt && meOpt.id) || (S.user && String(S.user.id)) || '';
          if (meId) vals['issue[assigned_to_id]'] = meId;
        }

        var estName = form.byLabel['original estimate'] || form.byLabel['estimated time'] ||
          (form.fields['issue[estimated_hours]'] ? 'issue[estimated_hours]' : '');
        if (estName) {
          if (first.estimateCell && !C.isBlank(first.estimateCell.v)) setField(estName, first.estimateCell.v);
          else vals[estName] = String(sumHours(g.rows));
        } else if (first.estimateCell && !C.isBlank(first.estimateCell.v)) {
          errs.push('Form tạo issue không có trường Original Estimate');
        }

        Object.keys(first.extras).forEach(function (h) {
          var name = form.byLabel[C.cleanHeader(h)];
          if (!name) { S.unknownHeaders[h] = true; return; }
          var cell = first.extras[h];
          if (!cell || C.isBlank(cell.v)) return;
          var f = form.fields[name];
          setField(name, f.type === 'date' || f.type === 'number' ? cell.v : cell.w);
        });

        F.missingRequired(form, vals).forEach(function (label) {
          errs.push('Thiếu "' + label + '" (thêm cột "' + label + '" vào file)');
        });
        g.values = vals;
        g.errors = g.errors.concat(errs);
        return sampleIssue(g.seg);
      }).then(function (sampleId) {
        if (!sampleId) return null;
        return loadForm(sampleId).then(function (f) { if (f.phases) g.wlForm = f; });
      }).catch(function (e) {
        if (e.fatal) throw e;
        g.errors.push(e.message);
      });
    }

    function createIssue(g) {
      var body = window.SWIForms.buildBody(g.form, g.values, g.form.token || S.csrf);
      var url = new URL(g.form.action || ('/projects/' + g.seg + '/issues'), window.location.href).href;
      return fetch(url, {
        method: 'POST',
        credentials: 'same-origin',
        cache: 'no-store',
        headers: { 'X-CSRF-Token': S.csrf },
        body: body
      }).then(function (res) {
        return res.text().then(function (html) {
          if (isLoginUrl(res.url)) throw sessionExpired();
          var m = String(res.url).match(/\/issues\/(\d+)(?:[\/?#]|$)/);
          if (res.ok && m) return +m[1];
          throw new Error(window.SWIForms.parseErrors(html) || ('Lỗi HTTP ' + res.status));
        });
      }, function (e) {
        var err = new Error('Không gọi được Redmine: ' + e.message);
        err.fatal = true;
        throw err;
      });
    }

    // Change the status of an issue through its edit form (same as editing the issue in the browser).
    function setIssueStatus(issueId, statusName) {
      if (C.isBlank(statusName)) return Promise.resolve();
      var F = window.SWIForms;
      return getHtml(S.baseUrl + '/issues/' + issueId).then(function (x) {
        if (isLoginUrl(x.res.url)) throw sessionExpired();
        var form = x.res.ok ? F.parseIssueForm(x.text) : null;
        if (!form) throw new Error('không đọc được form sửa issue #' + issueId + ' (bạn có quyền sửa issue không?)');
        var f = form.fields['issue[status_id]'];
        if (!f || !f.options) throw new Error('form sửa issue không có trường Status');
        var opt = C.matchOption(statusName, f.options);
        if (!opt) {
          throw new Error('không có trạng thái "' + statusName + '". Trạng thái được phép: ' +
            f.options.map(function (o) { return o.name; }).join(', '));
        }
        if (String(opt.id) === String(F.defaultValue(form, 'issue[status_id]'))) return null;
        var body = F.buildBody(form, { 'issue[status_id]': opt.id }, form.token || S.csrf);
        var url = new URL(form.action || ('/issues/' + issueId), window.location.href).href;
        return fetch(url, {
          method: 'POST',
          credentials: 'same-origin',
          cache: 'no-store',
          headers: { 'X-CSRF-Token': S.csrf },
          body: body
        }).then(function (res) {
          return res.text().then(function (html) {
            if (isLoginUrl(res.url)) throw sessionExpired();
            var err = F.parseErrors(html);
            if (!res.ok || err) throw new Error(err || ('Lỗi HTTP ' + res.status));
          });
        }, function (e) {
          var err = new Error('Không gọi được Redmine: ' + e.message);
          err.fatal = true;
          throw err;
        });
      });
    }

    function fetchEntries(userId, from, to) {
      var all = [];
      function page(offset) {
        return fetch(S.baseUrl + '/time_entries.json?user_id=' + userId + '&from=' + from + '&to=' + to + '&limit=100&offset=' + offset, {
          headers: { 'X-Redmine-API-Key': S.apiKey, 'Accept': 'application/json' },
          credentials: 'same-origin', cache: 'no-store'
        }).then(function (res) {
          if (!res.ok) throw new Error('HTTP ' + res.status);
          return res.json();
        }).then(function (d) {
          var list = (d && d.time_entries) || [];
          all = all.concat(list);
          var total = (d && d.total_count) || 0;
          if (list.length && all.length < total && all.length < 5000) return page(all.length);
          return all;
        });
      }
      return page(0);
    }

    /* ---------- Read Excel ---------- */
    function cellText(cell) {
      if (!cell) return '';
      if (cell.w != null) return String(cell.w).trim();
      return cell.v == null ? '' : String(cell.v).trim();
    }

    function loadFile(file) {
      if (!file || S.running) return;
      if (!window.XLSX) return setMsg(el.fileMsg, 'err', 'Chưa tải được thư viện đọc Excel (SheetJS).');
      setMsg(el.fileMsg, '', 'Đang đọc file ' + esc(file.name) + '…');
      file.arrayBuffer().then(function (buf) {
        var XLSX = window.XLSX;
        var wb = XLSX.read(buf, { type: 'array', cellNF: true, cellDates: false });
        var sheetName = wb.SheetNames.filter(function (n) {
          var k = C.norm(n);
          return k === 'worklogs' || k === 'worklog' || k === 'log time' || k === 'logtime';
        })[0] || wb.SheetNames[0];
        var ws = wb.Sheets[sheetName];
        if (!ws || !ws['!ref']) throw new Error('Sheet "' + sheetName + '" không có dữ liệu.');
        var date1904 = !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
        var range = XLSX.utils.decode_range(ws['!ref']);
        var at = function (r, c) { return ws[XLSX.utils.encode_cell({ r: r, c: c })]; };

        var headerRow = -1;
        var cols = null;
        var headers = null;
        for (var r = range.s.r; r <= Math.min(range.e.r, range.s.r + 9); r++) {
          var texts = [];
          for (var c = range.s.c; c <= range.e.c; c++) texts.push(cellText(at(r, c)));
          var det = C.detectColumns(texts);
          if (det.date != null && det.hours != null) {
            headerRow = r;
            cols = det;
            headers = texts;
            break;
          }
        }
        if (headerRow < 0) {
          throw new Error('Không tìm thấy dòng tiêu đề trong sheet "' + sheetName + '". Cần ít nhất cột "Ngày" và "Số giờ" (xem file mẫu).');
        }
        var missing = [['phase', 'Phase'], ['activity', 'Type of work'], ['comment', 'Mô tả']]
          .filter(function (x) { return cols[x[0]] == null; }).map(function (x) { return x[1]; });
        if (cols.issue == null && cols.subject == null) missing.unshift('Issue ID (hoặc Subject để tạo issue mới)');
        if (missing.length) throw new Error('File thiếu cột: ' + missing.join(', ') + '. Hãy dùng file mẫu.');

        var usedCols = {};
        Object.keys(cols).forEach(function (f) { usedCols[cols[f]] = true; });
        var extraCols = [];
        headers.forEach(function (h, i) { if (!usedCols[i] && !C.isBlank(h)) extraCols.push({ header: h, col: i }); });

        var get = function (row, field) {
          return cols[field] == null ? undefined : at(row, range.s.c + cols[field]);
        };
        var rows = [];
        for (var rr = headerRow + 1; rr <= range.e.r; rr++) {
          var cells = {};
          Object.keys(cols).forEach(function (f) { cells[f] = get(rr, f); });
          var extras = {};
          extraCols.forEach(function (x) {
            var cx = at(rr, range.s.c + x.col);
            extras[x.header] = cx ? { v: cx.v, w: cellText(cx) } : null;
          });
          var hasData = Object.keys(cells).some(function (f) { return cells[f] && !C.isBlank(cells[f].v); });
          if (!hasData) continue;

          var cH = cells.hours;
          var hoursVal = NaN;
          if (cH && !C.isBlank(cH.v)) {
            var isTime = cH.t === 'n' && !!cH.z && XLSX.SSF.is_date(cH.z);
            hoursVal = C.parseHours(cH.v, isTime);
          }
          var cD = cells.date, cE = cells.endDate, cCm = cells.comment, cS = cells.startDate, cDue = cells.dueDate, cDesc = cells.issueDesc;
          rows.push({
            rowNum: rr + 1,
            issueRaw: cellText(cells.issue),
            issueId: cells.issue ? C.parseIssueId(cells.issue.v) : null,
            // new-issue columns
            project: cellText(cells.project),
            tracker: cellText(cells.tracker),
            newSubject: cellText(cells.subject),
            issueDesc: cDesc ? (typeof cDesc.v === 'string' ? cDesc.v.trim() : cellText(cDesc)) : '',
            startRaw: cellText(cS),
            startParsed: cS && !C.isBlank(cS.v) ? C.parseDate(cS.v, date1904) : null,
            dueRaw: cellText(cDue),
            dueParsed: cDue && !C.isBlank(cDue.v) ? C.parseDate(cDue.v, date1904) : null,
            assigneeRaw: cellText(cells.assignee),
            estimateCell: cells.estimate ? { v: cells.estimate.v, w: cellText(cells.estimate) } : null,
            extras: extras,
            // worklog columns
            dateRaw: cellText(cD),
            date: cD && !C.isBlank(cD.v) ? C.parseDate(cD.v, date1904) : null,
            endRaw: cellText(cE),
            endParsed: cE && !C.isBlank(cE.v) ? C.parseDate(cE.v, date1904) : null,
            endDate: null,
            days: 1,
            hoursRaw: cellText(cH),
            hours: hoursVal,
            phaseText: cellText(cells.phase),
            actText: cellText(cells.activity),
            comment: cCm ? (typeof cCm.v === 'string' ? cCm.v.trim() : cellText(cCm)) : '',
            ot: cells.ot ? C.parseFlag(cells.ot.v) : false,
            xjob: cells.xjob ? C.parseFlag(cells.xjob.v) : false,
            // state
            isNew: false, createdIssue: false, group: null,
            phaseId: null, phaseName: '',
            activityId: null, activityName: '',
            subject: '',
            errors: [], warnings: [],
            dup: false, selected: false,
            status: 'pending', resultId: null, resultError: ''
          });
        }
        if (!rows.length) throw new Error('Không có dòng dữ liệu nào bên dưới dòng tiêu đề.');

        S.rows = rows;
        S.fileName = file.name;
        S.date1904 = date1904;
        setMsg(el.fileMsg, 'ok', 'Đã đọc <b>' + rows.length + '</b> dòng từ sheet "<b>' + esc(sheetName) + '</b>" của file ' + esc(file.name) + '.');
        validate();
      }).catch(function (e) {
        setMsg(el.fileMsg, 'err', esc(e.message || String(e)));
      });
    }

    /* ---------- Validate ---------- */
    function validate() {
      if (!S.rows.length) { updateUI(); return Promise.resolve(); }
      S.validating = true;
      S.notes = [];
      S.forms = {};
      S.issueForms = {};
      S.unknownHeaders = {};
      updateUI();
      renderSummary('Đang kiểm tra dữ liệu với Redmine…');

      var rows = S.rows.filter(function (r) { return r.status !== 'done'; });
      var today = todayYMD();

      rows.forEach(function (r) {
        r.errors = [];
        r.warnings = [];
        r.dup = false;
        r.endDate = null;
        r.days = 1;
        r.group = null;
        r.phaseId = null; r.phaseName = '';
        r.activityId = null; r.activityName = '';
        if (r.status === 'failed') { r.status = 'pending'; r.resultError = ''; }
        r.isNew = !r.createdIssue && r.issueId == null && C.isBlank(r.issueRaw) && !C.isBlank(r.newSubject);

        if (!r.isNew && r.issueId == null) {
          r.errors.push(C.isBlank(r.issueRaw) ? 'Thiếu Issue ID (hoặc điền Subject để tạo issue mới)' : 'Issue ID không hợp lệ: "' + r.issueRaw + '"');
        }
        if (!r.date) r.errors.push(C.isBlank(r.dateRaw) ? 'Thiếu ngày' : 'Ngày không hợp lệ: "' + r.dateRaw + '"');
        if (!C.isBlank(r.endRaw)) {
          if (!r.endParsed) r.errors.push('"Đến ngày" không hợp lệ: "' + r.endRaw + '"');
          else if (r.date && r.endParsed < r.date) r.errors.push('"Đến ngày" nhỏ hơn "Ngày"');
          else if (r.date && r.endParsed > r.date) {
            r.endDate = r.endParsed;
            r.days = Math.round((Date.parse(r.endDate) - Date.parse(r.date)) / 86400000) + 1;
          }
        }
        if (r.date && (r.endDate || r.date) > today) r.warnings.push('Có ngày ở tương lai');
        if (isNaN(r.hours)) r.errors.push(C.isBlank(r.hoursRaw) ? 'Thiếu số giờ' : 'Số giờ không hợp lệ: "' + r.hoursRaw + '"');
        else if (r.hours <= 0) r.errors.push('Số giờ phải lớn hơn 0');
        else if (r.hours > 24) r.errors.push('Số giờ lớn hơn 24');
        if (C.isBlank(r.comment)) r.errors.push('Thiếu Mô tả');
        if (C.isBlank(r.phaseText)) r.errors.push('Thiếu Phase');
        if (C.isBlank(r.actText)) r.errors.push('Thiếu Type of work');
      });

      // group rows that need a new issue: same project + Subject + Start date
      S.groups = [];
      var byKey = {};
      rows.forEach(function (r) {
        if (!r.isNew) return;
        var projectRef = r.project || S.pageProject;
        if (!projectRef) { r.errors.push('Thiếu Dự án (hoặc mở bookmark từ một trang của dự án)'); return; }
        if (!C.isBlank(r.startRaw) && !r.startParsed) { r.errors.push('Start date không hợp lệ: "' + r.startRaw + '"'); return; }
        var key = C.groupKey(projectRef, r.newSubject, r.startParsed || '');
        var g = byKey[key];
        if (!g) {
          g = byKey[key] = { key: key, idx: S.groups.length + 1, projectRef: projectRef, rows: [], errors: [], issueId: null, failed: false, error: '' };
          S.groups.push(g);
        }
        g.rows.push(r);
        r.group = g;
      });

      var issueIds = unique(rows.filter(function (r) { return r.issueId != null; }).map(function (r) { return r.issueId; }));

      return seq(issueIds, function (id) {
        renderSummary('Đang đọc form Log Work của issue #' + id + '…');
        return loadForm(id).then(function (f) { if (f.fatal) throw sessionExpired(); });
      }).then(function () {
        return seq(S.groups, function (g) {
          renderSummary('Đang đọc form tạo issue cho "' + g.rows[0].newSubject + '"…');
          return prepareGroup(g);
        });
      }).then(function () {
        rows.forEach(function (r) {
          r.subject = '';
          if (r.isNew) {
            var g = r.group;
            g.errors.forEach(function (e) { r.errors.push('Issue mới: ' + e); });
            if (g.wlForm) {
              if (!C.isBlank(r.phaseText) && !C.isBlank(r.actText)) {
                matchWorklogOptions(r, g.wlForm).forEach(function (e) { r.errors.push(e); });
              }
            } else {
              r.warnings.push('Chưa đọc được danh sách Phase/Type of work của dự án; sẽ kiểm tra sau khi tạo issue');
            }
            return;
          }
          if (r.issueId == null) return;
          var f = S.forms[r.issueId];
          if (!f) return;
          if (f.error) { r.errors.push(f.error); return; }
          r.subject = f.subject;
          if (!C.isBlank(r.phaseText) && !C.isBlank(r.actText)) {
            matchWorklogOptions(r, f).forEach(function (e) { r.errors.push('Issue #' + r.issueId + ': ' + e); });
          }
        });
        var unknown = Object.keys(S.unknownHeaders);
        if (unknown.length) {
          S.notes.push({ type: 'warn', text: 'Các cột sau không khớp trường nào trong form tạo issue nên bị bỏ qua: ' + unknown.join(', ') });
        }
        return checkDuplicates(rows);
      }).then(function () {
        S.rows.forEach(function (r) {
          r.selected = r.status !== 'done' && !r.errors.length && !(r.dup && el.skipDup.checked);
        });
      }).catch(function (e) {
        S.notes.push({ type: 'err', text: e.message });
      }).then(function () {
        S.validating = false;
        renderTable();
        renderSummary();
        updateUI();
      });
    }

    function checkDuplicates(rows) {
      var ok = rows.filter(function (r) { return !r.errors.length; });
      var keyOf = function (r) {
        var issuePart = r.issueId || ('new:' + (r.group ? r.group.key : ''));
        return C.dupKey(issuePart, r.date + (r.endDate ? '~' + r.endDate : ''), r.hours, r.comment);
      };
      var counts = {};
      ok.forEach(function (r) { counts[keyOf(r)] = (counts[keyOf(r)] || 0) + 1; });
      ok.forEach(function (r) { if (counts[keyOf(r)] > 1) r.warnings.push('Trùng với dòng khác trong file'); });

      if (!S.user || !ok.length) return Promise.resolve();
      var from = ok.map(function (r) { return r.date; }).sort()[0];
      var to = ok.map(function (r) { return r.endDate || r.date; }).sort().pop();
      return fetchEntries(S.user.id, from, to).then(function (entries) {
        var existing = {};
        var dayTotal = {};
        entries.forEach(function (e) {
          existing[C.dupKey(e.issue && e.issue.id, e.spent_on, e.hours, e.comments)] = true;
          dayTotal[e.spent_on] = (dayTotal[e.spent_on] || 0) + Number(e.hours || 0);
        });
        ok.forEach(function (r) {
          if (r.issueId && !r.endDate && existing[C.dupKey(r.issueId, r.date, r.hours, r.comment)]) {
            r.dup = true;
            r.warnings.push('Đã có trên Redmine');
          }
        });
        var newTotal = {};
        ok.forEach(function (r) {
          if (r.dup) return;
          for (var i = 0; i < r.days; i++) {
            var d = addDays(r.date, i);
            newTotal[d] = (newTotal[d] || 0) + r.hours;
          }
        });
        ok.forEach(function (r) {
          if (r.dup) return;
          for (var i = 0; i < r.days; i++) {
            var d = addDays(r.date, i);
            var total = C.round2((dayTotal[d] || 0) + (newTotal[d] || 0));
            if (total > MAX_DAY_HOURS) {
              r.warnings.push('Tổng ngày ' + C.fmtDMY(d) + ' sẽ là ' + total + 'h (đã có ' + C.round2(dayTotal[d] || 0) + 'h)');
              break;
            }
          }
        });
      }, function (e) {
        S.notes.push({ type: 'warn', text: 'Không kiểm tra được worklog trùng: ' + e.message });
      });
    }

    /* ---------- Import ---------- */
    function ensureIssue(r) {
      if (!r.isNew) return Promise.resolve();
      var g = r.group;
      var step;
      if (g.issueId) step = Promise.resolve();
      else if (g.failed) return Promise.reject(new Error('Không tạo được issue: ' + g.error));
      else {
        step = createIssue(g).then(function (id) {
          g.issueId = id;
          g.statusOk = false;
          g.rows.forEach(function (x) {
            x.issueId = id;
            x.createdIssue = true;
            x.subject = x.newSubject;
            if (x !== r) renderRow(x);
          });
        }, function (e) {
          if (e.fatal) throw e;
          g.failed = true;
          g.error = e.message;
          throw new Error('Không tạo được issue: ' + e.message);
        });
      }
      return step.then(function () {
        r.issueId = g.issueId;
        if (g.statusOk) return null;
        // A new issue starts as "Open", which does not accept worklogs: move it to the chosen status first.
        return setIssueStatus(g.issueId, S.newStatus).then(function () {
          g.statusOk = true;
        }, function (e) {
          if (e.fatal) throw e;
          throw new Error('Đã tạo issue #' + g.issueId + ' nhưng chưa chuyển được trạng thái: ' + e.message +
            '. Hãy sửa ô "Trạng thái chuyển sang…" (hoặc đổi trạng thái issue thủ công) rồi bấm Import để log tiếp');
        });
      });
    }

    function ensureWorklogIds(r) {
      if (!r.isNew) return Promise.resolve();
      return loadForm(r.issueId).then(function (f) {
        if (f.fatal) throw sessionExpired();
        if (f.error) throw new Error('Đã tạo issue #' + r.issueId + ' nhưng ' + f.error);
        var errs = matchWorklogOptions(r, f);
        if (errs.length) throw new Error('Đã tạo issue #' + r.issueId + ' nhưng ' + errs.join('; '));
      });
    }

    function runImport() {
      var todo = S.rows.filter(function (r) { return r.selected && !r.errors.length && r.status !== 'done'; });
      if (!todo.length) return;
      var newGroups = unique(todo.filter(function (r) { return r.isNew && r.group && !r.group.issueId; }).map(function (r) { return r.group.idx; }));
      var msg = (newGroups.length ? 'Tạo ' + newGroups.length + ' issue mới và log work ' : 'Log work ') +
        todo.length + ' dòng (tổng ' + sumHours(todo) + 'h) lên Redmine?';
      S.newStatus = el.newStatus.value.trim();
      S.finalSteps = el.finalStatus.value.split(/\s*(?:,|;|>|→)\s*/).map(function (s) { return s.trim(); }).filter(Boolean);
      if (newGroups.length && S.newStatus) msg += '\nIssue mới sẽ được chuyển sang "' + S.newStatus + '" trước khi log work.';
      if (newGroups.length && S.finalSteps.length) msg += '\nLog xong toàn bộ, issue mới sẽ được chuyển lần lượt: ' + S.finalSteps.join(' → ') + '.';
      if (!window.confirm(msg)) return;

      S.running = true;
      S.stop = false;
      S.notes = [];
      updateUI();
      var done = 0;
      el.progressWrap.hidden = false;
      el.bar.style.width = '0%';

      seq(todo, function (r) {
        if (S.stop) return null;
        r.status = 'running';
        renderRow(r);
        return ensureIssue(r)
          .then(function () { return ensureWorklogIds(r); })
          .then(function () { return postWorklog(r); })
          .then(function (res) {
            r.status = 'done';
            r.selected = false;
            r.resultId = res.id;
          }, function (e) {
            r.status = 'failed';
            r.resultError = e.message;
            if (e.fatal) {
              S.stop = true;
              S.notes.push({ type: 'err', text: e.message + '. Đã dừng import.' });
            }
          }).then(function () {
            done++;
            el.bar.style.width = Math.round(done * 100 / todo.length) + '%';
            renderRow(r);
            renderSummary();
          });
      }).then(function () {
        // Final statuses in order (e.g. Completed -> Closed) for new issues whose worklogs are ALL done.
        var steps = S.finalSteps || [];
        if (!steps.length || S.stop) return null;
        var groups = S.groups.filter(function (g) { return g.issueId && !g.closedOk; });
        return seq(groups, function (g) {
          var allDone = g.rows.every(function (x) { return x.status === 'done'; });
          if (!allDone) {
            S.notes.push({ type: 'warn', text: 'Issue #' + g.issueId + ' chưa được chuyển sang ' + steps.join(' → ') + ' vì còn dòng log work chưa thành công. Sửa lỗi rồi bấm Import lại, web sẽ chuyển sau.' });
            return null;
          }
          g.finalStep = g.finalStep || 0;   // resume from the step that failed last time
          var failed = false;
          return seq(steps.slice(g.finalStep), function (name) {
            if (failed) return null;
            renderSummary('Đang chuyển issue #' + g.issueId + ' sang "' + name + '"…');
            return setIssueStatus(g.issueId, name).then(function () {
              g.finalStep++;
            }, function (e) {
              failed = true;
              S.notes.push({ type: 'warn', text: 'Đã log work xong nhưng chưa chuyển được issue #' + g.issueId + ' sang "' + name + '": ' + e.message });
            });
          }).then(function () {
            if (!failed) g.closedOk = true;
          });
        });
      }).then(function () {
        S.running = false;
        var ok = todo.filter(function (r) { return r.status === 'done'; }).length;
        var fail = todo.filter(function (r) { return r.status === 'failed'; }).length;
        var created = S.groups.filter(function (g) { return g.issueId; }).length;
        var closed = S.groups.filter(function (g) { return g.closedOk; }).length;
        S.notes.push({
          type: fail ? 'warn' : 'ok',
          text: 'Hoàn tất: ' + (created ? 'đã tạo ' + created + ' issue mới' + (closed ? ' (' + closed + ' issue đã chuyển xong trạng thái' + (S.finalSteps.length ? ' "' + S.finalSteps[S.finalSteps.length - 1] + '"' : '') + ')' : '') + ', ' : '') +
            ok + ' dòng log work thành công' +
            (fail ? ', ' + fail + ' dòng lỗi (sửa file rồi chọn lại file, hoặc bấm Import để thử lại)' : '') +
            (done < todo.length ? ', ' + (todo.length - done) + ' dòng chưa chạy' : '') + '.'
        });
        renderTable();
        renderSummary();
        updateUI();
      });
    }

    /* ---------- Export ---------- */
    function exportResult() {
      var XLSX = window.XLSX;
      var aoa = [['Dòng Excel', 'Issue ID', 'Issue mới', 'Subject', 'Ngày', 'Đến ngày', 'Số giờ', 'Phase', 'Type of work', 'Mô tả', 'OT', 'X-Jobs', 'Kết quả', 'Worklog ID', 'Lỗi / Cảnh báo']];
      S.rows.forEach(function (r) {
        var result = r.status === 'done' ? 'Thành công'
          : r.status === 'failed' ? 'Lỗi'
          : r.errors.length ? 'Không hợp lệ'
          : r.dup && !r.selected ? 'Bỏ qua (trùng)'
          : 'Chưa import';
        var notes = [].concat(r.status === 'failed' ? [r.resultError] : [], r.errors, r.warnings).join('; ');
        aoa.push([
          r.rowNum,
          r.issueId != null ? r.issueId : r.issueRaw,
          r.createdIssue ? 'Đã tạo' : r.isNew ? 'Chưa tạo' : '',
          r.subject || r.newSubject,
          r.date ? C.fmtDMY(r.date) : r.dateRaw,
          r.endDate ? C.fmtDMY(r.endDate) : r.endRaw,
          isNaN(r.hours) ? r.hoursRaw : r.hours,
          r.phaseName || r.phaseText,
          r.activityName || r.actText,
          r.comment,
          r.ot ? 'x' : '',
          r.xjob ? 'x' : '',
          result,
          r.resultId || '',
          notes
        ]);
      });
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = [{ wch: 8 }, { wch: 9 }, { wch: 9 }, { wch: 30 }, { wch: 11 }, { wch: 11 }, { wch: 7 }, { wch: 15 }, { wch: 12 }, { wch: 40 }, { wch: 4 }, { wch: 6 }, { wch: 14 }, { wch: 11 }, { wch: 50 }];
      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Ket qua');
      XLSX.writeFile(wb, (S.fileName || 'worklog').replace(/\.[^.]+$/, '') + '_ket-qua.xlsx');
    }

    /* ---------- Rendering ---------- */
    function issueCell(r) {
      if (r.issueId != null) {
        return '<a href="' + esc(S.baseUrl + '/issues/' + r.issueId) + '" target="_blank" rel="noopener">#' + r.issueId + '</a>' +
          (r.createdIssue ? ' <span class="swi-tag swi-new">mới tạo</span>' : '') +
          (r.subject || r.newSubject ? '<div class="swi-sub">' + esc(r.subject || r.newSubject) + '</div>' : '');
      }
      if (r.isNew) {
        var g = r.group;
        return '<span class="swi-tag swi-new">Tạo mới' + (g ? ' #' + g.idx : '') + '</span>' +
          '<div class="swi-sub">' + esc(r.newSubject) + '</div>' +
          (g && g.rows.length > 1 ? '<div class="swi-sub">' + g.rows.length + ' dòng chung issue này</div>' : '');
      }
      return '<span class="swi-bad">' + esc(r.issueRaw) + '</span>';
    }

    function rowHtml(r, i) {
      var cls = r.status === 'done' ? 'swi-row-ok'
        : r.status === 'failed' || r.errors.length ? 'swi-row-err'
        : r.warnings.length ? 'swi-row-warn' : '';
      var st;
      if (r.status === 'done') st = '<div class="swi-tag swi-ok">✓ Đã log' + (r.resultId ? ' (#' + esc(r.resultId) + ')' : '') + '</div>';
      else if (r.status === 'running') st = '<div class="swi-tag swi-run">Đang gửi…</div>';
      else if (r.status === 'failed') st = '<div class="swi-tag swi-err">✗ ' + esc(r.resultError) + '</div>';
      else if (r.errors.length) st = r.errors.map(function (e) { return '<div class="swi-tag swi-err">✗ ' + esc(e) + '</div>'; }).join('');
      else st = '<div class="swi-tag swi-ok">Hợp lệ</div>';
      if (r.status !== 'done' && r.status !== 'running') {
        st += r.warnings.map(function (w) { return '<div class="swi-tag swi-warn">⚠ ' + esc(w) + '</div>'; }).join('');
      }
      var date = r.date ? C.fmtDMY(r.date) : '<span class="swi-bad">' + esc(r.dateRaw) + '</span>';
      if (r.endDate) date += '<div class="swi-sub">→ ' + C.fmtDMY(r.endDate) + ' (' + r.days + ' ngày)</div>';
      else if (!C.isBlank(r.endRaw) && !r.endParsed) date += '<div class="swi-bad">→ ' + esc(r.endRaw) + '</div>';
      var flags = [r.ot ? 'OT' : '', r.xjob ? 'XJ' : ''].filter(Boolean).join(', ');
      var disabled = r.errors.length || r.status === 'done' || S.running || S.validating;
      return '<tr class="' + cls + '" data-i="' + i + '">' +
        '<td><input type="checkbox" data-sel="' + i + '"' + (r.selected ? ' checked' : '') + (disabled ? ' disabled' : '') + '></td>' +
        '<td>' + r.rowNum + '</td>' +
        '<td>' + issueCell(r) + '</td>' +
        '<td class="swi-nowrap">' + date + '</td>' +
        '<td>' + (isNaN(r.hours) ? '<span class="swi-bad">' + esc(r.hoursRaw) + '</span>' : r.hours) + '</td>' +
        '<td>' + esc(r.phaseName || r.phaseText) + '</td>' +
        '<td>' + esc(r.activityName || r.actText) + '</td>' +
        '<td class="swi-comment">' + esc(r.comment) + '</td>' +
        '<td>' + flags + '</td>' +
        '<td>' + st + '</td>' +
        '</tr>';
    }

    function renderTable() {
      el.tbody.innerHTML = S.rows.map(rowHtml).join('');
      syncSelAll();
    }

    function renderRow(r) {
      var i = S.rows.indexOf(r);
      var tr = el.tbody.querySelector('tr[data-i="' + i + '"]');
      if (tr) tr.outerHTML = rowHtml(r, i);
    }

    function syncSelAll() {
      var selectable = S.rows.filter(function (r) { return !r.errors.length && r.status !== 'done'; });
      el.selAll.checked = selectable.length > 0 && selectable.every(function (r) { return r.selected; });
      el.selAll.disabled = !selectable.length || S.running || S.validating;
    }

    function renderSummary(loadingText) {
      if (loadingText) {
        el.summary.innerHTML = '<div class="swi-msg">' + esc(loadingText) + '</div>';
        return;
      }
      var rows = S.rows;
      var pending = rows.filter(function (r) { return r.status !== 'done'; });
      var err = pending.filter(function (r) { return r.errors.length; });
      var warn = pending.filter(function (r) { return !r.errors.length && r.warnings.length; });
      var dup = pending.filter(function (r) { return r.dup; });
      var done = rows.filter(function (r) { return r.status === 'done'; });
      var failed = rows.filter(function (r) { return r.status === 'failed'; });
      var sel = rows.filter(function (r) { return r.selected; });
      var toCreate = unique(sel.filter(function (r) { return r.isNew && r.group && !r.group.issueId; }).map(function (r) { return r.group.idx; }));
      var created = S.groups.filter(function (g) { return g.issueId; });
      var html = '<div class="swi-stats">' +
        '<span>Tổng: <b>' + rows.length + '</b> dòng / <b>' + sumHours(rows) + 'h</b></span>' +
        '<span class="swi-c-err">✗ Lỗi: <b>' + err.length + '</b></span>' +
        '<span class="swi-c-warn">⚠ Cảnh báo: <b>' + warn.length + '</b></span>' +
        (dup.length ? '<span>Trùng Redmine: <b>' + dup.length + '</b></span>' : '') +
        (toCreate.length ? '<span class="swi-c-new">Issue sẽ tạo: <b>' + toCreate.length + '</b></span>' : '') +
        (created.length ? '<span class="swi-c-ok">Issue đã tạo: <b>' + created.length + '</b></span>' : '') +
        '<span class="swi-c-ok">✓ Đã log: <b>' + done.length + '</b></span>' +
        (failed.length ? '<span class="swi-c-err">Log lỗi: <b>' + failed.length + '</b></span>' : '') +
        '<span>Đang chọn: <b>' + sel.length + '</b> dòng / <b>' + sumHours(sel) + 'h</b></span>' +
        '</div>';
      html += S.notes.map(function (n) { return '<div class="swi-msg swi-' + n.type + '">' + esc(n.text) + '</div>'; }).join('');
      el.summary.innerHTML = html;
    }

    function updateUI() {
      el.step2.classList.toggle('swi-disabled', !loggedIn);
      el.file.disabled = !loggedIn || S.running;
      el.step3.hidden = !S.rows.length;
      var anySel = S.rows.some(function (r) { return r.selected; });
      root.querySelector('[data-act="import"]').disabled = S.running || S.validating || !anySel;
      root.querySelector('[data-act="stop"]').hidden = !S.running;
      root.querySelector('[data-act="revalidate"]').disabled = S.running || S.validating;
      root.querySelector('[data-act="export"]').disabled = S.running || !S.rows.length;
      el.skipDup.disabled = S.running || S.validating;
      syncSelAll();
    }

    /* ---------- Events ---------- */
    root.addEventListener('click', function (ev) {
      var btn = ev.target.closest('[data-act]');
      if (!btn || !root.contains(btn) || btn.disabled) return;
      var act = btn.getAttribute('data-act');
      if (act === 'usekey') useKey(el.key.value);
      else if (act === 'template') downloadTemplate(S.lastForm && S.lastForm.phases, S.lastForm && S.lastForm.activities);
      else if (act === 'import') runImport();
      else if (act === 'stop') { S.stop = true; btn.disabled = true; }
      else if (act === 'revalidate') validate();
      else if (act === 'export') exportResult();
      else if (act === 'close' && opts.onClose) opts.onClose();
    });

    root.addEventListener('change', function (ev) {
      var t = ev.target;
      if (t === el.file) {
        loadFile(t.files && t.files[0]);
        t.value = '';
      } else if (t === el.skipDup) {
        S.rows.forEach(function (r) {
          if (r.dup && r.status !== 'done' && !r.errors.length) r.selected = !t.checked;
        });
        renderTable(); renderSummary(); updateUI();
      } else if (t === el.selAll) {
        S.rows.forEach(function (r) {
          if (!r.errors.length && r.status !== 'done') r.selected = t.checked;
        });
        renderTable(); renderSummary(); updateUI();
      } else if (t.hasAttribute('data-sel')) {
        var r = S.rows[+t.getAttribute('data-sel')];
        if (r) r.selected = t.checked;
        renderSummary(); updateUI();
      }
    });

    el.key.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') useKey(el.key.value); });

    ['dragenter', 'dragover'].forEach(function (type) {
      el.drop.addEventListener(type, function (ev) {
        ev.preventDefault();
        if (loggedIn) el.drop.classList.add('swi-over');
      });
    });
    ['dragleave', 'drop'].forEach(function (type) {
      el.drop.addEventListener(type, function (ev) {
        ev.preventDefault();
        el.drop.classList.remove('swi-over');
      });
    });
    el.drop.addEventListener('drop', function (ev) {
      if (!loggedIn) return;
      loadFile(ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0]);
    });

    showAccount();
    updateUI();
    if (loggedIn) autoKey();
  }

  window.SWIApp = { mount: mount, downloadTemplate: downloadTemplate };
})();
