/*
 * Shiba Import Worklog - UI + FIS Worklog plugin calls.
 * Runs INSIDE a Redmine page (loaded by js/inject.js), so requests are same-origin and use the
 * logged-in session + Rails CSRF token, exactly like the "Log Work" form:
 *   GET  /issues/:id/fis_worklogs/new   -> HTML form (authenticity_token, Phase + Type of work options)
 *   POST /issues/:id/fis_worklogs       -> form data worklog[...]; 200 JSON on success, 422 JSON on error
 * The REST API key (optional) is only used to read existing time entries for duplicate checks.
 *
 * Requires: window.XLSX (SheetJS) and window.SWICore (js/core.js).
 * Usage: SWIApp.mount(element, { baseUrl: string, onClose?: function })
 *        SWIApp.downloadTemplate(phases?, activities?)
 */
(function () {
  'use strict';

  var C = window.SWICore;
  var MAX_DAY_HOURS = 8;
  // Fallback lists for the template only (real options are read per issue from Redmine).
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

  function sumHours(rows) {
    return C.round2(rows.reduce(function (s, r) { return s + (isNaN(r.hours) ? 0 : r.hours * (r.days || 1)); }, 0));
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

  /* ---------- Template (also used by index.html) ---------- */
  function downloadTemplate(phases, activities) {
    var XLSX = window.XLSX;
    if (!XLSX) return;
    var ph = (phases && phases.length ? phases.map(function (o) { return o.name; }) : SAMPLE_PHASES);
    var ac = (activities && activities.length ? activities.map(function (o) { return o.name; }) : SAMPLE_ACTIVITIES);
    var d = C.fmtDMY(todayYMD());
    var data = [
      ['Issue ID', 'Ngày', 'Đến ngày', 'Số giờ', 'Phase', 'Type of work', 'Mô tả', 'OT', 'X-Jobs'],
      [186611, d, '', 4, ph[0], ac[0], 'Phân tích yêu cầu chức năng A', '', ''],
      [186611, d, '', 2, ph[Math.min(2, ph.length - 1)], ac[Math.min(3, ac.length - 1)], 'Họp review với khách hàng', 'x', ''],
      [186611, C.fmtDMY(addDays(todayYMD(), -4)), C.fmtDMY(addDays(todayYMD(), -2)), 8, ph[0], ac[0], 'Ví dụ log theo khoảng ngày: điền cột "Đến ngày"', '', '']
    ];
    var ws = XLSX.utils.aoa_to_sheet(data);
    ws['!cols'] = [{ wch: 10 }, { wch: 12 }, { wch: 12 }, { wch: 8 }, { wch: 16 }, { wch: 14 }, { wch: 45 }, { wch: 5 }, { wch: 7 }];

    var guide = [
      ['HƯỚNG DẪN NHẬP WORKLOG (Redmine FIS)'],
      [''],
      ['Cột', 'Bắt buộc', 'Cách nhập'],
      ['Issue ID', 'Có', 'Số issue: 186611, #186611 hoặc dán link .../issues/186611'],
      ['Ngày', 'Có', 'dd/mm/yyyy (ví dụ 30/11/2026) hoặc ô kiểu Date của Excel'],
      ['Đến ngày', 'Không', 'Chỉ điền khi log theo khoảng ngày (Period). Số giờ khi đó là số giờ MỖI NGÀY'],
      ['Số giờ', 'Có', 'Hour per day: 4 | 1,5 | 1.5 | 1:30 | 1h30 | 90p'],
      ['Phase', 'Có', 'Tên Phase đúng như trong form Log Work (mỗi dự án có thể khác nhau)'],
      ['Type of work', 'Có', 'Tên Type of work đúng như trong form Log Work'],
      ['Mô tả', 'Có', 'Description'],
      ['OT', 'Không', 'Ghi x nếu là làm thêm giờ'],
      ['X-Jobs', 'Không', 'Ghi x nếu là X-Jobs'],
      [''],
      ['Ghi chú', '', 'Web đọc sheet tên "Worklogs" (nếu có), nếu không thì đọc sheet đầu tiên. Dòng tiêu đề có thể nằm trong 10 dòng đầu.'],
      ['', '', 'Sheet "Danh muc" là danh sách tham khảo; web luôn kiểm tra lại với danh sách thật của từng issue.']
    ];
    var wsGuide = XLSX.utils.aoa_to_sheet(guide);
    wsGuide['!cols'] = [{ wch: 12 }, { wch: 10 }, { wch: 100 }];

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
    var S = {
      baseUrl: String(opts.baseUrl || window.location.origin).replace(/[?#].*$/, '').replace(/\/+$/, ''),
      csrf: (document.querySelector('meta[name="csrf-token"]') || {}).content || '',
      apiKey: '',
      user: null,
      forms: {},          // issueId -> { phases, activities, token, subject } | { error }
      lastForm: null,
      rows: [],
      fileName: '',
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
      if (S.user) html += '<br>Kiểm tra trùng: <b>bật</b> (đã có API key).';
      else html += '<br>Kiểm tra trùng: <b>tắt</b>, vì chưa có API key. Bạn vẫn import bình thường được.';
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

    /* ---------- FIS worklog form ---------- */
    function loadForm(issueId) {
      if (S.forms[issueId]) return Promise.resolve(S.forms[issueId]);
      return fetch(S.baseUrl + '/issues/' + issueId + '/fis_worklogs/new', {
        credentials: 'same-origin',
        cache: 'no-store',
        headers: { 'X-Requested-With': 'XMLHttpRequest', 'Accept': 'text/html, */*' }
      }).then(function (res) {
        if (/\/login(\?|$)/.test(res.url)) return { error: 'Phiên đăng nhập đã hết hạn, hãy đăng nhập lại Redmine', fatal: true };
        if (res.status === 404) return { error: 'Không tìm thấy issue #' + issueId };
        if (res.status === 403) return { error: 'Bạn không có quyền log work vào issue #' + issueId };
        if (!res.ok) return { error: 'Không mở được form Log Work của issue #' + issueId + ' (HTTP ' + res.status + ')' };
        return res.text().then(function (html) {
          var doc = new DOMParser().parseFromString(html, 'text/html');
          var opts = function (name) {
            var sel = doc.querySelector('select[name="' + name + '"]');
            if (!sel) return null;
            return Array.prototype.filter.call(sel.options, function (o) { return o.value !== ''; })
              .map(function (o) { return { id: o.value, name: o.textContent.trim() }; });
          };
          var phases = opts('worklog[phase]');
          var activities = opts('worklog[activity_id]');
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
          if (/\/login(\?|$)/.test(res.url)) {
            var e1 = new Error('Phiên đăng nhập đã hết hạn, hãy đăng nhập lại Redmine');
            e1.fatal = true;
            throw e1;
          }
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
        for (var r = range.s.r; r <= Math.min(range.e.r, range.s.r + 9); r++) {
          var texts = [];
          for (var c = range.s.c; c <= range.e.c; c++) texts.push(cellText(at(r, c)));
          var det = C.detectColumns(texts);
          if (det.date != null && det.hours != null) {
            headerRow = r;
            cols = det;
            break;
          }
        }
        if (headerRow < 0) {
          throw new Error('Không tìm thấy dòng tiêu đề trong sheet "' + sheetName + '". Cần ít nhất cột "Ngày" và "Số giờ" (xem file mẫu).');
        }
        var missing = [['issue', 'Issue ID'], ['phase', 'Phase'], ['activity', 'Type of work'], ['comment', 'Mô tả']]
          .filter(function (x) { return cols[x[0]] == null; }).map(function (x) { return x[1]; });
        if (missing.length) throw new Error('File thiếu cột: ' + missing.join(', ') + '. Hãy dùng file mẫu.');

        var get = function (row, field) {
          return cols[field] == null ? undefined : at(row, range.s.c + cols[field]);
        };
        var rows = [];
        for (var rr = headerRow + 1; rr <= range.e.r; rr++) {
          var cells = {};
          Object.keys(cols).forEach(function (f) { cells[f] = get(rr, f); });
          var hasData = Object.keys(cells).some(function (f) { return cells[f] && !C.isBlank(cells[f].v); });
          if (!hasData) continue;

          var cH = cells.hours;
          var hoursVal = NaN;
          if (cH && !C.isBlank(cH.v)) {
            var isTime = cH.t === 'n' && !!cH.z && XLSX.SSF.is_date(cH.z);
            hoursVal = C.parseHours(cH.v, isTime);
          }
          var cD = cells.date;
          var cE = cells.endDate;
          var cCm = cells.comment;
          rows.push({
            rowNum: rr + 1,
            issueRaw: cellText(cells.issue),
            issueId: cells.issue ? C.parseIssueId(cells.issue.v) : null,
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
        if (r.status === 'failed') { r.status = 'pending'; r.resultError = ''; }

        if (r.issueId == null) r.errors.push(C.isBlank(r.issueRaw) ? 'Thiếu Issue ID' : 'Issue ID không hợp lệ: "' + r.issueRaw + '"');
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

      var issueIds = unique(rows.filter(function (r) { return r.issueId != null; }).map(function (r) { return r.issueId; }));
      var fatal = null;

      return seq(issueIds, function (id) {
        if (fatal) return null;
        renderSummary('Đang đọc form Log Work của issue #' + id + '…');
        return loadForm(id).then(function (f) { if (f.fatal) fatal = f.error; });
      }).then(function () {
        if (fatal) throw new Error(fatal);
        rows.forEach(function (r) {
          r.phaseId = null; r.phaseName = '';
          r.activityId = null; r.activityName = '';
          r.subject = '';
          if (r.issueId == null) return;
          var f = S.forms[r.issueId];
          if (!f) return;
          if (f.error) { r.errors.push(f.error); return; }
          r.subject = f.subject;
          if (!C.isBlank(r.phaseText)) {
            var p = C.matchOption(r.phaseText, f.phases);
            if (p) { r.phaseId = p.id; r.phaseName = p.name; }
            else r.errors.push('Issue #' + r.issueId + ' không có Phase "' + r.phaseText + '". Phase hợp lệ: ' + f.phases.map(function (o) { return o.name; }).join(', '));
          }
          if (!C.isBlank(r.actText)) {
            var a = C.matchOption(r.actText, f.activities);
            if (a) { r.activityId = a.id; r.activityName = a.name; }
            else r.errors.push('Issue #' + r.issueId + ' không có Type of work "' + r.actText + '". Hợp lệ: ' + f.activities.map(function (o) { return o.name; }).join(', '));
          }
        });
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
      var keyOf = function (r) { return C.dupKey(r.issueId, r.date + (r.endDate ? '~' + r.endDate : ''), r.hours, r.comment); };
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
          if (!r.endDate && existing[C.dupKey(r.issueId, r.date, r.hours, r.comment)]) {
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
    function runImport() {
      var todo = S.rows.filter(function (r) { return r.selected && !r.errors.length && r.status !== 'done'; });
      if (!todo.length) return;
      if (!window.confirm('Log work ' + todo.length + ' dòng (tổng ' + sumHours(todo) + 'h) lên Redmine?')) return;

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
        return postWorklog(r).then(function (res) {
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
        S.running = false;
        var ok = todo.filter(function (r) { return r.status === 'done'; }).length;
        var fail = todo.filter(function (r) { return r.status === 'failed'; }).length;
        S.notes.push({
          type: fail ? 'warn' : 'ok',
          text: 'Hoàn tất: ' + ok + ' dòng thành công' + (fail ? ', ' + fail + ' dòng lỗi (sửa file rồi chọn lại file, hoặc bấm Import để thử lại)' : '') +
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
      var aoa = [['Dòng Excel', 'Issue ID', 'Tên issue', 'Ngày', 'Đến ngày', 'Số giờ', 'Phase', 'Type of work', 'Mô tả', 'OT', 'X-Jobs', 'Kết quả', 'Worklog ID', 'Lỗi / Cảnh báo']];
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
          r.subject,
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
      ws['!cols'] = [{ wch: 8 }, { wch: 9 }, { wch: 30 }, { wch: 11 }, { wch: 11 }, { wch: 7 }, { wch: 15 }, { wch: 12 }, { wch: 40 }, { wch: 4 }, { wch: 6 }, { wch: 14 }, { wch: 11 }, { wch: 50 }];
      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Ket qua');
      XLSX.writeFile(wb, (S.fileName || 'worklog').replace(/\.[^.]+$/, '') + '_ket-qua.xlsx');
    }

    /* ---------- Rendering ---------- */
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
      var issue = r.issueId != null
        ? '<a href="' + esc(S.baseUrl + '/issues/' + r.issueId) + '" target="_blank" rel="noopener">#' + r.issueId + '</a>' +
          (r.subject ? '<div class="swi-sub">' + esc(r.subject) + '</div>' : '')
        : '<span class="swi-bad">' + esc(r.issueRaw) + '</span>';
      var date = r.date ? C.fmtDMY(r.date) : '<span class="swi-bad">' + esc(r.dateRaw) + '</span>';
      if (r.endDate) date += '<div class="swi-sub">→ ' + C.fmtDMY(r.endDate) + ' (' + r.days + ' ngày)</div>';
      else if (!C.isBlank(r.endRaw) && !r.endParsed) date += '<div class="swi-bad">→ ' + esc(r.endRaw) + '</div>';
      var flags = [r.ot ? 'OT' : '', r.xjob ? 'XJ' : ''].filter(Boolean).join(', ');
      var disabled = r.errors.length || r.status === 'done' || S.running || S.validating;
      return '<tr class="' + cls + '" data-i="' + i + '">' +
        '<td><input type="checkbox" data-sel="' + i + '"' + (r.selected ? ' checked' : '') + (disabled ? ' disabled' : '') + '></td>' +
        '<td>' + r.rowNum + '</td>' +
        '<td>' + issue + '</td>' +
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
      var html = '<div class="swi-stats">' +
        '<span>Tổng: <b>' + rows.length + '</b> dòng / <b>' + sumHours(rows) + 'h</b></span>' +
        '<span class="swi-c-err">✗ Lỗi: <b>' + err.length + '</b></span>' +
        '<span class="swi-c-warn">⚠ Cảnh báo: <b>' + warn.length + '</b></span>' +
        (dup.length ? '<span>Trùng Redmine: <b>' + dup.length + '</b></span>' : '') +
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
