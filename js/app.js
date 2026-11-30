/*
 * Shiba Import Worklog - UI + Redmine REST API.
 * Requires: window.XLSX (SheetJS) and window.SWICore (js/core.js).
 * Usage: SWIApp.mount(element, { mode: 'direct' | 'inject', baseUrl?: string, onClose?: function })
 */
(function () {
  'use strict';

  var C = window.SWICore;
  var MAX_DAY_HOURS = 8;
  var DEFAULT_REDMINE_URL = 'https://redmine.fis.com.vn';

  var store = {
    get: function (k) {
      try { return window.localStorage.getItem(k); } catch (e) { return null; }
    },
    set: function (k, v) {
      try {
        if (v == null) window.localStorage.removeItem(k);
        else window.localStorage.setItem(k, v);
      } catch (e) { /* storage blocked: ignore */ }
    }
  };

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function normalizeUrl(u) {
    u = String(u || '').trim();
    if (!u) return '';
    if (!/^https?:\/\//i.test(u)) u = 'https://' + u;
    return u.replace(/[?#].*$/, '').replace(/\/+$/, '');
  }

  function todayYMD() {
    var d = new Date();
    return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
  }

  function sumHours(rows) {
    return C.round2(rows.reduce(function (s, r) { return s + (isNaN(r.hours) ? 0 : r.hours); }, 0));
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

  function template(mode) {
    var inject = mode === 'inject';
    return '' +
      '<div class="swi-root">' +
      '<div class="swi-head">' +
      '  <div class="swi-title">🐕 Shiba Import Worklog <span class="swi-badge">' + (inject ? 'Chạy trên Redmine' : 'Kết nối trực tiếp') + '</span></div>' +
      (inject ? '  <button type="button" class="swi-btn" data-act="close" title="Đóng (Esc)">✕ Đóng</button>' : '') +
      '</div>' +

      '<section class="swi-card">' +
      '  <h2>1. Kết nối Redmine</h2>' +
      '  <div class="swi-form">' +
      '    <label>Địa chỉ Redmine<input type="text" data-el="url" placeholder="https://redmine.congty.vn"' + (inject ? ' readonly' : '') + '></label>' +
      '    <label>API key<span class="swi-inline"><input type="password" data-el="key" placeholder="My account → API access key" autocomplete="off">' +
      (inject ? '<button type="button" class="swi-btn" data-act="fetchkey">Lấy tự động</button>' : '') +
      '<button type="button" class="swi-btn" data-act="togglekey" title="Hiện/ẩn">👁</button></span></label>' +
      '    <label class="swi-check"><input type="checkbox" data-el="remember"> Ghi nhớ API key trên trình duyệt này</label>' +
      '  </div>' +
      '  <div class="swi-actions"><button type="button" class="swi-btn swi-primary" data-act="connect">Kết nối</button></div>' +
      '  <div class="swi-msg" data-el="connMsg"></div>' +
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
      '  <label class="swi-check"><input type="checkbox" data-el="skipDup" checked> Bỏ qua dòng đã có trên Redmine (trùng issue, ngày, số giờ, ghi chú)</label>' +
      '  <div class="swi-actions">' +
      '    <button type="button" class="swi-btn swi-primary" data-act="import">⬆ Import lên Redmine</button>' +
      '    <button type="button" class="swi-btn swi-danger" data-act="stop" hidden>■ Dừng</button>' +
      '    <button type="button" class="swi-btn" data-act="export">⬇ Tải file kết quả</button>' +
      '  </div>' +
      '  <div class="swi-progress" data-el="progressWrap" hidden><div data-el="bar"></div></div>' +
      '  <div class="swi-table-wrap"><table class="swi-table">' +
      '    <thead><tr>' +
      '      <th><input type="checkbox" data-el="selAll" title="Chọn tất cả"></th>' +
      '      <th>Dòng</th><th>Issue</th><th>Ngày</th><th>Giờ</th><th>Hoạt động</th><th>Ghi chú</th><th>User</th><th>Trạng thái</th>' +
      '    </tr></thead>' +
      '    <tbody data-el="tbody"></tbody>' +
      '  </table></div>' +
      '</section>' +
      '</div>';
  }

  function mount(root, opts) {
    opts = opts || {};
    var S = {
      mode: opts.mode === 'inject' ? 'inject' : 'direct',
      baseUrl: '',
      apiKey: '',
      user: null,
      activities: [],
      connected: false,
      rows: [],
      fileName: '',
      validating: false,
      running: false,
      stop: false,
      notes: []
    };

    root.innerHTML = template(S.mode);
    var el = {};
    Array.prototype.forEach.call(root.querySelectorAll('[data-el]'), function (n) {
      el[n.getAttribute('data-el')] = n;
    });

    /* ---------- init prefs ---------- */
    if (S.mode === 'inject') {
      el.url.value = normalizeUrl(opts.baseUrl || window.location.origin);
    } else {
      el.url.value = store.get('swi.url') || DEFAULT_REDMINE_URL;
    }
    var savedKey = store.get('swi.key');
    if (savedKey) {
      el.key.value = savedKey;
      el.remember.checked = true;
    }

    function setMsg(node, type, html) {
      node.className = 'swi-msg' + (type ? ' swi-' + type : '');
      node.innerHTML = html || '';
    }

    /* ---------- Redmine API ---------- */
    function api(method, path, body) {
      var headers = { 'X-Redmine-API-Key': S.apiKey, 'Accept': 'application/json' };
      if (body) headers['Content-Type'] = 'application/json';
      return fetch(S.baseUrl + path, {
        method: method,
        headers: headers,
        body: body ? JSON.stringify(body) : undefined,
        credentials: S.mode === 'inject' ? 'same-origin' : 'omit',
        cache: 'no-store'
      }).then(function (res) {
        return res.text().then(function (text) {
          var data = null;
          if (text) {
            try { data = JSON.parse(text); } catch (e) { data = null; }
          }
          if (!res.ok) {
            var msg;
            if (data && data.errors) msg = [].concat(data.errors).join('; ');
            else if (res.status === 401) msg = 'API key không đúng hoặc Redmine chưa bật REST API (401)';
            else if (res.status === 403) msg = 'Không có quyền thực hiện (403)';
            else if (res.status === 404) msg = 'Không tìm thấy (404)';
            else msg = 'Lỗi HTTP ' + res.status;
            var err = new Error(msg);
            err.status = res.status;
            throw err;
          }
          return data;
        });
      }, function (e) {
        var msg = S.mode === 'inject'
          ? 'Không gọi được Redmine: ' + e.message
          : 'Không gọi được Redmine. Nguyên nhân thường gặp: Redmine chưa bật CORS cho trang này, Redmine dùng http (trang này là https), hoặc bạn không ở trong mạng công ty. Hãy dùng cách Bookmarklet.';
        var err = new Error(msg);
        err.network = true;
        throw err;
      });
    }

    /* ---------- Step 1: connect ---------- */
    function connect() {
      S.baseUrl = normalizeUrl(el.url.value);
      S.apiKey = el.key.value.trim();
      if (!S.baseUrl) return setMsg(el.connMsg, 'err', 'Hãy nhập địa chỉ Redmine.');
      if (!S.apiKey) return setMsg(el.connMsg, 'err', 'Hãy nhập API key (Redmine → My account → API access key → Show).');
      if (S.mode === 'direct' && window.location.protocol === 'https:' && /^http:/i.test(S.baseUrl)) {
        return setMsg(el.connMsg, 'err', 'Redmine dùng <b>http</b> nên trình duyệt chặn gọi từ trang https này. Hãy dùng cách <b>Bookmarklet</b> ở phía trên.');
      }
      el.url.value = S.baseUrl;
      setMsg(el.connMsg, '', 'Đang kết nối…');
      S.connected = false;
      updateUI();

      api('GET', '/users/current.json').then(function (d) {
        S.user = d.user;
        return api('GET', '/enumerations/time_entry_activities.json').then(function (a) {
          S.activities = (a && a.time_entry_activities) || [];
        }, function () {
          S.activities = [];
        });
      }).then(function () {
        S.connected = true;
        if (S.mode === 'direct') store.set('swi.url', S.baseUrl);
        store.set('swi.key', el.remember.checked ? S.apiKey : null);
        var acts = S.activities.filter(function (a) { return a.active !== false; }).map(function (a) {
          return esc(a.name) + (a.is_default ? ' (mặc định)' : '');
        });
        setMsg(el.connMsg, 'ok', 'Đã kết nối. Xin chào <b>' + esc(S.user.firstname + ' ' + S.user.lastname) + '</b> (' + esc(S.user.login) + ').' +
          (acts.length ? '<br>Hoạt động hợp lệ: ' + acts.join(', ') : '<br>Không đọc được danh sách Hoạt động; cột Hoạt động cần ghi ID dạng số.'));
        updateUI();
        if (S.rows.length) validate();
      }).catch(function (e) {
        setMsg(el.connMsg, 'err', esc(e.message));
        updateUI();
      });
    }

    function fetchKey() {
      S.baseUrl = normalizeUrl(el.url.value);
      setMsg(el.connMsg, '', 'Đang lấy API key…');
      fetch(S.baseUrl + '/my/api_key', { credentials: 'same-origin', cache: 'no-store' })
        .then(function (res) { return res.text(); })
        .then(function (html) {
          var doc = new DOMParser().parseFromString(html, 'text/html');
          var node = doc.querySelector('#api-access-key') || doc.querySelector('#content pre') || doc.querySelector('pre');
          var key = node ? node.textContent.trim() : '';
          if (!/^[0-9a-f]{20,}$/i.test(key)) throw new Error('not found');
          el.key.value = key;
          connect();
        })
        .catch(function () {
          setMsg(el.connMsg, 'err', 'Không lấy được API key tự động. Hãy kiểm tra bạn đã đăng nhập Redmine và admin đã bật REST API, hoặc tự dán key từ My account → API access key.');
        });
    }

    /* ---------- Step 2: read Excel ---------- */
    function cellText(cell) {
      if (!cell) return '';
      if (cell.w != null) return String(cell.w).trim();
      return cell.v == null ? '' : String(cell.v).trim();
    }

    function loadFile(file) {
      if (!file) return;
      if (S.running) return;
      if (!window.XLSX) return setMsg(el.fileMsg, 'err', 'Chưa tải được thư viện đọc Excel (SheetJS). Kiểm tra kết nối mạng rồi tải lại trang.');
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
        if (cols.issue == null && cols.project == null) {
          throw new Error('Thiếu cột "Issue ID" (hoặc cột "Dự án" nếu log time không gắn issue).');
        }

        var get = function (row, field) {
          return cols[field] == null ? undefined : at(row, range.s.c + cols[field]);
        };
        var rows = [];
        for (var rr = headerRow + 1; rr <= range.e.r; rr++) {
          var cIssue = get(rr, 'issue');
          var cDate = get(rr, 'date');
          var cHours = get(rr, 'hours');
          var cAct = get(rr, 'activity');
          var cCmt = get(rr, 'comment');
          var cUser = get(rr, 'user');
          var cProj = get(rr, 'project');
          var all = [cIssue, cDate, cHours, cAct, cCmt, cUser, cProj];
          if (all.every(function (x) { return !x || C.isBlank(x.v); })) continue;

          var hoursVal = NaN;
          if (cHours && !C.isBlank(cHours.v)) {
            var isTime = cHours.t === 'n' && !!cHours.z && XLSX.SSF.is_date(cHours.z);
            hoursVal = C.parseHours(cHours.v, isTime);
          }
          rows.push({
            rowNum: rr + 1,
            issueRaw: cIssue ? cellText(cIssue) : '',
            issueId: cIssue ? C.parseIssueId(cIssue.v) : null,
            dateRaw: cellText(cDate),
            date: cDate && !C.isBlank(cDate.v) ? C.parseDate(cDate.v, date1904) : null,
            hoursRaw: cellText(cHours),
            hours: hoursVal,
            activityText: cellText(cAct),
            comment: cCmt ? (typeof cCmt.v === 'string' ? cCmt.v.trim() : cellText(cCmt)) : '',
            userText: cellText(cUser),
            project: cellText(cProj),
            activityId: null,
            activityName: '',
            userId: null,
            issue: null,
            errors: [],
            warnings: [],
            dup: false,
            selected: false,
            status: 'pending',
            resultId: null,
            resultError: ''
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

    /* ---------- Step 3: validate ---------- */
    function lookupIssues(ids) {
      var map = {};
      var chunks = [];
      for (var i = 0; i < ids.length; i += 50) chunks.push(ids.slice(i, i + 50));
      var p = Promise.resolve();
      chunks.forEach(function (chunk) {
        p = p.then(function () {
          return api('GET', '/issues.json?status_id=*&limit=100&issue_id=' + chunk.join(',')).then(function (d) {
            ((d && d.issues) || []).forEach(function (it) { map[it.id] = it; });
          }, function (e) { if (e.network) throw e; });
        });
      });
      return p.then(function () {
        var missing = ids.filter(function (id) { return !map[id]; });
        var q = Promise.resolve();
        missing.forEach(function (id) {
          q = q.then(function () {
            return api('GET', '/issues/' + id + '.json').then(function (d) {
              if (d && d.issue) map[id] = d.issue;
            }, function (e) { if (e.network) throw e; });
          });
        });
        return q;
      }).then(function () { return map; });
    }

    function resolveUsers(texts) {
      var cache = {};
      var p = Promise.resolve();
      texts.forEach(function (t) {
        p = p.then(function () {
          if (/^\d+$/.test(t)) {
            cache[t] = { id: parseInt(t, 10) };
            return;
          }
          if (S.user && C.norm(t) === C.norm(S.user.login)) {
            cache[t] = { id: S.user.id };
            return;
          }
          return api('GET', '/users.json?limit=100&name=' + encodeURIComponent(t)).then(function (d) {
            var list = (d && d.users) || [];
            var hit = list.filter(function (u) { return String(u.login).toLowerCase() === t.toLowerCase(); })[0] ||
              (list.length === 1 ? list[0] : null);
            cache[t] = hit ? { id: hit.id } : { error: 'Không tìm thấy user "' + t + '"' };
          }, function (e) {
            if (e.network) throw e;
            cache[t] = {
              error: e.status === 403
                ? 'Không tra được user "' + t + '" (cần quyền admin). Hãy ghi User ID dạng số.'
                : 'Lỗi tra user "' + t + '": ' + e.message
            };
          });
        });
      });
      return p.then(function () { return cache; });
    }

    function fetchEntries(userId, from, to) {
      var all = [];
      function page(offset) {
        return api('GET', '/time_entries.json?user_id=' + userId + '&from=' + from + '&to=' + to + '&limit=100&offset=' + offset)
          .then(function (d) {
            var list = (d && d.time_entries) || [];
            all = all.concat(list);
            var total = (d && d.total_count) || 0;
            if (list.length && all.length < total && all.length < 5000) return page(all.length);
            return all;
          });
      }
      return page(0);
    }

    function validate() {
      if (!S.connected || !S.rows.length) {
        updateUI();
        return Promise.resolve();
      }
      S.validating = true;
      S.notes = [];
      updateUI();
      renderSummary('Đang kiểm tra dữ liệu với Redmine…');

      var rows = S.rows.filter(function (r) { return r.status !== 'done'; });
      var today = todayYMD();

      rows.forEach(function (r) {
        r.errors = [];
        r.warnings = [];
        r.dup = false;
        r.issue = null;
        r.userId = null;
        if (r.status === 'failed') { r.status = 'pending'; r.resultError = ''; }

        if (!C.isBlank(r.issueRaw) && r.issueId == null) r.errors.push('Issue ID không hợp lệ: "' + r.issueRaw + '"');
        if (r.issueId == null && C.isBlank(r.issueRaw) && C.isBlank(r.project)) r.errors.push('Thiếu Issue ID');
        if (!r.date) r.errors.push(C.isBlank(r.dateRaw) ? 'Thiếu ngày' : 'Ngày không hợp lệ: "' + r.dateRaw + '"');
        else if (r.date > today) r.warnings.push('Ngày ở tương lai');
        if (isNaN(r.hours)) r.errors.push(C.isBlank(r.hoursRaw) ? 'Thiếu số giờ' : 'Số giờ không hợp lệ: "' + r.hoursRaw + '"');
        else if (r.hours <= 0) r.errors.push('Số giờ phải lớn hơn 0');
        else if (r.hours > 24) r.errors.push('Số giờ lớn hơn 24');

        var act = C.matchActivity(r.activityText, S.activities);
        if (act) {
          r.activityId = act.id;
          r.activityName = act.name;
        } else {
          r.activityId = null;
          r.activityName = '';
          r.errors.push(C.isBlank(r.activityText)
            ? 'Thiếu Hoạt động (Redmine không có hoạt động mặc định)'
            : 'Không có Hoạt động "' + r.activityText + '" trên Redmine');
        }
      });

      var issueIds = unique(rows.filter(function (r) { return r.issueId != null; }).map(function (r) { return r.issueId; }));
      var userTexts = unique(rows.filter(function (r) { return !C.isBlank(r.userText); }).map(function (r) { return r.userText.trim(); }));

      return lookupIssues(issueIds).then(function (map) {
        rows.forEach(function (r) {
          if (r.issueId == null) return;
          var it = map[r.issueId];
          if (it) r.issue = { subject: it.subject, project: it.project ? it.project.name : '' };
          else r.errors.push('Không tìm thấy issue #' + r.issueId + ' (hoặc bạn không có quyền xem)');
        });
        return resolveUsers(userTexts);
      }).then(function (users) {
        rows.forEach(function (r) {
          if (C.isBlank(r.userText)) return;
          var u = users[r.userText.trim()];
          if (!u) return;
          if (u.error) r.errors.push(u.error);
          else if (!S.user || u.id !== S.user.id) r.userId = u.id;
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
      // duplicates inside the file
      var counts = {};
      ok.forEach(function (r) {
        var k = (r.userId || 'me') + '#' + C.dupKey(r.issueId, r.date, r.hours, r.comment);
        counts[k] = (counts[k] || 0) + 1;
      });
      ok.forEach(function (r) {
        var k = (r.userId || 'me') + '#' + C.dupKey(r.issueId, r.date, r.hours, r.comment);
        if (counts[k] > 1) r.warnings.push('Trùng với dòng khác trong file');
      });

      // group by user, then compare with entries already on Redmine
      var groups = {};
      ok.forEach(function (r) {
        var uid = r.userId || (S.user && S.user.id);
        if (!uid) return;
        (groups[uid] = groups[uid] || []).push(r);
      });
      var p = Promise.resolve();
      Object.keys(groups).forEach(function (uid) {
        p = p.then(function () {
          var g = groups[uid];
          var dates = g.map(function (r) { return r.date; }).sort();
          return fetchEntries(uid, dates[0], dates[dates.length - 1]).then(function (entries) {
            var existing = {};
            var dayTotal = {};
            entries.forEach(function (e) {
              existing[C.dupKey(e.issue && e.issue.id, e.spent_on, e.hours, e.comments)] = true;
              dayTotal[e.spent_on] = (dayTotal[e.spent_on] || 0) + Number(e.hours || 0);
            });
            g.forEach(function (r) {
              if (existing[C.dupKey(r.issueId, r.date, r.hours, r.comment)]) {
                r.dup = true;
                r.warnings.push('Đã có trên Redmine');
              }
            });
            var newTotal = {};
            g.forEach(function (r) {
              if (!r.dup) newTotal[r.date] = (newTotal[r.date] || 0) + r.hours;
            });
            g.forEach(function (r) {
              var total = C.round2((dayTotal[r.date] || 0) + (newTotal[r.date] || 0));
              if (!r.dup && total > MAX_DAY_HOURS) {
                r.warnings.push('Tổng ngày ' + C.fmtDMY(r.date) + ' sẽ là ' + total + 'h (đã có ' + C.round2(dayTotal[r.date] || 0) + 'h)');
              }
            });
          }, function (e) {
            if (e.network) throw e;
            S.notes.push({ type: 'warn', text: 'Không kiểm tra được dòng trùng cho user #' + uid + ': ' + e.message });
          });
        });
      });
      return p;
    }

    /* ---------- Step 3: import ---------- */
    function runImport() {
      var todo = S.rows.filter(function (r) { return r.selected && !r.errors.length && r.status !== 'done'; });
      if (!todo.length) return;
      var msg = 'Import ' + todo.length + ' dòng (tổng ' + sumHours(todo) + 'h) lên Redmine?';
      if (!window.confirm(msg)) return;

      S.running = true;
      S.stop = false;
      S.notes = [];
      updateUI();
      var done = 0;
      el.progressWrap.hidden = false;
      el.bar.style.width = '0%';

      var p = Promise.resolve();
      todo.forEach(function (r) {
        p = p.then(function () {
          if (S.stop) return;
          r.status = 'running';
          renderRow(r);
          var te = {
            spent_on: r.date,
            hours: r.hours,
            activity_id: r.activityId,
            comments: r.comment || ''
          };
          if (r.issueId != null) te.issue_id = r.issueId;
          else te.project_id = r.project;
          if (r.userId) te.user_id = r.userId;
          return api('POST', '/time_entries.json', { time_entry: te }).then(function (d) {
            r.status = 'done';
            r.selected = false;
            r.resultId = d && d.time_entry ? d.time_entry.id : null;
          }, function (e) {
            r.status = 'failed';
            r.resultError = e.message;
            if (e.network) {
              S.stop = true;
              S.notes.push({ type: 'err', text: 'Mất kết nối tới Redmine, đã dừng import.' });
            }
          }).then(function () {
            done++;
            el.bar.style.width = Math.round(done * 100 / todo.length) + '%';
            renderRow(r);
            renderSummary();
          });
        });
      });
      p.then(function () {
        S.running = false;
        var ok = todo.filter(function (r) { return r.status === 'done'; }).length;
        var fail = todo.filter(function (r) { return r.status === 'failed'; }).length;
        S.notes.push({
          type: fail ? 'warn' : 'ok',
          text: 'Hoàn tất: ' + ok + ' dòng thành công' + (fail ? ', ' + fail + ' dòng lỗi' : '') +
            (S.stop && done < todo.length ? ', ' + (todo.length - done) + ' dòng chưa chạy (đã dừng)' : '') + '.'
        });
        todo.forEach(function (r) { if (r.status === 'running') r.status = 'pending'; });
        renderTable();
        renderSummary();
        updateUI();
      });
    }

    /* ---------- Export ---------- */
    function exportResult() {
      var XLSX = window.XLSX;
      var aoa = [['Dòng Excel', 'Issue ID', 'Tên issue', 'Ngày', 'Số giờ', 'Hoạt động', 'Ghi chú', 'User', 'Dự án', 'Kết quả', 'Time entry ID', 'Lỗi / Cảnh báo']];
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
          r.issue ? r.issue.subject : '',
          r.date ? C.fmtDMY(r.date) : r.dateRaw,
          isNaN(r.hours) ? r.hoursRaw : r.hours,
          r.activityName || r.activityText,
          r.comment,
          r.userText,
          r.project,
          result,
          r.resultId || '',
          notes
        ]);
      });
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = [{ wch: 8 }, { wch: 9 }, { wch: 36 }, { wch: 11 }, { wch: 7 }, { wch: 14 }, { wch: 40 }, { wch: 12 }, { wch: 12 }, { wch: 14 }, { wch: 12 }, { wch: 50 }];
      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Ket qua');
      var base = (S.fileName || 'worklog').replace(/\.[^.]+$/, '');
      XLSX.writeFile(wb, base + '_ket-qua.xlsx');
    }

    function downloadTemplate() {
      var XLSX = window.XLSX;
      if (!XLSX) return;
      var acts = S.activities.filter(function (a) { return a.active !== false; });
      var a1 = acts[0] ? acts[0].name : 'Development';
      var a2 = acts[1] ? acts[1].name : a1;
      var d = C.fmtDMY(todayYMD());
      var data = [
        ['Issue ID', 'Ngày', 'Số giờ', 'Hoạt động', 'Ghi chú', 'User', 'Dự án'],
        [1234, d, 4, a1, 'Phân tích yêu cầu chức năng A', '', ''],
        [1235, d, 3.5, a2, 'Họp với khách hàng', '', '']
      ];
      var ws = XLSX.utils.aoa_to_sheet(data);
      ws['!cols'] = [{ wch: 10 }, { wch: 12 }, { wch: 8 }, { wch: 18 }, { wch: 45 }, { wch: 14 }, { wch: 14 }];

      var guide = [
        ['HƯỚNG DẪN NHẬP WORKLOG'],
        [''],
        ['Cột', 'Bắt buộc', 'Cách nhập'],
        ['Issue ID', 'Có', 'Số issue trên Redmine: 1234, #1234 hoặc dán link .../issues/1234'],
        ['Ngày', 'Có', 'dd/mm/yyyy (ví dụ 30/11/2026) hoặc ô kiểu Date của Excel'],
        ['Số giờ', 'Có', '4 | 1,5 | 1.5 | 1:30 | 1h30 | 90p'],
        ['Hoạt động', 'Không', 'Tên hoạt động trên Redmine (xem sheet Activities). Bỏ trống = hoạt động mặc định'],
        ['Ghi chú', 'Không', 'Nội dung công việc'],
        ['User', 'Không', 'Bỏ trống = log cho chính bạn. Log thay người khác: ghi User ID (số) hoặc login, cần quyền "Log time for other users"'],
        ['Dự án', 'Không', 'Chỉ dùng khi log time không gắn issue: ghi identifier của dự án'],
        [''],
        ['Ghi chú', '', 'Web đọc sheet tên "Worklogs" (nếu có), nếu không thì đọc sheet đầu tiên. Dòng tiêu đề có thể nằm trong 10 dòng đầu.']
      ];
      var wsGuide = XLSX.utils.aoa_to_sheet(guide);
      wsGuide['!cols'] = [{ wch: 12 }, { wch: 10 }, { wch: 100 }];

      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Worklogs');
      XLSX.utils.book_append_sheet(wb, wsGuide, 'Huong dan');
      if (acts.length) {
        var wsAct = XLSX.utils.aoa_to_sheet([['ID', 'Hoạt động', 'Mặc định']].concat(acts.map(function (a) {
          return [a.id, a.name, a.is_default ? 'x' : ''];
        })));
        wsAct['!cols'] = [{ wch: 6 }, { wch: 30 }, { wch: 10 }];
        XLSX.utils.book_append_sheet(wb, wsAct, 'Activities');
      }
      XLSX.writeFile(wb, 'mau-import-worklog.xlsx');
    }

    /* ---------- Rendering ---------- */
    function rowHtml(r, i) {
      var cls = r.status === 'done' ? 'swi-row-ok'
        : r.status === 'failed' || r.errors.length ? 'swi-row-err'
        : r.warnings.length ? 'swi-row-warn' : '';
      var st;
      if (r.status === 'done') st = '<div class="swi-tag swi-ok">✓ Đã import' + (r.resultId ? ' (#' + esc(r.resultId) + ')' : '') + '</div>';
      else if (r.status === 'running') st = '<div class="swi-tag swi-run">Đang gửi…</div>';
      else if (r.status === 'failed') st = '<div class="swi-tag swi-err">✗ ' + esc(r.resultError) + '</div>';
      else if (r.errors.length) st = r.errors.map(function (e) { return '<div class="swi-tag swi-err">✗ ' + esc(e) + '</div>'; }).join('');
      else st = '<div class="swi-tag swi-ok">Hợp lệ</div>';
      if (r.status !== 'done' && r.status !== 'running') {
        st += r.warnings.map(function (w) { return '<div class="swi-tag swi-warn">⚠ ' + esc(w) + '</div>'; }).join('');
      }

      var issue;
      if (r.issueId != null) {
        issue = '<a href="' + esc(S.baseUrl + '/issues/' + r.issueId) + '" target="_blank" rel="noopener">#' + r.issueId + '</a>' +
          (r.issue ? '<div class="swi-sub">' + esc(r.issue.subject) + '</div>' : '');
      } else if (!C.isBlank(r.project)) {
        issue = '<span class="swi-sub">Dự án: ' + esc(r.project) + '</span>';
      } else {
        issue = '<span class="swi-bad">' + esc(r.issueRaw) + '</span>';
      }
      var disabled = r.errors.length || r.status === 'done' || S.running || S.validating;
      return '<tr class="' + cls + '" data-i="' + i + '">' +
        '<td><input type="checkbox" data-sel="' + i + '"' + (r.selected ? ' checked' : '') + (disabled ? ' disabled' : '') + '></td>' +
        '<td>' + r.rowNum + '</td>' +
        '<td>' + issue + '</td>' +
        '<td class="swi-nowrap">' + (r.date ? C.fmtDMY(r.date) : '<span class="swi-bad">' + esc(r.dateRaw) + '</span>') + '</td>' +
        '<td>' + (isNaN(r.hours) ? '<span class="swi-bad">' + esc(r.hoursRaw) + '</span>' : r.hours) + '</td>' +
        '<td>' + esc(r.activityName || r.activityText) + '</td>' +
        '<td class="swi-comment">' + esc(r.comment) + '</td>' +
        '<td>' + (C.isBlank(r.userText) ? '<span class="swi-sub">(bạn)</span>' : esc(r.userText)) + '</td>' +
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
      var err = rows.filter(function (r) { return r.status !== 'done' && r.errors.length; });
      var warn = rows.filter(function (r) { return r.status !== 'done' && !r.errors.length && r.warnings.length; });
      var dup = rows.filter(function (r) { return r.status !== 'done' && r.dup; });
      var done = rows.filter(function (r) { return r.status === 'done'; });
      var failed = rows.filter(function (r) { return r.status === 'failed'; });
      var sel = rows.filter(function (r) { return r.selected; });
      var html = '<div class="swi-stats">' +
        '<span>Tổng: <b>' + rows.length + '</b> dòng / <b>' + sumHours(rows) + 'h</b></span>' +
        '<span class="swi-c-err">✗ Lỗi: <b>' + err.length + '</b></span>' +
        '<span class="swi-c-warn">⚠ Cảnh báo: <b>' + warn.length + '</b></span>' +
        (dup.length ? '<span>Trùng Redmine: <b>' + dup.length + '</b></span>' : '') +
        '<span class="swi-c-ok">✓ Đã import: <b>' + done.length + '</b></span>' +
        (failed.length ? '<span class="swi-c-err">Import lỗi: <b>' + failed.length + '</b></span>' : '') +
        '<span>Đang chọn: <b>' + sel.length + '</b> dòng / <b>' + sumHours(sel) + 'h</b></span>' +
        '</div>';
      html += S.notes.map(function (n) { return '<div class="swi-msg swi-' + n.type + '">' + esc(n.text) + '</div>'; }).join('');
      el.summary.innerHTML = html;
    }

    function updateUI() {
      el.step2.classList.toggle('swi-disabled', !S.connected);
      el.file.disabled = !S.connected || S.running;
      if (!S.connected && !el.fileMsg.textContent) setMsg(el.fileMsg, '', 'Hãy kết nối Redmine trước khi chọn file.');
      if (S.connected && /kết nối Redmine trước/.test(el.fileMsg.textContent)) setMsg(el.fileMsg, '', '');
      el.step3.hidden = !S.rows.length;
      var anySel = S.rows.some(function (r) { return r.selected; });
      root.querySelector('[data-act="import"]').disabled = S.running || S.validating || !S.connected || !anySel;
      root.querySelector('[data-act="stop"]').hidden = !S.running;
      root.querySelector('[data-act="export"]').disabled = S.running || !S.rows.length;
      root.querySelector('[data-act="connect"]').disabled = S.running;
      el.skipDup.disabled = S.running || S.validating;
      syncSelAll();
    }

    /* ---------- Events ---------- */
    root.addEventListener('click', function (ev) {
      var btn = ev.target.closest('[data-act]');
      if (!btn || !root.contains(btn) || btn.disabled) return;
      var act = btn.getAttribute('data-act');
      if (act === 'connect') connect();
      else if (act === 'fetchkey') fetchKey();
      else if (act === 'togglekey') el.key.type = el.key.type === 'password' ? 'text' : 'password';
      else if (act === 'template') downloadTemplate();
      else if (act === 'import') runImport();
      else if (act === 'stop') { S.stop = true; btn.disabled = true; }
      else if (act === 'export') exportResult();
      else if (act === 'close' && opts.onClose) opts.onClose();
    });

    root.addEventListener('change', function (ev) {
      var t = ev.target;
      if (t === el.file) {
        loadFile(t.files && t.files[0]);
        t.value = '';
      } else if (t === el.remember) {
        if (!t.checked) store.set('swi.key', null);
      } else if (t === el.skipDup) {
        S.rows.forEach(function (r) {
          if (r.dup && r.status !== 'done' && !r.errors.length) r.selected = !t.checked;
        });
        renderTable();
        renderSummary();
        updateUI();
      } else if (t === el.selAll) {
        S.rows.forEach(function (r) {
          if (!r.errors.length && r.status !== 'done') r.selected = t.checked;
        });
        renderTable();
        renderSummary();
        updateUI();
      } else if (t.hasAttribute('data-sel')) {
        var r = S.rows[+t.getAttribute('data-sel')];
        if (r) r.selected = t.checked;
        renderSummary();
        updateUI();
      }
    });

    el.key.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') connect(); });
    el.url.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') connect(); });

    ['dragenter', 'dragover'].forEach(function (type) {
      el.drop.addEventListener(type, function (ev) {
        ev.preventDefault();
        if (S.connected) el.drop.classList.add('swi-over');
      });
    });
    ['dragleave', 'drop'].forEach(function (type) {
      el.drop.addEventListener(type, function (ev) {
        ev.preventDefault();
        el.drop.classList.remove('swi-over');
      });
    });
    el.drop.addEventListener('drop', function (ev) {
      if (!S.connected) return;
      var f = ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0];
      loadFile(f);
    });

    updateUI();
    if (S.mode === 'inject') {
      if (el.key.value) connect();
      else fetchKey();
    }

    return { connect: connect };
  }

  window.SWIApp = { mount: mount };
})();
