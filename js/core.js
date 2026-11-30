/*
 * Shiba Import Worklog - pure helpers (no DOM, no network).
 * Works in the browser (window.SWICore) and in Node (require) for unit tests.
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.SWICore = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  function stripAccents(s) {
    return String(s == null ? '' : s)
      .normalize('NFD')
      .replace(/[̀-ͯ]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D');
  }

  function norm(s) {
    return stripAccents(s).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  }

  function isBlank(v) {
    return v == null || String(v).trim() === '';
  }

  function pad2(n) {
    return (n < 10 ? '0' : '') + n;
  }

  function round2(x) {
    return Math.round(x * 100) / 100;
  }

  /* ---------- Header detection ---------- */

  // Order matters: earlier fields win when a header matches several aliases.
  var HEADER_ALIASES = {
    issue: ['issue', 'issue id', 'issue no', 'task', 'task id', 'ma task', 'ma issue', 'so issue', 'id'],
    // columns used only when a new issue must be created (Issue ID blank)
    project: ['du an', 'project', 'ma du an', 'project id'],
    subject: ['subject', 'tieu de', 'ten task', 'ten issue', 'task name', 'issue name'],
    issueDesc: ['mo ta issue', 'mo ta task', 'issue description', 'task description'],
    tracker: ['tracker', 'loai issue'],
    startDate: ['start date', 'ngay bat dau'],
    dueDate: ['due date', 'han hoan thanh', 'ngay het han', 'deadline'],
    assignee: ['assignee', 'assigned to', 'nguoi thuc hien'],
    estimate: ['original estimate', 'estimated time', 'estimate', 'uoc tinh'],
    // worklog columns
    date: ['date', 'ngay', 'tu ngay', 'ngay lam', 'ngay log', 'ngay lam viec', 'spent on', 'work date'],
    endDate: ['end date', 'to date', 'den ngay', 'ngay ket thuc'],
    hours: ['hours', 'hour', 'hour per day', 'gio', 'so gio', 'so gio ngay', 'spent time', 'time', 'effort', 'thoi gian'],
    phase: ['phase', 'giai doan'],
    activity: ['type of work', 'type', 'activity', 'hoat dong', 'loai cong viec', 'loai'],
    comment: ['description', 'desc', 'comment', 'comments', 'ghi chu', 'noi dung', 'mo ta', 'note', 'cong viec'],
    ot: ['ot', 'overtime', 'tang ca', 'lam them'],
    xjob: ['x jobs', 'x job', 'xjob', 'xjobs']
  };

  // "Ngày (dd/mm/yyyy)" -> "ngay"
  function cleanHeader(s) {
    return norm(String(s == null ? '' : s).replace(/\(.*?\)/g, ' '));
  }

  // headers: array of header cell texts. Returns { field: columnIndex }.
  function detectColumns(headers) {
    var result = {};
    var used = {};
    var keys = Object.keys(HEADER_ALIASES);
    var normed = headers.map(cleanHeader);

    keys.forEach(function (k) {
      for (var i = 0; i < normed.length; i++) {
        if (!used[i] && normed[i] && HEADER_ALIASES[k].indexOf(normed[i]) >= 0) {
          result[k] = i;
          used[i] = true;
          break;
        }
      }
    });

    keys.forEach(function (k) {
      if (result[k] != null) return;
      for (var i = 0; i < normed.length; i++) {
        var h = normed[i];
        if (used[i] || !h) continue;
        var hit = HEADER_ALIASES[k].some(function (a) {
          return a.length >= 3 && h.indexOf(a + ' ') === 0;
        });
        if (hit) {
          result[k] = i;
          used[i] = true;
          break;
        }
      }
    });
    return result;
  }

  /* ---------- Value parsers ---------- */

  // 1234 | "1234" | "#1234" | "https://redmine/issues/1234" -> 1234; otherwise null
  function parseIssueId(v) {
    if (v == null) return null;
    if (typeof v === 'number') return v > 0 && Math.floor(v) === v ? v : null;
    var s = String(v).trim();
    if (!s) return null;
    var m = s.match(/issues\/(\d+)/) || s.match(/^#?\s*(\d+)$/);
    return m ? parseInt(m[1], 10) : null;
  }

  function ymd(y, m, d) {
    if (y < 1990 || y > 2100) return null;
    var dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
    return y + '-' + pad2(m) + '-' + pad2(d);
  }

  // Excel serial number -> "yyyy-mm-dd"
  function serialToYMD(serial, date1904) {
    if (typeof serial !== 'number' || !isFinite(serial) || serial < 1) return null;
    var days = Math.floor(serial + 1e-9);
    if (date1904) days += 1462;
    var dt = new Date(Date.UTC(1899, 11, 30) + days * 86400000);
    return ymd(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
  }

  // Accepts Excel serial, Date, "yyyy-mm-dd", "dd/mm/yyyy", "dd-mm-yy", "dd.mm.yyyy".
  // Text dates are read as DAY/MONTH/YEAR (Vietnamese convention).
  function parseDate(v, date1904) {
    if (v == null) return null;
    if (v instanceof Date) {
      if (isNaN(v.getTime())) return null;
      return ymd(v.getFullYear(), v.getMonth() + 1, v.getDate());
    }
    if (typeof v === 'number') return serialToYMD(v, date1904);
    var s = String(v).trim();
    var m;
    if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})(?:[ T].*)?$/))) {
      return ymd(+m[1], +m[2], +m[3]);
    }
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4}|\d{2})(?:\s.*)?$/))) {
      var y = +m[3];
      if (y < 100) y += 2000;
      return ymd(y, +m[2], +m[1]);
    }
    if (/^\d+(\.\d+)?$/.test(s)) return serialToYMD(parseFloat(s), date1904);
    return null;
  }

  // 4 | "4" | "1,5" | "1.5h" | "1:30" | "1h30" | "1h30m" | "90p" -> hours (2 decimals). NaN if invalid.
  // isTimeFmt: the Excel cell has a time format (e.g. [h]:mm) so its value is a fraction of a day.
  function parseHours(v, isTimeFmt) {
    if (v == null) return NaN;
    if (typeof v === 'number') return isFinite(v) ? round2(isTimeFmt ? v * 24 : v) : NaN;
    var s = stripAccents(String(v)).trim().toLowerCase().replace(/\s+/g, ' ');
    if (!s) return NaN;
    var m;
    if ((m = s.match(/^(\d+(?:[.,]\d+)?)\s*(?:h|gio|hours?)?$/))) {
      return round2(parseFloat(m[1].replace(',', '.')));
    }
    if ((m = s.match(/^(\d+):(\d{1,2})(?::\d{1,2})?$/))) {
      return round2(+m[1] + +m[2] / 60);
    }
    if ((m = s.match(/^(\d+)\s*(?:h|gio)\s*(\d+)\s*(?:m|p|ph|phut|min|mins|minutes?)?$/))) {
      return round2(+m[1] + +m[2] / 60);
    }
    if ((m = s.match(/^(\d+)\s*(?:m|p|ph|phut|min|mins|minutes?)$/))) {
      return round2(+m[1] / 60);
    }
    return NaN;
  }

  // "x" | "1" | "yes" | "có" | "true" | "ot" | true | 1 -> true; blank / "0" / "no" / "không" -> false
  function parseFlag(v) {
    if (v === true) return true;
    if (v == null || v === false) return false;
    if (typeof v === 'number') return v !== 0;
    var s = norm(v);
    if (!s) return false;
    return ['x', '1', 'y', 'yes', 'co', 'true', 'ot', 'xjob', 'x jobs', 'v'].indexOf(s) >= 0;
  }

  // options: [{id, name}]. Match by exact id ("176") or by name ignoring case/accents. Blank -> null.
  function matchOption(text, options) {
    var list = options || [];
    var t = String(text == null ? '' : text).trim();
    if (!t) return null;
    var byId = list.filter(function (o) { return String(o.id) === t; })[0];
    if (byId) return byId;
    var n = norm(t);
    return list.filter(function (o) { return norm(o.name) === n; })[0] || null;
  }

  // Turn any Rails-style error JSON into a readable string.
  // {"errors":["Hours can't be blank"]} | {"errors":{"hours":["can't be blank"]}} | {"error":"..."} | {"message":"..."}
  function flattenErrors(data) {
    var out = [];
    function walk(v, key) {
      if (v == null) return;
      if (typeof v === 'string' || typeof v === 'number') {
        var s = String(v).trim();
        if (s) out.push(key ? key + ': ' + s : s);
      } else if (Array.isArray(v)) {
        v.forEach(function (x) { walk(x, key); });
      } else if (typeof v === 'object') {
        Object.keys(v).forEach(function (k) {
          if (/^(status|success|ok|id|code)$/i.test(k)) return;
          var childKey = /^(errors?|messages?|full_messages|base|detail)$/i.test(k) ? key : k;
          walk(v[k], childKey);
        });
      }
    }
    walk(data, '');
    return out.join('; ');
  }

  function dupKey(issueId, date, hours, comment) {
    return [
      issueId || '',
      date || '',
      Number(hours).toFixed(2),
      String(comment == null ? '' : comment).trim()
    ].join('|');
  }

  // Rows with the same project + Subject + Start date share one new issue.
  // Subject compare: trim, collapse spaces, ignore case (accents kept: "Họp" != "Hợp").
  function groupKey(project, subject, startDate) {
    var s = String(subject == null ? '' : subject).trim().replace(/\s+/g, ' ').toLowerCase();
    var p = String(project == null ? '' : project).trim().toLowerCase();
    return p + '|' + s + '|' + (startDate || '');
  }

  // "2026-11-30" -> "30/11/2026"
  function fmtDMY(ymdStr) {
    var m = String(ymdStr || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? m[3] + '/' + m[2] + '/' + m[1] : String(ymdStr || '');
  }

  return {
    HEADER_ALIASES: HEADER_ALIASES,
    stripAccents: stripAccents,
    norm: norm,
    isBlank: isBlank,
    round2: round2,
    cleanHeader: cleanHeader,
    detectColumns: detectColumns,
    parseIssueId: parseIssueId,
    serialToYMD: serialToYMD,
    parseDate: parseDate,
    parseHours: parseHours,
    parseFlag: parseFlag,
    matchOption: matchOption,
    flattenErrors: flattenErrors,
    dupKey: dupKey,
    groupKey: groupKey,
    fmtDMY: fmtDMY
  };
});
