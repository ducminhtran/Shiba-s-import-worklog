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

  var HEADER_ALIASES = {
    issue: ['issue', 'issue id', 'issue no', 'task', 'task id', 'ma task', 'ma issue', 'so issue', 'id'],
    date: ['date', 'ngay', 'ngay lam', 'ngay log', 'ngay lam viec', 'spent on', 'work date'],
    hours: ['hours', 'hour', 'gio', 'so gio', 'spent time', 'time', 'effort', 'thoi gian'],
    activity: ['activity', 'hoat dong', 'loai cong viec', 'loai'],
    comment: ['comment', 'comments', 'ghi chu', 'noi dung', 'mo ta', 'description', 'note', 'cong viec'],
    user: ['user', 'user id', 'login', 'nguoi log', 'nhan vien', 'tai khoan'],
    project: ['project', 'project id', 'du an', 'ma du an']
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

  // activities: [{id, name, is_default, active}] from /enumerations/time_entry_activities.json
  function matchActivity(text, activities) {
    var list = (activities || []).filter(function (a) { return a.active !== false; });
    var t = String(text == null ? '' : text).trim();
    if (!t) {
      return list.filter(function (a) { return a.is_default; })[0] || null;
    }
    if (/^\d+$/.test(t)) {
      var id = parseInt(t, 10);
      var byId = list.filter(function (a) { return a.id === id; })[0];
      if (byId) return byId;
      if (!list.length) return { id: id, name: '#' + id };
    }
    var n = norm(t);
    return list.filter(function (a) { return norm(a.name) === n; })[0] || null;
  }

  function dupKey(issueId, date, hours, comment) {
    return [
      issueId || '',
      date || '',
      Number(hours).toFixed(2),
      String(comment == null ? '' : comment).trim()
    ].join('|');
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
    matchActivity: matchActivity,
    dupKey: dupKey,
    fmtDMY: fmtDMY
  };
});
