/*
 * Shiba Import Worklog - reads Redmine's "New issue" HTML form and builds the POST body,
 * exactly like the browser would submit it (defaults kept, chosen fields overridden).
 * Requires window.SWICore. Exposes window.SWIForms.
 */
(function () {
  'use strict';

  var C = window.SWICore;
  var ME_WORDS = ['me', 'toi', 'minh', 'assign to me', '<< me >>', 'me >>'];

  function labelText(label) {
    var copy = label.cloneNode(true);
    Array.prototype.forEach.call(copy.querySelectorAll('.required'), function (s) { s.parentNode.removeChild(s); });
    return copy.textContent.replace(/\*/g, '').replace(/\s+/g, ' ').trim();
  }

  function findById(form, id) {
    try { return form.querySelector('#' + CSS.escape(id)); } catch (e) { return null; }
  }

  // Returns null when the page has no issue form.
  function parseIssueForm(html) {
    var doc = new DOMParser().parseFromString(html, 'text/html');
    var form = doc.querySelector('form#issue-form') || doc.querySelector('form.new_issue') ||
      doc.querySelector('form[action$="/issues"]');
    if (!form) return null;

    var fields = {};    // name -> { name, label, type, multiple, required, options }
    var defaults = [];  // [[name, value]] as the browser would submit them
    Array.prototype.forEach.call(form.elements, function (e) {
      var name = e.name;
      if (!name || e.disabled) return;
      var type = String(e.type || '').toLowerCase();
      if (['submit', 'button', 'file', 'reset', 'image'].indexOf(type) >= 0) return;
      if (/^attachments\[/.test(name)) return;

      if (e.tagName === 'SELECT') {
        Array.prototype.forEach.call(e.options, function (o) { if (o.selected) defaults.push([name, o.value]); });
      } else if (type === 'checkbox' || type === 'radio') {
        if (e.checked) defaults.push([name, e.value]);
      } else {
        defaults.push([name, e.value]);
      }

      if (name.indexOf('issue[') !== 0) return;
      var f = fields[name];
      if (!f) {
        f = fields[name] = { name: name, label: '', type: type, multiple: false, required: false, options: null };
      }
      if (e.tagName === 'SELECT') {
        f.type = 'select';
        f.multiple = !!e.multiple;
        f.options = Array.prototype.filter.call(e.options, function (o) { return o.value !== ''; })
          .map(function (o) { return { id: o.value, name: o.textContent.trim() }; });
      } else if (e.tagName === 'TEXTAREA') {
        f.type = 'textarea';
      } else if (type === 'checkbox') {
        f.type = 'checkbox';
        f.checkValue = e.value;
      } else if (type !== 'hidden' || !f.type) {
        f.type = type;
      }
    });

    var byLabel = {};
    Array.prototype.forEach.call(form.querySelectorAll('label[for]'), function (l) {
      var el = findById(form, l.getAttribute('for'));
      if (!el || !el.name || !fields[el.name]) return;
      var f = fields[el.name];
      f.label = labelText(l);
      f.required = !!l.querySelector('.required') || /\*/.test(l.textContent);
      if (f.label) byLabel[C.norm(f.label)] = el.name;
    });

    var meLink = form.querySelector('.assign-to-me-link, a[data-id][class*="assign"]');
    var tokenInput = form.querySelector('input[name="authenticity_token"]');
    var projectSel = form.querySelector('select[name="issue[project_id]"]');
    return {
      action: form.getAttribute('action'),
      token: tokenInput ? tokenInput.value : '',
      fields: fields,
      byLabel: byLabel,
      defaults: defaults,
      meId: meLink ? meLink.getAttribute('data-id') : '',
      projects: projectSel ? Array.prototype.filter.call(projectSel.options, function (o) { return o.value !== ''; })
        .map(function (o) { return { id: o.value, name: o.textContent.replace(/^[\s» ]+/, '').trim() }; }) : []
    };
  }

  function defaultValue(parsed, name) {
    var hit = parsed.defaults.filter(function (p) { return p[0] === name; });
    return hit.length ? hit[hit.length - 1][1] : '';
  }

  function isMe(text) {
    return ME_WORDS.indexOf(C.norm(text)) >= 0 || ME_WORDS.indexOf(String(text).trim().toLowerCase()) >= 0;
  }

  // raw: cell value (string / number). Returns { value } or { error }.
  function resolveValue(parsed, field, raw, date1904) {
    var label = field.label || field.name;
    if (field.type === 'select') {
      var parts = field.multiple ? String(raw).split(/[,;\n]/) : [raw];
      var ids = [];
      for (var i = 0; i < parts.length; i++) {
        var t = String(parts[i]).trim();
        if (!t) continue;
        var opt = C.matchOption(t, field.options);
        if (!opt && field.name === 'issue[assigned_to_id]' && isMe(t)) {
          opt = parsed.meId ? { id: parsed.meId } : field.options.filter(function (o) { return /<<\s*me\s*>>/i.test(o.name); })[0];
        }
        if (!opt) {
          var names = field.options.slice(0, 15).map(function (o) { return o.name; }).join(', ');
          return { error: '"' + label + '" không có giá trị "' + t + '". Hợp lệ: ' + names + (field.options.length > 15 ? ', …' : '') };
        }
        ids.push(opt.id);
      }
      return { value: field.multiple ? ids : ids[0] };
    }
    if (field.type === 'date') {
      var d = C.parseDate(raw, date1904);
      return d ? { value: d } : { error: '"' + label + '" không phải ngày hợp lệ: "' + raw + '"' };
    }
    if (field.type === 'checkbox') {
      return { value: C.parseFlag(raw) ? (field.checkValue || '1') : '0' };
    }
    if (field.type === 'number' || field.name === 'issue[estimated_hours]') {
      if (typeof raw === 'number') return { value: String(raw) };
      var h = C.parseHours(raw);
      return { value: isNaN(h) ? String(raw).trim() : String(h) };
    }
    return { value: String(raw) };
  }

  // values: { fieldName: string | string[] } -> URLSearchParams (defaults + overrides)
  function buildBody(parsed, values, token) {
    var body = new URLSearchParams();
    var overridden = {};
    Object.keys(values).forEach(function (n) {
      overridden[n] = true;
      if (/\[\]$/.test(n) === false && Array.isArray(values[n])) overridden[n + '[]'] = true;
    });
    parsed.defaults.forEach(function (p) {
      if (overridden[p[0]] || p[0] === 'authenticity_token') return;
      body.append(p[0], p[1]);
    });
    Object.keys(values).forEach(function (n) {
      var v = values[n];
      if (Array.isArray(v)) {
        var key = /\[\]$/.test(n) ? n : n + '[]';
        body.append(key, '');
        v.forEach(function (x) { body.append(key, x); });
      } else {
        body.append(n, v == null ? '' : String(v));
      }
    });
    body.append('authenticity_token', token || parsed.token || '');
    return body;
  }

  // Required fields that will be submitted empty.
  function missingRequired(parsed, values) {
    var skip = { 'issue[project_id]': 1, 'issue[tracker_id]': 1 };
    return Object.keys(parsed.fields).filter(function (n) {
      var f = parsed.fields[n];
      if (!f.required || skip[n] || f.type === 'checkbox') return false;
      var v = Object.prototype.hasOwnProperty.call(values, n) ? values[n] : defaultValue(parsed, n);
      return Array.isArray(v) ? !v.filter(Boolean).length : C.isBlank(v);
    }).map(function (n) { return parsed.fields[n].label || n; });
  }

  // Error messages on a re-rendered form (validation failed).
  function parseErrors(html) {
    var doc = new DOMParser().parseFromString(html, 'text/html');
    var items = doc.querySelectorAll('#errorExplanation li, .errorExplanation li, #flash_error, .flash.error');
    return Array.prototype.map.call(items, function (n) { return n.textContent.trim(); }).filter(Boolean).join('; ');
  }

  window.SWIForms = {
    parseIssueForm: parseIssueForm,
    resolveValue: resolveValue,
    buildBody: buildBody,
    missingRequired: missingRequired,
    parseErrors: parseErrors,
    defaultValue: defaultValue
  };
})();
