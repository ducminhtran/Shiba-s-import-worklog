'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../js/core.js');

test('detectColumns: Vietnamese template headers', () => {
  const cols = C.detectColumns(['Issue ID', 'Ngày (dd/mm/yyyy)', 'Số giờ', 'Hoạt động', 'Ghi chú', 'User (tùy chọn)', 'Dự án (tùy chọn)']);
  assert.deepEqual(cols, { issue: 0, date: 1, hours: 2, activity: 3, comment: 4, user: 5, project: 6 });
});

test('detectColumns: English headers, other order, unknown columns', () => {
  const cols = C.detectColumns(['Comment', 'Foo', 'Hours', 'Date', '#', 'Activity']);
  assert.equal(cols.comment, 0);
  assert.equal(cols.hours, 2);
  assert.equal(cols.date, 3);
  assert.equal(cols.activity, 5);
  assert.equal(cols.issue, undefined);
});

test('detectColumns: prefix match', () => {
  const cols = C.detectColumns(['Task ID Redmine', 'Ngay lam viec thuc te', 'So gio lam']);
  assert.equal(cols.issue, 0);
  assert.equal(cols.date, 1);
  assert.equal(cols.hours, 2);
});

test('parseIssueId', () => {
  assert.equal(C.parseIssueId(1234), 1234);
  assert.equal(C.parseIssueId('1234'), 1234);
  assert.equal(C.parseIssueId(' #1234 '), 1234);
  assert.equal(C.parseIssueId('https://redmine.example.com/issues/987?tab=history'), 987);
  assert.equal(C.parseIssueId('abc'), null);
  assert.equal(C.parseIssueId(12.5), null);
  assert.equal(C.parseIssueId(''), null);
  assert.equal(C.parseIssueId(null), null);
});

test('parseDate: Excel serials (1900 and 1904 systems)', () => {
  assert.equal(C.parseDate(45658), '2025-01-01');
  assert.equal(C.parseDate(45658.75), '2025-01-01');
  assert.equal(C.parseDate(44196, true), '2025-01-01');
  assert.equal(C.parseDate(0), null);
});

test('parseDate: text formats are day-first', () => {
  assert.equal(C.parseDate('30/11/2026'), '2026-11-30');
  assert.equal(C.parseDate('3/4/2026'), '2026-04-03');
  assert.equal(C.parseDate('03-04-26'), '2026-04-03');
  assert.equal(C.parseDate('03.04.2026'), '2026-04-03');
  assert.equal(C.parseDate('2026-04-03'), '2026-04-03');
  assert.equal(C.parseDate('2026-04-03 08:00'), '2026-04-03');
  assert.equal(C.parseDate('31/02/2026'), null);
  assert.equal(C.parseDate('hôm qua'), null);
});

test('parseHours', () => {
  assert.equal(C.parseHours(4), 4);
  assert.equal(C.parseHours(0.0625, true), 1.5);
  assert.equal(C.parseHours('1,5'), 1.5);
  assert.equal(C.parseHours('1.5h'), 1.5);
  assert.equal(C.parseHours('2 giờ'), 2);
  assert.equal(C.parseHours('1:30'), 1.5);
  assert.equal(C.parseHours('1h30'), 1.5);
  assert.equal(C.parseHours('1h 15p'), 1.25);
  assert.equal(C.parseHours('90 phút'), 1.5);
  assert.equal(C.parseHours(1 / 3), 0.33);
  assert.ok(Number.isNaN(C.parseHours('abc')));
  assert.ok(Number.isNaN(C.parseHours('')));
});

test('matchActivity', () => {
  const acts = [
    { id: 8, name: 'Design', is_default: false },
    { id: 9, name: 'Development', is_default: true },
    { id: 10, name: 'Kiểm thử', is_default: false },
    { id: 11, name: 'Old', active: false }
  ];
  assert.equal(C.matchActivity('development', acts).id, 9);
  assert.equal(C.matchActivity('Kiem thu', acts).id, 10);
  assert.equal(C.matchActivity('8', acts).id, 8);
  assert.equal(C.matchActivity('', acts).id, 9);
  assert.equal(C.matchActivity('Old', acts), null);
  assert.equal(C.matchActivity('Nope', acts), null);
  assert.equal(C.matchActivity('12', []).id, 12);
});

test('dupKey and fmtDMY', () => {
  assert.equal(C.dupKey(5, '2026-11-30', 1.5, ' Fix bug '), '5|2026-11-30|1.50|Fix bug');
  assert.equal(C.dupKey(5, '2026-11-30', '1.50', 'Fix bug'), C.dupKey(5, '2026-11-30', 1.5, 'Fix bug'));
  assert.equal(C.fmtDMY('2026-11-30'), '30/11/2026');
});
