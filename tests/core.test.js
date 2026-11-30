'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../js/core.js');

test('detectColumns: template headers', () => {
  const cols = C.detectColumns([
    'Issue ID', 'Dự án', 'Tracker', 'Subject', 'Mô tả issue', 'Start date', 'Due date', 'Assignee', 'Component', 'Original Estimate',
    'Ngày (dd/mm/yyyy)', 'Đến ngày (tùy chọn)', 'Số giờ (mỗi ngày)', 'Phase', 'Type of work', 'Mô tả', 'OT', 'X-Jobs'
  ]);
  assert.deepEqual(cols, {
    issue: 0, project: 1, tracker: 2, subject: 3, issueDesc: 4, startDate: 5, dueDate: 6, assignee: 7, estimate: 9,
    date: 10, endDate: 11, hours: 12, phase: 13, activity: 14, comment: 15, ot: 16, xjob: 17
  });
});

test('detectColumns: English headers in another order', () => {
  const cols = C.detectColumns(['Description', 'Foo', 'Hour per day', 'Date', 'End Date', 'Issue', 'Type of work', 'Phase']);
  assert.equal(cols.comment, 0);
  assert.equal(cols.hours, 2);
  assert.equal(cols.date, 3);
  assert.equal(cols.endDate, 4);
  assert.equal(cols.issue, 5);
  assert.equal(cols.activity, 6);
  assert.equal(cols.phase, 7);
  assert.equal(cols.ot, undefined);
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

test('parseFlag', () => {
  assert.equal(C.parseFlag('x'), true);
  assert.equal(C.parseFlag('X'), true);
  assert.equal(C.parseFlag('Có'), true);
  assert.equal(C.parseFlag(1), true);
  assert.equal(C.parseFlag(true), true);
  assert.equal(C.parseFlag(''), false);
  assert.equal(C.parseFlag(0), false);
  assert.equal(C.parseFlag('không'), false);
  assert.equal(C.parseFlag(null), false);
});

test('matchOption', () => {
  const phases = [
    { id: '176', name: 'Daily Activity' },
    { id: '183', name: 'Training' },
    { id: '200', name: 'Phân tích' }
  ];
  assert.equal(C.matchOption('daily activity', phases).id, '176');
  assert.equal(C.matchOption(' Training ', phases).id, '183');
  assert.equal(C.matchOption('Phan tich', phases).id, '200');
  assert.equal(C.matchOption('176', phases).id, '176');
  assert.equal(C.matchOption(176, phases).id, '176');
  assert.equal(C.matchOption('', phases), null);
  assert.equal(C.matchOption('Coding', phases), null);
});

test('flattenErrors', () => {
  assert.equal(C.flattenErrors({ errors: ["Hours can't be blank"] }), "Hours can't be blank");
  assert.equal(C.flattenErrors({ errors: { hours: ["can't be blank"], phase: ['is required'] } }), "hours: can't be blank; phase: is required");
  assert.equal(C.flattenErrors({ success: false, message: 'Bad' }), 'Bad');
  assert.equal(C.flattenErrors({ error: 'Nope' }), 'Nope');
  assert.equal(C.flattenErrors(null), '');
});

test('groupKey: same subject (case/space-insensitive) + start date => same issue', () => {
  assert.equal(C.groupKey('pqa', ' Review  báo cáo ', '2026-11-01'), C.groupKey('PQA', 'review báo cáo', '2026-11-01'));
  assert.notEqual(C.groupKey('pqa', 'Review báo cáo', '2026-11-01'), C.groupKey('pqa', 'Review báo cáo', '2026-11-02'));
  assert.notEqual(C.groupKey('pqa', 'Họp', '2026-11-01'), C.groupKey('pqa', 'Hợp', '2026-11-01'));
  assert.notEqual(C.groupKey('a', 'X', ''), C.groupKey('b', 'X', ''));
});

test('dupKey and fmtDMY', () => {
  assert.equal(C.dupKey(5, '2026-11-30', 1.5, ' Fix bug '), '5|2026-11-30|1.50|Fix bug');
  assert.equal(C.dupKey(5, '2026-11-30', '1.50', 'Fix bug'), C.dupKey(5, '2026-11-30', 1.5, 'Fix bug'));
  assert.equal(C.fmtDMY('2026-11-30'), '30/11/2026');
});
