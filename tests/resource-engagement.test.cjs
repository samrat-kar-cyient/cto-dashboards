'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const M = require('../weekly-status/resource-model.js');
const snapshot = require('../scripts/refresh-resource-snapshot.cjs');
const task = (fields = {}, solution = 'SOL2') => ({
  solution, category: 'Frame',
  fields: { TYPE: 'Production', DETAILS: 'Test task', ASSIGNEE: 'A', COMPLEXITY: 'M', 'DEV STATUS': 'In Progress', 'PLAN START': '2026-12-07', 'PLAN END': '2026-12-18', ...fields }
});
test('exact workbook effort argument including otherwise branch', () => {
  assert.deepEqual(['L', 'M', 'H', '', 'other'].map(level => M.effort('Prototype', level)), [1, 3, 4, 4, 4]);
  assert.deepEqual(['L', 'M', 'H', '', 'other'].map(level => M.effort('Production', level)), [2, 5, 10, 10, 10]);
});
test('inclusive working-day overlap conserves complexity effort, not duration', () => {
  const { tasks } = M.prepare({ tasks: [task()] });
  const result = M.aggregate(tasks, M.date('2026-12-07'), M.date('2026-12-14'), 5);
  assert.equal(result.rows[0].cells['2026-12-07'].effort, 2.5);
  assert.equal(result.rows[0].cells['2026-12-14'].effort, 2.5);
  assert.equal(result.rows[0].total, 5);
  assert.equal(M.weekdays(M.date('2026-12-11'), M.date('2026-12-14')), 2);
  assert.equal(M.date('2026-02-30'), null);
});
test('overlapping SOLs sum without capped utilization, future sheets are discovered', () => {
  const model = M.prepare({ tasks: [task({ COMPLEXITY: 'H', 'PLAN END': '2026-12-11' }), task({ 'PLAN END': '2026-12-11' }, 'SOL9')] });
  assert.deepEqual(model.projects.map(project => project.id), ['SOL2', 'SOL9']);
  const result = M.aggregate(model.tasks, M.date('2026-12-07'), M.date('2026-12-07'), 5);
  assert.equal(result.rows[0].total, 15);
  assert.equal(result.rows[0].cells['2026-12-07'].count, 2);
  assert.equal(result.rows[0].total / result.capacity * 100, 300);
  assert.equal(model.tasks.filter(item => M.matches(item, { solution: 'SOL9', status: 'In Progress', assignee: 'A', category: 'Frame' })).length, 1);
});
test('invalid dates and subtasks excluded; blank complexity follows workbook; unassigned exposed', () => {
  const { tasks } = M.prepare({ tasks: [task({ TYPE: 'Subtask' }), task({ 'PLAN END': '2026-12-06' }), task({ 'PLAN START': null }), task({ COMPLEXITY: null, ASSIGNEE: null })] });
  assert.deepEqual(tasks.map(item => item.included), [false, false, false, true]);
  assert.equal(tasks[3].effort, 10);
  assert.ok(tasks[3].issues.length);
  assert.equal(M.aggregate(tasks, M.date('2026-12-07'), M.date('2026-12-14'), 5).rows[0].assignee, 'Unassigned');
});
test('range validation, year boundary and weekend-only tasks', () => {
  assert.throws(() => M.aggregate([], M.date('2026-12-14'), M.date('2026-12-07'), 5));
  assert.throws(() => M.aggregate([], M.date('2026-12-07'), M.date('2026-12-14'), 0));
  assert.throws(() => M.aggregate([], M.date('2026-12-07'), M.date('2029-12-14'), 5));
  assert.equal(M.iso(M.monday(M.date('2027-01-01'))), '2026-12-28');
  assert.equal(M.prepare({ tasks: [task({ 'PLAN START': '2026-12-12', 'PLAN END': '2026-12-13' })] }).tasks[0].included, false);
});
test('public snapshot allowlists approved fields and never executes JavaScript', () => {
  const source = { tasks: [{ ...task(), sheet: 'private', fields: { ...task().fields, NOTES: 'omit', SECRET: 'omit' } }], source: 'private', sourceHash: 'private' };
  const result = snapshot(`window.PORTAL_DATA = ${JSON.stringify(source)};`);
  assert.equal(result.tasks[0].fields.NOTES, undefined);
  assert.equal(result.source, undefined);
  assert.equal(result.tasks[0].sheet, undefined);
  assert.throws(() => snapshot('window.PORTAL_DATA = {}; process.exit();'));
  assert.throws(() => snapshot('window.PORTAL_DATA = {"tasks":[]};'));
  const published = snapshot(fs.readFileSync(path.join(__dirname, '..', 'weekly-status', 'portal-data.js'), 'utf8'));
  assert.ok(published.tasks.length);
  assert.ok(M.prepare(published).projects.length >= 3);
});
