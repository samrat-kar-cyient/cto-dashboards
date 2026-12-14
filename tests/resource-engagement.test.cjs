'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const os = require('node:os');
const { execFileSync } = require('node:child_process');
const sourceDirectory = path.join(__dirname, '..', 'weekly-poc-status', 'src');
const M = require(path.join(sourceDirectory, 'resource-model.js'));
const snapshot = require(path.join(sourceDirectory, 'refresh-resource-snapshot.cjs'));
const task = (fields = {}, solution = 'SOL2') => ({
  solution, category: 'Frame',
  fields: { TYPE: 'Production', DETAILS: 'Test task', 'PROD ASSIGNEE': 'A', EFFORTS: 'M', 'DEV STATUS': 'In Progress', 'PLAN START': '2026-12-07', 'PLAN END': '2026-12-18', ...fields }
});
test('Excel refresh reschedules overdue tasks and preserves a backup', { skip: process.platform !== 'win32' }, () => {
  execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(__dirname, 'refresh-reschedule.test.ps1')], { stdio: 'pipe' });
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
test('overlapping projects share capacity proportionally and overflow to TBD', () => {
  const model = M.prepare({ tasks: [task({ EFFORTS: 'H', 'PLAN END': '2026-12-11' }), task({ 'PLAN END': '2026-12-11' }, 'SOL9')] });
  assert.deepEqual(model.projects.map(project => project.id), ['SOL2', 'SOL9']);
  const result = M.aggregate(model.tasks, M.date('2026-12-07'), M.date('2026-12-07'), 5);
  assert.equal(result.rows[0].total, 5);
  assert.equal(result.rows[0].cells['2026-12-07'].count, 2);
  assert.equal(result.rows[1].assignee, 'TBD');
  assert.ok(Math.abs(result.rows[1].total - 10) < 1e-10);
  assert.ok(Math.abs(result.allocations.get(model.tasks[0]).named - 10 / 3) < 1e-10);
  assert.ok(Math.abs(result.allocations.get(model.tasks[1]).named - 5 / 3) < 1e-10);
  assert.equal(model.tasks.filter(item => M.matches(item, { solution: 'SOL9', status: 'In Progress', assignee: 'A', category: 'Frame' })).length, 1);
});
test('invalid dates and subtasks excluded; blank complexity follows workbook; unassigned exposed', () => {
  const { tasks } = M.prepare({ tasks: [task({ TYPE: 'Subtask' }), task({ 'PLAN END': '2026-12-06' }), task({ 'PLAN START': null }), task({ EFFORTS: null, 'PROD ASSIGNEE': null })] });
  assert.deepEqual(tasks.map(item => item.included), [false, false, false, true]);
  assert.equal(tasks[3].effort, 10);
  assert.ok(tasks[3].issues.length);
  assert.equal(M.aggregate(tasks, M.date('2026-12-07'), M.date('2026-12-14'), 5).rows[0].assignee, 'TBD');
});
test('filters preserve portfolio allocation and resource view separates named and TBD', () => {
  const { tasks } = M.prepare({ tasks: [task({ EFFORTS: 'H', 'PLAN END': '2026-12-11' }), task({ 'PLAN END': '2026-12-11' }, 'SOL9'), task({ 'PROD ASSIGNEE': 'B', 'PLAN END': '2026-12-11' })] });
  const from = M.date('2026-12-07'), to = from;
  const all = M.aggregate(tasks, from, to, 5);
  const project = M.aggregate(tasks, from, to, 5, { solution: 'SOL9' });
  assert.ok(Math.abs(project.allocations.get(tasks[1]).named - all.allocations.get(tasks[1]).named) < 1e-10);
  assert.ok(Math.abs(project.allocations.get(tasks[1]).tbd - all.allocations.get(tasks[1]).tbd) < 1e-10);
  const gap = M.aggregate(tasks, from, to, 5, { resource: 'TBD' });
  assert.deepEqual(gap.rows.map(row => row.assignee), ['TBD']);
  assert.equal(gap.allocations.get(tasks[0]).named, 0);
  assert.equal(gap.allocations.has(tasks[2]), false);
  assert.equal(M.aggregate(tasks, from, to, 5, { resource: 'B' }).rows[0].total, 5);
});
test('dynamic tasks conserve effort, preserve dates and cap every named week', () => {
  const input = { tasks: [
    task({ EFFORTS: 'H', 'PLAN END': '2026-12-11' }, 'NEW1'),
    task({ EFFORTS: 'H', 'PLAN END': '2026-12-18' }, 'NEW2'),
    task({ 'PROD ASSIGNEE': null, EFFORTS: 'M' }, 'NEW3'),
    task({ 'PROD ASSIGNEE': 'B', EFFORTS: 'H', 'PLAN END': '2026-12-11' }, 'NEW4')
  ] };
  const before = JSON.stringify(input);
  const prepared = M.prepare(input);
  const result = M.aggregate(prepared.tasks, M.date('2026-12-07'), M.date('2026-12-14'), 5);
  assert.equal(JSON.stringify(input), before);
  assert.deepEqual(prepared.projects.map(project => project.id), ['NEW1', 'NEW2', 'NEW3', 'NEW4']);
  for (const row of result.rows.filter(row => row.assignee !== 'TBD')) {
    for (const cell of Object.values(row.cells)) assert.ok(cell.effort <= 5 + 1e-10);
  }
  for (const item of prepared.tasks) {
    const allocation = result.allocations.get(item);
    assert.ok(Math.abs(allocation.named + allocation.tbd - item.effort) < 1e-10);
  }
  assert.equal(result.allocations.get(prepared.tasks[2]).named, 0);
});
test('explicit hours use SOL2 remaining work and six-day weeks without complexity fallback', () => {
  const { tasks } = M.prepare({ tasks: [
    task({ EFFORTS: undefined, 'ESTIMATED HOURS': 80, 'REMAINING HOURS': 60, 'PLAN START': '2026-12-12', 'PLAN END': '2026-12-19' }),
    task({ 'DEV STATUS': 'Done', 'ESTIMATED HOURS': 30, 'REMAINING HOURS': 0, 'PLAN START': '2026-12-07', 'PLAN END': '2026-12-11' })
  ] });
  assert.equal(tasks[0].effort, 6);
  assert.equal(tasks[0].days, 7);
  assert.equal(tasks[0].workdays, 6);
  assert.deepEqual(tasks[0].issues, []);
  assert.equal(tasks[1].effort, 3);
  assert.equal(tasks[1].workdays, 5);
  const allocation = M.aggregate(tasks, M.date('2026-12-07'), M.date('2026-12-14'), 6);
  assert.ok(Math.abs(allocation.allocations.get(tasks[0]).named + allocation.allocations.get(tasks[0]).tbd - 6) < 1e-10);
  assert.throws(() => M.prepare({ tasks: [task({ 'ESTIMATED HOURS': 30, 'REMAINING HOURS': null })] }), /Invalid explicit hours/);
});
test('progress portal recognizes Saturday-only explicit-hours SOL2 plans', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const date = value =>');
  const end = html.indexOf('  const friday =', start);
  assert.ok(start >= 0 && end > start);
  const { schedule, planned } = new Function(`${html.slice(start, end)}; return { schedule, planned };`)();
  const saturday = task({ 'PLAN START': '2026-12-12', 'PLAN END': '2026-12-12', 'ESTIMATED HOURS': 5, 'REMAINING HOURS': 5 });
  assert.ok(schedule(saturday));
  assert.equal(planned(saturday, new Date(2026, 11, 12)), 1);
  assert.equal(schedule({ ...saturday, solution: 'SOL3' }), null);
});
test('progress task rows show elapsed calendar days, including zero and missing values', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('    const taskRow=(t,subtasks=[])=>{');
  const end = html.indexOf("    $('tasks').innerHTML=", start);
  assert.ok(start >= 0 && end > start);
  const render = new Function(`
    const escape = value => String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const schedule = () => true, isProduction = () => true, isSubtask = () => false;
    const category = () => 'Category', status = () => 'Status', statusClass = () => '', pct = value => String(value);
    const date = () => null, fmt = () => '', assignee = () => 'Assignee';
    ${html.slice(start, end)}
    return taskRow;
  `)();
  for (const [value, expected] of [[3, '3'], [0, '0'], [-3, '-3'], [null, '—'], ['', '—'], ['#VALUE!', '#VALUE!']]) {
    const row = render({ ...task({ 'PLANNED ELAPSED DAYS': value }), row: 2 });
    const cells = [...row.matchAll(/<td>(.*?)<\/td>/g)].map(match => match[1]);
    assert.equal(cells[6], expected);
    assert.equal(cells.length, 13);
  }
});
test('detailed tasks nest subtasks under their unfiltered sheet parent and retain subtask filtering', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  function renderTaskTable(');
  const end = html.indexOf('  function renderStructureProgress()', start);
  assert.ok(start >= 0 && end > start);
  const elements = Object.fromEntries(['search', 'completion-week', 'task-count', 'tasks', 'orphan-subtasks', 'orphan-subtask-list'].map(id => [id, { value: '__all__', innerHTML: '', textContent: '', hidden: false }]));
  elements.search.value = '';
  const tasks = [
    { ...task({ DETAILS: 'Parent', 'PLAN END': 'week-a' }), sheet: 'A', row: 2 },
    { ...task({ TYPE: 'Subtask', DETAILS: 'Child <one>', 'PLAN END': 'week-b' }), sheet: 'A', row: 3 },
    { ...task({ TYPE: 'Subtask', DETAILS: 'Child two', 'PLAN END': 'week-a' }), sheet: 'A', row: 4 },
    { ...task({ TYPE: 'Subtask', DETAILS: 'Orphan' }), sheet: 'B', row: 2 },
    { ...task({ DETAILS: 'Other parent' }), sheet: 'B', row: 3 },
    { ...task({ TYPE: 'Subtask', DETAILS: 'Other child' }), sheet: 'B', row: 4 }
  ];
  const render = new Function('data', '$', `
    const taskFilters = [];
    const escape = value => String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const isSubtask = t => String(t.fields.TYPE).toLowerCase() === 'subtask';
    const completionWeek = t => ({key:t.fields['PLAN END'], label:t.fields['PLAN END'], start:null});
    const schedule = () => true, isProduction = () => true;
    const category = t => t.category, status = () => 'Status', statusClass = () => '', pct = String;
    const date = () => null, fmt = () => '', assignee = () => 'Assignee';
    ${html.slice(start, end)}
    return renderTaskTable;
  `)({ tasks }, id => elements[id]);
  render(tasks);
  assert.equal((elements.tasks.innerHTML.match(/<tr>/g) || []).length, 2);
  assert.match(elements.tasks.innerHTML, /<details><summary>More details · row 2 · 2 subtasks<\/summary>[\s\S]*Child &lt;one>/);
  assert.ok(elements.tasks.innerHTML.indexOf('Child two') < elements.tasks.innerHTML.indexOf('Other parent'));
  assert.equal(elements['orphan-subtasks'].hidden, false);
  assert.match(elements['orphan-subtask-list'].innerHTML, /Orphan/);

  elements.search.value = 'child <one>';
  render(tasks);
  assert.match(elements.tasks.innerHTML, /Parent/);
  assert.match(elements.tasks.innerHTML, /Child &lt;one>/);
  assert.doesNotMatch(elements.tasks.innerHTML, /Child two|Other parent/);
  assert.equal(elements['orphan-subtasks'].hidden, true);

  elements.search.value = '';
  elements['completion-week'].value = 'week-a';
  render(tasks);
  assert.match(elements.tasks.innerHTML, /Child &lt;one>/);
  assert.match(elements.tasks.innerHTML, /2 subtasks/);
});
test('POC assignee filter lists scoped values and finds tasks or subtasks independently of production assignee', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const filtersStart = html.indexOf('  const taskFilters = [');
  const filtersEnd = html.indexOf('  function syncCompletionWeeks(', filtersStart);
  const assigneeStart = html.indexOf('  const assignee =');
  const assigneeEnd = html.indexOf('  const tasksForSelection =', assigneeStart);
  const renderStart = html.indexOf('  function renderTaskTable(');
  const renderEnd = html.indexOf('  function renderStructureProgress()', renderStart);
  assert.ok(filtersStart >= 0 && filtersEnd > filtersStart && assigneeStart >= 0 && assigneeEnd > assigneeStart && renderStart >= 0 && renderEnd > renderStart);
  const ids = ['task-status', 'task-assignee', 'task-poc-assignee', 'task-category', 'search', 'completion-week', 'task-count', 'tasks', 'orphan-subtasks', 'orphan-subtask-list'];
  const elements = Object.fromEntries(ids.map(id => [id, { value: '__all__', innerHTML: '', textContent: '', hidden: false }]));
  elements.search.value = '';
  const tasks = [
    { ...task({ DETAILS: 'Parent', 'PROD ASSIGNEE': 'Production', 'POC ASSIGNEE': ' Alice ' }), sheet: 'A', row: 2 },
    { ...task({ TYPE: 'Subtask', DETAILS: 'Matching child', 'POC ASSIGNEE': 'BOB' }), sheet: 'A', row: 3 },
    { ...task({ DETAILS: 'Unassigned parent', 'POC ASSIGNEE': null }), sheet: 'A', row: 4 }
  ];
  const api = new Function('data', '$', `
    const escape = value => String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const isSubtask = t => String(t.fields.TYPE).toLowerCase() === 'subtask';
    const completionWeek = () => ({key:'week', label:'Week', start:null});
    const schedule = () => true, isProduction = () => true;
    const category = t => t.category, status = t => t.fields['DEV STATUS'], statusClass = () => '', pct = String;
    const date = () => null, fmt = () => '';
    ${html.slice(assigneeStart, assigneeEnd)}
    const tasksForSelection = () => data.tasks;
    const syncCompletionWeeks = () => {};
    ${html.slice(filtersStart, filtersEnd)}
    ${html.slice(renderStart, renderEnd)}
    return {syncTaskFilters, renderTaskTable};
  `)({ tasks }, id => elements[id]);
  api.syncTaskFilters();
  assert.match(elements['task-poc-assignee'].innerHTML, /value="alice">Alice/);
  assert.match(elements['task-poc-assignee'].innerHTML, /value="bob">BOB/);
  assert.match(elements['task-poc-assignee'].innerHTML, /value="unassigned">Unassigned/);
  elements['task-poc-assignee'].value = 'bob';
  api.renderTaskTable();
  assert.match(elements.tasks.innerHTML, /Parent/);
  assert.match(elements.tasks.innerHTML, /Matching child/);
  assert.doesNotMatch(elements.tasks.innerHTML, /Unassigned parent/);
  elements['task-poc-assignee'].value = 'unassigned';
  api.renderTaskTable();
  assert.match(elements.tasks.innerHTML, /Unassigned parent/);
  assert.doesNotMatch(elements.tasks.innerHTML, /Matching child/);
});
test('progress status styling is case-insensitive and leaves other statuses neutral', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const statusClasses =');
  const end = html.indexOf('  const filterKey =', start);
  assert.ok(start >= 0 && end > start);
  const statusClass = new Function(`${html.slice(start, end)}; return statusClass;`)();
  assert.equal(statusClass(' SME_CHECK '), 'status-sme-check');
  assert.equal(statusClass('SME CHECK'), 'status-sme-check');
  assert.equal(statusClass('In Progress'), 'status-in-progress');
  assert.equal(statusClass('done'), 'status-done');
  assert.equal(statusClass('Not Started'), '');
  assert.equal(statusClass('constructor'), '');
});
test('structure progress counts all task rows, escapes cells and hides historical data', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  assert.match(html, /<tbody id="tasks"><\/tbody><\/table><\/div>\s*<details id="orphan-subtasks"[^>]*>[\s\S]*?<\/details>\s*<\/section>\s*<section[^>]*id="structure-section"/);
  const start = html.indexOf('  function renderStructureProgress() {');
  const end = html.indexOf("  $('solution').addEventListener", start);
  assert.ok(start >= 0 && end > start);
  const render = new Function('window', '$', 'checkpointDate', `
    const escape = value => String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const pct = value => (value * 100).toFixed(1) + '%';
    const statusClass = () => '';
    ${html.slice(start, end)}
    renderStructureProgress();
  `);
  const snapshot = { structures: ['Frame <A>', 'Other'], rows: [
    { contribution: true, cells: ['Contribution', null, 0.1, 0.9] },
    { contribution: false, cells: ['First <task>', 'Stage', ' DONE ', null] },
    { contribution: false, cells: ['Second', 'Stage', '', 'In Progress'] }
  ] };
  function run(data, date = '') {
    const elements = new Map();
    const element = id => {
      if (!elements.has(id)) elements.set(id, { hidden: true, textContent: '', innerHTML: '' });
      return elements.get(id);
    };
    render({ STRUCTURE_PROGRESS: data }, element, date);
    return element;
  }
  const element = run(snapshot);
  assert.equal(element('structure-section').hidden, false);
  assert.match(element('structure-cards').innerHTML, /Frame &lt;A>/);
  assert.match(element('structure-cards').innerHTML, /50\.0%/);
  assert.match(element('structure-cards').innerHTML, /0\.0%/);
  assert.match(element('structure-rows').innerHTML, /10\.0%/);
  assert.match(element('structure-rows').innerHTML, /First &lt;task>/);
  assert.equal(element('structure-table-wrap').hidden, false);
  assert.equal(run(snapshot, '2026-12-11')('structure-section').hidden, true);
  const invalid = run({ structures: ['Frame'], rows: [{ contribution: false, cells: [] }] });
  assert.equal(invalid('structure-error').hidden, false);
  assert.equal(invalid('structure-table-wrap').hidden, true);
});
test('published structure snapshot has a complete table with matching column counts', () => {
  const source = fs.readFileSync(path.join(sourceDirectory, 'structure-data.js'), 'utf8');
  const match = source.match(/^\s*window\.STRUCTURE_PROGRESS\s*=\s*([\s\S]*?)\s*;\s*$/);
  assert.ok(match, 'Expected a structure data JSON assignment');
  const data = JSON.parse(match[1]);
  assert.ok(Array.isArray(data.structures) && data.structures.length > 0);
  assert.equal(new Set(data.structures.map(name => name.trim().toLowerCase())).size, data.structures.length);
  assert.ok(data.structures.every(name => typeof name === 'string' && name.trim()));
  assert.ok(Array.isArray(data.rows) && data.rows.some(row => !row.contribution));
  for (const row of data.rows) {
    assert.equal(typeof row.contribution, 'boolean');
    assert.equal(row.cells.length, data.structures.length + 2);
    assert.ok(typeof row.cells[0] === 'string' && row.cells[0].trim());
    assert.ok(row.cells.every(cell => cell === null || ['string', 'number', 'boolean'].includes(typeof cell)));
  }
});
test('range validation, year boundary and weekend-only tasks', () => {
  assert.throws(() => M.aggregate([], M.date('2026-12-14'), M.date('2026-12-07'), 5));
  assert.throws(() => M.aggregate([], M.date('2026-12-07'), M.date('2026-12-14'), 0));
  assert.throws(() => M.aggregate([], M.date('2026-12-07'), M.date('2029-12-14'), 5));
  assert.equal(M.iso(M.monday(M.date('2027-01-01'))), '2026-12-28');
  assert.equal(M.prepare({ tasks: [task({ 'PLAN START': '2026-12-12', 'PLAN END': '2026-12-13' })] }).tasks[0].included, false);
});
test('public snapshot allowlists approved fields and never executes JavaScript', () => {
  const source = { tasks: [{ ...task(), sheet: 'private', fields: { ...task().fields, 'POC ASSIGNEE': 'POC only', OWN_TOOL: false, MCP: 'Server', SKILLS: 'Modeling', ASSIGNEE: 'legacy', 'ESTIMATED HOURS': 30, 'REMAINING HOURS': 20, NOTES: 'omit', SECRET: 'omit' } }], source: 'private', sourceHash: 'private' };
  const result = snapshot(`window.PORTAL_DATA = ${JSON.stringify(source)};`);
  assert.equal(result.tasks[0].fields.NOTES, undefined);
  assert.equal(result.tasks[0].fields['REMAINING HOURS'], 20);
  assert.equal(result.tasks[0].fields['PROD ASSIGNEE'], 'A');
  assert.equal(result.tasks[0].fields['POC ASSIGNEE'], 'POC only');
  assert.equal(result.tasks[0].fields.OWN_TOOL, false);
  assert.equal(result.tasks[0].fields.MCP, 'Server');
  assert.equal(result.tasks[0].fields.SKILLS, 'Modeling');
  assert.equal(result.tasks[0].fields.EFFORTS, 'M');
  assert.equal(result.tasks[0].fields.ASSIGNEE, undefined);
  assert.equal(result.source, undefined);
  assert.equal(result.tasks[0].sheet, undefined);
  assert.throws(() => snapshot('window.PORTAL_DATA = {}; process.exit();'));
  assert.throws(() => snapshot('window.PORTAL_DATA = {"tasks":[]};'));
  const published = snapshot(fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8'));
  assert.ok(published.tasks.length);
  assert.ok(M.prepare(published).projects.length >= 3);
});
test('entire published snapshot conserves effort without changing dates or overloading named resources', () => {
  const data = snapshot(fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8'));
  const before = JSON.stringify(data);
  const tasks = M.prepare(data).tasks.filter(item => item.included);
  const from = M.monday(new Date(Math.min(...tasks.map(item => +item.start))));
  const to = M.monday(new Date(Math.max(...tasks.map(item => +item.end))));
  const result = M.aggregate(tasks, from, to, 5);
  assert.equal(JSON.stringify(data), before);
  for (const row of result.rows.filter(row => row.assignee !== 'TBD')) {
    for (const cell of Object.values(row.cells)) assert.ok(cell.effort <= 5 + 1e-10);
  }
  for (const item of tasks) {
    const allocation = result.allocations.get(item);
    assert.ok(Math.abs(allocation.named + allocation.tbd - item.effort) < 1e-9);
  }
});
test('page renders allocations and updates on resource filter changes', () => {
  const elements = new Map();
  function element(id) {
    if (!elements.has(id)) elements.set(id, {
      value: '', innerHTML: '', textContent: '', hidden: false, listeners: {},
      addEventListener(event, callback) { this.listeners[event] = callback; },
      replaceChildren() { this.innerHTML = ''; }
    });
    return elements.get(id);
  }
  const data = { tasks: [task({ EFFORTS: 'H', 'PLAN END': '2026-12-11', 'POC ASSIGNEE': 'POC only', OWN_TOOL: '<tool>', MCP: 'Server', SKILLS: 'Modeling' })] };
  const context = { window: { ResourceModel: M, PORTAL_DATA: data }, document: { getElementById: element }, Date };
  vm.runInNewContext(fs.readFileSync(path.join(sourceDirectory, 'resource-engagement.js'), 'utf8'), context);
  element('from').value = element('to').value = '2026-12-07';
  element('filters').listeners.input();
  assert.equal(element('error').hidden, true);
  assert.match(element('load').innerHTML, /TBD/);
  assert.match(element('tasks').innerHTML, /A: 5 days; TBD: 5 days in range/);
  assert.match(element('chart').innerHTML, /TBD 5 days \(100% of one person\)/);
  assert.match(element('tasks').innerHTML, /POC only/);
  assert.match(element('tasks').innerHTML, /&lt;tool&gt;/);
  assert.match(element('tasks').innerHTML, /Server/);
  assert.match(element('tasks').innerHTML, /Modeling/);
  assert.doesNotMatch(element('assignee').innerHTML, /POC only/);
  element('resource').value = 'TBD';
  element('filters').listeners.change();
  assert.match(element('summary').textContent, /5 TBD days/);
  assert.match(element('tasks').innerHTML, /A: 0 days; TBD: 5 days in range/);
});
test('only production assignees receive allocation, with no POC or legacy fallback', () => {
  const { tasks } = M.prepare({ tasks: [
    task({ 'PROD ASSIGNEE': ' Production ', 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy', COMPLEXITY: 'H' }),
    task({ 'PROD ASSIGNEE': ' ', 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy' })
  ] });
  assert.equal(tasks[0].assignee, 'Production');
  assert.equal(tasks[0].effort, 5);
  assert.equal(tasks[1].assignee, 'Unassigned');
  const result = M.aggregate(tasks, M.date('2026-12-07'), M.date('2026-12-14'), 5);
  assert.deepEqual(result.rows.map(row => row.assignee), ['Production', 'TBD']);
  assert.equal(result.allocations.get(tasks[1]).named, 0);
  assert.equal(result.allocations.get(tasks[1]).tbd, 5);
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const assignee =');
  const end = html.indexOf('  const filterKey =', start);
  assert.ok(start >= 0 && end > start);
  const assignee = new Function(`${html.slice(start, end)}; return assignee;`)();
  assert.equal(assignee(task({ 'PROD ASSIGNEE': ' Production ', 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy' })), 'Production');
  assert.equal(assignee(task({ 'PROD ASSIGNEE': null, 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy' })), 'Unassigned');
});
test('all exported task sheets share a schema and both generated snapshots stay in sync', () => {
  const source = fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8');
  const read = text => JSON.parse(text.match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  const data = read(source);
  const schema = Object.keys(data.tasks[0].fields).sort();
  for (const item of data.tasks) assert.deepEqual(Object.keys(item.fields).sort(), schema, item.solution);
  assert.deepEqual(read(fs.readFileSync(path.join(sourceDirectory, 'resource-data.js'), 'utf8')), snapshot(source));
});
test('published elapsed days match the planned date difference on every valid task', () => {
  const source = fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8');
  const data = JSON.parse(source.match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  let checked = 0;
  for (const { fields } of data.tasks) {
    const start = M.date(fields['PLAN START']), end = M.date(fields['PLAN END']);
    if (!start || !end) continue;
    assert.equal(fields['PLANNED ELAPSED DAYS'], (end - start) / M.DAY);
    checked++;
  }
  assert.ok(checked > 0);
});
test('checkpoint index references valid snapshot files with matching dates and tasks', () => {
  const directory = path.join(sourceDirectory, 'retro');
  const assignment = (file, variable) => {
    const text = fs.readFileSync(file, 'utf8');
    const match = text.match(new RegExp(`^\\s*window\\.${variable}\\s*=\\s*([\\s\\S]*?)\\s*;\\s*$`));
    assert.ok(match, `Invalid ${variable} assignment`);
    return JSON.parse(match[1]);
  };
  const checkpoints = assignment(path.join(directory, 'index.js'), 'PORTAL_RETRO_INDEX');
  assert.ok(Array.isArray(checkpoints));
  assert.equal(new Set(checkpoints.map(item => item.date)).size, checkpoints.length);
  for (const checkpoint of checkpoints) {
    assert.ok(M.date(checkpoint.date), `Invalid checkpoint date ${checkpoint.date}`);
    const data = assignment(path.join(directory, `${checkpoint.date}.js`), 'PORTAL_RETRO_DATA');
    assert.equal(data.asOfDate, checkpoint.date);
    assert.ok(Array.isArray(data.tasks) && data.tasks.length);
    assert.ok(M.prepare(data).projects.length);
  }
});
test('checkpoint selection loads historical data on demand and reports missing files', async () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('(async () => {');
  const end = html.indexOf('  const reportingWeek=', start);
  assert.ok(start >= 0 && end > start);
  const bootstrap = `${html.slice(start, end)} return { data, today }; })()`;
  async function load(search, missing = false) {
    const elements = new Map(), requested = [];
    const element = id => {
      if (!elements.has(id)) elements.set(id, {
        value: '', hidden: true, textContent: '', children: [], listeners: {},
        appendChild(child) { this.children.push(child); },
        addEventListener(event, callback) { this.listeners[event] = callback; }
      });
      return elements.get(id);
    };
    const latest = { tasks: [task({ DETAILS: 'Latest' })] };
    const historical = { asOfDate: '2026-12-11', tasks: [task({ DETAILS: 'Historical' })] };
    const window = { PORTAL_DATA: latest, PORTAL_RETRO_INDEX: [{ date: '2026-12-11' }], location: { href: `https://example.test/portal.html${search}`, search } };
    const document = {
      getElementById: element,
      createElement: () => ({}),
      head: { appendChild(script) {
        requested.push(script.src);
        if (missing) script.onerror();
        else { window.PORTAL_RETRO_DATA = historical; script.onload(); }
      } }
    };
    const result = await vm.runInNewContext(bootstrap, { window, document, URL, URLSearchParams, Date });
    return { result, element, requested, window };
  }
  const current = await load('');
  assert.equal(current.result.data.tasks[0].fields.DETAILS, 'Latest');
  assert.equal(current.requested.length, 0);
  current.element('checkpoint-select').value = '2026-12-11';
  current.element('checkpoint-select').listeners.change();
  assert.match(current.window.location.href, /checkpoint=2026-12-11/);
  const old = await load('?checkpoint=2026-12-11');
  assert.equal(old.requested[0], 'retro/2026-12-11.js');
  assert.equal(old.result.data.tasks[0].fields.DETAILS, 'Historical');
  assert.equal(old.result.today.getFullYear(), 2026);
  assert.equal(old.result.today.getMonth(), 11);
  assert.equal(old.result.today.getDate(), 11);
  const missing = await load('?checkpoint=2026-12-11', true);
  assert.equal(missing.result, undefined);
  assert.match(missing.element('checkpoint-error').textContent, /could not be loaded/);
  assert.equal(missing.element('portal-main').hidden, true);
});
test('relocated refresh CLI resolves defaults beside the script, not the working directory', t => {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'portal-refresh-'));
  t.after(() => fs.rmSync(directory, { recursive: true, force: true }));
  const scripts = path.join(directory, 'src');
  fs.mkdirSync(scripts);
  for (const file of ['refresh-resource-snapshot.cjs', 'resource-model.js']) {
    fs.copyFileSync(path.join(sourceDirectory, file), path.join(scripts, file));
  }
  const input = `window.PORTAL_DATA = ${JSON.stringify({ tasks: [task()] })};`;
  fs.writeFileSync(path.join(scripts, 'portal-data.js'), input);
  execFileSync(process.execPath, [path.join(scripts, 'refresh-resource-snapshot.cjs')], { cwd: directory });
  const output = fs.readFileSync(path.join(scripts, 'resource-data.js'), 'utf8');
  assert.deepEqual(JSON.parse(output.match(/^window\.PORTAL_DATA = ([\s\S]*);\n$/)[1]), snapshot(input));
  fs.writeFileSync(path.join(scripts, 'portal-data.js'), 'window.PORTAL_DATA = {"tasks":[]};');
  assert.throws(() => execFileSync(process.execPath, [path.join(scripts, 'refresh-resource-snapshot.cjs')], { cwd: directory, stdio: 'pipe' }));
  assert.equal(fs.readFileSync(path.join(scripts, 'resource-data.js'), 'utf8'), output);
});
test('site entry redirect and page assets resolve within the relocated public folder', () => {
  for (const file of fs.readdirSync(sourceDirectory).filter(file => file.endsWith('.html'))) {
    const html = fs.readFileSync(path.join(sourceDirectory, file), 'utf8');
    const references = [...html.matchAll(/(?:src|href)=["']([^"']+)["']|url=([^"'>\s]+)/gi)];
    for (const match of references) {
      const target = match[1] || match[2];
      if (/^(?:#|[a-z]+:|\/\/)/i.test(target)) continue;
      assert.ok(fs.statSync(path.join(sourceDirectory, target)).isFile(), `${file}: missing ${target}`);
    }
  }
});
