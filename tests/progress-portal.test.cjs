'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const os = require('node:os');
const { execFileSync } = require('node:child_process');
const sourceDirectory = path.join(__dirname, '..', 'weekly-poc-status', 'src');
const task = (fields = {}, solution = 'SOL2') => ({
  solution, category: 'Frame',
  fields: { TYPE: 'Production', DETAILS: 'Test task', 'PROD ASSIGNEE': 'A', STATUS: 'In Progress', 'PLAN START': '2026-12-07', 'PLAN END': '2026-12-18', ...fields }
});
const milestones = [
  { solution: 'SOL2', id: 'M1', date: '2027-01-30', scope: 'Radiator', categories: ['radiator'] },
  { solution: 'SOL3', id: 'M1', date: '2027-01-30', scope: 'All levels', categories: null },
  { solution: 'SOL4', id: 'M1', date: '2026-12-30', scope: '2D', categories: ['2d'] }
];
test('publishing commits the approved master workbook and snapshots without unrelated files', { skip: process.platform !== 'win32' }, t => {
  const base = fs.mkdtempSync(path.join(os.tmpdir(), 'portal-publish-'));
  t.after(() => fs.rmSync(base, { recursive: true, force: true }));
  const repository = path.join(base, 'repo');
  const remote = path.join(base, 'remote.git');
  fs.mkdirSync(repository);
  const git = (...args) => execFileSync('git', ['-C', repository, ...args], { encoding: 'utf8', stdio: 'pipe' }).trim();
  execFileSync('git', ['init', '--bare', remote], { stdio: 'pipe' });
  git('init', '-b', 'main');
  git('config', 'user.name', 'Portal test');
  git('config', 'user.email', 'portal-test@example.invalid');
  git('config', 'commit.gpgsign', 'false');
  const src = path.join(repository, 'weekly-poc-status', 'src');
  fs.mkdirSync(path.join(src, 'retro'), { recursive: true });
  for (const file of ['portal-data.js', 'structure-data.js', 'retro/index.js']) {
    fs.writeFileSync(path.join(src, file), 'initial');
  }
  fs.writeFileSync(path.join(repository, 'unrelated.txt'), 'initial');
  git('add', '.');
  git('commit', '-m', 'initial');
  git('remote', 'add', 'origin', remote);
  git('push', '-u', 'origin', 'main');
  fs.writeFileSync(path.join(src, 'portal-data.js'), 'updated');
  fs.writeFileSync(path.join(repository, 'unrelated.txt'), 'unrelated update');
  fs.writeFileSync(path.join(repository, 'weekly-poc-status', 'master-project-plan.xlsx'), 'approved master workbook');
  fs.writeFileSync(path.join(repository, 'weekly-poc-status', 'structure-progress.xlsx'), 'local-only input');
  git('add', 'unrelated.txt');
  const script = path.join(base, 'publish-test.ps1');
  fs.writeFileSync(script, `
param([string]$Source, [string]$Directory)
$ErrorActionPreference = 'Stop'
$directory = $Directory
function Write-RefreshStep([string]$message, [int]$percent = -1) {}
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($Source, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw 'Refresh script syntax errors.' }
$function = $ast.Find({param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Publish-PortalSnapshots'}, $true)
Invoke-Expression $function.Extent.Text
Publish-PortalSnapshots
`);
  const publish = () => execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', script,
    '-Source', path.join(sourceDirectory, 'refresh-portal.ps1'), '-Directory', src], { stdio: 'pipe' });
  publish();
  assert.equal(git('log', '-1', '--format=%s'), 'data refresh');
  assert.deepEqual(git('show', '--format=', '--name-only', 'HEAD').split('\n'), [
    'weekly-poc-status/master-project-plan.xlsx', 'weekly-poc-status/src/portal-data.js'
  ]);
  assert.equal(git('diff', '--cached', '--name-only'), 'unrelated.txt');
  assert.equal(git('rev-parse', 'HEAD'), git('rev-parse', 'origin/main'));
  const head = git('rev-parse', 'HEAD');
  publish();
  assert.equal(git('rev-parse', 'HEAD'), head, 'No-op publishing must not create an empty commit');
  fs.writeFileSync(path.join(repository, 'weekly-poc-status', 'master-project-plan.xlsx'), 'updated approved master workbook');
  publish();
  assert.equal(git('show', '--format=', '--name-only', 'HEAD'), 'weekly-poc-status/master-project-plan.xlsx');
  assert.equal(git('rev-parse', 'HEAD'), git('rev-parse', 'origin/main'));
  git('remote', 'set-url', 'origin', path.join(base, 'missing.git'));
  assert.throws(publish, /Git push failed/);
});
test('Excel refresh reschedules overdue tasks and preserves a backup', { skip: process.platform !== 'win32' }, () => {
  execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(__dirname, 'refresh-reschedule.test.ps1')], { stdio: 'pipe' });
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
test('renamed and historical statuses produce identical progress without changing dates', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const date = value =>');
  const end = html.indexOf('  const friday =', start);
  const { date, schedule, planned, progress, actual, taskStatus } = new Function(
    `${html.slice(start, end)}; return { date, schedule, planned, progress, actual, taskStatus };`
  )();
  for (const status of ['Done', 'In Progress', 'SME_CHECK', '']) {
    const current = task({ STATUS: status, PROGRESS: 0.4, 'ACTUAL END': '2026-12-18', 'REMAINING HOURS': 20 });
    const historical = structuredClone(current);
    delete historical.fields.STATUS;
    historical.fields['DEV STATUS'] = status;
    const before = JSON.stringify([current, historical]);
    assert.equal(taskStatus(current), taskStatus(historical));
    assert.deepEqual(schedule(current), schedule(historical));
    assert.equal(progress(current), progress(historical));
    for (const asOf of ['2026-12-06', '2026-12-12', '2026-12-18']) {
      assert.equal(planned(current, date(asOf)), planned(historical, date(asOf)));
      assert.equal(actual(current, date(asOf), date('2026-12-15')), actual(historical, date(asOf), date('2026-12-15')));
    }
    assert.equal(JSON.stringify([current, historical]), before);
  }
  assert.equal(taskStatus(task({ STATUS: '', 'DEV STATUS': 'Done' })), '');
});
test('SOL2 saved plan has valid schedules for all structures', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const date = value =>');
  const end = html.indexOf('  const friday =', start);
  const { schedule } = new Function(`${html.slice(start, end)}; return { schedule };`)();
  const read = (file, variable) => JSON.parse(fs.readFileSync(path.join(sourceDirectory, file), 'utf8')
    .match(new RegExp(`^window\\.${variable} = ([\\s\\S]*);\\s*$`))[1]);
  const data = read('portal-data.js', 'PORTAL_DATA');
  const structures = read('structure-data.js', 'STRUCTURE_PROGRESS').structures;
  const tasks = data.tasks.filter(t => t.solution === 'SOL2' && (t.fields.TASK ?? t.fields.TYPE).trim().toLowerCase() === 'production');
  for (const structure of [...structures, 'E2E & Packaging']) {
    const key = structure.trim().toLowerCase();
    const selected = tasks.filter(t => t.category.trim().toLowerCase() === key);
    assert.ok(selected.length && selected.every(t => schedule(t)), `Missing or invalid plan for ${structure}`);
  }
});
test('SOL2 tasks with reported progress are not marked Not Started', () => {
  const data = JSON.parse(fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8')
    .match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  const tasks = data.tasks.filter(t => t.solution === 'SOL2');
  assert.ok(tasks.length);
  for (const task of tasks) {
    if (String(task.fields.STATUS ?? '').trim().toLowerCase() === 'not started') {
      assert.ok(!(Number(task.fields.PROGRESS) > 0),
        `${task.sheet} row ${task.row}: ${task.fields.DETAILS} reports progress but is Not Started`);
    }
  }
});
test('SOL3 saved production tasks have valid planned schedules', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const date = value =>');
  const end = html.indexOf('  const friday =', start);
  const { schedule } = new Function(`${html.slice(start, end)}; return { schedule };`)();
  const data = JSON.parse(fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8')
    .match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  const production = data.tasks.filter(t => t.solution === 'SOL3' && (t.fields.TASK ?? t.fields.TYPE).trim().toLowerCase() === 'production');
  assert.ok(production.length);
  for (const task of production) {
    assert.ok(schedule(task), `${task.sheet} row ${task.row}: ${task.fields.DETAILS} has an invalid planned schedule`);
  }
});
test('SOL3 reported progress has consistent actual dates', () => {
  const data = JSON.parse(fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8')
    .match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  const asOf = data.refreshedAt.slice(0, 10);
  const production = data.tasks.filter(t => t.solution === 'SOL3' && (t.fields.TASK ?? t.fields.TYPE).trim().toLowerCase() === 'production');
  assert.ok(production.length);
  for (const task of production) {
    const start = task.fields['ACTUAL START'], end = task.fields['ACTUAL END'];
    const label = `${task.sheet} row ${task.row}: ${task.fields.DETAILS}`;
    if (start && end) assert.ok(end >= start, `${label} finishes before its actual start`);
    if (start && (Number(task.fields.PROGRESS) > 0 || task.fields.STATUS.trim().toLowerCase() === 'done')) {
      assert.ok(start <= asOf, `${label} reports progress before its actual start`);
    }
  }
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
    const showElapsed = true, legacyColumns = [['POC ASSIGNEE'],['OWN_TOOL'],['MCP'],['SKILLS']];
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
  const elements = Object.fromEntries(['search', 'completion-week', 'task-count', 'task-head', 'task-poc-filter', 'tasks', 'orphan-subtasks', 'orphan-subtask-list'].map(id => [id, { value: '__all__', innerHTML: '', textContent: '', hidden: false }]));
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
test('new task schema renders assignees and subtasks without legacy columns', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const elements = Object.fromEntries(['task-status', 'task-assignee', 'task-category', 'search', 'completion-week', 'task-count', 'task-head', 'task-poc-filter', 'tasks', 'orphan-subtasks', 'orphan-subtask-list'].map(id => [id, { value: '__all__', innerHTML: '', textContent: '', hidden: false }]));
  elements.search.value = '';
  const tasks = [
    { solution: 'SOL3', sheet: 'A', row: 2, category: 'L1', fields: { TASK: 'Production', TYPE: 'L1', DETAILS: 'Parent', ASSIGNEE: 'Rohan', STATUS: 'In Progress' } },
    { solution: 'SOL3', sheet: 'A', row: 3, category: 'L1', fields: { TASK: 'Subtask', TYPE: 'L1', DETAILS: 'Child', ASSIGNEE: 'Rohan', STATUS: 'In Progress' } }
  ];
  const api = new Function('data', '$', `
    const escape = value => String(value ?? ''), schedule = () => true;
    const completionWeek = () => ({key:'week', label:'Week', start:null});
    const category = t => t.category, status = t => t.fields.STATUS, statusClass = () => '', pct = String;
    const date = () => null, fmt = () => '';
    ${slice('  const taskKind =', '  const taskStatus =')}
    ${slice('  const assignee =', '  const filterKey =')}
    const filterKey = value => String(value).trim().toLowerCase();
    ${slice('  const taskFilters = [', '  function syncTaskFilters()')}
    ${slice('  function renderTaskTable(', '  function renderStructureProgress()')}
    return {renderTaskTable, taskFilters, isProduction, isSubtask};
  `)({ tasks }, id => elements[id]);
  assert.equal(api.isProduction(tasks[0]), true);
  assert.equal(api.isSubtask(tasks[1]), true);
  assert.equal(api.isProduction({ fields: { TASK: '', TYPE: 'Production' } }), false);
  assert.ok(!api.taskFilters.some(filter => filter.id === 'task-poc-assignee'));
  api.renderTaskTable(tasks);
  assert.match(elements.tasks.innerHTML, /Parent[\s\S]*Child/);
  assert.match(elements.tasks.innerHTML, /<td>Rohan<\/td>/);
  assert.match(elements.tasks.innerHTML, /colspan="8"/);
  assert.doesNotMatch(elements['task-head'].innerHTML, /POC assignee|Own tool|Planned elapsed/);
  assert.equal(elements['task-poc-filter'].hidden, true);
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
  const ids = ['task-status', 'task-assignee', 'task-poc-assignee', 'task-category', 'search', 'completion-week', 'task-count', 'task-head', 'task-poc-filter', 'tasks', 'orphan-subtasks', 'orphan-subtask-list'];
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
    const category = t => t.category, status = t => t.fields.STATUS, statusClass = () => '', pct = String;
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
test('milestone markers use latest workbook data and reject invalid dates', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const milestoneTargets =');
  const end = html.indexOf('  function setCategories()', start);
  assert.ok(start >= 0 && end > start);
  const select = new Function('window', '$', 'date', 'checkpointError', `
    ${html.slice(start, end)}
    return milestonesForSelection;
  `);
  const elements = { solution: { value: 'SOL3' }, category: { value: '__all__' }, 'portal-main': { hidden: false } };
  let error = '';
  const latest = [
    { solution: 'SOL3', id: 'M1', date: '2027-03-15', scope: '', categories: ['l1', 'l2'] },
    { solution: 'SOL3', id: 'M2', date: '2027-04-30', scope: 'L3', categories: ['l3'] }
  ];
  const result = select({ PORTAL_DATA: { milestones: latest } }, id => elements[id],
    value => /^\d{4}-\d{2}-\d{2}$/.test(value) ? new Date(value) : null, message => { error = message; });
  assert.equal(result()[0].date, '2027-03-15');
  assert.equal(result()[0].scope, '');
  for (const [category, expected] of [['L1', 'M1'], ['L2', 'M1'], ['L3', 'M2']]) {
    elements.category.value = category;
    assert.deepEqual(result().map(m => m.id), [expected]);
  }
  latest[0].scope = 1;
  assert.equal(select({ PORTAL_DATA: { milestones: latest } }, id => elements[id], () => new Date(), message => { error = message; }), undefined);
  assert.match(error, /Milestone data is missing or invalid/);
  latest[0].scope = '';
  latest[0].date = 'invalid';
  assert.equal(select({ PORTAL_DATA: { milestones: latest } }, id => elements[id],
    value => /^\d{4}-\d{2}-\d{2}$/.test(value) ? new Date(value) : null, message => { error = message; }), undefined);
  assert.equal(elements['portal-main'].hidden, true);
  assert.match(error, /Milestone data is missing or invalid/);
});
test('All solutions equally weights solution percentages in numbers and chart data', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const elements = new Map();
  const $ = id => {
    if (!elements.has(id)) elements.set(id, { value: '__all__', innerHTML: '', textContent: '', hidden: false, clientWidth: 1400 });
    return elements.get(id);
  };
  const data = { refreshedAt: '2026-12-11', tasks: [
    task({ STATUS: 'Done', 'PLAN END': '2026-12-10', 'ACTUAL END': '2026-12-10' }),
    ...Array.from({ length: 3 }, () => task({ STATUS: 'Not Started', PROGRESS: 0 }, 'SOL3')),
    task({ PROGRESS: 0.2 }, 'SOL4'),
    task({ 'PLAN END': null }, 'SOL4'),
    task({ TYPE: 'Subtask', STATUS: 'Done' }, 'SOL4')
  ] };
  $('solution').value = 'SOL2';
  const viewMilestones = milestones.map(m => ({ ...m }));
  const api = new Function('data', '$', 'window', `
    ${slice('  const escape =', '  const checkpointSelect =')}
    const today=date('2026-12-11'), checkpointDate='', businessView=false;
    const projects=[{id:'SOL2'}, {id:'SOL3'}, {id:'SOL4'}];
    ${slice("  $('solution').innerHTML =", '  function progressBox(')}
    ${slice('  function metrics(', '  function weights()')}
    ${slice('  const tasksForSelection =', '  const projects =')}
    ${slice('  function progressBox(', '  function renderHeader()')}
    ${slice('  const milestoneTargets =', '  const taskFilters =')}
    ${slice('  function chartHorizon(', '  function overviewBox(')}
    let taskRenders=0;
    const renderBusiness=()=>({}), weighted=()=>({});
    const renderTaskTable=()=>taskRenders++, renderStructureProgress=()=>{};
    ${slice('  function render() {', '  function renderTaskTable(')}
    return {setCategories,render,tasksForSelection,taskRenders:()=>taskRenders};
  `)(data, $, { PORTAL_DATA: { milestones: viewMilestones } });
  assert.equal($('solution').value, '__all__');
  api.setCategories();
  api.render();
  assert.equal($('category').disabled, true);
  assert.equal($('task-section').hidden, true);
  assert.equal(api.taskRenders(), 0);
  assert.equal(api.tasksForSelection().length, 7);
  assert.match($('stats').innerHTML, /All solutions/);
  assert.match($('stats').innerHTML, /Actual est\.<\/span><b>40\.0%/);
  assert.match($('stats').innerHTML, /Planned<\/span><b>66\.7%/);
  assert.match($('stats').innerHTML, /1 excluded/);
  assert.match($('weeks').innerHTML, /Current week[\s\S]*Planned 66\.7%[\s\S]*Actual estimate 40\.0%/);
  assert.match($('chart').innerHTML, /Actual estimate 40\.0%/);
  assert.match($('milestones').innerHTML, /SOL2 · Radiator/);
  assert.match($('milestones').innerHTML, /SOL3 · All levels/);
  assert.match($('milestones').innerHTML, /SOL4 · 2D/);
  assert.match($('chart').innerHTML, /data-date="2027-01-30"/);
  viewMilestones.find(m => m.solution === 'SOL3').scope = '';
  for (const solution of ['SOL3', 'SOL2', '__all__']) {
    $('solution').value = solution;
    api.setCategories();
    api.render();
    if (solution === 'SOL3') {
      assert.match($('chart').innerHTML, /class="milestone-label"[^>]*>M1<\/text>/);
      assert.doesNotMatch($('chart').innerHTML, />M1 · <\/text>/);
    }
    assert.equal($('task-section').hidden, solution === '__all__');
    assert.equal($('category').disabled, solution === '__all__');
    assert.ok(api.tasksForSelection().every(t => solution === '__all__' || t.solution === solution));
  }
  assert.equal(api.taskRenders(), 2);
  data.tasks.find(t => t.solution === 'SOL4').fields['PLAN END'] = null;
  api.render();
  assert.match($('stats').innerHTML, /Actual est\.<\/span><b>—/);
  assert.match($('chart').innerHTML, /Progress unavailable: every solution needs/);
  assert.equal($('weeks').innerHTML, '');
});
test('completed weeks retain their original data across later replans', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const historical = ['SOL2', 'SOL3', 'SOL4'].map(id => task({
    STATUS: 'In Progress', PROGRESS: 0.4, 'PLAN START': '2026-12-14', 'PLAN END': '2027-01-01'
  }, id));
  const data = {
    tasks: historical.map(t => ({ ...t, fields: { ...t.fields, PROGRESS: 0.8, 'PLAN END': '2027-01-08' } })),
    history: { periods: [{ before: '2026-12-28', mode: 'fixed', asOfDate: '2026-12-29', tasks: historical }] }
  };
  const createApi = new Function('data', 'asOf', `
    ${slice('  const escape =', '  const checkpointSelect =')}
    const today=date(asOf), checkpointDate='';
    const projects=['SOL2','SOL3','SOL4'].map(id=>({id,label:id}));
    const returns={SOL2:'100',SOL3:'200',SOL4:'100'};
    ${slice('  function metrics(', '  const points=')}
    ${slice('  function chartHorizon(', '  function overviewBox(')}
    return {date,metrics,weighted,chart,historyTasksFor};
  `);
  const api = createApi(data, '2026-12-29');
  const lastWeek = api.date('2026-12-25');
  const baseline = api.metrics({ id: 'SOL2' }, lastWeek);
  assert.ok(Math.abs(baseline.plan - 2 / 3) < 1e-12);
  assert.ok(Math.abs(baseline.act - 1 / 3) < 1e-12);
  const earlier = api.metrics({ id: 'SOL2' }, api.date('2026-12-18'));
  assert.ok(Math.abs(earlier.plan - 1 / 3) < 1e-12);
  assert.ok(Math.abs(earlier.act - 1 / 6) < 1e-12);
  assert.equal(api.metrics({ id: 'SOL2' }, lastWeek, 'Frame').plan, baseline.plan);
  assert.ok(Number.isNaN(api.metrics({ id: 'SOL2' }, lastWeek, 'New category').plan));
  assert.ok(Math.abs(api.metrics({ id: '__all__' }, lastWeek).plan - baseline.plan) < 1e-12);
  assert.ok(Math.abs(api.weighted(lastWeek).act - baseline.act) < 1e-12);
  assert.equal(api.metrics({ id: 'SOL2' }).act, 0.8);
  const chart = { innerHTML: '', clientWidth: 1000 }, weeks = { innerHTML: '' };
  api.chart(data.tasks, [], chart, weeks, null, null, point => api.metrics({ id: 'SOL2' }, point), null, api.historyTasksFor({ id: 'SOL2' }));
  assert.match(weeks.innerHTML, /Previous week[\s\S]*Planned 66\.7%[\s\S]*Actual estimate 33\.3%/);
  assert.match(chart.innerHTML, /25 Dec 2026: Planned 66\.7%/);
  assert.match(chart.innerHTML, /25 Dec 2026: Actual estimate 33\.3%/);
  const nextWeek = createApi(data, '2027-01-05');
  const week53 = nextWeek.date('2027-01-01');
  const beforeRefresh = nextWeek.metrics({ id: 'SOL2' }, week53);
  data.history.periods.push({ before: '2027-01-04', mode: 'week-end', tasks: data.tasks });
  data.tasks = data.tasks.map(t => ({ ...t, fields: { ...t.fields, PROGRESS: 0.1, 'PLAN END': '2027-02-01' } }));
  assert.deepEqual(nextWeek.metrics({ id: 'SOL2' }, week53), beforeRefresh);
  assert.equal(nextWeek.metrics({ id: 'SOL2' }).act, 0.1);
  assert.ok(nextWeek.metrics({ id: 'SOL2' }).plan >= beforeRefresh.plan);
  assert.equal(nextWeek.metrics({ id: 'SOL2' }, nextWeek.date('2027-02-01')).plan, 1);
  assert.deepEqual(nextWeek.metrics({ id: 'SOL2' }, lastWeek), baseline);
});
test('pre-replan W52 figures remain unchanged for each solution', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const history = JSON.parse(fs.readFileSync(path.join(sourceDirectory, 'retro', 'history.js'), 'utf8')
    .match(/^window\.PORTAL_HISTORY = ([\s\S]*);\s*$/)[1]);
  const data = { tasks: history.periods[0].tasks, history };
  const api = new Function('data', `
    ${slice('  const escape =', '  const checkpointSelect =')}
    const today=date('2026-12-29'), checkpointDate='';
    const projects=['SOL2','SOL3','SOL4'].map(id=>({id}));
    ${slice('  function metrics(', '  function weights()')}
    return {date,metrics};
  `)(data);
  const expected = { SOL2: ['22.4', '17.1'], SOL3: ['59.0', '53.3'], SOL4: ['38.9', '26.6'] };
  for (const [id, values] of Object.entries(expected)) {
    const result = api.metrics({ id }, api.date('2026-12-25'));
    assert.deepEqual([(result.plan * 100).toFixed(1), (result.act * 100).toFixed(1)], values);
  }
});
test('scope-adjusted plans never decrease and preserve actuals', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const read = (file, variable) => JSON.parse(fs.readFileSync(path.join(sourceDirectory, file), 'utf8')
    .match(new RegExp(`^window\\.${variable} = ([\\s\\S]*);\\s*$`))[1]);
  const data = read('portal-data.js', 'PORTAL_DATA');
  data.history = read('retro/history.js', 'PORTAL_HISTORY');
  const api = new Function('data', `
    ${slice('  const escape =', '  const checkpointSelect =')}
    const today=date('2026-12-29'), checkpointDate='';
    const projects=['SOL2','SOL3','SOL4'].map(id=>({id}));
    ${slice('  function metrics(', '  function weights()')}
    return {date,metrics,taskMetrics,isProduction};
  `)(data);
  for (const id of ['SOL2', 'SOL3', 'SOL4', '__all__']) {
    const categories = id === '__all__' ? ['__all__'] :
      ['__all__', ...new Set(data.tasks.filter(t => t.solution === id).map(t => t.category))];
    for (const category of categories) {
      let previous = api.metrics({ id }, api.date('2026-12-25'), category).plan;
      if (!Number.isFinite(previous)) continue;
      for (let point = api.date('2026-12-29'); point <= api.date('2027-04-02');
        point = point.getTime() === api.date('2026-12-29').getTime() ? api.date('2027-01-08') : new Date(point.getFullYear(), point.getMonth(), point.getDate() + 7)) {
        const current = api.metrics({ id }, point, category).plan;
        assert.ok(Number.isFinite(current) && current + 1e-12 >= previous, `${id} ${category}: planned progress fell`);
        previous = current;
      }
      assert.ok(Math.abs(previous - 1) < 1e-12, `${id} ${category}: plan does not reach 100%`);
    }
  }
  const sol4 = api.metrics({ id: 'SOL4' });
  const raw = api.taskMetrics(data.tasks.filter(t => t.solution === 'SOL4' && api.isProduction(t)));
  assert.equal((sol4.plan * 100).toFixed(1), '40.4');
  assert.equal(sol4.act, raw.act);
});
test('a completed baseline with new work is explicitly unavailable', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const old = task({ 'PLAN START': '2026-12-21', 'PLAN END': '2026-12-25', STATUS: 'Done' });
  const upcoming = task({ 'PLAN START': '2027-01-04', 'PLAN END': '2027-01-08', STATUS: 'Not Started' });
  const data = { tasks: [old, upcoming], history: { periods: [{ before: '2026-12-28', mode: 'fixed', asOfDate: '2026-12-29', tasks: [old] }] } };
  const result = new Function('data', `
    ${slice('  const escape =', '  const checkpointSelect =')}
    const today=date('2026-12-29'), checkpointDate='';
    const projects=[{id:'SOL2'}];
    ${slice('  function metrics(', '  function weights()')}
    return metrics({id:'SOL2'});
  `)(data);
  assert.ok(Number.isNaN(result.plan));
  assert.equal(result.act, 0.5);
});
test('print report includes cumulative and individual charts with the same task exclusions', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const makeElement = () => ({
    innerHTML: '', className: '', children: [], queries: new Map(),
    appendChild(child) { this.children.push(child); },
    querySelector(selector) {
      if (!this.queries.has(selector)) this.queries.set(selector, makeElement());
      return this.queries.get(selector);
    }
  });
  const report = makeElement(), calls = [];
  const data = { refreshedAt: '2026-12-11', tasks: [
    task({ STATUS: 'Done', 'PLAN END': '2026-12-10', 'ACTUAL END': '2026-12-10' }),
    ...Array.from({ length: 3 }, () => task({ STATUS: 'Not Started', PROGRESS: 0 }, 'SOL3')),
    task({ PROGRESS: 0.2 }, 'SOL4'),
    task({ TYPE: 'Subtask' }, 'SOL3'),
    task({ 'PLAN END': null }, 'SOL4')
  ] };
  const buildReport = new Function('data', '$', 'document', 'calls', 'window', `
    ${slice('  const escape =', '  const checkpointSelect =')}
    const today=date('2026-12-11'), checkpointDate='', reportingWeek=weekForDate(today), reportingWeekEnding=today;
    const projects=['SOL2','SOL3','SOL4'].map(id=>({id,label:id}));
    ${slice('  function metrics(', '  function weights()')}
    const weights=()=>({ok:false,entries:[]}), weighted=()=>({});
    const money=()=>'', returnNote=()=>'', points=pct;
    ${slice('  const milestoneTargets =', '  const milestonesForSelection =')}
    ${slice('  function chartHorizon(', '  function chart(')}
    const chart=(tasks,milestones,element,weeks,width,range,measure)=>calls.push({tasks,milestones,range,totals:measure?.(today),previous:measure?.(date('2026-12-08'))});
    ${slice('  function overviewBox(', '  const pngDownloads=')}
    buildPrintReport();
    return buildPrintReport;
  `)(data, () => report, { createElement: makeElement }, calls, { PORTAL_DATA: { milestones } });
  const overview = report.children[0].querySelector('.schedule-overview').innerHTML;
  for (const label of ['All solutions', 'SOL2', 'SOL3', 'SOL4']) assert.match(overview, new RegExp(label));
  assert.equal(calls.length, report.children.length - 1);
  assert.ok(calls.length >= 4);
  assert.deepEqual(calls[0].tasks, data.tasks.slice(0, 5));
  assert.ok(Math.abs(calls[0].totals.act - 0.4) < 1e-12);
  assert.ok(Math.abs(calls[0].previous.plan - 0.3) < 1e-12);
  assert.match(report.children[1].innerHTML, /Actual estimate: 40\.0%/);
  assert.match(report.children[1].innerHTML, /Planned: 66\.7%/);
  assert.match(overview, /All solutions[\s\S]*40\.0%[\s\S]*66\.7%/);
  assert.ok(calls[0].milestones.some(m => m.scope.startsWith('SOL2 ·')));
  for (const solution of ['SOL2', 'SOL3', 'SOL4']) {
    const index = report.children.findIndex(p => p.innerHTML.includes(`<h2>${solution} · All categories`));
    assert.ok(index > 0);
    assert.ok(calls[index - 1].tasks.every(t => t.solution === solution && t.fields.TYPE === 'Production' && t.fields['PLAN END']));
  }
  const pngReport = makeElement();
  calls.length = 0;
  buildReport(pngReport, true);
  assert.equal(pngReport.children.length, 3, 'Cumulative, combined, and tables images');
  assert.match(pngReport.children[0].innerHTML, /All solutions · All categories/);
  assert.match(pngReport.children[0].innerHTML, /Actual estimate: 40\.0%/);
  assert.match(pngReport.children[0].innerHTML, /Planned: 66\.7%/);
  assert.ok(Math.abs(calls[0].totals.act - 0.4) < 1e-12);
  const individual = pngReport.children[1].children;
  assert.equal(individual.length, 3);
  for (const [index, solution] of ['SOL2', 'SOL3', 'SOL4'].entries()) {
    assert.match(individual[index].innerHTML, new RegExp(`<h2>${solution} · All categories`));
  }
  assert.match(pngReport.children[2].innerHTML, /Production schedule and business values/);
  assert.equal(calls.length, 4, 'PNG charts use full timelines without pagination');
});
test('table PNG matches portal and PDF progress as of the reporting date', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const slice = (start, end) => html.slice(html.indexOf(start), html.indexOf(end, html.indexOf(start)));
  const data = { tasks: ['SOL2', 'SOL3', 'SOL4'].map(id => task({
    STATUS: 'In Progress', PROGRESS: 0.4, 'PLAN START': '2026-12-21', 'PLAN END': '2026-12-25'
  }, id)) };
  const returns = { SOL2: '100', SOL3: '200', SOL4: '100' };
  const projects = ['SOL2', 'SOL3', 'SOL4'].map(id => ({ id, label: id }));
  const milestoneTargets = [
    { solution: 'SOL2', id: 'M1', date: '2027-01-30' },
    { solution: 'SOL2', id: 'M2', date: '2027-02-28' },
    { solution: 'SOL3', id: 'M1', date: '2026-12-30' }
  ];
  const makeElement = () => ({
    innerHTML: '', children: [], queries: new Map(),
    appendChild(child) { this.children.push(child); },
    querySelector(selector) {
      if (!this.queries.has(selector)) this.queries.set(selector, makeElement());
      return this.queries.get(selector);
    }
  });
  const api = new Function('data', 'returns', 'projects', 'milestoneTargets', 'document', `
    ${slice('  const escape =', '  const checkpointSelect =')}
    const today=date('2026-12-23'), checkpointDate='', reportingWeek=weekForDate(today), reportingWeekEnding=addDays(reportingWeek.start,4);
    ${slice('  function metrics(', '  const points=')}
    ${slice('  const points=', '  function valueBox(')}
    ${slice('  function progressBox(', '  function renderHeader()')}
    const milestoneWithSolution=m=>m;
    ${slice('  function chartHorizon(', '  function chart(')}
    const chart=()=>{};
    ${slice('  function overviewBox(', '  const pngDownloads=')}
    return {buildTablesReport,buildPrintReport,progressBox,metrics};
  `)(data, returns, projects, milestoneTargets, { createElement: makeElement });
  let result = api.buildTablesReport().innerHTML;
  assert.match(result, /2026 · Week 51[\s\S]*2026 · Week 52/);
  assert.match(result, /<td class="actual">0\.0%<\/td><td>0\.0%<\/td><td class="actual">40\.0%<\/td><td>60\.0%<\/td>/);
  assert.match(result, /SOL2<\/strong><span class="business-value">\$100\.00<\/span><\/td><td class="actual">10\.0<\/td><td>15\.0<\/td>/);
  assert.match(result, /SOL3<\/strong><span class="business-value">\$200\.00<\/span><\/td><td class="actual">20\.0<\/td><td>30\.0<\/td>/);
  assert.match(result, /M1: 30 Jan 2027<br>M2: 28 Feb 2027/);
  assert.match(result, /Overall Progress[\s\S]*40\.0<\/td><td>60\.0<\/td>/);
  assert.match(result, /Current actual estimates and targets are as of 23 Dec 2026/);
  const report = makeElement();
  api.buildPrintReport(report);
  const overview = report.children[0].querySelector('.schedule-overview').innerHTML;
  const business = report.children[0].querySelector('.business-overview').innerHTML;
  for (const project of projects) {
    const portal = api.progressBox(project.label, data.tasks.filter(t => t.solution === project.id), api.metrics(project));
    assert.match(portal, /Actual est\.<\/span><b>40\.0%[\s\S]*Planned<\/span><b>60\.0%/);
    assert.match(overview, new RegExp(`${project.label}[\\s\\S]*?40\\.0%[\\s\\S]*?60\\.0%`));
  }
  assert.match(business, /Portfolio[\s\S]*?40\.0%[\s\S]*?60\.0%/);
  assert.match(business, /SOL2 contribution[\s\S]*?10\.0 pp[\s\S]*?15\.0 pp/);
  returns.SOL2 = 'invalid';
  result = api.buildTablesReport().innerHTML;
  assert.match(result, /Business table unavailable\. Enter a finite/);
  assert.match(result, /<td class="actual">—<\/td><td>—<\/td>/);
  returns.SOL2 = '100';
  data.tasks[2].fields['PLAN END'] = null;
  result = api.buildTablesReport().innerHTML;
  assert.match(result, /1 production task\(s\) excluded for invalid schedules/);
  assert.match(result, /Business table unavailable\. Business progress unavailable/);
});
test('one button downloads all slide-sized PNG reports and retains them on encoding failure', async () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const pngDownloads='), end = html.indexOf('  function render()', start);
  assert.match(html, /id="download-reports"[^>]*aria-label="Download all PNG reports"[^>]*hidden/);
  assert.match(html, /\$\('download-reports'\)\.addEventListener\('click',downloadReportPngs\)/);
  assert.doesNotMatch(html, /id="export-report"/);
  const elements = new Map(), revoked = [];
  const $ = id => {
    if (!elements.has(id)) elements.set(id, {
      children: [], textContent: '',
      replaceChildren() { this.children = []; },
      appendChild(child) { this.children.push(child); }
    });
    return elements.get(id);
  };
  let encoded = 0, failAt = 0, measuredHeight = 900;
  const drawings = [], clicked = [];
  class Style { cssText = 'body { color: black; }'; }
  class Media {}
  const document = {
    styleSheets: [{ cssRules: [new Style()] }],
    body: { appendChild() {} },
    createElementNS: () => ({
      style: {}, setAttribute() {}, append() {}, appendChild() {},
      getBoundingClientRect: () => ({ height: measuredHeight })
    }),
    createElement(tag) {
      if (tag === 'a') return { click() { clicked.push({ url: this.href, name: this.download }); } };
      if (tag === 'canvas') return {
        getContext: () => ({ fillRect() {}, drawImage(...args) { drawings.push(args.slice(1)); } }),
        toBlob(resolve, mime) {
          assert.equal(mime, 'image/png');
          assert.equal(this.width, 1920);
          assert.equal(this.height, 1080);
          encoded++;
          resolve(encoded === failAt ? null : {});
        }
      };
      return {
        children: [], dataset: {}, setAttribute() {},
        attachShadow: () => ({ appendChild() {} }), remove() {}
      };
    }
  };
  const api = new Function('$', 'document', 'CSSStyleRule', 'CSSMediaRule', 'XMLSerializer', 'Image', 'URL', `
    const printFilenameTitle='report-W51';
    const buildPrintReport=(report,png)=>{
      if (!png) throw new Error('Expected PNG layout');
      report.children=[1,2,3].map(n=>({cloneNode:()=>({page:n})}));
    };
    ${html.slice(start, end)}
    return {generateReportPngs,downloadReportPngs};
  `)($, document, Style, Media, class { serializeToString() { return '<div />'; } },
    class { set src(value) { assert.match(value, /^data:image\/svg\+xml/); this.onload(); } },
    { createObjectURL: () => `blob:${encoded}`, revokeObjectURL: url => revoked.push(url) });
  await api.generateReportPngs();
  assert.equal($('download-reports').hidden, false);
  api.downloadReportPngs();
  assert.deepEqual(clicked, [
    {url:'blob:1', name:'report-W51-all-solutions.png'},
    {url:'blob:2', name:'report-W51-individual-solutions.png'},
    {url:'blob:3', name:'report-W51-tables.png'}
  ]);
  assert.match($('export-status').textContent, /Allow multiple downloads/);
  assert.deepEqual(drawings[0], [0, 0, 1920, 1080]);
  measuredHeight = 1800;
  await api.generateReportPngs();
  const [left, top, width, height] = drawings[3];
  assert.ok(left > 0 && width < 1920, 'Oversized content is scaled without cropping');
  assert.equal(top, 0);
  assert.equal(height, 1080);
  assert.equal(left * 2 + width, 1920);
  assert.deepEqual(revoked, ['blob:1', 'blob:2', 'blob:3']);
  failAt = encoded + 3;
  await assert.rejects(api.generateReportPngs, /Could not encode PNG for report page 3/);
  assert.deepEqual(revoked.slice(-2), ['blob:7', 'blob:8']);
  clicked.length = 0;
  api.downloadReportPngs();
  assert.deepEqual(clicked.map(item => item.url), ['blob:4', 'blob:5', 'blob:6'], 'Previous successful reports remain available');
});
test('structure progress counts all task rows, escapes cells and shows only latest SOL2', () => {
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
    return renderStructureProgress;
  `);
  const snapshot = { structures: ['Frame <A>', 'Other'], rows: [
    { contribution: true, cells: ['Contribution', null, 0.1, 0.9] },
    { contribution: false, cells: ['First <task>', 'Stage', ' DONE ', null] },
    { contribution: false, cells: ['Second', 'Stage', '', 'In Progress'] }
  ] };
  function run(data, date = '', solution = 'SOL2') {
    const elements = new Map();
    const element = id => {
      if (!elements.has(id)) elements.set(id, { hidden: true, textContent: '', innerHTML: '' });
      return elements.get(id);
    };
    element('solution').value = solution;
    const update = render({ STRUCTURE_PROGRESS: data }, element, date);
    update();
    element.update = update;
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
  for (const solution of ['SOL3', 'SOL4', '__all__']) {
    element('solution').value = solution;
    element.update();
    assert.equal(element('structure-section').hidden, true);
    assert.equal(run(snapshot, '', solution)('structure-section').hidden, true);
  }
  element('solution').value = 'SOL2';
  element.update();
  assert.equal(element('structure-section').hidden, false);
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
test('assignee follows the new schema and preserves historical production assignments', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const assignee =');
  const end = html.indexOf('  const filterKey =', start);
  assert.ok(start >= 0 && end > start);
  const assignee = new Function(`${html.slice(start, end)}; return assignee;`)();
  assert.equal(assignee(task({ 'PROD ASSIGNEE': ' Production ', 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy' })), 'Production');
  assert.equal(assignee(task({ 'PROD ASSIGNEE': null, 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy' })), 'Unassigned');
  assert.equal(assignee(task({ TASK: 'Production', ASSIGNEE: ' Current ', 'PROD ASSIGNEE': 'Old' })), 'Current');
  assert.equal(assignee(task({ TASK: 'Production', ASSIGNEE: null, 'PROD ASSIGNEE': 'Old' })), 'Unassigned');
});
test('all exported task sheets share a schema', () => {
  const source = fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8');
  const read = text => JSON.parse(text.match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  const data = read(source);
  const schema = Object.keys(data.tasks[0].fields).sort();
  assert.ok(schema.includes('STATUS'));
  for (const removed of ['DEV STATUS', 'CHECKER STATUS', 'EFFORTS', 'COMPLEXITY']) {
    assert.ok(!schema.includes(removed), `Removed column exported: ${removed}`);
  }
  for (const item of data.tasks) assert.deepEqual(Object.keys(item.fields).sort(), schema, item.solution);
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
    assert.match(checkpoint.date, /^\d{4}-\d{2}-\d{2}$/);
    assert.equal(new Date(checkpoint.date).toISOString().slice(0, 10), checkpoint.date);
    const data = assignment(path.join(directory, `${checkpoint.date}.js`), 'PORTAL_RETRO_DATA');
    assert.equal(data.asOfDate, checkpoint.date);
    assert.ok(Array.isArray(data.tasks) && data.tasks.length);
    assert.ok(Array.isArray(data.projects) && data.projects.length);
  }
});
test('checkpoint selection loads historical data on demand and reports missing files', async () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('(async () => {');
  const end = html.indexOf('  const reportingWeek=', start);
  assert.ok(start >= 0 && end > start);
  const bootstrap = `${html.slice(start, end)} return { data, today }; })()`;
  async function load(search, missing = false, historyRequired = false, history = null) {
    const elements = new Map(), requested = [];
    const element = id => {
      if (!elements.has(id)) elements.set(id, {
        value: '', hidden: true, textContent: '', children: [], listeners: {},
        appendChild(child) { this.children.push(child); },
        addEventListener(event, callback) { this.listeners[event] = callback; }
      });
      return elements.get(id);
    };
    const latest = { tasks: [task({ DETAILS: 'Latest' })], historyRequired };
    const historical = { asOfDate: '2026-12-11', tasks: [task({ DETAILS: 'Historical' })] };
    const window = { PORTAL_DATA: latest, PORTAL_HISTORY: history, PORTAL_RETRO_INDEX: [{ date: '2026-12-11' }], location: { href: `https://example.test/portal.html${search}`, search } };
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
  const missingBaseline = await load('', false, true);
  assert.equal(missingBaseline.result, undefined);
  assert.match(missingBaseline.element('checkpoint-error').textContent, /historical baseline is missing or invalid/);
  const validBaseline = { periods: [{ before: '2026-12-28', mode: 'fixed', asOfDate: '2026-12-29', tasks: [task()] }] };
  const preserved = await load('', false, true, validBaseline);
  assert.equal(preserved.result.data.history, validBaseline);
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
