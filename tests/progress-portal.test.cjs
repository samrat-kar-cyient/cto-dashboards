'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { execFileSync } = require('node:child_process');
const sourceDirectory = path.join(__dirname, '..', 'weekly-poc-status', 'src');
const task = (fields = {}, solution = 'SOL2') => ({
  solution, category: 'Frame',
  fields: { TYPE: 'Production', DETAILS: 'Test task', 'PROD ASSIGNEE': 'A', EFFORTS: 'M', 'DEV STATUS': 'In Progress', 'PLAN START': '2026-12-07', 'PLAN END': '2026-12-18', ...fields }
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
test('SOL2 planned curves rise to their phased structure deadlines, not January 1', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const date = value =>');
  const end = html.indexOf('  const friday =', start);
  const { date, schedule, planned } = new Function(`${html.slice(start, end)}; return { date, schedule, planned };`)();
  const read = (file, variable) => JSON.parse(fs.readFileSync(path.join(sourceDirectory, file), 'utf8')
    .match(new RegExp(`^window\\.${variable} = ([\\s\\S]*);\\s*$`))[1]);
  const data = read('portal-data.js', 'PORTAL_DATA');
  const structures = read('structure-data.js', 'STRUCTURE_PROGRESS').structures;
  const tasks = data.tasks.filter(t => t.solution === 'SOL2' && t.fields.TYPE.trim().toLowerCase() === 'production');
  assert.ok(tasks.every(t => schedule(t)), 'Every SOL2 production task needs valid planned dates');
  const mean = (selection, asOf) => selection.reduce((sum, t) => sum + planned(t, date(asOf)), 0) / selection.length;
  for (const structure of [...structures, 'E2E & Packaging']) {
    const key = structure.trim().toLowerCase();
    const selected = tasks.filter(t => t.category.trim().toLowerCase() === key);
    assert.ok(selected.length, `Missing master-plan tasks for ${structure}`);
    const deadline = key === 'radiator' ? '2027-01-30' : ['stack', 'egm'].includes(key) ? '2027-02-28' : '2027-03-31';
    const before = key === 'radiator' ? '2027-01-01' : ['stack', 'egm'].includes(key) ? '2027-01-31' : '2027-02-28';
    assert.equal(mean(selected, deadline), 1, `${structure} must finish by ${deadline}`);
    assert.ok(mean(selected, before) < 1, `${structure} must not finish prematurely`);
    assert.equal(selected.map(t => t.fields['PLAN END']).sort().at(-1), deadline);
    const points = [];
    for (let day = date(before); day <= date(deadline); day.setDate(day.getDate() + 1)) {
      points.push(selected.reduce((sum, t) => sum + planned(t, day), 0) / selected.length);
    }
    assert.ok(points.some(value => value > 0 && value < 1), `${structure} should ramp, not jump to completion`);
    assert.ok(points.every((value, index) => !index || value >= points[index - 1]), `${structure} plan must be monotonic`);
  }
  assert.ok(mean(tasks, '2027-01-01') < 1);
  assert.ok(mean(tasks, '2027-02-28') < 1);
  assert.equal(mean(tasks, '2027-03-31'), 1);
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
test('progress assignees have no POC or legacy fallback', () => {
  const html = fs.readFileSync(path.join(sourceDirectory, 'progress-portal.html'), 'utf8');
  const start = html.indexOf('  const assignee =');
  const end = html.indexOf('  const filterKey =', start);
  assert.ok(start >= 0 && end > start);
  const assignee = new Function(`${html.slice(start, end)}; return assignee;`)();
  assert.equal(assignee(task({ 'PROD ASSIGNEE': ' Production ', 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy' })), 'Production');
  assert.equal(assignee(task({ 'PROD ASSIGNEE': null, 'POC ASSIGNEE': 'POC', ASSIGNEE: 'Legacy' })), 'Unassigned');
});
test('all exported task sheets share a schema', () => {
  const source = fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8');
  const read = text => JSON.parse(text.match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  const data = read(source);
  const schema = Object.keys(data.tasks[0].fields).sort();
  for (const item of data.tasks) assert.deepEqual(Object.keys(item.fields).sort(), schema, item.solution);
});
test('published elapsed days match the planned date difference on every valid task', () => {
  const source = fs.readFileSync(path.join(sourceDirectory, 'portal-data.js'), 'utf8');
  const data = JSON.parse(source.match(/^window\.PORTAL_DATA = ([\s\S]*);\s*$/)[1]);
  let checked = 0;
  for (const { fields } of data.tasks) {
    const start = fields['PLAN START'] && new Date(fields['PLAN START']), end = fields['PLAN END'] && new Date(fields['PLAN END']);
    if (!start || !end) continue;
    assert.equal(fields['PLANNED ELAPSED DAYS'], (end - start) / 86400000);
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
