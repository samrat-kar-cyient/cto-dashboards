(function (root) {
  'use strict';
  const DAY = 86400000;
  const text = value => String(value ?? '').trim();
  function date(value) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(text(value))) return null;
    const result = new Date(`${value}T00:00:00Z`);
    return Number.isFinite(+result) && result.toISOString().slice(0, 10) === value ? result : null;
  }
  const iso = value => value.toISOString().slice(0, 10);
  function monday(value) {
    return new Date(+value - ((value.getUTCDay() + 6) % 7) * DAY);
  }
  function weekdays(start, end, workdays = 5) {
    const count = Math.floor((end - start) / DAY) + 1;
    if (count <= 0) return 0;
    let total = Math.floor(count / 7) * workdays;
    for (let i = 0; i < count % 7; i++) {
      const day = (start.getUTCDay() + i) % 7;
      if (day !== 0 && (workdays === 6 || day !== 6)) total++;
    }
    return total;
  }
  function effort(type, complexity) {
    const prototype = text(type).toLowerCase() === 'prototype';
    const level = text(complexity).toUpperCase();
    return level === 'L' ? (prototype ? 1 : 2) : level === 'M' ? (prototype ? 3 : 5) : (prototype ? 4 : 10);
  }
  function prepare(data) {
    if (!data || !Array.isArray(data.tasks) || !data.tasks.length) throw new Error('The published task snapshot is missing or empty.');
    const projects = new Map();
    for (const project of data.projects || []) {
      if (text(project.id)) projects.set(text(project.id), { id: text(project.id), label: text(project.label) || text(project.id) });
    }
    const tasks = data.tasks.map((task, index) => {
      if (!text(task.solution) || !task.fields || typeof task.fields !== 'object') throw new Error(`Invalid published task at position ${index + 1}.`);
      const fields = task.fields;
      const solution = text(task.solution);
      if (!projects.has(solution)) projects.set(solution, { id: solution, label: solution });
      const type = text(fields.TYPE);
      const start = date(fields['PLAN START']), end = date(fields['PLAN END']);
      const eligible = ['production', 'prototype'].includes(type.toLowerCase());
      const status = text(fields['DEV STATUS']) || 'Unknown';
      const explicitHours = eligible && Object.hasOwn(fields, 'ESTIMATED HOURS');
      const hours = status.toLowerCase() === 'done' ? fields['ESTIMATED HOURS'] : fields['REMAINING HOURS'];
      if (explicitHours && (typeof hours !== 'number' || !Number.isFinite(hours) || hours < 0)) {
        throw new Error(`Invalid explicit hours at task ${index + 1}.`);
      }
      const workdays = explicitHours && solution === 'SOL2' && status.toLowerCase() !== 'done' ? 6 : 5;
      const days = start && end ? weekdays(start, end, workdays) : 0;
      const issues = [];
      if (!eligible) issues.push('Informational / unsupported task type');
      if (!start || !end || end < start || !days) issues.push('Missing or invalid planned working dates');
      const complexity = text(fields.EFFORTS).toUpperCase();
      if (!explicitHours && !['L', 'M', 'H'].includes(complexity)) issues.push('Workbook otherwise-effort branch used');
      return {
        solution, category: text(task.category) || text(fields.CATEGORY || fields.SCOPE || fields.TYPE2) || 'Uncategorized',
        assignee: text(fields['PROD ASSIGNEE']) || 'Unassigned', status,
        pocAssignee: text(fields['POC ASSIGNEE']), ownTool: text(fields.OWN_TOOL), mcp: text(fields.MCP), skills: text(fields.SKILLS),
        detail: text(fields.DETAILS), type, complexity, explicitHours, start, end, days, workdays, issues,
        included: eligible && !!start && !!end && end >= start && days > 0,
        effort: explicitHours ? hours / 10 : effort(type, complexity)
      };
    });
    return { projects: [...projects.values()], tasks };
  }
  function matches(task, filters) {
    return ['solution', 'category', 'assignee', 'status'].every(key => !filters[key] || task[key] === filters[key]);
  }
  function aggregate(tasks, from, to, capacity, filters = {}) {
    if (!from || !to || to < from) throw new Error('Select a valid week range.');
    if (!(capacity > 0 && capacity <= 6)) throw new Error('Weekly capacity must be greater than zero and at most six working days.');
    if ((to - from) / DAY > 7 * 104) throw new Error('Select no more than 105 weeks at a time.');
    const weeks = [];
    for (let week = monday(from); week <= monday(to); week = new Date(+week + 7 * DAY)) weeks.push(iso(week));
    const demands = new Map();
    for (const task of tasks) {
      if (!task.included) continue;
      for (const week of weeks) {
        const start = date(week), end = new Date(+start + (task.workdays - 1) * DAY);
        const overlap = weekdays(new Date(Math.max(+task.start, +start)), new Date(Math.min(+task.end, +end)), task.workdays);
        if (!overlap) continue;
        const owner = /^(unassigned|tbd)$/i.test(task.assignee) ? 'TBD' : task.assignee;
        const key = `${week}\u0000${owner}`;
        if (!demands.has(key)) demands.set(key, { week, owner, items: [], total: 0 });
        const group = demands.get(key), load = task.effort * overlap / task.days;
        group.items.push({ task, load });
        group.total += load;
      }
    }
    const rows = new Map(), allocations = new Map();
    for (const group of demands.values()) {
      const ratio = group.owner === 'TBD' ? 0 : Math.min(1, capacity / group.total);
      for (const { task, load } of group.items) {
        if (!matches(task, filters)) continue;
        for (const [assignee, amount] of [[group.owner, load * ratio], ['TBD', load * (1 - ratio)]]) {
          if (!amount || (filters.resource && filters.resource !== assignee)) continue;
          if (!rows.has(assignee)) rows.set(assignee, { assignee, cells: {}, total: 0 });
          const row = rows.get(assignee);
          if (!row.cells[group.week]) row.cells[group.week] = { effort: 0, count: 0, solutions: new Set() };
          const cell = row.cells[group.week];
          cell.effort += amount;
          cell.count++;
          cell.solutions.add(task.solution);
          row.total += amount;
          if (!allocations.has(task)) allocations.set(task, { named: 0, tbd: 0 });
          allocations.get(task)[assignee === 'TBD' ? 'tbd' : 'named'] += amount;
        }
      }
    }
    return { weeks, rows: [...rows.values()].sort((a, b) => a.assignee === 'TBD' ? 1 : b.assignee === 'TBD' ? -1 : a.assignee.localeCompare(b.assignee)), capacity, allocations };
  }
  const api = { DAY, date, iso, monday, weekdays, effort, prepare, matches, aggregate };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ResourceModel = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
