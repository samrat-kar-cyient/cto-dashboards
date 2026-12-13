(function () {
  'use strict';
  const M = window.ResourceModel;
  const $ = id => document.getElementById(id);
  const escape = value => String(value ?? '').replace(/[&<>"']/g, char => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' })[char]);
  const fmt = value => value.toFixed(2).replace(/\.?0+$/, '');
  let model;
  function options(id, values, labels = new Map()) {
    const previous = $(id).value;
    $(id).innerHTML = '<option value="">All</option>' + [...new Set(values)].sort().map(value => `<option value="${escape(value)}">${escape(labels.get(value) || value)}</option>`).join('');
    if (values.includes(previous)) $(id).value = previous;
  }
  function defaults() {
    const today = new Date();
    const week = M.monday(new Date(Date.UTC(today.getFullYear(), today.getMonth(), today.getDate())));
    $('from').value = M.iso(week);
    $('to').value = M.iso(new Date(+week + 7 * 7 * M.DAY));
    $('capacity').value = '5';
    for (const id of ['solution', 'category', 'assignee', 'status', 'resource']) $(id).value = '';
  }
  function render() {
    try {
      const filters = Object.fromEntries(['solution', 'category', 'assignee', 'status', 'resource'].map(key => [key, $(key).value]));
      const selected = model.tasks.filter(task => M.matches(task, filters));
      const from = M.date($('from').value), to = M.date($('to').value);
      const result = M.aggregate(model.tasks, from, to, Number($('capacity').value), filters);
      const start = M.date(result.weeks[0]), end = new Date(+M.date(result.weeks.at(-1)) + 6 * M.DAY);
      const visible = selected.filter(task => filters.resource ? result.allocations.has(task) : !task.included || (task.start <= end && task.end >= start));
      const namedRows = result.rows.filter(row => row.assignee !== 'TBD');
      const tbdRow = result.rows.find(row => row.assignee === 'TBD');
      const tbdTotal = tbdRow?.total || 0;
      $('load').innerHTML = `<thead><tr><th>Resource</th>${result.weeks.map(week => `<th>Week of ${week}</th>`).join('')}<th>Range effort</th></tr></thead><tbody>` + result.rows.map(row => {
        return `<tr><td>${escape(row.assignee)}</td>` + result.weeks.map(week => {
          const cell = row.cells[week], effort = cell?.effort || 0, utilization = effort / result.capacity * 100;
          const tone = row.assignee === 'TBD' ? 'gap' : '';
          const note = cell ? `${cell.count} tasks; ${[...cell.solutions].join(', ')}` : 'No planned effort';
          return `<td class="${tone}" title="${escape(note)}">${fmt(effort)} days<small>${row.assignee === 'TBD' ? `${fmt(utilization)}% of one person` : `${fmt(utilization)}%`}</small></td>`;
        }).join('') + `<td>${fmt(row.total)} days</td></tr>`;
      }).join('') + (result.rows.length ? '' : `<tr><td colspan="${result.weeks.length + 2}">No scheduled effort matches these filters and weeks.</td></tr>`) + '</tbody>';
      const chart = result.weeks.map(week => {
        const named = namedRows.reduce((sum, row) => sum + (row.cells[week]?.effort || 0), 0);
        const tbd = tbdRow?.cells[week]?.effort || 0;
        const nominal = namedRows.length * result.capacity;
        return { week, named, tbd, nominal };
      });
      const scale = Math.max(1, ...chart.map(item => Math.max(item.nominal, item.named + item.tbd)));
      $('chart').innerHTML = chart.map(item => `<div class="chart-row"><strong>${item.week}</strong><div class="bar" aria-hidden="true"><span class="named" style="width:${item.named / scale * 100}%"></span><span class="tbd" style="width:${item.tbd / scale * 100}%"></span><span class="capacity-marker" style="left:${item.nominal / scale * 100}%"></span></div><span>Named ${fmt(item.named)} / capacity ${fmt(item.nominal)} days; TBD ${fmt(item.tbd)} days (${fmt(item.tbd / result.capacity * 100)}% of one person)</span></div>`).join('');
      $('tasks').innerHTML = visible.map(task => {
        const allocation = result.allocations.get(task) || { named: 0, tbd: 0 };
        const explanation = task.included ? `${task.assignee}: ${fmt(allocation.named)} days; TBD: ${fmt(allocation.tbd)} days in range` : 'Excluded from allocation';
        return `<tr>${[
        task.solution, task.detail, task.category, task.assignee, task.pocAssignee, task.ownTool, task.mcp, task.skills, task.status, task.explicitHours ? 'Hours' : task.complexity || '(blank)',
        task.included ? fmt(task.effort) : 'Excluded', task.start ? M.iso(task.start) : '-', task.end ? M.iso(task.end) : '-', explanation, task.issues.join('; ')
      ].map(value => `<td>${escape(value)}</td>`).join('')}</tr>`;
      }).join('') || '<tr><td colspan="15">No tasks match these filters and weeks.</td></tr>';
      const peak = Math.max(0, ...chart.map(item => item.tbd / result.capacity));
      $('summary').textContent = `${namedRows.length} named resources; ${fmt(namedRows.reduce((sum, row) => sum + row.total, 0))} named effort days; ${fmt(tbdTotal)} TBD days in range. Peak TBD need: ${fmt(peak)} person-equivalents (${Math.ceil(peak - 1e-10)} whole people) in a week.`;
      $('quality').textContent = `${visible.length} tasks shown; ${selected.filter(task => !task.included).length} excluded from effort; ${selected.filter(task => task.included && task.issues.length).length} otherwise-effort fallbacks. Excluded tasks stay visible even without valid dates.`;
      $('error').hidden = true;
    } catch (error) {
      $('error').textContent = error.message;
      $('error').hidden = false;
      $('summary').textContent = 'Resource load unavailable until the error is corrected.';
      $('load').replaceChildren();
      $('chart').replaceChildren();
      $('tasks').replaceChildren();
      $('quality').textContent = '';
    }
  }
  try {
    if (!M) throw new Error('Resource calculation script failed to load.');
    model = M.prepare(window.PORTAL_DATA);
    options('solution', model.projects.map(project => project.id), new Map(model.projects.map(project => [project.id, project.label])));
    options('category', model.tasks.map(task => task.category));
    options('assignee', model.tasks.map(task => task.assignee));
    options('resource', [...model.tasks.map(task => task.assignee).filter(name => !/^(unassigned|tbd)$/i.test(name)), 'TBD']);
    options('status', model.tasks.map(task => task.status));
    $('snapshot').textContent = `Published snapshot: ${window.PORTAL_DATA.refreshedAt || 'timestamp not supplied'}`;
    defaults();
    $('filters').addEventListener('submit', event => event.preventDefault());
    $('filters').addEventListener('input', render);
    $('filters').addEventListener('change', render);
    $('filters').addEventListener('reset', event => { event.preventDefault(); defaults(); render(); });
    render();
  } catch (error) {
    $('error').textContent = error.message;
    $('error').hidden = false;
    $('summary').textContent = 'Unable to load the published resource snapshot. Reload after a successful deployment.';
  }
})();
