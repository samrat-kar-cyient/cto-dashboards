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
    for (const id of ['solution', 'category', 'assignee', 'status']) $(id).value = '';
  }
  function render() {
    try {
      const filters = Object.fromEntries(['solution', 'category', 'assignee', 'status'].map(key => [key, $(key).value]));
      const selected = model.tasks.filter(task => M.matches(task, filters));
      const from = M.date($('from').value), to = M.date($('to').value);
      const result = M.aggregate(selected, from, to, Number($('capacity').value));
      const start = M.date(result.weeks[0]), end = new Date(+M.date(result.weeks.at(-1)) + 6 * M.DAY);
      const visible = selected.filter(task => !task.included || (task.start <= end && task.end >= start));
      let total = 0, overloaded = 0;
      $('load').innerHTML = `<thead><tr><th>Assignee</th>${result.weeks.map(week => `<th>Week of ${week}</th>`).join('')}<th>Range effort</th></tr></thead><tbody>` + result.rows.map(row => {
        total += row.total;
        return `<tr><td>${escape(row.assignee)}</td>` + result.weeks.map(week => {
          const cell = row.cells[week], effort = cell?.effort || 0, utilization = effort / result.capacity * 100;
          if (utilization > 100 && row.assignee !== 'Unassigned') overloaded++;
          const tone = row.assignee === 'Unassigned' ? 'gap' : utilization > 150 ? 'high' : utilization > 100 ? 'over' : '';
          const note = cell ? `${cell.count} tasks; ${[...cell.solutions].join(', ')}` : 'No planned effort';
          return `<td class="${tone}" title="${escape(note)}">${fmt(effort)} days<small>${row.assignee === 'Unassigned' ? 'Allocation gap' : `${Math.round(utilization)}%`}</small></td>`;
        }).join('') + `<td>${fmt(row.total)} days</td></tr>`;
      }).join('') + (result.rows.length ? '' : `<tr><td colspan="${result.weeks.length + 2}">No scheduled effort matches these filters and weeks.</td></tr>`) + '</tbody>';
      $('tasks').innerHTML = visible.map(task => `<tr>${[
        task.solution, task.detail, task.category, task.assignee, task.status, task.complexity || '(blank)',
        task.included ? fmt(task.effort) : 'Excluded', task.start ? M.iso(task.start) : '-', task.end ? M.iso(task.end) : '-', task.issues.join('; ')
      ].map(value => `<td>${escape(value)}</td>`).join('')}</tr>`).join('') || '<tr><td colspan="10">No tasks match these filters and weeks.</td></tr>';
      $('summary').textContent = `${result.rows.filter(row => row.assignee !== 'Unassigned').length} assignees; ${fmt(total)} effort days in range; ${overloaded} over-capacity person-weeks.`;
      $('quality').textContent = `${visible.length} tasks shown; ${selected.filter(task => !task.included).length} excluded from effort; ${selected.filter(task => task.included && task.issues.length).length} otherwise-complexity fallbacks. Excluded tasks stay visible even without valid dates.`;
      $('error').hidden = true;
    } catch (error) {
      $('error').textContent = error.message;
      $('error').hidden = false;
      $('summary').textContent = 'Resource load unavailable until the error is corrected.';
      $('load').replaceChildren();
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
