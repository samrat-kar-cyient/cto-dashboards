'use strict';
const fs = require('node:fs');
const path = require('node:path');
const model = require('../weekly-status/resource-model.js');

const fieldNames = ['TYPE', 'DETAILS', 'ASSIGNEE', 'DEV STATUS', 'COMPLEXITY', 'ESTIMATED HOURS', 'REMAINING HOURS', 'PLAN START', 'PLAN END', 'CATEGORY', 'SCOPE', 'TYPE2'];
function snapshot(source) {
  const match = source.match(/^\s*window\.PORTAL_DATA\s*=\s*([\s\S]*?)\s*;\s*$/);
  if (!match) throw new Error('Expected the approved window.PORTAL_DATA JSON assignment.');
  const data = JSON.parse(match[1]);
  model.prepare(data);
  return {
    refreshedAt: typeof data.refreshedAt === 'string' ? data.refreshedAt : null,
    projects: (data.projects || []).map(project => ({
      id: project.id, label: project.label, categoryLabel: project.categoryLabel
    })),
    tasks: data.tasks.map(task => ({
      solution: task.solution,
      category: typeof task.category === 'string' ? task.category : '',
      fields: Object.fromEntries(fieldNames.filter(key => Object.hasOwn(task.fields, key)).map(key => {
        const value = task.fields[key];
        if (value !== null && !['string', 'number', 'boolean'].includes(typeof value)) throw new Error(`Invalid public field ${key}.`);
        return [key, value];
      }))
    }))
  };
}
if (require.main === module) {
  const input = process.argv[2] || path.join(__dirname, '..', 'weekly-status', 'portal-data.js');
  const output = process.argv[3] || path.join(__dirname, '..', 'weekly-status', 'resource-data.js');
  const data = snapshot(fs.readFileSync(input, 'utf8'));
  fs.writeFileSync(output, `window.PORTAL_DATA = ${JSON.stringify(data)};\n`);
  console.log(`Refreshed public resource snapshot: ${data.tasks.length} tasks.`);
}
module.exports = snapshot;
