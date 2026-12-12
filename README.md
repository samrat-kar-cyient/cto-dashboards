# CTO dashboards

This repository and its GitHub Pages site are public. The published snapshot is
initially empty. Select a local JSON or `portal-data.js` snapshot in the page to
view it in the browser without uploading it. Use a trusted browser and device.
Printed or saved reports include the selected data.

## Updating the site

Changes to `index.html`, `portal-data.json`, or the deployment workflow on
`main` trigger GitHub Actions to deploy only the HTML and JSON files. The
workflow can also be run manually from the Actions tab.

Only publish data explicitly approved for every site visitor. Never commit a
workbook, credentials, private paths, or confidential workbook-derived fields.
Review every snapshot field, including task details, assignees, project names,
dates, and metadata, before replacing the empty snapshot.

The JSON has a nonempty `tasks` array; each task needs a `solution` string and
`fields` object. An optional `projects` array supplies objects with string `id`
and `label` and optional `categoryLabel`; otherwise project IDs are discovered
from tasks. Optional `milestones` is an array of objects with `solution`, `id`,
`date` (YYYY-MM-DD), `scope`, and `categories` (an array of lowercase category
names or `null`). To convert a local JavaScript snapshot into JSON, remove its
`window.PORTAL_DATA = ` prefix and trailing semicolon.
