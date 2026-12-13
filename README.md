# CTO dashboards

This repository and its GitHub Pages site are public. The published portal and
generated snapshot have been approved for public release. Printed or saved
reports include the published data.

## Updating the site

`index.html` redirects to `weekly-status/progress-portal.html` using a relative
URL, preserving the GitHub Pages repository base path. The portal loads the
checked-in `weekly-status/portal-data.js` snapshot from its own folder.

Changes to that snapshot, the portal/index pages, JavaScript, CSS, images, or the
deployment workflow on `main` trigger GitHub Actions. The workflow publishes the
checked-in public assets and refreshes the resource snapshot from approved JSON,
without reading Excel or using private paths or secrets. It can also be run
manually from the Actions tab.

Save and close the local workbook, run the local `weekly-status/Refresh portal.cmd`,
and review the generated snapshot. Commit only the approved
`weekly-status/portal-data.js` (plus any intended portal changes), then push
`main`. Confirm the **Deploy dashboard**
run succeeds before checking the public page. Local changes alone do not update
the site. Workbook inputs and refresh tools must stay local and are ignored by
Git. Never use `git add -f` to override those exclusions.

The deployment uses an explicit public-asset allowlist: the root index and JSON,
plus tracked HTML, CSS, JavaScript, PNG, JPG, SVG, and ICO files under
`weekly-status`. When introducing a new asset type, add it to the staging step
and push paths. It deploys the repository snapshot, not local uncommitted files.

Only publish data explicitly approved for every site visitor. Never commit a
workbook, credentials, private paths, or confidential workbook-derived fields.
Review every snapshot field, including task details, assignees, project names,
dates, and metadata, before committing an updated snapshot.

## Resource engagement

The separate `weekly-status/resource-engagement.html` page does not change progress
calculations or the all-project PDF report. It discovers projects from the snapshot
and provides project, category, original assignee, allocated resource, status and
week-range filters. Informational subtasks and invalid schedules are excluded.

The master sheet's planned-end formula is:

```text
WORKDAY(PLAN START, IF(TYPE="Prototype",
  IF(COMPLEXITY="L",1,IF(COMPLEXITY="M",3,4)),
  IF(COMPLEXITY="L",2,IF(COMPLEXITY="M",5,10)))-1)
```

For snapshots without explicit hours, resource effort uses that exact working-day argument: Prototype L/M/otherwise
is 1/3/4 days; Production L/M/otherwise is 2/5/10 days. The otherwise branch
includes blank complexity and is flagged rather than silently replaced.
Only Production and Prototype tasks contribute effort; subtasks are informational.
Effort is spread proportionally over the inclusive Monday-Friday planned dates.
Duration does not replace complexity effort. Completed tasks retain planned load,
not remaining or actual effort. No holiday calendar is supplied by the formula.
The configurable default five-day weekly capacity is a nominal assumption, not
workbook availability; filtered percentages represent only the selected workload.
If task fields include `ESTIMATED HOURS` and `REMAINING HOURS`, unfinished tasks
use remaining hours, completed tasks use estimated hours, and ten hours equals one
effort day. Unfinished SOL2 tasks use Monday-Saturday; other tasks use Monday-Friday.
The dashboard spreads this workload across its date range and does not reproduce
the workbook's daily allocation. Capacity defaults to five days; choose six for a
SOL2-only six-day comparison. The capacity setting applies to all resources shown.
For each named assignee and week, task demand shares capacity proportionally:
named effort = weekly task effort x min(1, weekly capacity / total weekly demand
for that assignee). The remainder, and all unassigned effort, is TBD. Allocation is
calculated across all tasks before filters. Dates and statuses are unchanged. Work
is not shifted between weeks or assigned to other people without an approved skills
or assignment mapping, so TBD can coexist with unused capacity elsewhere. Weekly TBD
days divided by capacity gives person-equivalents; the peak rounded up estimates whole
people needed in that week, without accounting for skills or availability.

After reviewing the approved `portal-data.js`, run
`node scripts/refresh-resource-snapshot.cjs` for local previews and
`node --test tests/resource-engagement.test.cjs` for calculation tests.
The refresh uses JSON parsing, not code evaluation, and copies only the already
approved task fields needed for this page. It omits workbook metadata, notes,
sheet names and row numbers. It does not open Excel, modify the workbook or
publish new fields from it. New fields still require explicit public approval.

The deploy Action runs the same tests and regenerates `resource-data.js` from the
committed `portal-data.js` before staging assets. Pushing a reviewed weekly
snapshot therefore updates both pages in the same deployment; generated local
resource snapshots do not override the committed source in Actions.

The JSON has a nonempty `tasks` array; each task needs a `solution` string and
`fields` object. An optional `projects` array supplies objects with string `id`
and `label` and optional `categoryLabel`; otherwise project IDs are discovered
from tasks. Optional `milestones` is an array of objects with `solution`, `id`,
`date` (YYYY-MM-DD), `scope`, and `categories` (an array of lowercase category
names or `null`). To convert a local JavaScript snapshot into JSON, remove its
`window.PORTAL_DATA = ` prefix and trailing semicolon.
