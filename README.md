# CTO dashboards

This repository and its GitHub Pages site are public. The published portal and
generated snapshot have been approved for public release. Printed or saved
reports include the published data.

## Updating the site

The site source is `weekly-poc-status/src`. GitHub Pages publishes the contents
of that folder at the site root. Its `index.html` redirects to
`./progress-portal.html`, preserving the GitHub Pages repository base path.
The portal loads `portal-data.js` from the same folder.
The deployment also generates redirect pages at the former
`weekly-status/progress-portal.html` and `weekly-status/resource-engagement.html`
URLs so existing bookmarks continue to work. These are compatibility redirects,
not duplicate dashboards; the current pages remain at the site root.

Changes to that snapshot, the portal/index pages, JavaScript, CSS, images, or the
deployment workflow on `main` trigger GitHub Actions. The workflow publishes the
checked-in public assets and refreshes the resource snapshot from approved JSON,
without reading Excel or using private paths or secrets. It can also be run
manually from the Actions tab.

On Windows with Microsoft Excel and Node.js installed, save and close
`weekly-poc-status/master-project-plan.xlsx` and
`weekly-poc-status/structure-progress.xlsx`, then run
`weekly-poc-status/src/Refresh portal.cmd` from any working directory.
The refresh reschedules overdue tasks in the master workbook, saves any changes,
and generates `portal-data.js`, `resource-data.js` and `structure-data.js` in
`weekly-poc-status/src`. The structure workbook is opened read-only. It also
generates checkpoint snapshots and an index under `weekly-poc-status/src/retro`.
The snapshots are generated and validated before replacing existing files. The HTML
pages load these snapshots; they do not need to be rewritten after each refresh.
Open `weekly-poc-status/src/index.html` for a local preview.
Review all generated snapshots. Commit only the approved
`weekly-poc-status/src/portal-data.js`, `weekly-poc-status/src/resource-data.js`,
`weekly-poc-status/src/structure-data.js`
and `weekly-poc-status/src/retro/*.js`
(plus any intended portal changes), then push
`main`. Confirm the **Deploy dashboard**
run succeeds before checking the public page. Local changes alone do not update
the site. Workbook inputs must stay local and are ignored by Git.
Never use `git add -f` to override those exclusions. Refresh tools are versioned
but run locally only; GitHub Actions never opens the workbook.

For each task with a planned end on or before the current ISO week's Monday,
refresh moves the planned end to that week's Friday unless the development
status is `DONE` (case-insensitive). This includes subtasks and blank statuses;
blank dates are left alone and unrecognized dates produce a warning. A formula
in a rescheduled planned-end cell is replaced with a fixed date. On weekends,
the target remains the Friday that just passed. Other formulas are recalculated.
Refresh edits a working copy and creates a verified, Git-ignored backup in
`weekly-poc-status/backups` when replacing the master workbook. Close the master
workbook before running refresh. Historical checkpoint workbooks are never rescheduled.

The deployment uses an explicit public-asset allowlist: tracked HTML, CSS,
JavaScript, PNG, JPG, SVG, and ICO files under `weekly-poc-status/src`, with the
resource snapshot regenerated from the approved portal snapshot. Workbooks,
refresh scripts (`.cmd`, `.ps1`, `.cjs`) and tests are not deployed.
When introducing a new asset type, add it to the staging step
and push paths. It deploys the repository snapshot, not local uncommitted files.

Only publish data explicitly approved for every site visitor. Never commit a
workbook, credentials, private paths, or confidential workbook-derived fields.
Review every snapshot field, including task details, assignees, project names,
dates, and metadata, before committing an updated snapshot.

## Past reporting weeks

Save a copy of the workbook in `weekly-poc-status/checkpoints` named
`master-project-plan-YYYY-MM-DD.xlsx`, using the actual checkpoint date (for
example, `master-project-plan-2026-12-11.xlsx` for 2026-W50). Save and close
each workbook before refreshing. Names without a valid explicit date fail the
refresh rather than guessing a year. The reporting-week selector loads a
checkpoint only when selected; Latest data returns to the current workbook.

Checkpoint workbooks are opened read-only in manual calculation mode. Their
saved formula values are used rather than recalculating volatile formulas such
as `TODAY()`. Save each checkpoint with up-to-date calculated values at the
time it represents; the filename cannot reconstruct an earlier workbook state.
The checkpoint date controls the portal's reporting week, progress calculations,
charts, default task week and PDF report. Actual history remains an estimate
from the values in that snapshot, not independently recorded history.
Resource engagement continues to show the latest snapshot only.
Structure progress is hidden in historical views because historical structure
workbooks are not available.

Existing generated checkpoint snapshots remain available if their source
workbooks are later removed. To permanently remove a checkpoint, remove its
generated date-named JavaScript file too and rerun the refresh. Historical data
is public once committed and deployed: review every checkpoint snapshot, not
just the latest one. GitHub Actions deploys the reviewed JavaScript files;
workbooks are never deployed.

## Structure progress

The latest portal view includes the Excel table from
`structure-progress.xlsx`, independently of the task filters. The workbook
must contain one table whose first two columns are `Tasks` and `Stage`, followed
by the structure columns. The `Contribution` row is displayed but excluded
from completion. Each box counts `DONE` statuses divided by all task rows,
including rows with blank statuses. This differs from the workbook's current
formula, which covers only part of the table. The structure section is not
included in the existing PDF report.

## Resource engagement

The SOL2, SOL3 and SOL4 task tables share the same 24 columns and column order.
The common schema includes `own_tool`, `MCP`, `skills`, `Prod Assignee`,
`POC Assignee` and `Efforts`; existing `Region`, `INPUTS RECEIVED` and
`OUTPUTS PRODUCED` columns are retained on all three sheets. The workbook
contains only these task sheets; the portal does not use the former helper and
pending-point sheets. Refresh requires the six new task columns and exports
their uppercase field names.

`Planned Elapsed Days` is calculated by the workbook as `PLAN END - PLAN START`
in calendar days, including weekends. Same-day plans yield zero; missing or
non-numeric dates yield blank, and reversed dates yield a negative value.
The progress portal shows this column; it is elapsed time, not resource effort,
and does not change resource allocation calculations.

Both dashboards use **only `Prod Assignee`** for production assignee filters and
resource allocation. Blank production assignments remain Unassigned/TBD, even if
a POC assignee exists. The detailed task table also has a separate `POC Assignee`
filter; it does not change resource allocation. Existing SOL3/SOL4 `ASSIGNEE`
values were moved to `Prod Assignee`. Their `COMPLEXITY` columns were renamed to
`Efforts`, retaining their L/M/H values and the original working-day formula.
The new fields are shown in the task tables and included in generated snapshots;
review them before public deployment.

In the progress portal's detailed task table, subtasks belong to the preceding
non-subtask on the same workbook sheet and appear inside its More details
section. A matching subtask brings its parent into view; when the parent matches,
all its subtasks in the selected project and category are available in its
details. Tasks are grouped by the parent's planned completion week.

The separate `resource-engagement.html` page (also published at the site root) does not change progress
calculations or the all-project PDF report. It discovers projects from the snapshot
and provides project, category, production assignee, allocated resource, status and
week-range filters. Informational subtasks and invalid schedules are excluded.

The master sheet's planned-end formula is:

```text
WORKDAY(PLAN START, IF(TYPE="Prototype",
  IF(Efforts="L",1,IF(Efforts="M",3,4)),
  IF(Efforts="L",2,IF(Efforts="M",5,10)))-1)
```

For snapshots without explicit hours, resource effort uses that exact working-day argument: Prototype L/M/otherwise
is 1/3/4 days; Production L/M/otherwise is 2/5/10 days. The otherwise branch
includes blank effort bands and is flagged rather than silently replaced.
Only Production and Prototype tasks contribute effort; subtasks are informational.
Effort is spread proportionally over the inclusive Monday-Friday planned dates.
Duration does not replace effort-band estimates. Completed tasks retain planned load,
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
`node weekly-poc-status/src/refresh-resource-snapshot.cjs` from the repository root for local previews and
`node --test tests/resource-engagement.test.cjs` for calculation tests.
The refresh uses JSON parsing, not code evaluation, and copies only the already
approved task fields needed for this page. It omits workbook metadata, notes,
sheet names and row numbers. It does not open Excel, modify the workbook or
publish new fields from it. New fields still require explicit public approval.

The deploy Action runs the same tests and regenerates `resource-data.js` from the
committed `portal-data.js` before staging assets. Pushing a reviewed weekly
snapshot therefore updates both pages in the same deployment; generated local
resource snapshots do not override the committed source in Actions.

The JSON payload in `portal-data.js` has a nonempty `tasks` array; each task needs a `solution` string and
`fields` object. An optional `projects` array supplies objects with string `id`
and `label` and optional `categoryLabel`; otherwise project IDs are discovered
from tasks. Optional `milestones` is an array of objects with `solution`, `id`,
`date` (YYYY-MM-DD), `scope`, and `categories` (an array of lowercase category
names or `null`). To convert a local JavaScript snapshot into JSON, remove its
`window.PORTAL_DATA = ` prefix and trailing semicolon.

This is a generic dashboard server where all CTO org dashboards can be hosted.
