# CTO dashboards

This repository and its GitHub Pages site are public. The published portal and
generated snapshot have been approved for public release. Printed or saved
reports include the published data.

## Updating the site

The site source is `weekly-poc-status/src`. GitHub Pages publishes the contents
of that folder at the site root. Its `index.html` redirects to
`./progress-portal.html`, preserving the GitHub Pages repository base path.
The portal loads `portal-data.js` from the same folder.
The deployment also generates a redirect page at the former
`weekly-status/progress-portal.html` URL so existing bookmarks continue to work.
The current page remains at the site root.

Changes to that snapshot, the portal/index pages, JavaScript, CSS, images, or the
deployment workflow on `main` trigger GitHub Actions. The workflow publishes the
checked-in public assets,
without reading Excel or using private paths or secrets. It can also be run
manually from the Actions tab.

On Windows with Microsoft Excel installed, save and close
`weekly-poc-status/master-project-plan.xlsx` and
`weekly-poc-status/structure-progress.xlsx`, then run
`weekly-poc-status/src/Refresh portal.cmd` from any working directory.
The refresh reschedules overdue tasks in the master workbook, saves any changes,
and generates `portal-data.js` and `structure-data.js` in
`weekly-poc-status/src`. The structure workbook is opened read-only. It also
generates checkpoint snapshots under `weekly-poc-status/src/retro` only for new
dated spreadsheets in `weekly-poc-status/checkpoints`. Existing checkpoint
spreadsheets are not reopened; the index is updated only when its dates change.
Timestamped console messages show each refresh stage, elapsed time, an overall
percentage bar and worksheet row counts. Percentages describe completed stages
and rows, not an estimated remaining duration. The refresh reads content-bounded
worksheet values in bulk, ignoring formatting-only rows even when Excel's used
range extends to the bottom of a sheet. Tasks outside an Excel table are still
included when they have a Details value. Macro execution and workbook events
are disabled during refresh; worksheet formulas are retained and recalculated.
The snapshots are generated and validated before replacing existing files. The HTML
pages load these snapshots; they do not need to be rewritten after each refresh.
Open `weekly-poc-status/src/index.html` for a local preview.
Review all generated snapshots. Commit only the approved
`weekly-poc-status/src/portal-data.js`,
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
JavaScript, PNG, JPG, SVG, and ICO files under `weekly-poc-status/src`. Workbooks,
refresh scripts (`.cmd`, `.ps1`) and tests are not deployed.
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

Each date is imported once, when its generated `retro/YYYY-MM-DD.js` snapshot
does not yet exist. Leaving an already imported spreadsheet in `checkpoints`
does not trigger another import, even if its contents change. With no new
spreadsheet, refresh only updates current data and leaves historical snapshots
and an unchanged checkpoint index untouched. To deliberately reimport a date,
remove its generated snapshot and rerun refresh with that date's spreadsheet
still in `checkpoints`.

Checkpoint workbooks are opened read-only in manual calculation mode. Their
saved formula values are used rather than recalculating volatile formulas such
as `TODAY()`. Save each checkpoint with up-to-date calculated values at the
time it represents; the filename cannot reconstruct an earlier workbook state.
The checkpoint date controls the portal's reporting week, progress calculations,
charts, default task week and PDF report. Actual history remains an estimate
from the values in that snapshot, not independently recorded history.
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

## Task fields

### SOL2 phased plan

The SOL2 master plan uses staggered planned dates targeting Radiator completion
by 30 January 2027, Stack and EGM by 28 February 2027, and all remaining
structures and E2E/packaging by 31 March 2027. Completed tasks and actuals are
preserved. Not-started work has phased start/end dates; unfinished subtasks
follow their parent task's planned end.

Each structure that previously had no master-plan tasks has three high-level
planning placeholders: gather parameters, develop computations, and validation
and integration. These March tasks start at zero progress with no assignee;
their detailed scope, effort and ownership still need confirmation. The
separate structure-progress workbook's actual statuses are not changed.
SOL2's approved dates are fixed rather than regenerated from effort bands.

### Common columns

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
The progress portal shows this elapsed-time column.

The progress portal uses **only `Prod Assignee`** for production assignee filters.
Blank production assignments remain Unassigned, even if a POC assignee exists.
The detailed task table also has a separate `POC Assignee` filter.
Existing SOL3/SOL4 `ASSIGNEE`
values were moved to `Prod Assignee`. Their `COMPLEXITY` columns were renamed to
`Efforts`, retaining their L/M/H values and the original working-day formula.
The new fields are shown in the task tables and included in generated snapshots;
review them before public deployment.

In the progress portal's detailed task table, subtasks belong to the preceding
non-subtask on the same workbook sheet and appear inside its More details
section. A matching subtask brings its parent into view; when the parent matches,
all its subtasks in the selected project and category are available in its
details. Tasks are grouped by the parent's planned completion week.

The master sheet's planned-end formula is:

```text
WORKDAY(PLAN START, IF(TYPE="Prototype",
  IF(Efforts="L",1,IF(Efforts="M",3,4)),
  IF(Efforts="L",2,IF(Efforts="M",5,10)))-1)
```

Run `node --test tests/progress-portal.test.cjs` to validate the progress portal.
On Windows this also runs the Excel refresh regression test, including new-only
checkpoint imports. GitHub Actions runs the portable portal tests before deployment.
Node.js is needed for tests, not for the local Excel refresh.

The JSON payload in `portal-data.js` has a nonempty `tasks` array; each task needs a `solution` string and
`fields` object. An optional `projects` array supplies objects with string `id`
and `label` and optional `categoryLabel`; otherwise project IDs are discovered
from tasks. Optional `milestones` is an array of objects with `solution`, `id`,
`date` (YYYY-MM-DD), `scope`, and `categories` (an array of lowercase category
names or `null`). To convert a local JavaScript snapshot into JSON, remove its
`window.PORTAL_DATA = ` prefix and trailing semicolon.

This is a generic dashboard server where all CTO org dashboards can be hosted.
