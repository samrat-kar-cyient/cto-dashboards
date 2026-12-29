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
percentage bar and worksheet row counts. Temporary workbook copies, snapshot
files and checkpoint staging directories are kept under `weekly-poc-status/src/temp`,
which is excluded from Git and deployment. Successful runs remove their working files.
Percentages describe completed stages
and rows, not an estimated remaining duration. The refresh reads content-bounded
worksheet values in bulk, ignoring formatting-only rows even when Excel's used
range extends to the bottom of a sheet. Tasks outside an Excel table are still
included when they have a Details value. Excel filters and hidden rows do not
exclude tasks from the snapshot; portal selections and schedule validation
still determine which tasks contribute to displayed percentages and charts.
Macro execution and workbook events
are disabled during refresh; worksheet formulas are retained and recalculated.
The snapshots are generated and validated before replacing existing files. The HTML
pages load these snapshots; they do not need to be rewritten after each refresh.
Open `weekly-poc-status/src/index.html` for a local preview.
After successful generation and cleanup, refresh automatically commits changes
to the approved `weekly-poc-status/master-project-plan.xlsx`,
`weekly-poc-status/src/portal-data.js`, `weekly-poc-status/src/structure-data.js`
and `weekly-poc-status/src/retro` with subject `data refresh`, then runs `git push`
to the current branch's configured upstream. Unrelated staged changes, other
workbooks and temporary files are not included in the commit. Git must be installed with
commit identity, upstream and push authentication configured. Git failures stop
refresh with an explicit error; a failed push leaves the commit local. No pull,
force-push or branch switching is performed. Existing unpushed commits on the
current branch are also pushed. If the workbook and snapshots are unchanged, no empty commit is
created, but push is still attempted to retry earlier local commits.

Review workbook data for public release **before** running the command.
For local generation without committing or pushing, run
`powershell.exe -NoProfile -ExecutionPolicy Bypass -File "weekly-poc-status\src\refresh-portal.ps1" -SkipPublish`
from the repository root. Tests use this option and a separate local Git remote.
Confirm the **Deploy dashboard**
run succeeds before checking the public page. Local changes alone do not update
the site. The entire master workbook is approved for public release and is
versioned in Git, but is not deployed to GitHub Pages. Other workbook inputs
and backups remain local and must not be added to refresh commits. Refresh tools are versioned
but run locally only; GitHub Actions never opens the workbook.

For each task with a planned end on or before the current ISO week's Monday,
refresh moves the planned end to that week's Friday unless the task
status is `DONE` (case-insensitive). This includes subtasks and blank statuses;
blank dates are left alone and unrecognized dates produce a warning. A formula
in a rescheduled planned-end cell is replaced with a fixed date. On weekends,
the target remains the Friday that just passed. Other formulas are recalculated.
For testing and validation tasks outside SOL2, refresh keeps the existing end
date and warns if moving it to Friday would exceed the applicable milestone, or
if no milestone can be determined. The earliest milestone for the task's
solution and category is used; add `Milestone: M1` (or the appropriate ID) to
`notes` to select a specific milestone. An unknown or ambiguous ID stops refresh.
SOL2 tasks retain the ordinary rescheduling behavior.
Refresh edits a working copy and creates a verified, Git-ignored backup in
`weekly-poc-status/backups` when replacing the master workbook. Close the master
workbook before running refresh. Historical checkpoint workbooks are never rescheduled.

The deployment uses an explicit public-asset allowlist: tracked HTML, CSS,
JavaScript, PNG, JPG, SVG, and ICO files under `weekly-poc-status/src`. Workbooks,
refresh scripts (`.cmd`, `.ps1`) and tests are not deployed.
When introducing a new asset type, add it to the staging step
and push paths. It deploys the repository snapshot, not local uncommitted files.

Only publish data explicitly approved for every site visitor. Never commit
unapproved workbooks, credentials, private paths, or confidential workbook-derived fields.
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

In Latest data, completed weeks through 2026-W52 use the pre-replan dashboard
snapshot, evaluated as it was on 29 December 2026. Historical actuals are
estimates, not independently recorded actuals. On later refreshes, the previous
snapshot is preserved for newly completed weeks; their values are calculated
as of each week's Friday. Category, cumulative, business and exported views
use the same history. Keep `retro/history.js`: refresh refuses to discard
an existing history if that file is missing or invalid.

Existing generated checkpoint snapshots remain available if their source
workbooks are later removed. To permanently remove a checkpoint, remove its
generated date-named JavaScript file too and rerun the refresh. Historical data
is public once committed and deployed: review every checkpoint snapshot, not
just the latest one. GitHub Actions deploys the reviewed JavaScript files;
workbooks are never deployed.

## Structure progress

The latest SOL2 portal view includes the Excel table from
`structure-progress.xlsx`, independently of the task filters. The workbook
must contain one table whose first two columns are `Tasks` and `Stage`, followed
by the structure columns. The `Contribution` row is displayed but excluded
from completion. Each box counts `DONE` statuses divided by all task rows,
including rows with blank statuses. This differs from the workbook's current
formula, which covers only part of the table. The structure section is not
included in the existing PDF report.

## Task fields

The Project selector defaults to **All** for cumulative status across all solutions.
In schedule view, its numbers and weekly graph average each solution's percentage
with equal weight: `(SOL2 + SOL3 + SOL4) / 3`. Within each solution, valid production
tasks retain equal weight, using the same exclusions as individual views. If a
new scope would reduce planned progress relative to the preceding preserved
week, the current plan is rebased: the previous value is retained and the
remaining increase to 100% follows the new schedule's remaining task-weighted
progress. Actuals continue to use the current task weights, so a gap between
planned and actual progress can also reflect the scope change. A completed
100% baseline with newly added work cannot be rebased and is shown as
unavailable rather than concealing the conflict.
Unrounded percentages are averaged before display rounding. If any solution has
no valid scheduled production tasks, cumulative progress is unavailable rather
than silently dropping that solution from the average.
The category selector is disabled and detailed tasks are hidden in this view.
Business-weighted view retains its dollar-return-weighted portfolio calculation.
Structure progress is shown only for SOL2 with Latest data, never for All or
other solutions.

**Status Export** exports the reporting week's overview and schedule
charts for All solutions and each individual solution, regardless of the current
scope or task filters. Long timelines span multiple PDF report pages.
Three PNG reports are generated locally: one cumulative All solutions graph with
progress numbers, one image containing all individual solution graphs and
their numbers together, and a production schedule and business values table.
The table compares the previous and current ISO weeks. Current actual estimates
and planned targets use the reporting date, matching the portal and PDF;
previous-week values use the previous Friday.
Business figures are weighted contributions in percentage points using the
entered dollar returns; all current master-workbook milestone dates are listed.
All PNGs are 1920 x 1080 (16:9), sized for one widescreen
PowerPoint slide each. The combined image uses compact, vertically stacked charts;
full timelines are retained without splitting into pages. After generation, click
the ribbon's **Download all PNG reports** icon to download all three files. Allow
multiple downloads if your browser prompts you. The ribbon also uses icons with
tooltips for **Business view** and **Status Export**. The browser's print
dialog opens after generation; choose Save as PDF for the PDF.
No external rendering service or upload is used. The browser's own Print command
generates only the PDF report.

### Status and fixed dates

`STATUS` is the single task-status column, renamed from `DEV STATUS`.
`CHECKER STATUS` and the L/M/H `Efforts`/`COMPLEXITY` column are removed.
Statuses that previously referenced the checker column are fixed to their
existing displayed values. Plan start/end, actual start/end and projected end
are fixed date values, preserving the saved dates rather than recalculating
them from effort bands. No task rows or retained task values were changed
during this column cleanup.

The portal and refresh use `STATUS`. Previously generated checkpoints retain
their historical data; the portal also accepts their legacy `DEV STATUS`.
New imports of legacy checkpoint workbooks normalize it to `STATUS` and omit
the removed columns.

Milestone markers are targets, not date overrides. Progress curves use the
dates in the current saved master workbook, except for the historical
baselines described above. Edit milestone targets in the
master workbook's `Milestones` worksheet, then save and run refresh. Its columns
are `Solution`, `ID`, `Date`, `Scope`, and `Categories`, in that order. Enter
an Excel date or `YYYY-MM-DD`; Scope may be blank. Leave Categories blank for all categories or
enter comma-separated category names. Filtered and hidden rows are included.
Invalid milestone rows stop refresh before snapshots are replaced. Both latest
and historical views show the latest master workbook's milestone targets.

Do not overwrite the master with an older copy after refreshing: the next
refresh will publish that older schedule. The portal tests check SOL2's structure
coverage and schedule validity before deployment.
Refresh does not silently reapply dates or recreate removed tasks.

### Common columns

The current task sheets use `POC#`, `TASK`, `DETAILS`, `ASSIGNEE`, `TYPE`,
`SCOPE`, `STATUS`, `PROGRESS`, `PLAN START`, `PLAN END`, `ACTUAL START`,
`ACTUAL END` and `PROJECTED END`. `TASK` distinguishes production tasks from
subtasks; SOL2 categories come from `SCOPE`, and SOL3/SOL4 categories from
`TYPE`. The detailed table and assignee filter use `ASSIGNEE`. Blank
assignments are shown as Unassigned.

Refresh accepts legacy task sheets and exports their existing fields. Historical
snapshots retain their production and POC assignee filters and other legacy
columns when present. Review exported fields before public deployment.

In the progress portal's detailed task table, subtasks belong to the preceding
non-subtask on the same workbook sheet and appear inside its More details
section. A matching subtask brings its parent into view; when the parent matches,
all its subtasks in the selected project and category are available in its
details. Tasks are grouped by the parent's planned completion week.

Run `node --test tests/progress-portal.test.cjs` to validate the progress portal.
On Windows this also runs the Excel refresh regression test, including new-only
checkpoint imports. GitHub Actions runs the portable portal tests before deployment.
Node.js is needed for tests, not for the local Excel refresh.

The JSON payload in `portal-data.js` has a nonempty `tasks` array; each task needs a `solution` string and
`fields` object. An optional `projects` array supplies objects with string `id`
and `label` and optional `categoryLabel`; otherwise project IDs are discovered
from tasks. `milestones` is an array of objects with `solution`, `id`,
`date` (YYYY-MM-DD), `scope`, and `categories` (an array of lowercase category
names or `null`). To convert a local JavaScript snapshot into JSON, remove its
`window.PORTAL_DATA = ` prefix and trailing semicolon.

This is a generic dashboard server where all CTO org dashboards can be hosted.
