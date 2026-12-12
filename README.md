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
checked-in public assets without reading Excel, generating data, or using private
paths or secrets. It can also be run manually from the Actions tab.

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

The JSON has a nonempty `tasks` array; each task needs a `solution` string and
`fields` object. An optional `projects` array supplies objects with string `id`
and `label` and optional `categoryLabel`; otherwise project IDs are discovered
from tasks. Optional `milestones` is an array of objects with `solution`, `id`,
`date` (YYYY-MM-DD), `scope`, and `categories` (an array of lowercase category
names or `null`). To convert a local JavaScript snapshot into JSON, remove its
`window.PORTAL_DATA = ` prefix and trailing semicolon.
