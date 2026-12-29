$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -lt 6) {
    Import-Module "$PSHOME\Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1"
}
$root = Split-Path -Parent $PSScriptRoot
$base = Join-Path ([IO.Path]::GetTempPath()) ('portal-reschedule-test-' + [guid]::NewGuid().ToString('N'))
$src = Join-Path $base 'src'
$master = Join-Path $base 'master-project-plan.xlsx'
$structure = Join-Path $base 'structure-progress.xlsx'
$today = (Get-Date).Date
$monday = $today.AddDays(-(([int]$today.DayOfWeek + 6) % 7))
$friday = $monday.AddDays(4)
$excel = $null
$book = $null
function Set-Text($sheet, [int]$row, [int]$column, [string]$value) {
    $cell = $sheet.Cells.Item($row, $column)
    $cell.Value2 = $value
}
function Set-Number($sheet, [int]$row, [int]$column, [double]$value) {
    $cell = $sheet.Cells.Item($row, $column)
    $cell.Value2 = $value
}
function Get-CalculationMode([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $reader = [IO.StreamReader]::new($zip.GetEntry('xl/workbook.xml').Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
        $ns.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $node = $xml.SelectSingleNode('/x:workbook/x:calcPr', $ns)
        $mode = if ($node) { $node.GetAttribute('calcMode') } else { '' }
        if (-not $mode) { return 'auto' }
        return $mode
    } finally { $zip.Dispose() }
}
try {
    New-Item -ItemType Directory -Path $src | Out-Null
    Copy-Item -LiteralPath (Join-Path $root 'weekly-poc-status\src\refresh-portal.ps1') -Destination $src
    $tokens = $null; $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $src 'refresh-portal.ps1'), [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors.Count) { throw 'Refresh script syntax errors.' }
    $function = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-TestingMilestone' }, $true)
    Invoke-Expression $function.Extent.Text
    $targets = @(
        [pscustomobject]@{ solution = 'SOL2'; id = 'M1'; date = '2027-01-30'; categories = @('radiator') },
        [pscustomobject]@{ solution = 'SOL2'; id = 'M2'; date = '2027-02-28'; categories = @('stack', 'egm') },
        [pscustomobject]@{ solution = 'SOL2'; id = 'M3'; date = '2027-03-31'; categories = $null }
    )
    if ((Get-TestingMilestone $targets 'SOL2' 'EGM' '').id -ne 'M2' -or
        (Get-TestingMilestone $targets 'SOL2' 'EGM' 'Milestone: M3').id -ne 'M3' -or
        (Get-TestingMilestone $targets 'SOL2' 'Other' '').id -ne 'M3' -or
        $null -ne (Get-TestingMilestone $targets 'SOL3' 'L1' '')) {
        throw 'Testing tasks did not resolve the intended milestone.'
    }
    $invalidMilestoneReported = $false
    try { Get-TestingMilestone $targets 'SOL2' 'EGM' 'Milestone: missing' } catch {
        if ($_.Exception.Message -notmatch 'unknown or ambiguous milestone') { throw }
        $invalidMilestoneReported = $true
    }
    if (-not $invalidMilestoneReported) { throw 'Unknown testing milestone was not reported.' }
    foreach ($name in @('Get-CheckpointDate', 'Prepare-HistorySnapshots')) {
        $definition = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true)
        Invoke-Expression $definition.Extent.Text
    }
    $historyFixture = Join-Path $base 'history-fixture'
    $historyStaging = Join-Path $historyFixture 'staging'
    New-Item -ItemType Directory -Path $historyStaging -Force | Out-Null
    $historyPath = Join-Path $historyFixture 'history.js'
    $previousPath = Join-Path $historyFixture 'portal-data.js'
    [IO.File]::WriteAllText($historyPath, 'window.PORTAL_HISTORY = {"periods":[{"before":"2026-12-28","mode":"fixed","asOfDate":"2026-12-29","tasks":[{"id":"original"}]}]};')
    [IO.File]::WriteAllText($previousPath, 'window.PORTAL_DATA = {"historyRequired":true,"tasks":[{"id":"week53"}]};')
    if (-not (Prepare-HistorySnapshots $historyPath $historyStaging $previousPath ([datetime]'2026-12-29')) -or
        (Test-Path -LiteralPath (Join-Path $historyStaging 'history.js'))) {
        throw 'Same-week refresh changed historical baselines.'
    }
    if (-not (Prepare-HistorySnapshots $historyPath $historyStaging $previousPath ([datetime]'2027-01-05'))) {
        throw 'Following-week refresh did not retain historical baselines.'
    }
    $stagedHistory = [IO.File]::ReadAllText((Join-Path $historyStaging 'history.js'))
    if ($stagedHistory -notmatch '^\s*window\.PORTAL_HISTORY\s*=\s*([\s\S]*?)\s*;\s*$') { throw 'Staged historical baseline is invalid.' }
    $periods = ($Matches[1] | ConvertFrom-Json).periods
    if ($periods.Count -ne 2 -or $periods[0].tasks[0].id -ne 'original' -or
        $periods[1].before -ne '2027-01-04' -or $periods[1].mode -ne 'week-end' -or $periods[1].tasks[0].id -ne 'week53') {
        throw 'Following-week refresh did not preserve the previous portal snapshot.'
    }
    $missingHistoryReported = $false
    try { Prepare-HistorySnapshots (Join-Path $historyFixture 'missing.js') $historyStaging $previousPath ([datetime]'2027-01-05') }
    catch {
        if ($_.Exception.Message -notmatch 'historical baseline is missing') { throw }
        $missingHistoryReported = $true
    }
    if (-not $missingHistoryReported) { throw 'Missing historical baseline was not reported.' }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Add()
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = 'ALPHA-Tasks'
    $headers = @('TYPE','DETAILS','STATUS','PROGRESS','PLAN START','PLAN END','PLANNED ELAPSED DAYS','ACTUAL START','ACTUAL END','OWN_TOOL','MCP','SKILLS','PROD ASSIGNEE','POC ASSIGNEE','NOTES')
    for ($column = 1; $column -le $headers.Count; $column++) { Set-Text $sheet 1 $column $headers[$column-1] }
    $cases = @(
        @{ status = ' DONE '; end = $monday.AddDays(-7); formula = $true; change = $false },
        @{ status = 'In Progress'; end = $monday; formula = $true; change = $true; details = 'Milestone testing'; notes = 'Milestone: M4' },
        @{ status = 'SME_CHECK'; end = $monday.AddDays(-1); change = $true },
        @{ status = 'Not Started'; end = $monday.AddDays(1); formula = $true; change = $false },
        @{ status = ''; end = $monday.AddDays(-2); change = $true },
        @{ status = 'Done'; end = $monday.AddDays(-4); change = $false },
        @{ status = 'In Progress'; end = $null; change = $false },
        @{ status = 'In Progress'; end = $monday.AddDays(-3); type = 'Subtask'; change = $true },
        @{ status = 'In Progress'; end = $null; blankFormula = $true; change = $false },
        @{ status = 'In Progress'; end = $monday.AddDays(-5); textDate = $true; change = $true },
        @{ status = 'In Progress'; end = $monday.AddHours(18); change = $false; details = 'Milestone validation'; notes = 'Milestone: M3' },
        @{ status = 'In Progress'; end = $monday.AddDays(-6); change = $true }
    )
    for ($i = 0; $i -lt $cases.Count; $i++) {
        $row = $i + 2
        $case = $cases[$i]
        Set-Text $sheet $row 1 $(if ($case.type) { $case.type } else { 'Production' })
        Set-Text $sheet $row 2 $(if ($case.details) { $case.details } else { "Fixture task $row" })
        Set-Text $sheet $row 3 $case.status
        Set-Number $sheet $row 4 0
        Set-Number $sheet $row 5 $monday.AddDays(-20).ToOADate()
        $endCell = $sheet.Cells.Item($row, 6)
        if ($case.blankFormula) { $endCell.Formula = '=IF(FALSE,1,"")' }
        elseif ($case.formula) { $endCell.Formula = "=DATE($($case.end.Year),$($case.end.Month),$($case.end.Day))" }
        elseif ($case.textDate) { $endCell.NumberFormat = '@'; Set-Text $sheet $row 6 $case.end.ToString('yyyy-MM-dd') }
        elseif ($case.end) { Set-Number $sheet $row 6 $case.end.ToOADate() }
        $sheet.Cells.Item($row, 7).Formula = "=IF(OR(NOT(ISNUMBER(E$row)),NOT(ISNUMBER(F$row))),`"`",F$row-E$row)"
        Set-Text $sheet $row 13 'Fixture'
        if ($case.notes) { Set-Text $sheet $row 15 $case.notes }
    }
    $sheet.Cells.Item(1, 5).EntireColumn.NumberFormat = 'yyyy-mm-dd'
    $table = $sheet.ListObjects.Add(1, $sheet.Range('A1:O12'), $null, 1)
    $table.Name = 'AlphaTasks'
    $null = $table.Range.AutoFilter(3, 'In Progress')
    $sheet.Rows.Item(12).Hidden = $true
    $sheet.Rows.Item(13).Hidden = $true
    $sheet.Cells.Item(1048500, 40).NumberFormat = '0.00'
    $sheet.Cells.Item(2, 10).Formula = '=1/0'
    $milestoneSheet = $book.Worksheets.Add()
    $milestoneSheet.Name = 'Milestones'
    $milestoneHeaders = @('Solution', 'ID', 'Date', 'Scope', 'Categories')
    for ($column = 1; $column -le $milestoneHeaders.Count; $column++) { Set-Text $milestoneSheet 1 $column $milestoneHeaders[$column-1] }
    Set-Text $milestoneSheet 2 1 'ALPHA-Tasks'
    Set-Text $milestoneSheet 2 2 'M1'
    Set-Number $milestoneSheet 2 3 ([datetime]'2027-01-30').ToOADate()
    Set-Text $milestoneSheet 3 1 'ALPHA-Tasks'
    Set-Text $milestoneSheet 3 2 'M2'
    $milestoneSheet.Cells.Item(3, 3).NumberFormat = '@'
    Set-Text $milestoneSheet 3 3 '2027-02-20'
    Set-Text $milestoneSheet 3 4 'Selected'
    Set-Text $milestoneSheet 3 5 ' Frame, Other '
    $milestoneSheet.Rows.Item(3).Hidden = $true
    Set-Text $milestoneSheet 4 1 'ALPHA-Tasks'
    Set-Text $milestoneSheet 4 2 'M3'
    Set-Number $milestoneSheet 4 3 $monday.AddDays(1).ToOADate()
    Set-Text $milestoneSheet 4 4 'Near'
    Set-Text $milestoneSheet 5 1 'ALPHA-Tasks'
    Set-Text $milestoneSheet 5 2 'M4'
    Set-Number $milestoneSheet 5 3 $friday.AddDays(14).ToOADate()
    Set-Text $milestoneSheet 5 4 'Later'
    Set-Text $milestoneSheet 6 1 'SOL2'
    Set-Text $milestoneSheet 6 2 'M3'
    Set-Number $milestoneSheet 6 3 $monday.AddDays(1).ToOADate()
    Set-Text $milestoneSheet 6 4 'Stack'
    Set-Text $milestoneSheet 6 5 'stack'
    Set-Text $milestoneSheet 7 1 'SOL3'
    Set-Text $milestoneSheet 7 2 'M1'
    Set-Number $milestoneSheet 7 3 $friday.AddDays(14).ToOADate()
    Set-Text $milestoneSheet 7 5 'l1'
    $sol2Sheet = $book.Worksheets.Add([Type]::Missing, $sheet)
    $sol2Sheet.Name = 'SOL2-Tasks'
    for ($column = 1; $column -le $headers.Count; $column++) { Set-Text $sol2Sheet 1 $column $headers[$column-1] }
    Set-Text $sol2Sheet 1 16 'SCOPE'
    Set-Text $sol2Sheet 2 1 'Production'
    Set-Text $sol2Sheet 2 2 'Milestone testing'
    Set-Text $sol2Sheet 2 3 'In Progress'
    Set-Number $sol2Sheet 2 4 0
    Set-Number $sol2Sheet 2 5 $monday.AddDays(-10).ToOADate()
    Set-Number $sol2Sheet 2 6 $monday.ToOADate()
    $sol2Sheet.Cells.Item(2, 7).Formula = '=F2-E2'
    Set-Text $sol2Sheet 2 15 'Milestone: M3'
    Set-Text $sol2Sheet 2 16 'Stack'
    $sol3Sheet = $book.Worksheets.Add([Type]::Missing, $sol2Sheet)
    $sol3Sheet.Name = 'SOL3-Tasks'
    $newHeaders = @('POC#','TASK','DETAILS','ASSIGNEE','TYPE','SCOPE','STATUS','PROGRESS','PLAN START','PLAN END','ACTUAL START','ACTUAL END','PROJECTED END')
    for ($column = 1; $column -le $newHeaders.Count; $column++) { Set-Text $sol3Sheet 1 $column $newHeaders[$column-1] }
    foreach ($row in 2..3) {
        Set-Text $sol3Sheet $row 1 'SOL3'
        Set-Text $sol3Sheet $row 2 $(if ($row -eq 2) { 'Production' } else { 'Subtask' })
        Set-Text $sol3Sheet $row 3 $(if ($row -eq 2) { 'L1 testing' } else { 'Child task' })
        Set-Text $sol3Sheet $row 4 'New assignee'
        Set-Text $sol3Sheet $row 5 'L1'
        Set-Text $sol3Sheet $row 6 'Different scope'
        Set-Text $sol3Sheet $row 7 'In Progress'
        Set-Number $sol3Sheet $row 8 0
        Set-Number $sol3Sheet $row 9 $monday.AddDays(-10).ToOADate()
        Set-Number $sol3Sheet $row 10 $(if ($row -eq 2) { $monday.ToOADate() } else { $friday.AddDays(7).ToOADate() })
    }
    $null = $sol3Sheet.ListObjects.Add(1, $sol3Sheet.Range('A1:M3'), $null, 1)
    $excel.Calculation = -4135
    $excel.CalculateFullRebuild()
    $book.SaveAs($master, 51)
    $milestoneSheet.Delete()
    $sheet.Cells.Item(1, 3).Value2 = 'DEV STATUS'
    $table.Resize($sheet.Range('A1:Q12'))
    $sheet.Cells.Item(1, 16).Value2 = 'EFFORTS'
    $sheet.Cells.Item(1, 17).Value2 = 'CHECKER STATUS'
    $legacyCheckpoint = Join-Path $base 'legacy-checkpoint.xlsx'
    $book.SaveCopyAs($legacyCheckpoint)
    $book.Close($false); $book = $null
    $book = $excel.Workbooks.Add()
    $excel.Calculation = -4105
    $sheet = $book.Worksheets.Item(1)
    Set-Text $sheet 1 1 'Tasks'
    Set-Text $sheet 1 2 'Stage'
    Set-Text $sheet 1 3 'Frame'
    Set-Text $sheet 2 1 'Contribution'
    Set-Number $sheet 2 3 1
    Set-Text $sheet 3 1 'Fixture task'
    Set-Text $sheet 3 2 'Stage'
    Set-Text $sheet 3 3 'DONE'
    $null = $sheet.ListObjects.Add(1, $sheet.Range('A1:C3'), $null, 1)
    $book.SaveAs($structure, 51)
    $book.Close($false); $book = $null
    $excel.Quit(); $excel = $null
    $originalHash = (Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash
    $originalMode = Get-CalculationMode $master
    if ($originalMode -ne 'manual') { throw 'Fixture did not preserve manual calculation mode.' }
    Move-Item -LiteralPath $structure -Destination "$structure.unavailable"
    $previousPreference = $ErrorActionPreference
    try {
        $ErrorActionPreference = 'Continue'
        $failureOutput = & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') -SkipPublish 2>&1
        $failureExit = $LASTEXITCODE
    } finally { $ErrorActionPreference = $previousPreference }
    if ($failureExit -eq 0 -or ($failureOutput -join "`n") -notmatch 'Structure workbook not found') { throw 'Expected missing structure workbook failure was not reported.' }
    if ((Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash -ne $originalHash) { throw 'Failed validation changed the master workbook.' }
    if (Test-Path -LiteralPath (Join-Path $base 'backups')) { throw 'Failed validation created a backup.' }
    Move-Item -LiteralPath "$structure.unavailable" -Destination $structure
    $checkpoints = Join-Path $base 'checkpoints'
    New-Item -ItemType Directory -Path $checkpoints | Out-Null
    $checkpoint = Join-Path $checkpoints 'master-project-plan-2026-12-11.xlsx'
    Copy-Item -LiteralPath $legacyCheckpoint -Destination $checkpoint
    $checkpointHash = (Get-FileHash -LiteralPath $checkpoint -Algorithm SHA256).Hash
    $refreshTimer = [Diagnostics.Stopwatch]::StartNew()
    $refreshOutput = & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') -SkipPublish
    if ($LASTEXITCODE -ne 0) { throw 'Fixture refresh failed.' }
    if ($refreshTimer.Elapsed.TotalSeconds -gt 30) { throw 'Small workbook with million-row formatting took more than 30 seconds to refresh.' }
    $log = $refreshOutput -join "`n"
    if ($log -notmatch 'past milestone M3') { throw 'Refresh did not warn about a testing task exceeding its milestone.' }
    if ($log -notmatch ([regex]::Escape((Join-Path $src 'temp\.retro-refresh-'))) -or
        -not (Test-Path -LiteralPath (Join-Path $src 'temp') -PathType Container)) {
        throw 'Refresh did not keep its staging files under src\temp.'
    }
    if ($log -notmatch '\[#{20}\]\s+100% Portal refresh completed successfully' -or
        $log -notmatch "Scanning 'ALPHA-Tasks': 12/12 rows \(100% of worksheet\)") {
        throw 'Refresh did not report percentage, progress bar and bounded worksheet row progress.'
    }
    $retro = Join-Path $src 'retro'
    $snapshotPath = Join-Path $retro '2026-12-11.js'
    $indexPath = Join-Path $retro 'index.js'
    if (-not (Test-Path -LiteralPath $snapshotPath)) { throw 'New checkpoint was not generated.' }
    if ((Get-FileHash -LiteralPath $checkpoint -Algorithm SHA256).Hash -ne $checkpointHash) { throw 'Checkpoint workbook was modified.' }
    $historical = ([IO.File]::ReadAllText($snapshotPath) -replace '^\s*window\.PORTAL_RETRO_DATA\s*=\s*', '' -replace ';\s*$', '') | ConvertFrom-Json
    if ($historical.asOfDate -ne '2026-12-11' -or $historical.tasks[1].fields.'PLAN END' -ne $monday.ToString('yyyy-MM-dd')) {
        throw 'Checkpoint did not retain its original date and pre-reschedule values.'
    }
    if ($historical.tasks[0].fields.STATUS -ne ' DONE ' -or
        $historical.tasks[0].fields.PSObject.Properties.Name -contains 'DEV STATUS' -or
        $historical.tasks[0].fields.PSObject.Properties.Name -contains 'EFFORTS' -or
        $historical.tasks[0].fields.PSObject.Properties.Name -contains 'CHECKER STATUS') {
        throw 'Legacy checkpoint columns were not normalized to the new status schema.'
    }
    $snapshotHash = (Get-FileHash -LiteralPath $snapshotPath -Algorithm SHA256).Hash
    $snapshotTime = (Get-Item -LiteralPath $snapshotPath).LastWriteTimeUtc
    $indexTime = (Get-Item -LiteralPath $indexPath).LastWriteTimeUtc
    if ((Get-CalculationMode $master) -ne $originalMode) { throw 'Workbook calculation mode changed.' }
    $backups = @(Get-ChildItem -LiteralPath (Join-Path $base 'backups') -File)
    if ($backups.Count -ne 1 -or (Get-FileHash -LiteralPath $backups[0].FullName).Hash -ne $originalHash) { throw 'Backup does not match the original workbook.' }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.EnableEvents = $false; $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($master, 0, $true)
    $sheet = $book.Worksheets.Item('ALPHA-Tasks')
    if (-not $sheet.ListObjects.Item('AlphaTasks').AutoFilter.Filters.Item(3).On -or -not $sheet.Rows.Item(13).Hidden) {
        throw 'Refresh changed the workbook filter or hidden rows.'
    }
    for ($i = 0; $i -lt $cases.Count; $i++) {
        $row = $i + 2
        $case = $cases[$i]
        $cell = $sheet.Cells.Item($row, 6)
        if ($case.change) {
            if ($cell.HasFormula -or $cell.Value2 -ne $friday.ToOADate()) { throw "Row $row was not rescheduled correctly." }
        } elseif ($case.formula -or $case.blankFormula) {
            if (-not $cell.HasFormula) { throw "Formula in row $row was unexpectedly replaced." }
        } elseif ($case.end -and $cell.Value2 -ne $case.end.ToOADate()) {
            throw "Unchanged row $row was modified."
        } elseif (-not $case.end -and $null -ne $cell.Value2 -and $cell.Value2 -ne '') {
            throw "Blank row $row was modified."
        }
        if (-not $sheet.Cells.Item($row, 7).HasFormula) { throw "Elapsed days formula in row $row was lost." }
    }
    $book.Close($false); $book = $null
    $excel.Quit(); $excel = $null
    $snapshot = [IO.File]::ReadAllText((Join-Path $src 'portal-data.js'))
    $data = ($snapshot -replace '^\s*window\.PORTAL_DATA\s*=\s*', '' -replace ';\s*$', '') | ConvertFrom-Json
    if ($data.tasks.Count -ne ($cases.Count + 3)) { throw 'Bounded scan lost task rows outside the Excel table.' }
    $sol2Task = @($data.tasks | Where-Object { $_.solution -eq 'SOL2' })
    if ($sol2Task.Count -ne 1 -or $sol2Task[0].fields.'PLAN END' -ne $friday.ToString('yyyy-MM-dd')) {
        throw 'SOL2 testing tasks did not retain ordinary overdue rescheduling.'
    }
    $sol3Tasks = @($data.tasks | Where-Object { $_.solution -eq 'SOL3' })
    if ($sol3Tasks.Count -ne 2 -or $sol3Tasks[0].fields.TASK -ne 'Production' -or
        $sol3Tasks[1].fields.TASK -ne 'Subtask' -or $sol3Tasks[0].fields.ASSIGNEE -ne 'New assignee' -or
        $sol3Tasks[0].category -ne 'L1' -or $sol3Tasks[0].fields.'PLAN END' -ne $friday.ToString('yyyy-MM-dd')) {
        throw 'New task schema, category, assignee, or milestone-aware rescheduling was not imported correctly.'
    }
    if ($data.milestones.Count -ne 6 -or $data.milestones[0].date -ne '2027-01-30' -or $data.milestones[0].scope -ne '' -or
        $null -ne $data.milestones[0].categories -or $data.milestones[1].date -ne '2027-02-20' -or
        ($data.milestones[1].categories -join ',') -ne 'frame,other') {
        throw 'Refresh did not export milestone dates and categories, including hidden rows.'
    }
    if ($data.tasks[0].fields.OWN_TOOL -ne '#DIV/0!' -or $data.tasks[0].errors -notcontains 'OWN_TOOL: #DIV/0!') {
        throw 'Bulk cell reads did not preserve Excel error diagnostics.'
    }
    if ($data.sourceHash -ne (Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash) { throw 'Snapshot hash does not match saved workbook.' }
    foreach ($task in $data.tasks | Where-Object { $_.sheet -eq 'ALPHA-Tasks' }) {
        $case = $cases[[int]$task.row - 2]
        if ($case.change -and $task.fields.'PLAN END' -ne $friday.ToString('yyyy-MM-dd')) { throw "Snapshot row $($task.row) has the wrong planned end." }
    }
    $savedHash = (Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash
    [IO.File]::WriteAllText($checkpoint, 'Existing checkpoint inputs must not be opened again.')
    & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') -SkipPublish
    if ($LASTEXITCODE -ne 0) { throw 'Second fixture refresh failed.' }
    if ((Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash -ne $savedHash) { throw 'No-op refresh unexpectedly saved the workbook.' }
    if (@(Get-ChildItem -LiteralPath (Join-Path $base 'backups') -File).Count -ne 1) { throw 'No-op refresh created an extra backup.' }
    if ((Get-FileHash -LiteralPath $snapshotPath -Algorithm SHA256).Hash -ne $snapshotHash -or
        (Get-Item -LiteralPath $snapshotPath).LastWriteTimeUtc -ne $snapshotTime -or
        (Get-Item -LiteralPath $indexPath).LastWriteTimeUtc -ne $indexTime) {
        throw 'Refresh with no new checkpoint rewrote historical files.'
    }
    Copy-Item -LiteralPath $master -Destination (Join-Path $checkpoints 'master-project-plan-2026-12-18.xlsx')
    & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') -SkipPublish
    if ($LASTEXITCODE -ne 0) { throw 'Refresh with an additional checkpoint failed.' }
    if (-not (Test-Path -LiteralPath (Join-Path $retro '2026-12-18.js'))) { throw 'Additional checkpoint was not generated.' }
    $index = ([IO.File]::ReadAllText($indexPath) -replace '^\s*window\.PORTAL_RETRO_INDEX\s*=\s*', '' -replace ';\s*$', '') | ConvertFrom-Json
    if (($index.date -join ',') -ne '2026-12-18,2026-12-11') { throw 'Checkpoint index does not include both dates in descending order.' }
    if ((Get-Item -LiteralPath $snapshotPath).LastWriteTimeUtc -ne $snapshotTime) { throw 'Adding a checkpoint rewrote the existing snapshot.' }
    $currentSnapshot = Join-Path $src 'portal-data.js'
    $currentHash = (Get-FileHash -LiteralPath $currentSnapshot -Algorithm SHA256).Hash
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.EnableEvents = $false; $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($master, 0, $false)
    $milestoneSheet = $book.Worksheets.Item('Milestones')
    Set-Number $milestoneSheet 2 3 ([datetime]'2027-03-15').ToOADate()
    Set-Text $milestoneSheet 3 3 'invalid'
    $book.Save(); $book.Close($false); $book = $null
    $excel.Quit(); $excel = $null
    $previousPreference = $ErrorActionPreference
    try {
        $ErrorActionPreference = 'Continue'
        $failureOutput = & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') -SkipPublish 2>&1
        $failureExit = $LASTEXITCODE
    } finally { $ErrorActionPreference = $previousPreference }
    if ($failureExit -eq 0 -or ($failureOutput -join "`n") -notmatch 'Milestones row 3 has an invalid date') {
        throw 'Invalid milestone date was not reported.'
    }
    if ((Get-FileHash -LiteralPath $currentSnapshot -Algorithm SHA256).Hash -ne $currentHash) {
        throw 'Invalid milestone date replaced the current snapshot.'
    }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.EnableEvents = $false; $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($master, 0, $false)
    Set-Text ($book.Worksheets.Item('Milestones')) 3 3 '2027-02-20'
    $book.Save(); $book.Close($false); $book = $null
    $excel.Quit(); $excel = $null
    & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') -SkipPublish
    if ($LASTEXITCODE -ne 0) { throw 'Refresh after changing a milestone failed.' }
    $updated = ([IO.File]::ReadAllText($currentSnapshot) -replace '^\s*window\.PORTAL_DATA\s*=\s*', '' -replace ';\s*$', '') | ConvertFrom-Json
    if ($updated.milestones[0].date -ne '2027-03-15') { throw 'Changed milestone date did not reach the portal snapshot.' }
    $currentHash = (Get-FileHash -LiteralPath $currentSnapshot -Algorithm SHA256).Hash
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.EnableEvents = $false; $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($master, 0, $false)
    Set-Text ($book.Worksheets.Item('SOL3-Tasks')) 1 2 'ROLE'
    $book.Save(); $book.Close($false); $book = $null
    $excel.Quit(); $excel = $null
    $previousPreference = $ErrorActionPreference
    try {
        $ErrorActionPreference = 'Continue'
        $failureOutput = & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') -SkipPublish 2>&1
        $failureExit = $LASTEXITCODE
    } finally { $ErrorActionPreference = $previousPreference }
    if ($failureExit -eq 0 -or ($failureOutput -join "`n") -notmatch 'missing required columns: TASK') {
        throw 'Missing TASK in the new schema was not reported.'
    }
    if ((Get-FileHash -LiteralPath $currentSnapshot -Algorithm SHA256).Hash -ne $currentHash) {
        throw 'Missing TASK replaced the current snapshot.'
    }
    Write-Output 'Verified rescheduling, formulas, backups, failure handling, no-op refresh and new-only checkpoint generation.'
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    if (Test-Path -LiteralPath $base) { Remove-Item -LiteralPath $base -Recurse -Force }
}
