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
    foreach ($name in @('refresh-portal.ps1', 'refresh-resource-snapshot.cjs', 'resource-model.js')) {
        Copy-Item -LiteralPath (Join-Path $root "weekly-poc-status\src\$name") -Destination $src
    }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Add()
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = 'ALPHA-Tasks'
    $headers = @('TYPE','DETAILS','DEV STATUS','PROGRESS','PLAN START','PLAN END','PLANNED ELAPSED DAYS','ACTUAL START','ACTUAL END','OWN_TOOL','MCP','SKILLS','PROD ASSIGNEE','POC ASSIGNEE','EFFORTS')
    for ($column = 1; $column -le $headers.Count; $column++) { Set-Text $sheet 1 $column $headers[$column-1] }
    $cases = @(
        @{ status = ' DONE '; end = $monday.AddDays(-7); formula = $true; change = $false },
        @{ status = 'In Progress'; end = $monday; formula = $true; change = $true },
        @{ status = 'SME_CHECK'; end = $monday.AddDays(-1); change = $true },
        @{ status = 'Not Started'; end = $monday.AddDays(1); formula = $true; change = $false },
        @{ status = ''; end = $monday.AddDays(-2); change = $true },
        @{ status = 'Done'; end = $monday.AddDays(-4); change = $false },
        @{ status = 'In Progress'; end = $null; change = $false },
        @{ status = 'In Progress'; end = $monday.AddDays(-3); type = 'Subtask'; change = $true },
        @{ status = 'In Progress'; end = $null; blankFormula = $true; change = $false },
        @{ status = 'In Progress'; end = $monday.AddDays(-5); textDate = $true; change = $true },
        @{ status = 'In Progress'; end = $monday.AddHours(18); change = $true },
        @{ status = 'In Progress'; end = $monday.AddDays(-6); change = $true }
    )
    for ($i = 0; $i -lt $cases.Count; $i++) {
        $row = $i + 2
        $case = $cases[$i]
        Set-Text $sheet $row 1 $(if ($case.type) { $case.type } else { 'Production' })
        Set-Text $sheet $row 2 "Fixture task $row"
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
        Set-Text $sheet $row 15 'M'
    }
    $sheet.Cells.Item(1, 5).EntireColumn.NumberFormat = 'yyyy-mm-dd'
    $table = $sheet.ListObjects.Add(1, $sheet.Range('A1:O12'), $null, 1)
    $table.Name = 'AlphaTasks'
    $excel.Calculation = -4135
    $excel.CalculateFullRebuild()
    $book.SaveAs($master, 51)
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
    $resourceScript = Join-Path $src 'refresh-resource-snapshot.cjs'
    [IO.File]::WriteAllText($resourceScript, "throw new Error('fixture validation failure');")
    $previousPreference = $ErrorActionPreference
    try {
        $ErrorActionPreference = 'Continue'
        $failureOutput = & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1') 2>&1
        $failureExit = $LASTEXITCODE
    } finally { $ErrorActionPreference = $previousPreference }
    if ($failureExit -eq 0 -or ($failureOutput -join "`n") -notmatch 'Resource snapshot validation failed') { throw 'Expected snapshot validation failure was not reported.' }
    if ((Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash -ne $originalHash) { throw 'Failed validation changed the master workbook.' }
    if (Test-Path -LiteralPath (Join-Path $base 'backups')) { throw 'Failed validation created a backup.' }
    Copy-Item -LiteralPath (Join-Path $root 'weekly-poc-status\src\refresh-resource-snapshot.cjs') -Destination $resourceScript -Force
    & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1')
    if ($LASTEXITCODE -ne 0) { throw 'Fixture refresh failed.' }
    if ((Get-CalculationMode $master) -ne $originalMode) { throw 'Workbook calculation mode changed.' }
    $backups = @(Get-ChildItem -LiteralPath (Join-Path $base 'backups') -File)
    if ($backups.Count -ne 1 -or (Get-FileHash -LiteralPath $backups[0].FullName).Hash -ne $originalHash) { throw 'Backup does not match the original workbook.' }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.EnableEvents = $false; $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($master, 0, $true)
    $sheet = $book.Worksheets.Item(1)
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
    if ($data.sourceHash -ne (Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash) { throw 'Snapshot hash does not match saved workbook.' }
    foreach ($task in $data.tasks) {
        $case = $cases[[int]$task.row - 2]
        if ($case.change -and $task.fields.'PLAN END' -ne $friday.ToString('yyyy-MM-dd')) { throw "Snapshot row $($task.row) has the wrong planned end." }
    }
    $savedHash = (Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash
    & powershell.exe -NoProfile -File (Join-Path $src 'refresh-portal.ps1')
    if ($LASTEXITCODE -ne 0) { throw 'Second fixture refresh failed.' }
    if ((Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash -ne $savedHash) { throw 'No-op refresh unexpectedly saved the workbook.' }
    if (@(Get-ChildItem -LiteralPath (Join-Path $base 'backups') -File).Count -ne 1) { throw 'No-op refresh created an extra backup.' }
    Write-Output 'Verified overdue boundaries, formulas, blank values, subtasks, validation failure, backups, calculation mode and no-op refresh.'
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    if (Test-Path -LiteralPath $base) { Remove-Item -LiteralPath $base -Recurse -Force }
}
