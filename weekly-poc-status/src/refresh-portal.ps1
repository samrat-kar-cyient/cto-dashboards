$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -lt 6) {
    Import-Module "$PSHOME\Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1"
}
$directory = $PSScriptRoot
$source = Join-Path (Split-Path -Parent $directory) 'master-project-plan.xlsx'
$destination = Join-Path $directory 'portal-data.js'
$temporary = Join-Path $directory ('portal-data.' + [guid]::NewGuid().ToString('N') + '.tmp')
$resourceDestination = Join-Path $directory 'resource-data.js'
$resourceTemporary = Join-Path $directory ('resource-data.' + [guid]::NewGuid().ToString('N') + '.tmp')
$required = @('TYPE', 'DETAILS', 'DEV STATUS', 'PROGRESS', 'PLAN START', 'PLAN END', 'PLANNED ELAPSED DAYS', 'ACTUAL START', 'ACTUAL END', 'OWN_TOOL', 'MCP', 'SKILLS', 'PROD ASSIGNEE', 'POC ASSIGNEE', 'EFFORTS')
$dateFields = @('PLAN START', 'PLAN END', 'ACTUAL START', 'ACTUAL END', 'PROJECTED END')
$helperSheets = @('Weekly Plans', 'Weekly Actuals', 'Task Data', 'Weekly Calc')
$excel = $null
$book = $null

function Get-Headers($sheet, [int]$row, [int]$firstColumn, [int]$lastColumn) {
    $result = [ordered]@{}
    for ($column = $firstColumn; $column -le $lastColumn; $column++) {
        $name = ([string]$sheet.Cells.Item($row, $column).Value2).Trim().ToUpperInvariant()
        if ($name) {
            if ($result.Contains($name)) {
                if ($name -in ($required + @('CATEGORY', 'SCOPE', 'TYPE2'))) { $result[$name] = -1 }
            } else { $result[$name] = $column }
        }
    }
    return $result
}

try {
    if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "Workbook not found: $source" }
    $node = (Get-Command node -CommandType Application -ErrorAction Stop).Source
    $before = Get-FileHash -LiteralPath $source -Algorithm SHA256
    $sourceModified = (Get-Item -LiteralPath $source).LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($source, 0, $true)
    if (-not $book.ReadOnly) { throw 'Workbook did not open read-only.' }
    $excel.CalculateFullRebuild()
    $tasks = [System.Collections.Generic.List[object]]::new()
    $projects = [System.Collections.Generic.List[object]]::new()
    $projectLookup = @{}

    foreach ($sheet in $book.Worksheets) {
        if ($sheet.Name -in $helperSheets) { continue }
        $used = $sheet.UsedRange
        $lastRow = $used.Row + $used.Rows.Count - 1
        $lastColumn = $used.Column + $used.Columns.Count - 1
        $candidate = $null
        $namedTaskSheet = $sheet.Name -match '(?i)tasks?$'
        foreach ($table in $sheet.ListObjects) {
            $tableHeaders = Get-Headers $sheet $table.HeaderRowRange.Row $table.Range.Column ($table.Range.Column + $table.Range.Columns.Count - 1)
            $hits = @($required | Where-Object { $tableHeaders.Contains($_) }).Count
            if ($table.Name -match '(?i)tasks?$' -or $hits -ge 3) {
                if ($candidate) { throw "Sheet '$($sheet.Name)' has multiple task tables; use one task table per project sheet." }
                $candidate = @{ headers = $tableHeaders; row = $table.HeaderRowRange.Row; table = $table }
            }
        }
        if (-not $candidate) {
            for ($row = $used.Row; $row -le [Math]::Min($lastRow, $used.Row + 19); $row++) {
                $rowHeaders = Get-Headers $sheet $row $used.Column $lastColumn
                $hits = @($required | Where-Object { $rowHeaders.Contains($_) }).Count
                if ($hits -ge 3) {
                    if ($candidate) { throw "Sheet '$($sheet.Name)' has multiple possible task headers." }
                    $candidate = @{ headers = $rowHeaders; row = $row; table = $null }
                }
            }
        }
        if (-not $candidate) {
            if ($namedTaskSheet) { throw "Task sheet '$($sheet.Name)' has no recognizable task headers. Required columns: $($required -join ', ')." }
            continue
        }
        $headers = $candidate.headers
        $missing = @($required | Where-Object { -not $headers.Contains($_) })
        if ($missing.Count) { throw "Task sheet '$($sheet.Name)' is missing required columns: $($missing -join ', ')." }
        $duplicates = @($headers.Keys | Where-Object { $headers[$_] -eq -1 })
        if ($duplicates.Count) { throw "Task sheet '$($sheet.Name)' has duplicate columns: $($duplicates -join ', ')." }

        $id = [string]$sheet.Name
        if ($id -match '^(?i:SOL)\s*(\d+)(?:\b|[-_ ])') { $id = 'SOL' + $Matches[1] }
        $specialCategory = switch ($id) { 'SOL2' { 'SCOPE' } 'SOL3' { 'TYPE2' } 'SOL4' { 'TYPE2' } default { $null } }
        if ($specialCategory -and -not $headers.Contains($specialCategory)) {
            throw "Task sheet '$($sheet.Name)' is missing required column $specialCategory for $id."
        }
        $categoryField = $null
        if ($id -eq 'SOL2' -and $headers.Contains('SCOPE')) { $categoryField = 'SCOPE' }
        elseif ($id -in @('SOL3', 'SOL4') -and $headers.Contains('TYPE2')) { $categoryField = 'TYPE2' }
        else {
            foreach ($option in @('CATEGORY', 'SCOPE', 'TYPE2')) {
                if ($headers.Contains($option)) { $categoryField = $option; break }
            }
        }
        $categoryLabel = switch ($id) {
            'SOL2' { 'Structure' }
            'SOL3' { 'Level' }
            'SOL4' { '2D / 3D' }
            default { 'Category' }
        }
        if (-not $projectLookup.ContainsKey($id)) {
            $project = [ordered]@{ id = $id; label = $id; categoryLabel = $categoryLabel }
            $projects.Add($project)
            $projectLookup[$id] = $project
        }

        $detailsColumn = $headers['DETAILS']
        $firstDataRow = $candidate.row + 1
        $totalRow = if ($candidate.table -and $candidate.table.ShowTotals) { $candidate.table.TotalsRowRange.Row } else { -1 }
        for ($row = $firstDataRow; $row -le $lastRow; $row++) {
            if ($row -eq $totalRow) { continue }
            $detail = $sheet.Cells.Item($row, $detailsColumn).Value2
            if ([string]::IsNullOrWhiteSpace([string]$detail)) { continue }
            $fields = [ordered]@{}
            $errors = [System.Collections.Generic.List[string]]::new()
            foreach ($key in $headers.Keys) {
                $cell = $sheet.Cells.Item($row, $headers[$key])
                $value = $cell.Value2
                if ($null -ne $value -and ($value -is [double] -or $value -is [int]) -and $value -le -2146820000) {
                    $value = [string]$cell.Text
                    $errors.Add("$key`: $value")
                } elseif ($key -in $dateFields -and $null -ne $value -and $value -is [double]) {
                    if ($value -ge 43831 -and $value -le 109573) {
                        $value = [datetime]::FromOADate($value).ToString('yyyy-MM-dd')
                    } else {
                        $errors.Add("$key`: invalid date")
                        $value = $null
                    }
                }
                $fields[$key] = $value
            }
            $category = if ($categoryField) { [string]$fields[$categoryField] } else { '' }
            $tasks.Add([ordered]@{
                solution = $id
                sheet = $sheet.Name
                row = $row
                category = $category
                fields = $fields
                errors = @($errors.ToArray())
            })
        }
    }
    if ($projects.Count -eq 0 -or $tasks.Count -eq 0) { throw 'No project task data found. Refusing to replace existing portal data.' }
    $book.Close($false)
    $book = $null
    $after = Get-FileHash -LiteralPath $source -Algorithm SHA256
    if ($before.Hash -ne $after.Hash) { throw 'Workbook changed during refresh. Save it and refresh again.' }
    $data = [ordered]@{
        source = 'master-project-plan.xlsx'
        sourceModified = $sourceModified
        refreshedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        sourceHash = $before.Hash
        projects = @($projects.ToArray())
        tasks = @($tasks.ToArray())
    }
    $json = $data | ConvertTo-Json -Depth 8 -Compress
    [System.IO.File]::WriteAllText($temporary, "window.PORTAL_DATA = $json;`r`n", [System.Text.UTF8Encoding]::new($false))
    & $node (Join-Path $directory 'refresh-resource-snapshot.cjs') $temporary $resourceTemporary
    if ($LASTEXITCODE -ne 0) { throw 'Resource snapshot generation failed. Existing snapshots have not been replaced.' }
    Move-Item -LiteralPath $temporary -Destination $destination -Force
    Move-Item -LiteralPath $resourceTemporary -Destination $resourceDestination -Force
    Write-Host "Refreshed $($tasks.Count) tasks across $($projects.Count) projects from $source."
    Write-Host 'Both portal-data.js and resource-data.js are updated. Reload index.html in your browser.'
    Write-Host 'Review the generated data, then commit and push the approved snapshots to update GitHub Pages.'
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary }
    if (Test-Path -LiteralPath $resourceTemporary) { Remove-Item -LiteralPath $resourceTemporary }
}
