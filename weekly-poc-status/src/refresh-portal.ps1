param([switch]$SkipPublish)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -lt 6) {
    Import-Module "$PSHOME\Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1"
}
$directory = $PSScriptRoot
$tempDirectory = Join-Path $directory 'temp'
$source = Join-Path (Split-Path -Parent $directory) 'master-project-plan.xlsx'
$structureSource = Join-Path (Split-Path -Parent $directory) 'structure-progress.xlsx'
$checkpointDirectory = Join-Path (Split-Path -Parent $directory) 'checkpoints'
$retroDirectory = Join-Path $directory 'retro'
$destination = Join-Path $directory 'portal-data.js'
$temporary = Join-Path $tempDirectory ('portal-data.' + [guid]::NewGuid().ToString('N') + '.tmp')
$structureDestination = Join-Path $directory 'structure-data.js'
$structureTemporary = Join-Path $tempDirectory ('structure-data.' + [guid]::NewGuid().ToString('N') + '.tmp')
$staging = Join-Path $tempDirectory ('.retro-refresh-' + [guid]::NewGuid().ToString('N'))
$required = @('TYPE', 'DETAILS', 'STATUS', 'PROGRESS', 'PLAN START', 'PLAN END', 'ACTUAL START', 'ACTUAL END')
$dateFields = @('PLAN START', 'PLAN END', 'ACTUAL START', 'ACTUAL END', 'PROJECTED END')
$helperSheets = @('Weekly Plans', 'Weekly Actuals', 'Task Data', 'Weekly Calc', 'Milestones')
$excel = $null
$guard = $null
$refreshStopwatch = [Diagnostics.Stopwatch]::StartNew()
$refreshPercent = 0

function Write-RefreshStep([string]$message, [int]$percent = -1) {
    if ($percent -ge 0) { $script:refreshPercent = [Math]::Max($script:refreshPercent, [Math]::Min(100, $percent)) }
    $filled = [int][Math]::Floor($script:refreshPercent / 5)
    $bar = ('#' * $filled) + ('-' * (20 - $filled))
    Write-Host ("[{0:yyyy-MM-dd HH:mm:ss}] [{1:hh\:mm\:ss}] [{2}] {3,3}% {4}" -f (Get-Date), $refreshStopwatch.Elapsed, $bar, $script:refreshPercent, $message)
}

function Publish-PortalSnapshots {
    $repository = Split-Path -Parent (Split-Path -Parent $directory)
    $paths = @('weekly-poc-status/master-project-plan.xlsx', 'weekly-poc-status/src/portal-data.js', 'weekly-poc-status/src/structure-data.js', 'weekly-poc-status/src/retro')
    $git = (Get-Command git -CommandType Application -ErrorAction Stop).Source
    & $git -C $repository rev-parse --show-toplevel | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'Cannot publish: refresh directory is not a Git repository.' }
    & $git -C $repository rev-parse --abbrev-ref --symbolic-full-name '@{upstream}' | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'Cannot publish: current branch needs a configured upstream.' }
    Write-RefreshStep 'Staging master workbook and generated portal snapshots.' 96
    & $git -C $repository add -- $paths
    if ($LASTEXITCODE -ne 0) { throw 'Git staging failed. Snapshots have not been committed or pushed.' }
    & $git -C $repository diff --cached --quiet -- $paths
    $diffExit = $LASTEXITCODE
    if ($diffExit -eq 1) {
        Write-RefreshStep 'Committing master workbook and generated snapshots: data refresh' 97
        & $git -C $repository commit --only -m 'data refresh' -m 'Co-authored-by: Copilot <223556219+Copilot@users.noreply.github.com>' -- $paths | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'Git commit failed. Snapshots have not been pushed.' }
    } elseif ($diffExit -eq 0) {
        Write-RefreshStep 'No workbook or snapshot changes to commit.'
    } else {
        throw 'Git snapshot diff failed. Snapshots have not been pushed.'
    }
    Write-RefreshStep 'Pushing current branch to its configured upstream.' 98
    & $git -C $repository push | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'Git push failed. Any data refresh commit remains local; resolve the Git error and retry.' }
    Write-RefreshStep 'Git push completed.'
}

function Read-WorksheetData($sheet) {
    # SpecialCells includes filtered and hidden cells without counting formatting-only cells.
    $used = $sheet.UsedRange
    $expectedCount = $sheet.Application.WorksheetFunction.CountA($used)
    if ($expectedCount -eq 0) { return $null }
    $lastRow = 0
    $lastColumn = 0
    $foundCount = 0
    foreach ($cellType in @(2, -4123)) {
        try {
            $cells = $used.SpecialCells($cellType)
        } catch [System.Runtime.InteropServices.COMException] {
            if ($_.Exception.HResult -ne -2146827284) { throw }
            continue
        }
        $foundCount += $cells.CountLarge
        foreach ($area in $cells.Areas) {
            $lastRow = [Math]::Max($lastRow, $area.Row + $area.Rows.Count - 1)
            $lastColumn = [Math]::Max($lastColumn, $area.Column + $area.Columns.Count - 1)
        }
    }
    if ($foundCount -ne $expectedCount) {
        throw "Cannot determine all populated cells in worksheet '$($sheet.Name)'."
    }
    $values = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($lastRow, $lastColumn)).Value2
    if ($values -isnot [array]) {
        $single = New-Object 'object[,]' 2, 2
        $single[1, 1] = $values
        $values = $single
    }
    return @{ values = $values; lastRow = $lastRow; lastColumn = $lastColumn }
}

function Get-Headers($values, [int]$row, [int]$firstColumn, [int]$lastColumn) {
    $result = [ordered]@{}
    for ($column = $firstColumn; $column -le $lastColumn; $column++) {
        $name = ([string]$values[$row, $column]).Trim().ToUpperInvariant()
        if ($name -in @('CHECKER STATUS', 'EFFORTS', 'COMPLEXITY')) { continue }
        if ($name -eq 'DEV STATUS') { $name = 'STATUS' }
        if ($name) {
            if ($result.Contains($name)) {
                if ($name -in ($required + @('TASK', 'ASSIGNEE', 'CATEGORY', 'SCOPE', 'TYPE2'))) { $result[$name] = -1 }
            } else { $result[$name] = $column }
        }
    }
    return $result
}

function Get-TaskFields($sheet, $values, [int]$row, $headers, [bool]$date1904) {
    $fields = [ordered]@{}
    $errors = [System.Collections.Generic.List[string]]::new()
    foreach ($key in $headers.Keys) {
        $value = $values[$row, $headers[$key]]
        if ($value -is [Runtime.InteropServices.ErrorWrapper] -or
            ($null -ne $value -and ($value -is [double] -or $value -is [int]) -and $value -le -2146820000)) {
            $cell = $sheet.Cells.Item($row, $headers[$key])
            $value = [string]$cell.Text
            $errors.Add("$key`: $value")
        } elseif ($key -in $dateFields -and $null -ne $value -and $value -is [double]) {
            $serial = $value + $(if ($date1904) { 1462 } else { 0 })
            if ($serial -ge 43831 -and $serial -le 109573) {
                $value = [datetime]::FromOADate($serial).ToString('yyyy-MM-dd')
            } else {
                $errors.Add("$key`: invalid date")
                $value = $null
            }
        }
        $fields[$key] = $value
    }
    return @{ fields = $fields; errors = @($errors.ToArray()) }
}

function Get-WorkbookCalculationMode([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $entry = $zip.GetEntry('xl/workbook.xml')
        if (-not $entry) { throw 'Master workbook is missing xl/workbook.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
        $ns.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $node = $xml.SelectSingleNode('/x:workbook/x:calcPr', $ns)
        $mode = if ($node) { $node.GetAttribute('calcMode') } else { '' }
        switch ($mode) {
            '' { return -4105 }
            'auto' { return -4105 }
            'manual' { return -4135 }
            'autoNoTable' { return 2 }
            default { throw "Unsupported workbook calculation mode: $mode" }
        }
    } finally { $zip.Dispose() }
}

function Get-Milestones($book, [bool]$date1904) {
    $sheets = @($book.Worksheets | Where-Object { $_.Name -ieq 'Milestones' })
    if ($sheets.Count -ne 1) { throw "Master workbook needs a 'Milestones' worksheet." }
    $sheet = $sheets[0]
    $data = Read-WorksheetData $sheet
    $columns = @('SOLUTION', 'ID', 'DATE', 'SCOPE', 'CATEGORIES')
    if (-not $data -or $data.lastColumn -lt $columns.Count) {
        throw "Milestones worksheet needs headers: $($columns -join ', ')."
    }
    for ($column = 1; $column -le $columns.Count; $column++) {
        if (([string]$data.values[1, $column]).Trim().ToUpperInvariant() -ne $columns[$column - 1]) {
            throw "Milestones worksheet needs headers in this order: $($columns -join ', ')."
        }
    }
    $milestones = [System.Collections.Generic.List[object]]::new()
    for ($row = 2; $row -le $data.lastRow; $row++) {
        $values = @(1..5 | ForEach-Object { $data.values[$row, $_] })
        if (@($values | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -eq 0) { continue }
        foreach ($index in @(0, 1)) {
            if ($values[$index] -isnot [string] -or [string]::IsNullOrWhiteSpace($values[$index])) {
                throw "Milestones row $row needs a valid solution and ID."
            }
        }
        if ($null -ne $values[3] -and $values[3] -isnot [string]) {
            throw "Milestones row $row scope must be text."
        }
        $value = $values[2]
        $target = [datetime]::MinValue
        $maxSerial = 2958465 - $(if ($date1904) { 1462 } else { 0 })
        if (($value -is [double] -or $value -is [int]) -and $value -ge 1 -and $value -le $maxSerial) {
            $target = [datetime]::FromOADate([double]$value + $(if ($date1904) { 1462 } else { 0 }))
        } elseif ($value -isnot [string] -or -not [datetime]::TryParseExact($value.Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$target)) {
            throw "Milestones row $row has an invalid date; use an Excel date or YYYY-MM-DD."
        }
        $categoryValue = $values[4]
        if ($null -ne $categoryValue -and $categoryValue -isnot [string]) {
            throw "Milestones row $row categories must be comma-separated text."
        }
        $categories = $null
        if (-not [string]::IsNullOrWhiteSpace($categoryValue)) {
            $categories = @($categoryValue.Split(',') | ForEach-Object { $_.Trim().ToLowerInvariant() })
            if (@($categories | Where-Object { -not $_ }).Count) {
                throw "Milestones row $row contains an empty category."
            }
        }
        $milestones.Add([ordered]@{
            solution = $values[0].Trim()
            id = $values[1].Trim()
            date = $target.ToString('yyyy-MM-dd')
            scope = ([string]$values[3]).Trim()
            categories = $categories
        })
    }
    return ,@($milestones.ToArray())
}

function Get-TestingMilestone($milestones, [string]$solution, [string]$category, [string]$notes) {
    $solutionMilestones = @($milestones | Where-Object { $_.solution -ieq $solution })
    if ($notes -match '(?i)\bMilestone:\s*(\S+)') {
        $id = $Matches[1].TrimEnd('.', ',', ';')
        $matchingMilestones = @($solutionMilestones | Where-Object { $_.id -ieq $id })
        if ($matchingMilestones.Count -ne 1) { throw "Testing task references unknown or ambiguous milestone '$id' for $solution." }
        return $matchingMilestones[0]
    }
    return @($solutionMilestones | Where-Object {
        $null -eq $_.categories -or $_.categories -contains $category.Trim().ToLowerInvariant()
    } | Sort-Object date | Select-Object -First 1)
}

function Get-WorkbookData([string]$source, [string]$checkpointDate, [bool]$recalculate, [bool]$reschedule, [int]$progressStart = 40, [int]$progressEnd = 90) {
    $book = $null
    $stagedMaster = $null
    try {
    if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "Workbook not found: $source" }
    Write-RefreshStep "Reading workbook metadata: $source" $progressStart
    $beforeInfo = Get-Item -LiteralPath $source
    $before = Get-FileHash -LiteralPath $source -Algorithm SHA256
    $sourceModified = $beforeInfo.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    $calculationMode = if ($reschedule) { Get-WorkbookCalculationMode $source } else { -4135 }
    $openSource = $source
    if ($reschedule) {
        $stagedMaster = Join-Path $tempDirectory ('.portal-refresh-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        Write-RefreshStep 'Creating isolated master workbook working copy.'
        Copy-Item -LiteralPath $source -Destination $stagedMaster
        if ($before.Hash -ne (Get-FileHash -LiteralPath $stagedMaster -Algorithm SHA256).Hash -or
            $before.Hash -ne (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash) {
            throw 'Master workbook changed while preparing the working copy. Save it and refresh again.'
        }
        $openSource = $stagedMaster
    }
    Write-RefreshStep "Opening Excel workbook: $(if ($reschedule) { 'master working copy (editable)' } elseif ($checkpointDate) { "checkpoint $checkpointDate (read-only)" } else { 'read-only' })"
    $book = $excel.Workbooks.Open($openSource, 0, (-not $reschedule))
    $date1904 = [bool]$book.Date1904
    Write-RefreshStep "Opened Excel workbook: $([IO.Path]::GetFileName($source))"
    if ($reschedule -and $book.ReadOnly) { throw 'Working copy opened read-only; refresh cannot save changes.' }
    if (-not $reschedule -and -not $book.ReadOnly) { throw 'Workbook did not open read-only.' }
    if ($reschedule) {
        $openedInfo = Get-Item -LiteralPath $source
        if ($beforeInfo.LastWriteTimeUtc -ne $openedInfo.LastWriteTimeUtc -or $beforeInfo.Length -ne $openedInfo.Length) {
            throw 'Master workbook changed while opening. Save it and refresh again.'
        }
    }
    if ($recalculate) {
        Write-RefreshStep "Calculating workbook formulas: $([IO.Path]::GetFileName($source))"
        $excel.CalculateFull()
        Write-RefreshStep "Finished calculating workbook formulas: $([IO.Path]::GetFileName($source))"
    }
    $milestones = @()
    if ($reschedule) { $milestones = Get-Milestones $book $date1904 }
    $tasks = [System.Collections.Generic.List[object]]::new()
    $projects = [System.Collections.Generic.List[object]]::new()
    $projectLookup = @{}
    $sheetInfo = @{}
    $changes = [System.Collections.Generic.List[object]]::new()
    $today = (Get-Date).Date
    $monday = $today.AddDays(-(([int]$today.DayOfWeek + 6) % 7))
    $friday = $monday.AddDays(4)
    $sheetIndex = 0
    $sheetCount = $book.Worksheets.Count
    $scanStart = $progressStart + [int](($progressEnd - $progressStart) * 0.25)
    $scanSpan = ($progressEnd - $progressStart) * 0.5

    foreach ($sheet in $book.Worksheets) {
        $sheetIndex++
        $sheetProgress = $scanStart + [int]($scanSpan * ($sheetIndex - 1) / $sheetCount)
        Write-RefreshStep "Reading worksheet '$($sheet.Name)' in $([IO.Path]::GetFileName($source))." $sheetProgress
        if ($sheet.Name -in $helperSheets) { continue }
        $sheetData = Read-WorksheetData $sheet
        if (-not $sheetData) { continue }
        $values = $sheetData.values
        $lastRow = $sheetData.lastRow
        $lastColumn = $sheetData.lastColumn
        Write-RefreshStep "Read '$($sheet.Name)' in one batch: $lastRow content row(s), $lastColumn column(s); formatting-only rows ignored."
        $candidate = $null
        $namedTaskSheet = $sheet.Name -match '(?i)tasks?$'
        foreach ($table in $sheet.ListObjects) {
            $tableHeaders = Get-Headers $values $table.HeaderRowRange.Row $table.Range.Column ($table.Range.Column + $table.Range.Columns.Count - 1)
            $hits = @($required | Where-Object { $tableHeaders.Contains($_) }).Count
            if ($table.Name -match '(?i)tasks?$' -or $hits -ge 3) {
                if ($candidate) { throw "Sheet '$($sheet.Name)' has multiple task tables; use one task table per project sheet." }
                $candidate = @{ headers = $tableHeaders; row = $table.HeaderRowRange.Row; table = $table }
            }
        }
        if (-not $candidate) {
            $headerStart = $sheet.UsedRange.Row
            for ($row = $headerStart; $row -le [Math]::Min($lastRow, $headerStart + 19); $row++) {
                $rowHeaders = Get-Headers $values $row 1 $lastColumn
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
        if ($headers.Contains('TASK') -or ($headers.Contains('ASSIGNEE') -and -not $headers.Contains('PROD ASSIGNEE'))) {
            $missing += @('TASK', 'ASSIGNEE', 'SCOPE' | Where-Object { -not $headers.Contains($_) })
        }
        if ($missing.Count) { throw "Task sheet '$($sheet.Name)' is missing required columns: $($missing -join ', ')." }
        $duplicates = @($headers.Keys | Where-Object { $headers[$_] -eq -1 })
        if ($duplicates.Count) { throw "Task sheet '$($sheet.Name)' has duplicate columns: $($duplicates -join ', ')." }

        $id = [string]$sheet.Name
        if ($id -match '^(?i:SOL)\s*(\d+)(?:\b|[-_ ])') { $id = 'SOL' + $Matches[1] }
        $typeCategory = if ($headers.Contains('TASK')) { 'TYPE' } else { 'TYPE2' }
        $specialCategory = switch ($id) { 'SOL2' { 'SCOPE' } 'SOL3' { $typeCategory } 'SOL4' { $typeCategory } default { $null } }
        if ($specialCategory -and -not $headers.Contains($specialCategory)) {
            throw "Task sheet '$($sheet.Name)' is missing required column $specialCategory for $id."
        }
        $categoryField = $null
        if ($id -eq 'SOL2' -and $headers.Contains('SCOPE')) { $categoryField = 'SCOPE' }
        elseif ($id -in @('SOL3', 'SOL4') -and $headers.Contains($typeCategory)) { $categoryField = $typeCategory }
        else {
            foreach ($option in @('CATEGORY', 'SCOPE', 'TYPE2')) {
                if ($headers.Contains($option)) { $categoryField = $option; break }
            }
        }
        $sheetInfo[$sheet.Name] = @{ sheet = $sheet; headers = $headers; categoryField = $categoryField }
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
            $processed = $row - $firstDataRow + 1
            $rowCount = $lastRow - $firstDataRow + 1
            if ($processed -eq 1 -or $processed % 25 -eq 0 -or $row -eq $lastRow) {
                $percent = $scanStart + [int]($scanSpan * (($sheetIndex - 1) + $processed / $rowCount) / $sheetCount)
                Write-RefreshStep "Scanning '$($sheet.Name)': $processed/$rowCount rows ($([int](100 * $processed / $rowCount))% of worksheet)." $percent
            }
            if ($row -eq $totalRow) { continue }
            $detail = $values[$row, $detailsColumn]
            if ([string]::IsNullOrWhiteSpace([string]$detail)) { continue }
            $read = Get-TaskFields $sheet $values $row $headers $date1904
            $fields = $read.fields
            $category = if ($categoryField) { [string]$fields[$categoryField] } else { '' }
            if ($reschedule -and ([string]$fields['STATUS']).Trim() -ine 'DONE') {
                $value = $values[$row, $headers['PLAN END']]
                if ($null -ne $value -and -not [string]::IsNullOrWhiteSpace([string]$value)) {
                    if ($read.errors | Where-Object { $_ -like 'STATUS:*' }) {
                        throw "Cannot reschedule '$($sheet.Name)' row $row because STATUS has an Excel error."
                    }
                    $plannedEnd = [datetime]::MinValue
                    $maxSerial = 2958465 - $(if ($date1904) { 1462 } else { 0 })
                    if (($value -is [double] -or $value -is [int]) -and $value -ge 1 -and $value -le $maxSerial) {
                        $serial = [double]$value + $(if ($date1904) { 1462 } else { 0 })
                        $plannedEnd = [datetime]::FromOADate($serial).Date
                    } elseif ($value -is [string] -and [datetime]::TryParseExact($value.Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$plannedEnd)) {
                        $plannedEnd = $plannedEnd.Date
                    } else {
                        Write-Warning "Cannot evaluate PLAN END in '$($sheet.Name)' row $row; the value is not a valid date."
                    }
                    if ($plannedEnd -ne [datetime]::MinValue -and $plannedEnd -le $monday) {
                        if ($id -ne 'SOL2' -and [string]$detail -match '(?i)\b(?:test(?:s|ing|ed)?|validat(?:e|es|ed|ing|ion))\b') {
                            $milestone = Get-TestingMilestone $milestones $id $category ([string]$fields['NOTES'])
                            if (-not $milestone) {
                                Write-Warning "Cannot reschedule testing task '$($sheet.Name)' row ${row}: no applicable milestone. Planned end remains unchanged."
                            } else {
                                $deadline = [datetime]::ParseExact($milestone.date, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
                                if ($friday -gt $deadline) {
                                    Write-Warning "Cannot reschedule testing task '$($sheet.Name)' row $row past milestone $($milestone.id) ($($milestone.date)). Planned end remains unchanged."
                                } else {
                                    $changes.Add($sheet.Cells.Item($row, $headers['PLAN END']))
                                }
                            }
                        } else {
                            $changes.Add($sheet.Cells.Item($row, $headers['PLAN END']))
                        }
                    }
                }
            }
            $tasks.Add([ordered]@{
                solution = $id
                sheet = $sheet.Name
                row = $row
                category = $category
                fields = $fields
                errors = @($read.errors)
            })
        }
    }
    if ($projects.Count -eq 0 -or $tasks.Count -eq 0) { throw 'No project task data found. Refusing to replace existing portal data.' }
    if ($changes.Count) {
        Write-RefreshStep "Recalculating after rescheduling $($changes.Count) task(s)." ($progressEnd - 10)
        $fridaySerial = $friday.ToOADate() - $(if ($date1904) { 1462 } else { 0 })
        foreach ($cell in $changes) { $cell.Value2 = $fridaySerial }
        $excel.CalculateFull()
        $excel.Calculation = $calculationMode
        Write-RefreshStep 'Finished recalculating rescheduled tasks.'
        foreach ($info in $sheetInfo.Values) { $info.values = (Read-WorksheetData $info.sheet).values }
        foreach ($task in $tasks) {
            $info = $sheetInfo[$task.sheet]
            $read = Get-TaskFields $info.sheet $info.values $task.row $info.headers $date1904
            $task.fields = $read.fields
            $task.errors = @($read.errors)
            $task.category = if ($info.categoryField) { [string]$read.fields[$info.categoryField] } else { '' }
        }
    }
    $data = [ordered]@{
        source = [System.IO.Path]::GetFileName($source)
        sourceModified = $sourceModified
        refreshedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        sourceHash = $before.Hash
        projects = @($projects.ToArray())
        tasks = @($tasks.ToArray())
    }
    if ($reschedule) { $data['milestones'] = Get-Milestones $book $date1904 }
    if ($changes.Count) {
        $json = $data | ConvertTo-Json -Depth 8 -Compress
        [IO.File]::WriteAllText($temporary, "window.PORTAL_DATA = $json;`r`n", [Text.UTF8Encoding]::new($false))
        $backupDirectory = Join-Path (Split-Path -Parent $source) 'backups'
        if (-not (Test-Path -LiteralPath $backupDirectory -PathType Container)) { New-Item -ItemType Directory -Path $backupDirectory | Out-Null }
        $backup = Join-Path $backupDirectory ("master-project-plan-before-refresh-{0}-{1}.xlsx" -f (Get-Date -Format 'yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N'))
        $book.Save()
        $book.Close($false)
        $book = $null
        $lock = [IO.File]::Open($source, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::Read -bor [IO.FileShare]::Delete))
        try {
            if ((Get-FileHash -InputStream $lock -Algorithm SHA256).Hash -ne $before.Hash) {
                throw 'Master workbook changed during refresh. Save it and refresh again.'
            }
            [IO.File]::Replace($stagedMaster, $source, $backup)
        } finally { $lock.Dispose() }
        if ((Get-FileHash -LiteralPath $backup -Algorithm SHA256).Hash -ne $before.Hash) {
            throw "Backup verification failed: $backup"
        }
        Write-Host "Rescheduled $($changes.Count) unfinished task(s) to $($friday.ToString('yyyy-MM-dd')). Backup: $backup"
    }
    if ($book) {
        $book.Close($false)
        $book = $null
    }
    $after = Get-FileHash -LiteralPath $source -Algorithm SHA256
    if (-not $changes.Count -and $before.Hash -ne $after.Hash) { throw 'Workbook changed during refresh. Save it and refresh again.' }
    $data.sourceHash = $after.Hash
    $data.sourceModified = (Get-Item -LiteralPath $source).LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    if ($checkpointDate) { $data['asOfDate'] = $checkpointDate }
    Write-RefreshStep "Finished workbook: $([IO.Path]::GetFileName($source)); $($tasks.Count) tasks." $progressEnd
    return $data
    } finally {
        if ($book) { $book.Close($false) }
        if ($stagedMaster -and (Test-Path -LiteralPath $stagedMaster)) { Remove-Item -LiteralPath $stagedMaster }
    }
}

function Get-CheckpointDate([string]$value) {
    $parsed = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($value, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
        throw "Invalid checkpoint date '$value'; use a valid YYYY-MM-DD date."
    }
    return $parsed.ToString('yyyy-MM-dd')
}

function Prepare-HistorySnapshots([string]$historyPath, [string]$staging, [string]$destination, [datetime]$today) {
    if (-not (Test-Path -LiteralPath $historyPath -PathType Leaf)) {
        if ((Test-Path -LiteralPath $destination -PathType Leaf) -and
            [IO.File]::ReadAllText($destination) -match '"historyRequired"\s*:\s*true') {
            throw 'The historical baseline is missing; restore history.js before refreshing.'
        }
        return $false
    }
    $text = [IO.File]::ReadAllText($historyPath)
    if ($text -notmatch '^\s*window\.PORTAL_HISTORY\s*=\s*([\s\S]*?)\s*;\s*$') { throw 'Invalid historical baseline file.' }
    $history = $Matches[1] | ConvertFrom-Json
    if (-not ($history.periods -is [array]) -or $history.periods.Count -eq 0) { throw 'Historical baseline has no periods.' }
    $lastBefore = ''
    foreach ($period in $history.periods) {
        $before = Get-CheckpointDate ([string]$period.before)
        $beforeDate = [datetime]::ParseExact($before, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
        if ($beforeDate.DayOfWeek -ne [DayOfWeek]::Monday -or ($lastBefore -and $before -le $lastBefore) -or
            -not ($period.tasks -is [array]) -or $period.tasks.Count -eq 0) {
            throw 'Historical baseline periods must have ordered Monday boundaries and tasks.'
        }
        if ($period.mode -eq 'fixed') { $null = Get-CheckpointDate ([string]$period.asOfDate) }
        elseif ($period.mode -ne 'week-end') { throw 'Historical baseline has an invalid calculation mode.' }
        $lastBefore = $before
    }
    $monday = $today.Date.AddDays(-(([int]$today.DayOfWeek + 6) % 7)).ToString('yyyy-MM-dd')
    if ($lastBefore -gt $monday) { throw 'Historical baseline extends into a future reporting week.' }
    if ($lastBefore -lt $monday) {
        if (-not (Test-Path -LiteralPath $destination -PathType Leaf)) { throw 'Cannot preserve completed weeks without the previous portal snapshot.' }
        $previousText = [IO.File]::ReadAllText($destination)
        if ($previousText -notmatch '^\s*window\.PORTAL_DATA\s*=\s*([\s\S]*?)\s*;\s*$') { throw 'Cannot preserve completed weeks: previous portal snapshot is invalid.' }
        $previous = $Matches[1] | ConvertFrom-Json
        if (-not ($previous.tasks -is [array]) -or $previous.tasks.Count -eq 0) { throw 'Cannot preserve completed weeks: previous portal snapshot has no tasks.' }
        $period = [pscustomobject]@{ before = $monday; mode = 'week-end'; tasks = @($previous.tasks) }
        $history.periods = @($history.periods) + @($period)
        $json = ConvertTo-Json -InputObject $history -Depth 10 -Compress
        [IO.File]::WriteAllText((Join-Path $staging 'history.js'), "window.PORTAL_HISTORY = $json;`r`n", [Text.UTF8Encoding]::new($false))
    }
    return $true
}

function Get-StructureData([string]$source) {
    $book = $null
    try {
        if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "Structure workbook not found: $source" }
        Write-RefreshStep "Reading structure workbook metadata: $source"
        $before = Get-FileHash -LiteralPath $source -Algorithm SHA256
        $sourceModified = (Get-Item -LiteralPath $source).LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
        Write-RefreshStep 'Opening structure workbook read-only.'
        $book = $excel.Workbooks.Open($source, 0, $true)
        if (-not $book.ReadOnly) { throw 'Structure workbook did not open read-only.' }
        Write-RefreshStep 'Opened structure workbook; calculating formulas.'
        $excel.CalculateFull()
        Write-RefreshStep 'Finished calculating structure workbook.'
        $candidate = $null
        foreach ($sheet in $book.Worksheets) {
            Write-RefreshStep "Scanning structure worksheet '$($sheet.Name)'."
            foreach ($table in $sheet.ListObjects) {
                if ($table.ListColumns.Count -ge 3 -and
                    ([string]$table.HeaderRowRange.Cells.Item(1, 1).Value2).Trim() -ieq 'Tasks' -and
                    ([string]$table.HeaderRowRange.Cells.Item(1, 2).Value2).Trim() -ieq 'Stage') {
                    if ($candidate) { throw 'Structure workbook has multiple tables beginning with Tasks and Stage.' }
                    $candidate = $table
                }
            }
        }
        if (-not $candidate) { throw 'Structure workbook needs a table beginning with Tasks, Stage and at least one structure column.' }
        $names = [System.Collections.Generic.List[string]]::new()
        $seen = @{}
        for ($col = 3; $col -le $candidate.ListColumns.Count; $col++) {
            $name = ([string]$candidate.HeaderRowRange.Cells.Item(1, $col).Value2).Trim()
            if (-not $name -or $seen.ContainsKey($name)) { throw "Structure table contains an empty or duplicate structure name: '$name'." }
            $seen[$name] = $true
            $names.Add($name)
        }
        $rows = [System.Collections.Generic.List[object]]::new()
        $taskCount = 0
        for ($row = 1; $row -le $candidate.ListRows.Count; $row++) {
            $cells = $candidate.ListRows.Item($row).Range
            $values = [System.Collections.Generic.List[object]]::new()
            for ($col = 1; $col -le $candidate.ListColumns.Count; $col++) {
                $cell = $cells.Cells.Item(1, $col)
                $value = $cell.Value2
                if ($null -ne $value -and ($value -is [double] -or $value -is [int]) -and $value -le -2146820000) {
                    throw "Structure table has an Excel error at $($cell.Address()): $($cell.Text)."
                }
                $values.Add($value)
            }
            $label = ([string]$values[0]).Trim()
            if (-not $label) {
                if (@($values | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count) {
                    throw "Structure table row $($cells.Row) has data but no task name."
                }
                continue
            }
            $contribution = $label -ieq 'Contribution'
            if (-not $contribution) { $taskCount++ }
            $rows.Add([ordered]@{ contribution = $contribution; cells = @($values.ToArray()) })
        }
        if (-not $taskCount) { throw 'Structure table has no task rows.' }
        $book.Close($false)
        $book = $null
        if ($before.Hash -ne (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash) { throw 'Structure workbook changed during refresh. Save it and refresh again.' }
        return [ordered]@{
            source = [IO.Path]::GetFileName($source)
            sourceModified = $sourceModified
            structures = @($names.ToArray())
            rows = @($rows.ToArray())
        }
    } finally {
        if ($book) { $book.Close($false) }
    }
}

try {
    Write-RefreshStep 'Starting portal refresh.'
    Write-RefreshStep "Master workbook: $source"
    Write-RefreshStep "Structure workbook: $structureSource"
    New-Item -ItemType Directory -Path $tempDirectory -Force | Out-Null
    New-Item -ItemType Directory -Path $staging | Out-Null
    Write-RefreshStep "Created refresh staging directory: $staging"
    $archiveDates = @{}
    if (Test-Path -LiteralPath $retroDirectory -PathType Container) {
        Write-RefreshStep 'Validating existing checkpoint snapshots.'
        foreach ($file in Get-ChildItem -LiteralPath $retroDirectory -File -Filter '*.js') {
            if ($file.Name -notmatch '^(\d{4}-\d{2}-\d{2})\.js$') { continue }
            $date = Get-CheckpointDate $Matches[1]
            $text = [System.IO.File]::ReadAllText($file.FullName)
            if ($text -notmatch '^\s*window\.PORTAL_RETRO_DATA\s*=\s*([\s\S]*?)\s*;\s*$') { throw "Invalid checkpoint snapshot: $($file.FullName)" }
            $existing = $Matches[1] | ConvertFrom-Json
            if ($existing.asOfDate -ne $date -or -not ($existing.tasks -is [array]) -or $existing.tasks.Count -eq 0) { throw "Checkpoint snapshot has invalid date or no tasks: $($file.FullName)" }
            $archiveDates[$date] = $true
        }
        Write-RefreshStep "Validated $($archiveDates.Count) existing checkpoint snapshot(s)."
    }
    $checkpointFiles = @()
    if (Test-Path -LiteralPath $checkpointDirectory -PathType Container) {
        $checkpointFiles = @(Get-ChildItem -LiteralPath $checkpointDirectory -File -Filter '*.xlsx' | Where-Object { $_.Name -notlike '~$*' })
    }
    $newCheckpoints = @(
        foreach ($file in $checkpointFiles) {
            if ($file.Name -notmatch '^master-project-plan-(\d{4}-\d{2}-\d{2})\.xlsx$') {
                throw "Invalid checkpoint filename '$($file.Name)'; use master-project-plan-YYYY-MM-DD.xlsx."
            }
            $date = Get-CheckpointDate $Matches[1]
            if (-not $archiveDates.ContainsKey($date)) {
                [pscustomobject]@{ file = $file; date = $date }
            }
        }
    )
    Write-RefreshStep "Found $($newCheckpoints.Count) new checkpoint workbook(s); existing checkpoints will not be regenerated."
    Write-RefreshStep 'Starting Microsoft Excel automation.'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.ScreenUpdating = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $guard = $excel.Workbooks.Add()
    $excel.Calculation = -4135
    Write-RefreshStep 'Microsoft Excel automation is ready (hidden, manual calculation).'
    $checkpointIndex = 0
    foreach ($checkpoint in $newCheckpoints) {
        $file = $checkpoint.file
        $date = $checkpoint.date
        Write-RefreshStep "Preparing checkpoint $date from $($file.Name)."
        $checkpointStart = 5 + [int](20 * $checkpointIndex / $newCheckpoints.Count)
        $checkpointIndex++
        $checkpointEnd = 5 + [int](20 * $checkpointIndex / $newCheckpoints.Count)
        $data = Get-WorkbookData $file.FullName $date $false $false $checkpointStart $checkpointEnd
        $json = $data | ConvertTo-Json -Depth 8 -Compress
        [System.IO.File]::WriteAllText((Join-Path $staging "$date.js"), "window.PORTAL_RETRO_DATA = $json;`r`n", [System.Text.UTF8Encoding]::new($false))
        $archiveDates[$date] = $true
        Write-RefreshStep "Prepared checkpoint $date with $($data.tasks.Count) tasks from saved workbook values."
    }
    $preserveHistory = Prepare-HistorySnapshots (Join-Path $retroDirectory 'history.js') $staging $destination (Get-Date)
    Write-RefreshStep 'Preparing structure progress snapshot.' 25
    $structureData = Get-StructureData $structureSource
    $structureJson = $structureData | ConvertTo-Json -Depth 8 -Compress
    [System.IO.File]::WriteAllText($structureTemporary, "window.STRUCTURE_PROGRESS = $structureJson;`r`n", [System.Text.UTF8Encoding]::new($false))
    Write-RefreshStep "Prepared structure snapshot with $($structureData.rows.Count) row(s)." 40
    Write-RefreshStep 'Preparing current portal snapshot.' 40
    $data = Get-WorkbookData $source '' $true $true
    if ($preserveHistory) { $data['historyRequired'] = $true }
    $json = $data | ConvertTo-Json -Depth 8 -Compress
    [System.IO.File]::WriteAllText($temporary, "window.PORTAL_DATA = $json;`r`n", [System.Text.UTF8Encoding]::new($false))
    Write-RefreshStep "Prepared current portal snapshot with $($data.tasks.Count) task(s)." 92
    $indexPath = Join-Path $retroDirectory 'index.js'
    $indexChanged = $newCheckpoints.Count -gt 0 -or -not (Test-Path -LiteralPath $indexPath -PathType Leaf)
    if (-not $indexChanged) {
        $indexText = [IO.File]::ReadAllText($indexPath)
        if ($indexText -notmatch '^\s*window\.PORTAL_RETRO_INDEX\s*=\s*([\s\S]*?)\s*;\s*$') {
            throw "Invalid checkpoint index: $indexPath"
        }
        $existingIndex = @($Matches[1] | ConvertFrom-Json)
        $indexChanged = ($existingIndex.Count -ne $archiveDates.Count) -or
            @($existingIndex | Where-Object { -not $archiveDates.ContainsKey([string]$_.date) }).Count -gt 0
    }
    if ($indexChanged) {
        $index = @($archiveDates.Keys | Sort-Object -Descending | ForEach-Object { [ordered]@{ date = $_ } })
        $indexJson = ConvertTo-Json -InputObject @($index) -Depth 4 -Compress
        [System.IO.File]::WriteAllText((Join-Path $staging 'index.js'), "window.PORTAL_RETRO_INDEX = $indexJson;`r`n", [System.Text.UTF8Encoding]::new($false))
    }
    Write-RefreshStep 'Publishing validated snapshots.' 95
    if (-not (Test-Path -LiteralPath $retroDirectory)) { New-Item -ItemType Directory -Path $retroDirectory | Out-Null }
    foreach ($file in Get-ChildItem -LiteralPath $staging -File -Filter '*.js' | Where-Object { $_.Name -ne 'index.js' }) {
        Move-Item -LiteralPath $file.FullName -Destination (Join-Path $retroDirectory $file.Name) -Force
    }
    Move-Item -LiteralPath $temporary -Destination $destination -Force
    Move-Item -LiteralPath $structureTemporary -Destination $structureDestination -Force
    if ($indexChanged) {
        Move-Item -LiteralPath (Join-Path $staging 'index.js') -Destination $indexPath -Force
    }
    Write-RefreshStep "Refreshed $($data.tasks.Count) tasks across $($data.projects.Count) projects from $source."
    Write-RefreshStep "Updated current snapshots and $($archiveDates.Count) available checkpoint(s)."
} finally {
    Write-RefreshStep 'Cleaning up Excel and refresh staging files.'
    if ($guard) { $guard.Close($false) }
    if ($excel) { $excel.Quit() }
    if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary }
    if (Test-Path -LiteralPath $structureTemporary) { Remove-Item -LiteralPath $structureTemporary }
    if (Test-Path -LiteralPath $staging) { Remove-Item -LiteralPath $staging -Recurse -Force }
    Write-RefreshStep 'Refresh cleanup complete.'
}
if (-not $SkipPublish) { Publish-PortalSnapshots }
Write-RefreshStep 'Portal refresh completed successfully.' 100
