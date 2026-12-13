$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -lt 6) {
    Import-Module "$PSHOME\Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1"
}
$directory = $PSScriptRoot
$source = Join-Path (Split-Path -Parent $directory) 'master-project-plan.xlsx'
$structureSource = Join-Path (Split-Path -Parent $directory) 'structure-progress.xlsx'
$checkpointDirectory = Join-Path (Split-Path -Parent $directory) 'checkpoints'
$retroDirectory = Join-Path $directory 'retro'
$destination = Join-Path $directory 'portal-data.js'
$temporary = Join-Path $directory ('portal-data.' + [guid]::NewGuid().ToString('N') + '.tmp')
$resourceDestination = Join-Path $directory 'resource-data.js'
$resourceTemporary = Join-Path $directory ('resource-data.' + [guid]::NewGuid().ToString('N') + '.tmp')
$structureDestination = Join-Path $directory 'structure-data.js'
$structureTemporary = Join-Path $directory ('structure-data.' + [guid]::NewGuid().ToString('N') + '.tmp')
$staging = Join-Path $directory ('.retro-refresh-' + [guid]::NewGuid().ToString('N'))
$required = @('TYPE', 'DETAILS', 'DEV STATUS', 'PROGRESS', 'PLAN START', 'PLAN END', 'PLANNED ELAPSED DAYS', 'ACTUAL START', 'ACTUAL END', 'OWN_TOOL', 'MCP', 'SKILLS', 'PROD ASSIGNEE', 'POC ASSIGNEE', 'EFFORTS')
$dateFields = @('PLAN START', 'PLAN END', 'ACTUAL START', 'ACTUAL END', 'PROJECTED END')
$helperSheets = @('Weekly Plans', 'Weekly Actuals', 'Task Data', 'Weekly Calc')
$excel = $null
$guard = $null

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

function Get-TaskFields($sheet, [int]$row, $headers) {
    $fields = [ordered]@{}
    $errors = [System.Collections.Generic.List[string]]::new()
    foreach ($key in $headers.Keys) {
        $cell = $sheet.Cells.Item($row, $headers[$key])
        $value = $cell.Value2
        if ($null -ne $value -and ($value -is [double] -or $value -is [int]) -and $value -le -2146820000) {
            $value = [string]$cell.Text
            $errors.Add("$key`: $value")
        } elseif ($key -in $dateFields -and $null -ne $value -and $value -is [double]) {
            $serial = $value + $(if ($sheet.Parent.Date1904) { 1462 } else { 0 })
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

function Get-WorkbookData([string]$source, [string]$checkpointDate, [bool]$recalculate, [bool]$reschedule) {
    $book = $null
    $stagedMaster = $null
    try {
    if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "Workbook not found: $source" }
    $beforeInfo = Get-Item -LiteralPath $source
    $before = Get-FileHash -LiteralPath $source -Algorithm SHA256
    $sourceModified = $beforeInfo.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    $calculationMode = if ($reschedule) { Get-WorkbookCalculationMode $source } else { -4135 }
    $openSource = $source
    if ($reschedule) {
        $stagedMaster = Join-Path (Split-Path -Parent $source) ('.portal-refresh-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        Copy-Item -LiteralPath $source -Destination $stagedMaster
        if ($before.Hash -ne (Get-FileHash -LiteralPath $stagedMaster -Algorithm SHA256).Hash -or
            $before.Hash -ne (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash) {
            throw 'Master workbook changed while preparing the working copy. Save it and refresh again.'
        }
        $openSource = $stagedMaster
    }
    $book = $excel.Workbooks.Open($openSource, 0, (-not $reschedule))
    if ($reschedule -and $book.ReadOnly) { throw 'Working copy opened read-only; refresh cannot save changes.' }
    if (-not $reschedule -and -not $book.ReadOnly) { throw 'Workbook did not open read-only.' }
    if ($reschedule) {
        $openedInfo = Get-Item -LiteralPath $source
        if ($beforeInfo.LastWriteTimeUtc -ne $openedInfo.LastWriteTimeUtc -or $beforeInfo.Length -ne $openedInfo.Length) {
            throw 'Master workbook changed while opening. Save it and refresh again.'
        }
    }
    if ($recalculate) { $excel.CalculateFullRebuild() }
    $tasks = [System.Collections.Generic.List[object]]::new()
    $projects = [System.Collections.Generic.List[object]]::new()
    $projectLookup = @{}
    $sheetInfo = @{}
    $changes = [System.Collections.Generic.List[object]]::new()
    $today = (Get-Date).Date
    $monday = $today.AddDays(-(([int]$today.DayOfWeek + 6) % 7))
    $friday = $monday.AddDays(4)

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
            if ($row -eq $totalRow) { continue }
            $detail = $sheet.Cells.Item($row, $detailsColumn).Value2
            if ([string]::IsNullOrWhiteSpace([string]$detail)) { continue }
            $read = Get-TaskFields $sheet $row $headers
            $fields = $read.fields
            if ($reschedule -and ([string]$fields['DEV STATUS']).Trim() -ine 'DONE') {
                $cell = $sheet.Cells.Item($row, $headers['PLAN END'])
                $value = $cell.Value2
                if ($null -ne $value -and -not [string]::IsNullOrWhiteSpace([string]$value)) {
                    if ($read.errors | Where-Object { $_ -like 'DEV STATUS:*' }) {
                        throw "Cannot reschedule '$($sheet.Name)' row $row because DEV STATUS has an Excel error."
                    }
                    $plannedEnd = [datetime]::MinValue
                    $maxSerial = 2958465 - $(if ($book.Date1904) { 1462 } else { 0 })
                    if (($value -is [double] -or $value -is [int]) -and $value -ge 1 -and $value -le $maxSerial) {
                        $serial = [double]$value + $(if ($book.Date1904) { 1462 } else { 0 })
                        $plannedEnd = [datetime]::FromOADate($serial).Date
                    } elseif ($value -is [string] -and [datetime]::TryParseExact($value.Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$plannedEnd)) {
                        $plannedEnd = $plannedEnd.Date
                    } else {
                        Write-Warning "Cannot evaluate PLAN END in '$($sheet.Name)' row $row; the value is not a valid date."
                    }
                    if ($plannedEnd -ne [datetime]::MinValue -and $plannedEnd -le $monday) {
                        $changes.Add($cell)
                    }
                }
            }
            $category = if ($categoryField) { [string]$fields[$categoryField] } else { '' }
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
        $fridaySerial = $friday.ToOADate() - $(if ($book.Date1904) { 1462 } else { 0 })
        foreach ($cell in $changes) { $cell.Value2 = $fridaySerial }
        $excel.CalculateFullRebuild()
        $excel.Calculation = $calculationMode
        foreach ($task in $tasks) {
            $info = $sheetInfo[$task.sheet]
            $read = Get-TaskFields $info.sheet $task.row $info.headers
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
    if ($changes.Count) {
        $json = $data | ConvertTo-Json -Depth 8 -Compress
        [IO.File]::WriteAllText($temporary, "window.PORTAL_DATA = $json;`r`n", [Text.UTF8Encoding]::new($false))
        & $node (Join-Path $directory 'refresh-resource-snapshot.cjs') $temporary $resourceTemporary | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'Resource snapshot validation failed. The master workbook has not been saved.' }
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

function Get-StructureData([string]$source) {
    $book = $null
    try {
        if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "Structure workbook not found: $source" }
        $before = Get-FileHash -LiteralPath $source -Algorithm SHA256
        $sourceModified = (Get-Item -LiteralPath $source).LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
        $book = $excel.Workbooks.Open($source, 0, $true)
        if (-not $book.ReadOnly) { throw 'Structure workbook did not open read-only.' }
        $excel.CalculateFullRebuild()
        $candidate = $null
        foreach ($sheet in $book.Worksheets) {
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
    $node = (Get-Command node -CommandType Application -ErrorAction Stop).Source
    New-Item -ItemType Directory -Path $staging | Out-Null
    $archiveDates = @{}
    if (Test-Path -LiteralPath $retroDirectory -PathType Container) {
        foreach ($file in Get-ChildItem -LiteralPath $retroDirectory -File -Filter '*.js') {
            if ($file.Name -notmatch '^(\d{4}-\d{2}-\d{2})\.js$') { continue }
            $date = Get-CheckpointDate $Matches[1]
            $text = [System.IO.File]::ReadAllText($file.FullName)
            if ($text -notmatch '^\s*window\.PORTAL_RETRO_DATA\s*=\s*([\s\S]*?)\s*;\s*$') { throw "Invalid checkpoint snapshot: $($file.FullName)" }
            $existing = $Matches[1] | ConvertFrom-Json
            if ($existing.asOfDate -ne $date -or -not ($existing.tasks -is [array]) -or $existing.tasks.Count -eq 0) { throw "Checkpoint snapshot has invalid date or no tasks: $($file.FullName)" }
            $archiveDates[$date] = $true
        }
    }
    $checkpointFiles = @()
    if (Test-Path -LiteralPath $checkpointDirectory -PathType Container) {
        $checkpointFiles = @(Get-ChildItem -LiteralPath $checkpointDirectory -File -Filter '*.xlsx' | Where-Object { $_.Name -notlike '~$*' })
    }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $guard = $excel.Workbooks.Add()
    $excel.Calculation = -4135
    foreach ($file in $checkpointFiles) {
        if ($file.Name -notmatch '^master-project-plan-(\d{4}-\d{2}-\d{2})\.xlsx$') {
            throw "Invalid checkpoint filename '$($file.Name)'; use master-project-plan-YYYY-MM-DD.xlsx."
        }
        $date = Get-CheckpointDate $Matches[1]
        $data = Get-WorkbookData $file.FullName $date $false $false
        $json = $data | ConvertTo-Json -Depth 8 -Compress
        [System.IO.File]::WriteAllText((Join-Path $staging "$date.js"), "window.PORTAL_RETRO_DATA = $json;`r`n", [System.Text.UTF8Encoding]::new($false))
        $archiveDates[$date] = $true
        Write-Host "Prepared checkpoint $date with $($data.tasks.Count) tasks from saved workbook values."
    }
    $structureData = Get-StructureData $structureSource
    $structureJson = $structureData | ConvertTo-Json -Depth 8 -Compress
    [System.IO.File]::WriteAllText($structureTemporary, "window.STRUCTURE_PROGRESS = $structureJson;`r`n", [System.Text.UTF8Encoding]::new($false))
    $data = Get-WorkbookData $source '' $true $true
    $json = $data | ConvertTo-Json -Depth 8 -Compress
    [System.IO.File]::WriteAllText($temporary, "window.PORTAL_DATA = $json;`r`n", [System.Text.UTF8Encoding]::new($false))
    if (-not (Test-Path -LiteralPath $resourceTemporary -PathType Leaf)) {
        & $node (Join-Path $directory 'refresh-resource-snapshot.cjs') $temporary $resourceTemporary
        if ($LASTEXITCODE -ne 0) { throw 'Resource snapshot generation failed. Existing snapshots have not been replaced.' }
    }
    $index = @($archiveDates.Keys | Sort-Object -Descending | ForEach-Object { [ordered]@{ date = $_ } })
    $indexJson = ConvertTo-Json -InputObject @($index) -Depth 4 -Compress
    [System.IO.File]::WriteAllText((Join-Path $staging 'index.js'), "window.PORTAL_RETRO_INDEX = $indexJson;`r`n", [System.Text.UTF8Encoding]::new($false))
    if (-not (Test-Path -LiteralPath $retroDirectory)) { New-Item -ItemType Directory -Path $retroDirectory | Out-Null }
    foreach ($file in Get-ChildItem -LiteralPath $staging -File -Filter '*.js' | Where-Object { $_.Name -ne 'index.js' }) {
        Move-Item -LiteralPath $file.FullName -Destination (Join-Path $retroDirectory $file.Name) -Force
    }
    Move-Item -LiteralPath $temporary -Destination $destination -Force
    Move-Item -LiteralPath $resourceTemporary -Destination $resourceDestination -Force
    Move-Item -LiteralPath $structureTemporary -Destination $structureDestination -Force
    Move-Item -LiteralPath (Join-Path $staging 'index.js') -Destination (Join-Path $retroDirectory 'index.js') -Force
    Write-Host "Refreshed $($data.tasks.Count) tasks across $($data.projects.Count) projects from $source."
    Write-Host "Updated current snapshots and $($archiveDates.Count) available checkpoint(s)."
    Write-Host 'Review all generated snapshots, then commit and push the approved data to update GitHub Pages.'
} finally {
    if ($guard) { $guard.Close($false) }
    if ($excel) { $excel.Quit() }
    if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary }
    if (Test-Path -LiteralPath $resourceTemporary) { Remove-Item -LiteralPath $resourceTemporary }
    if (Test-Path -LiteralPath $structureTemporary) { Remove-Item -LiteralPath $structureTemporary }
    if (Test-Path -LiteralPath $staging) { Remove-Item -LiteralPath $staging -Recurse -Force }
}
