# DATAUPLOAD.PSM1 DIRECTORY:
# Contains all functions that move data from the Program to an output destination
# ConvertTo-ExportRows
# Read-MasterScheduleRows / Merge-MasterScheduleRows (one day at a time: other days are kept)
# Export-FormattedMasterSchedule / Apply-GroupBorders / Set-MasterScheduleFirst
# Export-StudentSyllabusTabs / ConvertTo-SyllabusTabRow / Update-SyllabusTabCells / Format-TabEtd
# Update-MasterDataStudents / Get-UnsatFlagUpdates
# Update-StringTracker (MasterData's String Tracker sheet)
# Add-MasterDataAbsences / Get-PendingStudentAbsences / Save-StudentAbsences (Add Student Absence)
# Get-BlankSyllabusRows / Get-FaisWorksheetLoose / Add-StringTrackerNames / Add-MasterDataStudents / Save-NewStudents (Add Students;
#   a student from a Big Board starts with their progress: SyllabusImport's New-BigBoardSyllabusRows)
# Export-AtisWorkbook (ATIS.xlsx, one tab per day)
# Export-DailyScheduleSheets (Teams) / Get-DaySheetName
# Invoke-WithFileBackup / Export-FaisOutput
# (Test-FileWritable / Wait-FileWritable and saving / closing workbooks in Excel live in ExcelFiles)


# =================================================================================
# Flat text copies of the filled schedule (the live rows keep their objects)
# =================================================================================
function ConvertTo-ExportRows {
                param (
                                [AllowEmptyCollection()]
                                [array]$Schedule
                )

                return @(foreach ($s in $Schedule) {
                                $dt = Parse-ETD $s.ETD
                                [PSCustomObject]@{
                                                ETD        = if ($null -ne $dt) { $dt.ToString('yyyy-MM-dd HH:mm:ss') } else { [string]$s.ETD }
                                                Instructor = Get-NameText $s.Instructor
                                                SortieType = [string]$s.SortieType
                                                Student    = Get-NameText $s.Student
                                                Mission    = Get-NameText $s.Mission
                                                Callsign   = $s.Callsign
                                                Num        = $s.Num
                                                Notes      = [string]$s.Notes
                                }
                })
}


# ==========================================
#      ONE DAY AT A TIME
#      MasterSchedule holds every exported day from today on. Exporting replaces only
#      the days that were filled, so a day can be updated without touching the others.
# ==========================================

# The rows already in OutputSchedule's MasterSchedule, as text (empty when there is none)
function Read-MasterScheduleRows {
                param ([string]$Path, [string]$WorksheetName = 'MasterSchedule')

                $book = Open-FaisWorkbookForRead -Path $Path
                try {
                                if ($null -eq $book.Package) { return @() }
                                $ws = $book.Package.Workbook.Worksheets[$WorksheetName]
                                if ($null -eq $ws -or $null -eq $ws.Dimension -or $ws.Dimension.End.Row -lt 2) { return @() }
                                $raw = @(Import-Excel -ExcelPackage $book.Package -WorksheetName $WorksheetName -ErrorAction Stop)
                                return @(ConvertTo-ExportRows -Schedule @($raw | Where-Object { $null -ne (Parse-ETD $_.ETD) }))
                } catch {
                                Write-Warning "Could not read the existing $WorksheetName in $Path : $($_.Exception.Message)"
                                return @()
                } finally {
                                Close-FaisWorkbookForRead $book
                }
}

# Existing MasterSchedule rows with -Days replaced by -New. Rows from days before -KeepFromDay
# ('yyyy-MM-dd') are dropped so the sheet does not grow for ever.
function Merge-MasterScheduleRows {
                param (
                                [array]$Existing = @(),
                                [array]$New = @(),
                                [string[]]$Days = @(),
                                [string]$KeepFromDay = ''
                )

                $kept = @(foreach ($r in $Existing) {
                                $d = Parse-ETD $r.ETD
                                if ($null -eq $d) { continue }
                                $day = $d.ToString('yyyy-MM-dd')
                                if ($Days -contains $day) { continue }
                                if ($KeepFromDay -ne '' -and $day -lt $KeepFromDay) { continue }
                                $r
                })
                return @(@($kept) + @($New) | Where-Object { $null -ne $_ })
}

# 'yyyy-MM-dd' of an export row ('' when its ETD is not a date)
function Get-ExportRowDay {
                param ($Row)

                $d = Parse-ETD $Row.ETD
                if ($null -eq $d) { return '' }
                return $d.ToString('yyyy-MM-dd')
}

function Format-ExportDay {
                param ([string]$Day)
                return ([datetime]::ParseExact($Day, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)).ToString('ddd dd MMM')
}


# ==========================================
#      Export MasterSchedule sorted Day -> Flight/Sim -> Time with group borders
# ==========================================
function Export-FormattedMasterSchedule {
                [CmdletBinding()]
                param(
                                [Parameter(Mandatory = $true)]
                                [AllowEmptyCollection()]
                                [array]$ScheduleData,
                                [Parameter(Mandatory = $true)]
                                [string]$FilePath,
                                [string]$WorksheetName = 'MasterSchedule'
                )

                Write-Host ("[Export] Preparing {0} sorties for export..." -f $ScheduleData.Count) -ForegroundColor Cyan

                # Enrich with Day (used only for sorting + internal borders) and Category
                $enriched = $ScheduleData | Select-Object *,
                                @{
                                                Name = 'Day'
                                                Expression = {
                                                                $d = Parse-ETD $_.ETD
                                                                if ($null -ne $d) { $d.Date } else { [datetime]::MinValue }
                                                }
                                },
                                @{ Name = 'Category'; Expression = { Get-SortieCategory -SortieType $_.SortieType } }

                # Sort: Day, then Flight before Sim, then Time
                $sorted = @($enriched | Sort-Object Day, Category, ETD)

                # Final columns - Day is intentionally omitted (date already lives in ETD)
                $exportData = $sorted | Select-Object ETD, Instructor, SortieType, Student, Mission, Callsign, Num, Notes

                # -ClearSheet so a shorter schedule never leaves old rows behind (the only sheet FAIS clears)
                $excel = $exportData | Export-Excel -Path $FilePath -WorksheetName $WorksheetName -AutoSize -ClearSheet -PassThru -ErrorAction Stop

                try {
                                $ws = $excel.Workbook.Worksheets[$WorksheetName]
                                Apply-GroupBorders -Worksheet $ws -SortedData $sorted
                                $ws.Row(1).Style.Font.Bold = $true
                                $excel.Save()
                } finally {
                                if ($excel) { $excel.Dispose() }
                }
}


# ==========================================
#      Medium border between Flight/Sim groups and thick black border between days
# ==========================================
function Apply-GroupBorders {
                [CmdletBinding()]
                param(
                                [Parameter(Mandatory = $true)]
                                $Worksheet,
                                [Parameter(Mandatory = $true)]
                                [AllowEmptyCollection()]
                                [array]$SortedData
                )
                if ($null -eq $Worksheet -or $null -eq $Worksheet.Dimension -or $SortedData.Count -eq 0) {
                                return
                }

                $lastRow = $Worksheet.Dimension.End.Row
                $lastCol = $Worksheet.Dimension.End.Column
                $prevDay = $null
                $prevCategory = $null

                for ($row = 2; $row -le $lastRow; $row++) {
                                $dataIndex = $row - 2
                                if ($dataIndex -ge $SortedData.Count) { break }

                                $current = $SortedData[$dataIndex]
                                $currDay = $current.Day
                                $currCategory = $current.Category

                                $applyMedium = $false
                                $applyThickBlack = $false
                                if ($null -ne $prevDay) {
                                                if ($currDay -ne $prevDay) {
                                                                $applyThickBlack = $true
                                                } elseif ($currCategory -ne $prevCategory -and $currCategory -eq 'Sim') {
                                                                # Medium separator only when Flight section ends and Sim section begins (same day)
                                                                $applyMedium = $true
                                                }
                                }

                                if ($applyThickBlack -or $applyMedium) {
                                                $borderStyle = if ($applyThickBlack) { [OfficeOpenXml.Style.ExcelBorderStyle]::Thick } else { [OfficeOpenXml.Style.ExcelBorderStyle]::Medium }
                                                $borderColor = [System.Drawing.Color]::Black
                                                for ($col = 1; $col -le $lastCol; $col++) {
                                                                $cell = $Worksheet.Cells[$row, $col]
                                                                $cell.Style.Border.Top.Style = $borderStyle
                                                                $cell.Style.Border.Top.Color.SetColor($borderColor)
                                                }
                                }

                                $prevDay = $currDay
                                $prevCategory = $currCategory
                }
}


# ==========================================
# Move MasterSchedule worksheet to first position
# ==========================================
function Set-MasterScheduleFirst {
                [CmdletBinding()]
                param(
                                [Parameter(Mandatory = $true)]
                                [string]$FilePath
                )

                if (-not (Test-Path -Path $FilePath)) {
                                Write-Host "Set-MasterScheduleFirst: file not found - $FilePath" -ForegroundColor Magenta
                                return
                }

                $package = $null
                try {
                                $package = Open-ExcelPackage -Path $FilePath
                                $ws = $package.Workbook.Worksheets["MasterSchedule"]
                                if ($null -eq $ws) {
                                                Write-Host "Set-MasterScheduleFirst: MasterSchedule worksheet not found in $FilePath" -ForegroundColor Magenta
                                                Close-ExcelPackage -ExcelPackage $package -NoSave
                                                return
                                }
                                # EPPlus uses 1-based index; move sheet to position 1 when it is not already first
                                if ($ws.Index -ne 1) {
                                                $package.Workbook.Worksheets.MoveToStart("MasterSchedule")
                                }
                                Close-ExcelPackage -ExcelPackage $package
                                Write-Host "MasterSchedule is now the first worksheet." -ForegroundColor Green
                }
                catch {
                                Write-Host "Set-MasterScheduleFirst failed: $_" -ForegroundColor Magenta
                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                }
}


# ==========================================
# One tab per student in OutputSchedule.xlsx, in the columns IngestData reads back,
# so tomorrow's run starts from today's schedule.
# A student with no tab gets a full one. An existing tab is never cleared: only the
# Instructor / ETD / IsComplete cells of events that changed are written, and every
# other cell, row, column and format on it stays as it was.
# ==========================================

# FAIS's columns on a student tab, in the order a new tab gets them
$script:SyllabusTabColumns = @('SyllabusID', 'Mission', 'Prereqs', 'Instructor', 'ETD', 'Type', 'IsCheck', 'IsComplete', 'OptingEvents', 'Level')

function ConvertTo-SyllabusTabRow {
                param ($Mission)

                return [PSCustomObject]@{
                                SyllabusID   = $Mission.SyllabusID
                                Mission      = $Mission.Mission
                                Prereqs      = $Mission.Prereqs
                                Instructor   = Get-NameText $Mission.Instructor
                                ETD          = [string]$Mission.ETD
                                Type         = $Mission.Type
                                IsCheck      = [bool](ConvertTo-FaisBool $Mission.IsCheck)
                                IsComplete   = [bool](Test-MissionComplete $Mission)
                                OptingEvents = $Mission.NumOpting
                                Level        = $Mission.Level
                }
}

function Export-StudentSyllabusTabs {
                param (
                                [array]$Students,
                                [Parameter(Mandatory)] [string]$FilePath
                )

                $package = $null
                try {
                                $package = Open-ExcelPackage -Path $FilePath -Create
                                $created = 0
                                $cells = 0
                                foreach ($s in $Students) {
                                                $sheet = ([string]$s.Name).Trim()
                                                if ($sheet -eq '') { continue }
                                                if ($sheet.Length -gt 31 -or $sheet -match '[\[\]\*\?/\\:]') {
                                                                Write-Warning "Student name '$sheet' can't be an Excel sheet name (31 chars, no []*?/\:). Their tab was not written."
                                                                continue
                                                }
                                                $rows = @(foreach ($m in @($s.Syllabus)) { if ($null -ne $m) { ConvertTo-SyllabusTabRow $m } })
                                                if ($rows.Count -eq 0) { continue }

                                                $ws = $package.Workbook.Worksheets[$sheet]
                                                if ($null -eq $ws -or $null -eq $ws.Dimension) {
                                                                $package = $rows | Export-Excel -ExcelPackage $package -WorksheetName $sheet -AutoSize -PassThru -ErrorAction Stop
                                                                $created++
                                                }
                                                else {
                                                                $cells += Update-SyllabusTabCells -Worksheet $ws -Rows $rows
                                                }
                                }
                                Close-ExcelPackage -ExcelPackage $package
                                $package = $null
                                Write-Host "Student syllabus tabs updated in $FilePath ($cells cell(s) changed, $created new tab(s))." -ForegroundColor Green
                }
                catch {
                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                throw
                }
}

# Writes the Instructor / ETD / IsComplete cells that differ from -Rows, matched to the
# tab's rows by Mission (a name listed twice matches in order). A mission missing from
# the tab is added at the bottom. Returns how many cells were written.
function Update-SyllabusTabCells {
                param (
                                [Parameter(Mandatory)] $Worksheet,
                                [array]$Rows
                )

                $lastRow = $Worksheet.Dimension.End.Row
                $lastCol = $Worksheet.Dimension.End.Column
                $col = @{}
                for ($c = 1; $c -le $lastCol; $c++) {
                                $heading = ([string]$Worksheet.Cells[1, $c].Value).Trim()
                                if ($heading -ne '' -and -not $col.ContainsKey($heading)) { $col[$heading] = $c }
                }
                if (-not $col.ContainsKey('Mission')) {
                                throw "The '$($Worksheet.Name)' tab has no Mission heading in row 1, so its events can't be matched."
                }
                foreach ($heading in @('Instructor', 'ETD', 'IsComplete')) {
                                if (-not $col.ContainsKey($heading)) {
                                                $lastCol++
                                                $Worksheet.Cells[1, $lastCol].Value = $heading
                                                $col[$heading] = $lastCol
                                }
                }

                # Mission -> the tab's row numbers for it, top to bottom
                $rowsOf = @{}
                for ($r = 2; $r -le $lastRow; $r++) {
                                $name = ([string]$Worksheet.Cells[$r, $col['Mission']].Value).Trim()
                                if ($name -eq '') { continue }
                                if (-not $rowsOf.ContainsKey($name)) { $rowsOf[$name] = New-Object System.Collections.Generic.List[int] }
                                $rowsOf[$name].Add($r)
                }
                $used = @{}

                $count = 0
                foreach ($row in $Rows) {
                                $name = ([string]$row.Mission).Trim()
                                if ($name -eq '') { continue }
                                $n = if ($used.ContainsKey($name)) { $used[$name] } else { 0 }
                                $used[$name] = $n + 1

                                if (-not $rowsOf.ContainsKey($name) -or $n -ge $rowsOf[$name].Count) {
                                                $lastRow++
                                                foreach ($heading in $script:SyllabusTabColumns) {
                                                                if ($col.ContainsKey($heading) -and $null -ne $row.$heading -and [string]$row.$heading -ne '') {
                                                                                $Worksheet.Cells[$lastRow, $col[$heading]].Value = $row.$heading
                                                                                $count++
                                                                }
                                                }
                                                continue
                                }

                                $r = $rowsOf[$name][$n]
                                $cell = $Worksheet.Cells[$r, $col['IsComplete']]
                                if ((ConvertTo-FaisBool $cell.Value) -ne [bool]$row.IsComplete) {
                                                $cell.Value = [bool]$row.IsComplete
                                                $count++
                                }
                                $etd = Format-TabEtd $row.ETD
                                $cell = $Worksheet.Cells[$r, $col['ETD']]
                                if ((Format-TabEtd $cell.Value) -ne $etd) {
                                                $cell.Value = if ($etd -eq '') { $null } else { $etd }
                                                $count++
                                }
                                $ip = ([string]$row.Instructor).Trim()
                                $cell = $Worksheet.Cells[$r, $col['Instructor']]
                                if (([string]$cell.Value).Trim() -cne $ip) {
                                                $cell.Value = if ($ip -eq '') { $null } else { $ip }
                                                $count++
                                }
                }
                return $count
}

# An ETD cell as the text FAIS writes ('' when blank or not a date), for comparing
function Format-TabEtd {
                param ($Value)

                $dt = Parse-ETD $Value
                if ($null -eq $dt) { return '' }
                return $dt.ToString('yyyy-MM-dd HH:mm:ss')
}


# ==========================================
# Writes student values into the MasterData Students sheet, matched by SPName (the column
# headed SPName, else B): SimDebt into the column headed SimDebt (else P), DiscontinuityScore
# into the column headed DiscontinuityScore (added after the last heading when there is none),
# UnsatSim / UnsatFlight into the columns with those headings.
# Only the cells passed in change. Throws when MasterData can't be written.
#   -SimDebtDeltaByName: name -> amount added to the SimDebt already there (Update Syllabi)
#   -DiscontinuityDeltaByName: the same for DiscontinuityScore. A blank cell stays blank: FAIS
#    counts it from the syllabus at the next start
#   -FlagsByName: name -> @{ UnsatSim = $true/$false; UnsatFlight = $true/$false; OnHold = $true/$false } (any of the keys)
# ==========================================
function Update-MasterDataStudents {
                param (
                                [Parameter(Mandatory)] [string]$MasterDataPath,
                                [hashtable]$SimDebtByName = @{},
                                [hashtable]$SimDebtDeltaByName = @{},
                                [hashtable]$DiscontinuityByName = @{},
                                [hashtable]$DiscontinuityDeltaByName = @{},
                                [hashtable]$FlagsByName = @{}
                )

                if (-not (Test-Path -LiteralPath $MasterDataPath)) { throw "MasterData.xlsx not found at: $MasterDataPath" }
                if ($SimDebtByName.Count -eq 0 -and $SimDebtDeltaByName.Count -eq 0 -and $DiscontinuityByName.Count -eq 0 -and
                                $DiscontinuityDeltaByName.Count -eq 0 -and $FlagsByName.Count -eq 0) { return }

                $package = $null
                try {
                                $package = Open-ExcelPackage -Path $MasterDataPath
                                $ws = $package.Workbook.Worksheets["Students"]
                                if ($null -eq $ws) { throw "Worksheet 'Students' not found in MasterData.xlsx" }

                                # Columns by their headings (the ones IngestData reads); B = SPName and P = SimDebt
                                # when those headings are missing
                                $nameCol = 2
                                $debtCol = 16
                                $discCol = 0
                                $flagCol = @{}
                                $lastCol = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Column } else { 0 }
                                $seenName = $false; $seenDebt = $false
                                for ($c = 1; $c -le $lastCol; $c++) {
                                                $heading = ([string]$ws.Cells[1, $c].Value).Trim()
                                                if ($heading -in @('UnsatSim', 'UnsatFlight', 'OnHold') -and -not $flagCol.ContainsKey($heading)) { $flagCol[$heading] = $c }
                                                elseif ($heading -ieq 'SPName' -and -not $seenName) { $nameCol = $c; $seenName = $true }
                                                elseif ($heading -ieq 'SimDebt' -and -not $seenDebt) { $debtCol = $c; $seenDebt = $true }
                                                elseif ($heading -ieq 'DiscontinuityScore' -and $discCol -eq 0) { $discCol = $c }
                                }
                                if ($discCol -eq 0 -and $DiscontinuityByName.Count -gt 0) {
                                                $discCol = [math]::Max($lastCol, $debtCol) + 1
                                                $ws.Cells[1, $discCol].Value = 'DiscontinuityScore'
                                }
                                foreach ($flags in $FlagsByName.Values) {
                                                foreach ($key in $flags.Keys) {
                                                                if (-not $flagCol.ContainsKey($key)) { throw "The MasterData Students sheet has no '$key' heading in row 1." }
                                                }
                                }

                                $row = 2
                                $found = @{}
                                while ($true) {
                                                $nameVal = $ws.Cells[$row, $nameCol].Value
                                                if ([string]::IsNullOrWhiteSpace([string]$nameVal)) { break }
                                                $studentName = $nameVal.ToString().Trim()
                                                if ($SimDebtByName.ContainsKey($studentName)) {
                                                                $ws.Cells[$row, $debtCol].Value = [double]$SimDebtByName[$studentName]
                                                                $found[$studentName] = $true
                                                }
                                                elseif ($SimDebtDeltaByName.ContainsKey($studentName)) {
                                                                $current = 0.0
                                                                $old = $ws.Cells[$row, $debtCol].Value
                                                                if ($null -ne $old -and ([string]$old).Trim() -ne '') {
                                                                                try { $current = [double]$old } catch { [void][double]::TryParse([string]$old, [ref]$current) }
                                                                }
                                                                $ws.Cells[$row, $debtCol].Value = [math]::Round($current + [double]$SimDebtDeltaByName[$studentName], 2)
                                                                $found[$studentName] = $true
                                                }
                                                if ($DiscontinuityByName.ContainsKey($studentName)) {
                                                                $ws.Cells[$row, $discCol].Value = [double]$DiscontinuityByName[$studentName]
                                                                $found[$studentName] = $true
                                                }
                                                elseif ($DiscontinuityDeltaByName.ContainsKey($studentName)) {
                                                                $old = if ($discCol -gt 0) { $ws.Cells[$row, $discCol].Value } else { $null }
                                                                if ($null -ne $old -and ([string]$old).Trim() -ne '') {
                                                                                $current = 0.0
                                                                                try { $current = [double]$old } catch { [void][double]::TryParse([string]$old, [ref]$current) }
                                                                                $ws.Cells[$row, $discCol].Value = [math]::Round($current + [double]$DiscontinuityDeltaByName[$studentName], 2)
                                                                }
                                                                $found[$studentName] = $true
                                                }
                                                if ($FlagsByName.ContainsKey($studentName)) {
                                                                $flags = $FlagsByName[$studentName]
                                                                foreach ($key in $flags.Keys) { $ws.Cells[$row, $flagCol[$key]].Value = [bool]$flags[$key] }
                                                                $found[$studentName] = $true
                                                }
                                                $row++
                                }

                                Close-ExcelPackage -ExcelPackage $package
                                $package = $null

                                $missing = @(@($SimDebtByName.Keys) + @($SimDebtDeltaByName.Keys) + @($DiscontinuityByName.Keys) + @($DiscontinuityDeltaByName.Keys) + @($FlagsByName.Keys) |
                                                Sort-Object -Unique | Where-Object { -not $found.ContainsKey($_) })
                                if ($missing.Count -gt 0) {
                                                Write-Warning "Not found in the SPName column of the MasterData Students sheet (above the first blank name), so nothing was written for: $($missing -join '; ')"
                                }
                                $debtNames = @(@($SimDebtByName.Keys) + @($SimDebtDeltaByName.Keys) | Sort-Object -Unique | Where-Object { $found.ContainsKey($_) })
                                $discNames = @(@($DiscontinuityByName.Keys) + @($DiscontinuityDeltaByName.Keys) | Sort-Object -Unique | Where-Object { $found.ContainsKey($_) })
                                Write-Host ("MasterData updated: SimDebt for {0} student(s), DiscontinuityScore for {1}, unsat / HOLD flags for {2}." -f $debtNames.Count, $discNames.Count, @($FlagsByName.Keys | Where-Object { $found.ContainsKey($_) }).Count) -ForegroundColor Green
                }
                catch {
                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                throw
                }
}

# The UnsatSim / UnsatFlight / OnHold values that no longer match what was read from MasterData:
# $false where this run's schedule cleaned up the unsat, $true where a hook (or a re-planned
# clean-up) set one that MasterData doesn't have yet, and a HOLD change the pre-run menu
# could not save. Same shape as -FlagsByName above.
function Get-UnsatFlagUpdates {
                param ([array]$Students)

                $out = @{}
                foreach ($s in @($Students)) {
                                if ($null -eq $s) { continue }
                                $name = ([string]$s.Name).Trim()
                                if ($name -eq '') { continue }
                                $flags = @{}
                                foreach ($key in @('UnsatSim', 'UnsatFlight', 'OnHold')) {
                                                $saved = $s.PSObject.Properties["${key}InMasterData"]
                                                if ($null -eq $saved) { continue }
                                                $now = ConvertTo-FaisBool $s.$key
                                                if ($now -ne (ConvertTo-FaisBool $saved.Value)) { $flags[$key] = $now }
                                }
                                if ($flags.Count -gt 0) { $out[$name] = $flags }
                }
                return $out
}

# MasterData's String Tracker sheet: one row per student with Get-StringCounts, in the
# order of the Students list. The sheet is rewritten each time (made if it is missing).
# Throws when MasterData can't be written.
function Update-StringTracker {
                param (
                                [Parameter(Mandatory)] [string]$MasterDataPath,
                                [array]$Students = @(),
                                [array]$Instructors = @()
                )

                if (-not (Test-Path -LiteralPath $MasterDataPath)) { throw "MasterData.xlsx not found at: $MasterDataPath" }

                $headings = @('StudentName', '5+ Strings', '4-Strings', '3-Strings', '2-Strings', '1-Strings', 'TotalUniqueCounters')
                $package = $null
                try {
                                $package = Open-ExcelPackage -Path $MasterDataPath
                                $ws = $package.Workbook.Worksheets['String Tracker']
                                if ($null -eq $ws) { $ws = $package.Workbook.Worksheets.Add('String Tracker') }
                                $oldLastRow = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Row } else { 0 }

                                for ($c = 0; $c -lt $headings.Count; $c++) { $ws.Cells[1, ($c + 1)].Value = $headings[$c] }
                                $row = 2
                                foreach ($s in @($Students)) {
                                                if ($null -eq $s) { continue }
                                                $name = ([string]$s.Name).Trim()
                                                if ($name -eq '') { continue }
                                                $counts = @(Get-StringCounts -Syllabus @($s.Syllabus) -Instructors $Instructors)
                                                $ws.Cells[$row, 1].Value = $name
                                                for ($c = 0; $c -lt $counts.Count; $c++) { $ws.Cells[$row, ($c + 2)].Value = [int]$counts[$c] }
                                                $row++
                                }
                                # Rows left over from a longer student list
                                for ($r = $row; $r -le $oldLastRow; $r++) {
                                                for ($c = 1; $c -le $headings.Count; $c++) { $ws.Cells[$r, $c].Value = $null }
                                }

                                Close-ExcelPackage -ExcelPackage $package
                                $package = $null
                                Write-Host ("MasterData updated: String Tracker for {0} student(s)." -f ($row - 2)) -ForegroundColor Green
                }
                catch {
                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                throw
                }
}


# ==========================================
# Adds a line to MasterData's StudentAbsences sheet for each absence ({Student; StartTime;
# EndTime; Reason}), under the last line already there, with IsActive TRUE: the same as
# typing it in. Columns are found by their headings (Student, StartTime, EndTime, IsActive,
# and Reason when the sheet has it). A missing sheet is added with those headings.
# Throws when MasterData can't be written.
# ==========================================
function Add-MasterDataAbsences {
                param (
                                [Parameter(Mandatory)] [string]$MasterDataPath,
                                [array]$Absences = @()
                )

                if (-not (Test-Path -LiteralPath $MasterDataPath)) { throw "MasterData.xlsx not found at: $MasterDataPath" }
                $rows = @($Absences | Where-Object { $null -ne $_ })
                if ($rows.Count -eq 0) { return }

                $package = $null
                try {
                                $package = Open-ExcelPackage -Path $MasterDataPath
                                $ws = $package.Workbook.Worksheets['StudentAbsences']
                                $headings = @('Student', 'StartTime', 'EndTime', 'Reason', 'IsActive')
                                if ($null -eq $ws) {
                                                $ws = $package.Workbook.Worksheets.Add('StudentAbsences')
                                                for ($c = 1; $c -le $headings.Count; $c++) { $ws.Cells[1, $c].Value = $headings[$c - 1] }
                                }

                                # IngestData reads the sheet by its headings, so a line is only read with them
                                $lastCol = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Column } else { 0 }
                                $col = @{}
                                for ($c = 1; $c -le $lastCol; $c++) {
                                                $heading = ([string]$ws.Cells[1, $c].Value).Trim()
                                                foreach ($h in $headings) { if ($heading -ieq $h -and -not $col.ContainsKey($h)) { $col[$h] = $c } }
                                }
                                foreach ($h in @('Student', 'StartTime', 'EndTime', 'IsActive')) {
                                                if (-not $col.ContainsKey($h)) { throw "The MasterData StudentAbsences sheet has no '$h' heading in row 1." }
                                }

                                # Under the last line with anything in it (blank lines formatted ahead of time are used)
                                $last = 1
                                $lastRow = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Row } else { 1 }
                                for ($r = $lastRow; $r -ge 2 -and $last -eq 1; $r--) {
                                                for ($c = 1; $c -le $lastCol; $c++) {
                                                                # Into a variable first: Windows PowerShell 5.1 can't parse $ws.Cells[$r, $c] inside a method call's brackets
                                                                $cellValue = $ws.Cells[$r, $c].Value
                                                                if (-not [string]::IsNullOrWhiteSpace([string]$cellValue)) { $last = $r; break }
                                                }
                                }

                                $row = $last + 1
                                foreach ($a in $rows) {
                                                $ws.Cells[$row, $col['Student']].Value = ([string]$a.Student).Trim()
                                                foreach ($key in @('StartTime', 'EndTime')) {
                                                                $cell = $ws.Cells[$row, $col[$key]]
                                                                $cell.Value = [datetime]$a.$key
                                                                # A date and time, not a bare serial number (a line formatted ahead of time keeps its format)
                                                                if (@('', 'General') -contains [string]$cell.Style.Numberformat.Format) { $cell.Style.Numberformat.Format = 'm/d/yy h:mm' }
                                                }
                                                if ($col.ContainsKey('Reason') -and -not [string]::IsNullOrWhiteSpace([string]$a.Reason)) { $ws.Cells[$row, $col['Reason']].Value = ([string]$a.Reason).Trim() }
                                                $ws.Cells[$row, $col['IsActive']].Value = $true
                                                $row++
                                }

                                Close-ExcelPackage -ExcelPackage $package
                                $package = $null
                                Write-Host ("MasterData updated: {0} line(s) added to StudentAbsences." -f $rows.Count) -ForegroundColor Green
                }
                catch {
                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                throw
                }
}

# The absences added this run that MasterData doesn't have yet (InMasterData = $false): ones
# Add Student Absence could not save. Export writes them.
function Get-PendingStudentAbsences {
                param ([array]$Students)

                $out = New-Object System.Collections.Generic.List[object]
                foreach ($s in @($Students)) {
                                if ($null -eq $s) { continue }
                                foreach ($a in @($s.Absences)) {
                                                if ($null -eq $a -or $null -eq $a.PSObject.Properties['InMasterData'] -or [bool]$a.InMasterData) { continue }
                                                if (-not $out.Contains($a)) { $out.Add($a) }
                                }
                }
                return $out.ToArray()
}

# Saves the absences that MasterData doesn't have yet (the ones just added, and any that
# could not be saved earlier) to its StudentAbsences sheet right away. MasterData open in
# Excel is saved and closed for the write, then opened again. Absences saved get
# InMasterData = $true; the rest wait for Export. Returns {Saved; Count; Message}.
function Save-StudentAbsences {
                param (
                                [string]$MasterDataPath,
                                [array]$Students = @(),
                                [scriptblock]$LockedPrompt
                )

                $result = [PSCustomObject]@{ Saved = $false; Count = 0; Message = '' }
                $pending = @(Get-PendingStudentAbsences -Students $Students)
                if ($pending.Count -eq 0) { $result.Saved = $true; return $result }
                if ([string]::IsNullOrWhiteSpace($MasterDataPath) -or -not (Test-Path -LiteralPath $MasterDataPath)) {
                                $result.Message = 'MasterData.xlsx was not found'
                                return $result
                }
                $closed = New-Object System.Collections.Generic.List[string]
                try {
                                if (-not (Request-FaisFileWritable -Path $MasterDataPath -Prompt $LockedPrompt -Closed $closed)) {
                                                $result.Message = 'MasterData.xlsx is still open'
                                                return $result
                                }
                                try {
                                                Invoke-WithFileBackup -Files @($MasterDataPath) -Action { Add-MasterDataAbsences -MasterDataPath $MasterDataPath -Absences $pending }
                                }
                                catch {
                                                $result.Message = $_.Exception.Message
                                                return $result
                                }
                                foreach ($a in $pending) { $a.InMasterData = $true }
                                $result.Saved = $true
                                $result.Count = $pending.Count
                                return $result
                }
                finally {
                                if ($closed.Count -gt 0) { Open-FaisWorkbooks -Path $closed.ToArray() }
                }
}


# ==========================================
# ADD STUDENTS: new students go on MasterData's Students sheet and the String Tracker, and each
# gets a syllabus tab in OutputSchedule (blank, or with their progress when they came from a Big
# Board): the same as RUNME.ps1's Add Students (RUNME keeps its own copy of this so it runs
# without the modules).
# ==========================================

# The MasterData Syllabus sheet as a new student's tab: every event not complete, no IP or ETD,
# in the columns a student's tab has (SyllabusID, Mission, Prereqs, Instructor, ETD, Type,
# IsCheck, IsComplete, OptingEvents, Level). Throws when the sheet has no missions.
function Get-BlankSyllabusRows {
                param ([Parameter(Mandatory)] [string]$MasterDataPath)

                $raw = @(Import-Excel -Path $MasterDataPath -WorksheetName 'Syllabus' -ErrorAction Stop)
                $rows = New-Object System.Collections.Generic.List[object]
                foreach ($mission in $raw) {
                                if ($null -eq $mission -or [string]::IsNullOrWhiteSpace([string]$mission.Mission)) { continue }
                                # A formula that comes back as its text counts as 0, as in RUNME
                                $opt = $mission.OptingEvents
                                if ($null -ne $opt -and [string]$opt -like '=*') { $opt = 0 }
                                $id = $mission.SyllabusID
                                $idNum = 0
                                if ($null -ne $id -and [int]::TryParse(([string]$id).Trim(), [ref]$idNum)) { $id = $idNum }
                                $rows.Add([PSCustomObject][ordered]@{
                                                SyllabusID   = $id
                                                Mission      = ([string]$mission.Mission).Trim()
                                                Prereqs      = $mission.Prereqs
                                                Instructor   = ''
                                                ETD          = ''
                                                Type         = if ($null -eq $mission.Type) { '' } else { ([string]$mission.Type).Trim() }
                                                IsCheck      = [bool](ConvertTo-FaisBool $mission.IsCheck)
                                                IsComplete   = $false
                                                OptingEvents = $opt
                                                Level        = $mission.Level
                                })
                }
                if ($rows.Count -eq 0) { throw "The MasterData Syllabus sheet has no missions, so a new student's tab can't be made." }
                return $rows.ToArray()
}

# A worksheet by its name, spaces and capital letters aside ('String Tracker' = 'StringTracker'), or $null
function Get-FaisWorksheetLoose {
                param ($Workbook, [string]$Name)

                if ($null -eq $Workbook -or [string]::IsNullOrWhiteSpace($Name)) { return $null }
                $want = ($Name -replace '\s+', '').ToLowerInvariant()
                foreach ($ws in $Workbook.Worksheets) {
                                if ((([string]$ws.Name) -replace '\s+', '').ToLowerInvariant() -eq $want) { return $ws }
                }
                return $null
}

# Puts -Names in a String Tracker sheet's StudentName column (its heading anywhere in the first
# 15 rows, spaces and capital letters aside): in the blank cells above the last name first,
# then under it. A name already there is not added again. Does not save.
# Returns how many names were added, or -1 when the sheet has no StudentName heading.
function Add-StringTrackerNames {
                param ($Worksheet, [string[]]$Names = @())

                $headRow = 0
                $nameCol = 0
                $endRow = 15
                $endCol = 40
                if ($null -ne $Worksheet.Dimension) {
                                $endRow = [math]::Min(15, [int]$Worksheet.Dimension.End.Row)
                                $endCol = [math]::Max(1, [int]$Worksheet.Dimension.End.Column)
                }
                for ($r = 1; $r -le $endRow -and $headRow -eq 0; $r++) {
                                for ($c = 1; $c -le $endCol; $c++) {
                                                $heading = ([string]$Worksheet.Cells[$r, $c].Value) -replace '\s+', ''
                                                if ($heading -ieq 'StudentName') { $headRow = $r; $nameCol = $c; break }
                                }
                }
                if ($headRow -eq 0) { return -1 }

                $lastRow = $headRow
                if ($null -ne $Worksheet.Dimension) { $lastRow = [math]::Max($headRow, [int]$Worksheet.Dimension.End.Row) }
                $have = @{}
                $lastNamed = $headRow
                for ($r = $headRow + 1; $r -le $lastRow; $r++) {
                                $cellText = ([string]$Worksheet.Cells[$r, $nameCol].Value).Trim()
                                if ($cellText -eq '') { continue }
                                $have[$cellText.ToLowerInvariant()] = $true
                                $lastNamed = $r
                }
                $gaps = New-Object System.Collections.Generic.List[int]
                for ($r = $headRow + 1; $r -lt $lastNamed; $r++) {
                                $cellText = ([string]$Worksheet.Cells[$r, $nameCol].Value).Trim()
                                if ($cellText -eq '') { $gaps.Add($r) }
                }

                $count = 0
                $next = $lastNamed + 1
                foreach ($n in $Names) {
                                $name = ([string]$n).Trim()
                                if ($name -eq '' -or $have.ContainsKey($name.ToLowerInvariant())) { continue }
                                if ($gaps.Count -gt 0) { $r = $gaps[0]; $gaps.RemoveAt(0) }
                                else { $r = $next; $next++ }
                                $Worksheet.Cells[$r, $nameCol].Value = $name
                                $Worksheet.Cells[$r, $nameCol].Style.Numberformat.Format = '@'
                                $have[$name.ToLowerInvariant()] = $true
                                $count++
                }
                return $count
}

# Puts new students on MasterData's Students sheet, under the last name there: the next SPKey,
# SPName, IsCAP, IsInternational, Priority 1, UnsatSim / UnsatFlight / OnHold FALSE and SimDebt,
# each in the column with that heading in row 1 when the sheet has it (SPName, IsCAP and
# IsInternational must be there). DiscontinuityScore is left blank: FAIS counts it. A name already
# on the sheet (capital letters aside) is left as it is.
# The new names also go in the String Tracker's StudentName column: OutputSchedule's sheet when it
# has one, else MasterData's (none: Export makes MasterData's), as RUNME does. Each new student
# gets a tab in OutputSchedule: their own Rows when they have them (a student from a Big Board,
# with their progress: New-BigBoardSyllabusRows), else -SyllabusRows (Get-BlankSyllabusRows). A tab
# already there with something on it is kept as it is. With no OutputSchedule yet Export makes the
# tabs, unless a new student has Rows: then OutputSchedule is made at -OutputPath for the new
# students' tabs, as only a tab can keep that progress. SimDebt is the student's SimDebt when their
# Rows went on their tab, else 0.
#   -Entries: {Name; IsCap; IsInternational}, and from a Big Board also Rows and SimDebt
# Returns {Added ({Name; ID; IsCap; IsInternational; SimDebt; Complete (events complete on the tab
#          made from their Rows, else 0)}); Skipped (names already on the sheet); SheetCount
#          (students on the sheet now); TabsCreated; TabsKept (names whose tab was already there);
#          TabsSkipped (names that can't be a sheet name); TrackerSheet ('' for none);
#          OutputMade (OutputSchedule was made)}
# Throws when a file can't be written.
function Add-MasterDataStudents {
                param (
                                [Parameter(Mandatory)] [string]$MasterDataPath,
                                [string]$OutputPath,
                                [array]$Entries = @(),
                                [array]$SyllabusRows = @()
                )

                if (-not (Test-Path -LiteralPath $MasterDataPath)) { throw "MasterData.xlsx not found at: $MasterDataPath" }
                $added = New-Object System.Collections.Generic.List[object]
                $skipped = New-Object System.Collections.Generic.List[string]
                $tabsKept = New-Object System.Collections.Generic.List[string]
                $tabsSkipped = New-Object System.Collections.Generic.List[string]
                $tabsCreated = 0
                $trackerSheet = ''
                $outputMade = $false
                $hasOutput = (-not [string]::IsNullOrWhiteSpace($OutputPath)) -and (Test-Path -LiteralPath $OutputPath)
                # A new student's own tab rows and SimDebt (from a Big Board), and their row on the sheet, by name
                $rowsOf = @{}
                $debtOf = @{}
                $sheetRowOf = @{}

                $package = $null
                $outPackage = $null
                try {
                                $package = Open-ExcelPackage -Path $MasterDataPath
                                $ws = $package.Workbook.Worksheets['Students']
                                if ($null -eq $ws) { throw "Worksheet 'Students' not found in MasterData.xlsx" }

                                # Columns by their headings in row 1 (a hashtable ignores capital letters: IsCap = IsCAP)
                                $col = @{}
                                $lastCol = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Column } else { 0 }
                                for ($c = 1; $c -le $lastCol; $c++) {
                                                $heading = ([string]$ws.Cells[1, $c].Value).Trim()
                                                if ($heading -ne '' -and -not $col.ContainsKey($heading)) { $col[$heading] = $c }
                                }
                                foreach ($need in @('SPName', 'IsCAP', 'IsInternational')) {
                                                if (-not $col.ContainsKey($need)) { throw "The MasterData Students sheet has no '$need' heading in row 1." }
                                }
                                $nameCol = $col['SPName']

                                # The names there now, the last row with one, and the highest SPKey
                                $endRow = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Row } else { 1 }
                                $have = @{}
                                $lastNamed = 1
                                $maxKey = 0
                                for ($r = 2; $r -le $endRow; $r++) {
                                                $cellText = ([string]$ws.Cells[$r, $nameCol].Value).Trim()
                                                if ($cellText -eq '') { continue }
                                                $have[$cellText.ToLowerInvariant()] = $true
                                                $lastNamed = $r
                                                if ($col.ContainsKey('SPKey')) {
                                                                $keyText = ([string]$ws.Cells[$r, $col['SPKey']].Value).Trim()
                                                                $keyNum = 0
                                                                if ([int]::TryParse($keyText, [ref]$keyNum) -and $keyNum -gt $maxKey) { $maxKey = $keyNum }
                                                }
                                }

                                $row = $lastNamed + 1
                                foreach ($e in $Entries) {
                                                if ($null -eq $e) { continue }
                                                $name = ([string]$e.Name).Trim()
                                                if ($name -eq '') { continue }
                                                if ($have.ContainsKey($name.ToLowerInvariant())) { if (-not $skipped.Contains($name)) { $skipped.Add($name) }; continue }
                                                $maxKey++
                                                $key = if ($maxKey -lt 100) { $maxKey.ToString('00') } else { [string]$maxKey }
                                                $isCap = [bool](ConvertTo-FaisBool $e.IsCap)
                                                $isIntl = [bool](ConvertTo-FaisBool $e.IsInternational)
                                                if ($col.ContainsKey('SPKey')) {
                                                                $ws.Cells[$row, $col['SPKey']].Value = $key
                                                                $ws.Cells[$row, $col['SPKey']].Style.Numberformat.Format = '@'
                                                }
                                                $ws.Cells[$row, $nameCol].Value = $name
                                                $ws.Cells[$row, $col['IsCAP']].Value = $isCap
                                                $ws.Cells[$row, $col['IsInternational']].Value = $isIntl
                                                if ($col.ContainsKey('Priority')) { $ws.Cells[$row, $col['Priority']].Value = 1 }
                                                foreach ($flag in @('UnsatSim', 'UnsatFlight', 'OnHold')) {
                                                                if ($col.ContainsKey($flag)) { $ws.Cells[$row, $col[$flag]].Value = $false }
                                                }
                                                if ($col.ContainsKey('SimDebt')) { $ws.Cells[$row, $col['SimDebt']].Value = 0 }
                                                $have[$name.ToLowerInvariant()] = $true
                                                $added.Add([PSCustomObject]@{ Name = $name; ID = $key; IsCap = $isCap; IsInternational = $isIntl; SimDebt = 0; Complete = 0 })
                                                # Their progress needs their tab, so a name that can't be a sheet name starts blank
                                                $ownRows = @(Get-OptionalProperty $e 'Rows' @())
                                                if ($ownRows.Count -gt 0 -and $name.Length -le 31 -and $name -notmatch '[\[\]\*\?/\\:]') {
                                                                $rowsOf[$name] = $ownRows
                                                                $debtOf[$name] = [math]::Round([double](Get-OptionalProperty $e 'SimDebt' 0), 4)
                                                }
                                                $sheetRowOf[$name] = $row
                                                $row++
                                }

                                $names = [string[]]@($added | ForEach-Object { $_.Name })
                                if ($added.Count -gt 0) {
                                                # A tab for each new student, and the String Tracker: OutputSchedule's when it has one.
                                                # With no OutputSchedule yet, progress from a Big Board is kept by making it.
                                                if ($hasOutput) { $outPackage = Open-ExcelPackage -Path $OutputPath }
                                                elseif ($rowsOf.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($OutputPath)) {
                                                                $outPackage = Open-ExcelPackage -Path $OutputPath -Create
                                                                $outputMade = $true
                                                }
                                                if ($null -ne $outPackage) {
                                                                foreach ($a in $added) {
                                                                                $sheet = [string]$a.Name
                                                                                if ($sheet.Length -gt 31 -or $sheet -match '[\[\]\*\?/\\:]') { $tabsSkipped.Add($sheet); continue }
                                                                                $tab = $outPackage.Workbook.Worksheets[$sheet]
                                                                                if ($null -ne $tab -and $null -ne $tab.Dimension) { $tabsKept.Add($sheet); continue }
                                                                                $own = $rowsOf.ContainsKey($sheet)
                                                                                $tabRows = if ($own) { $rowsOf[$sheet] } else { $SyllabusRows }
                                                                                if (@($tabRows).Count -eq 0) { continue }
                                                                                $outPackage = $tabRows | Export-Excel -ExcelPackage $outPackage -WorksheetName $sheet -AutoSize -PassThru -ErrorAction Stop
                                                                                $tabsCreated++
                                                                                if (-not $own) { continue }
                                                                                # Their progress is on their tab, so their SimDebt goes with it
                                                                                $a.Complete = @($tabRows | Where-Object { ConvertTo-FaisBool $_.IsComplete }).Count
                                                                                $a.SimDebt = $debtOf[$sheet]
                                                                                if ($col.ContainsKey('SimDebt')) {
                                                                                                $debtRow = $sheetRowOf[$sheet]
                                                                                                $ws.Cells[$debtRow, $col['SimDebt']].Value = $debtOf[$sheet]
                                                                                }
                                                                }
                                                                $tracker = Get-FaisWorksheetLoose -Workbook $outPackage.Workbook -Name 'String Tracker'
                                                                if ($null -ne $tracker -and (Add-StringTrackerNames -Worksheet $tracker -Names $names) -ge 0) { $trackerSheet = "OutputSchedule's $($tracker.Name)" }
                                                }
                                                if ($trackerSheet -eq '') {
                                                                $tracker = Get-FaisWorksheetLoose -Workbook $package.Workbook -Name 'String Tracker'
                                                                if ($null -ne $tracker -and (Add-StringTrackerNames -Worksheet $tracker -Names $names) -ge 0) { $trackerSheet = "MasterData's $($tracker.Name)" }
                                                }
                                }

                                if ($null -ne $outPackage) {
                                                Close-ExcelPackage -ExcelPackage $outPackage
                                                $outPackage = $null
                                }
                                # Nobody new: MasterData is left exactly as it was
                                if ($added.Count -gt 0) { Close-ExcelPackage -ExcelPackage $package }
                                else { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                $package = $null
                                Write-Host ("MasterData updated: {0} student(s) added to the Students sheet, {1} syllabus tab(s) made." -f $added.Count, $tabsCreated) -ForegroundColor Green
                }
                catch {
                                if ($null -ne $outPackage) { Close-ExcelPackage -ExcelPackage $outPackage -NoSave }
                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                throw
                }

                return [PSCustomObject]@{
                                Added        = $added.ToArray()
                                Skipped      = $skipped.ToArray()
                                SheetCount   = $have.Count
                                TabsCreated  = $tabsCreated
                                TabsKept     = $tabsKept.ToArray()
                                TabsSkipped  = $tabsSkipped.ToArray()
                                TrackerSheet = $trackerSheet
                                OutputMade   = $outputMade
                }
}

# Add Students: saves the new students right away (Add-MasterDataStudents), MasterData and
# OutputSchedule both or neither. A workbook open in Excel is saved and closed for the write,
# then opened again. Unlike an absence nothing waits for Export (it can't add a student): when
# the files can't be saved, no one is added.
# A student from a Big Board (an entry with Facts: their entries on the boards) gets a tab with
# their progress and its SimDebt (New-BigBoardSyllabusRows: IPs as -Instructors spells them,
# SimDebt by -SoftWeights). An OutputSchedule made for them is taken away again if the save fails.
# Returns {Saved; Message (why not); Result (Add-MasterDataStudents'); SyllabusRows (the blank tab)}
function Save-NewStudents {
                param (
                                [string]$MasterDataPath,
                                [string]$OutputPath,
                                [array]$Entries = @(),
                                [array]$Instructors = @(),
                                $SoftWeights,
                                [scriptblock]$LockedPrompt
                )

                $out = [PSCustomObject]@{ Saved = $false; Message = ''; Result = $null; SyllabusRows = @() }
                if ([string]::IsNullOrWhiteSpace($MasterDataPath) -or -not (Test-Path -LiteralPath $MasterDataPath)) {
                                $out.Message = 'MasterData.xlsx was not found'
                                return $out
                }
                $files = @($MasterDataPath)
                if (-not [string]::IsNullOrWhiteSpace($OutputPath) -and (Test-Path -LiteralPath $OutputPath)) { $files += $OutputPath }
                $closed = New-Object System.Collections.Generic.List[string]
                try {
                                foreach ($file in $files) {
                                                if (-not (Request-FaisFileWritable -Path $file -Prompt $LockedPrompt -Closed $closed)) {
                                                                $out.Message = "$([System.IO.Path]::GetFileName($file)) is still open"
                                                                return $out
                                                }
                                }
                                try {
                                                $blank = @(Get-BlankSyllabusRows -MasterDataPath $MasterDataPath)
                                                # Students from a Big Board: their tab with their progress (none complete: a blank tab)
                                                $ipIndex = $null
                                                $toAdd = @(foreach ($e in $Entries) {
                                                                if ($null -eq $e) { continue }
                                                                $facts = @(Get-OptionalProperty $e 'Facts' @())
                                                                if ($facts.Count -eq 0) { $e; continue }
                                                                if ($null -eq $ipIndex) { $ipIndex = New-PersonIndex -Items $Instructors }
                                                                $built = New-BigBoardSyllabusRows -SyllabusRows $blank -Facts $facts -SoftWeights $SoftWeights -InstructorIndex $ipIndex
                                                                if ($built.Complete -eq 0) { $e; continue }
                                                                [PSCustomObject]@{ Name = $e.Name; IsCap = $e.IsCap; IsInternational = $e.IsInternational; Rows = $built.Rows; SimDebt = $built.SimDebt }
                                                })
                                                $backup = @($files)
                                                if (-not [string]::IsNullOrWhiteSpace($OutputPath) -and $backup -notcontains $OutputPath) { $backup += $OutputPath }
                                                $written = Invoke-WithFileBackup -Files $backup -Action { Add-MasterDataStudents -MasterDataPath $MasterDataPath -OutputPath $OutputPath -Entries $toAdd -SyllabusRows $blank }
                                }
                                catch {
                                                $out.Message = $_.Exception.Message
                                                return $out
                                }
                                $out.Saved = $true
                                $out.Result = $written
                                $out.SyllabusRows = $blank
                                return $out
                }
                finally {
                                if ($closed.Count -gt 0) { Open-FaisWorkbooks -Path $closed.ToArray() }
                }
}


# ==========================================
# ATIS.xlsx: one tab per day, flights in time order, then sims in time order below a
# thick border. Each line goes on its day's tab in MasterSchedule columns. A day's tab
# is rebuilt every time that day is exported; tabs for other days are kept.
# Throws when ATIS can't be written.
# ==========================================
function Export-AtisWorkbook {
                [CmdletBinding()]
                param(
                                [Parameter(Mandatory = $true)]
                                [AllowEmptyCollection()]
                                [array]$ScheduleData,
                                [Parameter(Mandatory = $true)]
                                [string]$FilePath
                )

                # Group by day; Index keeps the MasterSchedule order for lines at the same time
                $byDay = @{}
                $index = 0
                $noEtd = 0
                foreach ($s in $ScheduleData) {
                                $dt = Parse-ETD $s.ETD
                                if ($null -eq $dt) { $noEtd++; continue }
                                $key = $dt.ToString('yyyy-MM-dd')
                                if (-not $byDay.ContainsKey($key)) { $byDay[$key] = New-Object System.Collections.Generic.List[object] }
                                $byDay[$key].Add([PSCustomObject]@{ Row = $s; Time = $dt; IsSim = [bool](Test-IsSimSortieType ([string]$s.SortieType)); Index = $index })
                                $index++
                }
                if ($noEtd -gt 0) { Write-Warning "$noEtd line(s) have no ETD and were left off the ATIS." }
                if ($byDay.Count -eq 0) { return }

                $package = $null
                try {
                                $package = Open-ExcelPackage -Path $FilePath -Create
                                $written = New-Object System.Collections.Generic.List[string]
                                foreach ($key in ($byDay.Keys | Sort-Object)) {
                                                $sheet = Get-DaySheetName -Date ([datetime]::ParseExact($key, 'yyyy-MM-dd', $null))
                                                # Flights first ($false sorts before $true), each block by ETD
                                                $lines = @($byDay[$key] | Sort-Object IsSim, Time, Index)
                                                $rows = @($lines | ForEach-Object { $_.Row | Select-Object ETD, Instructor, SortieType, Student, Mission, Callsign, Num, Notes })
                                                # -ClearSheet so a re-export of the day never leaves old lines or borders behind
                                                $package = $rows | Export-Excel -ExcelPackage $package -WorksheetName $sheet -ClearSheet -AutoSize -PassThru -ErrorAction Stop
                                                $ws = $package.Workbook.Worksheets[$sheet]
                                                $ws.Row(1).Style.Font.Bold = $true

                                                $firstSim = -1
                                                for ($i = 0; $i -lt $lines.Count; $i++) {
                                                                if ($lines[$i].IsSim) { $firstSim = $i; break }
                                                }
                                                # Thick border between the flights and the sims (row 1 is the header)
                                                if ($firstSim -gt 0) {
                                                                $border = $ws.Cells[($firstSim + 2), 1, ($firstSim + 2), $ws.Dimension.End.Column].Style.Border.Top
                                                                $border.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thick
                                                                $border.Color.SetColor([System.Drawing.Color]::Black)
                                                }
                                                $written.Add($sheet)
                                }

                                # Day tabs in date order (names come from Get-DaySheetName); any other tabs stay in front
                                $dayTabs = foreach ($w in $package.Workbook.Worksheets) {
                                                $date = [datetime]::MinValue
                                                if ([datetime]::TryParseExact($w.Name, 'dddd. MMMM d, yyyy', [cultureinfo]::CurrentCulture, [System.Globalization.DateTimeStyles]::None, [ref]$date)) {
                                                                [PSCustomObject]@{ Name = $w.Name; Date = $date }
                                                }
                                }
                                foreach ($t in @($dayTabs | Sort-Object Date)) { $package.Workbook.Worksheets.MoveToEnd($t.Name) }

                                # Open on the first day just exported. EPPlus 4.5's TabSelected = $true also
                                # unselects the sheet itself; TabSelectedMulti selects it without clearing.
                                foreach ($w in $package.Workbook.Worksheets) { $w.View.TabSelected = $false }
                                $view = $package.Workbook.Worksheets[$written[0]].View
                                if ($null -ne $view.PSObject.Properties['TabSelectedMulti']) { $view.TabSelectedMulti = $true } else { $view.TabSelected = $true }

                                Close-ExcelPackage -ExcelPackage $package
                                $package = $null
                                Write-Host ("ATIS written to {0}: {1}" -f $FilePath, ($written -join ', ')) -ForegroundColor Green
                }
                catch {
                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                # Export-FaisOutput puts every file back when this fails
                                throw "ATIS was not written: $($_.Exception.Message)"
                }
}


# ==========================================
# TEAMS / ONEDRIVE DAILY SHEETS (optional, off by default)
# ==========================================
function Get-DaySheetName {
                param(
                                [Parameter(Mandatory = $true)]
                                [datetime]$Date
                )
                # Returns the worksheet title in the form Wednesday. September 23, 2026
                return $Date.ToString("dddd. MMMM d, yyyy")
}

function Export-DailyScheduleSheets {
                [CmdletBinding()]
                param(
                                [Parameter(Mandatory = $true)]
                                [array]$ScheduleData,
                                [Parameter(Mandatory = $true)]
                                [string]$TargetFolder,
                                [string]$FileName = "TESTING ATIS NOT OFFICIAL.xlsx"
                )
                if (-not (Test-Path -Path $TargetFolder -PathType Container)) {
                                New-Item -Path $TargetFolder -ItemType Directory -Force | Out-Null
                }
                if (-not $FileName.EndsWith(".xlsx", [System.StringComparison]::OrdinalIgnoreCase)) {
                                $FileName = "$FileName.xlsx"
                }

                $fullPath = Join-Path -Path $TargetFolder -ChildPath $FileName
                Write-Host ("[DailyExport] Writing day sheets to {0}" -f $fullPath) -ForegroundColor Cyan

                # Temporary local workbook so OneDrive cannot interrupt the write
                $tempDir = if ($env:TEMP) { $env:TEMP } else { [System.IO.Path]::GetTempPath() }
                $tempPath = Join-Path -Path $tempDir -ChildPath ("ATIS_DailySchedule_" + [guid]::NewGuid().ToString() + ".xlsx")
                try {
                                if (Test-Path -Path $fullPath -PathType Leaf) {
                                                Copy-Item -Path $fullPath -Destination $tempPath -Force -ErrorAction Stop
                                }

                                $byDay = @{}
                                foreach ($sortie in $ScheduleData) {
                                                $day = Parse-ETD $sortie.ETD
                                                if ($null -eq $day) { continue }
                                                $key = $day.ToString("yyyy-MM-dd")
                                                if (-not $byDay.ContainsKey($key)) { $byDay[$key] = New-Object System.Collections.Generic.List[object] }
                                                $byDay[$key].Add([PSCustomObject]@{
                                                                ETD        = $sortie.ETD
                                                                Instructor = $sortie.Instructor
                                                                SortieType = $sortie.SortieType
                                                                Student    = $sortie.Student
                                                                Mission    = $sortie.Mission
                                                                Callsign   = $sortie.Callsign
                                                                Num        = $sortie.Num
                                                                Notes      = $sortie.Notes
                                                })
                                }

                                # Each exported day replaces its own sheet (a re-exported day never shows its old lines too)
                                foreach ($dayKey in ($byDay.Keys | Sort-Object)) {
                                                $dayDate = [datetime]::ParseExact($dayKey, "yyyy-MM-dd", $null)
                                                $sheetName = Get-DaySheetName -Date $dayDate
                                                $dayRows = @($byDay[$dayKey].ToArray() | Sort-Object { Parse-ETD $_.ETD })
                                                $dayRows | Export-Excel -Path $tempPath -WorksheetName $sheetName -AutoSize -ClearSheet
                                                Write-Host ("[DailyExport] Wrote sheet '{0}' with {1} rows" -f $sheetName, $dayRows.Count) -ForegroundColor Green
                                }

                                Copy-Item -Path $tempPath -Destination $fullPath -Force -ErrorAction Stop
                                Write-Host ("[DailyExport] Successfully updated {0}" -f $fullPath) -ForegroundColor Green
                }
                catch {
                                Write-Host ("[DailyExport] Failed to write schedule: {0}" -f $_.Exception.Message) -ForegroundColor Magenta
                }
                finally {
                                if (Test-Path -Path $tempPath) { Remove-Item -Path $tempPath -Force -ErrorAction SilentlyContinue }
                }
}


# ==========================================
# FINAL OUTPUT
# ==========================================

# Runs -Action. If it throws, every file in -Files goes back to how it was before (a file
# that didn't exist is removed), so a write that fails part-way leaves nothing half-done.
# The error is rethrown.
function Invoke-WithFileBackup {
                param (
                                [string[]]$Files,
                                [Parameter(Mandatory)] [scriptblock]$Action
                )

                $backupOf = @{}
                try {
                                foreach ($target in $Files) {
                                                if ([string]::IsNullOrWhiteSpace($target)) { continue }
                                                if (Test-Path -LiteralPath $target) {
                                                                $copy = Join-Path ([System.IO.Path]::GetTempPath()) ('FAIS_' + [guid]::NewGuid().ToString('N') + [System.IO.Path]::GetExtension($target))
                                                                Copy-Item -LiteralPath $target -Destination $copy -Force -ErrorAction Stop
                                                                $backupOf[$target] = $copy
                                                }
                                                else {
                                                                $backupOf[$target] = $null
                                                }
                                }
                                & $Action
                }
                catch {
                                foreach ($target in @($backupOf.Keys)) {
                                                try {
                                                                if ($null -ne $backupOf[$target]) { Copy-Item -LiteralPath $backupOf[$target] -Destination $target -Force -ErrorAction Stop }
                                                                elseif (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force -ErrorAction Stop }
                                                }
                                                catch {
                                                                Write-Warning "Could not put $target back the way it was: $($_.Exception.Message)"
                                                }
                                }
                                throw
                }
                finally {
                                foreach ($copy in @($backupOf.Values)) {
                                                if ($null -ne $copy -and (Test-Path -LiteralPath $copy)) { Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue }
                                }
                }
}

function Get-OutputSetting {
                param ($Settings, [string]$Name, $Default)

                if ($null -ne $Settings -and $Settings -is [System.Collections.IDictionary] -and $Settings.Contains($Name)) { return $Settings[$Name] }
                return $Default
}

# Writes everything a run produces, or nothing: MasterSchedule, each student's syllabus
# tab, SimDebt, DiscontinuityScore, the unsat flags that changed and the String Tracker to MasterData, ATIS, then the optional Teams
# copy. If any write fails, all of them are put back as they were.
# Only the days that were filled (-Days; default: every day in the fill) are written:
# MasterSchedule keeps the other days already exported (from today on, plus KeepPastDays),
# and ATIS keeps their tabs. Each file open in Excel is saved and closed first
# (SaveAndCloseExcel) and opened again afterwards (ReopenExcel).
# Returns $true when everything was written.
function Export-FaisOutput {
                param (
                                [Parameter(Mandatory)] $FillResult,
                                [Parameter(Mandatory)] [string]$OutputPath,
                                [Parameter(Mandatory)] [string]$MasterDataPath,
                                [string]$AtisPath,
                                $Settings = @{},
                                [scriptblock]$LockedPrompt,
                                [string[]]$Days = @(),
                                [datetime]$Today = (Get-Date),
                                [array]$Instructors = @()
                )

                $allRows = @(ConvertTo-ExportRows -Schedule $FillResult.Schedule)
                if ($Days.Count -eq 0 -and $null -ne $FillResult.PSObject.Properties['Days']) { $Days = @($FillResult.Days) }
                if ($Days.Count -eq 0) { $Days = @($allRows | ForEach-Object { Get-ExportRowDay $_ } | Where-Object { $_ } | Sort-Object -Unique) }
                $rows = @($allRows | Where-Object { $Days -contains (Get-ExportRowDay $_) })

                $debts = @{}
                $discs = @{}
                foreach ($s in $FillResult.Students) {
                                if ([string]::IsNullOrWhiteSpace([string]$s.Name)) { continue }
                                $debts[([string]$s.Name).Trim()] = [double]$s.SimDebt
                                $disc = Get-OptionalProperty $s 'DiscontinuityScore' $null
                                if ($null -ne $disc -and [string]$disc -ne '') { $discs[([string]$s.Name).Trim()] = [double]$disc }
                }
                $flags = Get-UnsatFlagUpdates -Students $FillResult.Students
                $absences = @(Get-PendingStudentAbsences -Students $FillResult.Students)

                $writeAtis = -not [string]::IsNullOrWhiteSpace($AtisPath)
                if ($writeAtis) { $writeAtis = [bool](Get-OutputSetting $Settings 'WriteAtis' $true) }
                $useExcel = [bool](Get-OutputSetting $Settings 'SaveAndCloseExcel' $true)
                $reopen = [bool](Get-OutputSetting $Settings 'ReopenExcel' $true)
                $keepPast = [int](Get-OutputSetting $Settings 'KeepPastDays' 0)
                $outFiles = @($OutputPath, $MasterDataPath)
                if ($writeAtis) { $outFiles += $AtisPath }

                if (-not (Test-Path -LiteralPath $MasterDataPath)) {
                                Write-Warning "MasterData.xlsx was not found at $MasterDataPath, so nothing was written."
                                return $false
                }

                $closed = New-Object System.Collections.Generic.List[string]
                try {
                                if ($useExcel -and [bool](Get-OutputSetting $Settings 'CloseAllExcelWorkbooks' $false)) {
                                                Write-Host "Saving and closing every open Excel workbook before writing..." -ForegroundColor Cyan
                                                foreach ($r in @(Close-FaisExcelFiles -All)) {
                                                                if ($r.Closed -and $r.Path -and (Test-Path -LiteralPath $r.Path -ErrorAction SilentlyContinue)) { $closed.Add($r.Path) }
                                                }
                                }
                                foreach ($file in $outFiles) {
                                                if (-not (Request-FaisFileWritable -Path $file -Prompt $LockedPrompt -Closed $closed -NoExcel:(-not $useExcel))) {
                                                                Write-Warning "$file is still open, so nothing was written."
                                                                return $false
                                                }
                                }

                                # The other days already in MasterSchedule stay; past days drop off
                                $existing = @(Read-MasterScheduleRows -Path $OutputPath)
                                $keepFrom = $Today.Date.AddDays(-[math]::Max(0, $keepPast)).ToString('yyyy-MM-dd')
                                $merged = @(Merge-MasterScheduleRows -Existing $existing -New $rows -Days $Days -KeepFromDay $keepFrom)

                                try {
                                                Invoke-WithFileBackup -Files $outFiles -Action {
                                                                Export-FormattedMasterSchedule -ScheduleData $merged -FilePath $OutputPath -WorksheetName 'MasterSchedule'
                                                                Export-StudentSyllabusTabs -Students $FillResult.Students -FilePath $OutputPath
                                                                Set-MasterScheduleFirst -FilePath $OutputPath
                                                                Update-MasterDataStudents -MasterDataPath $MasterDataPath -SimDebtByName $debts -DiscontinuityByName $discs -FlagsByName $flags
                                                                Update-StringTracker -MasterDataPath $MasterDataPath -Students $FillResult.Students -Instructors $Instructors
                                                                if ($absences.Count -gt 0) { Add-MasterDataAbsences -MasterDataPath $MasterDataPath -Absences $absences }
                                                                if ($writeAtis) { Export-AtisWorkbook -ScheduleData $rows -FilePath $AtisPath }
                                                }
                                }
                                catch {
                                                Write-Warning "Export failed, so OutputSchedule, MasterData and ATIS were left as they were: $($_.Exception.Message)"
                                                return $false
                                }

                                $wrote = @($Days | ForEach-Object { $d = $_; "{0} ({1} lines)" -f (Format-ExportDay $d), @($rows | Where-Object { (Get-ExportRowDay $_) -eq $d }).Count })
                                Write-Host ("MasterSchedule: wrote {0}." -f ($wrote -join ', ')) -ForegroundColor Green
                                $otherDays = @($merged | ForEach-Object { Get-ExportRowDay $_ } | Where-Object { $_ -and $Days -notcontains $_ } | Sort-Object -Unique)
                                if ($otherDays.Count -gt 0) { Write-Host ("MasterSchedule: kept {0} as exported before." -f (@($otherDays | ForEach-Object { Format-ExportDay $_ }) -join ', ')) -ForegroundColor Green }
                                foreach ($a in $absences) {
                                                $a.InMasterData = $true
                                                Write-Host "  Absence added for $($a.Student): $(Format-AbsenceTime $a)" -ForegroundColor Cyan
                                }
                                foreach ($name in @($flags.Keys | Sort-Object)) {
                                                foreach ($key in @($flags[$name].Keys | Sort-Object)) {
                                                                $what = if ($flags[$name][$key]) { 'set' } else { 'cleared (cleaned up on this schedule)' }
                                                                Write-Host "  $key $what for $name" -ForegroundColor Cyan
                                                }
                                }

                                $teamsFolder = [string](Get-OutputSetting $Settings 'TeamsFolder' '')
                                if ([bool](Get-OutputSetting $Settings 'PublishToTeams' $false) -and -not [string]::IsNullOrWhiteSpace($teamsFolder)) {
                                                $teamsFile = [string](Get-OutputSetting $Settings 'TeamsFileName' 'TESTING ATIS NOT OFFICIAL.xlsx')
                                                if ([string]::IsNullOrWhiteSpace($teamsFile)) { $teamsFile = 'TESTING ATIS NOT OFFICIAL.xlsx' }
                                                if (-not $teamsFile.EndsWith('.xlsx', [System.StringComparison]::OrdinalIgnoreCase)) { $teamsFile = "$teamsFile.xlsx" }
                                                [void](Request-FaisFileWritable -Path (Join-Path $teamsFolder $teamsFile) -Prompt $LockedPrompt -Closed $closed -NoExcel:(-not $useExcel))
                                                Export-DailyScheduleSheets -ScheduleData $rows -TargetFolder $teamsFolder -FileName $teamsFile
                                }
                                return $true
                }
                finally {
                                if ($reopen -and $closed.Count -gt 0) { Open-FaisWorkbooks -Path $closed.ToArray() }
                }
}
