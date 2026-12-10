# SYLLABUSIMPORT.PSM1 DIRECTORY:
#             "Update Syllabi": reads a training file (the day's flying schedule or the Big
#             Board), works out which one it is, and brings each FAIS student's syllabus in
#             line with it: on the board, on their OutputSchedule tab and in their SimDebt
#             and DiscontinuityScore. Add Students reads Big Boards the same way (Upload Big
#             Boards): everyone on them, as new students who start with their progress
# Read-TrainingFile / Get-SheetBlock / ConvertTo-TrainingEtd
# Find-DailyScheduleHeadings / Read-DailyScheduleSheet / Find-BigBoardHeadings / Read-BigBoardSheet / Get-BigBoardInstructor
# ConvertTo-NameWords / ConvertTo-PersonName / Get-GivenNameMatch / Get-PersonNameMatch
# New-PersonIndex / Find-PersonMatch / Resolve-TrainingStudents / Resolve-TrainingInstructor
# Get-SyllabusUpdatePlan / Get-SyllabusTargetResult / New-SyllabusChange
# Update-SyllabusTabTargets / Invoke-SyllabusUpdate / Save-SyllabusUpdate / Format-SyllabusUpdateSummary
# ConvertTo-LastFirstName / Read-BigBoardStudents / Resolve-BigBoardPeople / Get-BigBoardMaybe
# Add-BigBoardFacts / Add-BigBoardNameLines / Format-BigBoardUpload / New-BigBoardSyllabusRows
#   (Add Students: Upload Big Boards)
#
# The rules:
#  - Flying schedule (its Flying and Sims tabs): a student's line with a Line Status of CM or
#    EXEC marks its mission complete with the line's IP and ETD; INC or CX makes sure it is not
#    complete. Any other status (or none) changes nothing.
#  - Big Board: anything in an event's columns marks that event complete with the entry's IP and
#    date; nothing there makes sure it is not complete. An event FAIS has planned for later than
#    now is left alone (the Big Board can't show it yet).
#  - Only events in the student's syllabus change; every other event or column is ignored.


# What a line's status on the flying schedule means for its event
$script:CompleteStatuses = @('CM', 'EXEC')
$script:NotCompleteStatuses = @('INC', 'CX')

# Flying schedule headings (letters and digits only, lower case), best first
$script:DailyScheduleHeadings = [ordered]@{
                Student    = @('student', 'studentname')
                Mission    = @('mission', 'eventname', 'event')
                Instructor = @('instructor', 'simulatorinstructor', 'simip', 'ipname')
                ETD        = @('etd', 'starttime', 'startdatetime', 'start')
                Status     = @('linestatus', 'scheduledlinestatus')
}

# Big Board columns that describe the student rather than an event
$script:BigBoardInfoHeadings = @('track', 'org', 'organization', 'class', 'flight')


# =================================================================================
#  READING THE FILE
# =================================================================================

# Reads a training file and works out what it is. Returns
#   {Path; Kind ('DailySchedule' / 'BigBoard' / ''); Label; Day; Sheets; Events; Facts; People; Error}
# Each fact: {Student; Mission; Complete; Explicit; Status; Instructor; ETD ([datetime] or $null)}
#   Explicit is $false only for the Big Board's empty columns (they never take back an event
#   FAIS has planned for later). People: everyone the file lists, matched to students later.
function Read-TrainingFile {
                param ([string]$Path)

                $result = [PSCustomObject]@{ Path = $Path; Kind = ''; Label = ''; Day = $null; Sheets = @(); Events = @(); Facts = @(); People = @(); Error = '' }
                $fileName = [System.IO.Path]::GetFileName([string]$Path)
                if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) {
                                $result.Error = "$Path was not found."
                                return $result
                }

                $book = Open-FaisWorkbookForRead -Path $Path
                try {
                                if ($null -eq $book.Package) {
                                                $result.Error = "Could not open $fileName ($($book.Error)). Pick the .xlsx file."
                                                return $result
                                }
                                $sheets = @($book.Package.Workbook.Worksheets | Where-Object { $null -ne $_.Dimension })

                                # The flying schedule: every tab with Student, Mission and Line Status columns (Flying, Sims)
                                $tabs = @(foreach ($ws in $sheets) {
                                                $headings = Find-DailyScheduleHeadings $ws
                                                if ($null -ne $headings) { Read-DailyScheduleSheet -Worksheet $ws -Headings $headings }
                                })
                                if ($tabs.Count -gt 0) {
                                                $result.Kind = 'DailySchedule'
                                                $result.Sheets = @($tabs | ForEach-Object { $_.Name })
                                                $result.Facts = @($tabs | ForEach-Object { $_.Facts })
                                                $result.People = @($tabs | ForEach-Object { $_.People } | Sort-Object -Unique)
                                                $days = @($tabs | Where-Object { $null -ne $_.Day } | ForEach-Object { $_.Day })
                                                if ($days.Count -gt 0) { $result.Day = $days[0] }
                                                $result.Label = if ($null -ne $result.Day) { "Flying schedule for $($result.Day.ToString('ddd dd MMM yyyy'))" } else { 'Flying schedule' }
                                                return $result
                                }

                                foreach ($ws in $sheets) {
                                                $headings = Find-BigBoardHeadings $ws
                                                if ($null -eq $headings) { continue }
                                                $board = Read-BigBoardSheet -Worksheet $ws -Headings $headings
                                                $result.Kind = 'BigBoard'
                                                $result.Sheets = @($ws.Name)
                                                $result.Events = @($headings.Events | ForEach-Object { $_.Name })
                                                $result.Facts = $board.Facts
                                                $result.People = $board.People
                                                $result.Label = if ($board.Title) { "Big Board ($($board.Title))" } else { 'Big Board' }
                                                return $result
                                }
                                $result.Error = "$fileName is not a flying schedule (Flying / Sims tabs with Student, Mission and Line Status columns) or a Big Board (a Student Name column followed by the events), so nothing was changed."
                } catch {
                                $result.Error = "Could not read $fileName : $($_.Exception.Message)"
                } finally {
                                Close-FaisWorkbookForRead $book
                }
                return $result
}

# Cell values from row 1 / column 1 to -ToRow / -ToCol as a 2-D array, [row, column] from 0
function Get-SheetBlock {
                param ($Worksheet, [int]$ToRow, [int]$ToCol)

                $v = $Worksheet.Cells[1, 1, $ToRow, $ToCol].Value
                if ($v -is [System.Array] -and $v.Rank -eq 2) { return , $v }
                $one = New-Object 'object[,]' 1, 1
                $one[0, 0] = $v
                return , $one
}

# A training file's date / time cell as [datetime], or $null. Reads real dates, Excel serials,
# the Big Board's "07-24-2026-1500", and times with no date (put on -Day; $null without one).
function ConvertTo-TrainingEtd {
                param ($Value, $Day)

                $text = ConvertTo-ScheduleCellText $Value
                if ($text -match '^\d{1,2}-\d{1,2}-\d{4}-\d{4}$') {
                                $dt = [datetime]::MinValue
                                if ([datetime]::TryParseExact($text, 'M-d-yyyy-HHmm', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt }
                                return $null
                }
                $tv = ConvertTo-FaisTimeValue $Value
                if ($null -eq $tv) { return $null }
                if ($tv.HasDate) { return $tv.Value }
                if ($null -ne $Day) { return ([datetime]$Day).Date.Add($tv.Value.TimeOfDay) }
                return $null
}


# =================================================================================
#  THE FLYING SCHEDULE
#  One tab per kind of line (Flying, Sims, ...), headings on the first row. The Flying tab
#  has Student / Mission / Instructor / ETD / Line Status; the Sims tab has Student /
#  Event Name / Simulator Instructor / Start Time / Scheduled Line Status.
# =================================================================================

# A flying schedule tab's heading row: {Row; Columns (field -> column)}, or $null when none of
# its first 10 rows has Student, Mission (or Event Name) and Line Status headings
function Find-DailyScheduleHeadings {
                param ($Worksheet)

                $lastRow = [math]::Min(10, $Worksheet.Dimension.End.Row)
                $lastCol = $Worksheet.Dimension.End.Column
                $values = Get-SheetBlock -Worksheet $Worksheet -ToRow $lastRow -ToCol $lastCol
                for ($r = 0; $r -lt $lastRow; $r++) {
                                # heading -> its first column
                                $at = @{}
                                for ($c = $lastCol - 1; $c -ge 0; $c--) {
                                                $v = $values[$r, $c]
                                                if ($null -eq $v) { continue }
                                                $key = ((ConvertTo-ScheduleCellText $v) -replace '[^a-zA-Z0-9]', '').ToLowerInvariant()
                                                if ($key -ne '') { $at[$key] = $c + 1 }
                                }
                                $map = @{}
                                foreach ($field in $script:DailyScheduleHeadings.Keys) {
                                                foreach ($heading in $script:DailyScheduleHeadings[$field]) {
                                                                if ($at.ContainsKey($heading)) { $map[$field] = $at[$heading]; break }
                                                }
                                }
                                if ($map.ContainsKey('Student') -and $map.ContainsKey('Mission') -and $map.ContainsKey('Status')) {
                                                return [PSCustomObject]@{ Row = $r + 1; Columns = $map }
                                }
                }
                return $null
}

# One flying schedule tab: {Name; Day; Facts; People}. A line is a fact when it has a student,
# a mission and a Line Status of CM / EXEC (complete) or INC / CX (not complete).
# An ETD with no date takes the tab's date ("Flying (21-Sep-2026)").
function Read-DailyScheduleSheet {
                param ($Worksheet, $Headings)

                $day = $null
                if ($Worksheet.Name -match '\((\d{1,2}-[A-Za-z]{3}-\d{4})\)') {
                                $parsed = [datetime]::MinValue
                                if ([datetime]::TryParseExact($Matches[1], 'd-MMM-yyyy', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) { $day = $parsed }
                }
                $lastRow = $Worksheet.Dimension.End.Row
                $values = Get-SheetBlock -Worksheet $Worksheet -ToRow $lastRow -ToCol $Worksheet.Dimension.End.Column
                $col = $Headings.Columns

                $facts = New-Object System.Collections.Generic.List[object]
                $people = New-Object System.Collections.Generic.List[string]
                # Row index r (from 0) is sheet row r + 1, so the lines start at index Row
                for ($r = $Headings.Row; $r -lt $lastRow; $r++) {
                                $student = ConvertTo-ScheduleCellText $values[$r, ($col.Student - 1)]
                                if ($student -eq '' -or (Test-IsSentinelStudent $student)) { continue }
                                $people.Add($student)
                                $status = (ConvertTo-ScheduleCellText $values[$r, ($col.Status - 1)]).ToUpperInvariant()
                                $complete = ($script:CompleteStatuses -contains $status)
                                if (-not $complete -and $script:NotCompleteStatuses -notcontains $status) { continue }
                                $mission = ConvertTo-ScheduleCellText $values[$r, ($col.Mission - 1)]
                                if ($mission -eq '') { continue }
                                $ip = if ($col.ContainsKey('Instructor')) { ConvertTo-ScheduleCellText $values[$r, ($col.Instructor - 1)] } else { '' }
                                $etd = if ($col.ContainsKey('ETD')) { ConvertTo-TrainingEtd -Value $values[$r, ($col.ETD - 1)] -Day $day } else { $null }
                                if ($null -eq $day -and $null -ne $etd) { $day = $etd.Date }
                                $facts.Add([PSCustomObject]@{ Student = $student; Mission = $mission; Complete = $complete; Explicit = $true; Status = $status; Instructor = $ip; ETD = $etd })
                }
                return [PSCustomObject]@{ Name = $Worksheet.Name; Day = $day; Facts = $facts.ToArray(); People = $people.ToArray() }
}


# =================================================================================
#  THE BIG BOARD
#  One row per student under a heading row: Student Name, Track, Org, Class, then one
#  heading per event (BA101, FT5001, ...) over a block of columns. A flown event fills
#  its block: date "MM-DD-YYYY-HHMM", status (Complete), grade, IP.
# =================================================================================

# The Big Board's heading row: {Row; StudentCol; Events (each {Name; First; Last} column)}, or
# $null. It is the first row (of the first 20) with a Student Name heading and at least three
# event codes after it; each heading to its right starts a block that runs to the next heading.
function Find-BigBoardHeadings {
                param ($Worksheet)

                $lastRow = [math]::Min(20, $Worksheet.Dimension.End.Row)
                $lastCol = $Worksheet.Dimension.End.Column
                $values = Get-SheetBlock -Worksheet $Worksheet -ToRow $lastRow -ToCol $lastCol
                for ($r = 0; $r -lt $lastRow; $r++) {
                                $studentCol = 0
                                for ($c = 0; $c -lt $lastCol; $c++) {
                                                $v = $values[$r, $c]
                                                if ($null -eq $v) { continue }
                                                $key = ((ConvertTo-ScheduleCellText $v) -replace '[^a-zA-Z0-9]', '').ToLowerInvariant()
                                                if ($key -eq 'studentname' -or $key -eq 'student') { $studentCol = $c + 1; break }
                                }
                                if ($studentCol -eq 0) { continue }

                                $starts = @(for ($c = $studentCol; $c -lt $lastCol; $c++) { $v = $values[$r, $c]; if ($null -ne $v -and (ConvertTo-ScheduleCellText $v) -ne '') { $c + 1 } })
                                $events = New-Object System.Collections.Generic.List[object]
                                for ($i = 0; $i -lt $starts.Count; $i++) {
                                                $name = ConvertTo-ScheduleCellText $values[$r, ($starts[$i] - 1)]
                                                if ($script:BigBoardInfoHeadings -contains (($name -replace '[^a-zA-Z0-9]', '').ToLowerInvariant())) { continue }
                                                $last = if ($i + 1 -lt $starts.Count) { $starts[$i + 1] - 1 } else { $lastCol }
                                                $events.Add([PSCustomObject]@{ Name = $name; First = $starts[$i]; Last = $last })
                                }
                                $codes = @($events.ToArray() | Where-Object { $_.Name -match '^[A-Za-z]{1,4}\d{2,5}' })
                                if ($codes.Count -lt 3) { continue }
                                return [PSCustomObject]@{ Row = $r + 1; StudentCol = $studentCol; Events = $events.ToArray() }
                }
                return $null
}

# The Big Board's students: {Title; Facts; People}. Each student gets one fact per event:
# complete when anything is in the event's columns (its first cell is the date), with that
# date as the ETD and the entry's IP as the instructor; not complete when they are empty.
function Read-BigBoardSheet {
                param ($Worksheet, $Headings)

                $lastRow = $Worksheet.Dimension.End.Row
                $lastCol = $Worksheet.Dimension.End.Column
                $values = Get-SheetBlock -Worksheet $Worksheet -ToRow $lastRow -ToCol $lastCol

                # The title above the headings ("Scheduling Aid for Organization ...")
                $title = ''
                for ($r = 0; $r -lt $Headings.Row - 1 -and $title -eq ''; $r++) {
                                for ($c = 0; $c -lt $lastCol; $c++) {
                                                if ($null -eq $values[$r, $c]) { continue }
                                                $title = ConvertTo-ScheduleCellText $values[$r, $c]
                                                if ($title -ne '') { break }
                                }
                }

                $facts = New-Object System.Collections.Generic.List[object]
                $people = New-Object System.Collections.Generic.List[string]
                $texts = New-Object System.Collections.Generic.List[string]
                for ($r = $Headings.Row; $r -lt $lastRow; $r++) {
                                $student = ConvertTo-ScheduleCellText $values[$r, ($Headings.StudentCol - 1)]
                                if ($student -eq '' -or (Test-IsSentinelStudent $student)) { continue }
                                $people.Add($student)
                                foreach ($ev in $Headings.Events) {
                                                $etd = $null
                                                $texts.Clear()
                                                for ($c = $ev.First - 1; $c -lt $ev.Last; $c++) {
                                                                # Most cells are empty: test them here rather than in a function call
                                                                $v = $values[$r, $c]
                                                                if ($null -eq $v) { continue }
                                                                $text = if ($v -is [string]) { $v.Trim() } else { ConvertTo-ScheduleCellText $v }
                                                                if ($text -eq '') { continue }
                                                                if ($texts.Count -eq 0 -and $null -eq $etd) {
                                                                                $etd = ConvertTo-TrainingEtd -Value $v
                                                                                if ($null -ne $etd) { continue }
                                                                }
                                                                $texts.Add($text)
                                                }
                                                $has = ($null -ne $etd -or $texts.Count -gt 0)
                                                $ip = if ($has) { Get-BigBoardInstructor -Texts $texts.ToArray() } else { '' }
                                                $facts.Add([PSCustomObject]@{ Student = $student; Mission = $ev.Name; Complete = $has; Explicit = $has; Status = ''; Instructor = $ip; ETD = $etd })
                                }
                }
                return [PSCustomObject]@{ Title = $title; Facts = $facts.ToArray(); People = $people.ToArray() }
}

# The IP in a Big Board entry: its last text that is not a status (Complete), a grade
# (G, E, U) or a number
function Get-BigBoardInstructor {
                param ([string[]]$Texts = @())

                for ($i = $Texts.Count - 1; $i -ge 0; $i--) {
                                $t = $Texts[$i]
                                if ($t -match '^[A-Za-z]{1,2}$' -or $t -match '^(?i)((in)?completed?|inc|exec|cnx|sched(uled)?)$') { continue }
                                if ($t -notmatch '[A-Za-z]{2}') { continue }
                                return $t
                }
                return ''
}


# =================================================================================
#  WHO IS WHO
#  Names come written different ways: "Quill, Casey B. [2d Lt]" (the flying schedule),
#  "Quill, Casey" or just "Quill" (MasterData), "Casey B. Quill" (the Big Board). A name with
#  a comma is last name, then first names. A name without one is read every way it can be:
#  first names then a last name of one or more words, a last name on its own ("Quill",
#  "Vega Ortiz"), and - only when nothing else fits - a last name then first names.
#  The flying schedule lists the whole wing, so a student is matched on more than a last
#  name whenever both names have more than a last name.
# =================================================================================

# Words that are never part of a name: ranks, titles and suffixes (a rank in [ ] or ( ) goes whole)
$script:NameDropWords = @('2d', '2nd', '1st', '2lt', '1lt', 'lt', 'ltc', 'col', 'capt', 'cpt', 'maj', 'ltjg', 'lcdr', 'cdr', 'civ',
                'mr', 'mrs', 'ms', 'dr', 'usaf', 'usn', 'usmc', 'ret', 'jr', 'sr', 'ii', 'iii', 'iv')

# How two names match, best first. Reversed: one of them was read last name first, with no comma.
$script:NameMatchKinds = @('Exact', 'Given', 'LastOnly', 'ReversedExact', 'ReversedGiven')

# Part of a name as lower-case words: periods and apostrophes go, hyphens and other marks split
# words, and ranks / titles / suffixes are dropped
function ConvertTo-NameWords {
                param ([string]$Text)

                $s = ($Text.ToLowerInvariant() -replace "['.]", '') -replace '[^\p{L}\p{Nd}]', ' '
                return @($s -split '\s+' | Where-Object { $_ -ne '' -and $script:NameDropWords -notcontains $_ })
}

# Every way a name can be read: {Key (the whole name, to tell people apart); Readings}, each
# reading {Last; Given (words); Reversed}. For example:
#   "Quill, Casey B. [2d Lt]" -> quill / casey b
#   "Quill"                   -> quill
#   "Casey B. Quill"          -> casey b quill (all last name); quill / casey b; and, reversed,
#                                casey / b quill (a last name never starts with an initial)
function ConvertTo-PersonName {
                param ([string]$Name)

                $text = ([string]$Name -replace '\[[^\]]*\]', ' ') -replace '\([^\)]*\)', ' '
                $readings = New-Object System.Collections.Generic.List[object]
                $comma = $text.IndexOf(',')
                if ($comma -ge 0) {
                                $last = @(ConvertTo-NameWords $text.Substring(0, $comma))
                                $given = @(ConvertTo-NameWords $text.Substring($comma + 1))
                                if ($last.Count -gt 0) { $readings.Add([PSCustomObject]@{ Last = ($last -join ' '); Given = $given; Reversed = $false }) }
                                return [PSCustomObject]@{ Key = (($last -join ' ') + '|' + ($given -join ' ')); Readings = $readings.ToArray() }
                }

                $words = @(ConvertTo-NameWords $text)
                $n = $words.Count
                if ($n -gt 0) { $readings.Add([PSCustomObject]@{ Last = ($words -join ' '); Given = @(); Reversed = $false }) }
                for ($k = 1; $k -lt $n; $k++) {
                                $front = @($words[0..($k - 1)])
                                $back = @($words[$k..($n - 1)])
                                # First names, then the last name ("Casey B. Quill", "Ana M. Vega Ortiz")
                                if ($back[0].Length -gt 1) { $readings.Add([PSCustomObject]@{ Last = ($back -join ' '); Given = $front; Reversed = $false }) }
                                # Last name, then first names ("Quill Casey B")
                                if ($front[0].Length -gt 1) { $readings.Add([PSCustomObject]@{ Last = ($front -join ' '); Given = $back; Reversed = $true }) }
                }
                return [PSCustomObject]@{ Key = ($words -join ' '); Readings = $readings.ToArray() }
}

# How two lists of first names agree: 'Exact' (the same, or both none), 'LastOnly' (one has
# none), 'Given' (word by word as far as both go, an initial agreeing with any name it starts:
# "c" = "casey"), or '' (they differ)
function Get-GivenNameMatch {
                param ([string[]]$A = @(), [string[]]$B = @())

                if ($A.Count -eq 0 -and $B.Count -eq 0) { return 'Exact' }
                if ($A.Count -eq 0 -or $B.Count -eq 0) { return 'LastOnly' }
                if (($A -join ' ') -eq ($B -join ' ')) { return 'Exact' }
                $n = [math]::Min($A.Count, $B.Count)
                for ($i = 0; $i -lt $n; $i++) {
                                $x = [string]$A[$i]
                                $y = [string]$B[$i]
                                if ($x -eq $y) { continue }
                                if (($x.Length -eq 1 -and $y.StartsWith($x)) -or ($y.Length -eq 1 -and $x.StartsWith($y))) { continue }
                                return ''
                }
                return 'Given'
}

# How a FAIS name (-Known) matches a name from a file (-Other), both from ConvertTo-PersonName:
# the best of every pair of their readings with the same last name, as {Kind (NameMatchKinds);
# Last}, or $null when they can't be the same person. A reading taken last name first only
# counts when both names have first names and they agree.
function Get-PersonNameMatch {
                param ($Known, $Other)

                $best = -1
                $bestLast = ''
                foreach ($a in @($Known.Readings)) {
                                foreach ($b in @($Other.Readings)) {
                                                if ($a.Last -ne $b.Last) { continue }
                                                $kind = Get-GivenNameMatch -A $a.Given -B $b.Given
                                                if ($kind -eq '') { continue }
                                                if ($a.Reversed -or $b.Reversed) {
                                                                if ($kind -eq 'LastOnly') { continue }
                                                                $kind = "Reversed$kind"
                                                }
                                                $rank = [array]::IndexOf($script:NameMatchKinds, $kind)
                                                if ($best -lt 0 -or $rank -lt $best) { $best = $rank; $bestLast = $a.Last }
                                }
                }
                if ($best -lt 0) { return $null }
                return [PSCustomObject]@{ Kind = $script:NameMatchKinds[$best]; Last = $bestLast }
}

# FAIS people (students or instructors: anything with a Name) by every last name their name
# can be read with, for Find-PersonMatch
function New-PersonIndex {
                param ([array]$Items = @())

                $index = @{}
                $id = 0
                foreach ($item in $Items) {
                                if ($null -eq $item -or [string]::IsNullOrWhiteSpace([string]$item.Name)) { continue }
                                $person = ConvertTo-PersonName ([string]$item.Name)
                                $entry = [PSCustomObject]@{ Id = $id; Item = $item; Person = $person }
                                $id++
                                foreach ($last in @($person.Readings | ForEach-Object { $_.Last } | Select-Object -Unique)) {
                                                if (-not $index.ContainsKey($last)) { $index[$last] = New-Object System.Collections.Generic.List[object] }
                                                $index[$last].Add($entry)
                                }
                }
                return $index
}

# The FAIS people (from New-PersonIndex) a name matches best: {Kind; Last; Hits (the items)}.
# Hits is empty and Kind '' when it matches no one.
function Find-PersonMatch {
                param ($Person, [hashtable]$Index)

                $best = -1
                $bestLast = ''
                $hits = New-Object System.Collections.Generic.List[object]
                $seen = @{}
                foreach ($reading in @($Person.Readings)) {
                                if (-not $Index.ContainsKey($reading.Last)) { continue }
                                foreach ($entry in $Index[$reading.Last]) {
                                                if ($seen.ContainsKey($entry.Id)) { continue }
                                                $seen[$entry.Id] = $true
                                                $m = Get-PersonNameMatch -Known $entry.Person -Other $Person
                                                if ($null -eq $m) { continue }
                                                $rank = [array]::IndexOf($script:NameMatchKinds, $m.Kind)
                                                if ($best -lt 0 -or $rank -lt $best) { $best = $rank; $bestLast = $m.Last; $hits.Clear() }
                                                if ($rank -eq $best) { $hits.Add($entry.Item) }
                                }
                }
                $kind = if ($best -ge 0) { $script:NameMatchKinds[$best] } else { '' }
                return [PSCustomObject]@{ Kind = $kind; Last = $bestLast; Hits = $hits.ToArray() }
}

# Matches the people a training file names to FAIS students. Returns {Map; Unknown; Ambiguous}:
#   Map: file name -> student, by the closest match (see NameMatchKinds). A student FAIS knows
#   by last name only matches when just one person in the file can have that last name.
#   Unknown: names that are no FAIS student. Ambiguous: names left alone because they could be
#   more than one student, or a student who could be more than one person in the file.
function Resolve-TrainingStudents {
                param ([string[]]$Names = @(), [array]$Students = @())

                $index = New-PersonIndex -Items $Students
                $people = @(foreach ($n in @($Names | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)) {
                                [PSCustomObject]@{ Raw = $n; Person = ConvertTo-PersonName $n }
                })
                # Last name -> the different people in the file who can have it (last-name-first readings aside)
                $keysByLast = @{}
                foreach ($p in $people) {
                                foreach ($reading in @($p.Person.Readings | Where-Object { -not $_.Reversed })) {
                                                if (-not $keysByLast.ContainsKey($reading.Last)) { $keysByLast[$reading.Last] = New-Object System.Collections.Generic.HashSet[string] }
                                                [void]$keysByLast[$reading.Last].Add($p.Person.Key)
                                }
                }

                $map = @{}
                $unknown = New-Object System.Collections.Generic.List[string]
                $ambiguous = New-Object System.Collections.Generic.List[string]
                foreach ($p in $people) {
                                $found = Find-PersonMatch -Person $p.Person -Index $index
                                $hits = @($found.Hits)
                                if ($hits.Count -eq 0) { $unknown.Add($p.Raw); continue }
                                if ($hits.Count -gt 1) {
                                                $ambiguous.Add("$($p.Raw) (could be $(@($hits | ForEach-Object { $_.Name }) -join ' or '))")
                                                continue
                                }
                                if ($found.Kind -eq 'LastOnly' -and $keysByLast[$found.Last].Count -gt 1) {
                                                $called = [System.Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase($found.Last)
                                                $line = "$($hits[0].Name) (more than one person on the file is called $called)"
                                                if (-not $ambiguous.Contains($line)) { $ambiguous.Add($line) }
                                                continue
                                }
                                $map[$p.Raw] = $hits[0]
                }

                # A student matched by two names that aren't the same person is left alone
                $rawsOf = @{}
                foreach ($raw in @($map.Keys)) {
                                $name = [string]$map[$raw].Name
                                if (-not $rawsOf.ContainsKey($name)) { $rawsOf[$name] = New-Object System.Collections.Generic.List[string] }
                                $rawsOf[$name].Add($raw)
                }
                foreach ($name in @($rawsOf.Keys | Sort-Object)) {
                                $raws = @($rawsOf[$name].ToArray() | Sort-Object)
                                $same = $true
                                for ($i = 0; $i -lt $raws.Count -and $same; $i++) {
                                                for ($j = $i + 1; $j -lt $raws.Count; $j++) {
                                                                if ($null -eq (Get-PersonNameMatch -Known (ConvertTo-PersonName $raws[$i]) -Other (ConvertTo-PersonName $raws[$j]))) { $same = $false; break }
                                                }
                                }
                                if (-not $same) {
                                                foreach ($raw in $raws) { $map.Remove($raw) }
                                                $ambiguous.Add("$name (the file has $($raws -join ' and '))")
                                }
                }
                return [PSCustomObject]@{ Map = $map; Unknown = $unknown.ToArray(); Ambiguous = $ambiguous.ToArray() }
}

# The IP name to put on a syllabus event: the FAIS instructor it matches (as students are
# matched, but no other file names are checked), else the name as the file has it, without
# its rank tag. '' for no name. -Index (New-PersonIndex of the instructors) saves building it
# again for every name.
function Resolve-TrainingInstructor {
                param ([string]$Name, [array]$Instructors = @(), [hashtable]$Index)

                $plain = ((Get-BaseName $Name) -replace '\s+', ' ').Trim()
                if ($plain -eq '') { return '' }
                if ($null -eq $Index) { $Index = New-PersonIndex -Items $Instructors }
                $found = Find-PersonMatch -Person (ConvertTo-PersonName $Name) -Index $Index
                if (@($found.Hits).Count -eq 1) { return ([string]$found.Hits[0].Name).Trim() }
                return $plain
}


# =================================================================================
#  WHAT CHANGES
# =================================================================================

# Works out what a training file changes. -File is a Read-TrainingFile result. Returns
#   {Kind; Targets; Changes; Planned; Matched; Unknown; Ambiguous; NotInSyllabus; NotOnFile}
#   Targets: one per student and syllabus event the file speaks for:
#            {Student; Mission; Complete; Explicit; Status; Instructor; ETD}. A complete line
#            wins over a not-complete one for the same event (the latest, when there are several).
#   Changes: the targets that change something, against each student's tab in -OutputPath (what
#            is saved), else their syllabus in memory (see New-SyllabusChange).
#   Planned: events the Big Board has no entry for that FAIS has planned after -Now (left alone).
#   NotInSyllabus: "student mission" for flying schedule lines whose mission is not in the
#            student's syllabus (the Big Board's other events are simply ignored).
#   NotOnFile: FAIS students the Big Board does not list.
function Get-SyllabusUpdatePlan {
                param (
                                [Parameter(Mandatory)] $File,
                                [array]$Students = @(),
                                [array]$Instructors = @(),
                                [string]$OutputPath = '',
                                $SoftWeights,
                                [datetime]$Now = (Get-Date)
                )

                $isBoard = ($File.Kind -eq 'BigBoard')
                $match = Resolve-TrainingStudents -Names @($File.People) -Students $Students

                # Facts grouped by student and syllabus event; each student's events looked up by name once
                $eventsOf = @{}
                $groups = [ordered]@{}
                $notInSyllabus = New-Object System.Collections.Generic.List[string]
                foreach ($fact in @($File.Facts)) {
                                $student = $match.Map[[string]$fact.Student]
                                if ($null -eq $student) { continue }
                                $name = [string]$student.Name
                                if (-not $eventsOf.ContainsKey($name)) {
                                                $byName = @{}
                                                foreach ($m in @($student.Syllabus)) {
                                                                if ($null -eq $m) { continue }
                                                                $k = ([string]$m.Mission).Trim().ToUpperInvariant()
                                                                if ($k -ne '' -and -not $byName.ContainsKey($k)) { $byName[$k] = $m }
                                                }
                                                $eventsOf[$name] = $byName
                                }
                                $key = ([string]$fact.Mission).Trim().ToUpperInvariant()
                                $entry = $eventsOf[$name][$key]
                                if ($null -eq $entry) {
                                                if (-not $isBoard) { $notInSyllabus.Add("$name $(([string]$fact.Mission).Trim())") }
                                                continue
                                }
                                $groupKey = "$name|$key"
                                if (-not $groups.Contains($groupKey)) { $groups[$groupKey] = New-Object System.Collections.Generic.List[object] }
                                $groups[$groupKey].Add([PSCustomObject]@{ Fact = $fact; Student = $student; Entry = $entry })
                }

                $ipOf = @{}
                $ipIndex = New-PersonIndex -Items $Instructors
                $targets = New-Object System.Collections.Generic.List[object]
                foreach ($groupKey in $groups.Keys) {
                                $list = $groups[$groupKey]
                                $done = @($list | Where-Object { $_.Fact.Complete } | Sort-Object -Property { if ($null -ne $_.Fact.ETD) { $_.Fact.ETD } else { [datetime]::MinValue } })
                                $pick = if ($done.Count -gt 0) { $done[$done.Count - 1] } else { $list[0] }
                                $fact = $pick.Fact
                                $rawIp = [string]$fact.Instructor
                                if (-not $ipOf.ContainsKey($rawIp)) { $ipOf[$rawIp] = Resolve-TrainingInstructor -Name $rawIp -Index $ipIndex }
                                $targets.Add([PSCustomObject]@{
                                                Student    = $pick.Student
                                                Mission    = ([string]$pick.Entry.Mission).Trim()
                                                Complete   = [bool]$fact.Complete
                                                Explicit   = [bool]$fact.Explicit
                                                Status     = [string]$fact.Status
                                                Instructor = $ipOf[$rawIp]
                                                ETD        = $fact.ETD
                                })
                }

                # What changes: against the student's tab where they have one (that is what is saved)
                $byStudent = [ordered]@{}
                foreach ($t in $targets) {
                                $name = [string]$t.Student.Name
                                if (-not $byStudent.Contains($name)) { $byStudent[$name] = New-Object System.Collections.Generic.List[object] }
                                $byStudent[$name].Add($t)
                }
                $changes = New-Object System.Collections.Generic.List[object]
                $book = Open-FaisWorkbookForRead -Path $OutputPath
                try {
                                foreach ($name in $byStudent.Keys) {
                                                $ws = $null
                                                if ($null -ne $book.Package) { $ws = $book.Package.Workbook.Worksheets[$name] }
                                                $mine = $byStudent[$name].ToArray()
                                                $found = if ($null -ne $ws -and $null -ne $ws.Dimension) {
                                                                Update-SyllabusTabTargets -Worksheet $ws -Targets $mine -SoftWeights $SoftWeights -Now $Now -Preview
                                                }
                                                else {
                                                                Invoke-SyllabusUpdate -Targets $mine -SoftWeights $SoftWeights -Now $Now -Preview
                                                }
                                                foreach ($c in @($found)) { if ($null -ne $c) { $changes.Add($c) } }
                                }
                } finally {
                                Close-FaisWorkbookForRead $book
                }

                # What the update does to each changed student's DiscontinuityScore, worked out on a copy of them
                $discOf = @{}
                $changedNames = @($changes.ToArray() | Where-Object { $_.Kind -ne 'Planned' } | ForEach-Object { [string]$_.Student } | Sort-Object -Unique)
                foreach ($name in $changedNames) {
                                if (-not $byStudent.Contains($name)) { continue }
                                $student = $byStudent[$name][0].Student
                                $copy = Copy-StudentForEval $student
                                $copyTargets = @(foreach ($t in $byStudent[$name]) { $ct = $t.PSObject.Copy(); $ct.Student = $copy; $ct })
                                [void](Invoke-SyllabusUpdate -Targets $copyTargets -SoftWeights $SoftWeights -Instructors $Instructors -Now $Now)
                                $delta = [double](Get-OptionalProperty $copy 'DiscontinuityScore' 0) - [double](Get-OptionalProperty $student 'DiscontinuityScore' 0)
                                if ([math]::Abs($delta) -ge 0.005) { $discOf[$name] = [math]::Round($delta, 2) }
                }

                $matched = @($match.Map.Values | ForEach-Object { [string]$_.Name } | Sort-Object -Unique)
                $notOnFile = @()
                if ($isBoard) { $notOnFile = @($Students | Where-Object { $null -ne $_ -and $matched -notcontains [string]$_.Name } | ForEach-Object { [string]$_.Name }) }
                return [PSCustomObject]@{
                                Kind          = $File.Kind
                                Targets       = $targets.ToArray()
                                Changes       = @($changes.ToArray() | Where-Object { $_.Kind -ne 'Planned' })
                                Planned       = @($changes.ToArray() | Where-Object { $_.Kind -eq 'Planned' })
                                Matched       = $matched
                                Unknown       = @($match.Unknown)
                                Ambiguous     = @($match.Ambiguous)
                                NotInSyllabus = @($notInSyllabus.ToArray() | Sort-Object -Unique)
                                NotOnFile     = $notOnFile
                                # Student name -> what the update does to their DiscontinuityScore (only the ones it moves)
                                Discontinuity = $discOf
                }
}

# What one event becomes under a target. -Current is the event as it is now ({IsComplete;
# Instructor; ETD}: a syllabus entry or a tab row). Returns $null when it already matches,
# Kind 'Planned' for a Big Board "not complete" on an event FAIS has planned after -Now (left
# as it is), else {Kind (Complete / Updated / NotComplete); IsComplete; Instructor; ETD}.
# Updated = it was complete already and its IP or ETD changes. A target with no IP or ETD
# keeps the event's own when it was already complete.
function Get-SyllabusTargetResult {
                param ($Current, $Target, [datetime]$Now = (Get-Date))

                $wasComplete = ConvertTo-FaisBool $Current.IsComplete
                $etdNow = Format-TabEtd $Current.ETD
                $ipNow = Get-NameText $Current.Instructor
                if ($Target.Complete) {
                                $etd = if ($null -ne $Target.ETD) { ([datetime]$Target.ETD).ToString('yyyy-MM-dd HH:mm:ss') } elseif ($wasComplete) { $etdNow } else { '' }
                                $ip = if ([string]$Target.Instructor -ne '') { [string]$Target.Instructor } elseif ($wasComplete) { $ipNow } else { '' }
                                if ($wasComplete -and $etd -eq $etdNow -and $ip -ceq $ipNow) { return $null }
                                $kind = if ($wasComplete) { 'Updated' } else { 'Complete' }
                                return [PSCustomObject]@{ Kind = $kind; IsComplete = $true; Instructor = $ip; ETD = $etd }
                }
                if (-not $wasComplete) { return $null }
                if (-not $Target.Explicit) {
                                $planned = Parse-ETD $Current.ETD
                                if ($null -ne $planned -and $planned -gt $Now) { return [PSCustomObject]@{ Kind = 'Planned'; IsComplete = $true; Instructor = $ipNow; ETD = $etdNow } }
                }
                return [PSCustomObject]@{ Kind = 'NotComplete'; IsComplete = $false; Instructor = ''; ETD = '' }
}

# One change, for the summary and the save: {Student; Mission; Kind; Instructor; ETD; Status;
# SimDebt (what it does to the student's sim debt)}
function New-SyllabusChange {
                param ($Target, $Result, $SoftWeights)

                $debt = 0.0
                if ($Result.Kind -eq 'Complete') { $debt = Get-MissionSimDebtDelta -MissionName ([string]$Target.Mission) -SoftWeights $SoftWeights }
                elseif ($Result.Kind -eq 'NotComplete') { $debt = - (Get-MissionSimDebtDelta -MissionName ([string]$Target.Mission) -SoftWeights $SoftWeights) }
                return [PSCustomObject]@{
                                Student    = [string]$Target.Student.Name
                                Mission    = [string]$Target.Mission
                                Kind       = [string]$Result.Kind
                                Instructor = [string]$Result.Instructor
                                ETD        = [string]$Result.ETD
                                Status     = [string]$Target.Status
                                SimDebt    = [double]$debt
                }
}


# =================================================================================
#  MAKING THE CHANGES
# =================================================================================

# Brings a student's tab in OutputSchedule in line with -Targets (theirs only): the Instructor,
# ETD and IsComplete cells of each target's event (its first row on the tab) change when they
# differ; nothing else on the tab is touched. -Preview only works the changes out.
# Returns the changes (New-SyllabusChange), events left as planned included (Kind 'Planned').
function Update-SyllabusTabTargets {
                param (
                                [Parameter(Mandatory)] $Worksheet,
                                [array]$Targets = @(),
                                $SoftWeights,
                                [datetime]$Now = (Get-Date),
                                [switch]$Preview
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
                if (-not $Preview) {
                                foreach ($heading in @('Instructor', 'ETD', 'IsComplete')) {
                                                if (-not $col.ContainsKey($heading)) {
                                                                $lastCol++
                                                                $Worksheet.Cells[1, $lastCol].Value = $heading
                                                                $col[$heading] = $lastCol
                                                }
                                }
                }

                # Mission -> its first row on the tab
                $rowOf = @{}
                for ($r = 2; $r -le $lastRow; $r++) {
                                $key = ([string]$Worksheet.Cells[$r, $col['Mission']].Value).Trim().ToUpperInvariant()
                                if ($key -ne '' -and -not $rowOf.ContainsKey($key)) { $rowOf[$key] = $r }
                }

                $out = New-Object System.Collections.Generic.List[object]
                foreach ($t in $Targets) {
                                $key = ([string]$t.Mission).Trim().ToUpperInvariant()
                                if (-not $rowOf.ContainsKey($key)) { continue }
                                $r = $rowOf[$key]
                                $current = @{}
                                foreach ($heading in @('IsComplete', 'Instructor', 'ETD')) {
                                                $current[$heading] = if ($col.ContainsKey($heading)) { $Worksheet.Cells[$r, $col[$heading]].Value } else { $null }
                                }
                                $res = Get-SyllabusTargetResult -Current ([PSCustomObject]$current) -Target $t -Now $Now
                                if ($null -eq $res) { continue }
                                if (-not $Preview -and $res.Kind -ne 'Planned') {
                                                $Worksheet.Cells[$r, $col['IsComplete']].Value = [bool]$res.IsComplete
                                                $Worksheet.Cells[$r, $col['ETD']].Value = $(if ($res.ETD -eq '') { $null } else { $res.ETD })
                                                $Worksheet.Cells[$r, $col['Instructor']].Value = $(if ($res.Instructor -eq '') { $null } else { $res.Instructor })
                                }
                                $out.Add((New-SyllabusChange -Target $t -Result $res -SoftWeights $SoftWeights))
                }
                return $out.ToArray()
}

# Applies -Targets to the students' syllabi in memory, through Complete-StudentMission and
# Undo-StudentMission (so SimDebt moves with each event, and unsat flags are left alone).
# Each student's DiscontinuityScore moves once, by what all of their changes did to their
# strings (-Instructors says who the non-counters are).
# -Preview only works the changes out. Returns the changes, as Update-SyllabusTabTargets does.
function Invoke-SyllabusUpdate {
                param ([array]$Targets = @(), $SoftWeights, [array]$Instructors = @(), [datetime]$Now = (Get-Date), [switch]$Preview)

                $out = New-Object System.Collections.Generic.List[object]
                $discBefore = [ordered]@{}
                foreach ($t in $Targets) {
                                $entry = Find-SyllabusMission -Student $t.Student -Mission $t.Mission
                                if ($null -eq $entry) { continue }
                                $res = Get-SyllabusTargetResult -Current $entry -Target $t -Now $Now
                                if ($null -eq $res) { continue }
                                if (-not $Preview -and $res.Kind -ne 'Planned') {
                                                $name = [string]$t.Student.Name
                                                $touches = if ($res.Kind -eq 'NotComplete') { Test-ChangesStrings $entry -Undo } else { Test-ChangesStrings $entry $res.Instructor }
                                                if ($null -ne $SoftWeights -and $touches -and -not $discBefore.Contains($name)) {
                                                                $discBefore[$name] = [PSCustomObject]@{ Student = $t.Student; Score = (Get-DiscontinuityScore -Syllabus $t.Student.Syllabus -Instructors $Instructors -SoftWeights $SoftWeights) }
                                                }
                                                if ($res.Kind -eq 'NotComplete') { [void](Undo-StudentMission -Student $t.Student -Mission $entry -SoftWeights $SoftWeights -NoDiscontinuity) }
                                                else { [void](Complete-StudentMission -Student $t.Student -Mission $entry -InstructorName $res.Instructor -ETD $res.ETD -SoftWeights $SoftWeights -NoDiscontinuity) }
                                }
                                $out.Add((New-SyllabusChange -Target $t -Result $res -SoftWeights $SoftWeights))
                }
                foreach ($b in $discBefore.Values) {
                                Add-StudentDiscontinuity -Student $b.Student -Delta ((Get-DiscontinuityScore -Syllabus $b.Student.Syllabus -Instructors $Instructors -SoftWeights $SoftWeights) - $b.Score)
                }
                return $out.ToArray()
}

# Saves an update right away, both files or neither: each student's tab in OutputSchedule (only
# the cells of the events that change; a student with no tab gets a whole one, from their
# syllabus in memory, so run Invoke-SyllabusUpdate first) and their SimDebt in MasterData,
# moved by what the tab changes did (-MemoryChanges: what Invoke-SyllabusUpdate returned, used
# for the new tabs), and their DiscontinuityScore, moved by -DiscontinuityDeltaByName (the
# plan's Discontinuity). A file open in Excel is saved and closed for the write, then opened again.
# Returns {Saved; Changes; Message}.
function Save-SyllabusUpdate {
                param (
                                [array]$Targets = @(),
                                [array]$MemoryChanges = @(),
                                [hashtable]$DiscontinuityDeltaByName = @{},
                                [string]$OutputPath,
                                [string]$MasterDataPath,
                                $SoftWeights,
                                [scriptblock]$LockedPrompt,
                                [datetime]$Now = (Get-Date)
                )

                $result = [PSCustomObject]@{ Saved = $false; Changes = @(); Message = '' }
                if ($null -eq $DiscontinuityDeltaByName) { $DiscontinuityDeltaByName = @{} }
                if ([string]::IsNullOrWhiteSpace($OutputPath) -or [string]::IsNullOrWhiteSpace($MasterDataPath) -or -not (Test-Path -LiteralPath $MasterDataPath)) {
                                $result.Message = 'MasterData.xlsx or OutputSchedule.xlsx was not found'
                                return $result
                }

                $byStudent = [ordered]@{}
                foreach ($t in $Targets) {
                                $name = [string]$t.Student.Name
                                if (-not $byStudent.Contains($name)) { $byStudent[$name] = New-Object System.Collections.Generic.List[object] }
                                $byStudent[$name].Add($t)
                }
                $files = @($OutputPath, $MasterDataPath)
                $closed = New-Object System.Collections.Generic.List[string]
                try {
                                foreach ($f in $files) {
                                                if (-not (Request-FaisFileWritable -Path $f -Prompt $LockedPrompt -Closed $closed)) {
                                                                $result.Message = "$([System.IO.Path]::GetFileName($f)) is still open"
                                                                return $result
                                                }
                                }

                                $written = New-Object System.Collections.Generic.List[object]
                                $newTabs = New-Object System.Collections.Generic.List[object]
                                $debt = @{}
                                try {
                                                Invoke-WithFileBackup -Files $files -Action {
                                                                $package = Open-ExcelPackage -Path $OutputPath -Create
                                                                try {
                                                                                foreach ($name in $byStudent.Keys) {
                                                                                                $ws = $package.Workbook.Worksheets[$name]
                                                                                                if ($null -eq $ws -or $null -eq $ws.Dimension) { $newTabs.Add($byStudent[$name][0].Student); continue }
                                                                                                foreach ($c in @(Update-SyllabusTabTargets -Worksheet $ws -Targets $byStudent[$name].ToArray() -SoftWeights $SoftWeights -Now $Now)) { $written.Add($c) }
                                                                                }
                                                                                $toSave = @($written | Where-Object { $_.Kind -ne 'Planned' }).Count -gt 0
                                                                                Close-ExcelPackage -ExcelPackage $package -NoSave:(-not $toSave)
                                                                                $package = $null
                                                                }
                                                                catch {
                                                                                if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
                                                                                throw
                                                                }
                                                                if ($newTabs.Count -gt 0) {
                                                                                Export-StudentSyllabusTabs -Students $newTabs.ToArray() -FilePath $OutputPath
                                                                                $newNames = @($newTabs | ForEach-Object { [string]$_.Name })
                                                                                foreach ($c in $MemoryChanges) { if ($newNames -contains $c.Student) { $written.Add($c) } }
                                                                }
                                                                foreach ($c in $written) { if ($c.SimDebt -ne 0) { $debt[$c.Student] = [double]$debt[$c.Student] + $c.SimDebt } }
                                                                foreach ($name in @($debt.Keys)) { if ([math]::Abs($debt[$name]) -lt 0.000001) { $debt.Remove($name) } }
                                                                if ($debt.Count -gt 0 -or $DiscontinuityDeltaByName.Count -gt 0) {
                                                                                Update-MasterDataStudents -MasterDataPath $MasterDataPath -SimDebtDeltaByName $debt -DiscontinuityDeltaByName $DiscontinuityDeltaByName
                                                                }
                                                }
                                }
                                catch {
                                                $result.Message = $_.Exception.Message
                                                return $result
                                }
                                $result.Saved = $true
                                $result.Changes = $written.ToArray()
                                return $result
                }
                finally {
                                if ($closed.Count -gt 0) { Open-FaisWorkbooks -Path $closed.ToArray() }
                }
}


# =================================================================================
#  TELLING THE USER
# =================================================================================

# The text Update Syllabi shows before it changes anything: what the file is, what changes for
# whom, and who or what is left alone. -MaxLines caps the students listed and -MaxMissions the
# events listed for each (a message box can't scroll; the console gets them all).
function Format-SyllabusUpdateSummary {
                param ($File, $Plan, [int]$MaxLines = 15, [int]$MaxMissions = 8)

                $capped = {
                                param ([string[]]$Items, [int]$Max = 12)
                                $list = @($Items | Where-Object { $_ })
                                if ($list.Count -le $Max) { return ($list -join '; ') }
                                return ((@($list | Select-Object -First $Max) -join '; ') + "; ...and $($list.Count - $Max) more")
                }

                $events = {
                                param ([string[]]$Items)
                                if ($Items.Count -le $MaxMissions) { return ($Items -join ' ') }
                                return ((@($Items | Select-Object -First $MaxMissions) -join ' ') + " +$($Items.Count - $MaxMissions) more")
                }

                $lines = New-Object System.Collections.Generic.List[string]
                $what = if ($File.Kind -eq 'BigBoard') { "$(@($File.People).Count) students, $(@($File.Events).Count) events" } else { "tabs: $(@($File.Sheets) -join ', ')" }
                $lines.Add("$($File.Label)  ($what)")
                $lines.Add("FAIS students on it: $(@($Plan.Matched).Count)")
                $lines.Add('')

                $changes = @($Plan.Changes)
                if ($changes.Count -eq 0) {
                                $lines.Add('Every syllabus already matches it: nothing to change.')
                }
                else {
                                $byStudent = [ordered]@{}
                                foreach ($c in @($changes | Sort-Object -Property Student, Mission)) {
                                                if (-not $byStudent.Contains($c.Student)) { $byStudent[$c.Student] = New-Object System.Collections.Generic.List[object] }
                                                $byStudent[$c.Student].Add($c)
                                }
                                $count = { param($kind) @($changes | Where-Object { $_.Kind -eq $kind }).Count }
                                $lines.Add(("Changes for {0} student(s): {1} event(s) marked complete, {2} marked NOT complete, {3} IP / ETD updated." -f $byStudent.Count, (& $count 'Complete'), (& $count 'NotComplete'), (& $count 'Updated')))
                                $shown = 0
                                foreach ($name in $byStudent.Keys) {
                                                if ($shown -ge $MaxLines) {
                                                                $lines.Add("  ...and $($byStudent.Count - $shown) more student(s) (the console lists them all)")
                                                                break
                                                }
                                                $mine = $byStudent[$name].ToArray()
                                                $parts = @()
                                                $done = @($mine | Where-Object { $_.Kind -eq 'Complete' } | ForEach-Object { $_.Mission })
                                                if ($done.Count -gt 0) { $parts += "complete $(& $events $done)" }
                                                $undone = @($mine | Where-Object { $_.Kind -eq 'NotComplete' } | ForEach-Object { if ($_.Status) { "$($_.Mission) ($($_.Status))" } else { $_.Mission } })
                                                if ($undone.Count -gt 0) { $parts += "NOT complete $(& $events $undone)" }
                                                $updated = @($mine | Where-Object { $_.Kind -eq 'Updated' } | ForEach-Object { $_.Mission })
                                                if ($updated.Count -gt 0) { $parts += "IP / ETD updated $(& $events $updated)" }
                                                $debt = 0.0
                                                foreach ($c in $mine) { $debt += [double]$c.SimDebt }
                                                if ([math]::Abs($debt) -ge 0.005) { $parts += ("SimDebt {0:+0.##;-0.##}" -f $debt) }
                                                $disc = Get-OptionalProperty $Plan 'Discontinuity' $null
                                                if ($null -ne $disc -and $disc.Contains($name)) { $parts += ("Discontinuity {0:+0.##;-0.##}" -f [double]$disc[$name]) }
                                                $lines.Add("  ${name}: $($parts -join '; ')")
                                                $shown++
                                }
                }

                $alone = New-Object System.Collections.Generic.List[string]
                if (@($Plan.Planned).Count -gt 0) { $alone.Add("Left as planned: $(@($Plan.Planned).Count) event(s) FAIS has scheduled after now, which the Big Board can't show yet.") }
                if (@($Plan.NotInSyllabus).Count -gt 0) { $alone.Add("Not in the student's syllabus: $(& $capped @($Plan.NotInSyllabus))") }
                if (@($Plan.Ambiguous).Count -gt 0) { $alone.Add("Could be more than one person: $(& $capped @($Plan.Ambiguous))") }
                if (@($Plan.Unknown).Count -gt 0) {
                                if ($File.Kind -eq 'BigBoard') { $alone.Add("Not FAIS students: $(& $capped @($Plan.Unknown))") }
                                else { $alone.Add("$(@($Plan.Unknown).Count) other people on the schedule are not FAIS students.") }
                }
                if (@($Plan.NotOnFile).Count -gt 0) { $alone.Add("FAIS students not on the Big Board: $(& $capped @($Plan.NotOnFile))") }
                if ($alone.Count -gt 0) {
                                $lines.Add('')
                                $lines.Add('Left alone:')
                                foreach ($a in $alone) { $lines.Add("  $a") }
                }
                return ($lines.ToArray() -join "`n")
}


# =================================================================================
#  ADD STUDENTS FROM BIG BOARDS
#  Add Students can take its students from one or more Big Boards (Upload Big Boards): everyone
#  on them is read the way Update Syllabi reads a board, written Last, First, and checked
#  against the students FAIS has. Each new student's tab then starts with their progress on
#  the boards.
# =================================================================================

# Words kept after the first names when a name is written Last, First ('Quill, Cy Jr.'); the
# other NameDropWords (ranks and titles) are left out of it
$script:NameSuffixWords = @('jr', 'sr', 'ii', 'iii', 'iv')
# Little words that belong to the last name after them ('Ana De La Cruz' is 'De La Cruz, Ana')
$script:NameParticles = @('da', 'de', 'del', 'della', 'der', 'di', 'du', 'la', 'le', 'van', 'von', 'st')

# A name as Last, First, the way Add Students wants a new student's name:
#   'Casey B. Quill'          -> 'Quill, Casey B.'     (the Big Board's First Last)
#   '2d Lt Ana M. Vega Ortiz' -> 'Vega Ortiz, Ana M.'  (every word after the last middle initial)
#   'Ana De La Cruz'          -> 'De La Cruz, Ana'
#   'Capt Cy Quill Jr.'       -> 'Quill, Cy Jr.'
#   'QUILL, CASEY [2d Lt]'    -> 'Quill, Casey'        (all capitals: each word capitalized)
#   'Quill'                   -> 'Quill'               (one word: there is no first name to give)
# With no comma the last name is the last word, or every word after the last middle initial
# (a first word is never an initial's last name), with a little word (de, van, ...) before it.
# Ranks, titles and tags in [ ] or ( ) are left out. A name too long for an Excel sheet name
# (31 characters) is shortened: its middle names to initials, then just the first name.
# Returns '' for no name.
function ConvertTo-LastFirstName {
                param ([string]$Name)

                $text = ([string]$Name -replace '\[[^\]]*\]', ' ') -replace '\([^\)]*\)', ' '
                $text = ($text -replace '[\s\xA0]+', ' ').Trim().Trim(',').Trim()
                if ($text -eq '') { return '' }
                # All capitals: each word capitalized (not a word with a digit in it, like SP1)
                $caps = ($text -cnotmatch '\p{Ll}')
                $textInfo = [System.Globalization.CultureInfo]::InvariantCulture.TextInfo

                # The words of part of a name, ranks and titles left out; suffixes go to -SuffixList
                $wordsOf = {
                                param ([string]$Part, $SuffixList)
                                foreach ($w in @($Part -split '[\s,]+')) {
                                                if ($w -eq '') { continue }
                                                $plain = ($w.ToLowerInvariant() -replace "['.]", '')
                                                if ($plain -eq '') { continue }
                                                if ($caps -and $w -notmatch '\d') { $w = $textInfo.ToTitleCase($w.ToLowerInvariant()) }
                                                if ($script:NameSuffixWords -contains $plain) { $SuffixList.Add($w); continue }
                                                if ($script:NameDropWords -contains $plain) { continue }
                                                $w
                                }
                }
                $isInitial = { param ([string]$Word) (($Word -replace "['.]", '').Length -eq 1) }

                $suffixes = New-Object System.Collections.Generic.List[string]
                $comma = $text.IndexOf(',')
                if ($comma -ge 0) {
                                $last = @(& $wordsOf $text.Substring(0, $comma) $suffixes)
                                $given = @(& $wordsOf $text.Substring($comma + 1) $suffixes)
                }
                else {
                                $words = @(& $wordsOf $text $suffixes)
                                $n = $words.Count
                                if ($n -lt 2) { return ((@($words) + @($suffixes)) -join ' ').Trim() }
                                $start = $n - 1
                                for ($i = $n - 2; $i -ge 1; $i--) {
                                                if (& $isInitial $words[$i]) { $start = $i + 1; break }
                                }
                                while ($start -gt 1 -and $script:NameParticles -contains ($words[$start - 1].ToLowerInvariant() -replace "['.]", '')) { $start-- }
                                $last = @($words[$start..($n - 1)])
                                $given = @($words[0..($start - 1)])
                }
                if ($last.Count -eq 0) { return ((@($given) + @($suffixes)) -join ' ').Trim() }
                $lastText = $last -join ' '
                if ($given.Count -eq 0) { return (@($lastText) + @($suffixes)) -join ' ' }

                $full = "$lastText, $((@($given) + @($suffixes)) -join ' ')"
                if ($full.Length -le 31 -or $given.Count -lt 2) { return $full }
                $initials = @(foreach ($w in @($given | Select-Object -Skip 1)) { if (& $isInitial $w) { $w } else { $w.Substring(0, 1).ToUpperInvariant() + '.' } })
                $short = "$lastText, $((@($given[0]) + $initials + @($suffixes)) -join ' ')"
                if ($short.Length -le 31) { return $short }
                return "$lastText, $($given[0])"
}

# Upload Big Boards: everyone on one or more Big Boards, each once. Each file is read the way
# Update Syllabi reads it (Read-TrainingFile). A file that can't be read, or is not a Big Board
# (a flying schedule lists the whole wing, so it never adds students), adds no one and says why.
# A person on two boards is one person: the same name, or one whose first names agree with
# theirs ('Casey Quill' and 'Casey B. Quill': Get-PersonNameMatch's Exact or Given); the name
# read first is kept.
#   -Known: People from an earlier call (boards uploaded before): kept, and added to.
#   -Students: the students FAIS has (see Resolve-BigBoardPeople).
# Returns {Boards (this call's files: {Path; File; Title; Count (people on it); Error});
#          People (everyone so far); Found (the people on this call's boards)}. Each person: {Id;
#          Name (Last, First: ConvertTo-LastFirstName); Raw (their name on the board); Facts
#          (their entries on every board, as Read-TrainingFile has them); Boards (the files);
#          Student; Maybe}
function Read-BigBoardStudents {
                param ([string[]]$Paths = @(), [array]$Students = @(), [array]$Known = @())

                $everyone = New-Object System.Collections.Generic.List[object]
                # Last name -> the people with it, to find a person again
                $byLast = @{}
                $lastOf = {
                                param ([string]$Text)
                                $readings = @((ConvertTo-PersonName $Text).Readings)
                                if ($readings.Count -eq 0) { return '' }
                                return [string]$readings[0].Last
                }
                foreach ($p in $Known) {
                                if ($null -eq $p) { continue }
                                $everyone.Add($p)
                                $last = & $lastOf ([string]$p.Name)
                                if (-not $byLast.ContainsKey($last)) { $byLast[$last] = New-Object System.Collections.Generic.List[object] }
                                $byLast[$last].Add($p)
                }

                $boards = New-Object System.Collections.Generic.List[object]
                $onCall = @{}
                foreach ($path in $Paths) {
                                if ([string]::IsNullOrWhiteSpace($path)) { continue }
                                $fileName = [System.IO.Path]::GetFileName($path)
                                $read = Read-TrainingFile -Path $path
                                $err = [string]$read.Error
                                if ($err -like '*is not a flying schedule*') { $err = "$fileName is not a Big Board (a Student Name column followed by the events), so no one was added from it." }
                                elseif ($err -eq '' -and $read.Kind -ne 'BigBoard') { $err = "$fileName is a flying schedule, not a Big Board: it lists the whole wing, so no one was added from it." }
                                if ($err -ne '') {
                                                $boards.Add([PSCustomObject]@{ Path = $path; File = $fileName; Title = ''; Count = 0; Error = $err })
                                                continue
                                }

                                # The board's entries by the name as the board has it
                                $factsOf = @{}
                                foreach ($f in @($read.Facts)) {
                                                $who = ([string]$f.Student).Trim()
                                                if (-not $factsOf.ContainsKey($who)) { $factsOf[$who] = New-Object System.Collections.Generic.List[object] }
                                                $factsOf[$who].Add($f)
                                }
                                $seen = @{}
                                $onBoard = @{}
                                foreach ($rawName in @($read.People)) {
                                                $raw = ([string]$rawName).Trim()
                                                if ($raw -eq '' -or $seen.ContainsKey($raw)) { continue }
                                                $seen[$raw] = $true
                                                $name = ConvertTo-LastFirstName $raw
                                                if ($name -eq '') { continue }
                                                $parsed = ConvertTo-PersonName $name
                                                $last = & $lastOf $name

                                                $person = $null
                                                if ($byLast.ContainsKey($last)) {
                                                                $same = @(foreach ($other in $byLast[$last]) {
                                                                                $m = Get-PersonNameMatch -Known (ConvertTo-PersonName ([string]$other.Name)) -Other $parsed
                                                                                if ($null -ne $m -and ($m.Kind -eq 'Exact' -or $m.Kind -eq 'Given')) { $other }
                                                                })
                                                                if ($same.Count -eq 1) { $person = $same[0] }
                                                }
                                                if ($null -eq $person) {
                                                                $person = [PSCustomObject]@{ Id = $everyone.Count; Name = $name; Raw = $raw; Facts = @(); Boards = @(); Student = $null; Maybe = @() }
                                                                $everyone.Add($person)
                                                                if (-not $byLast.ContainsKey($last)) { $byLast[$last] = New-Object System.Collections.Generic.List[object] }
                                                                $byLast[$last].Add($person)
                                                }
                                                if ($factsOf.ContainsKey($raw)) { $person.Facts = @($person.Facts) + $factsOf[$raw].ToArray() }
                                                if (@($person.Boards) -notcontains $fileName) { $person.Boards = @($person.Boards) + @($fileName) }
                                                $onBoard[[string]$person.Id] = $true
                                                $onCall[[string]$person.Id] = $true
                                }
                                $boards.Add([PSCustomObject]@{ Path = $path; File = $fileName; Title = [string]$read.Label; Count = $onBoard.Count; Error = '' })
                }

                $people = @(Resolve-BigBoardPeople -People $everyone.ToArray() -Students $Students)
                $found = @($people | Where-Object { $onCall.ContainsKey([string]$_.Id) })
                return [PSCustomObject]@{ Boards = $boards.ToArray(); People = $people; Found = $found }
}

# Which people on the Big Boards (-People: {Raw; Student; Maybe}) are students FAIS already has,
# matched the way Update Syllabi matches the board's names (Resolve-TrainingStudents): Student is
# the FAIS student a person is, else $null. Maybe lists the FAIS students a person could be when
# it can't be told: a student FAIS knows by last name only, when two people on the boards have
# that last name, or a name that fits more than one student. Sets both on each person and
# returns -People.
function Resolve-BigBoardPeople {
                param ([array]$People = @(), [array]$Students = @())

                $list = @($People | Where-Object { $null -ne $_ })
                foreach ($p in $list) { $p.Student = $null; $p.Maybe = @() }
                $have = @($Students | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.Name) })
                if ($list.Count -eq 0 -or $have.Count -eq 0) { return $list }

                $match = Resolve-TrainingStudents -Names @($list | ForEach-Object { [string]$_.Raw }) -Students $have
                $unknown = @{}
                foreach ($u in @($match.Unknown)) { $unknown[[string]$u] = $true }
                $index = $null
                foreach ($p in $list) {
                                $raw = [string]$p.Raw
                                if ($match.Map.ContainsKey($raw)) { $p.Student = $match.Map[$raw]; continue }
                                if ($unknown.ContainsKey($raw)) { continue }
                                if ($null -eq $index) { $index = New-PersonIndex -Items $have }
                                $p.Maybe = @((Find-PersonMatch -Person (ConvertTo-PersonName $raw) -Index $index).Hits | ForEach-Object { ([string]$_.Name).Trim() })
                }
                return $list
}

# The names that could be students FAIS already has (a Maybe), for Add Students to ask about:
# {Name; Raw; Maybe} for each of -Names (the names to add) that is a person on the boards
# (-People) with a Maybe. A name changed in the box is not asked about.
function Get-BigBoardMaybe {
                param ([string[]]$Names = @(), [array]$People = @())

                $byName = @{}
                foreach ($p in $People) {
                                if ($null -ne $p -and @($p.Maybe).Count -gt 0) { $byName[([string]$p.Name).Trim()] = $p }
                }
                $maybes = foreach ($n in $Names) {
                                $p = $byName[([string]$n).Trim()]
                                if ($null -ne $p) { [PSCustomObject]@{ Name = ([string]$n).Trim(); Raw = [string]$p.Raw; Maybe = @($p.Maybe) } }
                }
                return @($maybes)
}

# The new students, each with their Big Board entries: a copy of each of -Entries ({Name; IsCap;
# IsInternational}) with Facts from the person on the boards (-People: Read-BigBoardStudents'
# People) it is: the one with its name (capital letters aside), else, for a name changed in the
# box, the one person it still matches with first names agreeing (Exact or Given). Anyone else
# (a typed name) gets no Facts: a blank tab, as before.
function Add-BigBoardFacts {
                param ([array]$Entries = @(), [array]$People = @())

                $known = @($People | Where-Object { $null -ne $_ })
                $byName = @{}
                foreach ($p in $known) { $byName[([string]$p.Name).Trim()] = $p }
                $index = $null
                $withFacts = foreach ($e in $Entries) {
                                if ($null -eq $e) { continue }
                                $name = ([string]$e.Name).Trim()
                                $person = $byName[$name]
                                if ($null -eq $person -and $known.Count -gt 0) {
                                                if ($null -eq $index) { $index = New-PersonIndex -Items $known }
                                                $found = Find-PersonMatch -Person (ConvertTo-PersonName $name) -Index $index
                                                if (@($found.Hits).Count -eq 1 -and ($found.Kind -eq 'Exact' -or $found.Kind -eq 'Given')) { $person = $found.Hits[0] }
                                }
                                $facts = @()
                                if ($null -ne $person) { $facts = @($person.Facts) }
                                [PSCustomObject]@{ Name = $name; IsCap = [bool](ConvertTo-FaisBool $e.IsCap); IsInternational = [bool](ConvertTo-FaisBool $e.IsInternational); Facts = $facts }
                }
                return @($withFacts)
}

# The names box after Upload Big Boards: -Text with each person on the boards (-People) who is not
# a student FAIS has added on a line of their own, written Last, First, unless the box already has
# the name (capital letters aside). Returns {Text; Added (the names added)}.
function Add-BigBoardNameLines {
                param ([string]$Text = '', [array]$People = @())

                $lines = New-Object System.Collections.Generic.List[string]
                $have = @{}
                foreach ($line in @(([string]$Text -replace "`r", '') -split "`n")) {
                                $t = $line.Trim()
                                if ($t -eq '') { continue }
                                $lines.Add($line.TrimEnd())
                                $have[$t] = $true
                }
                $added = New-Object System.Collections.Generic.List[string]
                foreach ($p in $People) {
                                if ($null -eq $p -or $null -ne $p.Student) { continue }
                                $name = ([string]$p.Name).Trim()
                                if ($name -eq '' -or $have.ContainsKey($name)) { continue }
                                $have[$name] = $true
                                $lines.Add($name)
                                $added.Add($name)
                }
                return [PSCustomObject]@{ Text = ($lines.ToArray() -join "`r`n"); Added = $added.ToArray() }
}

# What Upload Big Boards read, for its message: each file and how many people are on it (or why
# it added no one), how many names went in the box, the students FAIS already has (left out), and
# the names that could be one of them (asked about at Next).
#   -Read: Read-BigBoardStudents' result (its Found: the people on these boards); -Added: the
#   names put in the box
function Format-BigBoardUpload {
                param ($Read, [string[]]$Added = @())

                $lines = New-Object System.Collections.Generic.List[string]
                foreach ($b in @($Read.Boards)) {
                                if ([string]$b.Error -ne '') { $lines.Add([string]$b.Error); continue }
                                $title = if ([string]$b.Title -ne '') { " - $($b.Title)" } else { '' }
                                $lines.Add("$($b.File): $($b.Count) student(s)$title")
                }
                $people = @($Read.Found | Where-Object { $null -ne $_ })
                $have = @($people | Where-Object { $null -ne $_.Student })
                $maybe = @($people | Where-Object { $null -eq $_.Student -and @($_.Maybe).Count -gt 0 })
                $lines.Add('')
                if ($Added.Count -gt 0) { $lines.Add("$($Added.Count) name(s) went in the box, written Last, First: check them, then press Next.") }
                else { $lines.Add('No new names went in the box.') }
                if ($have.Count -gt 0) { $lines.Add("Already students, so left out ($($have.Count)): $(@($have | ForEach-Object { ([string]$_.Student.Name).Trim() } | Sort-Object -Unique) -join '; ')") }
                if ($maybe.Count -gt 0) { $lines.Add("Could be a student FAIS has, so you are asked at Next ($($maybe.Count)): $(@($maybe | ForEach-Object { "$($_.Name) (could be $(@($_.Maybe) -join ' or '))" }) -join '; ')") }
                return ($lines.ToArray() -join "`n")
}

# A new student's tab with their progress on the Big Boards: a copy of -SyllabusRows (the blank
# tab, Get-BlankSyllabusRows) where each event the boards have an entry for (-Facts, Complete) is
# complete, with the entry's IP (as the Instructors sheet spells them, like Update Syllabi:
# Resolve-TrainingInstructor) and its date as the ETD. An event with entries on more than one
# board takes the latest. Events with no entry stay not complete, and Big Board events that are
# not in the syllabus (most of its columns are academics) are left out. -SyllabusRows is not changed.
#   -InstructorIndex: New-PersonIndex of -Instructors (to build it once for many students)
# Returns {Rows; Complete (how many events are complete); SimDebt (what those events add up to,
# as each moves it when it is scheduled: Get-MissionSimDebtDelta; 0 without -SoftWeights)}
function New-BigBoardSyllabusRows {
                param (
                                [array]$SyllabusRows = @(),
                                [array]$Facts = @(),
                                [array]$Instructors = @(),
                                $SoftWeights,
                                [hashtable]$InstructorIndex
                )

                # The entry each event takes: the latest complete one
                $best = @{}
                foreach ($f in $Facts) {
                                if ($null -eq $f -or -not $f.Complete) { continue }
                                $key = ([string]$f.Mission).Trim().ToUpperInvariant()
                                if ($key -eq '') { continue }
                                $at = if ($null -ne $f.ETD) { [datetime]$f.ETD } else { [datetime]::MinValue }
                                if ($best.ContainsKey($key) -and $best[$key].At -gt $at) { continue }
                                $best[$key] = [PSCustomObject]@{ Fact = $f; At = $at }
                }

                if ($null -eq $InstructorIndex) { $InstructorIndex = New-PersonIndex -Items $Instructors }
                $ipOf = @{}
                $done = @{}
                $rows = New-Object System.Collections.Generic.List[object]
                $complete = 0
                $debt = 0.0
                foreach ($row in $SyllabusRows) {
                                if ($null -eq $row) { continue }
                                $copy = [ordered]@{}
                                foreach ($prop in $row.PSObject.Properties) { $copy[$prop.Name] = $prop.Value }
                                $mission = ([string]$row.Mission).Trim()
                                $key = $mission.ToUpperInvariant()
                                # Only an event's first row on the tab, as Update Syllabi does
                                if ($key -ne '' -and $best.ContainsKey($key) -and -not $done.ContainsKey($key)) {
                                                $done[$key] = $true
                                                $fact = $best[$key].Fact
                                                $rawIp = [string]$fact.Instructor
                                                if (-not $ipOf.ContainsKey($rawIp)) { $ipOf[$rawIp] = Resolve-TrainingInstructor -Name $rawIp -Index $InstructorIndex }
                                                $copy['IsComplete'] = $true
                                                $copy['Instructor'] = $ipOf[$rawIp]
                                                $copy['ETD'] = $(if ($null -ne $fact.ETD) { ([datetime]$fact.ETD).ToString('yyyy-MM-dd HH:mm:ss') } else { '' })
                                                $complete++
                                                $debt += [double](Get-MissionSimDebtDelta -MissionName $mission -SoftWeights $SoftWeights)
                                }
                                $rows.Add([PSCustomObject]$copy)
                }
                return [PSCustomObject]@{ Rows = $rows.ToArray(); Complete = $complete; SimDebt = [math]::Round($debt, 4) }
}
