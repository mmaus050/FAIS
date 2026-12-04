# SCHEDULINGENGINE.PSM1 DIRECTORY:
#             Contains all functions that run the logic for the scheduling
# Test-HardRules          (every hard rule, with a reason for each failure)
# SoftRules               (score for one student on one event on one line)
# Get-FormationLineContext / Get-LinkedReturnRow / Get-PairedLeadRow
# Formation pairs: Test-IsFormSoloEvent / Get-MissionLevel / Format-FormationRide / Get-FormationPairPoints
#                  Get-FormationPartnerRides / Resolve-FormationPartnerMission / Select-WingEventResult
# Process-HardcodedSortie (pinned / hardcoded lines)
# Pair-FormationWingman   (wingman or direct support for a formation lead)
# Schedule-ReturnLeg      (O&B second leg)
# Invoke-FillSchedule     (fills every line that is not hardcoded)
# Trace-SchedulingDecision


# =================================================================================
#  SMALL HELPERS
# =================================================================================

# Reads a SoftWeights value as a number, with the legacy default when blank
function Get-Weight {
                param (
                                $Config,
                                [string]$Name,
                                [double]$Default = 0
                )

                $v = Get-OptionalProperty $Config $Name $null
                if ($v -is [double]) { return $v }
                if ($null -eq $v -or [string]$v -eq '') { return $Default }
                $num = 0.0
                if ([double]::TryParse(([string]$v).Trim(), [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num)) { return $num }
                return $Default
}

function New-RuleViolation {
                param (
                                [string]$Rule,
                                [string]$Message,
                                [ValidateSet('Hard', 'Advisory')] [string]$Severity = 'Hard',
                                [string]$Mission = '',
                                [bool]$Blocks = $true
                )

                return [PSCustomObject]@{
                                Rule     = $Rule
                                Severity = $Severity
                                Message  = $Message
                                Mission  = $Mission
                                Blocks   = $Blocks
                }
}

function Test-AnyBlocking {
                param ($Violations)

                if ($null -eq $Violations) { return $false }
                foreach ($v in $Violations) { if ($null -ne $v -and $v.Blocks) { return $true } }
                return $false
}

function Format-Hours {
                param ([double]$Hours)
                return $Hours.ToString('0.0', [System.Globalization.CultureInfo]::InvariantCulture)
}

# 2.5, 3, 0.25 (no trailing zeros)
function Format-Number {
                param ([double]$Value)
                return $Value.ToString('0.##', [System.Globalization.CultureInfo]::InvariantCulture)
}

# "1 Flight", "2 Flights"
function Format-Count {
                param ([int]$Count, [string]$Word)
                if ($Count -eq 1) { return "1 $Word" }
                return "$Count $($Word)s"
}

# IP last name for score reasons: 'Jones, Bob [EXP]' -> 'Jones'
function Get-ShortIPName {
                param ([string]$Name)

                $base = Get-BaseName $Name
                if ($base -match '^([^,]+),') { return $Matches[1].Trim() }
                return $base
}

# How a syllabus event Type reads in a rule reason: 'single-ship ride', 'solo', 'OFT sim'...
function Get-EventTypeWord {
                param ([string]$Type)

                $t = ([string]$Type).Trim()
                switch ($t) {
                                'Single' { return 'single-ship ride' }
                                'SingleSolo' { return 'solo' }
                                'Formation' { return 'formation ride' }
                                'FormSolo' { return 'formation solo' }
                                'Both' { return 'single-ship or formation ride' }
                                'IFT' { return 'IFT sim' }
                                'OFT' { return 'OFT sim' }
                }
                if ($t -eq '') { return 'event' }
                return $t
}

# 'a' or 'an' for the word that follows: 'an OFT sim', 'a Day Local line', 'an O&B line'
function Get-AOrAn {
                param ([string]$Word)

                if (([string]$Word).Trim() -match '^[aeiou]') { return 'an' }
                return 'a'
}

# Prereqs still to fly: 'FT5001 has to be done first' / 'FT5104, FN3201 have to be done first'
function Format-MissingPrereqs {
                param ([string[]]$Missing)

                $verb = if (@($Missing).Count -eq 1) { 'has' } else { 'have' }
                return ("{0} {1} to be done first" -f (@($Missing) -join ', '), $verb)
}

# RETURN_LINE's reason (the board gives the same one)
function Get-ReturnLineMessage {
                return 'Return leg of an O&B: the student on the O&B flies it back, so it is never filled on its own'
}

# Why an O&B can't start with -Mission: nothing is left to fly home
function Get-NoSecondLegMessage {
                param ([string]$Mission)

                return "An O&B takes two rides, and after $Mission there is no ride left for the return leg"
}


# =================================================================================
#  CONTEXT LOOKUPS
# =================================================================================

# Finds the O&B Return line that belongs to an O&B: by link first, otherwise the
# legacy lookup (same day, same IP, still open).
function Get-LinkedReturnRow {
                param (
                                $Sortie,
                                [array]$Schedule,
                                [string]$StudentName = ''
                )

                $linked = [string](Get-OptionalProperty $Sortie 'LinkedLineId' '')
                if ($linked -ne '') {
                                foreach ($r in $Schedule) {
                                                if ([string](Get-OptionalProperty $r 'BoardLineId' '') -ne $linked) { continue }
                                                # A line retyped to Day Local / sim, or pinned to someone else, is no longer the return leg
                                                $who = Get-NameText $r.Student
                                                if ((Test-IsReturnSortieType ([string]$r.SortieType)) -and ($who -eq '' -or $who -ieq $StudentName -or (Test-IsSentinelStudent $who))) { return $r }
                                }
                }

                $start = Parse-ETD $Sortie.ETD
                if ($null -eq $start) { return $null }
                $ipBase = Get-BaseName (Get-NameText $Sortie.Instructor)

                $candidates = @(
                                foreach ($r in $Schedule) {
                                                if (-not (Test-IsReturnSortieType ([string]$r.SortieType))) { continue }
                                                if ($null -ne (Get-OptionalProperty $r 'FilledBy' $null) -and [string]$r.FilledBy -ne '') { continue }
                                                $rs = Parse-ETD $r.ETD
                                                if ($null -eq $rs -or $rs.Date -ne $start.Date) { continue }
                                                $who = Get-NameText $r.Student
                                                if ($who -ne '' -and $who -ine $StudentName) { continue }
                                                if ((Get-BaseName (Get-NameText $r.Instructor)) -ine $ipBase) { continue }
                                                [PSCustomObject]@{ Row = $r; Start = $rs; After = ($rs -ge $start) }
                                }
                )
                if ($candidates.Count -eq 0) { return $null }
                # Single pass for the earliest candidate (After-first, then Start); strict '<' keeps the first on ties like a stable sort
                $pick = $null
                foreach ($c in $candidates) {
                                if ($null -eq $pick -or ($c.After -and -not $pick.After) -or ($c.After -eq $pick.After -and $c.Start -lt $pick.Start)) { $pick = $c }
                }
                return $pick.Row
}

# Open live-fly lines a formation lead could take a wingman / DS from, and which
# other students could fly Form or single-ship events on this line.
#   FormCapable     names with any formation ride (FormSolo included)
#   FormDualCapable names with a formation ride flown with an IP (not FormSolo)
#   FormRides       every formation ride: {Student; Mission (syllabus row); Solo}
function Get-FormationLineContext {
                param (
                                $Sortie,
                                [array]$Schedule,
                                [array]$Students,
                                [double]$FormLookAhead = 22
                )

                $start = Parse-ETD $Sortie.ETD
                $open = New-Object System.Collections.Generic.List[object]
                if ($null -ne $start) {
                                $end = $start.AddMinutes($FormLookAhead)
                                foreach ($r in $Schedule) {
                                                if (Test-SameSortie $r $Sortie) { continue }
                                                if (-not (Test-IsOpenWingLine $r)) { continue }
                                                $rs = Parse-ETD $r.ETD
                                                if ($null -ne $rs -and $rs -ge $start -and $rs -le $end) { $open.Add($r) }
                                }
                }

                $formCapable = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                $dualCapable = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                $singleCapable = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                $rides = New-Object System.Collections.Generic.List[object]
                foreach ($s in @($Students)) {
                                if ([string]::IsNullOrWhiteSpace([string]$s.Name)) { continue }
                                foreach ($evt in @(Get-ValidOptedEvents -Student $s -Sortie $Sortie)) {
                                                $t = [string]$evt.Type
                                                if ($t -like '*Form*') {
                                                                $solo = Test-IsFormSoloEvent $evt
                                                                [void]$formCapable.Add([string]$s.Name)
                                                                if (-not $solo) { [void]$dualCapable.Add([string]$s.Name) }
                                                                $rides.Add([PSCustomObject]@{ Student = [string]$s.Name; Mission = $evt; Solo = $solo })
                                                }
                                                elseif ($t -eq 'Single' -or $t -eq 'SingleSolo') { [void]$singleCapable.Add([string]$s.Name) }
                                }
                }

                return [PSCustomObject]@{
                                OpenWingLines   = $open.ToArray()
                                FormCapable     = $formCapable
                                FormDualCapable = $dualCapable
                                FormRides       = $rides.ToArray()
                                SingleCapable   = $singleCapable
                }
}

# A line a wingman or DS can be placed on: open, live-fly Day Local (never OFT/IFT, never an O&B leg)
function Test-IsOpenWingLine {
                param ($Row)

                if ((Get-NameText $Row.Student) -ne '') { return $false }
                if ([string](Get-OptionalProperty $Row 'FilledBy' '') -ne '') { return $false }
                return (Test-IsWingCapableType ([string]$Row.SortieType))
}

# The line the board paired as wingman to this lead (WingOfLineId), or $null.
# Only counts when both lines can fly formation (OFT / IFT / O&B lines never can).
function Get-PinnedWingRow {
                param ($Sortie, [array]$Schedule)

                $myId = [string](Get-OptionalProperty $Sortie 'BoardLineId' '')
                if ($myId -eq '' -or -not (Test-IsWingCapableType ([string]$Sortie.SortieType))) { return $null }
                foreach ($r in $Schedule) {
                                if ([string](Get-OptionalProperty $r 'WingOfLineId' '') -eq $myId -and (Test-IsWingCapableType ([string]$r.SortieType))) { return $r }
                }
                return $null
}

# True when this line is pinned as a wingman to another line the board paired it with
function Test-IsPairedWing {
                param ($Sortie, [array]$Schedule)

                $leadId = [string](Get-OptionalProperty $Sortie 'WingOfLineId' '')
                if ($leadId -eq '' -or -not (Test-IsWingCapableType ([string]$Sortie.SortieType))) { return $false }
                foreach ($r in $Schedule) {
                                if ([string](Get-OptionalProperty $r 'BoardLineId' '') -eq $leadId) { return (Test-IsWingCapableType ([string]$r.SortieType)) }
                }
                return $false
}

# The lead line this line is paired to as wingman (WingOfLineId), or $null.
# Only counts when both lines can fly formation (OFT / IFT / O&B lines never can).
function Get-PairedLeadRow {
                param ($Sortie, [array]$Schedule)

                $leadId = [string](Get-OptionalProperty $Sortie 'WingOfLineId' '')
                if ($leadId -eq '' -or -not (Test-IsWingCapableType ([string]$Sortie.SortieType))) { return $null }
                foreach ($r in $Schedule) {
                                if ([string](Get-OptionalProperty $r 'BoardLineId' '') -ne $leadId) { continue }
                                if (Test-IsWingCapableType ([string]$r.SortieType)) { return $r }
                                return $null
                }
                return $null
}

function Test-SetHasOther {
                param ($Set, [string]$Self)

                foreach ($n in $Set) { if ($n -ine $Self) { return $true } }
                return $false
}


# =================================================================================
#  FORMATION PAIRS
#  Two jets fly a formation. A formation solo (syllabus Type FormSolo) has no IP in its
#  jet, so two of them can never fly together. Airmanship (AA) and Formation (FF) rides
#  fly different profiles, and so do rides far apart in formation Level: both cost points
#  (Get-FormationPairPoints), on both lines of the pair.
# =================================================================================

# True for a formation ride the student flies solo (no IP in that jet)
function Test-IsFormSoloEvent {
                param ($Mission)

                $t = [string](Get-OptionalProperty $Mission 'Type' '')
                return ($t -like '*Form*' -and $t -like '*Solo*')
}

# A syllabus event's formation Level as a number, $null when it is blank or not a number
function Get-MissionLevel {
                param ($Mission)

                $raw = Get-OptionalProperty $Mission 'Level' $null
                if ($null -eq $raw -or [string]$raw -eq '') { return $null }
                $n = 0.0
                if ([double]::TryParse(([string]$raw).Trim(), [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
                return $null
}

# 'Airmanship ride AA5003', 'Formation ride FF5101', or 'ride FT5001'
function Format-FormationRide {
                param ($Mission)

                $name = Get-NameText $Mission
                $cat = (Get-MissionCategory $name).Category
                if ($cat -eq 'AA') { return "Airmanship ride $name" }
                if ($cat -eq 'FF') { return "Formation ride $name" }
                return "ride $name"
}

# What flying formation with -Partner costs -Mission (both are syllabus rows). Every value is 0 or less:
#   Gap  the Level gap, either way round: -|LevelDifference| for each level apart (blank Levels: 0)
#   Mix  AAvFF (default -50) when one ride is Airmanship (AA) and the other Formation (FF)
# Also returns the two Levels and how far apart they are, for the reasons.
function Get-FormationPairPoints {
                param ($Mission, $Partner, $Config)

                $out = [PSCustomObject]@{ Gap = 0.0; Mix = 0.0; Level = $null; PartnerLevel = $null; Apart = 0.0 }
                if ($null -eq $Mission -or $null -eq $Partner) { return $out }
                $out.Level = Get-MissionLevel $Mission
                $out.PartnerLevel = Get-MissionLevel $Partner
                if ($null -ne $out.Level -and $null -ne $out.PartnerLevel -and $out.Level -ne $out.PartnerLevel) {
                                $out.Apart = [Math]::Abs($out.Level - $out.PartnerLevel)
                                $out.Gap = -1 * [Math]::Abs((Get-Weight $Config 'LevelDifference' 0)) * $out.Apart
                }
                $mine = (Get-MissionCategory (Get-NameText $Mission)).Category
                $theirs = (Get-MissionCategory (Get-NameText $Partner)).Category
                if (($mine -eq 'AA' -and $theirs -eq 'FF') -or ($mine -eq 'FF' -and $theirs -eq 'AA')) {
                                $out.Mix = -1 * [Math]::Abs((Get-Weight $Config 'AAvFF' -50))
                }
                return $out
}

# The formation rides other students could fly with this line's lead (from Get-FormationLineContext),
# without the lead's own. -NeedDual leaves out formation solos (the lead is a solo itself, so the
# other jet needs an IP). A context without ride details counts anyone who can fly formation.
function Get-FormationPartnerRides {
                param ($Context, [string]$Self, [switch]$NeedDual)

                $rides = Get-OptionalProperty $Context 'FormRides' $null
                if ($null -eq $rides) {
                                return @(foreach ($n in @($Context.FormCapable)) {
                                                if ([string]$n -ine $Self) { [PSCustomObject]@{ Student = [string]$n; Mission = $null; Solo = $false } }
                                })
                }
                return @(foreach ($r in @($rides)) {
                                if ([string]$r.Student -ieq $Self) { continue }
                                if ($NeedDual -and $r.Solo) { continue }
                                $r
                })
}

# The ride the other jet of a formation flies: the partner line's event, looked up in its student's
# syllabus when the line only has the name, or (auto) the first formation ride that student could fly
# there. $null when there is no student or the ride can't be worked out.
function Resolve-FormationPartnerMission {
                param ($Row, [array]$Students)

                if ($null -eq $Row) { return $null }
                $m = $Row.Mission
                if ($null -ne $m -and $m -isnot [string] -and $null -ne $m.PSObject.Properties['Type']) { return $m }
                $who = $Row.Student
                if (Test-IsSentinelStudent $who) { return $null }
                $student = $null
                if ($who -isnot [string] -and $null -ne $who.PSObject.Properties['Syllabus']) { $student = $who }
                else { $student = Resolve-StudentByName -Students $Students -Name $who }
                if ($null -eq $student) { return $null }
                $name = Get-NameText $m
                if ($name -ne '') { return (Find-SyllabusMission -Student $student -Mission $name) }
                foreach ($evt in @(Get-ValidOptedEvents -Student $student -Sortie $Row)) {
                                if ([string]$evt.Type -like '*Form*') { return $evt }
                }
                return $null
}

# The ride a wingman flies with a lead: the first formation ride that passes the hard rules there,
# in syllabus order, taking one in the lead's phase (AA or FF) first so both jets fly the same kind
# of ride. $null when no formation ride passes.
function Select-WingEventResult {
                param ($Hard, [string]$LeadPhase = '')

                $first = $null
                foreach ($er in @($Hard.EventResults)) {
                                if (-not $er.Passed -or [string]$er.Event.Type -notlike '*Form*') { continue }
                                if ($null -eq $first) { $first = $er }
                                if ($LeadPhase -ne '' -and (Get-MissionCategory ([string]$er.Mission)).Category -eq $LeadPhase) { return $er }
                }
                return $first
}


# =================================================================================
#  _   _               _   ____        _
# | | | | __ _ _ __ __| | |  _ \ _   _| | ___  ___
# | |_| |/ _` | '__/ _` | | |_) | | | | |/ _ \/ __|
# |  _  | (_| | | | (_| | |  _ <| |_| | |  __/\__ \
# |_| |_|\__,_|_|  \__,_| |_| \_\\__,_|_|\___||___/
#
# Test-HardRules never changes the student, the sortie or the syllabus.
# Without -Explain it stops at the first student-level failure (fast path for the
# fill and for drag heat). With -Explain it evaluates every rule so the board can
# list all of them.
# Each reason says what about the student or the line breaks the rule, in plain words.
# Each event result carries Formation for a formation ride: the other jet's ride (Partner),
# or the rides other students could fly with it (Candidates), for SoftRules -Formation.
# -FormPartnerRow: the lead line the wingman search is offering this line to.
# =================================================================================
function Test-HardRules {
                param (
                                [Parameter(Mandatory)] $Student,
                                [Parameter(Mandatory)] $Sortie,
                                [array]$Schedule = @(),
                                [array]$Students = @(),
                                [array]$Instructors = @(),
                                [double]$FormLookAhead = 22,
                                $Mission,
                                [switch]$IsWingCandidate,
                                [switch]$Explain,
                                [hashtable]$LineContext,
                                $FormPartnerRow
                )

                $violations = New-Object System.Collections.Generic.List[object]
                $notes = New-Object System.Collections.Generic.List[string]
                $eventResults = New-Object System.Collections.Generic.List[object]

                $start = Parse-ETD $Sortie.ETD
                $sortieType = [string]$Sortie.SortieType
                $isSimLine = Test-IsSimSortieType $sortieType
                $isOB = Test-IsOBSortieType $sortieType
                $isDayLocal = $sortieType -like '*Day Local*'
                $ip = Resolve-SortieInstructor -Instructors $Instructors -Instructor $Sortie.Instructor
                $ipName = Get-NameText $ip
                $ipBase = Get-BaseName $ipName
                $ipIsSim = $ipName -like '*SIM IP*'
                $lineId = [string](Get-OptionalProperty $Sortie 'BoardLineId' '')
                $studentName = [string]$Student.Name

                if ($null -eq $start) {
                                $violations.Add((New-RuleViolation 'BAD_ETD' "This line's ETD ('$($Sortie.ETD)') isn't a time FAIS can read"))
                                return (New-HardRuleResult $violations $notes $eventResults)
                }

                $timeline = @(Get-StudentTimeline -Student $Student -ExceptLineId $lineId)
                # One pass over the timeline instead of three Where-Object pipelines
                $startDate = $start.Date
                $todayL = New-Object System.Collections.Generic.List[object]
                $beforeL = New-Object System.Collections.Generic.List[object]
                $afterL = New-Object System.Collections.Generic.List[object]
                foreach ($t in $timeline) {
                        $td = $t.Start.Date
                        if ($td -eq $startDate) { $todayL.Add($t) } elseif ($td -lt $startDate) { $beforeL.Add($t) } else { $afterL.Add($t) }
                }
                $today = $todayL.ToArray()
                $stop = { (-not $Explain) -and (Test-AnyBlocking $violations) }

                # ---------------- O&B RETURN LINES ----------------
                # Return legs are filled from their O&B, never on their own
                if (Test-IsReturnSortieType $sortieType) {
                                $violations.Add((New-RuleViolation 'RETURN_LINE' (Get-ReturnLineMessage)))
                                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }
                }

                # ---------------- HOLD STATUS ----------------
                if (ConvertTo-FaisBool $Student.OnHold) {
                                $violations.Add((New-RuleViolation 'ON_HOLD' 'On hold (HOLD is checked for this student)'))
                                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }
                }

                # ---------------- STUDENT UNAVAILABILITY / ABSENCES ----------------
                # The sortie "really begins" 1.5 hr before the ETD and "ends" 2.5 hr after it.
                # Example: a 1000 sortie occupies ~0830-1230 for the absence check.
                $windowStart = $start.AddHours(-1.5)
                $windowEnd = $start.AddHours(2.5)
                foreach ($absence in @($Student.Absences)) {
                                if ($null -eq $absence -or $null -eq $absence.StartTime -or $null -eq $absence.EndTime) { continue }
                                if ($windowStart -lt $absence.EndTime -and $windowEnd -gt $absence.StartTime) {
                                                $sameDay = ($absence.StartTime.Date -eq $start.Date -and $absence.EndTime.Date -eq $start.Date)
                                                $fmt = if ($sameDay) { 'HHmm' } else { 'dd MMM HHmm' }
                                                $reason = if ([string]::IsNullOrWhiteSpace([string]$absence.Reason)) { '' } else { " ($($absence.Reason))" }
                                                $violations.Add((New-RuleViolation 'ABSENCE' ("Absent {0}-{1}{2}, and this line needs them {3}-{4} (1.5 hr before the ETD to 2.5 hr after)" -f $absence.StartTime.ToString($fmt), $absence.EndTime.ToString($fmt), $reason, $windowStart.ToString('HHmm'), $windowEnd.ToString('HHmm'))))
                                                break
                                }
                }
                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }

                # ---------------- CAPSTERS ----------------
                $isCap = ConvertTo-FaisBool $Student.IsCap
                $isIntl = ConvertTo-FaisBool $Student.IsInternational
                if ($isCap -and $sortieType -like '*O&B*') {
                                $violations.Add((New-RuleViolation 'CAP_OB' "CAP student, and CAP students don't fly O&Bs"))
                                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }
                }
                # CAPsters single turn ONLY (flights)
                if ($isCap -and -not $isSimLine) {
                                $flights = @($today.Where({ -not $_.IsSim }))
                                if ($flights.Count -ge 1) {
                                                $violations.Add((New-RuleViolation 'CAP_SINGLE_TURN' ("CAP student who already flies today ({0}); CAP students fly once a day" -f ((@($flights | ForEach-Object { Format-EventLabel $_.Start $_.Mission })) -join ', '))))
                                                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }
                                }
                }

                # ---------------- TRIPLE TURN PREVENTION ----------------
                $todayLabels = (@($today | ForEach-Object { Format-EventLabel $_.Start $_.Mission })) -join ', '
                if ($today.Count -ge 2) {
                                $violations.Add((New-RuleViolation 'TRIPLE_TURN' "Already has $($today.Count) events today ($todayLabels); a third in one day is not allowed"))
                                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }
                }
                elseif ($isOB -and $today.Count -ge 1) {
                                $violations.Add((New-RuleViolation 'OB_NOT_ONLY_EVENT' "Already has an event today ($todayLabels), and an O&B has to be the student's only event that day"))
                                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }
                }

                # ---------------- TURN TIME, DUTY DAY, CREW REST ----------------
                $returnStart = $null
                if ($isOB) {
                                $retRow = Get-LinkedReturnRow -Sortie $Sortie -Schedule $Schedule -StudentName $studentName
                                if ($null -ne $retRow) { $returnStart = Parse-ETD $retRow.ETD }
                }

                foreach ($evt in $today) {
                                $label = Format-EventLabel $evt.Start $evt.Mission
                                $tt = [Math]::Abs(($start - $evt.Start).TotalHours)
                                if ($tt -lt 3.25) {
                                                $violations.Add((New-RuleViolation 'TURN_TIME' ("Turn time {0} hr < 3.25 hr minimum (vs {1})" -f (Format-Hours $tt), $label)))
                                }
                                elseif ($tt -lt 3.5) {
                                                [void]$notes.Add('Less than 3.5 hr TT, Flt/CC Approval Required')
                                }
                                elseif ($tt -ge 6 -and $tt -le 9) {
                                                [void]$notes.Add('If this is a Night Flight SP will not have Duty Day')
                                }
                                elseif ($tt -gt 9) {
                                                $early = if ($evt.Start -lt $start) { $evt.Start } else { $start }
                                                $late = if ($evt.Start -lt $start) { $start } else { $evt.Start }
                                                $violations.Add((New-RuleViolation 'DUTY_DAY' ("Duty day too long: {0} hr from the {1} event to the {2} event (9 hr max)" -f (Format-Hours $tt), $early.ToString('HHmm'), $late.ToString('HHmm'))))
                                }

                                if ($null -ne $returnStart) {
                                                $rtt = [Math]::Abs(($returnStart - $evt.Start).TotalHours)
                                                if ($rtt -lt 3.25) {
                                                                $violations.Add((New-RuleViolation 'RETURN_TURN_TIME' ("Return leg {0}: turn time {1} hr < 3.25 hr (vs {2})" -f $returnStart.ToString('HHmm'), (Format-Hours $rtt), $label)))
                                                }
                                                elseif ($rtt -lt 3.5) {
                                                                [void]$notes.Add('Return Leg: Less than 3.5 hr TT, Flt/CC Approval Required')
                                                }
                                                elseif ($rtt -ge 6 -and $rtt -le 9) {
                                                                [void]$notes.Add('Return Leg: Night Flight Warning')
                                                }
                                                elseif ($rtt -gt 9) {
                                                                $violations.Add((New-RuleViolation 'RETURN_DUTY_DAY' ("Duty day too long: the {0} return leg is {1} hr from the {2} (9 hr max)" -f $returnStart.ToString('HHmm'), (Format-Hours $rtt), $label)))
                                                }
                                }
                }
                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }

                # Crew rest from the previous day's last event
                $before = $beforeL.ToArray()
                if ($before.Count -gt 0) {
                                $last = $before[$before.Count - 1]
                                if ($last.Start.Date -eq $start.Date.AddDays(-1)) {
                                                $rest = ($start - $last.Start).TotalHours
                                                if ($rest -lt 15) {
                                                                $violations.Add((New-RuleViolation 'CREW_REST' ("Only {0} hr since their last event the day before ({1}); crew rest needs 15 hr" -f (Format-Hours $rest), (Format-EventLabel $last.Start $last.Mission -WithDay))))
                                                }
                                }
                }
                # Crew rest before the next day's first event (multi-day boards)
                $after = $afterL.ToArray()
                if ($after.Count -gt 0) {
                                $next = $after[0]
                                $dayEnd = if ($null -ne $returnStart -and $returnStart -gt $start) { $returnStart } else { $start }
                                # A later event the same day is checked on its own line, so only the day's last event answers for tomorrow
                                $laterToday = @($today.Where({ $_.Start -gt $dayEnd }))
                                if ($laterToday.Count -eq 0 -and $next.Start.Date -eq $start.Date.AddDays(1)) {
                                                $rest = ($next.Start - $dayEnd).TotalHours
                                                if ($rest -lt 15) {
                                                                $violations.Add((New-RuleViolation 'CREW_REST_NEXT' ("Only {0} hr before their first event the next day ({1}); crew rest needs 15 hr" -f (Format-Hours $rest), (Format-EventLabel $next.Start $next.Mission -WithDay))))
                                                }
                                }
                }
                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }

                # ---------------- CAP / INTERNATIONAL NEED EXPERIENCED IPs ----------------
                if (($isCap -or $isIntl) -and ($isDayLocal -or $sortieType -like '*O&B*')) {
                                if (-not (ConvertTo-FaisBool $ip.IsExperienced)) {
                                                $who = if ($isCap) { 'CAP' } else { 'International' }
                                                $whoPlural = if ($isCap) { 'CAP students' } else { 'international students' }
                                                $expText = if ($ipBase -eq '' -or $ipBase -eq 'NEED IP') { "this line has no IP yet ($whoPlural need an experienced one)" } else { "$ipBase isn't marked as an experienced IP ($whoPlural need one)" }
                                                $violations.Add((New-RuleViolation 'EXP_IP' "$who student, and $expText"))
                                                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }
                                }
                }

                # ---------------- TRAINING FOLLOWING UNSAT EVENT ----------------
                # Cleared on the student once a line that cleans it up is filled (Clear-CleanedUnsat)
                if ((ConvertTo-FaisBool $Student.UnsatSim) -and ($isDayLocal -or $sortieType -like '*O&B*')) {
                                $need = if ((Get-UnsatSimKind $Student) -eq 'IFT') { 'an OFT or IFT' } else { 'an OFT' }
                                $violations.Add((New-RuleViolation 'UNSAT_SIM' "Last sim was unsatisfactory: no flights until a re-sim in $need"))
                }
                if ((ConvertTo-FaisBool $Student.UnsatFlight) -and $isSimLine) {
                                $violations.Add((New-RuleViolation 'UNSAT_FLIGHT' 'Last flight was unsatisfactory: no sims until they fly again'))
                }
                if (& $stop) { return (New-HardRuleResult $violations $notes $eventResults) }

                # ---------------- COLLECT EVENTS TO TEST ----------------
                $valid = @(Get-ValidOptedEvents -Student $Student -Sortie $Sortie)
                $eventsToTest = New-Object System.Collections.Generic.List[object]
                $explicitName = Get-NameText $Mission
                $explicitIneligible = $null

                if ($explicitName -ne '') {
                                $explicit = Find-SyllabusMission -Student $Student -Mission $explicitName
                                if ($null -eq $explicit) {
                                                $violations.Add((New-RuleViolation 'MISSION_NOT_FOUND' "$explicitName isn't in $studentName's syllabus" -Mission $explicitName))
                                }
                                else {
                                                $eventsToTest.Add($explicit)
                                                $isValid = $false
                                                foreach ($v in $valid) { if ([string]$v.Mission -ieq [string]$explicit.Mission) { $isValid = $true; break } }
                                                if (-not $isValid) {
                                                                # Not opted (already flown, or a prereq still to fly) is its own flag; anything
                                                                # else is about this line (wrong type, pinned elsewhere, no O&B second leg)
                                                                $notOpted = Get-NotOptedReason -Student $Student -Mission $explicit
                                                                if ($notOpted -ne '') {
                                                                                $explicitIneligible = New-RuleViolation 'NOT_OPTED' $notOpted -Mission ([string]$explicit.Mission)
                                                                }
                                                                else {
                                                                                $explicitIneligible = New-RuleViolation 'MISSION_NOT_ELIGIBLE' (Get-IneligibleReason -Student $Student -Mission $explicit -Sortie $Sortie) -Mission ([string]$explicit.Mission)
                                                                }
                                                }
                                }
                }
                else {
                                if ($valid.Count -eq 0) {
                                                $violations.Add((New-RuleViolation 'NO_ELIGIBLE_EVENT' (Get-NoEligibleMessage -Student $Student -Sortie $Sortie)))
                                }
                                foreach ($v in $valid) { $eventsToTest.Add($v) }
                }

                $completedReal = foreach ($t in $timeline) { if (-not $t.IsReservation) { $t } }
                $completedReal = @($completedReal)
                # A wingman the board already paired to this line satisfies the formation-lead checks
                $pinnedWing = if ($IsWingCandidate) { $null } else { Get-PinnedWingRow -Sortie $Sortie -Schedule $Schedule }

                # The line this one flies formation with: the lead the wingman search is offering it to,
                # the lead the board paired it to as wingman, or the wingman paired to it as lead. Its ride
                # is only looked up when this line has a formation ride to test.
                $partnerRow = $FormPartnerRow
                if ($null -eq $partnerRow) {
                                if ($IsWingCandidate) { $partnerRow = Get-PairedLeadRow -Sortie $Sortie -Schedule $Schedule }
                                else { $partnerRow = $pinnedWing }
                }
                $partnerMission = $null
                $partnerName = ''
                if ($null -ne $partnerRow) {
                                $anyForm = $false
                                foreach ($e in $eventsToTest) { if ([string]$e.Type -like '*Form*') { $anyForm = $true; break } }
                                if ($anyForm) {
                                                $partnerName = Get-NameText $partnerRow.Student
                                                $partnerMission = Resolve-FormationPartnerMission -Row $partnerRow -Students $Students
                                }
                }

                foreach ($evt in $eventsToTest) {
                                $ev = New-Object System.Collections.Generic.List[object]
                                $en = New-Object System.Collections.Generic.List[string]
                                $mName = ([string]$evt.Mission).Trim()
                                $mType = ([string]$evt.Type).Trim()
                                $mIsCheck = ConvertTo-FaisBool $evt.IsCheck
                                $formation = $null

                                if ($null -ne $explicitIneligible) { $ev.Add($explicitIneligible) }

                                # Formations are blocked from O&Bs (temporary rule)
                                if ($mType -like '*Form*' -and $sortieType -like '*O&B*') {
                                                $ev.Add((New-RuleViolation 'FORM_ON_OB' "$mName is a formation ride, and O&Bs are flown single-ship" -Mission $mName))
                                }
                                # Checkrides are blocked from O&Bs entirely
                                if ($sortieType -like '*O&B*' -and $mIsCheck) {
                                                $ev.Add((New-RuleViolation 'CHECK_ON_OB' "$mName is a checkride, and checkrides aren't flown on O&Bs" -Mission $mName))
                                }
                                # O&B second leg has to exist and can't be a checkride
                                if ($isOB) {
                                                $reserved = @(Get-ReservedMissionNames -Student $Student -ExceptLineId $lineId)
                                                $nextEvents = @(Get-OptedEvents -SyllabusData $Student.Syllabus -AssumeComplete @($mName) -ExcludeMissions $reserved |
                                                                Where-Object { ([string]$_.Type).Trim() -in @('Single', 'Formation', 'Both') } |
                                                                Sort-Object -Property { Get-SyllabusSortKey $_ })
                                                if ($nextEvents.Count -eq 0) {
                                                                $ev.Add((New-RuleViolation 'OB_NO_SECOND_LEG' (Get-NoSecondLegMessage $mName) -Mission $mName))
                                                }
                                                elseif (ConvertTo-FaisBool $nextEvents[0].IsCheck) {
                                                                $ev.Add((New-RuleViolation 'OB_RETURN_CHECK' "The return leg would have to be $($nextEvents[0].Mission), a checkride, and checkrides aren't flown on O&Bs" -Mission $mName))
                                                }
                                }

                                # Checkride evaluator independence, and only Check IPs give checkrides
                                if ($mIsCheck) {
                                                foreach ($past in $completedReal) {
                                                                if ($past.IsSim -or [string]::IsNullOrWhiteSpace($past.Instructor)) { continue }
                                                                if ((Get-BaseName $past.Instructor) -ieq $ipBase -and $ipBase -ne '') {
                                                                                $ev.Add((New-RuleViolation 'CHECK_SAME_IP' ("{0} is a checkride, and {1} already flew with this student ({2} {3}); a checkride needs an IP who hasn't" -f $mName, $ipBase, $past.Mission, $past.Start.ToString('dd MMM')) -Mission $mName))
                                                                                break
                                                                }
                                                }
                                                if (-not (ConvertTo-FaisBool $ip.IsCheck)) {
                                                                $who = if ($ipBase -eq '' -or $ipBase -eq 'NEED IP') { 'this line has no IP yet' } else { "$ipBase isn't a check pilot" }
                                                                $ev.Add((New-RuleViolation 'CHECK_NEEDS_CHECK_IP' "$mName is a checkride, and $who" -Mission $mName))
                                                }
                                }

                                # Two formation solos never fly together: neither jet would have an IP
                                if ($mType -like '*Form*' -and $null -ne $partnerMission) {
                                                if ((Test-IsFormSoloEvent $evt) -and (Test-IsFormSoloEvent $partnerMission)) {
                                                                $whose = if ($partnerName -ne '') { "$partnerName's " } else { '' }
                                                                $ev.Add((New-RuleViolation 'FORM_SOLO_PAIR' ("No IP in either jet: {0} is a formation solo, and so is {1}{2} on the {3} line. A formation needs an IP in at least one jet." -f $mName, $whose, (Get-NameText $partnerMission), (Format-EtdShort $partnerRow.ETD)) -Mission $mName))
                                                }
                                                $formation = [PSCustomObject]@{ Partner = $partnerMission; PartnerName = $partnerName; PartnerEtd = $partnerRow.ETD; Candidates = @() }
                                }

                                # Formation lead: needs an open line for a wingman / DS. If no other
                                # student can fly Form here but one can fly single-ship, prefer single-ship.
                                # A formation solo needs a wingman who flies with an IP.
                                if ($mType -like '*Form*' -and -not $IsWingCandidate -and $null -eq $partnerRow -and ($Explain -or -not (Test-AnyBlocking $ev))) {
                                                $ctx = $null
                                                if ($null -ne $LineContext -and $LineContext.ContainsKey('Formation')) { $ctx = $LineContext['Formation'] }
                                                else {
                                                                $ctx = Get-FormationLineContext -Sortie $Sortie -Schedule $Schedule -Students $Students -FormLookAhead $FormLookAhead
                                                                if ($null -ne $LineContext) { $LineContext['Formation'] = $ctx }
                                                }
                                                $isSolo = Test-IsFormSoloEvent $evt
                                                $partners = @(Get-FormationPartnerRides -Context $ctx -Self $studentName -NeedDual:$isSolo)
                                                if (@($ctx.OpenWingLines).Count -lt 1) {
                                                                $ev.Add((New-RuleViolation 'FORM_NO_WING_LINE' ("{0} is a formation ride and needs a second jet, but no open Day Local line takes off within {1} min of this one" -f $mName, [int]$FormLookAhead) -Mission $mName))
                                                }
                                                elseif ($partners.Count -eq 0) {
                                                                if (Test-SetHasOther $ctx.SingleCapable $studentName) {
                                                                                $why = if ($isSolo) { "No other student is up for a formation ride with an IP ($mName is a formation solo, so the other jet needs one)" } else { 'No other student is up for a formation ride' }
                                                                                $ev.Add((New-RuleViolation 'FORM_PREFER_SINGLE' "$why, and another student can fly single-ship here instead" -Severity Advisory -Mission $mName))
                                                                }
                                                                else {
                                                                                [void]$en.Add('Direct Support Required')
                                                                }
                                                }
                                                else {
                                                                $formation = [PSCustomObject]@{ Partner = $null; PartnerName = ''; PartnerEtd = $null; Candidates = $partners }
                                                }
                                }

                                # Solo flight continuity (notes only)
                                if (-not $isSimLine -and $mType -like '*Solo*') {
                                                [void]$en.Add('Solo Flight')
                                                if (-not $ipIsSim -and $ipBase -ne '' -and $ipBase -ne 'NEED IP') {
                                                                $last5 = @($completedReal | Where-Object { -not $_.IsSim -and $_.Start -lt $start -and -not [string]::IsNullOrWhiteSpace($_.Instructor) } |
                                                                                Sort-Object -Property Start -Descending | Select-Object -First 5)
                                                                $found = $false
                                                                foreach ($f in $last5) { if ((Get-BaseName $f.Instructor) -ieq $ipBase) { $found = $true; break } }
                                                                if (-not $found) { [void]$en.Add('Need IP in Continuity to Brief') }
                                                }
                                }

                                $eventResults.Add([PSCustomObject]@{
                                                Event      = $evt
                                                Mission    = $mName
                                                Passed     = (-not (Test-AnyBlocking $ev))
                                                Violations = $ev.ToArray()
                                                Notes      = $en.ToArray()
                                                Formation  = $formation
                                })
                }

                return (New-HardRuleResult $violations $notes $eventResults)
}

# Legacy entry point: $true / $false like the old HardRules, with its side effects
# (Student.OptedEvents, Sortie.Mission = first passing event by Syllabus ID, Student.PendingNote)
function HardRules {
                param (
                                $Student,
                                $Sortie,
                                $Schedule,
                                $FormLookAhead = 22,
                                $Students,
                                [switch]$IsWingCandidate
                )

                $preset = $null
                if ($null -ne $Sortie.Mission -and $Sortie.Mission -isnot [string] -and (Get-NameText $Sortie.Mission) -ne '') { $preset = $Sortie.Mission }
                $r = Test-HardRules -Student $Student -Sortie $Sortie -Schedule @($Schedule) -Students @($Students) -FormLookAhead $FormLookAhead `
                                -Mission $preset -IsWingCandidate:$IsWingCandidate
                if (-not $r.Passed) {
                                $Student | Add-Member -MemberType NoteProperty -Name 'PendingNote' -Value $null -Force
                                return $false
                }

                $passed = @($r.PassedEvents | Sort-Object -Property { Get-SyllabusSortKey $_ })
                $Student | Add-Member -MemberType NoteProperty -Name 'OptedEvents' -Value $passed -Force
                $Sortie.Mission = $passed[0]
                $notes = @(Get-ChosenEventNotes -Hard $r -Evt $passed[0] -Soft $null)
                $joined = if ($notes.Count -gt 0) { $notes -join ' | ' } else { $null }
                $Student | Add-Member -MemberType NoteProperty -Name 'PendingNote' -Value $joined -Force
                return $true
}

function New-HardRuleResult {
                param ($Violations, $Notes, $EventResults)

                $events = @($EventResults.ToArray())
                $passedEvents = @(foreach ($e in $events) { if ($e.Passed) { $e.Event } })
                $studentBlocked = Test-AnyBlocking $Violations.ToArray()
                $uniqueNotes = @($Notes.ToArray() | Select-Object -Unique)
                return [PSCustomObject]@{
                                Passed       = ((-not $studentBlocked) -and $passedEvents.Count -gt 0)
                                Violations   = $Violations.ToArray()
                                Notes        = $uniqueNotes
                                PassedEvents = $passedEvents
                                EventResults = $events
                }
}

# Why the student has nothing to fly on this sortie type
function Get-NoEligibleMessage {
                param ($Student, $Sortie)

                $sortieType = [string]$Sortie.SortieType
                $label = if ([string]::IsNullOrWhiteSpace($sortieType)) { 'this line' } else { "$(Get-AOrAn $sortieType) $sortieType line" }
                $lineId = [string](Get-OptionalProperty $Sortie 'BoardLineId' '')
                $reserved = @(Get-ReservedMissionNames -Student $Student -ExceptLineId $lineId)
                $opted = @(Get-OptedEvents -SyllabusData $Student.Syllabus -ExcludeMissions $reserved | Sort-Object -Property { Get-SyllabusSortKey $_ })
                if ($opted.Count -eq 0) { return 'Nothing left to schedule: the syllabus is done, or the next events are already on other lines' }

                $types = Get-AllowedEventTypes $sortieType
                $fits = @($opted | Where-Object { $null -ne $types -and ([string]$_.Type).Trim() -in $types })
                if ($fits.Count -gt 0 -and (Test-IsOBSortieType $sortieType)) {
                                return (Get-NoSecondLegMessage ([string]$fits[0].Mission))
                }
                $next = @($opted | Select-Object -First 3 | ForEach-Object { "$($_.Mission) ($(Get-EventTypeWord ([string]$_.Type)))" })
                $verb = if ($next.Count -eq 1) { 'is' } else { 'are' }
                return ("Nothing they can fly on {0}: next up {1} {2}" -f $label, $verb, ($next -join ', '))
}

# Mission name (upper case) -> complete, for a student's whole syllabus
function Get-MissionDoneMap {
                param ($Student)

                $done = @{}
                foreach ($m in @($Student.Syllabus)) { if ($null -ne $m) { $done[([string]$m.Mission).Trim().ToUpperInvariant()] = (Test-MissionComplete $m) } }
                return $done
}

# Why a student can't fly an event yet ('' when they can): it is already complete, or a
# prereq isn't complete yet (e.g. a sim whose prereq is the dollar ride). The whole reason:
# 'FT5102 is already complete' / "Can't fly FE3102 yet: FT5001 has to be done first".
# -DoneMap: a Get-MissionDoneMap result, when checking many events of one student.
function Get-NotOptedReason {
                param ($Student, $Mission, [hashtable]$DoneMap)

                $name = ([string]$Mission.Mission).Trim()
                if (Test-MissionComplete $Mission) { return "$name is already complete" }
                $prereqText = [string]$Mission.Prereqs
                if ($prereqText.Trim() -eq '0' -or [string]::IsNullOrWhiteSpace($prereqText)) { return '' }
                $done = if ($null -ne $DoneMap) { $DoneMap } else { Get-MissionDoneMap $Student }
                $missing = @($prereqText -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' -and -not $done[$_.ToUpperInvariant()] })
                if ($missing.Count -eq 0) { return '' }
                return "Can't fly $name yet: $(Format-MissingPrereqs $missing)"
}

# Why one specific event can't go on this line (the whole reason)
function Get-IneligibleReason {
                param ($Student, $Mission, $Sortie)

                $name = ([string]$Mission.Mission).Trim()
                if (Test-MissionComplete $Mission) { return "$name is already complete" }

                $done = @{}
                foreach ($m in @($Student.Syllabus)) { $done[([string]$m.Mission).Trim().ToUpperInvariant()] = (Test-MissionComplete $m) }
                $prereqText = [string]$Mission.Prereqs
                if ($prereqText.Trim() -ne '0' -and -not [string]::IsNullOrWhiteSpace($prereqText)) {
                                $missing = @($prereqText -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' -and -not $done[$_.ToUpperInvariant()] })
                                if ($missing.Count -gt 0) { return "Can't fly $name yet: $(Format-MissingPrereqs $missing)" }
                }

                $lineId = [string](Get-OptionalProperty $Sortie 'BoardLineId' '')
                $reserved = @(Get-ReservedMissionNames -Student $Student -ExceptLineId $lineId)
                if ($reserved -contains [string]$Mission.Mission) { return "$name is already on another of their lines" }

                $sortieType = [string]$Sortie.SortieType
                $types = Get-AllowedEventTypes $sortieType
                if ($null -eq $types -or ([string]$Mission.Type).Trim() -notin $types) {
                                $what = Get-EventTypeWord ([string]$Mission.Type)
                                $line = if ([string]::IsNullOrWhiteSpace($sortieType)) { 'this line' } else { "$(Get-AOrAn $sortieType) $sortieType line" }
                                return "$name is $(Get-AOrAn $what) $what, which can't go on $line"
                }
                if (Test-IsOBSortieType $sortieType) { return (Get-NoSecondLegMessage $name) }
                return "$name isn't available here"
}


# =================================================================================
#  ____         __ _     ____        _
# / ___|  ___  / _| |_  |  _ \ _   _| | ___  ___
# \___ \ / _ \| |_| __| | |_) | | | | |/ _ \/ __|
#  ___) | (_) |  _| |_  |  _ <| |_| | |  __/\__ \
# |____/ \___/|_|  \__| |_| \_\\__,_|_|\___||___/
#
# Score for one student flying $Sortie.Mission on $Sortie. Higher is better.
# -Detailed returns {Score, Breakdown (label -> points), Reasons (label -> text for
# the board), Notes, Student, Mission, ETD}.
# -Formation: the event result's Formation from Test-HardRules (formation rides only).
# =================================================================================
function SoftRules {
                param (
                                $Student,
                                $Config,
                                $Sortie,
                                [array]$Instructors = @(),
                                [switch]$Detailed,
                                $Formation
                )

                $Score = 0.0
                $Breakdown = [ordered]@{}
                $Reasons = [ordered]@{}
                $NewNotes = New-Object System.Collections.Generic.List[string]
                $SortieDate = Parse-ETD $Sortie.ETD
                $missionName = Get-NameText $Sortie.Mission
                $missionType = [string](Get-OptionalProperty $Sortie.Mission 'Type' '')
                $missionIsCheck = ConvertTo-FaisBool (Get-OptionalProperty $Sortie.Mission 'IsCheck' $false)
                $sortieType = [string]$Sortie.SortieType
                $ip = Resolve-SortieInstructor -Instructors $Instructors -Instructor $Sortie.Instructor
                $CurrentIP = Get-NameText $ip
                $CurrentIP_Base = ''
                $CurrentIP_Short = ''

                ####################################
                # RULE : DOLLAR RIDE BONUS
                # Gets dollar rides out the door
                ####################################
                if ($missionName -like '*FT5001*') {
                                $pts = Get-Weight $Config 'DollarRideBonus'
                                $Score += $pts
                                $Breakdown['Dollar Ride Bonus'] = $pts
                                $Reasons['Dollar Ride Bonus'] = "Dollar Ride $missionName"
                }

                ###############################################################
                # RULE : Sim Stop Prevention
                # Every flight that gets scheduled creates a 'debt' that is paid off by completing sims
                ###############################################################
                $simDebt = 0.0
                if ($null -ne $Student.SimDebt -and [string]$Student.SimDebt -ne '') { $simDebt = [double]$Student.SimDebt }
                # A negative SimDebt means the student is ahead on sims. One decimal, like the points
                # the board shows next to it.
                $debtShown = [math]::Round([math]::Abs($simDebt), 1)
                $debtText = if ($simDebt -lt 0) { "Sim credit $(Format-Number $debtShown)" } else { "Sim Debt $(Format-Number $debtShown)" }
                if ($missionName -like '*FT5*' -or $missionName -like '*FF5*' -or $missionName -like '*AA5*') {
                                $pts = -$simDebt
                                $Score += $pts
                                $Breakdown['Sim Debt (flight)'] = $pts
                                $Reasons['Sim Debt (flight)'] = if ($simDebt -lt 0) { "$debtText, flight uses it" } else { "$debtText, flight adds to it" }
                }
                elseif ($missionName -like '*FI3*' -or $missionName -like '*FE3*' -or $missionName -like '*FI4*' -or $missionName -like '*FE4*' -or
                                $missionName -like '*FN3*' -or $missionName -like '*FN4*' -or $missionName -like '*AA4*') {
                                $pts = $simDebt
                                $Score += $pts
                                $Breakdown['Sim Debt (sim)'] = $pts
                                $Reasons['Sim Debt (sim)'] = if ($simDebt -lt 0) { "$debtText, sim adds to it" } else { "$debtText, sim pays it down" }
                }

                ####################################
                # RULE: CAP BONUS
                # CAPsters don't usually double turn, so give them a bonus to get on the schedule
                ####################################
                $isCap = ConvertTo-FaisBool $Student.IsCap
                if ($isCap) {
                                $pts = Get-Weight $Config 'CAPBonus'
                                $Score += $pts
                                $Breakdown['CAP Bonus'] = $pts
                                $Reasons['CAP Bonus'] = 'CAP student'
                }

                #####################################
                # RULE: STRINGS AND COUNTERS (AETCI instructor continuity)
                # Three rides in a row with one counter is the goal; 2 and 4-strings are acceptable, 5+ is not.
                # Counted like the String Tracker (Get-StringPlacement): per category, in mission order, and
                # one different counter in between does not break a string (A,A,B,A is a 3-string with A).
                #   - The zipper ride (B) only costs the Zipper weight, and only while a 2-string waits on it
                #   - The ride back to the string (A) scores like any other ride in the string
                #   - Break String only when a 2-string really ends (two different counters in a row)
                #   - Ending a 2-string to make a new 2-string (A,A,B + B) is even: 0
                #   - Non-counters score 0 and break no strings, unless they fly two in a row (then they count)
                #   - Alternating counters (A,B,A + B) are not a string: no Continue String, only the Zipper weight
                # Flights only: a sim line, solo or check ride never scores here, and past sims never count
                #####################################
                # Parse each ETD once (it was parsed up to three times per mission)
                $PastFlights = @(
                                $(foreach ($pm in @($Student.Syllabus)) {
                                                if (-not (Test-MissionComplete $pm)) { continue }
                                                $pmStart = Parse-ETD $pm.ETD
                                                if ($null -eq $pmStart -or -not ($pmStart -lt $SortieDate)) { continue }
                                                $pmIp = Get-NameText $pm.Instructor
                                                if ([string]::IsNullOrWhiteSpace($pmIp)) { continue }
                                                if ((Get-MissionKind -Mission $pm -InstructorName $pmIp) -ne 'Flight') { continue }
                                                [PSCustomObject]@{ Item = $pm; Start = $pmStart }
                                }) | Sort-Object -Property Start -Descending | ForEach-Object { $_.Item }
                )

                $hasRealIP = ($CurrentIP -ne '' -and $CurrentIP -notmatch 'SIM IP' -and $CurrentIP -ne 'NEED IP')
                $isFlightSortie = -not (Test-IsSimSortieType $sortieType) -and $missionType -notmatch '(?i)^\s*(IFT|OFT)\s*$'
                $Placement = $null
                $missionRow = if ($Sortie.Mission -is [string]) { Find-SyllabusMission -Student $Student -Mission $Sortie.Mission } else { $Sortie.Mission }
                if ($hasRealIP -and $isFlightSortie -and $null -ne $SortieDate -and $null -ne $missionRow) {
                                $CurrentIP_Base = Get-BaseName $CurrentIP
                                $CurrentIP_Short = Get-ShortIPName $CurrentIP
                                $Placement = Get-StringPlacement -Student $Student -Mission $missionRow -Instructor $CurrentIP `
                                                -IsCounter (ConvertTo-FaisBool $ip.IsCounter -Default $true) -Before $SortieDate -Instructors $Instructors
                }

                if ($null -ne $Placement -and -not $Placement.IsCounter) {
                                $Breakdown['Non-Counter'] = 0
                                $Reasons['Non-Counter'] = "$CurrentIP_Short is a non-counter (breaks no strings)"
                }
                elseif ($null -ne $Placement) {
                                $o = $Placement.Outlook
                                $arrow = " $([char]0x2192) "
                                # 2-strings this ride ends (a 1-ride IP or a finished 3+ string has nothing to lose)
                                $ended = @($o.Broken | Where-Object { $_.Length -eq 2 })
                                $endedText = (@($ended | ForEach-Object { "$($_.Length) String w/ $(Get-ShortIPName $_.IP)" }) -join ', ')

                                if ($o.Alternating) {
                                                # Not a string: no Continue String, and no penalty of its own beyond the Zipper weight
                                                $pts = Get-Weight $Config 'Zipper'
                                                $Score += $pts
                                                $Breakdown['Zipper'] = $pts
                                                $last = Get-ShortIPName $o.LastIP
                                                $Reasons['Zipper'] = "Zipper: alternating counters $CurrentIP_Short$arrow$last$arrow$CurrentIP_Short$arrow$last (not a string)"
                                }
                                elseif ($o.Length -eq 2 -and $ended.Count -gt 0) {
                                                # A 2-string for a 2-string: even
                                                $Breakdown['String Swap'] = 0
                                                $Reasons['String Swap'] = "2 String$(if ($Placement.TwoInRow) { ' (non-counter, 2 in a row)' }), ends $endedText"
                                }
                                elseif ($o.Length -ge 2) {
                                                $tags = @(
                                                                if ($o.Zipper) { "zipper over $(Get-ShortIPName $o.LastIP)" }
                                                                if ($Placement.TwoInRow) { 'non-counter, 2 in a row' }
                                                )
                                                $StringText = "$($o.Length) String$(if ($tags.Count -gt 0) { " ($($tags -join ', '))" })"
                                                if ($o.Length -ge 5) {
                                                                $pts = Get-Weight $Config 'String5' -100
                                                                $Score += $pts
                                                                $Breakdown['String 5'] = $pts
                                                                $Reasons['String 5'] = $StringText
                                                }
                                                elseif ($o.Length -eq 4) {
                                                                $pts = Get-Weight $Config 'String4' -10
                                                                $Score += $pts
                                                                $Breakdown['String 4'] = $pts
                                                                $Reasons['String 4'] = $StringText
                                                }
                                                else {
                                                                $pts = Get-Weight $Config 'ContString'
                                                                $Score += $pts
                                                                $Breakdown['Continue String'] = $pts
                                                                $Reasons['Continue String'] = $StringText
                                                                # A student with a lot of 1-strings and counters gets more for keeping this IP
                                                                $disc = 0.0
                                                                $discRaw = Get-OptionalProperty $Student 'DiscontinuityScore' $null
                                                                if ($null -ne $discRaw -and [string]$discRaw -ne '') { $disc = [double]$discRaw }
                                                                if ($disc -ne 0) {
                                                                                $Score += $disc
                                                                                $Breakdown['Discontinuity (string)'] = $disc
                                                                                $Reasons['Discontinuity (string)'] = "Discontinuity $(Format-Number $disc), $StringText"
                                                                }
                                                                if ($isCap) {
                                                                                $pts2 = Get-Weight $Config 'CAPBonus'
                                                                                $Score += $pts2
                                                                                $Breakdown['CAP Bonus (string)'] = $pts2
                                                                                $Reasons['CAP Bonus (string)'] = "CAP student, $StringText"
                                                                }
                                                }
                                }

                                if ($ended.Count -gt 0 -and -not $Breakdown.Contains('String Swap')) {
                                                $pts = (Get-Weight $Config 'BreakString') * $ended.Count
                                                $Score += $pts
                                                $Breakdown['Break String'] = $pts
                                                $Reasons['Break String'] = (@($ended | ForEach-Object { "Breaks $($_.Length) String w/ $(Get-ShortIPName $_.IP)" }) -join ', ')
                                }

                                # The zipper ride: a 2-string goes on only if its IP flies the next ride
                                $waiting = @($o.Bridged | Where-Object { $_.Length -eq 2 })
                                if (-not $o.Alternating -and $waiting.Count -gt 0) {
                                                $pts = Get-Weight $Config 'Zipper'
                                                $Score += $pts
                                                $Breakdown['Zipper'] = $pts
                                                $Reasons['Zipper'] = (@($waiting | ForEach-Object { "Zipper: $(Get-ShortIPName $_.IP)'s $($_.Length) String waits on the next ride" }) -join ', ')
                                }

                                ##################################################
                                # RULE : Counter Limit
                                # Keeps counters to the minimum practical. The AETCI limit (6 in Fundamental (FT, FF), 3 in
                                # Airmanship (AA)) is only shown in the reasons: going over is not a hard rule.
                                ##################################################
                                $ofLimit = "$($Placement.CounterCount) of $($Placement.Limit) $($Placement.Phase) counters"
                                if (-not $Placement.NewCounter) {
                                                $pts = Get-Weight $Config 'CounterContinuity' 5
                                                $Score += $pts
                                                $Breakdown['Counter Continuity'] = $pts
                                                $Reasons['Counter Continuity'] = "$CurrentIP_Short already counts ($ofLimit)"
                                }
                                else {
                                                # Shown when it scores, or when this counter is the phase's last one (or past it)
                                                $pts = Get-Weight $Config 'NewCounter' 0
                                                if ($pts -ne 0 -or $Placement.CounterCount -ge $Placement.Limit) {
                                                                $Score += $pts
                                                                $Breakdown['New Counter'] = $pts
                                                                $Reasons['New Counter'] = "$CurrentIP_Short is a new counter ($ofLimit)"
                                                }
                                }
                }

                ##################################################
                # RULE : SIMULATOR TYPE MATCHING
                # Prioritizes putting OFT events in OFT slots and IFT events in IFT slots.
                ##################################################
                if ($sortieType -match 'OFT' -and $missionType -match 'IFT') {
                                $pts = Get-Weight $Config 'OFTIFTPen'
                                $Score += $pts
                                $Breakdown['OFT/IFT Mismatch'] = $pts
                                $Reasons['OFT/IFT Mismatch'] = "IFT event $missionName in an OFT"
                                [void]$NewNotes.Add("$missionName (IFT) in an OFT")
                }

                ##################################################
                # RULE : FORMATION PAIRS
                # Both jets of a formation should fly the same kind of ride at about the same level.
                # A Level gap (either way round: -|LevelDifference| per level) and an Airmanship (AA)
                # ride flying with a Formation (FF) ride (AAvFF) both cost points, on the lead's line
                # and on the wingman's. -Formation names the other jet's ride when the pair is known;
                # for a lead with no wingman yet, the ride other students could fly with it that costs
                # the least is the one counted.
                ##################################################
                if ($null -ne $Formation -and $missionType -like '*Form*' -and $null -ne $missionRow) {
                                $partner = Get-OptionalProperty $Formation 'Partner' $null
                                $partnerWho = [string](Get-OptionalProperty $Formation 'PartnerName' '')
                                $expected = $false
                                $fp = $null
                                if ($null -ne $partner) { $fp = Get-FormationPairPoints -Mission $missionRow -Partner $partner -Config $Config }
                                else {
                                                # Several students often have the same ride next: each ride is counted once
                                                $seenRides = @{}
                                                foreach ($cand in @(Get-OptionalProperty $Formation 'Candidates' @())) {
                                                                if ($null -eq $cand -or $null -eq $cand.Mission) { continue }
                                                                $rideKey = (Get-NameText $cand.Mission).ToUpperInvariant()
                                                                if ($seenRides.ContainsKey($rideKey)) { continue }
                                                                $seenRides[$rideKey] = $true
                                                                $cfp = Get-FormationPairPoints -Mission $missionRow -Partner $cand.Mission -Config $Config
                                                                if ($null -eq $fp -or ($cfp.Gap + $cfp.Mix) -gt ($fp.Gap + $fp.Mix)) {
                                                                                $fp = $cfp
                                                                                $partner = $cand.Mission
                                                                                $partnerWho = [string]$cand.Student
                                                                }
                                                }
                                                $expected = ($null -ne $partner)
                                }
                                if ($null -ne $fp) {
                                                $whose = if ($partnerWho -ne '') { "$partnerWho's " } else { '' }
                                                if ($fp.Gap -ne 0) {
                                                                $Score += $fp.Gap
                                                                $Breakdown['Formation Level Gap'] = $fp.Gap
                                                                $opening = if ($expected) { 'Closest formation partner available is' } else { 'Flies with' }
                                                                $Reasons['Formation Level Gap'] = "{0} {1}{2}: formation levels {3} and {4}, {5} apart" -f $opening, $whose, (Get-NameText $partner), (Format-Number $fp.Level), (Format-Number $fp.PartnerLevel), (Format-Number $fp.Apart)
                                                }
                                                if ($fp.Mix -ne 0) {
                                                                $Score += $fp.Mix
                                                                $Breakdown['AA vs FF'] = $fp.Mix
                                                                $mine = Format-FormationRide $missionRow
                                                                $theirs = "$whose$(Format-FormationRide $partner)"
                                                                if ($expected) {
                                                                                $kind = if ((Get-MissionCategory $missionName).Category -eq 'AA') { 'Airmanship' } else { 'Formation' }
                                                                                $Reasons['AA vs FF'] = "No $kind partner available: $mine would fly with $theirs"
                                                                }
                                                                else { $Reasons['AA vs FF'] = "$mine flying with $theirs" }
                                                }
                                }
                }

                ############################################
                # RULE: EXHAUSTION POINTS
                # Starts subtracting points the busier and busier the SP is
                ############################################
                $ExhaustionDays = Get-Weight $Config 'ExhaustionDays' 5
                $ExhaustionMult = Get-Weight $Config 'ExhaustionMult' 1
                $RecentFlights = 0
                $RecentSims = 0
                foreach ($m in @($Student.Syllabus)) {
                                if (-not (Test-MissionComplete $m)) { continue }
                                $EventDate = Parse-ETD $m.ETD
                                if ($null -eq $EventDate -or $null -eq $SortieDate) { continue }
                                $DaysDiff = ($SortieDate.Date - $EventDate.Date).TotalDays
                                if ($DaysDiff -ge 0 -and $DaysDiff -le $ExhaustionDays -and $EventDate -lt $SortieDate) {
                                                if ((Get-MissionKind -Mission $m -InstructorName (Get-NameText $m.Instructor)) -eq 'Sim') { $RecentSims++ } else { $RecentFlights++ }
                                }
                }
                $pts = (($RecentFlights * 2) + $RecentSims) * $ExhaustionMult
                $Score += $pts
                $Breakdown['Exhaustion'] = $pts
                $recentParts = @(
                                if ($RecentFlights -gt 0) { Format-Count $RecentFlights 'Flight' }
                                if ($RecentSims -gt 0) { Format-Count $RecentSims 'Sim' }
                )
                $recentText = if ($recentParts.Count -gt 0) { $recentParts -join ' and ' } else { 'No Flights or Sims' }
                $dayWord = if ($ExhaustionDays -eq 1) { 'Day' } else { 'Days' }
                $Reasons['Exhaustion'] = "$recentText in last $(Format-Number $ExhaustionDays) $dayWord"

                ##########################################################
                # RULE: BIT TRACKER
                # Only run the BIT Tracker if the event being scheduled is a flight (Not IFT/OFT)
                ##########################################################
                if (-not (Test-IsSimSortieType $sortieType) -and $PastFlights.Count -gt 0 -and $null -ne $SortieDate) {
                                $BIT_X = Get-Weight $Config 'BIT_X' 1.5
                                $BIT_Y = Get-Weight $Config 'BIT_Y' 6
                                $LastFlightDate = Parse-ETD $PastFlights[0].ETD
                                $EffectiveBreakDays = ($SortieDate.Date - $LastFlightDate.Date).TotalDays - 1
                                $capMult = if ($isCap) { 2 } else { 1 }
                                $daysOff = "$(Format-Count ([int]$EffectiveBreakDays) 'day') without a flight"

                                if ($EffectiveBreakDays -gt 0) {
                                                if ($EffectiveBreakDays -le $BIT_Y) {
                                                                $pts = $EffectiveBreakDays * $BIT_X * $capMult
                                                                $Score += $pts
                                                                $Breakdown['BIT Tracker'] = $pts
                                                                $lastFlew = $LastFlightDate.ToString('ddd M/d', [System.Globalization.CultureInfo]::InvariantCulture)
                                                                $Reasons['BIT Tracker'] = "$daysOff (last flew $lastFlew)$(if ($isCap) { ', CAP x2' })"
                                                }
                                                else {
                                                                $pts = $BIT_X * ($BIT_Y / 2.0)
                                                                $Score += $pts
                                                                $Breakdown['BIT Tracker (capped)'] = $pts
                                                                $Reasons['BIT Tracker (capped)'] = "$daysOff, past the $(Format-Number $BIT_Y)-day BIT limit"
                                                                [void]$NewNotes.Add("BIT! $daysOff, consider an 86")
                                                }
                                }
                }

                ################################################
                # RULE : PRIORITIZE CHECKRIDES
                # If we have a check IP, we should use them for checkrides
                ################################################
                if ((ConvertTo-FaisBool $ip.IsCheck) -and $missionIsCheck) {
                                $pts = 50
                                $Score += $pts
                                $Breakdown['Checkride Priority'] = $pts
                                $Reasons['Checkride Priority'] = "Checkride $missionName with check IP $(Get-ShortIPName $CurrentIP)"
                                [void]$NewNotes.Add('Checkride! Requires Formal')
                }

                ##########################################################
                # RULE: STUDENT PRIORITY
                # This just spots them whatever their priority is
                ##########################################################
                $pts = 0.0
                if ($null -ne $Student.Priority -and [string]$Student.Priority -ne '') { [void][double]::TryParse([string]$Student.Priority, [ref]$pts) }
                $Score += $pts
                $Breakdown['Student Priority'] = $pts
                $Reasons['Student Priority'] = 'Student Priority'

                if ($Detailed) {
                                return [PSCustomObject]@{
                                                Score     = $Score
                                                Breakdown = $Breakdown
                                                Reasons   = $Reasons
                                                Notes     = $NewNotes.ToArray()
                                                Student   = [string]$Student.Name
                                                Mission   = $missionName
                                                ETD       = $Sortie.ETD
                                }
                }
                return $Score
}

# Runs SoftRules on a copy of the line with the event set, so the real line is never
# left half-assigned
function Get-EventScore {
                param ($Student, $Sortie, $Evt, $SoftWeights, [array]$Instructors, $Formation)

                $probe = $Sortie.PSObject.Copy()
                $probe.Mission = $Evt
                return (SoftRules -Student $Student -Config $SoftWeights -Sortie $probe -Instructors $Instructors -Formation $Formation -Detailed)
}

# Higher score wins; ties go to higher Priority, then name (so runs are repeatable)
function Test-CandidateBetter {
                param ($A, $B)

                if ($null -eq $B) { return $true }
                if ($A.Score -ne $B.Score) { return ($A.Score -gt $B.Score) }
                $pa = 0.0; $pb = 0.0
                [void][double]::TryParse([string]$A.Student.Priority, [ref]$pa)
                [void][double]::TryParse([string]$B.Student.Priority, [ref]$pb)
                if ($pa -ne $pb) { return ($pa -gt $pb) }
                $c = [string]::Compare([string]$A.Student.Name, [string]$B.Student.Name, $true)
                if ($c -ne 0) { return ($c -lt 0) }
                return ((Get-SyllabusSortKey $A.Event) -lt (Get-SyllabusSortKey $B.Event))
}


# =================================================================================
#  ____                 _   _               _               _        ____             _   _
# |  _ \ __ _ ___ ___  | | | | __ _ _ __ __| | ___ ___   __| | ___  / ___|  ___  _ __| |_(_) ___
# | |_) / _` / __/ __| | |_| |/ _` | '__/ _` |/ __/ _ \ / _` |/ _ \ \___ \ / _ \| '__| __| |/ _ \
# |  __/ (_| \__ \__ \ |  _  | (_| | | | (_| | (_| (_) | (_| |  __/  ___) | (_) | |  | |_| |  __/
# |_|   \__,_|___/___/ |_| |_|\__,_|_|  \__,_|\___\___/ \__,_|\___| |____/ \___/|_|   \__|_|\___|
#
# Writes a pinned student onto their line. Hard rules are NOT enforced here (the
# caller flags them); this only records the event, callsigns, formation and O&B leg.
# Returns the updated FormIndex.
# =================================================================================
function Process-HardcodedSortie {
                param (
                                [Parameter(Mandatory)] $Sortie,
                                [Parameter(Mandatory)] $Student,
                                $Mission,
                                [array]$Schedule = @(),
                                [array]$Students = @(),
                                [array]$Instructors = @(),
                                $SoftWeights,
                                [array]$Formations = @(),
                                [int]$FormIndex = 0,
                                # Never pick a student wingman for an open line (direct support is still claimed)
                                [switch]$NoWingSearch
                )

                $ip = Resolve-SortieInstructor -Instructors $Instructors -Instructor $Sortie.Instructor
                $Sortie.Instructor = $ip
                $Sortie.Student = $Student
                $Sortie.Mission = $Mission
                [void](Initialize-SortieRow $Sortie)
                $Sortie.FilledBy = 'Pin'

                if ($null -ne $Mission) {
                                [void](Complete-StudentMission -Student $Student -Mission $Mission -InstructorName (Get-NameText $ip) -ETD $Sortie.ETD -SoftWeights $SoftWeights -Sortie $Sortie -Instructors $Instructors)
                                Write-Host " [PINNED] '$($Student.Name)' on '$($Mission.Mission)' (ETD: $($Sortie.ETD))" -ForegroundColor Cyan
                }
                else {
                                Write-Warning " [PINNED] '$($Student.Name)' has no mission on ETD $($Sortie.ETD)."
                }

                if ([string]::IsNullOrWhiteSpace([string]$Sortie.Callsign)) {
                                $Sortie.Callsign = $ip.Callsign
                                $Sortie.Num = $ip.Num
                }

                # Formation pairing only for true leads (not a line pinned as someone's wing)
                $isWing = (Test-IsPairedWing -Sortie $Sortie -Schedule $Schedule) -or ([string]$Sortie.Notes -like '*Wingman to*')
                if ($null -ne $Mission -and ([string]$Mission.Type) -like '*Form*' -and -not $isWing) {
                                $existingWing = Get-PinnedWingRow -Sortie $Sortie -Schedule $Schedule
                                $FormIndex = Pair-FormationWingman -PrimarySortie $Sortie -PrimaryStudent $Student -PrimaryMission $Mission `
                                                -Schedule $Schedule -Students $Students -Instructors $Instructors -SoftWeights $SoftWeights `
                                                -FormIndex $FormIndex -Formations $Formations -ExistingWingSortie $existingWing -NoWingSearch:$NoWingSearch
                }

                # O&B second leg
                if ($null -ne $Mission -and (Test-IsOBSortieType ([string]$Sortie.SortieType))) {
                                Schedule-ReturnLeg -Sortie $Sortie -Student $Student -Schedule $Schedule -Instructors $Instructors -SoftWeights $SoftWeights
                }

                return $FormIndex
}


# =================================================================================
#  FORMATION PAIRING
#  First tries to find another student to fly as wingman. If none is available, the
#  next open live-fly line inside the look-ahead window becomes Direct Support.
#  The wingman flies the formation ride that matches the lead (AA with AA, FF with FF)
#  when they have one, never a formation solo with a solo lead, and is scored with the
#  formation pair points (Level gap either way, AA vs FF).
#  FormCallsigns is consecutive Lead/Wing pairs (e.g. HAZE 11, HAZE 12); each pair
#  attempt consumes two entries and advances FormIndex by 2.
# =================================================================================
function Pair-FormationWingman {
                param (
                                $PrimarySortie,
                                $PrimaryStudent,
                                $PrimaryMission,
                                [array]$Schedule,
                                [array]$Students,
                                [array]$Instructors,
                                $SoftWeights,
                                [int]$FormIndex = 0,
                                [array]$Formations = @(),
                                $ExistingWingSortie,
                                [switch]$NoWingSearch
                )

                try {
                                $LeadEntry = $null
                                $WingEntry = $null
                                $haveCallsigns = ($null -ne $Formations -and $Formations.Count -gt 0)
                                if ($haveCallsigns) {
                                                if ($FormIndex -ge $Formations.Count) { $FormIndex = 0 }
                                                $LeadEntry = $Formations[$FormIndex]
                                                $WingIndex = $FormIndex + 1
                                                if ($WingIndex -ge $Formations.Count) { $WingIndex = 0 }
                                                $WingEntry = $Formations[$WingIndex]
                                                $PrimarySortie.Callsign = $LeadEntry.Callsign
                                                $PrimarySortie.Num = $LeadEntry.Num
                                }
                                $leadName = Get-NameText $PrimaryStudent

                                # The board already paired a pinned wingman to this lead
                                if ($null -ne $ExistingWingSortie) {
                                                if ($haveCallsigns) {
                                                                $ExistingWingSortie.Callsign = $WingEntry.Callsign
                                                                $ExistingWingSortie.Num = $WingEntry.Num
                                                }
                                                Add-SortieNote -Sortie $ExistingWingSortie -Note "Wingman to $leadName"
                                                Add-SortieNote -Sortie $PrimarySortie -Note "Wingman: $(Get-NameText $ExistingWingSortie.Student)"
                                }
                                else {
                                                $FormLookAhead = Get-Weight $SoftWeights 'FormLookAhead' 22
                                                $CurrentETD = Parse-ETD $PrimarySortie.ETD
                                                $TimeWindowEnd = $CurrentETD.AddMinutes($FormLookAhead)
                                                $leadPhase = (Get-MissionCategory (Get-NameText $PrimaryMission)).Category

                                                $openLines = @(foreach ($r in $Schedule) {
                                                                if (Test-SameSortie $r $PrimarySortie) { continue }
                                                                if (-not (Test-IsOpenWingLine $r)) { continue }
                                                                $rs = Parse-ETD $r.ETD
                                                                if ($null -ne $rs -and $rs -ge $CurrentETD -and $rs -le $TimeWindowEnd) { $r }
                                                })

                                                $best = $null
                                                $searchLines = if ($NoWingSearch) { @() } else { $openLines }
                                                foreach ($WingSortie in $searchLines) {
                                                                $WingSortie.Instructor = Resolve-SortieInstructor -Instructors $Instructors -Instructor $WingSortie.Instructor
                                                                foreach ($FormStudent in $Students) {
                                                                                if ([string]::IsNullOrWhiteSpace([string]$FormStudent.Name) -or [string]$FormStudent.Name -eq $leadName) { continue }

                                                                                # Only students with a formation ride they could fly on this line
                                                                                $hasFormRide = $false
                                                                                foreach ($evt in @(Get-ValidOptedEvents -Student $FormStudent -Sortie $WingSortie)) {
                                                                                                if ([string]$evt.Type -like '*Form*') { $hasFormRide = $true; break }
                                                                                }
                                                                                if (-not $hasFormRide) { continue }

                                                                                # Every ride is tested with the lead as the other jet: a formation solo can't
                                                                                # fly with a solo lead (FORM_SOLO_PAIR), so a dual ride is taken instead
                                                                                $hr = Test-HardRules -Student $FormStudent -Sortie $WingSortie -Schedule $Schedule -Students $Students -Instructors $Instructors `
                                                                                                -FormLookAhead $FormLookAhead -IsWingCandidate -FormPartnerRow $PrimarySortie
                                                                                if (-not $hr.Passed) { continue }
                                                                                $er = Select-WingEventResult -Hard $hr -LeadPhase $leadPhase
                                                                                if ($null -eq $er) { continue }

                                                                                $soft = Get-EventScore -Student $FormStudent -Sortie $WingSortie -Evt $er.Event -SoftWeights $SoftWeights -Instructors $Instructors -Formation $er.Formation
                                                                                $cand = [PSCustomObject]@{
                                                                                                Student = $FormStudent
                                                                                                Sortie  = $WingSortie
                                                                                                Event   = $er.Event
                                                                                                Score   = $soft.Score
                                                                                                Hard    = $hr
                                                                                                Soft    = $soft
                                                                                }
                                                                                if (Test-CandidateBetter $cand $best) { $best = $cand }
                                                                }
                                                }

                                                if ($null -ne $best) {
                                                                $w = $best.Sortie
                                                                $w.Student = $best.Student
                                                                $w.Mission = $best.Event
                                                                [void](Initialize-SortieRow $w)
                                                                $w.FilledBy = 'Wing'
                                                                if ($haveCallsigns) {
                                                                                $w.Callsign = $WingEntry.Callsign
                                                                                $w.Num = $WingEntry.Num
                                                                }
                                                                [void](Complete-StudentMission -Student $best.Student -Mission $best.Event -InstructorName (Get-NameText $w.Instructor) -ETD $w.ETD -SoftWeights $SoftWeights -Sortie $w -Instructors $Instructors)
                                                                Add-SortieNote -Sortie $w -Note "Wingman to $leadName"
                                                                foreach ($n in (Get-ChosenEventNotes -Hard $best.Hard -Evt $best.Event -Soft $best.Soft)) { Add-SortieNote -Sortie $w -Note $n }
                                                                Add-SortieNote -Sortie $PrimarySortie -Note "Wingman: $($best.Student.Name)"
                                                }
                                                else {
                                                                # No student wingman: claim the soonest open live-fly line as Direct Support
                                                                $ds = $null; $dsTime = $null
                                                                foreach ($ol in $openLines) { $t = Parse-ETD $ol.ETD; if ($null -eq $ds -or ($null -ne $dsTime -and ($null -eq $t -or $t -lt $dsTime))) { $ds = $ol; $dsTime = $t } }
                                                                if ($null -ne $ds) {
                                                                                $ds.Student = 'Need Form SP'
                                                                                [void](Initialize-SortieRow $ds)
                                                                                $ds.FilledBy = 'DS'
                                                                                if ($haveCallsigns) {
                                                                                                $ds.Callsign = $WingEntry.Callsign
                                                                                                $ds.Num = $WingEntry.Num
                                                                                }
                                                                                Add-SortieNote -Sortie $ds -Note "Direct Support for $leadName"
                                                                                Add-SortieNote -Sortie $PrimarySortie -Note 'Wingman: DS'
                                                                }
                                                                else {
                                                                                Add-SortieNote -Sortie $PrimarySortie -Note 'Wingman: none found'
                                                                }
                                                }
                                }

                                # Always consume the full Lead/Wing pair
                                if ($haveCallsigns) {
                                                $FormIndex += 2
                                                if ($FormIndex -ge $Formations.Count) { $FormIndex = 0 }
                                }
                                return $FormIndex
                } catch {
                                Write-Warning "Error resolving formation pairing: $($_.Exception.Message)"
                                return $FormIndex
                }
}

# Hard-rule notes for the chosen event, then its soft-rule notes
function Get-ChosenEventNotes {
                param ($Hard, $Evt, $Soft)

                $out = New-Object System.Collections.Generic.List[string]
                if ($null -ne $Hard) {
                                foreach ($n in @($Hard.Notes)) { if ($n) { $out.Add($n) } }
                                $er = Find-EventResult -Hard $Hard -Evt $Evt
                                if ($null -ne $er) { foreach ($n in @($er.Notes)) { if ($n) { $out.Add($n) } } }
                }
                if ($null -ne $Soft) { foreach ($n in @($Soft.Notes)) { if ($n) { $out.Add($n) } } }
                return @($out | Select-Object -Unique)
}

function Find-EventResult {
                param ($Hard, $Evt)

                $name = Get-NameText $Evt
                foreach ($er in @($Hard.EventResults)) { if ($er.Mission -ieq $name) { return $er } }
                return $null
}


# =================================================================================
#  O&B RETURN LEG
#  Called after the O&B event has been marked complete on the student.
# =================================================================================
function Schedule-ReturnLeg {
                param (
                                $Sortie,
                                $Student,
                                [array]$Schedule,
                                [array]$Instructors = @(),
                                $SoftWeights
                )

                $OBReturn = Get-LinkedReturnRow -Sortie $Sortie -Schedule $Schedule -StudentName (Get-NameText $Student)
                if ($null -eq $OBReturn) {
                                $day = (Parse-ETD $Sortie.ETD)
                                Write-Warning "Could not find an empty O&B Return row on $(if ($day) { $day.ToString('yyyy-MM-dd') }) for $(Get-NameText $Sortie.Instructor)."
                                Add-SortieNote -Sortie $Sortie -Note 'No O&B Return line found'
                                return
                }

                [void](Initialize-SortieRow $OBReturn)
                $OBReturn.Student = $Student
                $OBReturn.Instructor = $Sortie.Instructor
                $OBReturn.Callsign = $Sortie.Callsign
                $OBReturn.Num = $Sortie.Num
                $OBReturn.FilledBy = 'Return'
                Remove-StudentReservation -Student $Student -LineId @([string]$OBReturn.BoardLineId)

                # Select the mission the SP flies home: next valid event by Syllabus ID
                $ValidEvents = @(Get-ValidOptedEvents -Student $Student -Sortie $OBReturn -NoLookahead)
                if ($ValidEvents.Count -gt 0) {
                                $OBReturn.Mission = $ValidEvents[0]
                                [void](Complete-StudentMission -Student $Student -Mission $ValidEvents[0] -InstructorName (Get-NameText $OBReturn.Instructor) -ETD $OBReturn.ETD -SoftWeights $SoftWeights -Sortie $OBReturn -Instructors $Instructors)
                }
                else {
                                $OBReturn.Mission = $null
                                Add-SortieNote -Sortie $OBReturn -Note 'No valid mission for return leg'
                }
}


# =================================================================================
#  ____   ____ _   _ _____ ____  _   _ _     ___ _   _  ____
# / ___| / ___| | | | ____|  _ \| | | | |   |_ _| \ | |/ ___|
# \___ \| |   | |_| |  _| | | | | | | | |    | ||  \| | |  _
#  ___) | |___|  _  | |___| |_| | |_| | |___ | || |\  | |_| |
# |____/ \____|_| |_|_____|____/ \___/|_____|___|_| \_|\____|
#
# Fills every line that is not hardcoded. Pinned lines are kept (rule violations
# are flagged with OVERRIDE notes). Lines are processed in ETD order; pinned lines
# that come later in the day hold the student's time as reservations, so earlier
# fills respect them.
# Returns {Schedule, Students, Overrides, Stats, Log}.
# =================================================================================
function Invoke-FillSchedule {
                param (
                                [Parameter(Mandatory)] [AllowEmptyCollection()] [array]$Schedule,
                                [Parameter(Mandatory)] [array]$Students,
                                [array]$Instructors = @(),
                                $SoftWeights,
                                [array]$Formations = @(),
                                [scriptblock]$OnProgress,
                                [switch]$Trace,
                                # Export as the board stands: nobody is picked for an open line (it goes out as NEED SP)
                                [switch]$NoAutoFill
                )

                $log = New-Object System.Collections.Generic.List[string]
                $overrides = New-Object System.Collections.Generic.List[object]
                $FormLookAhead = Get-Weight $SoftWeights 'FormLookAhead' 22

                # ---------------- PREP ROWS ----------------
                $prepared = New-Object System.Collections.Generic.List[object]
                $idx = 0
                foreach ($row in $Schedule) {
                                [void](Initialize-SortieRow $row)
                                if ([string]::IsNullOrWhiteSpace([string]$row.BoardLineId)) { $row.BoardLineId = "row$idx" }
                                $row.FilledBy = $null
                                $ip = Resolve-SortieInstructor -Instructors $Instructors -Instructor $row.Instructor
                                $row.Instructor = $ip
                                if ([string]::IsNullOrWhiteSpace([string]$row.Callsign)) {
                                                $row.Callsign = $ip.Callsign
                                                $row.Num = $ip.Num
                                }
                                if (Test-IsSentinelStudent $row.Student) { $row.Student = $null }
                                if ((Get-NameText $row.Mission) -eq '') { $row.Mission = $null }
                                $key = Parse-ETD $row.ETD
                                if ($null -eq $key) { $key = [datetime]::MaxValue }
                                $prepared.Add([PSCustomObject]@{ Row = $row; Key = $key; Index = $idx })
                                $idx++
                }
                $rows = @($prepared | Sort-Object -Property Key, Index | ForEach-Object { $_.Row })

                # ---------------- PINNED LINES BECOME RESERVATIONS ----------------
                $pinStudent = @{}
                foreach ($row in $rows) {
                                $name = Get-NameText $row.Student
                                if ($name -eq '') { continue }
                                $s = Resolve-StudentByName -Students $Students -Name $name
                                if ($null -eq $s) {
                                                $log.Add("Pinned student '$name' on $($row.ETD) not found in MasterData")
                                                continue
                                }
                                $pinStudent[[string]$row.BoardLineId] = $s
                                Add-StudentReservation -Student $s -LineId ([string]$row.BoardLineId) -ETD $row.ETD -SortieType ([string]$row.SortieType) -Mission (Get-NameText $row.Mission) -Instructor (Get-NameText $row.Instructor)
                                if (Test-IsOBSortieType ([string]$row.SortieType)) {
                                                $ret = Get-LinkedReturnRow -Sortie $row -Schedule $rows -StudentName $name
                                                if ($null -ne $ret) {
                                                                Add-StudentReservation -Student $s -LineId ([string]$ret.BoardLineId) -ETD $ret.ETD -SortieType ([string]$ret.SortieType) -Instructor (Get-NameText $row.Instructor)
                                                }
                                }
                }

                # ---------------- MAIN LOOP ----------------
                $FormIndex = 0
                $CurrentDay = $null
                $n = $rows.Count
                $i = 0
                foreach ($Sortie in $rows) {
                                $i++
                                $day = Parse-ETD $Sortie.ETD
                                if ($null -ne $day -and $CurrentDay -ne $day.Date) {
                                                $CurrentDay = $day.Date
                                                $FormIndex = 0
                                }
                                if ([string]$Sortie.FilledBy -ne '') { continue }

                                if ($null -ne $OnProgress) {
                                                try { & $OnProgress $i $n ("{0} {1}" -f (Format-EtdShort $Sortie.ETD), $Sortie.SortieType) } catch { }
                                }
                                Write-Host "Scheduling Sortie $i of $n ($(Format-EtdShort $Sortie.ETD) $($Sortie.SortieType))"

                                # ---------------- HARDCODED (PINNED) ----------------
                                if ((Get-NameText $Sortie.Student) -ne '') {
                                                $FormIndex = Invoke-PinnedLine -Sortie $Sortie -Student $pinStudent[[string]$Sortie.BoardLineId] -Rows $rows -Students $Students `
                                                                -Instructors $Instructors -SoftWeights $SoftWeights -Formations $Formations -FormIndex $FormIndex -FormLookAhead $FormLookAhead -Overrides $overrides -NoWingSearch:$NoAutoFill
                                                continue
                                }

                                # ---------------- NOT FILLING: OPEN LINES GO OUT AS NEED SP ----------------
                                # (a return leg whose O&B is open too)
                                if ($NoAutoFill) {
                                                $Sortie.Student = 'NEED SP'
                                                $Sortie.Mission = $null
                                                $Sortie.FilledBy = 'NeedSP'
                                                continue
                                }

                                # ---------------- RETURN LEG WITH NO O&B ----------------
                                if (Test-IsReturnSortieType ([string]$Sortie.SortieType)) {
                                                $Sortie.Student = 'For Sale'
                                                $Sortie.Mission = $null
                                                $Sortie.FilledBy = 'ForSale'
                                                Add-SortieNote -Sortie $Sortie -Note 'O&B Leg 1 Not Filled'
                                                continue
                                }

                                # ---------------- OPEN LINE ----------------
                                $FormIndex = Invoke-OpenLine -Sortie $Sortie -Rows $rows -Students $Students -Instructors $Instructors -SoftWeights $SoftWeights `
                                                -Formations $Formations -FormIndex $FormIndex -FormLookAhead $FormLookAhead -Trace:$Trace
                }

                $stats = [ordered]@{ Lines = $n; Pinned = 0; Filled = 0; Wing = 0; Return = 0; DS = 0; ForSale = 0; NeedSP = 0; Overrides = $overrides.Count }
                foreach ($r in $rows) {
                                switch ([string]$r.FilledBy) {
                                                'Pin' { $stats.Pinned++ }
                                                'Engine' { $stats.Filled++ }
                                                'Wing' { $stats.Wing++ }
                                                'Return' { $stats.Return++ }
                                                'DS' { $stats.DS++ }
                                                'ForSale' { $stats.ForSale++ }
                                                'NeedSP' { $stats.NeedSP++ }
                                }
                }

                return [PSCustomObject]@{
                                Schedule  = $rows
                                Students  = $Students
                                Overrides = $overrides.ToArray()
                                Stats     = [PSCustomObject]$stats
                                Log       = $log.ToArray()
                }
}

# One pinned line: keep the student, pick the event, record it, flag rule breaks
# Which event a pinned student flies on a line: the explicit mission, otherwise the best-scoring
# event that passes the rules (Form events only for a wing, and preferred for a lead with a paired wing).
# Returns {Mission, Soft, Hard}. Mission is $null when nothing can be flown.
function Select-PinnedMission {
                param ($Student, $Sortie, [array]$Rows, [array]$Students, [array]$Instructors, $SoftWeights, [double]$FormLookAhead = 22)

                $isWing = Test-IsPairedWing -Sortie $Sortie -Schedule $Rows
                $hasWing = $null -ne (Get-PinnedWingRow -Sortie $Sortie -Schedule $Rows)
                $explicitName = Get-NameText $Sortie.Mission
                $missionArg = if ($explicitName -ne '') { $explicitName } else { $null }
                $hr = Test-HardRules -Student $Student -Sortie $Sortie -Schedule $Rows -Students $Students -Instructors $Instructors `
                                -FormLookAhead $FormLookAhead -Mission $missionArg -IsWingCandidate:$isWing -Explain

                $mission = $null
                $soft = $null
                if ($explicitName -ne '') {
                                $mission = Find-SyllabusMission -Student $Student -Mission $explicitName
                }
                else {
                                # (auto) = the best-scoring event that passes the event-level rules
                                $passed = @($hr.EventResults | Where-Object { $_.Passed })
                                $formPassed = @($passed | Where-Object { [string]$_.Event.Type -like '*Form*' })
                                $pool = if (($isWing -or $hasWing) -and $formPassed.Count -gt 0) { $formPassed } elseif ($isWing) { @() } else { $passed }
                                $best = $null
                                foreach ($er in $pool) {
                                                $sr = Get-EventScore -Student $Student -Sortie $Sortie -Evt $er.Event -SoftWeights $SoftWeights -Instructors $Instructors -Formation $er.Formation
                                                $cand = [PSCustomObject]@{ Student = $Student; Event = $er.Event; Score = $sr.Score; Soft = $sr }
                                                if (Test-CandidateBetter $cand $best) { $best = $cand }
                                }
                                if ($null -ne $best) {
                                                $mission = $best.Event
                                                $soft = $best.Soft
                                }
                                else {
                                                $fallback = @($hr.EventResults | ForEach-Object { $_.Event })
                                                if ($isWing) { $formOnly = @($fallback | Where-Object { [string]$_.Type -like '*Form*' }); if ($formOnly.Count -gt 0) { $fallback = $formOnly } }
                                                if ($fallback.Count -gt 0) { $mission = $fallback[0] }
                                }
                }
                if ($null -ne $mission -and $null -eq $soft) {
                                $chosen = Find-EventResult -Hard $hr -Evt $mission
                                $chosenForm = if ($null -ne $chosen) { $chosen.Formation } else { $null }
                                $soft = Get-EventScore -Student $Student -Sortie $Sortie -Evt $mission -SoftWeights $SoftWeights -Instructors $Instructors -Formation $chosenForm
                }
                return [PSCustomObject]@{ Mission = $mission; Soft = $soft; Hard = $hr }
}

function Invoke-PinnedLine {
                param ($Sortie, $Student, [array]$Rows, [array]$Students, [array]$Instructors, $SoftWeights, [array]$Formations, [int]$FormIndex, [double]$FormLookAhead, $Overrides, [switch]$NoWingSearch)

                $name = Get-NameText $Sortie.Student
                if ($null -eq $Student) {
                                $Sortie.FilledBy = 'Pin'
                                $msg = "'$name' isn't on MasterData's Students sheet"
                                Add-SortieNote -Sortie $Sortie -Note "OVERRIDE: $msg"
                                $Overrides.Add([PSCustomObject]@{ LineId = $Sortie.BoardLineId; ETD = $Sortie.ETD; Student = $name; Violations = @($msg) })
                                return $FormIndex
                }

                $release = @([string]$Sortie.BoardLineId)
                if (Test-IsOBSortieType ([string]$Sortie.SortieType)) {
                                $ret = Get-LinkedReturnRow -Sortie $Sortie -Schedule $Rows -StudentName $Student.Name
                                if ($null -ne $ret) { $release += [string]$ret.BoardLineId }
                }
                Remove-StudentReservation -Student $Student -LineId $release

                $explicitName = Get-NameText $Sortie.Mission
                $pick = Select-PinnedMission -Student $Student -Sortie $Sortie -Rows $Rows -Students $Students -Instructors $Instructors -SoftWeights $SoftWeights -FormLookAhead $FormLookAhead
                $hr = $pick.Hard
                $mission = $pick.Mission
                $soft = $pick.Soft

                $FormIndex = Process-HardcodedSortie -Sortie $Sortie -Student $Student -Mission $mission -Schedule $Rows -Students $Students `
                                -Instructors $Instructors -SoftWeights $SoftWeights -Formations $Formations -FormIndex $FormIndex -NoWingSearch:$NoWingSearch
                if ($null -eq $mission -and $explicitName -ne '') {
                                # A typed mission that isn't in the syllabus: kept as typed. The student still flies an O&B's
                                # return leg (the next event they can fly home, or a note that there is none).
                                $Sortie.Mission = $explicitName
                                if (Test-IsOBSortieType ([string]$Sortie.SortieType)) {
                                                Schedule-ReturnLeg -Sortie $Sortie -Student $Student -Schedule $Rows -Instructors $Instructors -SoftWeights $SoftWeights
                                                $release = @([string]$Sortie.BoardLineId)
                                }
                }
                if ($null -eq $mission) {
                                # Nothing was marked complete, so keep holding the student's time on this line (and its return)
                                # or later lines could double- or triple-book them
                                foreach ($rid in $release) {
                                                $held = $null
                                foreach ($hRow in $Rows) { if ([string]$hRow.BoardLineId -eq $rid) { $held = $hRow; break } }
                                                if ($null -ne $held) {
                                                                Add-StudentReservation -Student $Student -LineId $rid -ETD $held.ETD -SortieType ([string]$held.SortieType) -Mission $(if ($rid -eq [string]$Sortie.BoardLineId) { $explicitName } else { '' }) -Instructor (Get-NameText $Sortie.Instructor)
                                                }
                                }
                }

                foreach ($note in (Get-ChosenEventNotes -Hard $hr -Evt $mission -Soft $soft)) { Add-SortieNote -Sortie $Sortie -Note $note }

                $hard = New-Object System.Collections.Generic.List[string]
                foreach ($v in @($hr.Violations)) { if ($v.Severity -eq 'Hard') { $hard.Add($v.Message) } }
                if ($null -ne $mission) {
                                $er = Find-EventResult -Hard $hr -Evt $mission
                                if ($null -ne $er) { foreach ($v in @($er.Violations)) { if ($v.Severity -eq 'Hard') { $hard.Add($v.Message) } } }
                }
                elseif ($explicitName -eq '') {
                                # (A typed mission that isn't in the syllabus is kept as typed; MISSION_NOT_FOUND says why)
                                $hard.Add('Nothing this student can fly here, so the mission was left blank')
                }
                $hardList = @($hard | Select-Object -Unique)
                if ($hardList.Count -gt 0) {
                                Add-SortieNote -Sortie $Sortie -Note ("OVERRIDE: " + ($hardList -join '; '))
                                $Overrides.Add([PSCustomObject]@{ LineId = $Sortie.BoardLineId; ETD = $Sortie.ETD; Student = $Student.Name; Violations = $hardList })
                }
                return $FormIndex
}

# One open line: run every student through the hard rules, score the survivors,
# put the best one on the line
function Invoke-OpenLine {
                param ($Sortie, [array]$Rows, [array]$Students, [array]$Instructors, $SoftWeights, [array]$Formations, [int]$FormIndex, [double]$FormLookAhead, [switch]$Trace)

                $lineContext = @{}
                $best = $null
                $traceList = New-Object System.Collections.Generic.List[object]

                foreach ($Student in $Students) {
                                if ([string]::IsNullOrWhiteSpace([string]$Student.Name)) { continue }
                                $hr = Test-HardRules -Student $Student -Sortie $Sortie -Schedule $Rows -Students $Students -Instructors $Instructors `
                                                -FormLookAhead $FormLookAhead -LineContext $lineContext
                                if (-not $hr.Passed) { continue }

                                foreach ($er in @($hr.EventResults | Where-Object { $_.Passed })) {
                                                $sr = Get-EventScore -Student $Student -Sortie $Sortie -Evt $er.Event -SoftWeights $SoftWeights -Instructors $Instructors -Formation $er.Formation
                                                $cand = [PSCustomObject]@{ Student = $Student; Event = $er.Event; Score = $sr.Score; Soft = $sr; Hard = $hr }
                                                if ($Trace) { $traceList.Add($cand) }
                                                if (Test-CandidateBetter $cand $best) { $best = $cand }
                                }
                }

                if ($Trace) { Trace-SchedulingDecision -Sortie $Sortie -Candidates $traceList.ToArray() -Best $best }

                # ---------------- UNABLE TO FILL ----------------
                # Puts the line up for sale if we don't have any valid students to put in the line
                if ($null -eq $best) {
                                Write-Host "No available Student for $($Sortie.ETD) : $($Sortie.SortieType)"
                                $Sortie.Student = 'For Sale'
                                $Sortie.Mission = $null
                                $Sortie.FilledBy = 'ForSale'
                                Add-SortieNote -Sortie $Sortie -Note 'No Available SP'
                                if ([string]$Sortie.SortieType -notlike '*FT*') {
                                                Add-SortieNote -Sortie $Sortie -Note 'Potentially fill if we have another line'
                                }
                                return $FormIndex
                }

                Write-Host "The Selected Student's Score is $($best.Score)"
                $Sortie.Student = $best.Student
                $Sortie.Mission = $best.Event
                $Sortie.FilledBy = 'Engine'
                [void](Complete-StudentMission -Student $best.Student -Mission $best.Event -InstructorName (Get-NameText $Sortie.Instructor) -ETD $Sortie.ETD -SoftWeights $SoftWeights -Sortie $Sortie -Instructors $Instructors)
                foreach ($note in (Get-ChosenEventNotes -Hard $best.Hard -Evt $best.Event -Soft $best.Soft)) { Add-SortieNote -Sortie $Sortie -Note $note }

                if ([string]$best.Event.Type -like '*Form*') {
                                $FormIndex = Pair-FormationWingman -PrimarySortie $Sortie -PrimaryStudent $best.Student -PrimaryMission $best.Event `
                                                -Schedule $Rows -Students $Students -Instructors $Instructors -SoftWeights $SoftWeights -FormIndex $FormIndex -Formations $Formations
                }
                if (Test-IsOBSortieType ([string]$Sortie.SortieType)) {
                                Schedule-ReturnLeg -Sortie $Sortie -Student $best.Student -Schedule $Rows -Instructors $Instructors -SoftWeights $SoftWeights
                }
                return $FormIndex
}

function Trace-SchedulingDecision {
                param (
                                $Sortie,
                                [array]$Candidates,
                                $Best
                )

                Write-Host "`n=== DIAGNOSTIC: Scheduling Decision for ETD $($Sortie.ETD) ===" -ForegroundColor Yellow
                Write-Host "Eligible candidates: $(@($Candidates).Count)"
                foreach ($c in ($Candidates | Sort-Object -Property Score -Descending)) {
                                Write-Host ("  - {0} | {1} | Score: {2}" -f $c.Student.Name, (Get-NameText $c.Event), $c.Score)
                }
                if ($null -ne $Best) {
                                Write-Host "--> WINNER: $($Best.Student.Name) on $(Get-NameText $Best.Event) with Score $($Best.Score)" -ForegroundColor Green
                }
                Write-Host "===========================================================`n" -ForegroundColor Yellow
}
