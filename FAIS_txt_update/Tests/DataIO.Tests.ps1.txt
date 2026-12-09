# Pester 5 tests for the Excel in/out (Modules\DataDownload.psm1, Modules\DataUpload.psm1):
# IngestData, the student tabs (updated in place, never cleared), the MasterData Students
# writes and the all-or-nothing Export. Workbooks go to TestDrive. Needs ImportExcel.
# Dates (2026): Fri 20 Feb .. Fri 27 Feb history, Tue 03 Mar = the day being scheduled.

BeforeDiscovery {
                $script:HasExcel = $null -ne (Get-Module -ListAvailable -Name ImportExcel)
}

BeforeAll {
                . "$PSScriptRoot/Fixtures/New-FaisTestData.ps1"
                Import-FaisModules
                if (Get-Module -ListAvailable -Name ImportExcel) { Import-Module ImportExcel -ErrorAction Stop }

                $script:W = New-TestSoftWeights

                # Students sheet laid out like MasterData: SPName in B, SimDebt in P
                function New-TStudentRow {
                                param ([string]$Name, [int]$Key = 1, $UnsatSim = $false, $UnsatFlight = $false, [double]$SimDebt = 0, $OnHold = $false)
                                return [PSCustomObject][ordered]@{
                                                SPKey = $Key; SPName = $Name; IsCap = $false; IsInternational = $false; Priority = 0
                                                UnsatSim = $UnsatSim; UnsatFlight = $UnsatFlight; OnHold = $OnHold
                                                Col9 = ''; Col10 = ''; Col11 = ''; Col12 = ''; Col13 = ''; Col14 = 'keep'; Col15 = ''
                                                SimDebt = $SimDebt
                                }
                }

                function New-TMasterData {
                                param (
                                                [string]$Path,
                                                [array]$Students,
                                                [array]$Absences = @(),
                                                [switch]$NoStudentsSheet
                                )
                                if (Test-Path $Path) { Remove-Item $Path -Force }
                                $Students | Export-Excel -Path $Path -WorksheetName $(if ($NoStudentsSheet) { 'NotStudents' } else { 'Students' }) 3>$null
                                @([PSCustomObject]@{ IPName = 'Jones, Bob'; IsCounter = $true; IsExperienced = $true; IsCheck = $true; Callsign = 'TALON'; Num = 31; OSC = ''; OSNum = '' }) |
                                                Export-Excel -Path $Path -WorksheetName 'Instructors' 3>$null
                                @(foreach ($m in (New-TestSyllabus)) { ConvertTo-SyllabusTabRow $m }) | Export-Excel -Path $Path -WorksheetName 'Syllabus' 3>$null
                                @([PSCustomObject]@{ Callsign = 'HAZE'; Num = 11 }, [PSCustomObject]@{ Callsign = 'HAZE'; Num = 12 }) | Export-Excel -Path $Path -WorksheetName 'FormCallsigns' 3>$null
                                @([PSCustomObject]@{
                                                                ContString = 10; String4 = -10; String5 = -100; Zipper = 5; NonCounter = -15; BreakString = -5; ExhaustMult = -1; ExhaustDays = 5
                                                                BITPerDay = 1.5; BITDays = 6; CAPBonus = 8; FormLookAhead = 22; LevelDifference = 2; CounterContinuity = 5; OFTIFTPen = -7
                                                                DollarRideBonus = 20; TransSimRatio = 0.5; FormSimRatio = 0.5; SimStopMult = 1
                                                }) | Export-Excel -Path $Path -WorksheetName 'SoftWeights' 3>$null
                                $abs = if ($Absences.Count -gt 0) { $Absences } else { @([PSCustomObject]@{ Student = 'Nobody, No'; StartTime = '2026-03-03 08:00'; EndTime = '2026-03-03 09:00'; Reason = 'x'; IsActive = $false }) }
                                $abs | Export-Excel -Path $Path -WorksheetName 'StudentAbsences' 3>$null
                }

                function Get-TCell {
                                param ([string]$Path, [string]$Sheet, [int]$Row, [int]$Col)
                                $pkg = Open-ExcelPackage -Path $Path
                                try { return $pkg.Workbook.Worksheets[$Sheet].Cells[$Row, $Col].Value }
                                finally { Close-ExcelPackage -ExcelPackage $pkg -NoSave }
                }

                # Row number of a mission on a student tab (Mission is column B)
                function Get-TTabRow {
                                param ($Worksheet, [string]$Mission)
                                for ($r = 2; $r -le $Worksheet.Dimension.End.Row; $r++) { if ([string]$Worksheet.Cells[$r, 2].Value -eq $Mission) { return $r } }
                                return $null
                }
}

Describe 'Get-UnsatFlagUpdates' {
                It 'lists only the flags that differ from what MasterData holds' {
                                $cleared = New-TestStudent -Name 'A' -UnsatSim
                                $cleared | Add-Member -NotePropertyName 'UnsatSimInMasterData' -NotePropertyValue $true
                                $cleared | Add-Member -NotePropertyName 'UnsatFlightInMasterData' -NotePropertyValue $false
                                $cleared.UnsatSim = $false
                                $hooked = New-TestStudent -Name 'B' -UnsatFlight
                                $hooked | Add-Member -NotePropertyName 'UnsatSimInMasterData' -NotePropertyValue $false
                                $hooked | Add-Member -NotePropertyName 'UnsatFlightInMasterData' -NotePropertyValue $false
                                $same = New-TestStudent -Name 'C' -UnsatSim
                                $same | Add-Member -NotePropertyName 'UnsatSimInMasterData' -NotePropertyValue $true
                                $same | Add-Member -NotePropertyName 'UnsatFlightInMasterData' -NotePropertyValue $false
                                $unknown = New-TestStudent -Name 'D' -UnsatSim

                                $u = Get-UnsatFlagUpdates -Students @($cleared, $hooked, $same, $unknown)
                                @($u.Keys | Sort-Object) | Should -Be @('A', 'B')
                                $u['A'].Count | Should -Be 1
                                $u['A']['UnsatSim'] | Should -BeFalse
                                $u['B'].Count | Should -Be 1
                                $u['B']['UnsatFlight'] | Should -BeTrue
                }

                It 'lists a HOLD change MasterData does not have yet' {
                                $held = New-TestStudent -Name 'E' -OnHold
                                $held | Add-Member -NotePropertyName 'OnHoldInMasterData' -NotePropertyValue $false
                                $same = New-TestStudent -Name 'F' -OnHold
                                $same | Add-Member -NotePropertyName 'OnHoldInMasterData' -NotePropertyValue $true
                                $u = Get-UnsatFlagUpdates -Students @($held, $same)
                                @($u.Keys) | Should -Be @('E')
                                $u['E'].Count | Should -Be 1
                                $u['E']['OnHold'] | Should -BeTrue
                }
}

Describe 'Get-StringCounts' {
                BeforeAll {
                                # One completed ride per letter, in mission order per category (FT5001, FT5002, ...),
                                # with ETDs running backwards so only mission order can give the right answer
                                function New-TStringSyllabus {
                                                param ([hashtable]$Rides, [array]$Extra = @())
                                                $id = 0
                                                $etd = [datetime]'2026-06-01'
                                                $rows = @(foreach ($cat in $Rides.Keys) {
                                                                $num = 5000
                                                                foreach ($ip in $Rides[$cat].ToCharArray()) {
                                                                                $id++; $num++; $etd = $etd.AddDays(-1)
                                                                                [PSCustomObject]@{ SyllabusID = $id; Mission = "$cat$num"; Instructor = "IP $ip [Capt]"; ETD = $etd.ToString('yyyy-MM-dd HH:mm:ss'); Type = 'Single'; IsCheck = $false; IsComplete = $true }
                                                                }
                                                })
                                                return @($rows + $Extra)
                                }
                                function New-TStringIPs {
                                                param ([string]$NonCounters = '')
                                                foreach ($c in 'ABCDS'.ToCharArray()) { [PSCustomObject]@{ Name = "IP $c [Capt]"; IsCounter = -not $NonCounters.Contains([string]$c) } }
                                }
                }

                It 'returns 5+, 4, 3, 2, 1-strings and counters (<Case>)' -ForEach @(
                                @{ Case = 'AABABB'; Rides = @{ FT = 'AABABB' }; NC = ''; Expected = @(0, 0, 2, 0, 0, 2) }
                                @{ Case = 'ABABAB'; Rides = @{ FT = 'ABABAB' }; NC = ''; Expected = @(0, 0, 2, 0, 0, 2) }
                                @{ Case = 'AABAAA'; Rides = @{ FT = 'AABAAA' }; NC = ''; Expected = @(1, 0, 0, 0, 1, 2) }
                                @{ Case = 'AAABCA, single non-counters'; Rides = @{ FT = 'AAABCA' }; NC = 'BC'; Expected = @(0, 1, 0, 0, 0, 1) }
                                @{ Case = 'AAAAAAA counts as a 5-string'; Rides = @{ FT = 'AAAAAAA' }; NC = ''; Expected = @(1, 0, 0, 0, 0, 1) }
                                @{ Case = 'ASSA, non-counter back to back'; Rides = @{ FT = 'ASSA' }; NC = 'S'; Expected = @(0, 0, 0, 1, 2, 2) }
                                @{ Case = 'ASAS, non-counter zippered'; Rides = @{ FT = 'ASAS' }; NC = 'S'; Expected = @(0, 0, 0, 1, 0, 1) }
                                @{ Case = 'SAA, non-counter on the first ride'; Rides = @{ FT = 'SAA' }; NC = 'S'; Expected = @(0, 0, 0, 1, 0, 1) }
                                @{ Case = 'categories counted apart'; Rides = @{ FT = 'AAA'; AA = 'AAA' }; NC = ''; Expected = @(0, 0, 2, 0, 0, 1) }
                                @{ Case = 'nothing flown'; Rides = @{}; NC = ''; Expected = @(0, 0, 0, 0, 0, 0) }
                ) {
                                $counts = @(Get-StringCounts -Syllabus (New-TStringSyllabus -Rides $Rides) -Instructors @(New-TStringIPs -NonCounters $NC))
                                $counts | Should -Be $Expected
                }

                It 'leaves out sims, solos, check rides and rides not flown' {
                                $extra = @(
                                                [PSCustomObject]@{ SyllabusID = 90; Mission = 'FE4001'; Instructor = 'IP B'; ETD = '2026-05-30 08:00:00'; Type = 'OFT'; IsCheck = $false; IsComplete = $true }
                                                [PSCustomObject]@{ SyllabusID = 91; Mission = 'FT5003'; Instructor = 'IP B'; ETD = '2026-05-30 09:00:00'; Type = 'SingleSolo'; IsCheck = $false; IsComplete = $true }
                                                [PSCustomObject]@{ SyllabusID = 92; Mission = 'FT5390'; Instructor = 'IP C'; ETD = '2026-05-30 10:00:00'; Type = 'Single'; IsCheck = $true; IsComplete = $true }
                                                [PSCustomObject]@{ SyllabusID = 93; Mission = 'FT5004'; Instructor = 'IP D'; ETD = ''; Type = 'Single'; IsCheck = $false; IsComplete = $false }
                                )
                                @(Get-StringCounts -Syllabus (New-TStringSyllabus -Rides @{ FT = 'AA' } -Extra $extra) -Instructors @(New-TStringIPs)) | Should -Be @(0, 0, 0, 1, 0, 1)
                }
}

Describe 'Update-StudentHoldStatus' {
                It 'changes only the students whose box changed and returns them for MasterData' {
                                $a = New-TestStudent -Name 'Adams, Al'
                                $b = New-TestStudent -Name 'Brown, Bea' -OnHold
                                $c = New-TestStudent -Name 'Cole, Cy' -OnHold
                                $d = New-TestStudent -Name 'Dunn, Di'
                                $changes = Update-StudentHoldStatus -HoldByName @{ 'Adams, Al' = $true; 'Brown, Bea' = $false; 'Cole, Cy' = $true } -Students @($a, $b, $c, $d) 6>$null
                                @($changes.Keys | Sort-Object) | Should -Be @('Adams, Al', 'Brown, Bea')
                                $changes['Adams, Al']['OnHold'] | Should -BeTrue
                                $changes['Brown, Bea']['OnHold'] | Should -BeFalse
                                @($a, $b, $c, $d | ForEach-Object { $_.OnHold }) | Should -Be @($true, $false, $true, $false)
                }

                It 'returns no changes when no box changed' {
                                $a = New-TestStudent -Name 'Adams, Al' -OnHold
                                (Update-StudentHoldStatus -HoldByName @{ 'Adams, Al' = $true } -Students @($a) 6>$null).Count | Should -Be 0
                                $a.OnHold | Should -BeTrue
                }
}

Describe 'Export-StudentSyllabusTabs' -Skip:(-not $script:HasExcel) {
                It 'gives a student with no tab a full tab that IngestData can read back' {
                                $path = Join-Path $TestDrive 'new.xlsx'
                                $s = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00'
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null
                                $tab = @(Import-Excel -Path $path -WorksheetName 'Adams, Al')
                                $tab.Count | Should -Be 10
                                @($tab[0].PSObject.Properties.Name) | Should -Be @('SyllabusID', 'Mission', 'Prereqs', 'Instructor', 'ETD', 'Type', 'IsCheck', 'IsComplete', 'OptingEvents', 'Level')
                                @($tab | Where-Object { ConvertTo-FaisBool $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FI3101')
                }

                It 'updates an existing tab in place: only changed events'' cells, everything else kept' {
                                $path = Join-Path $TestDrive 'inplace.xlsx'
                                $s = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00', 'FE3102|2026-02-21 08:00'
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null

                                # Hand edits FAIS doesn't own: an extra column, a note row, a changed Prereqs cell, bold text
                                $pkg = Open-ExcelPackage -Path $path
                                $ws = $pkg.Workbook.Worksheets['Adams, Al']
                                $ws.Cells[1, 11].Value = 'Grade'
                                $ws.Cells[2, 11].Value = 'Good'
                                $ws.Cells[12, 1].Value = 'Phase 2 starts here'
                                $ws.Cells[(Get-TTabRow $ws 'FT5001'), 3].Value = 'FI3101, FE3102'
                                $ws.Cells[(Get-TTabRow $ws 'FE3102'), 2].Style.Font.Bold = $true
                                Close-ExcelPackage -ExcelPackage $pkg

                                # This run: FT5001 flown, FE3102 logged incomplete
                                $null = Complete-StudentMission -Student $s -Mission 'FT5001' -InstructorName 'Jones, Bob' -ETD '2026-03-03 07:30' -SoftWeights $script:W
                                $null = Undo-StudentMission -Student $s -Mission 'FE3102' -SoftWeights $script:W
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null

                                $pkg = Open-ExcelPackage -Path $path
                                try {
                                                $ws = $pkg.Workbook.Worksheets['Adams, Al']
                                                $ft = Get-TTabRow $ws 'FT5001'
                                                $fe = Get-TTabRow $ws 'FE3102'
                                                $fi = Get-TTabRow $ws 'FI3101'
                                                $ws.Cells[$ft, 8].Value | Should -BeTrue
                                                $ws.Cells[$ft, 4].Value | Should -Be 'Jones, Bob'
                                                $ws.Cells[$ft, 5].Value | Should -Be '2026-03-03 07:30:00'
                                                $ws.Cells[$fe, 8].Value | Should -BeFalse
                                                $ws.Cells[$fe, 4].Value | Should -BeNullOrEmpty
                                                $ws.Cells[$fe, 5].Value | Should -BeNullOrEmpty
                                                # Untouched event, hand edits and formatting are all still there
                                                $ws.Cells[$fi, 8].Value | Should -BeTrue
                                                $ws.Cells[$fi, 5].Value | Should -Be '2026-02-20 08:00:00'
                                                $ws.Cells[1, 11].Value | Should -Be 'Grade'
                                                $ws.Cells[2, 11].Value | Should -Be 'Good'
                                                $ws.Cells[12, 1].Value | Should -Be 'Phase 2 starts here'
                                                $ws.Cells[$ft, 3].Value | Should -Be 'FI3101, FE3102'
                                                $ws.Cells[$fe, 2].Style.Font.Bold | Should -BeTrue
                                                $ws.Dimension.End.Row | Should -Be 12
                                }
                                finally { Close-ExcelPackage -ExcelPackage $pkg -NoSave }
                }

                It 'writes nothing to a tab when no event changed' {
                                $path = Join-Path $TestDrive 'same.xlsx'
                                $s = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00'
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null
                                $out = Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>&1
                                ($out | Out-String) | Should -Match '\(0 cell\(s\) changed, 0 new tab\(s\)\)'
                }

                It 'adds an event missing from the tab at the bottom' {
                                $path = Join-Path $TestDrive 'missing.xlsx'
                                $s = New-TestStudent -Name 'Adams, Al'
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null
                                $s.Syllabus += [PSCustomObject]@{ SyllabusID = 11; Mission = 'FT5299'; Prereqs = 'FT5190'; Instructor = 'Jones, Bob'; ETD = '2026-03-03 07:30:00'; Type = 'Single'; IsCheck = $false; IsComplete = $true; NumOpting = 0; Level = 5 }
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null
                                $tab = @(Import-Excel -Path $path -WorksheetName 'Adams, Al')
                                $tab.Count | Should -Be 11
                                $tab[10].Mission | Should -Be 'FT5299'
                                ConvertTo-FaisBool $tab[10].IsComplete | Should -BeTrue
                }

                It 'matches a mission listed twice on the tab in order' {
                                $path = Join-Path $TestDrive 'twice.xlsx'
                                $s = New-TestStudent -Name 'Adams, Al'
                                $s.Syllabus += [PSCustomObject]@{ SyllabusID = 11; Mission = 'FT5001'; Prereqs = 'FT5190'; Instructor = ''; ETD = ''; Type = 'Single'; IsCheck = $false; IsComplete = $false; NumOpting = 0; Level = 5 }
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null
                                $second = $s.Syllabus[10]
                                $second.IsComplete = $true
                                $second.Instructor = 'Jones, Bob'
                                $second.ETD = '2026-03-03 07:30:00'
                                Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null
                                $tab = @(Import-Excel -Path $path -WorksheetName 'Adams, Al')
                                $tab.Count | Should -Be 11
                                ConvertTo-FaisBool $tab[2].IsComplete | Should -BeFalse
                                ConvertTo-FaisBool $tab[10].IsComplete | Should -BeTrue
                                $tab[10].Instructor | Should -Be 'Jones, Bob'
                }

                It 'throws, and saves nothing, when a tab has no Mission heading' {
                                $path = Join-Path $TestDrive 'nomission.xlsx'
                                @([PSCustomObject]@{ Event = 'FI3101'; IsComplete = $false }) | Export-Excel -Path $path -WorksheetName 'Adams, Al' 3>$null
                                $before = [System.IO.File]::ReadAllBytes($path)
                                $s = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00'
                                { Export-StudentSyllabusTabs -Students @($s) -FilePath $path 3>$null 6>$null } | Should -Throw '*no Mission heading*'
                                [System.IO.File]::ReadAllBytes($path) | Should -Be $before
                }
}

Describe 'Update-MasterDataStudents' -Skip:(-not $script:HasExcel) {
                BeforeEach {
                                $script:MD = Join-Path $TestDrive 'MasterData.xlsx'
                                New-TMasterData -Path $script:MD -Students @(
                                                (New-TStudentRow -Name 'Adams, Al' -Key 1 -SimDebt 1)
                                                (New-TStudentRow -Name 'Brown, Bea' -Key 2 -UnsatSim $true -SimDebt 2)
                                                (New-TStudentRow -Name 'Cole, Cy' -Key 3 -SimDebt 3)
                                )
                }

                It 'writes SimDebt to column P and unsat flags to their headed columns, nothing else' {
                                Update-MasterDataStudents -MasterDataPath $script:MD -SimDebtByName @{ 'Adams, Al' = 2.5; 'Brown, Bea' = 1 } -FlagsByName @{ 'Brown, Bea' = @{ UnsatSim = $false }; 'Cole, Cy' = @{ UnsatFlight = $true } } 6>$null
                                $rows = @(Import-Excel -Path $script:MD -WorksheetName 'Students')
                                $rows[0].SimDebt | Should -Be 2.5
                                $rows[1].SimDebt | Should -Be 1
                                $rows[2].SimDebt | Should -Be 3
                                ConvertTo-FaisBool $rows[1].UnsatSim | Should -BeFalse
                                ConvertTo-FaisBool $rows[2].UnsatFlight | Should -BeTrue
                                ConvertTo-FaisBool $rows[0].UnsatSim | Should -BeFalse
                                $rows[1].Col14 | Should -Be 'keep'
                                (Get-TCell -Path $script:MD -Sheet 'Students' -Row 1 -Col 16) | Should -Be 'SimDebt'
                }

                It 'writes OnHold to its headed column, on and off, nothing else' {
                                $path = Join-Path $TestDrive 'Hold.xlsx'
                                New-TMasterData -Path $path -Students @((New-TStudentRow -Name 'Adams, Al' -Key 1 -SimDebt 1), (New-TStudentRow -Name 'Brown, Bea' -Key 2 -OnHold $true -SimDebt 2))
                                Update-MasterDataStudents -MasterDataPath $path -FlagsByName @{ 'Adams, Al' = @{ OnHold = $true }; 'Brown, Bea' = @{ OnHold = $false } } 6>$null
                                $rows = @(Import-Excel -Path $path -WorksheetName 'Students')
                                ConvertTo-FaisBool $rows[0].OnHold | Should -BeTrue
                                ConvertTo-FaisBool $rows[1].OnHold | Should -BeFalse
                                ConvertTo-FaisBool $rows[0].UnsatSim | Should -BeFalse
                                $rows[0].SimDebt | Should -Be 1
                                $rows[1].SimDebt | Should -Be 2
                }

                It 'writes DiscontinuityScore under its own heading, added after the last heading when there is none' {
                                Update-MasterDataStudents -MasterDataPath $script:MD -DiscontinuityByName @{ 'Adams, Al' = 4; 'Cole, Cy' = -1 } 6>$null
                                (Get-TCell -Path $script:MD -Sheet 'Students' -Row 1 -Col 17) | Should -Be 'DiscontinuityScore'
                                $rows = @(Import-Excel -Path $script:MD -WorksheetName 'Students')
                                $rows[0].DiscontinuityScore | Should -Be 4
                                $rows[1].DiscontinuityScore | Should -BeNullOrEmpty
                                $rows[2].DiscontinuityScore | Should -Be -1
                                $rows[0].SimDebt | Should -Be 1
                                
                                # Written again: the same column, no second heading
                                Update-MasterDataStudents -MasterDataPath $script:MD -DiscontinuityByName @{ 'Adams, Al' = 5 } 6>$null
                                (Get-TCell -Path $script:MD -Sheet 'Students' -Row 1 -Col 18) | Should -BeNullOrEmpty
                                @(Import-Excel -Path $script:MD -WorksheetName 'Students')[0].DiscontinuityScore | Should -Be 5
                }

                It 'moves DiscontinuityScore by -DiscontinuityDeltaByName, and leaves a blank cell blank' {
                                Update-MasterDataStudents -MasterDataPath $script:MD -DiscontinuityByName @{ 'Adams, Al' = 4 } 6>$null
                                Update-MasterDataStudents -MasterDataPath $script:MD -DiscontinuityDeltaByName @{ 'Adams, Al' = -1.5; 'Brown, Bea' = 3 } 6>$null
                                $rows = @(Import-Excel -Path $script:MD -WorksheetName 'Students')
                                $rows[0].DiscontinuityScore | Should -Be 2.5
                                $rows[1].DiscontinuityScore | Should -BeNullOrEmpty
                }

                It 'warns about names it can''t find and still writes the rest' {
                                $w = Update-MasterDataStudents -MasterDataPath $script:MD -SimDebtByName @{ 'Adams, Al' = 9; 'Nobody, No' = 1 } 6>$null 3>&1
                                ($w | Out-String) | Should -Match 'Nobody, No'
                                @(Import-Excel -Path $script:MD -WorksheetName 'Students')[0].SimDebt | Should -Be 9
                }

                It 'throws, and saves nothing, when an unsat heading is missing' {
                                $path = Join-Path $TestDrive 'NoFlags.xlsx'
                                @([PSCustomObject][ordered]@{ SPKey = 1; SPName = 'Adams, Al'; SimDebt = 1 }) | Export-Excel -Path $path -WorksheetName 'Students' 3>$null
                                $before = [System.IO.File]::ReadAllBytes($path)
                                { Update-MasterDataStudents -MasterDataPath $path -FlagsByName @{ 'Adams, Al' = @{ UnsatSim = $false } } 6>$null } | Should -Throw "*no 'UnsatSim' heading*"
                                [System.IO.File]::ReadAllBytes($path) | Should -Be $before
                }

                It 'throws when MasterData or its Students sheet is missing' {
                                { Update-MasterDataStudents -MasterDataPath (Join-Path $TestDrive 'nope.xlsx') -SimDebtByName @{ 'A' = 1 } } | Should -Throw '*not found*'
                                $path = Join-Path $TestDrive 'NoStudents.xlsx'
                                New-TMasterData -Path $path -Students @(New-TStudentRow -Name 'Adams, Al') -NoStudentsSheet
                                { Update-MasterDataStudents -MasterDataPath $path -SimDebtByName @{ 'Adams, Al' = 1 } } | Should -Throw "*'Students' not found*"
                }
}

Describe 'Update-StringTracker' -Skip:(-not $script:HasExcel) {
                It 'rewrites the sheet: headings, one row per student, old rows cleared' {
                                $path = Join-Path $TestDrive 'Strings.xlsx'
                                New-TMasterData -Path $path -Students @(New-TStudentRow -Name 'Adams, Al')
                                @('Old1', 'Old2', 'Old3') | ForEach-Object { [PSCustomObject][ordered]@{ StudentName = $_; TotalUniqueCounters = 9; '1-Strings' = 9 } } | Export-Excel -Path $path -WorksheetName 'String Tracker' 3>$null
                                $a = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00', 'FT5001|2026-02-21 08:00|Jones, Bob', 'FT5102|2026-02-22 08:00|Jones, Bob'
                                $b = New-TestStudent -Name 'Brown, Bea'
                                Update-StringTracker -MasterDataPath $path -Students @($a, $b) -Instructors @() 6>$null
                                $rows = @(Import-Excel -Path $path -WorksheetName 'String Tracker')
                                @($rows[0].PSObject.Properties.Name) | Should -Be @('StudentName', '5+ Strings', '4-Strings', '3-Strings', '2-Strings', '1-Strings', 'TotalUniqueCounters')
                                $rows.Count | Should -Be 2
                                $rows[0].StudentName | Should -Be 'Adams, Al'
                                @($rows[0].'5+ Strings', $rows[0].'4-Strings', $rows[0].'3-Strings', $rows[0].'2-Strings', $rows[0].'1-Strings', $rows[0].TotalUniqueCounters) | Should -Be @(0, 0, 0, 1, 0, 1)
                                $rows[1].StudentName | Should -Be 'Brown, Bea'
                                $rows[1].TotalUniqueCounters | Should -Be 0
                                # The other sheets are untouched
                                @(Import-Excel -Path $path -WorksheetName 'Students')[0].SPName | Should -Be 'Adams, Al'
                }

                It 'makes the sheet when MasterData has none' {
                                $path = Join-Path $TestDrive 'NoStrings.xlsx'
                                New-TMasterData -Path $path -Students @(New-TStudentRow -Name 'Adams, Al')
                                Update-StringTracker -MasterDataPath $path -Students @(New-TestStudent -Name 'Adams, Al') 6>$null
                                @(Import-Excel -Path $path -WorksheetName 'String Tracker')[0].StudentName | Should -Be 'Adams, Al'
                }
}

Describe 'Export-FaisOutput' -Skip:(-not $script:HasExcel) {
                BeforeAll {
                                function New-TFillResult {
                                                $a = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00', 'FT5001|2026-03-03 07:30|Jones, Bob' -SimDebt 4
                                                $a | Add-Member -NotePropertyName 'UnsatSimInMasterData' -NotePropertyValue $true
                                                $a | Add-Member -NotePropertyName 'UnsatFlightInMasterData' -NotePropertyValue $false
                                                $b = New-TestStudent -Name 'Brown, Bea' -Done 'FI3101|2026-02-20 08:00' -SimDebt 2
                                                return [PSCustomObject]@{
                                                                Schedule = @(
                                                                                (New-TestRow -ETD '2026-03-03 07:30' -Instructor 'Jones, Bob' -Student 'Adams, Al' -Mission 'FT5001' -Notes 'Clears Unsat Sim (OFT)')
                                                                                (New-TestRow -ETD '2026-03-03 09:00' -SortieType 'OFT' -Student 'For Sale')
                                                                )
                                                                Students = @($a, $b)
                                                }
                                }
                }

                It 'writes MasterSchedule, the student tabs, SimDebt and the cleared unsat' {
                                $md = Join-Path $TestDrive 'MD-ok.xlsx'
                                $out = Join-Path $TestDrive 'Out-ok.xlsx'
                                New-TMasterData -Path $md -Students @((New-TStudentRow -Name 'Adams, Al' -Key 1 -UnsatSim $true -SimDebt 3), (New-TStudentRow -Name 'Brown, Bea' -Key 2 -SimDebt 2))
                                Export-FaisOutput -FillResult (New-TFillResult) -OutputPath $out -MasterDataPath $md 3>$null 6>$null | Should -BeTrue

                                $sched = @(Import-Excel -Path $out -WorksheetName 'MasterSchedule')
                                $sched.Count | Should -Be 2
                                $sched[0].Student | Should -Be 'Adams, Al'
                                @(Import-Excel -Path $out -WorksheetName 'Adams, Al' | Where-Object { ConvertTo-FaisBool $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FI3101', 'FT5001')
                                @(Import-Excel -Path $out -WorksheetName 'Brown, Bea').Count | Should -Be 10
                                $students = @(Import-Excel -Path $md -WorksheetName 'Students')
                                $students[0].SimDebt | Should -Be 4
                                ConvertTo-FaisBool $students[0].UnsatSim | Should -BeFalse
                                $students[1].SimDebt | Should -Be 2
                }

                It 'writes nothing to either file when one of the writes fails' {
                                $md = Join-Path $TestDrive 'MD-bad.xlsx'
                                $out = Join-Path $TestDrive 'Out-bad.xlsx'
                                New-TMasterData -Path $md -Students @(New-TStudentRow -Name 'Adams, Al') -NoStudentsSheet
                                @([PSCustomObject]@{ ETD = 'yesterday'; Student = 'old' }) | Export-Excel -Path $out -WorksheetName 'MasterSchedule' 3>$null
                                $outBefore = [System.IO.File]::ReadAllBytes($out)
                                $mdBefore = [System.IO.File]::ReadAllBytes($md)

                                $warn = Export-FaisOutput -FillResult (New-TFillResult) -OutputPath $out -MasterDataPath $md 6>$null 3>&1
                                @($warn | Where-Object { $_ -is [bool] }) | Should -Be @($false)
                                ($warn | Out-String) | Should -Match 'left as they were'
                                [System.IO.File]::ReadAllBytes($out) | Should -Be $outBefore
                                [System.IO.File]::ReadAllBytes($md) | Should -Be $mdBefore
                }

                It 'removes an OutputSchedule it created when the export fails' {
                                $md = Join-Path $TestDrive 'MD-bad2.xlsx'
                                $out = Join-Path $TestDrive 'Out-new.xlsx'
                                New-TMasterData -Path $md -Students @(New-TStudentRow -Name 'Adams, Al') -NoStudentsSheet
                                Export-FaisOutput -FillResult (New-TFillResult) -OutputPath $out -MasterDataPath $md 3>$null 6>$null | Should -BeFalse
                                Test-Path $out | Should -BeFalse
                }

                It 'writes nothing when MasterData is missing' {
                                $out = Join-Path $TestDrive 'Out-nomd.xlsx'
                                Export-FaisOutput -FillResult (New-TFillResult) -OutputPath $out -MasterDataPath (Join-Path $TestDrive 'none.xlsx') 3>$null 6>$null | Should -BeFalse
                                Test-Path $out | Should -BeFalse
                }
}

Describe 'Pre-run saves (incomplete and hooked events)' -Skip:(-not $script:HasExcel) {
                BeforeAll {
                                $script:PMD = Join-Path $TestDrive 'Pre-MD.xlsx'
                                $script:POut = Join-Path $TestDrive 'Pre-Out.xlsx'
                                New-TMasterData -Path $script:PMD -Students @((New-TStudentRow -Name 'Adams, Al' -Key 1 -SimDebt 3), (New-TStudentRow -Name 'Brown, Bea' -Key 2 -SimDebt 1))
                                $a = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00', 'FE3102|2026-03-02 07:30', 'FT5001|2026-03-02 12:00|Jones, Bob'
                                Export-StudentSyllabusTabs -Students @($a) -FilePath $script:POut 3>$null 6>$null
                                $prevRows = @(
                                                (New-TestRow -ETD '2026-03-02 07:30' -SortieType 'OFT' -Student 'Adams, Al' -Mission 'FE3102')
                                                (New-TestRow -ETD '2026-03-02 12:00' -Instructor 'Jones, Bob' -Student 'Adams, Al' -Mission 'FT5001')
                                )
                                Export-FormattedMasterSchedule -ScheduleData (ConvertTo-ExportRows -Schedule $prevRows) -FilePath $script:POut 3>$null 6>$null

                                $script:PIng = IngestData -excelInputPath $script:PMD -excelOutputPath $script:POut 3>$null 6>$null
                                $script:Prev = @(DownloadPrevSchedule -Students $script:PIng.Students -Instructors $script:PIng.Instructors -excelOutputPath $script:POut 3>$null)
                                function Get-PRow { param ([string]$Mission) return ($script:Prev | Where-Object { (Get-NameText $_.Mission) -eq $Mission } | Select-Object -First 1) }
                }

                It 'an incomplete event backs out its sim debt and saves MasterData and that event''s tab cells' {
                                $changed = @(Process-IncompleteEvents -SelectedItems @([PSCustomObject]@{ Sortie = (Get-PRow 'FT5001') }) -Students $script:PIng.Students -SoftWeights $script:PIng.SoftWeights 3>$null 6>$null)
                                @($changed | ForEach-Object { $_.Name }) | Should -Be @('Adams, Al')
                                $changed[0].SimDebt | Should -Be 2
                                Save-PreRunChanges -MasterDataPath $script:PMD -OutputPath $script:POut -SimDebtByName @{ 'Adams, Al' = 2 } -TabStudents $changed 3>$null 6>$null | Should -BeTrue

                                @(Import-Excel -Path $script:PMD -WorksheetName 'Students')[0].SimDebt | Should -Be 2
                                @(Import-Excel -Path $script:PMD -WorksheetName 'Students')[1].SimDebt | Should -Be 1
                                $tab = @(Import-Excel -Path $script:POut -WorksheetName 'Adams, Al')
                                @($tab | Where-Object { ConvertTo-FaisBool $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FI3101', 'FE3102')
                                $ft = $tab | Where-Object { $_.Mission -eq 'FT5001' }
                                $ft.Instructor | Should -BeNullOrEmpty
                                $ft.ETD | Should -BeNullOrEmpty
                                # The MasterSchedule tab is left alone until Export
                                @(Import-Excel -Path $script:POut -WorksheetName 'MasterSchedule').Count | Should -Be 2
                }

                It 'logging the same incomplete event again changes nothing' {
                                $row = New-TestRow -ETD '2026-03-02 12:00' -Instructor 'Jones, Bob' -Student 'Adams, Al' -Mission 'FT5001'
                                $changed = @(Process-IncompleteEvents -SelectedItems @([PSCustomObject]@{ Sortie = $row }) -Students $script:PIng.Students -SoftWeights $script:PIng.SoftWeights 3>$null 6>$null)
                                $changed.Count | Should -Be 0
                                ($script:PIng.Students | Where-Object { $_.Name -eq 'Adams, Al' }).SimDebt | Should -Be 2
                }

                It 'a hooked sim sets UnsatSim TRUE in MasterData with the sim type on the student' {
                                $hooked = @(Process-HookedEvents -SelectedItems @([PSCustomObject]@{ Sortie = (Get-PRow 'FE3102') }) -Students $script:PIng.Students 6>$null)
                                @($hooked | ForEach-Object { $_.Name }) | Should -Be @('Adams, Al')
                                $hooked[0].UnsatSim | Should -BeTrue
                                $hooked[0].UnsatSimType | Should -Be 'OFT'
                                $flags = Get-UnsatFlagUpdates -Students $hooked
                                $flags['Adams, Al']['UnsatSim'] | Should -BeTrue
                                Save-PreRunChanges -MasterDataPath $script:PMD -OutputPath $script:POut -FlagsByName $flags 3>$null 6>$null | Should -BeTrue
                                $rows = @(Import-Excel -Path $script:PMD -WorksheetName 'Students')
                                ConvertTo-FaisBool $rows[0].UnsatSim | Should -BeTrue
                                ConvertTo-FaisBool $rows[0].UnsatFlight | Should -BeFalse
                                ConvertTo-FaisBool $rows[1].UnsatSim | Should -BeFalse
                }

                It 'a HOLD change sets OnHold in MasterData right away, on and then off' {
                                $students = $script:PIng.Students
                                ($students | Where-Object { $_.Name -eq 'Adams, Al' }).OnHoldInMasterData | Should -BeFalse
                                $changes = Update-StudentHoldStatus -HoldByName @{ 'Adams, Al' = $true; 'Brown, Bea' = $false } -Students $students 6>$null
                                @($changes.Keys) | Should -Be @('Adams, Al')
                                # Not saved yet: Export would write it
                                (Get-UnsatFlagUpdates -Students $students)['Adams, Al']['OnHold'] | Should -BeTrue
                                Save-PreRunChanges -MasterDataPath $script:PMD -OutputPath $script:POut -FlagsByName $changes 3>$null 6>$null | Should -BeTrue
                                $rows = @(Import-Excel -Path $script:PMD -WorksheetName 'Students')
                                ConvertTo-FaisBool $rows[0].OnHold | Should -BeTrue
                                ConvertTo-FaisBool $rows[1].OnHold | Should -BeFalse

                                $changes = Update-StudentHoldStatus -HoldByName @{ 'Adams, Al' = $false } -Students $students 6>$null
                                Save-PreRunChanges -MasterDataPath $script:PMD -OutputPath $script:POut -FlagsByName $changes 3>$null 6>$null | Should -BeTrue
                                ConvertTo-FaisBool @(Import-Excel -Path $script:PMD -WorksheetName 'Students')[0].OnHold | Should -BeFalse
                                (IngestData -excelInputPath $script:PMD -excelOutputPath $script:POut 3>$null 6>$null).Students[0].OnHold | Should -BeFalse
                }

                It 'keeps the change in memory, and saves nothing, when MasterData is missing' {
                                Save-PreRunChanges -MasterDataPath (Join-Path $TestDrive 'gone.xlsx') -OutputPath $script:POut -SimDebtByName @{ 'Adams, Al' = 1 } 3>$null 6>$null | Should -BeFalse
                }
}

Describe 'IngestData' -Skip:(-not $script:HasExcel) {
                BeforeAll {
                                $script:IMD = Join-Path $TestDrive 'Ingest-MD.xlsx'
                                $script:IOut = Join-Path $TestDrive 'Ingest-Out.xlsx'
                                $rows = @(
                                                (New-TStudentRow -Name 'Adams, Al' -Key 1 -UnsatSim 'TRUE' -SimDebt 1.5)
                                                (New-TStudentRow -Name 'Lee, Ann' -Key 2 -UnsatFlight $true)
                                                (New-TStudentRow -Name 'Leech, Tom' -Key 3)
                                )
                                $rows += @(for ($i = 4; $i -le 205; $i++) { New-TStudentRow -Name ('Student{0:000}, Sam' -f $i) -Key $i })
                                $abs = @(
                                                [PSCustomObject]@{ Student = 'adams, al'; StartTime = '2026-03-03 08:00'; EndTime = '2026-03-03 10:00'; Reason = 'Dentist'; IsActive = $true }
                                                [PSCustomObject]@{ Student = 'Lee'; StartTime = '2026-03-03 12:00'; EndTime = '2026-03-03 14:00'; Reason = 'Typo'; IsActive = $true }
                                )
                                New-TMasterData -Path $script:IMD -Students $rows -Absences $abs

                                # Adams has a tab: the last sim flown is the OFT FE3102
                                $a = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00', 'FE3102|2026-02-21 08:00', 'FT5001|2026-02-23 08:00|Jones, Bob'
                                Export-StudentSyllabusTabs -Students @($a) -FilePath $script:IOut 3>$null 6>$null

                                $script:Ing = IngestData -excelInputPath $script:IMD -excelOutputPath $script:IOut 3>$null 6>$null
                                function Get-IStudent { param ([string]$Name) return ($script:Ing.Students | Where-Object { $_.Name -eq $Name } | Select-Object -First 1) }
                }

                It 'loads the first 200 students, and says on screen which were left out' {
                                Get-FaisMaxStudents | Should -Be 200
                                @($script:Ing.Students).Count | Should -Be 200
                                $script:Ing.Students[199].Name | Should -Be 'Student200, Sam'
                                $script:Ing.RosterWarning | Should -BeLike "*has 205 students*first 200*Student201, Sam*Student205, Sam*"
                }

                It 'has no roster warning when every student is read' {
                                $md = Join-Path $TestDrive 'Ingest-Few.xlsx'
                                New-TMasterData -Path $md -Students @((New-TStudentRow -Name 'Adams, Al' -Key 1))
                                (IngestData -excelInputPath $md -excelOutputPath $script:IOut 3>$null 6>$null).RosterWarning | Should -BeNullOrEmpty
                                (IngestData -excelInputPath $script:IMD -excelOutputPath $script:IOut -MaxStudents 300 3>$null 6>$null).RosterWarning | Should -BeNullOrEmpty
                }

                It 'reads a student''s tab when there is one, else the blank Syllabus' {
                                @((Get-IStudent 'Adams, Al').Syllabus | Where-Object { $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FI3101', 'FE3102', 'FT5001')
                                @((Get-IStudent 'Lee, Ann').Syllabus | Where-Object { $_.IsComplete }).Count | Should -Be 0
                                @((Get-IStudent 'Lee, Ann').Syllabus).Count | Should -Be 10
                }

                It 'attaches absences by exact name only (case aside)' {
                                @((Get-IStudent 'Adams, Al').Absences).Count | Should -Be 1
                                (Get-IStudent 'Adams, Al').Absences[0].Reason | Should -Be 'Dentist'
                                @((Get-IStudent 'Lee, Ann').Absences).Count | Should -Be 0
                                @((Get-IStudent 'Leech, Tom').Absences).Count | Should -Be 0
                }

                It 'records the unsat flags as read, and the hooked sim as the latest one flown' {
                                $adams = Get-IStudent 'Adams, Al'
                                $adams.UnsatSim | Should -BeTrue
                                $adams.UnsatSimType | Should -Be 'OFT'
                                $adams.UnsatSimInMasterData | Should -BeTrue
                                $adams.UnsatFlightInMasterData | Should -BeFalse
                                $lee = Get-IStudent 'Lee, Ann'
                                $lee.UnsatFlight | Should -BeTrue
                                $lee.UnsatSimType | Should -Be ''
                                $lee.UnsatFlightInMasterData | Should -BeTrue
                                $adams.SimDebt | Should -Be 1.5
                }

                It 'counts DiscontinuityScore from the syllabus when MasterData has no DiscontinuityScore column' {
                                (Get-IStudent 'Adams, Al').DiscontinuityScore | Should -Be 2     # FT5001 with Jones: a 1-string and a counter
                                (Get-IStudent 'Lee, Ann').DiscontinuityScore | Should -Be 0
                }

                It 'reads DiscontinuityScore from MasterData, counting only the blank cells' {
                                $md = Join-Path $TestDrive 'Ingest-Disc.xlsx'
                                $a = New-TStudentRow -Name 'Adams, Al' -Key 1
                                $a | Add-Member -NotePropertyName DiscontinuityScore -NotePropertyValue $null
                                $l = New-TStudentRow -Name 'Lee, Ann' -Key 2
                                $l | Add-Member -NotePropertyName DiscontinuityScore -NotePropertyValue 9
                                New-TMasterData -Path $md -Students @($a, $l)
                                $ing = IngestData -excelInputPath $md -excelOutputPath $script:IOut 3>$null 6>$null
                                ($ing.Students | Where-Object { $_.Name -eq 'Adams, Al' }).DiscontinuityScore | Should -Be 2
                                ($ing.Students | Where-Object { $_.Name -eq 'Lee, Ann' }).DiscontinuityScore | Should -Be 9
                }
}

Describe 'Get-PendingStudentAbsences' {
                It 'lists only the absences added this run that MasterData does not have yet, each once' {
                                $read = [PSCustomObject]@{ Student = 'A'; StartTime = [datetime]'2026-03-03 08:00'; EndTime = [datetime]'2026-03-03 09:00'; Reason = '' }
                                $saved = [PSCustomObject]@{ Student = 'A'; StartTime = [datetime]'2026-03-03 10:00'; EndTime = [datetime]'2026-03-03 11:00'; Reason = ''; InMasterData = $true }
                                $new = [PSCustomObject]@{ Student = 'A'; StartTime = [datetime]'2026-03-03 12:00'; EndTime = [datetime]'2026-03-03 13:00'; Reason = ''; InMasterData = $false }
                                $a = New-TestStudent -Name 'A' -Absences @($read, $saved, $new)
                                $pending = @(Get-PendingStudentAbsences -Students @($a, (Copy-StudentForEval $a), $null, (New-TestStudent -Name 'B')))
                                $pending.Count | Should -Be 1
                                [object]::ReferenceEquals($pending[0], $new) | Should -BeTrue
                }
}

Describe 'Add Student Absence: lines on the StudentAbsences sheet' -Skip:(-not $script:HasExcel) {
                BeforeAll {
                                function New-TAbsence {
                                                param ([string]$Student, [string]$From, [string]$To, [string]$Reason = '')
                                                return [PSCustomObject]@{ Student = $Student; StartTime = [datetime]$From; EndTime = [datetime]$To; Reason = $Reason; InMasterData = $false }
                                }
                                $script:AbsStudents = @((New-TStudentRow -Name 'Adams, Al' -Key 1), (New-TStudentRow -Name 'Brown, Bea' -Key 2))
                                $script:OldAbsence = [PSCustomObject]@{ Student = 'Adams, Al'; StartTime = '2026-03-02 08:00'; EndTime = '2026-03-02 09:00'; Reason = 'Old'; IsActive = $true }
                }

                It 'adds a line under the last one with IsActive TRUE, and IngestData gives it to the student' {
                                $md = Join-Path $TestDrive 'Abs-MD.xlsx'
                                New-TMasterData -Path $md -Students $script:AbsStudents -Absences @($script:OldAbsence)
                                Add-MasterDataAbsences -MasterDataPath $md -Absences @((New-TAbsence 'Brown, Bea' '2026-03-03 13:00' '2026-03-03 15:30' ' Dentist '), (New-TAbsence 'Adams, Al' '2026-03-03 22:00' '2026-03-04 06:00')) 6>$null
                                $rows = @(Import-Excel -Path $md -WorksheetName 'StudentAbsences')
                                $rows.Count | Should -Be 3
                                $rows[0].Reason | Should -Be 'Old'
                                $rows[1].Student | Should -Be 'Brown, Bea'
                                $rows[1].Reason | Should -Be 'Dentist'
                                ConvertTo-FaisBool $rows[1].IsActive | Should -BeTrue
                                (Parse-ETD $rows[2].EndTime) | Should -Be ([datetime]'2026-03-04 06:00')
                                [string]::IsNullOrWhiteSpace([string]$rows[2].Reason) | Should -BeTrue

                                $ing = IngestData -excelInputPath $md -excelOutputPath (Join-Path $TestDrive 'Abs-Out.xlsx') 3>$null 6>$null
                                $brown = $ing.Students | Where-Object { $_.Name -eq 'Brown, Bea' }
                                @($brown.Absences).Count | Should -Be 1
                                $brown.Absences[0].StartTime | Should -Be ([datetime]'2026-03-03 13:00')
                                $brown.Absences[0].EndTime | Should -Be ([datetime]'2026-03-03 15:30')
                                $brown.Absences[0].Reason | Should -Be 'Dentist'
                                @(($ing.Students | Where-Object { $_.Name -eq 'Adams, Al' }).Absences).Count | Should -Be 2
                }

                It 'fills in blank lines formatted ahead of time, keeping their date format' {
                                $md = Join-Path $TestDrive 'Abs-Formatted.xlsx'
                                New-TMasterData -Path $md -Students $script:AbsStudents -Absences @($script:OldAbsence)
                                $pkg = Open-ExcelPackage -Path $md
                                $ws = $pkg.Workbook.Worksheets['StudentAbsences']
                                foreach ($r in 3..6) { foreach ($c in 2..3) { $ws.Cells[$r, $c].Style.Numberformat.Format = 'd mmm yy hh:mm' } }
                                Close-ExcelPackage -ExcelPackage $pkg
                                Add-MasterDataAbsences -MasterDataPath $md -Absences @(New-TAbsence 'Brown, Bea' '2026-03-03 13:00' '2026-03-03 15:30') 6>$null
                                $pkg = Open-ExcelPackage -Path $md
                                try {
                                                $ws = $pkg.Workbook.Worksheets['StudentAbsences']
                                                $ws.Cells[3, 1].Value | Should -Be 'Brown, Bea'
                                                $ws.Cells[3, 2].Style.Numberformat.Format | Should -Be 'd mmm yy hh:mm'
                                                $ws.Cells[4, 1].Value | Should -BeNullOrEmpty
                                }
                                finally { Close-ExcelPackage -ExcelPackage $pkg -NoSave }
                }

                It 'adds the sheet, with its headings, when MasterData has none' {
                                $md = Join-Path $TestDrive 'Abs-NoSheet.xlsx'
                                New-TMasterData -Path $md -Students $script:AbsStudents
                                $pkg = Open-ExcelPackage -Path $md
                                $pkg.Workbook.Worksheets.Delete('StudentAbsences')
                                Close-ExcelPackage -ExcelPackage $pkg
                                Add-MasterDataAbsences -MasterDataPath $md -Absences @(New-TAbsence 'Adams, Al' '2026-03-03 08:00' '2026-03-03 09:00' 'Leave') 6>$null
                                $rows = @(Import-Excel -Path $md -WorksheetName 'StudentAbsences')
                                @($rows[0].PSObject.Properties.Name) | Should -Be @('Student', 'StartTime', 'EndTime', 'Reason', 'IsActive')
                                $rows.Count | Should -Be 1
                                $rows[0].Student | Should -Be 'Adams, Al'
                }

                It 'throws, and saves nothing, when a heading IngestData reads is missing' {
                                $path = Join-Path $TestDrive 'Abs-NoActive.xlsx'
                                @([PSCustomObject][ordered]@{ Student = 'Adams, Al'; StartTime = '2026-03-02 08:00'; EndTime = '2026-03-02 09:00' }) | Export-Excel -Path $path -WorksheetName 'StudentAbsences' 3>$null
                                $before = [System.IO.File]::ReadAllBytes($path)
                                { Add-MasterDataAbsences -MasterDataPath $path -Absences @(New-TAbsence 'Brown, Bea' '2026-03-03 13:00' '2026-03-03 14:00') 6>$null } | Should -Throw "*no 'IsActive' heading*"
                                [System.IO.File]::ReadAllBytes($path) | Should -Be $before
                }

                It 'Save-StudentAbsences saves what MasterData does not have yet and marks it saved; a missing file keeps it for Export' {
                                $md = Join-Path $TestDrive 'Abs-Save.xlsx'
                                New-TMasterData -Path $md -Students $script:AbsStudents -Absences @($script:OldAbsence)
                                $a = New-TestStudent -Name 'Adams, Al'
                                $b = New-TestStudent -Name 'Brown, Bea'
                                $made = New-StudentAbsences -Students @('Adams, Al', 'Brown, Bea') -Day '2026-03-03' -From '1300' -To '0230 PM' -Reason 'Brief'
                                [void](Add-StudentAbsences -Absences $made.Absences -Students @($a, $b))

                                $r = Save-StudentAbsences -MasterDataPath $md -Students @($a, $b) 6>$null
                                $r.Saved | Should -BeTrue
                                $r.Count | Should -Be 2
                                @(Get-PendingStudentAbsences -Students @($a, $b)).Count | Should -Be 0
                                @(Import-Excel -Path $md -WorksheetName 'StudentAbsences' | ForEach-Object { $_.Student }) | Should -Be @('Adams, Al', 'Adams, Al', 'Brown, Bea')
                                (Save-StudentAbsences -MasterDataPath $md -Students @($a, $b) 6>$null).Count | Should -Be 0 -Because 'nothing is left to save'

                                $later = New-StudentAbsences -Students @('Brown, Bea') -Day '2026-03-04' -From '0800' -To '0900'
                                [void](Add-StudentAbsences -Absences $later.Absences -Students @($b))
                                $gone = Save-StudentAbsences -MasterDataPath (Join-Path $TestDrive 'nope.xlsx') -Students @($a, $b) 6>$null
                                $gone.Saved | Should -BeFalse
                                $gone.Message | Should -Be 'MasterData.xlsx was not found'
                                @(Get-PendingStudentAbsences -Students @($a, $b)).Count | Should -Be 1
                }

                It 'Export writes an absence that could not be saved before, with everything else' {
                                $md = Join-Path $TestDrive 'Abs-Export-MD.xlsx'
                                $out = Join-Path $TestDrive 'Abs-Export-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AbsStudents -Absences @($script:OldAbsence)
                                $a = New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00'
                                $made = New-StudentAbsences -Students @('Adams, Al') -Day '2026-03-03' -From '1500' -To '1600' -Reason 'Medical'
                                [void](Add-StudentAbsences -Absences $made.Absences -Students @($a))
                                $fill = [PSCustomObject]@{ Schedule = @(New-TestRow -ETD '2026-03-03 07:30' -Instructor 'Jones, Bob' -Student 'Adams, Al' -Mission 'FT5001'); Students = @(Copy-StudentForEval $a) }
                                Export-FaisOutput -FillResult $fill -OutputPath $out -MasterDataPath $md 3>$null 6>$null | Should -BeTrue
                                $rows = @(Import-Excel -Path $md -WorksheetName 'StudentAbsences')
                                $rows.Count | Should -Be 2
                                $rows[1].Reason | Should -Be 'Medical'
                                $a.Absences[0].InMasterData | Should -BeTrue
                }
}

Describe 'Add Students: the Students sheet, the tabs and the String Tracker' -Skip:(-not $script:HasExcel) {
                BeforeAll {
                                function New-TEntry {
                                                param ([string]$Name, [bool]$Cap = $false, [bool]$Intl = $false)
                                                return [PSCustomObject]@{ Name = $Name; IsCap = $Cap; IsInternational = $Intl }
                                }
                                # OutputSchedule with Adams's tab and a String Tracker: StudentName heading in B2, a gap in B4
                                function New-TOutput {
                                                param ([string]$Path, [array]$Students = @())
                                                if (Test-Path $Path) { Remove-Item $Path -Force }
                                                $tabs = @(New-TestStudent -Name 'Adams, Al' -Done 'FI3101|2026-02-20 08:00') + @($Students)
                                                Export-StudentSyllabusTabs -Students $tabs -FilePath $Path 3>$null 6>$null
                                                $pkg = Open-ExcelPackage -Path $Path
                                                $ws = $pkg.Workbook.Worksheets.Add('String Tracker')
                                                $ws.Cells[1, 1].Value = 'Strings'
                                                $ws.Cells[2, 2].Value = 'Student Name'
                                                $ws.Cells[3, 2].Value = 'Adams, Al'
                                                $ws.Cells[5, 2].Value = 'Brown, Bea'
                                                Close-ExcelPackage -ExcelPackage $pkg
                                }
                                # A Big Board entry (Read-BigBoardStudents' Facts): the event flown, with its date and IP
                                function New-TBoardFact {
                                                param ([string]$Mission, [string]$At, [string]$IP = '')
                                                return [PSCustomObject]@{ Student = 'Fay Fox'; Mission = $Mission; Complete = $true; Explicit = $true; Status = ''; Instructor = $IP; ETD = [datetime]$At }
                                }
                                $script:AddRows = @((New-TStudentRow -Name 'Adams, Al' -Key 1), (New-TStudentRow -Name 'Brown, Bea' -Key 7))
                                $script:AddMD = Join-Path $TestDrive 'Add-MD.xlsx'
                                $script:AddOut = Join-Path $TestDrive 'Add-Out.xlsx'
                                New-TMasterData -Path $script:AddMD -Students $script:AddRows
                                New-TOutput -Path $script:AddOut
                                $script:Blank = @(Get-BlankSyllabusRows -MasterDataPath $script:AddMD)
                                $script:Added = Add-MasterDataStudents -MasterDataPath $script:AddMD -OutputPath $script:AddOut -SyllabusRows $script:Blank 6>$null `
                                                -Entries @((New-TEntry 'Cruz, Cy' $true), (New-TEntry 'Diaz, Di' $false $true), (New-TEntry 'brown, bea'))
                }

                It 'Get-BlankSyllabusRows makes a new student''s tab from the Syllabus sheet: every event, none complete' {
                                $script:Blank.Count | Should -Be 10
                                $script:Blank[0].Mission | Should -Be 'FI3101'
                                @($script:Blank[0].PSObject.Properties.Name) | Should -Be @('SyllabusID', 'Mission', 'Prereqs', 'Instructor', 'ETD', 'Type', 'IsCheck', 'IsComplete', 'OptingEvents', 'Level')
                                @($script:Blank | Where-Object { $_.IsComplete -or $_.Instructor -or $_.ETD }).Count | Should -Be 0
                                $script:Blank[9].IsCheck | Should -BeTrue
                }

                It 'puts the new students under the last one with the next SPKey, CAP / International as picked, Priority 1' {
                                @($script:Added.Added | ForEach-Object { $_.Name }) | Should -Be @('Cruz, Cy', 'Diaz, Di')
                                @($script:Added.Added | ForEach-Object { $_.ID }) | Should -Be @('08', '09')
                                @($script:Added.Skipped) | Should -Be @('brown, bea') -Because 'a name already there (capital letters aside) is left as it is'
                                $script:Added.SheetCount | Should -Be 4
                                $rows = @(Import-Excel -Path $script:AddMD -WorksheetName 'Students')
                                $rows.Count | Should -Be 4
                                @($rows | ForEach-Object { $_.SPName }) | Should -Be @('Adams, Al', 'Brown, Bea', 'Cruz, Cy', 'Diaz, Di')
                                [string]$rows[2].SPKey | Should -Be '08'
                                ConvertTo-FaisBool $rows[2].IsCap | Should -BeTrue
                                ConvertTo-FaisBool $rows[2].IsInternational | Should -BeFalse
                                ConvertTo-FaisBool $rows[3].IsCap | Should -BeFalse
                                ConvertTo-FaisBool $rows[3].IsInternational | Should -BeTrue
                                $rows[3].Priority | Should -Be 1
                                ConvertTo-FaisBool $rows[3].UnsatSim | Should -BeFalse
                                ConvertTo-FaisBool $rows[3].OnHold | Should -BeFalse
                                $rows[3].SimDebt | Should -Be 0
                                $rows[3].Col14 | Should -BeNullOrEmpty
                                $rows[0].Col14 | Should -Be 'keep' -Because 'the students already there are left as they were'
                }

                It 'gives each a blank syllabus tab in OutputSchedule and leaves the other tabs as they were' {
                                $script:Added.TabsCreated | Should -Be 2
                                $tab = @(Import-Excel -Path $script:AddOut -WorksheetName 'Diaz, Di')
                                $tab.Count | Should -Be 10
                                @($tab | Where-Object { ConvertTo-FaisBool $_.IsComplete }).Count | Should -Be 0
                                @(Import-Excel -Path $script:AddOut -WorksheetName 'Adams, Al' | Where-Object { ConvertTo-FaisBool $_.IsComplete }).Count | Should -Be 1
                }

                It 'puts their names on OutputSchedule''s String Tracker: the gap above the last name first, then under it' {
                                $script:Added.TrackerSheet | Should -Be "OutputSchedule's String Tracker"
                                Get-TCell -Path $script:AddOut -Sheet 'String Tracker' -Row 4 -Col 2 | Should -Be 'Cruz, Cy'
                                Get-TCell -Path $script:AddOut -Sheet 'String Tracker' -Row 6 -Col 2 | Should -Be 'Diaz, Di'
                                Get-TCell -Path $script:AddOut -Sheet 'String Tracker' -Row 7 -Col 2 | Should -BeNullOrEmpty
                }

                It 'Read-NewStudents makes them the same as IngestData reads them at the next start' {
                                $ing = IngestData -excelInputPath $script:AddMD -excelOutputPath $script:AddOut 3>$null 6>$null
                                $made = @(Read-NewStudents -Added @($script:Added.Added) -OutputPath $script:AddOut -SyllabusRows $script:Blank -Instructors @($ing.Instructors) -SoftWeights $ing.SoftWeights)
                                $made.Count | Should -Be 2
                                foreach ($m in $made) {
                                                $read = $ing.Students | Where-Object { $_.Name -eq $m.Name } | Select-Object -First 1
                                                $read | Should -Not -BeNullOrEmpty
                                                [string]$m.ID | Should -Be ([string]$read.ID)
                                                $m.IsCap | Should -Be $read.IsCap
                                                $m.IsInternational | Should -Be $read.IsInternational
                                                $m.Priority | Should -Be $read.Priority
                                                $m.OnHold | Should -Be $read.OnHold
                                                $m.SimDebt | Should -Be $read.SimDebt
                                                $m.DiscontinuityScore | Should -Be $read.DiscontinuityScore
                                                @($m.Syllabus | ForEach-Object { $_.Mission }) | Should -Be @($read.Syllabus | ForEach-Object { $_.Mission })
                                                @($m.Syllabus | Where-Object { $_.IsComplete }).Count | Should -Be 0
                                }
                }

                It 'keeps a tab already there, with its progress (a student coming back), and skips a name that can''t be a sheet name' {
                                $md = Join-Path $TestDrive 'Add-Back-MD.xlsx'
                                $out = Join-Path $TestDrive 'Add-Back-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                New-TOutput -Path $out -Students @(New-TestStudent -Name 'Evans, Ed' -Done 'FI3101|2026-02-20 08:00', 'FE3102|2026-02-21 08:00')
                                $r = Add-MasterDataStudents -MasterDataPath $md -OutputPath $out -Entries @((New-TEntry 'Evans, Ed'), (New-TEntry 'Smith/Jones, Al')) -SyllabusRows $script:Blank 6>$null
                                @($r.Added).Count | Should -Be 2
                                $r.TabsCreated | Should -Be 0
                                @($r.TabsKept) | Should -Be @('Evans, Ed')
                                @($r.TabsSkipped) | Should -Be @('Smith/Jones, Al')
                                $evans = @(Read-NewStudents -Added @($r.Added | Where-Object { $_.Name -eq 'Evans, Ed' }) -OutputPath $out -SyllabusRows $script:Blank -SoftWeights $script:W)[0]
                                @($evans.Syllabus | Where-Object { $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FI3101', 'FE3102')
                }

                It 'with no OutputSchedule yet, writes MasterData''s String Tracker and leaves the tabs to Export' {
                                $md = Join-Path $TestDrive 'Add-NoOut-MD.xlsx'
                                $out = Join-Path $TestDrive 'Add-NoOut-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                $pkg = Open-ExcelPackage -Path $md
                                $ws = $pkg.Workbook.Worksheets.Add('StringTracker')
                                $ws.Cells[1, 1].Value = 'StudentName'
                                $ws.Cells[2, 1].Value = 'Adams, Al'
                                Close-ExcelPackage -ExcelPackage $pkg
                                $r = Add-MasterDataStudents -MasterDataPath $md -OutputPath $out -Entries @(New-TEntry 'Cruz, Cy') -SyllabusRows $script:Blank 6>$null
                                $r.TabsCreated | Should -Be 0
                                $r.TrackerSheet | Should -Be "MasterData's StringTracker"
                                Get-TCell -Path $md -Sheet 'StringTracker' -Row 3 -Col 1 | Should -Be 'Cruz, Cy'
                                Test-Path -LiteralPath $out | Should -BeFalse
                }

                It 'leaves MasterData exactly as it was when no one is new' {
                                $md = Join-Path $TestDrive 'Add-None.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                $before = [System.IO.File]::ReadAllBytes($md)
                                $r = Add-MasterDataStudents -MasterDataPath $md -Entries @((New-TEntry 'ADAMS, AL'), (New-TEntry ' ')) -SyllabusRows $script:Blank 6>$null
                                @($r.Added).Count | Should -Be 0
                                @($r.Skipped) | Should -Be @('ADAMS, AL')
                                [System.IO.File]::ReadAllBytes($md) | Should -Be $before
                }

                It 'throws, and saves nothing, when the Students sheet has no IsInternational heading' {
                                $path = Join-Path $TestDrive 'Add-NoIntl.xlsx'
                                @([PSCustomObject][ordered]@{ SPKey = 1; SPName = 'Adams, Al'; IsCap = $false }) | Export-Excel -Path $path -WorksheetName 'Students' 3>$null
                                $before = [System.IO.File]::ReadAllBytes($path)
                                { Add-MasterDataStudents -MasterDataPath $path -Entries @(New-TEntry 'Cruz, Cy') -SyllabusRows $script:Blank 6>$null } | Should -Throw "*no 'IsInternational' heading*"
                                [System.IO.File]::ReadAllBytes($path) | Should -Be $before
                }

                It 'Save-NewStudents adds no one when MasterData is missing or the new tab can''t be made' {
                                $gone = Save-NewStudents -MasterDataPath (Join-Path $TestDrive 'nope.xlsx') -Entries @(New-TEntry 'Cruz, Cy') 6>$null
                                $gone.Saved | Should -BeFalse
                                $gone.Message | Should -Be 'MasterData.xlsx was not found'

                                $path = Join-Path $TestDrive 'Add-NoSyllabus.xlsx'
                                $script:AddRows | Export-Excel -Path $path -WorksheetName 'Students' 3>$null
                                $before = [System.IO.File]::ReadAllBytes($path)
                                $bad = Save-NewStudents -MasterDataPath $path -Entries @(New-TEntry 'Cruz, Cy') 3>$null 6>$null
                                $bad.Saved | Should -BeFalse
                                $bad.Message | Should -Not -BeNullOrEmpty
                                [System.IO.File]::ReadAllBytes($path) | Should -Be $before
                }

                It 'Save-NewStudents saves MasterData and OutputSchedule together' {
                                $md = Join-Path $TestDrive 'Add-Save-MD.xlsx'
                                $out = Join-Path $TestDrive 'Add-Save-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                New-TOutput -Path $out
                                $saved = Save-NewStudents -MasterDataPath $md -OutputPath $out -Entries @(New-TEntry 'Cruz, Cy' $false $true) 6>$null
                                $saved.Saved | Should -BeTrue
                                @($saved.Result.Added).Count | Should -Be 1
                                @($saved.SyllabusRows).Count | Should -Be 10
                                @(Import-Excel -Path $md -WorksheetName 'Students' | ForEach-Object { $_.SPName }) | Should -Contain 'Cruz, Cy'
                                @(Import-Excel -Path $out -WorksheetName 'Cruz, Cy').Count | Should -Be 10
                }

                It 'Add-FaisStudents makes them for the board and says so, warning when FAIS will not read them all' {
                                $md = Join-Path $TestDrive 'Add-Many-MD.xlsx'
                                New-TMasterData -Path $md -Students @(for ($i = 1; $i -le 200; $i++) { New-TStudentRow -Name ('Student{0:000}, Sam' -f $i) -Key $i })
                                $done = Add-FaisStudents -Entries @(New-TEntry 'Cruz, Cy' $true) -MasterDataPath $md -OutputPath (Join-Path $TestDrive 'Add-Many-Out.xlsx') -SoftWeights $script:W 6>$null
                                @($done.Students).Count | Should -Be 1
                                $done.Students[0].Name | Should -Be 'Cruz, Cy'
                                $done.Students[0].IsCap | Should -BeTrue
                                [string]$done.Students[0].ID | Should -Be '201'
                                @($done.Students[0].Syllabus).Count | Should -Be 10
                                $done.Text | Should -BeLike '*Added 1 student(s)*Cruz, Cy*'
                                $done.Text | Should -BeLike '*Export makes their tabs*'
                                $done.Text | Should -BeLike '*now has 201 students*first 200*'
                                $done.Warn | Should -BeTrue

                                $none = Add-FaisStudents -Entries @(New-TEntry 'Cruz, Cy') -MasterDataPath (Join-Path $TestDrive 'nope.xlsx') -SoftWeights $script:W 6>$null
                                @($none.Students).Count | Should -Be 0
                                $none.Warn | Should -BeTrue
                                $none.Text | Should -BeLike 'No one was added: MasterData.xlsx was not found*'
                }

                It 'a student from a Big Board gets a tab with their progress, and the SimDebt it adds up to' {
                                $md = Join-Path $TestDrive 'Add-Board-MD.xlsx'
                                $out = Join-Path $TestDrive 'Add-Board-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                New-TOutput -Path $out
                                $built = New-BigBoardSyllabusRows -SyllabusRows $script:Blank -Instructors (New-TestInstructors) -SoftWeights $script:W `
                                                -Facts @((New-TBoardFact 'FI3101' '2026-02-20 08:00' 'Jones, Bob'), (New-TBoardFact 'FT5001' '2026-02-23 09:30' 'Ann Lee'))
                                $fox = [PSCustomObject]@{ Name = 'Fox, Fay'; IsCap = $false; IsInternational = $false; Rows = $built.Rows; SimDebt = $built.SimDebt }
                                $r = Add-MasterDataStudents -MasterDataPath $md -OutputPath $out -Entries @($fox, (New-TEntry 'Gray, Gil')) -SyllabusRows $script:Blank 6>$null
                                $r.TabsCreated | Should -Be 2
                                $r.OutputMade | Should -BeFalse
                                @($r.Added | ForEach-Object { "$($_.Name)|$($_.Complete)|$($_.SimDebt)" }) | Should -Be @('Fox, Fay|2|0.5', 'Gray, Gil|0|0')
                                $tab = @(Import-Excel -Path $out -WorksheetName 'Fox, Fay')
                                $tab.Count | Should -Be 10
                                @($tab | Where-Object { ConvertTo-FaisBool $_.IsComplete } | ForEach-Object { "$($_.Mission)|$($_.Instructor)|$($_.ETD)" }) | Should -Be @(
                                                'FI3101|Jones, Bob|2026-02-20 08:00:00', 'FT5001|Lee, Ann|2026-02-23 09:30:00')
                                @(Import-Excel -Path $out -WorksheetName 'Gray, Gil' | Where-Object { ConvertTo-FaisBool $_.IsComplete }).Count | Should -Be 0
                                $rows = @(Import-Excel -Path $md -WorksheetName 'Students')
                                ($rows | Where-Object { $_.SPName -eq 'Fox, Fay' }).SimDebt | Should -Be 0.5
                                ($rows | Where-Object { $_.SPName -eq 'Gray, Gil' }).SimDebt | Should -Be 0
                }

                It 'with no OutputSchedule yet, makes it for a Big Board student''s progress, with a tab for each new student' {
                                $md = Join-Path $TestDrive 'Add-Made-MD.xlsx'
                                $out = Join-Path $TestDrive 'Add-Made-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                $built = New-BigBoardSyllabusRows -SyllabusRows $script:Blank -Facts @(New-TBoardFact 'FT5001' '2026-02-23 09:30' 'Jones, Bob') -SoftWeights $script:W
                                $fox = [PSCustomObject]@{ Name = 'Fox, Fay'; IsCap = $true; IsInternational = $false; Rows = $built.Rows; SimDebt = $built.SimDebt }
                                $r = Add-MasterDataStudents -MasterDataPath $md -OutputPath $out -Entries @($fox, (New-TEntry 'Gray, Gil')) -SyllabusRows $script:Blank 6>$null
                                $r.OutputMade | Should -BeTrue
                                $r.TabsCreated | Should -Be 2
                                Test-Path -LiteralPath $out | Should -BeTrue
                                @(Import-Excel -Path $out -WorksheetName 'Fox, Fay' | Where-Object { ConvertTo-FaisBool $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FT5001')
                                @(Import-Excel -Path $out -WorksheetName 'Gray, Gil').Count | Should -Be 10
                                $r.TrackerSheet | Should -BeExactly '' -Because 'neither workbook has a String Tracker yet: Export makes it'
                                (@(Import-Excel -Path $md -WorksheetName 'Students') | Where-Object { $_.SPName -eq 'Fox, Fay' }).SimDebt | Should -Be 1
                }

                It 'Save-NewStudents starts a student from a Big Board with their progress, and Read-NewStudents makes them as IngestData reads them' {
                                $md = Join-Path $TestDrive 'Add-SaveBoard-MD.xlsx'
                                $out = Join-Path $TestDrive 'Add-SaveBoard-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                New-TOutput -Path $out
                                $facts = @((New-TBoardFact 'FI3101' '2026-02-20 08:00' 'JONES, BOB [Maj]'), (New-TBoardFact 'FE3102' '2026-02-21 08:00'), (New-TBoardFact 'BA101' '2026-01-05 07:00' 'Instructor, Ivy'))
                                $entries = @(
                                                [PSCustomObject]@{ Name = 'Fox, Fay'; IsCap = $false; IsInternational = $true; Facts = $facts }
                                                [PSCustomObject]@{ Name = 'Gray, Gil'; IsCap = $false; IsInternational = $false; Facts = @() }
                                )
                                $saved = Save-NewStudents -MasterDataPath $md -OutputPath $out -Entries $entries -Instructors (New-TestInstructors) -SoftWeights $script:W 6>$null
                                $saved.Saved | Should -BeTrue
                                @($saved.Result.Added | ForEach-Object { "$($_.Name)|$($_.Complete)|$($_.SimDebt)" }) | Should -Be @('Fox, Fay|2|-1', 'Gray, Gil|0|0')
                                @(Import-Excel -Path $out -WorksheetName 'Fox, Fay' | Where-Object { ConvertTo-FaisBool $_.IsComplete } | ForEach-Object { "$($_.Mission)|$($_.Instructor)" }) | Should -Be @('FI3101|Jones, Bob', 'FE3102|')
                                $fox = @(Import-Excel -Path $md -WorksheetName 'Students') | Where-Object { $_.SPName -eq 'Fox, Fay' }
                                $fox.SimDebt | Should -Be -1
                                ConvertTo-FaisBool $fox.IsInternational | Should -BeTrue

                                $ing = IngestData -excelInputPath $md -excelOutputPath $out 3>$null 6>$null
                                $made = @(Read-NewStudents -Added @($saved.Result.Added) -OutputPath $out -SyllabusRows @($saved.SyllabusRows) -Instructors @($ing.Instructors) -SoftWeights $ing.SoftWeights)
                                $made.Count | Should -Be 2
                                foreach ($m in $made) {
                                                $read = $ing.Students | Where-Object { $_.Name -eq $m.Name } | Select-Object -First 1
                                                $read | Should -Not -BeNullOrEmpty
                                                $m.SimDebt | Should -Be $read.SimDebt
                                                $m.DiscontinuityScore | Should -Be $read.DiscontinuityScore
                                                @($m.Syllabus | Where-Object { $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @($read.Syllabus | Where-Object { $_.IsComplete } | ForEach-Object { $_.Mission })
                                }
                                @($made[0].Syllabus | Where-Object { $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FI3101', 'FE3102')
                }

                It 'Add-FaisStudents says when it made OutputSchedule, and how many tabs start with Big Board progress' {
                                $md = Join-Path $TestDrive 'Add-Text-MD.xlsx'
                                $out = Join-Path $TestDrive 'Add-Text-Out.xlsx'
                                New-TMasterData -Path $md -Students $script:AddRows
                                $facts = @((New-TBoardFact 'FI3101' '2026-02-20 08:00'), (New-TBoardFact 'FT5001' '2026-02-23 09:30' 'Jones, Bob'))
                                $done = Add-FaisStudents -Entries @([PSCustomObject]@{ Name = 'Fox, Fay'; IsCap = $false; IsInternational = $false; Facts = $facts }) `
                                                -MasterDataPath $md -OutputPath $out -Instructors (New-TestInstructors) -SoftWeights $script:W 6>$null
                                $done.Warn | Should -BeFalse
                                $done.Text | Should -BeLike '*OutputSchedule.xlsx was made for their tabs (Export adds the rest): 1 syllabus tab(s).*'
                                $done.Text | Should -BeLike '*From the Big Boards: 1 tab(s) start with their progress (2 event(s) complete*'
                                @($done.Students).Count | Should -Be 1
                                @($done.Students[0].Syllabus | Where-Object { $_.IsComplete } | ForEach-Object { $_.Mission }) | Should -Be @('FI3101', 'FT5001')
                                $done.Students[0].SimDebt | Should -Be 0.5
                }
}
