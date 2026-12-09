# PRERUNMENU.PSM1 DIRECTORY:
#             The pop-ups that run before the puck board: log hooked (unsat) and
#             incomplete events from the previous schedule, change students' HOLD status,
#             add a student absence (the window lives with the board: FAIS.ps1 passes it in)
#             and add students, from Big Boards or typed (the same pop-ups as RUNME's Add
#             Students; the board's button uses them too)
# Initialize-FaisWinForms
# Show-PreRunMenu
# Show-EventSelectionMenu
# Show-HoldStatusMenu
# Process-HookedEvents
# Process-IncompleteEvents
# Update-StudentHoldStatus
# Save-PreRunChanges
# Show-AddStudentsNameDialog / Show-CapInternationalQuestion / Show-CapInternationalPicker / Show-AddStudentsDialogs
# Add-FaisStudents / Invoke-FaisAddStudents
# Invoke-PreRunMenu


# Loads WinForms only when a menu is shown, so the module also imports where
# WinForms is unavailable (tests)
function Initialize-FaisWinForms {
                Add-Type -AssemblyName System.Windows.Forms
                Add-Type -AssemblyName System.Drawing
                [System.Windows.Forms.Application]::EnableVisualStyles()
}


# ========================================================================================
#  ____                 ____                __  __
# |  _ \ _ __ ___      |  _ \ _   _ _ __   |  \/  | ___ _ __  _   _
# | |_) | '__/ _ \_____| |_) | | | | '_ \  | |\/| |/ _ \ '_ \| | | |
# |  __/| | |  __/_____|  _ <| |_| | | | | | |  | |  __/ | | | |_| |
# |_|   |_|  \___|     |_| \_\\__,_|_| |_| |_|  |_|\___|_| |_|\__,_|
# ========================================================================================
# Returns "Hook", "Incomplete", "Hold", "Absence", "AddStudents", "Run" or "Exit"
function Show-PreRunMenu {
                Initialize-FaisWinForms

                $Form = New-Object System.Windows.Forms.Form
                $Form.Text = "Pre-Run Operations Menu"
                $Form.Size = New-Object System.Drawing.Size(400, 450)
                $Form.StartPosition = "CenterScreen"
                $Form.Font = New-Object System.Drawing.Font("Segoe UI", 11)

                $Label = New-Object System.Windows.Forms.Label
                $Label.Text = "Select an action before running the scheduler:"
                $Label.Location = New-Object System.Drawing.Point(20, 20)
                $Label.AutoSize = $true
                $Form.Controls.Add($Label)

                $btnHook = New-Object System.Windows.Forms.Button
                $btnHook.Text = "Log Hooked Event (Unsat)"
                $btnHook.Location = New-Object System.Drawing.Point(20, 60)
                $btnHook.Size = New-Object System.Drawing.Size(340, 40)
                $btnHook.Add_Click({ $Form.Tag = "Hook"; $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $Form.Close() })
                $Form.Controls.Add($btnHook)

                $btnIncomplete = New-Object System.Windows.Forms.Button
                $btnIncomplete.Text = "Log Incomplete Event"
                $btnIncomplete.Location = New-Object System.Drawing.Point(20, 110)
                $btnIncomplete.Size = New-Object System.Drawing.Size(340, 40)
                $btnIncomplete.Add_Click({ $Form.Tag = "Incomplete"; $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $Form.Close() })
                $Form.Controls.Add($btnIncomplete)

                $btnHold = New-Object System.Windows.Forms.Button
                $btnHold.Text = "Change Student HOLD status"
                $btnHold.Location = New-Object System.Drawing.Point(20, 160)
                $btnHold.Size = New-Object System.Drawing.Size(340, 40)
                $btnHold.Add_Click({ $Form.Tag = "Hold"; $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $Form.Close() })
                $Form.Controls.Add($btnHold)

                $btnAbsence = New-Object System.Windows.Forms.Button
                $btnAbsence.Text = "Add Student Absence"
                $btnAbsence.Location = New-Object System.Drawing.Point(20, 210)
                $btnAbsence.Size = New-Object System.Drawing.Size(340, 40)
                $btnAbsence.Add_Click({ $Form.Tag = "Absence"; $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $Form.Close() })
                $Form.Controls.Add($btnAbsence)

                $btnAddStudents = New-Object System.Windows.Forms.Button
                $btnAddStudents.Text = "Add Students"
                $btnAddStudents.Location = New-Object System.Drawing.Point(20, 260)
                $btnAddStudents.Size = New-Object System.Drawing.Size(340, 40)
                $btnAddStudents.Add_Click({ $Form.Tag = "AddStudents"; $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $Form.Close() })
                $Form.Controls.Add($btnAddStudents)

                $btnRun = New-Object System.Windows.Forms.Button
                $btnRun.Text = "Open Puck Board ->"
                $btnRun.Location = New-Object System.Drawing.Point(20, 330)
                $btnRun.Size = New-Object System.Drawing.Size(340, 40)
                $btnRun.BackColor = [System.Drawing.Color]::LightGreen
                $btnRun.Add_Click({ $Form.Tag = "Run"; $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $Form.Close() })
                $Form.Controls.Add($btnRun)

                $result = $Form.ShowDialog()
                if ($result -eq [System.Windows.Forms.DialogResult]::OK) { return $Form.Tag } else { return "Exit" }
}


# ========================================================================================
#  _____                 _     ____       _           _   _
# | ____|_   _____ _ __ | |_  / ___|  ___| | ___  ___| |_(_) ___  _ __
# |  _| \ \ / / _ \ '_ \| __| \___ \ / _ \ |/ _ \/ __| __| |/ _ \| '_ \
# | |___ \ V /  __/ | | | |_   ___) |  __/ |  __/ (__| |_| | (_) | | | |
# |_____| \_/ \___|_| |_|\__| |____/ \___|_|\___|\___|\__|_|\___/|_| |_|
# ========================================================================================
# Displays the list of scheduled events to select from. Returns the checked items
# ({Display; Sortie}) or $null on cancel.
function Show-EventSelectionMenu {
                param (
                                $Schedule,
                                $Title
                )

                Initialize-FaisWinForms

                $Form = New-Object System.Windows.Forms.Form
                $Form.Text = $Title
                $Form.Size = New-Object System.Drawing.Size(850, 500)
                $Form.StartPosition = "CenterScreen"
                $Form.Font = New-Object System.Drawing.Font("Segoe UI", 11)

                $HeaderLabel = New-Object System.Windows.Forms.Label
                $HeaderLabel.Text = "Select the scheduled flights/sims:"
                $HeaderLabel.Location = New-Object System.Drawing.Point(20, 20)
                $HeaderLabel.AutoSize = $true
                $Form.Controls.Add($HeaderLabel)

                $CheckedListBox = New-Object System.Windows.Forms.CheckedListBox
                $CheckedListBox.Location = New-Object System.Drawing.Point(20, 60)
                $CheckedListBox.Size = New-Object System.Drawing.Size(790, 320)
                $CheckedListBox.CheckOnClick = $true
                $CheckedListBox.Font = New-Object System.Drawing.Font("Consolas", 10)

                # Only lines that had a real student on them
                $ScheduledSorties = @(
                                $Schedule |
                                                Where-Object { -not (Test-IsSentinelStudent $_.Student) } |
                                                Sort-Object -Property { $d = Parse-ETD $_.ETD; if ($null -eq $d) { [datetime]::MinValue } else { $d } } -Descending
                )

                foreach ($Sortie in $ScheduledSorties) {
                                $studentName = Get-NameText $Sortie.Student
                                $missionName = Get-NameText $Sortie.Mission
                                if ($missionName -eq '') { $missionName = 'NONE' }
                                $ipName = Get-NameText $Sortie.Instructor
                                if ($ipName -eq '') { $ipName = 'NO IP' }

                                $displayString = "{0,-20} | {1,-30} | SP: {2,-15} | Mis: {3,-10} | {4}" -f `
                                                $Sortie.ETD, $ipName, $studentName, $missionName, $Sortie.SortieType

                                [void]$CheckedListBox.Items.Add([PSCustomObject]@{
                                                Display = $displayString
                                                Sortie  = $Sortie
                                })
                }

                $CheckedListBox.DisplayMember = "Display"
                $Form.Controls.Add($CheckedListBox)

                $SubmitBtn = New-Object System.Windows.Forms.Button
                $SubmitBtn.Location = New-Object System.Drawing.Point(20, 400)
                $SubmitBtn.Size = New-Object System.Drawing.Size(200, 40)
                $SubmitBtn.Text = "Confirm Selection"
                $SubmitBtn.BackColor = [System.Drawing.Color]::LightCoral
                $SubmitBtn.Add_Click({
                                if ($CheckedListBox.CheckedItems.Count -gt 0) {
                                                $Form.Tag = @($CheckedListBox.CheckedItems)
                                                $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
                                                $Form.Close()
                                }
                                else {
                                                [void][System.Windows.Forms.MessageBox]::Show(
                                                                "Please select at least one event.",
                                                                "None Selected",
                                                                [System.Windows.Forms.MessageBoxButtons]::OK,
                                                                [System.Windows.Forms.MessageBoxIcon]::Warning
                                                )
                                }
                })
                $Form.Controls.Add($SubmitBtn)

                $ExitBtn = New-Object System.Windows.Forms.Button
                $ExitBtn.Location = New-Object System.Drawing.Point(610, 400)
                $ExitBtn.Size = New-Object System.Drawing.Size(200, 40)
                $ExitBtn.Text = "Cancel"
                $ExitBtn.BackColor = [System.Drawing.Color]::LightGray
                $ExitBtn.Add_Click({
                                $Form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
                                $Form.Close()
                })
                $Form.Controls.Add($ExitBtn)

                $result = $Form.ShowDialog()
                if ($result -eq [System.Windows.Forms.DialogResult]::OK) { return $Form.Tag }
                return $null
}


# ========================================================================================
# HOLD STATUS: every student with a check box, checked = on hold. Returns name -> $true/$false
# for every student listed, or $null on cancel.
# ========================================================================================
function Show-HoldStatusMenu {
                param ($Students)

                Initialize-FaisWinForms

                $Form = New-Object System.Windows.Forms.Form
                $Form.Text = "Change Student HOLD status"
                $Form.Size = New-Object System.Drawing.Size(450, 560)
                $Form.StartPosition = "CenterScreen"
                $Form.Font = New-Object System.Drawing.Font("Segoe UI", 11)

                $HeaderLabel = New-Object System.Windows.Forms.Label
                $HeaderLabel.Text = "Checked = on hold. Click a student to change it:"
                $HeaderLabel.Location = New-Object System.Drawing.Point(20, 20)
                $HeaderLabel.AutoSize = $true
                $Form.Controls.Add($HeaderLabel)

                $CheckedListBox = New-Object System.Windows.Forms.CheckedListBox
                $CheckedListBox.Location = New-Object System.Drawing.Point(20, 60)
                $CheckedListBox.Size = New-Object System.Drawing.Size(390, 380)
                $CheckedListBox.CheckOnClick = $true
                foreach ($Student in $Students) {
                                $name = ([string]$Student.Name).Trim()
                                if ($name -eq '') { continue }
                                $index = $CheckedListBox.Items.Add($name)
                                $CheckedListBox.SetItemChecked($index, (ConvertTo-FaisBool $Student.OnHold))
                }
                $Form.Controls.Add($CheckedListBox)

                $SaveBtn = New-Object System.Windows.Forms.Button
                $SaveBtn.Location = New-Object System.Drawing.Point(20, 460)
                $SaveBtn.Size = New-Object System.Drawing.Size(180, 40)
                $SaveBtn.Text = "Save HOLD Status"
                $SaveBtn.BackColor = [System.Drawing.Color]::LightGreen
                $SaveBtn.Add_Click({
                                $holdByName = @{}
                                for ($i = 0; $i -lt $CheckedListBox.Items.Count; $i++) {
                                                $holdByName[[string]$CheckedListBox.Items[$i]] = $CheckedListBox.GetItemChecked($i)
                                }
                                $Form.Tag = $holdByName
                                $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
                                $Form.Close()
                })
                $Form.Controls.Add($SaveBtn)

                $ExitBtn = New-Object System.Windows.Forms.Button
                $ExitBtn.Location = New-Object System.Drawing.Point(230, 460)
                $ExitBtn.Size = New-Object System.Drawing.Size(180, 40)
                $ExitBtn.Text = "Cancel"
                $ExitBtn.BackColor = [System.Drawing.Color]::LightGray
                $ExitBtn.Add_Click({
                                $Form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
                                $Form.Close()
                })
                $Form.Controls.Add($ExitBtn)

                $result = $Form.ShowDialog()
                if ($result -eq [System.Windows.Forms.DialogResult]::OK) { return $Form.Tag }
                return $null
}


# ========================================================================================
# HOOKED (UNSAT): sim unsat blocks later flights; flight unsat blocks later sims.
# A hooked OFT needs an OFT to clean it up; a hooked IFT an OFT or IFT.
# Returns the students whose unsat flag was set
# ========================================================================================
function Process-HookedEvents {
                param (
                                [Parameter(Mandatory)] $SelectedItems,
                                [Parameter(Mandatory)] $Students
                )

                $hooked = New-Object System.Collections.Generic.List[object]
                foreach ($Item in $SelectedItems) {
                                $Sortie = $Item.Sortie
                                if ($null -eq $Sortie -or (Test-IsSentinelStudent $Sortie.Student)) {
                                                Write-Host "Skipped a hooked event because it has no assigned student." -ForegroundColor Yellow
                                                continue
                                }

                                $studentName = Get-NameText $Sortie.Student
                                $matchedStudent = $Students | Where-Object { $_.Name -eq $studentName } | Select-Object -First 1
                                if ($null -eq $matchedStudent) {
                                                Write-Host "Could not find student '$studentName' in the student list. Unsat flag was not set." -ForegroundColor Yellow
                                                continue
                                }

                                if (Test-IsSimSortieType ([string]$Sortie.SortieType)) {
                                                $kind = if ([string]$Sortie.SortieType -like '*OFT*') { 'OFT' } else { 'IFT' }
                                                $matchedStudent.UnsatSim = $true
                                                $matchedStudent | Add-Member -NotePropertyName 'UnsatSimType' -NotePropertyValue $kind -Force
                                                Write-Host "Logged UnsatSim for $($matchedStudent.Name) (sortie type: $($Sortie.SortieType))." -ForegroundColor Cyan
                                }
                                else {
                                                $matchedStudent.UnsatFlight = $true
                                                Write-Host "Logged UnsatFlight for $($matchedStudent.Name) (sortie type: $($Sortie.SortieType))." -ForegroundColor Cyan
                                }

                                # Annotate the schedule row so the unsat is visible on output
                                Add-SortieNote -Sortie $Sortie -Note 'Event Hooked (Unsat)'
                                if (-not $hooked.Contains($matchedStudent)) { $hooked.Add($matchedStudent) }
                }
                return $hooked.ToArray()
}


# ========================================================================================
# INCOMPLETE: the event goes back to not-complete and only its sim debt and discontinuity
# are backed out (-Instructors says who the non-counters are). Returns the students that changed
# ========================================================================================
function Process-IncompleteEvents {
                param(
                                [Parameter(Mandatory)] $SelectedItems,
                                [Parameter(Mandatory)] $Students,
                                $SoftWeights,
                                [array]$Instructors = @()
                )

                if ($null -eq $SoftWeights) {
                                Write-Warning "SoftWeights was not provided. Incomplete events can be processed, but SimDebt and DiscontinuityScore will not change."
                }

                $updatedStudents = New-Object System.Collections.Generic.List[object]
                foreach ($Item in $SelectedItems) {
                                $Sortie = $Item.Sortie
                                if ($null -eq $Sortie -or (Test-IsSentinelStudent $Sortie.Student)) {
                                                Write-Warning "Skipped an incomplete event because it has no assigned student."
                                                continue
                                }

                                $studentName = Get-NameText $Sortie.Student
                                $missionName = Get-NameText $Sortie.Mission
                                $matchedStudent = $Students | Where-Object { $_.Name -eq $studentName } | Select-Object -First 1

                                if ($null -eq $matchedStudent) {
                                                Write-Warning "Could not find student '$studentName' in the student list."
                                }
                                elseif ([string]::IsNullOrWhiteSpace($missionName)) {
                                                Write-Warning "Could not identify a mission for student '$studentName'."
                                }
                                else {
                                                $syllabusMission = Find-SyllabusMission -Student $matchedStudent -Mission $missionName
                                                if ($null -eq $syllabusMission) {
                                                                Write-Warning "Mission '$missionName' was not found in $studentName's syllabus. SimDebt was not changed."
                                                }
                                                elseif (Undo-StudentMission -Student $matchedStudent -Mission $syllabusMission -SoftWeights $SoftWeights -Instructors $Instructors) {
                                                                Write-Host "$missionName is incomplete for $($matchedStudent.Name); SimDebt is now $($matchedStudent.SimDebt), DiscontinuityScore $($matchedStudent.DiscontinuityScore)." -ForegroundColor Cyan
                                                                if (-not $updatedStudents.Contains($matchedStudent)) { $updatedStudents.Add($matchedStudent) }
                                                }
                                                else {
                                                                Write-Host "$missionName was already incomplete for $($matchedStudent.Name); nothing changed." -ForegroundColor Yellow
                                                }
                                }

                                # Preserve the existing schedule update behavior
                                $Sortie.Student = $null
                                $Sortie.Mission = $null
                                Add-SortieNote -Sortie $Sortie -Note 'Incomplete'
                }
                return $updatedStudents.ToArray()
}


# ========================================================================================
# HOLD STATUS: sets OnHold on the students whose box changed. Returns those changes in the
# Update-MasterDataStudents -FlagsByName shape (name -> @{ OnHold = $true/$false })
# ========================================================================================
function Update-StudentHoldStatus {
                param (
                                [Parameter(Mandatory)] [hashtable]$HoldByName,
                                [Parameter(Mandatory)] $Students
                )

                $changes = @{}
                foreach ($Student in $Students) {
                                $name = ([string]$Student.Name).Trim()
                                if ($name -eq '' -or -not $HoldByName.ContainsKey($name)) { continue }
                                $hold = [bool]$HoldByName[$name]
                                if ($hold -eq (ConvertTo-FaisBool $Student.OnHold)) { continue }
                                $Student.OnHold = $hold
                                $changes[$name] = @{ OnHold = $hold }
                                Write-Host "$name is $(if ($hold) { 'now on hold' } else { 'off hold' })." -ForegroundColor Cyan
                }
                return $changes
}


# ========================================================================================
# Saves a pre-run change right away, both files or neither: SimDebt / DiscontinuityScore /
# unsat flags to MasterData and, for incomplete events, those events' cells on the students'
# tabs in OutputSchedule (so the two files agree even if the board is closed without exporting).
# A file open in Excel is saved and closed for the write, then opened again.
# A change that can't be saved stays in memory and goes out with the Export.
# Returns $true when saved.
# ========================================================================================
function Save-PreRunChanges {
                param (
                                [string]$MasterDataPath,
                                [string]$OutputPath,
                                [hashtable]$SimDebtByName = @{},
                                [hashtable]$DiscontinuityByName = @{},
                                [hashtable]$FlagsByName = @{},
                                [array]$TabStudents = @(),
                                [scriptblock]$LockedPrompt
                )

                if ([string]::IsNullOrWhiteSpace($MasterDataPath) -or -not (Test-Path -LiteralPath $MasterDataPath)) {
                                Write-Warning "MasterData.xlsx was not found, so this change is only kept for this run (Export writes it)."
                                return $false
                }
                $writeTabs = ($TabStudents.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($OutputPath) -and (Test-Path -LiteralPath $OutputPath))
                $toSave = @($MasterDataPath)
                if ($writeTabs) { $toSave += $OutputPath }
                $closed = New-Object System.Collections.Generic.List[string]
                try {
                                foreach ($file in $toSave) {
                                                if (-not (Request-FaisFileWritable -Path $file -Prompt $LockedPrompt -Closed $closed)) {
                                                                Write-Warning "$file is still open, so this change is only kept for this run (Export writes it)."
                                                                return $false
                                                }
                                }

                                try {
                                                Invoke-WithFileBackup -Files $toSave -Action {
                                                                Update-MasterDataStudents -MasterDataPath $MasterDataPath -SimDebtByName $SimDebtByName -DiscontinuityByName $DiscontinuityByName -FlagsByName $FlagsByName
                                                                if ($writeTabs) { Export-StudentSyllabusTabs -Students $TabStudents -FilePath $OutputPath }
                                                }
                                                return $true
                                }
                                catch {
                                                Write-Warning "This change could not be saved, so it is only kept for this run (Export writes it): $($_.Exception.Message)"
                                                return $false
                                }
                }
                finally {
                                if ($closed.Count -gt 0) { Open-FaisWorkbooks -Path $closed.ToArray() }
                }
}


# ========================================================================================
#     _       _     _   ____  _             _            _
#    / \   __| | __| | / ___|| |_ _   _  __| | ___ _ __ | |_ ___
#   / _ \ / _` |/ _` | \___ \| __| | | |/ _` |/ _ \ '_ \| __/ __|
#  / ___ \ (_| | (_| |  ___) | |_| |_| | (_| |  __/ | | | |_\__ \
# /_/   \_\__,_|\__,_| |____/ \__|\__,_|\__,_|\___|_| |_|\__|___/
# ========================================================================================
# The same pop-ups as RUNME's Add Students: upload Big Boards or paste the names, then CAP /
# International. The board's Add Students button uses them too (TopMost keeps them in front of it).

# The names window: Upload Big Boards (one or more files: everyone on them goes in the box, written
# Last, First) and / or type or paste names, one per line, as Last, First. Returns the text in the
# box, or $null on cancel. -Text starts it filled in (the names come back to fix when a line is
# not Last, First). -Upload keeps what was uploaded while the window comes back ({People; Files;
# Folder}: Read-BigBoardStudents' People, the boards read and the folder last picked from).
# -Students: the students FAIS has (they are left out of the box).
function Show-AddStudentsNameDialog {
                param ([string]$Text = '', $Upload, [array]$Students = @())

                Initialize-FaisWinForms
                if ($null -eq $Upload) { $Upload = [PSCustomObject]@{ People = @(); Files = @(); Folder = '' } }

                $Form = New-Object System.Windows.Forms.Form
                $Form.Text = "Add Students"
                $Form.Size = New-Object System.Drawing.Size(520, 540)
                $Form.StartPosition = "CenterScreen"
                $Form.Font = New-Object System.Drawing.Font("Segoe UI", 11)
                $Form.MinimizeBox = $false
                $Form.TopMost = $true

                $UploadBtn = New-Object System.Windows.Forms.Button
                $UploadBtn.Text = "Upload Big Boards..."
                $UploadBtn.Location = New-Object System.Drawing.Point(20, 16)
                $UploadBtn.Size = New-Object System.Drawing.Size(200, 40)
                $UploadBtn.BackColor = [System.Drawing.Color]::LightSteelBlue
                $Form.Controls.Add($UploadBtn)

                $UploadNote = New-Object System.Windows.Forms.Label
                $UploadNote.Location = New-Object System.Drawing.Point(232, 14)
                $UploadNote.Size = New-Object System.Drawing.Size(250, 46)
                $UploadNote.ForeColor = [System.Drawing.Color]::DimGray
                $setNote = {
                                $files = @($Upload.Files)
                                if ($files.Count -eq 0) { $UploadNote.Text = "Pick one or more: everyone on them goes in the box below." }
                                else { $UploadNote.Text = "Read so far: $($files.Count) Big Board(s), $(@($Upload.People).Count) people. Press again for more." }
                }
                & $setNote
                $Form.Controls.Add($UploadNote)

                $Label = New-Object System.Windows.Forms.Label
                $Label.Text = "Or type or paste student names, one per line, as Last, First"
                $Label.Location = New-Object System.Drawing.Point(20, 70)
                $Label.AutoSize = $true
                $Form.Controls.Add($Label)

                $Hint = New-Object System.Windows.Forms.Label
                $Hint.Text = "Example:   Byrnes, Aidan"
                $Hint.Location = New-Object System.Drawing.Point(20, 96)
                $Hint.Size = New-Object System.Drawing.Size(460, 24)
                $Hint.ForeColor = [System.Drawing.Color]::DimGray
                $Form.Controls.Add($Hint)

                $Box = New-Object System.Windows.Forms.TextBox
                $Box.Multiline = $true
                $Box.ScrollBars = 'Vertical'
                $Box.AcceptsReturn = $true
                $Box.Location = New-Object System.Drawing.Point(20, 124)
                $Box.Size = New-Object System.Drawing.Size(460, 296)
                $Box.Font = New-Object System.Drawing.Font("Consolas", 11)
                $Box.Text = $Text
                $Form.Controls.Add($Box)

                # Upload Big Boards: everyone on the files picked goes in the box, then what was read is shown
                $UploadBtn.Add_Click({
                                $picker = New-Object System.Windows.Forms.OpenFileDialog
                                $picker.Title = 'Upload Big Boards: pick one or more (Ctrl or Shift for more than one)'
                                $picker.Filter = 'Excel workbooks (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|All files (*.*)|*.*'
                                $picker.Multiselect = $true
                                $picker.CheckFileExists = $true
                                $dir = [string]$Upload.Folder
                                if ($dir -eq '' -or -not (Test-Path -LiteralPath $dir)) { $dir = Join-Path ([Environment]::GetFolderPath('UserProfile')) 'Downloads' }
                                if (Test-Path -LiteralPath $dir) { $picker.InitialDirectory = $dir }
                                if ($picker.ShowDialog($Form) -ne [System.Windows.Forms.DialogResult]::OK) { return }
                                $picked = @($picker.FileNames)
                                if ($picked.Count -eq 0) { return }
                                $Upload.Folder = [System.IO.Path]::GetDirectoryName([string]$picked[0])

                                $Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
                                try {
                                                $read = Read-BigBoardStudents -Paths $picked -Students $Students -Known @($Upload.People)
                                }
                                catch {
                                                $Form.Cursor = [System.Windows.Forms.Cursors]::Default
                                                [void][System.Windows.Forms.MessageBox]::Show($Form, "The Big Boards could not be read: $($_.Exception.Message)", "Upload Big Boards",
                                                                [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                                                return
                                }
                                $Form.Cursor = [System.Windows.Forms.Cursors]::Default
                                $Upload.People = @($read.People)
                                $Upload.Files = @(@($Upload.Files) + @($read.Boards | Where-Object { [string]$_.Error -eq '' } | ForEach-Object { [string]$_.Path }) | Select-Object -Unique)
                                $lines = Add-BigBoardNameLines -Text $Box.Text -People @($read.Found)
                                $Box.Text = $lines.Text
                                & $setNote
                                $icon = if (@($read.Boards | Where-Object { [string]$_.Error -ne '' }).Count -gt 0) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
                                [void][System.Windows.Forms.MessageBox]::Show($Form, (Format-BigBoardUpload -Read $read -Added @($lines.Added)), "Upload Big Boards",
                                                [System.Windows.Forms.MessageBoxButtons]::OK, $icon)
                })

                $AddBtn = New-Object System.Windows.Forms.Button
                $AddBtn.Text = "Next"
                $AddBtn.Location = New-Object System.Drawing.Point(20, 440)
                $AddBtn.Size = New-Object System.Drawing.Size(160, 40)
                $AddBtn.BackColor = [System.Drawing.Color]::LightGreen
                $AddBtn.Add_Click({ $Form.Tag = $Box.Text; $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $Form.Close() })
                $Form.Controls.Add($AddBtn)

                $CancelBtn = New-Object System.Windows.Forms.Button
                $CancelBtn.Text = "Cancel"
                $CancelBtn.Location = New-Object System.Drawing.Point(320, 440)
                $CancelBtn.Size = New-Object System.Drawing.Size(160, 40)
                $CancelBtn.Add_Click({ $Form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $Form.Close() })
                $Form.Controls.Add($CancelBtn)

                $result = $Form.ShowDialog()
                if ($result -eq [System.Windows.Forms.DialogResult]::OK) { return [string]$Form.Tag }
                return $null
}

# "Is anyone CAP or International?" Returns $true (Yes), $false (No) or $null (Cancel)
function Show-CapInternationalQuestion {
                Initialize-FaisWinForms
                $answer = [System.Windows.Forms.MessageBox]::Show(
                                "Is anyone CAP or International?`n`nYes: pick who. Their IsCAP / IsInternational columns are marked TRUE.`nNo: every new student is FALSE in both columns.",
                                "CAP / International",
                                [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
                                [System.Windows.Forms.MessageBoxIcon]::Question)
                if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) { return $true }
                if ($answer -eq [System.Windows.Forms.DialogResult]::No) { return $false }
                return $null
}

# A check box for CAP and one for International on each student.
#   -Entries: {Name; IsCap; IsInternational}
# Returns the entries as checked, or $null on cancel.
function Show-CapInternationalPicker {
                param ([array]$Entries = @())

                Initialize-FaisWinForms

                $Form = New-Object System.Windows.Forms.Form
                $Form.Text = "CAP / International"
                $Form.Size = New-Object System.Drawing.Size(560, 480)
                $Form.StartPosition = "CenterScreen"
                $Form.Font = New-Object System.Drawing.Font("Segoe UI", 11)
                $Form.MinimizeBox = $false
                $Form.TopMost = $true

                $Label = New-Object System.Windows.Forms.Label
                $Label.Text = "Check CAP and/or International for each student it applies to:"
                $Label.Location = New-Object System.Drawing.Point(20, 16)
                $Label.AutoSize = $true
                $Form.Controls.Add($Label)

                $Grid = New-Object System.Windows.Forms.DataGridView
                $Grid.Location = New-Object System.Drawing.Point(20, 50)
                $Grid.Size = New-Object System.Drawing.Size(500, 320)
                $Grid.AllowUserToAddRows = $false
                $Grid.AllowUserToDeleteRows = $false
                $Grid.RowHeadersVisible = $false
                $Grid.SelectionMode = 'FullRowSelect'
                $Grid.AutoSizeColumnsMode = 'Fill'
                $Grid.BackgroundColor = [System.Drawing.Color]::White

                $nameCol = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
                $nameCol.HeaderText = 'Student'
                $nameCol.ReadOnly = $true
                $nameCol.FillWeight = 70
                [void]$Grid.Columns.Add($nameCol)

                $capCol = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
                $capCol.HeaderText = 'CAP'
                $capCol.FillWeight = 15
                [void]$Grid.Columns.Add($capCol)

                $intlCol = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
                $intlCol.HeaderText = 'International'
                $intlCol.FillWeight = 20
                [void]$Grid.Columns.Add($intlCol)

                foreach ($e in $Entries) {
                                if ($null -eq $e) { continue }
                                [void]$Grid.Rows.Add([string]$e.Name, [bool]$e.IsCap, [bool]$e.IsInternational)
                }
                $Form.Controls.Add($Grid)

                $SaveBtn = New-Object System.Windows.Forms.Button
                $SaveBtn.Text = "Add students"
                $SaveBtn.Location = New-Object System.Drawing.Point(20, 385)
                $SaveBtn.Size = New-Object System.Drawing.Size(160, 40)
                $SaveBtn.BackColor = [System.Drawing.Color]::LightGreen
                $SaveBtn.Add_Click({
                                                $Grid.EndEdit()
                                                $picked = New-Object System.Collections.Generic.List[object]
                                                foreach ($row in $Grid.Rows) {
                                                                if ($row.IsNewRow) { continue }
                                                                $nameCell = $row.Cells[0]
                                                                $capCell = $row.Cells[1]
                                                                $intlCell = $row.Cells[2]
                                                                $picked.Add([PSCustomObject]@{ Name = [string]$nameCell.Value; IsCap = [bool]$capCell.Value; IsInternational = [bool]$intlCell.Value })
                                                }
                                                $Form.Tag = $picked.ToArray()
                                                $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
                                                $Form.Close()
                                })
                $Form.Controls.Add($SaveBtn)

                $CancelBtn = New-Object System.Windows.Forms.Button
                $CancelBtn.Text = "Cancel"
                $CancelBtn.Location = New-Object System.Drawing.Point(360, 385)
                $CancelBtn.Size = New-Object System.Drawing.Size(160, 40)
                $CancelBtn.Add_Click({ $Form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $Form.Close() })
                $Form.Controls.Add($CancelBtn)

                $result = $Form.ShowDialog()
                if ($result -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
                return $Form.Tag
}

# The Add Students pop-ups, one after another: the names (uploaded from Big Boards and / or typed,
# checked against -Students, the students FAIS has), what was left out and why, a name that looks
# like a student already there or, from a Big Board, could be one, then CAP / International.
# Returns the entries to add ({Name; IsCap; IsInternational; Facts (their Big Board entries:
# Add-BigBoardFacts; none for a typed name)}), or $null when cancelled.
function Show-AddStudentsDialogs {
                param ([array]$Students = @())

                Initialize-FaisWinForms
                $text = ''
                $upload = [PSCustomObject]@{ People = @(); Files = @(); Folder = '' }
                while ($true) {
                                $text = Show-AddStudentsNameDialog -Text $text -Upload $upload -Students $Students
                                if ($null -eq $text) { return $null }
                                $parsed = ConvertFrom-NewStudentText -Text $text -Students $Students
                                $notes = New-Object System.Collections.Generic.List[string]
                                foreach ($err in $parsed.Errors) { $notes.Add([string]$err) }
                                if (@($parsed.Existing).Count -gt 0) { $notes.Add("Already students, so left out: $(@($parsed.Existing) -join '; ')") }
                                $newCount = @($parsed.Names).Count
                                if ($newCount -eq 0) {
                                                $msg = 'Upload a Big Board or paste at least one new name as Last, First.'
                                                if ($notes.Count -gt 0) { $msg = ($notes.ToArray() -join "`n") + "`n`n" + $msg }
                                                [void][System.Windows.Forms.MessageBox]::Show($msg, "No new names", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                                                continue
                                }
                                if ($notes.Count -gt 0) {
                                                $keep = [System.Windows.Forms.MessageBox]::Show("$($notes.ToArray() -join "`n")`n`nContinue with $newCount new name(s)? (No goes back to the names.)", "Some lines were left out",
                                                                [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
                                                if ($keep -ne [System.Windows.Forms.DialogResult]::Yes) { continue }
                                }
                                break
                }

                # A name that could be a student FAIS has, spelled another way
                $names = New-Object System.Collections.Generic.List[string]
                foreach ($n in $parsed.Names) { $names.Add([string]$n) }
                $asked = @{}
                foreach ($sim in $parsed.Similar) {
                                $asked[[string]$sim.Name] = $true
                                $answer = [System.Windows.Forms.MessageBox]::Show("$($sim.Name) looks like $($sim.Student), who is already a student.`n`nYes: add $($sim.Name) as a new student.`nNo: leave $($sim.Name) out.", "Already a student?",
                                                [System.Windows.Forms.MessageBoxButtons]::YesNoCancel, [System.Windows.Forms.MessageBoxIcon]::Question)
                                if ($answer -eq [System.Windows.Forms.DialogResult]::Cancel) { return $null }
                                if ($answer -eq [System.Windows.Forms.DialogResult]::No) { [void]$names.Remove([string]$sim.Name) }
                }
                # From a Big Board: a name that could be more than one student, or a student FAIS knows by last name only
                foreach ($maybe in @(Get-BigBoardMaybe -Names $names.ToArray() -People @($upload.People))) {
                                if ($asked.ContainsKey([string]$maybe.Name)) { continue }
                                $could = @($maybe.Maybe) -join ' or '
                                $answer = [System.Windows.Forms.MessageBox]::Show("$($maybe.Name) ($($maybe.Raw) on the Big Board) could be $could, who is already a student.`n`nYes: add $($maybe.Name) as a new student.`nNo: leave $($maybe.Name) out.", "Already a student?",
                                                [System.Windows.Forms.MessageBoxButtons]::YesNoCancel, [System.Windows.Forms.MessageBoxIcon]::Question)
                                if ($answer -eq [System.Windows.Forms.DialogResult]::Cancel) { return $null }
                                if ($answer -eq [System.Windows.Forms.DialogResult]::No) { [void]$names.Remove([string]$maybe.Name) }
                }
                if ($names.Count -eq 0) {
                                [void][System.Windows.Forms.MessageBox]::Show("No one was added.", "Add Students", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
                                return $null
                }

                $anyone = Show-CapInternationalQuestion
                if ($null -eq $anyone) { return $null }
                $entries = @(foreach ($n in $names) { [PSCustomObject]@{ Name = $n; IsCap = $false; IsInternational = $false } })
                if ($anyone) {
                                $checked = Show-CapInternationalPicker -Entries $entries
                                if ($null -eq $checked) { return $null }
                                $entries = @($checked)
                }
                # A student from a Big Board takes their entries on it, for their tab
                return @(Add-BigBoardFacts -Entries $entries -People @($upload.People))
}

# Add Students, after the pop-ups: saves -Entries right away (Save-NewStudents: MasterData's
# Students sheet, their tabs and the String Tracker; a student from a Big Board starts with their
# progress, its IPs spelled as -Instructors has them and its SimDebt by -SoftWeights), MasterData
# and OutputSchedule both or neither, then makes them as FAIS holds them so they are on the board
# this run. Says so when the Students sheet now has more than FAIS reads at start (Get-FaisMaxStudents).
# Returns {Students (the new students); Text (what happened, for a message box); Warn}
function Add-FaisStudents {
                param (
                                [array]$Entries = @(),
                                [string]$MasterDataPath,
                                [string]$OutputPath,
                                [array]$Instructors = @(),
                                $SoftWeights,
                                [scriptblock]$LockedPrompt
                )

                $out = [PSCustomObject]@{ Students = @(); Text = ''; Warn = $false }
                $saved = Save-NewStudents -MasterDataPath $MasterDataPath -OutputPath $OutputPath -Entries $Entries -Instructors $Instructors -SoftWeights $SoftWeights -LockedPrompt $LockedPrompt
                if (-not $saved.Saved) {
                                $out.Text = "No one was added: $($saved.Message). MasterData and OutputSchedule are as they were; try Add Students again."
                                $out.Warn = $true
                                return $out
                }
                $r = $saved.Result
                $added = @($r.Added)
                $lines = New-Object System.Collections.Generic.List[string]
                if ($added.Count -gt 0) {
                                $lines.Add("Added $($added.Count) student(s) to MasterData's Students sheet: $(@($added | ForEach-Object { [string]$_.Name }) -join '; ').")
                }
                else { $lines.Add('No one was added.') }
                if (@($r.Skipped).Count -gt 0) { $lines.Add("Already on the Students sheet, so left as they were: $(@($r.Skipped) -join '; ').") }

                if ($added.Count -gt 0) {
                                if ([string]::IsNullOrWhiteSpace($OutputPath) -or -not (Test-Path -LiteralPath $OutputPath)) {
                                                $lines.Add('There is no OutputSchedule.xlsx yet, so Export makes their tabs.')
                                }
                                else {
                                                if ($r.OutputMade) { $lines.Add("OutputSchedule.xlsx was made for their tabs (Export adds the rest): $($r.TabsCreated) syllabus tab(s).") }
                                                else { $lines.Add("OutputSchedule: $($r.TabsCreated) syllabus tab(s) made.") }
                                                if (@($r.TabsKept).Count -gt 0) { $lines.Add("Tabs already there were kept, with their progress: $(@($r.TabsKept) -join '; ').") }
                                                if (@($r.TabsSkipped).Count -gt 0) { $lines.Add("No tab (the name can't be an Excel sheet name): $(@($r.TabsSkipped) -join '; ').") }
                                }
                                $fromBoards = @($added | Where-Object { [int](Get-OptionalProperty $_ 'Complete' 0) -gt 0 })
                                if ($fromBoards.Count -gt 0) {
                                                $events = [int](($fromBoards | ForEach-Object { [int]$_.Complete } | Measure-Object -Sum).Sum)
                                                $lines.Add("From the Big Boards: $($fromBoards.Count) tab(s) start with their progress ($events event(s) complete, with the board's IP and date), and their SimDebt is what those events add up to.")
                                }
                                if ($r.TrackerSheet) { $lines.Add("String Tracker: their names are on $($r.TrackerSheet).") }
                                else { $lines.Add("String Tracker: Export adds their names.") }

                                try { $out.Students = @(Read-NewStudents -Added $added -OutputPath $OutputPath -SyllabusRows @($saved.SyllabusRows) -Instructors $Instructors -SoftWeights $SoftWeights) }
                                catch {
                                                $lines.Add("They are saved, but could not be put on the board this run ($($_.Exception.Message)): run FAIS again to schedule them.")
                                                $out.Warn = $true
                                }
                }

                $max = Get-FaisMaxStudents
                if ([int]$r.SheetCount -gt $max) {
                                $lines.Add("")
                                $lines.Add("MasterData's Students sheet now has $($r.SheetCount) students, and FAIS reads only the first $max when it starts, so the last $([int]$r.SheetCount - $max) will not be on the board next time. Take students who have finished off the Students sheet.")
                                $out.Warn = $true
                }
                $out.Text = $lines.ToArray() -join "`n"
                return $out
}

# The Add Students button (pre-run menu and board): the pop-ups, then Add-FaisStudents.
# Returns Add-FaisStudents' {Students; Text; Warn}, or $null when cancelled.
function Invoke-FaisAddStudents {
                param (
                                [array]$Students = @(),
                                [string]$MasterDataPath,
                                [string]$OutputPath,
                                [array]$Instructors = @(),
                                $SoftWeights,
                                [scriptblock]$LockedPrompt
                )

                $entries = Show-AddStudentsDialogs -Students $Students
                if ($null -eq $entries) { return $null }
                return (Add-FaisStudents -Entries @($entries) -MasterDataPath $MasterDataPath -OutputPath $OutputPath -Instructors $Instructors -SoftWeights $SoftWeights -LockedPrompt $LockedPrompt)
}


# ========================================================================================
# The pre-run loop. Returns $true to continue to the puck board, $false to stop.
# -AddAbsence: shows the Add Student Absence window (gets the locked-file prompt) and returns
# what happened ('' when cancelled)
# -AddStudents: the Add Students pop-ups (gets the locked-file prompt); returns Invoke-FaisAddStudents'
# {Students; Text; Warn} ($null when cancelled) after keeping the new students for the board.
# They join -Students here too, so HOLD status lists them
# ========================================================================================
function Invoke-PreRunMenu {
                param (
                                $Schedule,
                                $Students,
                                $SoftWeights,
                                [string]$MasterDataPath,
                                [string]$OutputPath,
                                [scriptblock]$LockedPrompt,
                                [scriptblock]$AddAbsence,
                                [scriptblock]$AddStudents,
                                [array]$Instructors = @()
                )

                if ($null -eq $LockedPrompt) {
                                $LockedPrompt = {
                                                param($path)
                                                $answer = [System.Windows.Forms.MessageBox]::Show("$path is still open and FAIS could not close it (a cell may be in edit mode, or someone else has it open).`n`nClose it, then press OK to try again.", 'File is open',
                                                                [System.Windows.Forms.MessageBoxButtons]::OKCancel, [System.Windows.Forms.MessageBoxIcon]::Warning)
                                                return ($answer -eq [System.Windows.Forms.DialogResult]::OK)
                                }
                }

                while ($true) {
                                $UserChoice = Show-PreRunMenu

                                if ($UserChoice -eq "Hook") {
                                                $SelectedItems = Show-EventSelectionMenu -Schedule $Schedule -Title "Select Hooked Events"
                                                if ($null -ne $SelectedItems) {
                                                                $hooked = @(Process-HookedEvents -SelectedItems $SelectedItems -Students $Students)
                                                                if ($hooked.Count -gt 0) {
                                                                                # UnsatSim / UnsatFlight = TRUE in MasterData now
                                                                                $flags = Get-UnsatFlagUpdates -Students $hooked
                                                                                $saved = ($flags.Count -eq 0) -or (Save-PreRunChanges -MasterDataPath $MasterDataPath -OutputPath $OutputPath -FlagsByName $flags -LockedPrompt $LockedPrompt)
                                                                                if ($saved) {
                                                                                                foreach ($s in $hooked) {
                                                                                                                $s | Add-Member -NotePropertyName 'UnsatSimInMasterData' -NotePropertyValue (ConvertTo-FaisBool $s.UnsatSim) -Force
                                                                                                                $s | Add-Member -NotePropertyName 'UnsatFlightInMasterData' -NotePropertyValue (ConvertTo-FaisBool $s.UnsatFlight) -Force
                                                                                                }
                                                                                }
                                                                                $where = if ($saved) { 'and saved to MasterData' } else { 'for this run only (MasterData could not be saved; Export will write it)' }
                                                                                [void][System.Windows.Forms.MessageBox]::Show("Hooked events recorded for $($hooked.Count) student(s) $where.", "Success",
                                                                                                [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
                                                                }
                                                                else {
                                                                                [void][System.Windows.Forms.MessageBox]::Show("No hooked events were applied. Check the console for details.", "Nothing Updated",
                                                                                                [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                                                                }
                                                }
                                }
                                elseif ($UserChoice -eq "Incomplete") {
                                                $SelectedItems = Show-EventSelectionMenu -Schedule $Schedule -Title "Select Incomplete Events"
                                                if ($null -ne $SelectedItems) {
                                                                $updatedStudents = @(Process-IncompleteEvents -SelectedItems $SelectedItems -Students $Students -SoftWeights $SoftWeights -Instructors $Instructors)

                                                                # SimDebt, DiscontinuityScore and those events' tab cells, for the students changed by this selection
                                                                $simDebtByName = @{}
                                                                $discByName = @{}
                                                                foreach ($student in $updatedStudents) {
                                                                                if (-not [string]::IsNullOrWhiteSpace([string]$student.Name) -and $null -ne $student.SimDebt) {
                                                                                                $simDebtByName[([string]$student.Name).Trim()] = [double]$student.SimDebt
                                                                                }
                                                                                $disc = Get-OptionalProperty $student 'DiscontinuityScore' $null
                                                                                if (-not [string]::IsNullOrWhiteSpace([string]$student.Name) -and $null -ne $disc -and [string]$disc -ne '') {
                                                                                                $discByName[([string]$student.Name).Trim()] = [double]$disc
                                                                                }
                                                                }
                                                                $text = "No events changed (they were already incomplete). Check the console for details."
                                                                if ($updatedStudents.Count -gt 0) {
                                                                                $saved = Save-PreRunChanges -MasterDataPath $MasterDataPath -OutputPath $OutputPath -SimDebtByName $simDebtByName -DiscontinuityByName $discByName -TabStudents $updatedStudents -LockedPrompt $LockedPrompt
                                                                                $text = "Incomplete events processed. SimDebt, DiscontinuityScore and the students' tabs are saved."
                                                                                if (-not $saved) { $text = "Incomplete events processed for this run only (the files could not be saved; Export will write them)." }
                                                                }
                                                                [void][System.Windows.Forms.MessageBox]::Show($text, "Incomplete Events",
                                                                                [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
                                                }
                                }
                                elseif ($UserChoice -eq "Hold") {
                                                $holdByName = Show-HoldStatusMenu -Students $Students
                                                if ($null -ne $holdByName) {
                                                                $changes = Update-StudentHoldStatus -HoldByName $holdByName -Students $Students
                                                                $text = "No HOLD status changed."
                                                                if ($changes.Count -gt 0) {
                                                                                # OnHold = TRUE / FALSE in MasterData now
                                                                                $saved = Save-PreRunChanges -MasterDataPath $MasterDataPath -OutputPath $OutputPath -FlagsByName $changes -LockedPrompt $LockedPrompt
                                                                                if ($saved) {
                                                                                                foreach ($s in $Students) {
                                                                                                                if ($changes.ContainsKey(([string]$s.Name).Trim())) {
                                                                                                                                $s | Add-Member -NotePropertyName 'OnHoldInMasterData' -NotePropertyValue (ConvertTo-FaisBool $s.OnHold) -Force
                                                                                                                }
                                                                                                }
                                                                                }
                                                                                $where = if ($saved) { 'and saved to MasterData' } else { 'for this run only (MasterData could not be saved; Export will write it)' }
                                                                                $text = "HOLD status changed for $($changes.Count) student(s) $where."
                                                                }
                                                                [void][System.Windows.Forms.MessageBox]::Show($text, "HOLD Status",
                                                                                [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
                                                }
                                }
                                elseif ($UserChoice -eq "Absence") {
                                                $text = 'Add Student Absence is on the puck board: open it and use the button there.'
                                                if ($null -ne $AddAbsence) {
                                                                try { $text = [string](& $AddAbsence $LockedPrompt) }
                                                                catch {
                                                                                $text = "The Add Student Absence window could not open: $($_.Exception.Message). It is also on the puck board."
                                                                                Write-Host $text -ForegroundColor Yellow
                                                                }
                                                }
                                                if ($text) {
                                                                [void][System.Windows.Forms.MessageBox]::Show($text, "Add Student Absence",
                                                                                [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
                                                }
                                }
                                elseif ($UserChoice -eq "AddStudents") {
                                                $text = 'Add Students is on the puck board: open it and use the button there.'
                                                $warn = $false
                                                if ($null -ne $AddStudents) {
                                                                try {
                                                                                $done = & $AddStudents $LockedPrompt
                                                                                $text = ''
                                                                                if ($null -ne $done) {
                                                                                                $text = [string]$done.Text
                                                                                                $warn = [bool]$done.Warn
                                                                                                if (@($done.Students).Count -gt 0) { $Students = @($Students) + @($done.Students) }
                                                                                }
                                                                }
                                                                catch {
                                                                                $text = "Add Students could not finish: $($_.Exception.Message). It is also on the puck board."
                                                                                $warn = $true
                                                                                Write-Host $text -ForegroundColor Yellow
                                                                }
                                                }
                                                if ($text) {
                                                                $icon = if ($warn) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
                                                                [void][System.Windows.Forms.MessageBox]::Show($text, "Add Students", [System.Windows.Forms.MessageBoxButtons]::OK, $icon)
                                                }
                                }
                                elseif ($UserChoice -eq "Run") {
                                                return $true
                                }
                                else {
                                                Write-Host "Exiting Program..." -ForegroundColor Yellow
                                                return $false
                                }
                }
}
