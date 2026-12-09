# RUNME.ps1
# First-run setup for FAIS (was Create-FAISShortcut.ps1):
#   1. Copy the bundled ImportExcel folder into the current-user module path
#      so FAIS.ps1 can run Import-Module ImportExcel.
#   2. Leave MasterData.xlsx in this folder (next to RUNME.ps1 / FAIS.ps1).
#      FAIS.ps1 reads it from here. A previous RUNME that moved it one folder
#      up will move it back.
#   3. Build Windows shortcuts (hidden PowerShell, no Notepad):
#        FAIS.lnk             -> powershell.exe -WindowStyle Hidden -File FAIS.ps1
#        MasterData.lnk       -> MasterData.xlsx in this folder
#        OutputSchedule.lnk   -> OutputSchedule.xlsx in this folder
#        RUNME.lnk / RUNME.cmd -> powershell.exe -File RUNME.ps1 (this folder)
#   4. Add students: Upload Big Boards (one or more files: everyone on them goes
#      in the names box, written Last, First) and / or paste student names
#      (Last, First). Writes them onto:
#        MasterData Students     (SPName / IsCAP / IsInternational, current columns)
#        String Tracker          (StudentName column - OutputSchedule.xlsx first,
#                                 then MasterData.xlsx if that is where the sheet is)
#      Asks if anyone is CAP or International, and creates a syllabus tab per new
#      student in OutputSchedule.xlsx (same layout as the tabs already there):
#      blank for a pasted name; for a student from a Big Board, with their
#      progress on it (each event they have an entry for is complete, with its
#      IP and date) and their SimDebt from those events. OutputSchedule.xlsx is
#      made if it is not there yet and a Big Board student needs a tab.
#      Existing String Tracker names are not duplicated.
#
# Put FAISlogo.ico in:
#   <this folder>\App Icons\FAISlogo.ico
# which is FAIS\App Icons when this folder is the FAIS application folder.
#
# Put the ImportExcel module folder in:
#   <this folder>\ImportExcel
# so this script can copy it to:
#   <Documents>\WindowsPowerShell\Modules\ImportExcel
# That is the CurrentUser module path for Windows PowerShell 5.1 - the same
# place Install-Module ImportExcel -Scope CurrentUser would put it.
#
# Documents (and therefore the module path) includes a DOD ID folder. On this
# machine that folder is 1595161645A. On another computer it is the profile
# folder two levels up from this script:
#   C:\Users\<DoDID>\Desktop\FAIS9.1  ->  C:\Users\<DoDID>
# That folder name is used as-is (do not append A; the trailing A is already
# there when the profile requires it). RUNME 1:1 swaps that one folder. The
# rest of the path is unchanged. No DOD ID popup.
#
# At first run RUNME opens a folder picker starting at C:\Users\<DoDID>\ and
# stores the chosen path in $global:teamsLocation. A global variable ends when
# this PowerShell window closes, so the path is also saved to
#   <this folder>\TeamsLocation.txt   (one line: the folder)
# FAIS.ps1 reads that file at startup and writes ATIS.xlsx into that folder.
# Cancel keeps the folder saved last time. No file (or the folder cannot be
# found when FAIS runs): ATIS.xlsx goes to the Desktop, as before.
#
# MasterData.xlsx stays next to this script. FAIS.ps1 looks there first:
#   Join-Path $PSScriptRoot "MasterData.xlsx"
# then falls back to one folder up if a copy was left there by an older RUNME.
#
# OutputSchedule.xlsx stays next to this script. A Desktop shortcut
# (OutputSchedule.lnk) opens that workbook - the file is not copied to the
# Desktop. Older RUNME copies on the Desktop are moved back here if this
# folder does not already have one (never overwrite a live local workbook).
#
# Run this script from the FAIS folder (the same folder as FAIS.ps1).
#
# Windows binds the Open verb for .ps1/.psm1 to notepad.exe. Double-clicking
# a script NEVER runs it - it opens Notepad. That is by design (and STIG).
# Do not change the file association.
#
# How to run this file:
#   Right-click RUNME.ps1 -> Run with PowerShell
#   or double-click RUNME.cmd / RUNME.lnk (this script writes both)
#   or:
#     powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File .\RUNME.ps1
#
# This script never Start-Process / Invoke-Item / ShellExecute a .ps1 or .psm1.
# It never launches FAIS.ps1 (only writes FAIS.lnk). It never imports the
# FAIS Modules\*.psm1 files (Add Students is fully inlined below).
#
# Optional:
#   .\RUNME.ps1 -StartMenu
#   .\RUNME.ps1 -Path 'D:\Shortcuts' -Name 'FAIS'
#   .\RUNME.ps1 -SkipAddStudents

#Requires -Version 5.1
[CmdletBinding()]
param (
    # Folder the .lnk file is written to. Default: the current user's Desktop.
    [string]$Path,

    # Shortcut file name without extension for the FAIS launcher. Default: FAIS
    [string]$Name = 'FAIS',

    # Also write a copy of the FAIS launcher to the current user's Start Menu Programs folder.
    [switch]$StartMenu,

    # Setup only: skip the Add Students dialogs (Big Boards / names, CAP / International).
    [switch]$SkipAddStudents
)

$ErrorActionPreference = 'Stop'

if ($env:OS -ne 'Windows_NT') {
    Write-Host 'This script creates a Windows .lnk shortcut and must be run on Windows.' -ForegroundColor Red
    return
}

# Hide the console so the terminal is not sitting on screen. WinForms dialogs
# still show. Never Start-Process a .ps1/.psm1 - that opens Notepad.
function Hide-RunmeConsole {
    try {
        if (-not ('FAIS.RunmeNative' -as [type])) {
            Add-Type -Namespace FAIS -Name RunmeNative -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("kernel32.dll")]
public static extern System.IntPtr GetConsoleWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool ShowWindow(System.IntPtr hWnd, int nCmdShow);
"@
        }
        $hwnd = [FAIS.RunmeNative]::GetConsoleWindow()
        if ($hwnd -ne [IntPtr]::Zero) {
            # 0 = SW_HIDE, 6 = SW_MINIMIZE. Hide so it is not visible.
            [void][FAIS.RunmeNative]::ShowWindow($hwnd, 0)
        }
        try { [Console]::Title = 'FAIS' } catch { }
    }
    catch { }
}

function Get-RunmePowerShellExe {
    $exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (Test-Path -LiteralPath $exe) { return $exe }
    return (Get-Process -Id $PID).Path
}

function Test-RunmeIsScriptPath {
    param ([string]$FilePath)
    if ([string]::IsNullOrWhiteSpace($FilePath)) { return $false }
    return ($FilePath -match '\.(ps1|psm1|psd1)$')
}

function Show-RunmeError {
    param ([string]$Message, [string]$Title = 'RUNME')
    Write-Host $Message -ForegroundColor Red
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
        [void][System.Windows.Forms.MessageBox]::Show(
            $Message, $Title,
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    }
    catch { }
}

# DOD ID folder currently baked into the ImportExcel destination path.
# 1:1 swap this folder name only; everything else in the path stays the same.
$script:RunmeCurrentDodFolder = '1595161645A'

# Process-wide Teams folder the user picks at first run (C:\Users\<DoDID>\...).
$global:teamsLocation = $null

# Script runs from C:\Users\<DoDID>\Desktop\FAIS9.1. Two levels up is
# C:\Users\<DoDID>. Use that profile path as-is (do not append A).
function Get-RunmeUserProfileTwoLevelsUp {
    $here = $PSScriptRoot
    if ([string]::IsNullOrWhiteSpace($here)) {
        if (-not [string]::IsNullOrWhiteSpace($PSCommandPath)) {
            $here = Split-Path -Parent $PSCommandPath
        }
        else {
            $here = (Get-Location).ProviderPath
        }
    }

    $twoUp = $here
    for ($i = 0; $i -lt 2; $i++) {
        $parent = Split-Path -Parent $twoUp
        if ([string]::IsNullOrWhiteSpace($parent)) { break }
        $twoUp = $parent
    }

    if ([string]::IsNullOrWhiteSpace($twoUp) -or -not (Test-Path -LiteralPath $twoUp)) {
        $fallback = $env:USERPROFILE
        if (-not [string]::IsNullOrWhiteSpace($fallback) -and (Test-Path -LiteralPath $fallback)) {
            return $fallback
        }
    }
    return $twoUp
}

function Get-RunmeDodFolderNameFromProfile {
    param ([string]$UserProfilePath)

    if ([string]::IsNullOrWhiteSpace($UserProfilePath)) { return $null }
    return (Split-Path -Leaf $UserProfilePath.TrimEnd('\', '/'))
}

# Replace one path segment. Drive, separators, and every other folder stay put.
function Convert-RunmePathFolderName {
    param (
        [Parameter(Mandatory)] [string]$Path,
        [Parameter(Mandatory)] [string]$OldFolder,
        [Parameter(Mandatory)] [string]$NewFolder
    )

    if ([string]::IsNullOrWhiteSpace($Path)) { return $Path }
    if ([string]::Equals($OldFolder, $NewFolder, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $Path
    }

    $root = [System.IO.Path]::GetPathRoot($Path)
    if ([string]::IsNullOrEmpty($root)) { $root = '' }
    $relative = $Path
    if ($root.Length -gt 0 -and $Path.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
        $relative = $Path.Substring($root.Length)
    }

    $parts = New-Object System.Collections.Generic.List[string]
    $exactHits = 0
    foreach ($p in ($relative -split '[\\/]')) {
        if ($p -eq '') { continue }
        if ([string]::Equals($p, $OldFolder, [System.StringComparison]::OrdinalIgnoreCase)) {
            $parts.Add($NewFolder)
            $exactHits++
        }
        else {
            $parts.Add($p)
        }
    }

    # Other computer: the DOD ID folder is already a different <digits> or
    # <digits>A. Still 1:1 swap that one folder; nothing else in the path changes.
    if ($exactHits -eq 0 -and $NewFolder -match '^\d{10}A?$') {
        for ($i = 0; $i -lt $parts.Count; $i++) {
            if ($parts[$i] -match '^\d{10}A?$') {
                $parts[$i] = $NewFolder
                break
            }
        }
    }

    $joined = ($parts -join '\')
    if ($root -eq '') { return $joined }
    if ($joined -eq '') { return ($root.TrimEnd('\') + '\') }
    return (Join-Path $root.TrimEnd('\') $joined)
}

# Folder picker starting at C:\Users\<DoDID>\. The chosen path is copied to
# $global:teamsLocation. Returns that path, or $null if the user cancels.
# -CurrentLocation (the folder saved last time) is shown in the picker so
# the user knows Cancel keeps it.
function Show-RunmeTeamsFolderDialog {
    param ([string]$InitialDirectory, [string]$CurrentLocation)

    $selected = $null
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        [System.Windows.Forms.Application]::EnableVisualStyles()
    }
    catch {
        $global:teamsLocation = $null
        return $null
    }

    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = 'Select the Teams folder FAIS saves ATIS.xlsx to'
    if (-not [string]::IsNullOrWhiteSpace($CurrentLocation)) {
        $dialog.Description += "`nNow: $CurrentLocation (Cancel keeps it)"
    }
    $dialog.ShowNewFolderButton = $true
    if (-not [string]::IsNullOrWhiteSpace($InitialDirectory) -and (Test-Path -LiteralPath $InitialDirectory)) {
        $dialog.SelectedPath = $InitialDirectory
    }

    # Hidden owner so the picker is TopMost while the RUNME console is hidden.
    $owner = New-Object System.Windows.Forms.Form
    $owner.Text = 'FAIS'
    $owner.TopMost = $true
    $owner.ShowInTaskbar = $false
    $owner.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
    $owner.StartPosition = 'CenterScreen'
    $owner.Size = New-Object System.Drawing.Size(1, 1)
    $owner.Opacity = 0

    try {
        [void]$owner.Show()
        $result = $dialog.ShowDialog($owner)
        if ($result -eq [System.Windows.Forms.DialogResult]::OK -and -not [string]::IsNullOrWhiteSpace($dialog.SelectedPath)) {
            $selected = $dialog.SelectedPath
        }
    }
    finally {
        try { $owner.Close() } catch { }
        $owner.Dispose()
        $dialog.Dispose()
    }

    $global:teamsLocation = $selected
    return $selected
}

# TeamsLocation.txt (next to RUNME.ps1 / FAIS.ps1) carries $global:teamsLocation
# over to FAIS.ps1, which runs in its own PowerShell process later. One line:
# the folder. FAIS.ps1 reads it the same way (first non-blank line, quotes
# stripped, so a hand-edited "Copy as path" line works too).
function Read-RunmeTeamsLocation {
    param ([string]$FilePath)

    if ([string]::IsNullOrWhiteSpace($FilePath) -or -not (Test-Path -LiteralPath $FilePath -PathType Leaf)) { return $null }
    try {
        foreach ($line in [System.IO.File]::ReadAllLines($FilePath)) {
            $folder = $line.Trim().Trim('"').Trim()
            if ($folder -ne '') { return $folder }
        }
    }
    catch { }
    return $null
}

function Save-RunmeTeamsLocation {
    param (
        [Parameter(Mandatory)] [string]$FilePath,
        [Parameter(Mandatory)] [string]$Location
    )

    # UTF-8 without a BOM, so any folder name survives the round trip.
    [System.IO.File]::WriteAllText($FilePath, $Location.Trim(), (New-Object System.Text.UTF8Encoding($false)))
}

# CreateProcess (UseShellExecute = $false). File associations are never
# consulted, so a .ps1/.psm1 cannot open in Notepad. FileName must be an
# .exe - never a script. ArgumentList is ONE string (PS 5.1 array quoting
# is broken and can drop -File, after which the path is ShellExecute'd).
function Start-RunmePowerShellFile {
    param (
        [Parameter(Mandatory)] [string]$ScriptPath,
        [string]$ArgumentLine = '',
        [string]$WorkingDirectory
    )

    if (-not (Test-Path -LiteralPath $ScriptPath)) {
        throw "Script not found: $ScriptPath"
    }
    $exe = Get-RunmePowerShellExe
    if (Test-RunmeIsScriptPath $exe) {
        throw "Refusing to launch a script path as the host executable: $exe"
    }

    $argLine = "-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ScriptPath`""
    if (-not [string]::IsNullOrWhiteSpace($ArgumentLine)) {
        $argLine = "$argLine $ArgumentLine"
    }

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName         = $exe
    $psi.Arguments        = $argLine
    $psi.UseShellExecute  = $false
    $psi.CreateNoWindow   = $true
    $psi.WindowStyle      = [System.Diagnostics.ProcessWindowStyle]::Hidden
    if (-not [string]::IsNullOrWhiteSpace($WorkingDirectory) -and (Test-Path -LiteralPath $WorkingDirectory)) {
        $psi.WorkingDirectory = $WorkingDirectory
    }
    [void][System.Diagnostics.Process]::Start($psi)
}

function Get-RunmeStaRelaunchArgs {
    # Read script-scope param() values. $PSBoundParameters inside this
    # function is empty (it is this function's own bound set).
    $extra = ''
    if (-not [string]::IsNullOrWhiteSpace($Path)) {
        $extra += " -Path `"$Path`""
    }
    if (-not [string]::IsNullOrWhiteSpace($Name) -and $Name -ne 'FAIS') {
        $extra += " -Name `"$Name`""
    }
    if ($StartMenu)       { $extra += ' -StartMenu' }
    if ($SkipAddStudents) { $extra += ' -SkipAddStudents' }
    return $extra.Trim()
}

function Write-RunmeCmdLauncher {
    param ([Parameter(Mandatory)] [string]$Folder)
    $cmdPath = Join-Path $Folder 'RUNME.cmd'
    $lines = @(
        '@echo off'
        'setlocal'
        'REM Double-click THIS file. Double-clicking RUNME.ps1 opens Notepad.'
        'set "HERE=%~dp0"'
        'set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"'
        'if not exist "%PS%" set "PS=powershell.exe"'
        'start "" "%PS%" -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%HERE%RUNME.ps1" %*'
    )
    Set-Content -LiteralPath $cmdPath -Value $lines -Encoding ASCII -Force
}

# WinForms (paste-names / CAP dialogs) and the FAIS shortcut both want STA.
# "Run with PowerShell" starts MTA. Restart via CreateProcess in a hidden
# window; do not Start-Process the .ps1 itself (that is Notepad).
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    Hide-RunmeConsole
    $here = $PSScriptRoot
    if ([string]::IsNullOrWhiteSpace($here)) { $here = Split-Path -Parent $PSCommandPath }
    try {
        Start-RunmePowerShellFile -ScriptPath $PSCommandPath -ArgumentLine (Get-RunmeStaRelaunchArgs) -WorkingDirectory $here
    }
    catch {
        Show-RunmeError "Could not restart RUNME.ps1 in STA:`n$($_.Exception.Message)`n`nRight-click RUNME.ps1 -> Run with PowerShell.`nDo not double-click RUNME.ps1 (Windows opens it in Notepad)."
    }
    return
}

Hide-RunmeConsole

# --- Resolve FAIS.ps1 and the icon (FAIS\App Icons\FAISlogo.ico) ---
$faisRoot   = $PSScriptRoot
$faisScript = Join-Path $faisRoot 'FAIS.ps1'
$iconPath   = Join-Path $faisRoot 'App Icons\FAISlogo.ico'

if (-not (Test-Path -LiteralPath $faisScript)) {
    Show-RunmeError "FAIS.ps1 was not found at $faisScript.`nRun this script from the FAIS folder (the same folder as FAIS.ps1)."
    return
}

# MOTW on Modules\*.psm1 makes Import-Module throw on RemoteSigned. Unblock
# the tree we ship. This does not open files.
Get-ChildItem -LiteralPath $faisRoot -Recurse -Include *.ps1,*.psm1,*.psd1 -File -ErrorAction SilentlyContinue |
    Unblock-File -ErrorAction SilentlyContinue

# Double-clickable launcher next to this script. Explorer executes .cmd;
# the .cmd then starts powershell.exe -File (never the Open verb).
try { Write-RunmeCmdLauncher -Folder $faisRoot } catch { }

# --- Copy ImportExcel into the Windows PowerShell 5.1 CurrentUser module path ---
# Destination:
#   <My Documents>\WindowsPowerShell\Modules\ImportExcel
# The Documents path contains a DOD ID folder (currently 1595161645A). On
# another computer that folder is two levels up from this script
# (C:\Users\<DoDID>\Desktop\FAIS9.1 -> C:\Users\<DoDID>). Use that folder
# name as-is - do not prompt, do not append A. 1:1 swap that folder only;
# the rest of the path stays the same.
# PowerShell looks there automatically, so FAIS.ps1's
#   Import-Module ImportExcel
# succeeds without Install-Module (which many DoD machines block).
$importExcelSrc     = Join-Path $faisRoot 'ImportExcel'
$documentsPath      = [Environment]::GetFolderPath('MyDocuments')
$userProfilePath    = Get-RunmeUserProfileTwoLevelsUp
$detectedDodFolder  = Get-RunmeDodFolderNameFromProfile $userProfilePath
if (-not [string]::IsNullOrWhiteSpace($detectedDodFolder)) {
    $documentsPath = Convert-RunmePathFolderName -Path $documentsPath -OldFolder $script:RunmeCurrentDodFolder -NewFolder $detectedDodFolder
}

# Folder picker at C:\Users\<DoDID>\. Chosen path -> $global:teamsLocation,
# then saved to TeamsLocation.txt so FAIS.ps1 writes ATIS.xlsx there.
# Cancel keeps whatever folder was saved last time.
$teamsLocationFile  = Join-Path $faisRoot 'TeamsLocation.txt'
$savedTeamsLocation = Read-RunmeTeamsLocation -FilePath $teamsLocationFile
[void](Show-RunmeTeamsFolderDialog -InitialDirectory $userProfilePath -CurrentLocation $savedTeamsLocation)
if (-not [string]::IsNullOrWhiteSpace($global:teamsLocation)) {
    try {
        Save-RunmeTeamsLocation -FilePath $teamsLocationFile -Location $global:teamsLocation
    }
    catch {
        Show-RunmeError "The Teams folder could not be saved to $teamsLocationFile`n$($_.Exception.Message)`n`nFAIS will keep writing ATIS.xlsx where it did before."
    }
}
else {
    $global:teamsLocation = $savedTeamsLocation
}

$userModulesPath    = Join-Path $documentsPath 'WindowsPowerShell\Modules'
$importExcelDest    = Join-Path $userModulesPath 'ImportExcel'

if (Test-Path -LiteralPath $importExcelSrc) {
    if (-not (Test-Path -LiteralPath $userModulesPath)) {
        New-Item -ItemType Directory -Path $userModulesPath -Force | Out-Null
    }
    Copy-Item -LiteralPath $importExcelSrc -Destination $userModulesPath -Recurse -Force
    Get-ChildItem -LiteralPath $importExcelDest -Recurse -File -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue
}

# --- Keep MasterData.xlsx next to RUNME.ps1 (do not move it one folder up) ---
$localMasterData  = Join-Path $faisRoot 'MasterData.xlsx'
$parentFolder     = Split-Path $faisRoot -Parent
$parentMasterData = Join-Path $parentFolder 'MasterData.xlsx'

# Older RUNME moved the workbook to the parent. Put it back next to this script
# unless a copy is already here (never overwrite a live local workbook).
if (-not (Test-Path -LiteralPath $localMasterData) -and (Test-Path -LiteralPath $parentMasterData)) {
    Move-Item -LiteralPath $parentMasterData -Destination $localMasterData
}

if (-not (Test-Path -LiteralPath $localMasterData)) {
    Write-Host "MasterData.xlsx was not found next to RUNME.ps1: $localMasterData" -ForegroundColor Yellow
}

# --- Keep OutputSchedule.xlsx next to RUNME.ps1 (do not copy it to the Desktop) ---
$localOutput   = Join-Path $faisRoot 'OutputSchedule.xlsx'
$desktopPath   = [Environment]::GetFolderPath('Desktop')
$desktopOutput = Join-Path $desktopPath 'OutputSchedule.xlsx'

# Older RUNME copied the workbook to the Desktop. Put it back next to this
# script unless a copy is already here (never overwrite a live local workbook).
if (-not (Test-Path -LiteralPath $localOutput) -and (Test-Path -LiteralPath $desktopOutput)) {
    Move-Item -LiteralPath $desktopOutput -Destination $localOutput
}

if (-not (Test-Path -LiteralPath $localOutput)) {
    Write-Host "OutputSchedule.xlsx was not found next to RUNME.ps1: $localOutput" -ForegroundColor Yellow
}

$powershell = Get-RunmePowerShellExe
if (-not (Test-Path -LiteralPath $powershell)) {
    Show-RunmeError "Windows PowerShell 5.1 was not found at $powershell"
    return
}

# Launch FAIS.ps1 through powershell.exe (never the .ps1 itself - that opens
# Notepad). -WindowStyle Hidden keeps the terminal off screen; WPF/WinForms still show.
$arguments = "-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$faisScript`""

if (-not $Path) {
    $Path = [Environment]::GetFolderPath('Desktop')
}
if (-not (Test-Path -LiteralPath $Path)) {
    New-Item -ItemType Directory -Path $Path -Force | Out-Null
}

$destinations = @(Join-Path $Path "$Name.lnk")
if ($StartMenu) {
    $programs = Join-Path ([Environment]::GetFolderPath('StartMenu')) 'Programs'
    if (-not (Test-Path -LiteralPath $programs)) {
        New-Item -ItemType Directory -Path $programs -Force | Out-Null
    }
    $destinations += Join-Path $programs "$Name.lnk"
}

$iconOk = Test-Path -LiteralPath $iconPath

$shell = New-Object -ComObject WScript.Shell
try {
    foreach ($lnkPath in $destinations) {
        $shortcut = $shell.CreateShortcut($lnkPath)
        $shortcut.TargetPath       = $powershell
        $shortcut.Arguments        = $arguments
        $shortcut.WorkingDirectory = $faisRoot
        $shortcut.WindowStyle      = 7   # 7 = Minimized (console not visible)
        $shortcut.Description      = 'FAIS - Flight scheduler (puck board)'
        if ($iconOk) {
            $shortcut.IconLocation = "$iconPath,0"
        }
        $shortcut.Save()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shortcut)
    }

    # Same-folder RUNME.lnk so double-click does not hit notepad.exe %1.
    $runmeLnk  = Join-Path $faisRoot 'RUNME.lnk'
    $runmeArgs = "-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSCommandPath`""
    $runmeSc   = $shell.CreateShortcut($runmeLnk)
    $runmeSc.TargetPath       = $powershell
    $runmeSc.Arguments        = $runmeArgs
    $runmeSc.WorkingDirectory = $faisRoot
    $runmeSc.WindowStyle      = 7
    $runmeSc.Description      = 'FAIS first-run setup. Right-click RUNME.ps1 -> Run with PowerShell also works.'
    if ($iconOk) { $runmeSc.IconLocation = "$iconPath,0" }
    $runmeSc.Save()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($runmeSc)

    # Desktop (or -Path) shortcut that opens MasterData.xlsx in this folder.
    if (Test-Path -LiteralPath $localMasterData) {
        $mdLnkPath = Join-Path $Path 'MasterData.lnk'
        $mdShortcut = $shell.CreateShortcut($mdLnkPath)
        $mdShortcut.TargetPath       = $localMasterData
        $mdShortcut.WorkingDirectory = $faisRoot
        $mdShortcut.WindowStyle      = 1
        $mdShortcut.Description      = 'FAIS MasterData.xlsx'
        $mdShortcut.Save()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mdShortcut)
        if ($StartMenu) {
            $mdStart = Join-Path $programs 'MasterData.lnk'
            $mdShortcut2 = $shell.CreateShortcut($mdStart)
            $mdShortcut2.TargetPath       = $localMasterData
            $mdShortcut2.WorkingDirectory = $faisRoot
            $mdShortcut2.WindowStyle      = 1
            $mdShortcut2.Description      = 'FAIS MasterData.xlsx'
            $mdShortcut2.Save()
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mdShortcut2)
        }
    }

    # Desktop (or -Path) shortcut that opens OutputSchedule.xlsx in this folder.
    if (Test-Path -LiteralPath $localOutput) {
        $osLnkPath = Join-Path $Path 'OutputSchedule.lnk'
        $osShortcut = $shell.CreateShortcut($osLnkPath)
        $osShortcut.TargetPath       = $localOutput
        $osShortcut.WorkingDirectory = $faisRoot
        $osShortcut.WindowStyle      = 1
        $osShortcut.Description      = 'FAIS OutputSchedule.xlsx'
        $osShortcut.Save()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($osShortcut)
        if ($StartMenu) {
            $osStart = Join-Path $programs 'OutputSchedule.lnk'
            $osShortcut2 = $shell.CreateShortcut($osStart)
            $osShortcut2.TargetPath       = $localOutput
            $osShortcut2.WorkingDirectory = $faisRoot
            $osShortcut2.WindowStyle      = 1
            $osShortcut2.Description      = 'FAIS OutputSchedule.xlsx'
            $osShortcut2.Save()
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($osShortcut2)
        }
    }

    # Repair leftover .lnk files whose TargetPath is a .ps1/.psm1 (Open = Notepad).
    $lnkDirs = @($faisRoot, $Path)
    if ($StartMenu -and $programs) { $lnkDirs += $programs }
    foreach ($dir in ($lnkDirs | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        Get-ChildItem -LiteralPath $dir -Filter '*.lnk' -File -ErrorAction SilentlyContinue | ForEach-Object {
            $fix = $null
            try {
                $fix = $shell.CreateShortcut($_.FullName)
                if (-not (Test-RunmeIsScriptPath $fix.TargetPath)) { return }
                $scriptToRun = $fix.TargetPath
                $fix.TargetPath = $powershell
                if ([string]::IsNullOrWhiteSpace($fix.Arguments) -or $fix.Arguments -notmatch '-File') {
                    $fix.Arguments = "-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$scriptToRun`""
                }
                $fix.Save()
            }
            catch { }
            finally {
                if ($null -ne $fix) {
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($fix)
                }
            }
        }
    }
}
finally {
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

# --- Add students: Big Boards and / or Last, First, CAP / International, write Excel ---
# Parser, Big Board reader, Students-sheet write, String Tracker StudentName
# write, and syllabus tabs live in THIS script so a stale PowerShell 5.1 module
# export list cannot break Add Students. FAIS Modules\*.psm1 are NOT imported here.
# Loading DataManipulation.psm1, DataUpload.psm1, and PreRunMenu.psm1 was
# opening those three files in Notepad (Open verb / ShellExecute).
if ($SkipAddStudents) {
    return
}

function Initialize-RunmeWinForms {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()
}

function ConvertTo-RunmeBool {
    param ($Value, [bool]$Default = $false)

    if ($null -eq $Value) { return $Default }
    if ($Value -is [bool]) { return $Value }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) { return ($Value -ne 0) }

    $text = ([string]$Value).Trim().ToLowerInvariant()
    if ($text -eq '') { return $Default }
    if ($text -in @('true', 'yes', 'y', '1', 'x', '-1')) { return $true }
    if ($text -in @('false', 'no', 'n', '0')) { return $false }
    return $Default
}

# "Last, First" with one space after the comma, extra spaces squeezed out.
function ConvertTo-RunmeStudentDisplayName {
    param ([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $clean = ($Text.Trim() -replace '\xA0', ' ' -replace '\s+', ' ')
    $comma = $clean.IndexOf(',')
    if ($comma -lt 0) { return $clean }
    $last = $clean.Substring(0, $comma).Trim()
    $first = $clean.Substring($comma + 1).Trim()
    if ($last -eq '' -or $first -eq '') { return $clean }
    return "$last, $first"
}

function Test-RunmeStudentSheetName {
    param ([string]$Name)

    if ([string]::IsNullOrWhiteSpace($Name)) { return $false }
    if ($Name.Length -gt 31) { return $false }
    if ($Name -match '[\[\]\*\?/\\:]') { return $false }
    return $true
}

# Paste box -> unique "Last, First" names. Blank lines are skipped.
# Names with no comma, an empty last/first, or a duplicate are listed in Errors;
# they are not in Names.
function ConvertTo-RunmePastedStudentNames {
    param ([string]$Text)

    $names = New-Object System.Collections.Generic.List[string]
    $errors = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    if ([string]::IsNullOrWhiteSpace($Text)) {
        return [PSCustomObject]@{ Names = @(); Errors = @() }
    }

    $lines = @($Text -replace "`r", '' -split "`n")
    $lineNo = 0
    foreach ($raw in $lines) {
        $lineNo++
        $trimmed = if ($null -eq $raw) { '' } else { $raw.Trim() }
        if ($trimmed -eq '') { continue }

        $comma = $trimmed.IndexOf(',')
        if ($comma -lt 0) {
            $errors.Add("Line ${lineNo}: '$trimmed' is not 'Last, First' (missing comma).")
            continue
        }
        $last = $trimmed.Substring(0, $comma).Trim()
        $first = $trimmed.Substring($comma + 1).Trim()
        if ($last -eq '' -or $first -eq '') {
            $errors.Add("Line ${lineNo}: '$trimmed' is not 'Last, First' (blank last or first name).")
            continue
        }
        $display = ConvertTo-RunmeStudentDisplayName $trimmed
        $key = $display.ToLowerInvariant()
        if ($seen.ContainsKey($key)) {
            $errors.Add("Line ${lineNo}: '$display' is listed more than once; the first copy is kept.")
            continue
        }
        $seen[$key] = $true
        $names.Add($display)
    }

    return [PSCustomObject]@{
        Names  = $names.ToArray()
        Errors = $errors.ToArray()
    }
}

function Test-RunmeFileWritable {
    param ([string]$FilePath)

    if ([string]::IsNullOrWhiteSpace($FilePath)) { return $true }
    if (-not (Test-Path -LiteralPath $FilePath)) { return $true }
    try {
        $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $fs.Close()
        $fs.Dispose()
        return $true
    }
    catch {
        return $false
    }
}

# --- Big Boards: everyone on them, as new students who start with their progress ---
# The same reading and name matching as FAIS's Update Syllabi and Add Students
# (Modules\SyllabusImport.psm1), kept here so RUNME runs without the modules.
# A Big Board has a heading row with a Student Name column followed by the events,
# each over its own columns (date, status, grade, IP). A student's entry for an
# event is anything in its columns: its first cell, a date, is the event's ETD and
# its last name-like text the IP. Names on it are First Last ("Casey B. Quill").

# Words that are never part of a name: ranks, titles and suffixes
$script:RunmeNameDropWords = @('2d', '2nd', '1st', '2lt', '1lt', 'lt', 'ltc', 'col', 'capt', 'cpt', 'maj', 'ltjg', 'lcdr', 'cdr', 'civ',
    'mr', 'mrs', 'ms', 'dr', 'usaf', 'usn', 'usmc', 'ret', 'jr', 'sr', 'ii', 'iii', 'iv')
# Words kept after the first names when a name is written Last, First ("Quill, Cy Jr.")
$script:RunmeNameSuffixWords = @('jr', 'sr', 'ii', 'iii', 'iv')
# Little words that belong to the last name after them ("Ana De La Cruz" is "De La Cruz, Ana")
$script:RunmeNameParticles = @('da', 'de', 'del', 'della', 'der', 'di', 'du', 'la', 'le', 'van', 'von', 'st')
# How two names match, best first. Reversed: one of them was read last name first, with no comma.
$script:RunmeNameMatchKinds = @('Exact', 'Given', 'LastOnly', 'ReversedExact', 'ReversedGiven')

function ConvertTo-RunmeCellText {
    param ($Value)

    if ($null -eq $Value) { return '' }
    if ($Value -is [double] -and $Value -eq [math]::Floor($Value) -and [math]::Abs($Value) -lt 1e9) { return ([long]$Value).ToString() }
    return ([string]$Value).Trim()
}

function ConvertTo-RunmeNumber {
    param ($Value)

    if ($null -eq $Value) { return 0.0 }
    if ($Value -is [double] -or $Value -is [int] -or $Value -is [long] -or $Value -is [decimal]) { return [double]$Value }
    $num = 0.0
    if ([double]::TryParse(([string]$Value).Trim(), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num)) { return $num }
    return 0.0
}

# A Big Board date cell as [datetime], or $null: "07-24-2026-1500" (the board's own),
# a real date, an Excel serial, or a date written out ("7/24/2026 15:00")
function ConvertTo-RunmeBoardDate {
    param ($Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [datetime]) {
        if ($Value.Year -ge 1950) { return $Value }
        return $null
    }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    if ($Value -is [double] -or $Value -is [int] -or $Value -is [long] -or $Value -is [decimal]) {
        $serial = [double]$Value
        if ($serial -ge 20000 -and $serial -lt 2958466) { return [datetime]::FromOADate($serial) }
        return $null
    }
    $text = ([string]$Value).Trim()
    $dt = [datetime]::MinValue
    if ($text -match '^\d{1,2}-\d{1,2}-\d{4}-\d{4}$') {
        if ([datetime]::TryParseExact($text, 'M-d-yyyy-HHmm', $inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt }
        return $null
    }
    $num = 0.0
    if ($text -match '^\d+(\.\d+)?$') {
        if ([double]::TryParse($text, [System.Globalization.NumberStyles]::Float, $inv, [ref]$num) -and $num -ge 20000 -and $num -lt 2958466) { return [datetime]::FromOADate($num) }
        return $null
    }
    if ($text -match '\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}' -and [datetime]::TryParse($text, [System.Globalization.CultureInfo]::CurrentCulture, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt }
    return $null
}

# The IP in a Big Board entry: its last text that is not a status (Complete), a grade
# (G, E, U) or a number
function Get-RunmeBoardInstructor {
    param ([string[]]$Texts = @())

    for ($i = $Texts.Count - 1; $i -ge 0; $i--) {
        $t = $Texts[$i]
        if ($t -match '^[A-Za-z]{1,2}$' -or $t -match '^(?i)((in)?completed?|inc|exec|cnx|sched(uled)?)$') { continue }
        if ($t -notmatch '[A-Za-z]{2}') { continue }
        return $t
    }
    return ''
}

# One Big Board file: {Title; Facts; People; Error}. Each fact is an event a student has
# an entry for: {Student (as the board has them); Mission; ETD ([datetime] or $null);
# Instructor}. It is read even while Excel has it open (the last saved copy).
function Read-RunmeBigBoard {
    param ([string]$Path)

    $fileName = [System.IO.Path]::GetFileName([string]$Path)
    $out = [PSCustomObject]@{ Title = ''; Facts = @(); People = @(); Error = '' }
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) {
        $out.Error = "$Path was not found."
        return $out
    }

    $stream = $null
    $pkg = $null
    try {
        try {
            $stream = New-Object System.IO.FileStream -ArgumentList $Path, 'Open', 'Read', 'ReadWrite'
            $pkg = New-Object OfficeOpenXml.ExcelPackage
            $pkg.Load($stream)
        }
        catch {
            $out.Error = "Could not open $fileName ($($_.Exception.Message)). Pick the .xlsx file."
            return $out
        }

        foreach ($ws in @($pkg.Workbook.Worksheets)) {
            if ($null -eq $ws.Dimension) { continue }
            $lastRow = [int]$ws.Dimension.End.Row
            $lastCol = [int]$ws.Dimension.End.Column
            $block = $ws.Cells[1, 1, $lastRow, $lastCol].Value
            if (-not ($block -is [System.Array] -and $block.Rank -eq 2)) { continue }

            # The heading row (in the first 20): Student Name, then at least 3 event codes
            $headRow = -1
            $studentCol = -1
            $events = $null
            $scanTo = [math]::Min(20, $lastRow)
            for ($r = 0; $r -lt $scanTo -and $headRow -lt 0; $r++) {
                $sc = -1
                for ($c = 0; $c -lt $lastCol; $c++) {
                    $v = $block[$r, $c]
                    if ($null -eq $v) { continue }
                    $key = ((ConvertTo-RunmeCellText $v) -replace '[^a-zA-Z0-9]', '').ToLowerInvariant()
                    if ($key -eq 'studentname' -or $key -eq 'student') { $sc = $c; break }
                }
                if ($sc -lt 0) { continue }
                $starts = @(for ($c = $sc + 1; $c -lt $lastCol; $c++) { $v = $block[$r, $c]; if ($null -ne $v -and (ConvertTo-RunmeCellText $v) -ne '') { $c } })
                $boardEvents = New-Object System.Collections.Generic.List[object]
                for ($i = 0; $i -lt $starts.Count; $i++) {
                    $name = ConvertTo-RunmeCellText $block[$r, $starts[$i]]
                    if (@('track', 'org', 'organization', 'class', 'flight') -contains (($name -replace '[^a-zA-Z0-9]', '').ToLowerInvariant())) { continue }
                    $lastOfEvent = if ($i + 1 -lt $starts.Count) { $starts[$i + 1] - 1 } else { $lastCol - 1 }
                    $boardEvents.Add([PSCustomObject]@{ Name = $name; First = $starts[$i]; Last = $lastOfEvent })
                }
                $codes = @($boardEvents.ToArray() | Where-Object { $_.Name -match '^[A-Za-z]{1,4}\d{2,5}' })
                if ($codes.Count -lt 3) { continue }
                $headRow = $r
                $studentCol = $sc
                $events = $boardEvents.ToArray()
            }
            if ($headRow -lt 0) { continue }

            # The title above the headings ("Scheduling Aid for Organization ...")
            $title = ''
            for ($r = 0; $r -lt $headRow -and $title -eq ''; $r++) {
                for ($c = 0; $c -lt $lastCol; $c++) {
                    $v = $block[$r, $c]
                    if ($null -eq $v) { continue }
                    $title = ConvertTo-RunmeCellText $v
                    if ($title -ne '') { break }
                }
            }

            $facts = New-Object System.Collections.Generic.List[object]
            $people = New-Object System.Collections.Generic.List[string]
            $texts = New-Object System.Collections.Generic.List[string]
            for ($r = $headRow + 1; $r -lt $lastRow; $r++) {
                $student = ConvertTo-RunmeCellText $block[$r, $studentCol]
                if ($student -eq '' -or @('For Sale', 'Need Form SP', 'NEED SP', 'NEED IP', 'SIM IP') -contains $student) { continue }
                $people.Add($student)
                foreach ($ev in $events) {
                    $etd = $null
                    $texts.Clear()
                    for ($c = $ev.First; $c -le $ev.Last; $c++) {
                        $v = $block[$r, $c]
                        if ($null -eq $v) { continue }
                        $cellText = ConvertTo-RunmeCellText $v
                        if ($cellText -eq '') { continue }
                        if ($texts.Count -eq 0 -and $null -eq $etd) {
                            $etd = ConvertTo-RunmeBoardDate $v
                            if ($null -ne $etd) { continue }
                        }
                        $texts.Add($cellText)
                    }
                    if ($null -eq $etd -and $texts.Count -eq 0) { continue }
                    $facts.Add([PSCustomObject]@{ Student = $student; Mission = $ev.Name; ETD = $etd; Instructor = (Get-RunmeBoardInstructor -Texts $texts.ToArray()) })
                }
            }
            $out.Title = $title
            $out.Facts = $facts.ToArray()
            $out.People = $people.ToArray()
            return $out
        }
        $out.Error = "$fileName is not a Big Board (a Student Name column followed by the events), so no one was added from it."
    }
    catch {
        $out.Error = "Could not read $fileName : $($_.Exception.Message)"
    }
    finally {
        if ($null -ne $pkg) { try { $pkg.Dispose() } catch { } }
        if ($null -ne $stream) { try { $stream.Close() } catch { } }
    }
    return $out
}

# Part of a name as lower-case words: periods and apostrophes go, other marks split
# words, and ranks / titles / suffixes are dropped
function ConvertTo-RunmeNameWords {
    param ([string]$Text)

    $s = ($Text.ToLowerInvariant() -replace "['.]", '') -replace '[^\p{L}\p{Nd}]', ' '
    return @($s -split '\s+' | Where-Object { $_ -ne '' -and $script:RunmeNameDropWords -notcontains $_ })
}

# Every way a name can be read: {Key; Readings}, each reading {Last; Given; Reversed}.
# "Quill, Casey B." -> quill / casey b. "Casey B. Quill" -> all last name; quill / casey b;
# and, reversed, casey / b quill.
function ConvertTo-RunmePersonName {
    param ([string]$Name)

    $text = ([string]$Name -replace '\[[^\]]*\]', ' ') -replace '\([^\)]*\)', ' '
    $readings = New-Object System.Collections.Generic.List[object]
    $comma = $text.IndexOf(',')
    if ($comma -ge 0) {
        $last = @(ConvertTo-RunmeNameWords $text.Substring(0, $comma))
        $given = @(ConvertTo-RunmeNameWords $text.Substring($comma + 1))
        if ($last.Count -gt 0) { $readings.Add([PSCustomObject]@{ Last = ($last -join ' '); Given = $given; Reversed = $false }) }
        return [PSCustomObject]@{ Key = (($last -join ' ') + '|' + ($given -join ' ')); Readings = $readings.ToArray() }
    }

    $words = @(ConvertTo-RunmeNameWords $text)
    $n = $words.Count
    if ($n -gt 0) { $readings.Add([PSCustomObject]@{ Last = ($words -join ' '); Given = @(); Reversed = $false }) }
    for ($k = 1; $k -lt $n; $k++) {
        $front = @($words[0..($k - 1)])
        $back = @($words[$k..($n - 1)])
        if ($back[0].Length -gt 1) { $readings.Add([PSCustomObject]@{ Last = ($back -join ' '); Given = $front; Reversed = $false }) }
        if ($front[0].Length -gt 1) { $readings.Add([PSCustomObject]@{ Last = ($front -join ' '); Given = $back; Reversed = $true }) }
    }
    return [PSCustomObject]@{ Key = ($words -join ' '); Readings = $readings.ToArray() }
}

# How two lists of first names agree: 'Exact', 'LastOnly' (one has none), 'Given' (word by
# word as far as both go, an initial agreeing with any name it starts), or '' (they differ)
function Get-RunmeGivenNameMatch {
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

# How a known name matches another (both from ConvertTo-RunmePersonName): {Kind; Last}, or
# $null when they can't be the same person
function Get-RunmePersonNameMatch {
    param ($Known, $Other)

    $best = -1
    $bestLast = ''
    foreach ($a in @($Known.Readings)) {
        foreach ($b in @($Other.Readings)) {
            if ($a.Last -ne $b.Last) { continue }
            $kind = Get-RunmeGivenNameMatch -A $a.Given -B $b.Given
            if ($kind -eq '') { continue }
            if ($a.Reversed -or $b.Reversed) {
                if ($kind -eq 'LastOnly') { continue }
                $kind = "Reversed$kind"
            }
            $rank = [array]::IndexOf($script:RunmeNameMatchKinds, $kind)
            if ($best -lt 0 -or $rank -lt $best) { $best = $rank; $bestLast = $a.Last }
        }
    }
    if ($best -lt 0) { return $null }
    return [PSCustomObject]@{ Kind = $script:RunmeNameMatchKinds[$best]; Last = $bestLast }
}

# People (anything with a Name) by every last name their name can be read with
function New-RunmePersonIndex {
    param ([array]$Items = @())

    $index = @{}
    $id = 0
    foreach ($item in $Items) {
        if ($null -eq $item -or [string]::IsNullOrWhiteSpace([string]$item.Name)) { continue }
        $person = ConvertTo-RunmePersonName ([string]$item.Name)
        $entry = [PSCustomObject]@{ Id = $id; Item = $item; Person = $person }
        $id++
        foreach ($last in @($person.Readings | ForEach-Object { $_.Last } | Select-Object -Unique)) {
            if (-not $index.ContainsKey($last)) { $index[$last] = New-Object System.Collections.Generic.List[object] }
            $index[$last].Add($entry)
        }
    }
    return $index
}

# The people in -Index a name matches best: {Kind; Last; Hits}
function Find-RunmePersonMatch {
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
            $m = Get-RunmePersonNameMatch -Known $entry.Person -Other $Person
            if ($null -eq $m) { continue }
            $rank = [array]::IndexOf($script:RunmeNameMatchKinds, $m.Kind)
            if ($best -lt 0 -or $rank -lt $best) { $best = $rank; $bestLast = $m.Last; $hits.Clear() }
            if ($rank -eq $best) { $hits.Add($entry.Item) }
        }
    }
    $kind = if ($best -ge 0) { $script:RunmeNameMatchKinds[$best] } else { '' }
    return [PSCustomObject]@{ Kind = $kind; Last = $bestLast; Hits = $hits.ToArray() }
}

# The IP name to put on a syllabus event: the instructor it matches (as on MasterData's
# Instructors sheet), else the name as the board has it, without its rank tag
function Resolve-RunmeInstructor {
    param ([string]$Name, [hashtable]$Index)

    $plain = (($Name -replace '\s*\[.*?\]', '') -replace '\s+', ' ').Trim()
    if ($plain -eq '') { return '' }
    $found = Find-RunmePersonMatch -Person (ConvertTo-RunmePersonName $Name) -Index $Index
    if (@($found.Hits).Count -eq 1) { return ([string]$found.Hits[0].Name).Trim() }
    return $plain
}

# A name as Last, First: "Casey B. Quill" -> "Quill, Casey B."; "Ana M. Vega Ortiz" ->
# "Vega Ortiz, Ana M." (every word after the last middle initial); "Ana De La Cruz" ->
# "De La Cruz, Ana"; "Capt Cy Quill Jr." -> "Quill, Cy Jr."; all capitals -> each word
# capitalized; one word stays one word. Ranks, titles and tags in [ ] or ( ) are left out,
# and a name too long for an Excel sheet name (31) is shortened. '' for no name.
function ConvertTo-RunmeLastFirstName {
    param ([string]$Name)

    $text = ([string]$Name -replace '\[[^\]]*\]', ' ') -replace '\([^\)]*\)', ' '
    $text = ($text -replace '[\s\xA0]+', ' ').Trim().Trim(',').Trim()
    if ($text -eq '') { return '' }
    $caps = ($text -cnotmatch '\p{Ll}')
    $textInfo = [System.Globalization.CultureInfo]::InvariantCulture.TextInfo

    $wordsOf = {
        param ([string]$Part, $SuffixList)
        foreach ($w in @($Part -split '[\s,]+')) {
            if ($w -eq '') { continue }
            $plain = ($w.ToLowerInvariant() -replace "['.]", '')
            if ($plain -eq '') { continue }
            if ($caps -and $w -notmatch '\d') { $w = $textInfo.ToTitleCase($w.ToLowerInvariant()) }
            if ($script:RunmeNameSuffixWords -contains $plain) { $SuffixList.Add($w); continue }
            if ($script:RunmeNameDropWords -contains $plain) { continue }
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
        while ($start -gt 1 -and $script:RunmeNameParticles -contains ($words[$start - 1].ToLowerInvariant() -replace "['.]", '')) { $start-- }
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

# Which people on the Big Boards are students MasterData already has, matched the way FAIS's
# Update Syllabi matches a board's names: sets each person's Student (the student they are,
# else $null) and Maybe (the students they could be when it can't be told: a student known by
# last name only when two people on the boards have that last name, a name that fits more
# than one student, or two people who fit the same student)
function Resolve-RunmeBoardPeople {
    param ([array]$People = @(), [array]$Students = @())

    foreach ($p in $People) { $p.Student = $null; $p.Maybe = @() }
    $have = @($Students | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.Name) })
    if ($People.Count -eq 0 -or $have.Count -eq 0) { return }

    $index = New-RunmePersonIndex -Items $have
    $parsedOf = @{}
    # Last name -> the different people on the boards who can have it (last-name-first readings aside)
    $keysByLast = @{}
    foreach ($p in $People) {
        $parsed = ConvertTo-RunmePersonName ([string]$p.Raw)
        $parsedOf[[string]$p.Id] = $parsed
        foreach ($reading in @($parsed.Readings | Where-Object { -not $_.Reversed })) {
            if (-not $keysByLast.ContainsKey($reading.Last)) { $keysByLast[$reading.Last] = New-Object System.Collections.Generic.HashSet[string] }
            [void]$keysByLast[$reading.Last].Add($parsed.Key)
        }
    }

    $byStudent = @{}
    foreach ($p in $People) {
        $match = Find-RunmePersonMatch -Person $parsedOf[[string]$p.Id] -Index $index
        $hits = @($match.Hits)
        if ($hits.Count -eq 0) { continue }
        if ($hits.Count -gt 1 -or ($match.Kind -eq 'LastOnly' -and $keysByLast[$match.Last].Count -gt 1)) {
            $p.Maybe = @($hits | ForEach-Object { ([string]$_.Name).Trim() })
            continue
        }
        $p.Student = $hits[0]
        $studentName = ([string]$hits[0].Name).Trim()
        if (-not $byStudent.ContainsKey($studentName)) { $byStudent[$studentName] = New-Object System.Collections.Generic.List[object] }
        $byStudent[$studentName].Add($p)
    }

    # A student two different people fit is only a maybe for both
    foreach ($studentName in @($byStudent.Keys)) {
        $fits = $byStudent[$studentName].ToArray()
        if ($fits.Count -lt 2) { continue }
        $same = $true
        for ($i = 0; $i -lt $fits.Count -and $same; $i++) {
            for ($j = $i + 1; $j -lt $fits.Count; $j++) {
                if ($null -eq (Get-RunmePersonNameMatch -Known $parsedOf[[string]$fits[$i].Id] -Other $parsedOf[[string]$fits[$j].Id])) { $same = $false; break }
            }
        }
        if (-not $same) {
            foreach ($p in $fits) { $p.Student = $null; $p.Maybe = @($studentName) }
        }
    }
}

# Upload Big Boards: everyone on -Paths, each once (a person on two boards is one person:
# the same name, or first names that agree). -Known: the people uploaded before, kept and
# added to. Returns {Boards ({Path; File; Title; Count; Error}); People (everyone so far);
# Found (the people on these boards)}. Each person: {Id; Name (Last, First); Raw (their name
# on the board); Facts; Boards; Student; Maybe}
function Read-RunmeBigBoardStudents {
    param ([string[]]$Paths = @(), [array]$Students = @(), [array]$Known = @())

    $everyone = New-Object System.Collections.Generic.List[object]
    $byLast = @{}
    $lastOf = {
        param ([string]$Text)
        $readings = @((ConvertTo-RunmePersonName $Text).Readings)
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
        $read = Read-RunmeBigBoard -Path $path
        if ([string]$read.Error -ne '') {
            $boards.Add([PSCustomObject]@{ Path = $path; File = $fileName; Title = ''; Count = 0; Error = [string]$read.Error })
            continue
        }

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
            $name = ConvertTo-RunmeLastFirstName $raw
            if ($name -eq '') { continue }
            $parsed = ConvertTo-RunmePersonName $name
            $last = & $lastOf $name

            $person = $null
            if ($byLast.ContainsKey($last)) {
                $same = @(foreach ($other in $byLast[$last]) {
                    $m = Get-RunmePersonNameMatch -Known (ConvertTo-RunmePersonName ([string]$other.Name)) -Other $parsed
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
        $label = if ([string]$read.Title -ne '') { "Big Board ($($read.Title))" } else { 'Big Board' }
        $boards.Add([PSCustomObject]@{ Path = $path; File = $fileName; Title = $label; Count = $onBoard.Count; Error = '' })
    }

    $people = $everyone.ToArray()
    Resolve-RunmeBoardPeople -People $people -Students $Students
    $found = @($people | Where-Object { $onCall.ContainsKey([string]$_.Id) })
    return [PSCustomObject]@{ Boards = $boards.ToArray(); People = $people; Found = $found }
}

# The names box after Upload Big Boards: -Text with each person on the boards who is not a
# student already added on a line of their own, unless the box has the name. {Text; Added}
function Add-RunmeBoardNameLines {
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

# What Upload Big Boards read, for its message
function Format-RunmeBoardUpload {
    param ($Read, [string[]]$Added = @())

    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($b in @($Read.Boards)) {
        if ([string]$b.Error -ne '') { $lines.Add([string]$b.Error); continue }
        $lines.Add("$($b.File): $($b.Count) student(s) - $($b.Title)")
    }
    $people = @($Read.Found | Where-Object { $null -ne $_ })
    $have = @($people | Where-Object { $null -ne $_.Student })
    $maybe = @($people | Where-Object { $null -eq $_.Student -and @($_.Maybe).Count -gt 0 })
    $lines.Add('')
    if ($Added.Count -gt 0) { $lines.Add("$($Added.Count) name(s) went in the box, written Last, First: check them, then press Next.") }
    else { $lines.Add('No new names went in the box.') }
    if ($have.Count -gt 0) { $lines.Add("Already students, so left out ($($have.Count)): $(@($have | ForEach-Object { ([string]$_.Student.Name).Trim() } | Sort-Object -Unique) -join '; ')") }
    if ($maybe.Count -gt 0) { $lines.Add("Could be a student already there, so you are asked at Next ($($maybe.Count)): $(@($maybe | ForEach-Object { "$($_.Name) (could be $(@($_.Maybe) -join ' or '))" }) -join '; ')") }
    return ($lines.ToArray() -join "`n")
}

# The names to add that could be students MasterData already has: {Name; Raw; Maybe}
function Get-RunmeBoardMaybe {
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

# Each new student with their Big Board entries (Facts): from the person on the boards with
# their name, else, for a name changed in the box, the one person it still matches with first
# names agreeing. A typed name gets none (a blank tab).
function Add-RunmeBoardFacts {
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
            if ($null -eq $index) { $index = New-RunmePersonIndex -Items $known }
            $match = Find-RunmePersonMatch -Person (ConvertTo-RunmePersonName $name) -Index $index
            if (@($match.Hits).Count -eq 1 -and ($match.Kind -eq 'Exact' -or $match.Kind -eq 'Given')) { $person = $match.Hits[0] }
        }
        $facts = @()
        if ($null -ne $person) { $facts = @($person.Facts) }
        [PSCustomObject]@{ Name = $name; IsCap = [bool](ConvertTo-RunmeBool $e.IsCap); IsInternational = [bool](ConvertTo-RunmeBool $e.IsInternational); Facts = $facts }
    }
    return @($withFacts)
}

# What an event does to a student's SimDebt when it is flown, as FAIS counts it: flights
# (FT5, FF5, AA5) +SimStopMult; transition sims (FI3, FE3, FI4, FE4) -TransSimRatio;
# formation sims (FN3, FN4, AA4) -FormSimRatio. 0 without SoftWeights.
function Get-RunmeSimDebtDelta {
    param ([string]$MissionName, $SoftWeights)

    if ($null -eq $SoftWeights) { return 0.0 }
    if ($MissionName -like '*FT5*' -or $MissionName -like '*FF5*' -or $MissionName -like '*AA5*') { return [double]$SoftWeights.SimStopMult }
    if ($MissionName -like '*FI3*' -or $MissionName -like '*FE3*' -or $MissionName -like '*FI4*' -or $MissionName -like '*FE4*') { return (0.0 - [double]$SoftWeights.TransSimRatio) }
    if ($MissionName -like '*FN3*' -or $MissionName -like '*FN4*' -or $MissionName -like '*AA4*') { return (0.0 - [double]$SoftWeights.FormSimRatio) }
    return 0.0
}

# A new student's tab with their progress on the Big Boards: a copy of the blank tab where
# each event the boards have an entry for is complete, with the entry's IP (as MasterData's
# Instructors sheet spells it) and date as the ETD (the latest entry when there are more).
# Big Board events that are not in the syllabus are left out. {Rows; Complete; SimDebt}
function New-RunmeBoardSyllabusRows {
    param ([array]$SyllabusRows = @(), [array]$Facts = @(), $SoftWeights, [hashtable]$InstructorIndex = @{})

    $best = @{}
    foreach ($f in $Facts) {
        if ($null -eq $f) { continue }
        $key = ([string]$f.Mission).Trim().ToUpperInvariant()
        if ($key -eq '') { continue }
        $at = if ($null -ne $f.ETD) { [datetime]$f.ETD } else { [datetime]::MinValue }
        if ($best.ContainsKey($key) -and $best[$key].At -gt $at) { continue }
        $best[$key] = [PSCustomObject]@{ Fact = $f; At = $at }
    }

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
        if ($key -ne '' -and $best.ContainsKey($key) -and -not $done.ContainsKey($key)) {
            $done[$key] = $true
            $fact = $best[$key].Fact
            $rawIp = [string]$fact.Instructor
            if (-not $ipOf.ContainsKey($rawIp)) { $ipOf[$rawIp] = Resolve-RunmeInstructor -Name $rawIp -Index $InstructorIndex }
            $copy['IsComplete'] = $true
            $copy['Instructor'] = $ipOf[$rawIp]
            $copy['ETD'] = $(if ($null -ne $fact.ETD) { ([datetime]$fact.ETD).ToString('yyyy-MM-dd HH:mm:ss') } else { '' })
            $complete++
            $debt += [double](Get-RunmeSimDebtDelta -MissionName $mission -SoftWeights $SoftWeights)
        }
        $rows.Add([PSCustomObject]$copy)
    }
    return [PSCustomObject]@{ Rows = $rows.ToArray(); Complete = $complete; SimDebt = [math]::Round($debt, 4) }
}

# What Upload Big Boards checks the boards against, from MasterData: the students on the
# Students sheet, the instructors (an IP is written the way the Instructors sheet spells
# them) and the SoftWeights SimDebt is counted with (as FAIS reads them: TransSimRatio and
# FormSimRatio times SimStopMult). A sheet that can't be read is left out.
function Read-RunmeMasterDataLists {
    param ([string]$MasterDataPath)

    $out = [PSCustomObject]@{ Students = @(); Instructors = @(); SoftWeights = $null }
    try {
        $out.Students = @(Import-Excel -Path $MasterDataPath -WorksheetName 'Students' -ErrorAction Stop |
            Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.SPName) } |
            ForEach-Object { [PSCustomObject]@{ Name = ([string]$_.SPName).Trim() } })
    }
    catch { Write-Host "Could not read the Students sheet: $($_.Exception.Message)" -ForegroundColor Yellow }
    try {
        $out.Instructors = @(Import-Excel -Path $MasterDataPath -WorksheetName 'Instructors' -ErrorAction Stop |
            Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.IPName) } |
            ForEach-Object { [PSCustomObject]@{ Name = ([string]$_.IPName).Trim() } })
    }
    catch { Write-Host "Could not read the Instructors sheet: $($_.Exception.Message)" -ForegroundColor Yellow }
    try {
        $weights = @(Import-Excel -Path $MasterDataPath -WorksheetName 'SoftWeights' -ErrorAction Stop)
        if ($weights.Count -gt 0 -and $null -ne $weights[0]) {
            $stop = ConvertTo-RunmeNumber $weights[0].SimStopMult
            $out.SoftWeights = [PSCustomObject]@{
                SimStopMult   = $stop
                TransSimRatio = (ConvertTo-RunmeNumber $weights[0].TransSimRatio) * $stop
                FormSimRatio  = (ConvertTo-RunmeNumber $weights[0].FormSimRatio) * $stop
            }
        }
    }
    catch { Write-Host "Could not read the SoftWeights sheet (SimDebt starts at 0): $($_.Exception.Message)" -ForegroundColor Yellow }
    return $out
}

# The sheets of a workbook that have something on them (name -> $true)
function Get-RunmeFilledSheetNames {
    param ([string]$Path)

    $names = @{}
    $stream = $null
    $pkg = $null
    try {
        $stream = New-Object System.IO.FileStream -ArgumentList $Path, 'Open', 'Read', 'ReadWrite'
        $pkg = New-Object OfficeOpenXml.ExcelPackage
        $pkg.Load($stream)
        foreach ($ws in @($pkg.Workbook.Worksheets)) {
            if ($null -ne $ws.Dimension) { $names[[string]$ws.Name] = $true }
        }
    }
    finally {
        if ($null -ne $pkg) { try { $pkg.Dispose() } catch { } }
        if ($null -ne $stream) { try { $stream.Close() } catch { } }
    }
    return $names
}

# Runs -Action. If it throws, each of -Files goes back to how it was (a file that was not
# there is removed), so MasterData and OutputSchedule are written both or neither. Rethrows.
function Invoke-RunmeWithFileBackup {
    param ([string[]]$Files = @(), [Parameter(Mandatory)] [scriptblock]$Action)

    $backupOf = @{}
    try {
        foreach ($target in $Files) {
            if ([string]::IsNullOrWhiteSpace($target) -or $backupOf.ContainsKey($target)) { continue }
            if (Test-Path -LiteralPath $target) {
                $copy = Join-Path ([System.IO.Path]::GetTempPath()) ('RUNME_' + [guid]::NewGuid().ToString('N') + [System.IO.Path]::GetExtension($target))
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
                Write-Host "Could not put $target back the way it was: $($_.Exception.Message)" -ForegroundColor Yellow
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

# The names window: Upload Big Boards (one or more files: everyone on them goes in
# the box, written Last, First) and / or type or paste names, one per line, as
# Last, First. Returns the text in the box, or $null on cancel. -Text starts it
# filled in (the names come back to fix when a line is not Last, First). -Upload
# keeps what was uploaded while the window comes back ({People; Files; Folder}:
# the people read from the boards so far, the boards read and the folder last
# picked from). -Students: the students MasterData has (they are left out of the box).
function Show-RunmeAddStudentsNameDialog {
    param ([string]$Text = '', $Upload, [array]$Students = @())

    Initialize-RunmeWinForms
    if ($null -eq $Upload) { $Upload = [PSCustomObject]@{ People = @(); Files = @(); Folder = '' } }

    $Form = New-Object System.Windows.Forms.Form
    $Form.Text = "Add Students"
    $Form.Size = New-Object System.Drawing.Size(520, 540)
    $Form.StartPosition = "CenterScreen"
    $Form.Font = New-Object System.Drawing.Font("Segoe UI", 11)
    $Form.MinimizeBox = $false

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
        $boardsRead = @($Upload.Files)
        if ($boardsRead.Count -eq 0) { $UploadNote.Text = "Pick one or more: everyone on them goes in the box below." }
        else { $UploadNote.Text = "Read so far: $($boardsRead.Count) Big Board(s), $(@($Upload.People).Count) people. Press again for more." }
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
        $chosen = @($picker.FileNames)
        if ($chosen.Count -eq 0) { return }
        $Upload.Folder = [System.IO.Path]::GetDirectoryName([string]$chosen[0])

        $Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $read = Read-RunmeBigBoardStudents -Paths $chosen -Students $Students -Known @($Upload.People)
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
        $lines = Add-RunmeBoardNameLines -Text $Box.Text -People @($read.Found)
        $Box.Text = $lines.Text
        & $setNote
        $icon = if (@($read.Boards | Where-Object { [string]$_.Error -ne '' }).Count -gt 0) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
        [void][System.Windows.Forms.MessageBox]::Show($Form, (Format-RunmeBoardUpload -Read $read -Added @($lines.Added)), "Upload Big Boards",
            [System.Windows.Forms.MessageBoxButtons]::OK, $icon)
    })

    $AddBtn = New-Object System.Windows.Forms.Button
    $AddBtn.Text = "Next"
    $AddBtn.Location = New-Object System.Drawing.Point(20, 440)
    $AddBtn.Size = New-Object System.Drawing.Size(160, 40)
    $AddBtn.BackColor = [System.Drawing.Color]::LightGreen
    $AddBtn.Add_Click({
        $Form.Tag = $Box.Text
        $Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $Form.Close()
    })
    $Form.Controls.Add($AddBtn)

    $CancelBtn = New-Object System.Windows.Forms.Button
    $CancelBtn.Text = "Cancel"
    $CancelBtn.Location = New-Object System.Drawing.Point(320, 440)
    $CancelBtn.Size = New-Object System.Drawing.Size(160, 40)
    $CancelBtn.Add_Click({
        $Form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $Form.Close()
    })
    $Form.Controls.Add($CancelBtn)

    $result = $Form.ShowDialog()
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) { return [string]$Form.Tag }
    return $null
}

function Show-RunmeCapInternationalQuestion {
    Initialize-RunmeWinForms
    $answer = [System.Windows.Forms.MessageBox]::Show(
        "Is anyone CAP or International?`n`nYes: pick who. Their IsCAP / IsInternational columns are marked TRUE.`nNo: every new student is FALSE in both columns.",
        "CAP / International",
        [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) { return $true }
    if ($answer -eq [System.Windows.Forms.DialogResult]::No) { return $false }
    return $null
}

function Show-RunmeCapInternationalPicker {
    param ([array]$Entries = @())

    Initialize-RunmeWinForms

    $Form = New-Object System.Windows.Forms.Form
    $Form.Text = "CAP / International"
    $Form.Size = New-Object System.Drawing.Size(560, 480)
    $Form.StartPosition = "CenterScreen"
    $Form.Font = New-Object System.Drawing.Font("Segoe UI", 11)
    $Form.MinimizeBox = $false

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

    foreach ($e in @($Entries)) {
        $isCap = $false
        $isIntl = $false
        if ($null -ne $e.IsCap) { $isCap = [bool]$e.IsCap }
        if ($null -ne $e.IsInternational) { $isIntl = [bool]$e.IsInternational }
        [void]$Grid.Rows.Add($e.Name, $isCap, $isIntl)
    }
    $Form.Controls.Add($Grid)

    $SaveBtn = New-Object System.Windows.Forms.Button
    $SaveBtn.Text = "Save flags"
    $SaveBtn.Location = New-Object System.Drawing.Point(20, 385)
    $SaveBtn.Size = New-Object System.Drawing.Size(160, 40)
    $SaveBtn.BackColor = [System.Drawing.Color]::LightGreen
    $SaveBtn.Add_Click({
        $Grid.EndEdit()
        $picked = New-Object System.Collections.Generic.List[object]
        foreach ($row in $Grid.Rows) {
            if ($row.IsNewRow) { continue }
            $picked.Add([PSCustomObject]@{
                Name            = [string]$row.Cells[0].Value
                IsCap           = [bool]$row.Cells[1].Value
                IsInternational = [bool]$row.Cells[2].Value
            })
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
    $CancelBtn.Add_Click({
        $Form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $Form.Close()
    })
    $Form.Controls.Add($CancelBtn)

    $result = $Form.ShowDialog()
    if ($result -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
    return $Form.Tag
}

# Worksheet lookup that ignores spaces and case ("String Tracker" == "StringTracker").
function Get-RunmeWorksheetLoose {
    param ($Workbook, [string]$Name)

    if ($null -eq $Workbook -or [string]::IsNullOrWhiteSpace($Name)) { return $null }
    $want = (($Name -replace '\s+', '')).ToLowerInvariant()
    foreach ($ws in $Workbook.Worksheets) {
        $have = (($ws.Name -replace '\s+', '')).ToLowerInvariant()
        if ($have -eq $want) { return $ws }
    }
    return $null
}

# First cell in rows 1-15 whose heading matches (spaces/case ignored).
function Get-RunmeHeaderCell {
    param ($Worksheet, [string]$Heading, [int]$MaxHeaderRow = 15)

    if ($null -eq $Worksheet -or [string]::IsNullOrWhiteSpace($Heading)) { return $null }
    $want = (($Heading -replace '\s+', '')).ToLowerInvariant()
    $endRow = $MaxHeaderRow
    $endCol = 40
    if ($null -ne $Worksheet.Dimension) {
        $endRow = [Math]::Min($MaxHeaderRow, [int]$Worksheet.Dimension.End.Row)
        $endCol = [Math]::Max(1, [int]$Worksheet.Dimension.End.Column)
    }
    for ($r = 1; $r -le $endRow; $r++) {
        for ($c = 1; $c -le $endCol; $c++) {
            $text = ([string]$Worksheet.Cells[$r, $c].Value).Trim()
            if ($text -eq '') { continue }
            $have = (($text -replace '\s+', '')).ToLowerInvariant()
            if ($have -eq $want) {
                return [PSCustomObject]@{ Row = $r; Column = $c }
            }
        }
    }
    return $null
}

# Writes unique names into String Tracker!StudentName on an already-open package.
# Fills gaps above the last named row, then appends. Does not save or close.
function Add-RunmeStringTrackerNamesToPackage {
    param (
        $ExcelPackage,
        [array]$Names = @()
    )

    $out = [PSCustomObject]@{
        Found      = $false
        Added      = 0
        SheetName  = ''
        Error      = ''
    }
    if ($null -eq $ExcelPackage) { return $out }

    $ws = Get-RunmeWorksheetLoose -Workbook $ExcelPackage.Workbook -Name 'String Tracker'
    if ($null -eq $ws) { return $out }
    $out.Found = $true
    $out.SheetName = $ws.Name

    $header = Get-RunmeHeaderCell -Worksheet $ws -Heading 'StudentName'
    if ($null -eq $header) {
        $out.Error = "Sheet '$($ws.Name)' has no 'StudentName' heading in the first 15 rows."
        return $out
    }

    $nameCol = [int]$header.Column
    $startRow = [int]$header.Row + 1
    $endRow = $startRow
    if ($null -ne $ws.Dimension) {
        $endRow = [Math]::Max($startRow, [int]$ws.Dimension.End.Row)
    }

    $existing = @{}
    $gapRows = New-Object System.Collections.Generic.List[int]
    $lastNamed = [int]$header.Row
    for ($r = $startRow; $r -le $endRow; $r++) {
        $raw = $ws.Cells[$r, $nameCol].Value
        if ([string]::IsNullOrWhiteSpace([string]$raw)) { continue }
        $display = ConvertTo-RunmeStudentDisplayName ([string]$raw)
        if ($display -eq '') { continue }
        $existing[$display.ToLowerInvariant()] = $r
        $lastNamed = $r
    }
    for ($r = $startRow; $r -le $lastNamed; $r++) {
        $cell = $ws.Cells[$r, $nameCol].Value
        if ([string]::IsNullOrWhiteSpace([string]$cell)) {
            $gapRows.Add($r)
        }
    }

    $gapIdx = 0
    $appendRow = $lastNamed + 1
    foreach ($n in @($Names)) {
        $display = ConvertTo-RunmeStudentDisplayName ([string]$n)
        if ($display -eq '') { continue }
        $key = $display.ToLowerInvariant()
        if ($existing.ContainsKey($key)) { continue }

        $r = 0
        if ($gapIdx -lt $gapRows.Count) {
            $r = [int]$gapRows[$gapIdx]
            $gapIdx++
        }
        else {
            $r = $appendRow
            $appendRow++
        }

        $ws.Cells[$r, $nameCol].Value = $display
        $ws.Cells[$r, $nameCol].Style.Numberformat.Format = '@'
        $existing[$key] = $r
        $out.Added++
    }
    return $out
}

# MasterData Syllabus sheet as blank tab rows: every event incomplete, no IP / ETD.
# Columns match existing OutputSchedule student tabs:
#   SyllabusID, Mission, Prereqs, Instructor, ETD, Type, IsCheck, IsComplete, OptingEvents, Level
function Get-RunmeBlankSyllabusRows {
    param ([Parameter(Mandatory)] [string]$MasterDataPath)

    $raw = @(Import-Excel -Path $MasterDataPath -WorksheetName 'Syllabus' -ErrorAction Stop)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($mission in $raw) {
        if ($null -eq $mission -or [string]::IsNullOrWhiteSpace([string]$mission.Mission)) { continue }
        $opt = $mission.OptingEvents
        if ($null -ne $opt -and [string]$opt -like '=*') { $opt = 0 }
        $idRaw = $mission.SyllabusID
        $idNum = 0
        $id = $idRaw
        if ($null -ne $idRaw -and [int]::TryParse(([string]$idRaw).Trim(), [ref]$idNum)) { $id = $idNum }
        $type = if ($null -eq $mission.Type) { '' } else { ([string]$mission.Type).Trim() }
        $rows.Add([PSCustomObject][ordered]@{
            SyllabusID   = $id
            Mission      = ([string]$mission.Mission).Trim()
            Prereqs      = $mission.Prereqs
            Instructor   = ''
            ETD          = ''
            Type         = $type
            IsCheck      = [bool](ConvertTo-RunmeBool $mission.IsCheck)
            IsComplete   = $false
            OptingEvents = $opt
            Level        = $mission.Level
        })
    }
    if ($rows.Count -eq 0) {
        throw "The MasterData Syllabus sheet has no missions, so a blank student tab cannot be built."
    }
    return $rows.ToArray()
}

# Writes new names onto MasterData Students (same columns as the current sheet),
# onto String Tracker!StudentName (OutputSchedule.xlsx first, then MasterData),
# and gives each new student a syllabus tab in OutputSchedule: blank, or, for an
# entry with Facts (their Big Board entries, from Add-RunmeBoardFacts), with their
# progress on it (IPs spelled as -Instructors has them) and the SimDebt those
# events add up to (counted with -SoftWeights) on the Students sheet.
# OutputSchedule.xlsx is made when it is not there and a Big Board student needs
# a tab. Existing names are not duplicated; their IsCAP / IsInternational cells
# are updated when -UpdateExistingFlags is set. Existing syllabus tabs are never
# cleared. With no String Tracker sheet anywhere, FAIS's Export adds the names.
function Add-RunmeStudentRoster {
    param (
        [Parameter(Mandatory)] [string]$MasterDataPath,
        [string]$OutputPath,
        [array]$Entries = @(),
        [array]$Instructors = @(),
        $SoftWeights,
        [switch]$UpdateExistingFlags
    )

    $result = [PSCustomObject]@{
        Added                = @()
        TabsCreated          = 0
        MasterDataAdded      = 0
        MasterDataUpdated    = 0
        StringTrackerAdded   = 0
        StringTrackerSheets  = @()
        SkippedTabs          = @()
        FromBoards           = 0
        EventsComplete       = 0
        OutputMade           = $false
        Error                = ''
    }

    $valid = @(foreach ($e in @($Entries)) {
        if ($null -eq $e) { continue }
        $n = ConvertTo-RunmeStudentDisplayName ([string]$e.Name)
        if ($n -eq '') { continue }
        $facts = @()
        if ($null -ne $e.PSObject.Properties['Facts'] -and $null -ne $e.Facts) { $facts = @($e.Facts) }
        [PSCustomObject]@{
            Name            = $n
            IsCap           = [bool](ConvertTo-RunmeBool $e.IsCap)
            IsInternational = [bool](ConvertTo-RunmeBool $e.IsInternational)
            Facts           = $facts
        }
    })
    if ($valid.Count -eq 0) { return $result }
    if (-not (Test-Path -LiteralPath $MasterDataPath)) {
        throw "MasterData.xlsx was not found at $MasterDataPath"
    }

    $toWrite = @($MasterDataPath)
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) { $toWrite += $OutputPath }
    foreach ($file in $toWrite) {
        if (-not (Test-Path -LiteralPath $file)) { continue }
        if (-not (Test-RunmeFileWritable $file)) {
            throw "$file is open (Excel still has a lock on it). Close it, then run RUNME again."
        }
    }

    $blankRows = @(Get-RunmeBlankSyllabusRows -MasterDataPath $MasterDataPath)
    $osFileExists = -not [string]::IsNullOrWhiteSpace($OutputPath) -and (Test-Path -LiteralPath $OutputPath)

    # A student from a Big Board starts with their progress: a tab with each event
    # they have an entry for complete, and the SimDebt those events add up to. Only
    # for a tab that will be made: a name that can be a sheet name, with no filled
    # tab of that name in OutputSchedule already (that tab is kept as it is).
    $progressOf = @{}
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $ipIndex = New-RunmePersonIndex -Items @($Instructors)
        foreach ($entry in $valid) {
            if (@($entry.Facts).Count -eq 0 -or -not (Test-RunmeStudentSheetName $entry.Name)) { continue }
            $made = New-RunmeBoardSyllabusRows -SyllabusRows $blankRows -Facts @($entry.Facts) -SoftWeights $SoftWeights -InstructorIndex $ipIndex
            if ($made.Complete -gt 0) { $progressOf[$entry.Name] = $made }
        }
        if ($progressOf.Count -gt 0 -and $osFileExists) {
            $tabsThere = Get-RunmeFilledSheetNames -Path $OutputPath
            foreach ($sheet in @($progressOf.Keys)) {
                if ($tabsThere.ContainsKey($sheet)) { $progressOf.Remove($sheet) }
            }
        }
    }
    # The new students' tabs made with their progress (name -> New-RunmeBoardSyllabusRows' result)
    $rowsOf = @{}

    $addedNames = New-Object System.Collections.Generic.List[string]
    $tabNames = New-Object System.Collections.Generic.List[string]
    $skippedTabs = New-Object System.Collections.Generic.List[string]
    $trackerHits = New-Object System.Collections.Generic.List[object]
    $trackerNames = @()
    $mdHasTracker = $false
    $counts = @{ Added = 0; Updated = 0 }
    $doUpdateFlags = [bool]$UpdateExistingFlags

    $package = $null
    try {
        $package = Open-ExcelPackage -Path $MasterDataPath
        $ws = $package.Workbook.Worksheets['Students']
        if ($null -eq $ws) { throw "Worksheet 'Students' was not found in MasterData.xlsx" }

        $col = @{}
        $lastCol = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Column } else { 0 }
        for ($c = 1; $c -le $lastCol; $c++) {
            $heading = ([string]$ws.Cells[1, $c].Value).Trim()
            if ($heading -ne '' -and -not $col.ContainsKey($heading)) { $col[$heading] = $c }
        }
        foreach ($need in @('SPName', 'IsCAP', 'IsInternational')) {
            if (-not $col.ContainsKey($need)) {
                throw "The MasterData Students sheet has no '$need' heading in row 1."
            }
        }
        $nameCol = $col['SPName']
        $keyCol = if ($col.ContainsKey('SPKey')) { $col['SPKey'] } else { 0 }
        $capCol = $col['IsCAP']
        $intlCol = $col['IsInternational']
        $priCol = if ($col.ContainsKey('Priority')) { $col['Priority'] } else { 0 }
        $unsatSimCol = if ($col.ContainsKey('UnsatSim')) { $col['UnsatSim'] } else { 0 }
        $unsatFltCol = if ($col.ContainsKey('UnsatFlight')) { $col['UnsatFlight'] } else { 0 }
        $holdCol = if ($col.ContainsKey('OnHold')) { $col['OnHold'] } else { 0 }
        $debtCol = if ($col.ContainsKey('SimDebt')) { $col['SimDebt'] } else { 0 }

        $endRow = if ($null -ne $ws.Dimension) { $ws.Dimension.End.Row } else { 1 }
        $existingRow = @{}
        $maxKey = 0
        $lastNamed = 1
        for ($r = 2; $r -le $endRow; $r++) {
            $nameVal = $ws.Cells[$r, $nameCol].Value
            if ([string]::IsNullOrWhiteSpace([string]$nameVal)) { continue }
            $existingRow[$nameVal.ToString().Trim().ToLowerInvariant()] = $r
            $lastNamed = $r
            if ($keyCol -gt 0) {
                $keyNum = 0
                $rawKey = $ws.Cells[$r, $keyCol].Value
                if ($null -ne $rawKey -and [int]::TryParse(([string]$rawKey).Trim(), [ref]$keyNum)) {
                    if ($keyNum -gt $maxKey) { $maxKey = $keyNum }
                }
            }
        }
        $appendRow = $lastNamed + 1

        foreach ($entry in $valid) {
            $key = $entry.Name.ToLowerInvariant()
            if ($existingRow.ContainsKey($key)) {
                if ($doUpdateFlags) {
                    $r = $existingRow[$key]
                    $ws.Cells[$r, $capCol].Value = [bool]$entry.IsCap
                    $ws.Cells[$r, $intlCol].Value = [bool]$entry.IsInternational
                    $counts.Updated++
                }
            }
            else {
                $maxKey++
                $idText = if ($maxKey -lt 100) { $maxKey.ToString('00') } else { [string]$maxKey }
                $r = $appendRow
                $appendRow++
                if ($keyCol -gt 0) {
                    $ws.Cells[$r, $keyCol].Value = $idText
                    $ws.Cells[$r, $keyCol].Style.Numberformat.Format = '@'
                }
                $ws.Cells[$r, $nameCol].Value = $entry.Name
                $ws.Cells[$r, $capCol].Value = [bool]$entry.IsCap
                $ws.Cells[$r, $intlCol].Value = [bool]$entry.IsInternational
                if ($priCol -gt 0) { $ws.Cells[$r, $priCol].Value = 1 }
                if ($unsatSimCol -gt 0) { $ws.Cells[$r, $unsatSimCol].Value = $false }
                if ($unsatFltCol -gt 0) { $ws.Cells[$r, $unsatFltCol].Value = $false }
                if ($holdCol -gt 0) { $ws.Cells[$r, $holdCol].Value = $false }
                if ($debtCol -gt 0) {
                    $debt = 0
                    if ($progressOf.ContainsKey($entry.Name)) { $debt = $progressOf[$entry.Name].SimDebt }
                    $ws.Cells[$r, $debtCol].Value = $debt
                    $ws.Cells[$r, $debtCol].Style.Numberformat.Format = '0.0'
                }
                $existingRow[$key] = $r
                $counts.Added++
                $addedNames.Add($entry.Name)
                if (Test-RunmeStudentSheetName $entry.Name) {
                    $tabNames.Add($entry.Name)
                    if ($progressOf.ContainsKey($entry.Name)) { $rowsOf[$entry.Name] = $progressOf[$entry.Name] }
                }
                else { $skippedTabs.Add($entry.Name) }
            }
        }

        # Pasted names go in String Tracker!StudentName even if they were
        # already on the Students sheet (the board is a separate list).
        # Prefer OutputSchedule.xlsx; only write on MasterData when that is
        # the only workbook that has the sheet.
        $trackerNames = @($valid | ForEach-Object { $_.Name })
        $mdHasTracker = $null -ne (Get-RunmeWorksheetLoose -Workbook $package.Workbook -Name 'String Tracker')
        if ($mdHasTracker -and -not $osFileExists) {
            $mdTracker = Add-RunmeStringTrackerNamesToPackage -ExcelPackage $package -Names $trackerNames
            if ($mdTracker.Error) { throw "MasterData.xlsx $($mdTracker.Error)" }
            $result.StringTrackerAdded += [int]$mdTracker.Added
            $trackerHits.Add("MasterData.xlsx '$($mdTracker.SheetName)'")
        }

        Close-ExcelPackage -ExcelPackage $package
        $package = $null
    }
    catch {
        if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
        throw
    }

    # OutputSchedule: a tab for each new student. Made when it is not there yet
    # and a student from a Big Board needs their tab (FAIS's Export adds the rest).
    $tabsCreated = 0
    if ($osFileExists -or $rowsOf.Count -gt 0) {
        $outPkg = $null
        try {
            $outPkg = Open-ExcelPackage -Path $OutputPath -Create
            foreach ($sheet in $tabNames) {
                $existing = $outPkg.Workbook.Worksheets[$sheet]
                if ($null -ne $existing -and $null -ne $existing.Dimension) { continue }
                $tabRows = $blankRows
                if ($rowsOf.ContainsKey($sheet)) { $tabRows = @($rowsOf[$sheet].Rows) }
                $outPkg = $tabRows | Export-Excel -ExcelPackage $outPkg -WorksheetName $sheet -AutoSize -PassThru -ErrorAction Stop
                $tabsCreated++
                if ($rowsOf.ContainsKey($sheet)) {
                    $result.FromBoards++
                    $result.EventsComplete += [int]$rowsOf[$sheet].Complete
                }
            }

            $osTracker = Add-RunmeStringTrackerNamesToPackage -ExcelPackage $outPkg -Names $trackerNames
            if ($osTracker.Found) {
                if ($osTracker.Error) { throw "OutputSchedule.xlsx $($osTracker.Error)" }
                $result.StringTrackerAdded += [int]$osTracker.Added
                $trackerHits.Add("OutputSchedule.xlsx '$($osTracker.SheetName)'")
            }

            Close-ExcelPackage -ExcelPackage $outPkg
            $outPkg = $null
            $result.OutputMade = -not $osFileExists
        }
        catch {
            if ($null -ne $outPkg) { Close-ExcelPackage -ExcelPackage $outPkg -NoSave }
            throw
        }
    }

    # OutputSchedule had no String Tracker - fall back to MasterData.
    if ($trackerHits.Count -eq 0 -and $mdHasTracker) {
        $package = $null
        try {
            $package = Open-ExcelPackage -Path $MasterDataPath
            $mdTracker = Add-RunmeStringTrackerNamesToPackage -ExcelPackage $package -Names $trackerNames
            if ($mdTracker.Error) { throw "MasterData.xlsx $($mdTracker.Error)" }
            $result.StringTrackerAdded += [int]$mdTracker.Added
            $trackerHits.Add("MasterData.xlsx '$($mdTracker.SheetName)'")
            Close-ExcelPackage -ExcelPackage $package
            $package = $null
        }
        catch {
            if ($null -ne $package) { Close-ExcelPackage -ExcelPackage $package -NoSave }
            throw
        }
    }

    if ($trackerHits.Count -eq 0) {
        Write-Host "No 'String Tracker' sheet was found in MasterData.xlsx or OutputSchedule.xlsx, so FAIS's Export adds the names." -ForegroundColor Yellow
    }

    $result.Added = $addedNames.ToArray()
    $result.TabsCreated = $tabsCreated
    $result.MasterDataAdded = [int]$counts.Added
    $result.MasterDataUpdated = [int]$counts.Updated
    $result.StringTrackerSheets = $trackerHits.ToArray()
    $result.SkippedTabs = $skippedTabs.ToArray()
    Write-Host ("Students sheet: {0} added, {1} flag(s) updated. String Tracker StudentName: {2} written ({3}). {4} syllabus tab(s), {5} with Big Board progress." -f $counts.Added, $counts.Updated, $result.StringTrackerAdded, ($trackerHits -join '; '), $tabsCreated, $result.FromBoards) -ForegroundColor Green
    return $result
}

# Student tabs are written into the workbook next to this script (the same
# file OutputSchedule.lnk on the Desktop opens). Do not copy it to Desktop.
$outputPath = $localOutput

$masterDataPath = $localMasterData
if (-not (Test-Path -LiteralPath $masterDataPath)) {
    try {
        Initialize-RunmeWinForms
        [void][System.Windows.Forms.MessageBox]::Show(
            "MasterData.xlsx was not found next to RUNME.ps1:`n$masterDataPath`n`nPlace MasterData.xlsx in the same folder as RUNME.ps1, then run this script again.",
            "MasterData.xlsx missing",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
    }
    catch { }
    return
}

try {
    Import-Module ImportExcel -ErrorAction Stop
}
catch {
    try {
        Initialize-RunmeWinForms
        [void][System.Windows.Forms.MessageBox]::Show(
            "ImportExcel could not be loaded, so students were not added:`n$($_.Exception.Message)`n`nCopy the ImportExcel folder next to FAIS.ps1, then run this script again to add students.",
            "ImportExcel missing",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
    }
    catch { }
    return
}

# Always use the inlined parser / roster writer. Do not call into
# Modules\*.psm1 even if a profile already imported them.
try {
    Initialize-RunmeWinForms
    # What the names are checked against (the students MasterData has), and what a
    # Big Board student's tab and SimDebt are made with (instructors, SoftWeights)
    $lists = Read-RunmeMasterDataLists -MasterDataPath $masterDataPath

    # The names: uploaded from Big Boards and / or pasted. The window comes back,
    # with the names, until they read as Last, First (or it is cancelled).
    $upload = [PSCustomObject]@{ People = @(); Files = @(); Folder = '' }
    $text = ''
    while ($true) {
        $text = Show-RunmeAddStudentsNameDialog -Text $text -Upload $upload -Students @($lists.Students)
        if ($null -eq $text) {
            return
        }

        $parsed = ConvertTo-RunmePastedStudentNames -Text $text
        $errText = $parsed.Errors -join "`n"
        if ($parsed.Names.Count -eq 0) {
            $msg = 'Upload a Big Board or paste at least one name as Last, First.'
            if ($errText -ne '') { $msg = "$errText`n`n$msg" }
            [void][System.Windows.Forms.MessageBox]::Show($msg, "No valid names", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            continue
        }
        if ($errText -ne '') {
            $keep = [System.Windows.Forms.MessageBox]::Show(
                "$errText`n`nContinue with $($parsed.Names.Count) valid name(s)? (No goes back to the names.)",
                "Some lines were skipped",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            if ($keep -ne [System.Windows.Forms.DialogResult]::Yes) { continue }
        }
        break
    }

    # A name from a Big Board that could be a student MasterData already has
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($n in $parsed.Names) { $names.Add([string]$n) }
    foreach ($maybe in @(Get-RunmeBoardMaybe -Names $names.ToArray() -People @($upload.People))) {
        $could = @($maybe.Maybe) -join ' or '
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "$($maybe.Name) ($($maybe.Raw) on the Big Board) could be $could, who is already a student.`n`nYes: add $($maybe.Name) as a new student.`nNo: leave $($maybe.Name) out.",
            "Already a student?",
            [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
            [System.Windows.Forms.MessageBoxIcon]::Question
        )
        if ($answer -eq [System.Windows.Forms.DialogResult]::Cancel) {
            return
        }
        if ($answer -eq [System.Windows.Forms.DialogResult]::No) { [void]$names.Remove([string]$maybe.Name) }
    }
    if ($names.Count -eq 0) {
        [void][System.Windows.Forms.MessageBox]::Show("No one was added.", "Add Students", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }

    $anyone = Show-RunmeCapInternationalQuestion
    if ($null -eq $anyone) {
        return
    }

    $entries = @(foreach ($n in $names) {
        [PSCustomObject]@{ Name = $n; IsCap = $false; IsInternational = $false }
    })
    if ($anyone) {
        $checked = Show-RunmeCapInternationalPicker -Entries $entries
        if ($null -eq $checked) {
            return
        }
        $entries = @($checked)
    }
    # A student from a Big Board takes their entries on it, for their tab
    $entries = @(Add-RunmeBoardFacts -Entries $entries -People @($upload.People))

    # Excel has to let go of both workbooks before anything is written
    foreach ($file in @($masterDataPath, $outputPath)) {
        while (-not (Test-RunmeFileWritable $file)) {
            $retry = [System.Windows.Forms.MessageBox]::Show(
                "$([System.IO.Path]::GetFileName($file)) is open (Excel still has a lock on it). Close it, then press Retry.`n`nCancel: no one is added.",
                "Close Excel",
                [System.Windows.Forms.MessageBoxButtons]::RetryCancel,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            if ($retry -ne [System.Windows.Forms.DialogResult]::Retry) {
                return
            }
        }
    }

    # MasterData and OutputSchedule are written both or neither
    $written = Invoke-RunmeWithFileBackup -Files @($masterDataPath, $outputPath) -Action {
        Add-RunmeStudentRoster -MasterDataPath $masterDataPath -OutputPath $outputPath -Entries $entries -Instructors @($lists.Instructors) -SoftWeights $lists.SoftWeights -UpdateExistingFlags:$anyone
    }

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("MasterData Students: $($written.MasterDataAdded) added, $($written.MasterDataUpdated) CAP/International flag(s) updated.")
    if ($written.StringTrackerSheets.Count -gt 0) { $lines.Add("String Tracker StudentName: $($written.StringTrackerAdded) name(s) written ($($written.StringTrackerSheets -join '; ')).") }
    else { $lines.Add("String Tracker: none found, so FAIS's Export adds their names.") }
    if ($written.OutputMade) { $lines.Add("OutputSchedule.xlsx was made for their tabs (FAIS's Export adds the rest): $($written.TabsCreated) syllabus tab(s).") }
    elseif (Test-Path -LiteralPath $outputPath) { $lines.Add("OutputSchedule: $($written.TabsCreated) syllabus tab(s) created (existing tabs were left as they were).") }
    else { $lines.Add("There is no OutputSchedule.xlsx yet, so FAIS's Export makes their tabs.") }
    if ($written.FromBoards -gt 0) { $lines.Add("From the Big Boards: $($written.FromBoards) tab(s) start with their progress ($($written.EventsComplete) event(s) complete, with the board's IP and date), and their SimDebt is what those events add up to.") }
    if ($written.SkippedTabs.Count -gt 0) { $lines.Add("Tabs skipped (name cannot be an Excel sheet): $($written.SkippedTabs -join '; ')") }
    [void][System.Windows.Forms.MessageBox]::Show(
        ($lines.ToArray() -join "`n"),
        "Students added",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )
}
catch {
    try {
        Initialize-RunmeWinForms
        [void][System.Windows.Forms.MessageBox]::Show(
            "The roster could not be written:`n$($_.Exception.Message)`n`nMasterData and OutputSchedule are as they were.",
            "Add Students failed",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    }
    catch { }
}
