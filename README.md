# FAIS

Flight scheduler for student pilots. You build the day on a **puck board**: drag IPs and students onto lines, type ETDs, see why a student fits a line or breaks a rule, then let the scheduler **fill the rest of the lines**.

**Full guide:** `Docs\FAIS_Documentation.html` (double-click to open in a browser) or `Docs/FAIS_Documentation.md`. It covers how to use FAIS, how the scheduler picks students, every rule and score, and how the code works.

## Running it

```
powershell.exe -STA -File .\FAIS.ps1
```
Add `-Trace` to print every scheduling decision to the console. FAIS restarts itself in STA mode if needed.

**Needs:** Windows PowerShell 5.1 and the ImportExcel module. `MasterData.xlsx` and `OutputSchedule.xlsx` live in the FAIS folder, next to `FAIS.ps1`. `ATIS.xlsx` is written to the Teams folder picked when `RUNME.ps1` runs (saved in `TeamsLocation.txt` next to `FAIS.ps1`, one line: the folder), or to the Desktop when no folder was picked or it can't be found.

**You can leave Excel open.** If MasterData or OutputSchedule is open in Excel, FAIS saves it before reading it (so edits you have not saved yet are read too), and saves and closes it before writing it (so there is no "file is open" error), then opens it again afterwards. You only see a "file is open" box if Excel can't be reached, for example while a cell is still being edited.

**What happens:**
1. **Pre-run pop-ups.** Log any hooked (unsat) or incomplete events from the last schedule, put students on or off hold with **Change Student HOLD status** (checked = on hold), block students off with **Add Student Absence**, and add students new to the pipeline with **Add Students**, then click **Open Puck Board**. These are saved right away (see *Data in and out*).
2. **Puck board.** Each day on MasterData's **Schedule** sheet opens as its own tab with its lines (or you paste them from Excel with **Paste lines**, or type them), and you hardcode whoever you want. **Add Student Absence** and **Add Students** are on the board too. *(details below)*
3. **Fill.** The scheduler fills every open line: formation wingmen, direct support and O&B return legs included. **Fill <day>** fills just the day on screen; **Fill all N days** (shown when the board has more than one day) fills them all. Its picks go **on the board** (blue italics, `AUTO`), so you can still drag them between lines, swap them, change missions, add or delete lines, and fill another day: the Fill buttons stay. A line nobody could fly shows **NEED SP** in red. Each line's callsign box now shows the callsign Export will write (blue italics; formations take their FormCallsigns pair, see *Formations*), so you can check the pairings first. A hardcoded student who breaks a hard rule shows **OVERRIDE** in red on a red-tinted row. **Clear fill** takes the scheduler's picks off the day on screen (students you hardcoded or moved stay), **Re-fill** does that and fills the day again, and **Ctrl+Z** takes a fill back off.
4. **Export** (always on the bottom bar). Writes the board **as it stands**: nobody is picked, every student stays where they are (rule breaks flagged `OVERRIDE`), and a line with no student goes out as **NEED SP**. All or nothing: if any part fails, none of the files change. It writes the day on screen and every day you filled since the board opened (the button names them):
   - OutputSchedule: the **MasterSchedule** sheet (first tab). Only the filled days are replaced; other days already exported (today onward) are kept, so you can update **one day at a time**,
   - OutputSchedule: **each student's syllabus tab** (tomorrow's run starts from it),
   - MasterData: **SimDebt**, **DiscontinuityScore** (see *Discontinuity score*), and **UnsatSim / UnsatFlight** reset to FALSE for students whose schedule cleans up the unsat,
   - MasterData: the **String Tracker** sheet, one row per student: 5+, 4, 3, 2 and 1-strings and unique counters, counted from each student's syllabus (the exported rides included). Each category (FT, FF, AA) is counted in mission order; sims, solos and check rides are left out; a non-counter counts only for a student they flew two rides in a row.

   It also writes **ATIS.xlsx**: one tab per day (named like `Wednesday. October 21, 2026`). Each tab lists that day's flights in ETD order, then a thick border, then that day's sims (OFT / IFT) in ETD order, in the same columns as MasterSchedule. Each export rebuilds the tabs for the days it covers and keeps every other day's tab, so ATIS builds up a day-by-day history. The file opens on the first day you just exported. Set `WriteAtis = $false` in `$OutputSettings` to turn it off.

   Before anything is written, Export asks to go ahead and lists the lines that break a rule (they go out flagged `OVERRIDE`) with the first reason for each, so nothing is flagged by surprise.

   Afterwards a window says what was written (days, line counts, files, unsats cleared, OVERRIDE lines), or, if the export failed, that nothing was written and why. **Open OutputSchedule** and **Open ATIS** open the files.

Closing the board without exporting writes nothing (only the pre-run pop-ups have already saved). Your lines, the scheduler's picks included, are autosaved either way.

## Data in and out

| When | Reads | Writes |
|---|---|---|
| Start | MasterData: Schedule (see *MasterData's Schedule sheet*), Instructors, Students (the first 200; with more, a window says who was left out), SoftWeights, FormCallsigns, StudentAbsences. OutputSchedule: each student's tab (a student with no tab starts from the MasterData Syllabus sheet). Workbooks open in Excel are saved first. | Nothing |
| **Log Hooked Event** | | MasterData: UnsatSim or UnsatFlight = TRUE |
| **Log Incomplete Event** | | MasterData: SimDebt and DiscontinuityScore (only that event's part comes off). OutputSchedule: that event's cells on the student's tab |
| **Change Student HOLD status** | | MasterData: OnHold = TRUE or FALSE for the students you changed |
| Puck board and fill | MasterData's Schedule sheet again whenever MasterData is saved; **Load a day...** reads it (or the last exported MasterSchedule) fresh; **Paste lines** reads what you copied in Excel (no file) | Nothing (the board's own autosave in `Boards\` aside) |
| **Update Syllabi** | The training file you pick (flying schedule or Big Board) | OutputSchedule: the changed events' cells on the students' tabs (a student with no tab gets one). MasterData: SimDebt, DiscontinuityScore |
| **Add Student Absence** | | MasterData: a line on StudentAbsences for each student (Student, StartTime, EndTime, Reason, IsActive = TRUE) |
| **Add Students** | The Big Boards you upload, if any | MasterData: a row on Students for each new student (the next SPKey, SPName, IsCAP, IsInternational, Priority 1, the rest FALSE / 0; SimDebt is what their Big Board progress adds up to) and their name on the String Tracker (OutputSchedule's when it has one). OutputSchedule: a syllabus tab for each, blank or with their Big Board progress (OutputSchedule is made for it when there is none yet) |
| **Export** | | OutputSchedule: MasterSchedule (the day on screen and the days filled), student tabs. MasterData: SimDebt, DiscontinuityScore, unsat resets, String Tracker, and any absence **Add Student Absence** could not save. ATIS: the exported days' tabs |

- **MasterSchedule is the only sheet of OutputSchedule that is rewritten**, and only the exported days in it change (ATIS rebuilds the tabs of the days it exports). A student's tab is updated in place: only the Instructor, ETD and IsComplete cells of events that changed are written, so your own columns, notes and formatting stay. A student with no tab gets a new one.
- **MasterData Students sheet:** students are matched by the column headed SPName and SimDebt goes to the column headed SimDebt (columns B and P when those headings are missing). DiscontinuityScore goes to the column headed DiscontinuityScore; the first time, FAIS adds that heading after the last one (column Q on the usual sheet). UnsatSim and UnsatFlight are written to the columns with those headings.
- **Absences** are attached only when the name matches a student's name exactly (capital letters aside). A name that matches no one is reported in the console. **Add Student Absence** always writes the name exactly as the Students sheet has it.
- **Unsat clean-up:** after a hooked OFT, the student can't fly until an OFT. After a hooked IFT, an OFT or IFT will do. After a hooked flight, the student can't sim until they fly. The scheduler and the board treat the unsat as cleaned up for every line after that sim or flight, and the line's Notes say `Clears Unsat Sim (OFT)` (or IFT, or `Clears Unsat Flight`). MasterData only says TRUE or FALSE, so for an unsat typed into MasterData the hooked sim is taken to be the student's last sim flown (an OFT if unknown). If you re-plan a day whose schedule cleaned up an unsat, the unsat comes back until the new schedule cleans it up again.

## MasterData's Schedule sheet

The board reads the **Schedule** sheet and keeps watching it:

- **When the board opens,** every day the sheet has lines for gets its own day tab with those lines, from the board's first day (the next flying day) on. A sheet with lines for Fri, Mon and Tue opens three tabs. A day on the board that you built yourself (typed lines, a template) is not replaced: the blue banner asks first.
- **Lines dated before the board's first day are not loaded.** That includes today, because the board starts on the next flying day. If that is all the sheet has, the blue banner says so and offers **Put them on <first day>**. **Load a day...** can put any sheet day on any board day.
- **Whenever you save MasterData in Excel,** the board reads the sheet again (within a few seconds). A new day on the sheet gets its own tab. A day you have not changed on the board since it was loaded updates by itself. If you have changed that day on the board, a blue banner offers **Replace ... with the sheet** or **Keep the board's lines**. A day you take off with **Remove day** stays off until its lines on the sheet change.
- **Load a day...** (toolbar) lists the days the sheet has, with line counts. Pick one, pick the day to put it on, choose **Replace** or **Add**, and whether to keep the students and missions it names (they go on as hardcoded). The sheet is saved in Excel and read fresh when the dialog opens. Rows that could not be read are listed with the reason.

**The sheet's layout:**
- **Columns are found by their headings**, in any order: `ETD` (or `Time`), `Date`, `Instructor` (or `IP`), `SortieType` (or `Type`), `Student` (or `SP`), `Mission` (or `Event`), `Callsign`, `Num` (or `#`), `Notes` (or `Remarks`). With no heading row, the old fixed order is used: ETD, Instructor, SortieType, Student, Mission, Callsign, Num, Notes.
- **ETD** can be a date and time, or just a time (`0730`, `730`, `7:30`, `7:30 AM`, a time-formatted cell). A time-only row takes its date from the `Date` column, or from a row above it that holds only a date (for example `Tuesday, October 21, 2026`). With neither, it counts as the first day on the board.
- **SortieType** can be written short: `DL`, `OB`, `RTN`, `OFT`, `IFT`.
- **Blank rows** and repeated heading rows are skipped. (They used to stop the read, so days after a blank row never loaded.)

## Paste lines

**Paste lines...** (second bar, File menu, or **Ctrl+V** anywhere on the board that isn't a box you are typing in) puts lines you copied from Excel straight on the board. It is another way in for the schedule that needs filling: nothing has to go on MasterData's Schedule sheet first. The Schedule sheet still works exactly as before.

1. **Copy the lines in Excel.** FAIS needs the **ETD**, the **Sortie Type** and the **Instructor** columns. Copy their heading row too if you can. Other columns can come along (a whole tab of the flying schedule is fine): FAIS picks out the ones it knows.
2. **Press Ctrl+V on the board** (or **Paste lines...**). The window opens with what you copied in its box, when it reads as lines. You can also paste into the box yourself (Ctrl+V, or **Paste**) and fix a cell there.
3. **Check what FAIS read.** Under the box:
   - how many lines, and which column it took for what, for example `ETD = column 5, Sortie Type = column 19, IP = column 14 (from the headings on row 1)`;
   - each line: ETD, type, IP (and the student, when one is kept);
   - in amber, what is worth a second look: rows it could not read (with the reason), IPs that are not on MasterData's Instructors sheet, O&Bs with no return leg.
4. **Pick the day** the lines go on (it starts on the day on screen), and whether to **add** them to the lines already on the board or **replace** that day's lines.
5. **Add lines.** They go on the board as ordinary lines: drag pucks onto them, change the ETDs, fill. **Ctrl+Z** takes the whole paste back off. Nothing changes until you press Add lines.

**How the columns are found:**
- **By their headings**, in any order, the same headings the Schedule sheet takes: `ETD` (or `Time`, `Start Time`), `Sortie Type` (or `Type`, `Device`), `Instructor` (or `IP`, `Simulator Instructor`), and `Date`, `Student`, `Mission` (or `Event Name`), `Callsign`, `#`, `Notes` (or `Remarks`). The flying schedule's **Flying** and **Sims** tabs paste as they are.
- **With no heading row**, from what is in the cells:
  - the column of times is the ETD;
  - the column of sortie types (`Day Local`, `DL`, `O&B`, `OFT 3` ...) is the type;
  - the column of names on MasterData's Instructors sheet is the IP;
  - a column of names on the Students sheet is the student, a column of `FT5103`-style numbers the mission, a column of dates the date.

  If FAIS can't tell which column is the ETD or the sortie type, it says so: copy the heading row too.
- **A heading FAIS doesn't know** (`Crew` over the IPs): that column is worked out from its cells in the same way. Only the ETD, sortie type and IP are looked for like this once there is a heading row.

**What goes on each line:**
- **ETD:** `0730`, `730`, `7:30`, `7:30 AM`, or a date and time. Sortie types can be short (`DL`, `OB`, `RTN`).
- **IP:** written the way MasterData's Instructors sheet spells them (`JONES, BOB [Maj]` or just `Jones` becomes `Jones, Bob`), so the IP's puck counts the line. A name MasterData doesn't have goes on as pasted and is listed. A sim line with no instructor is a SIM IP line.
- **O&B:** linked to the next O&B Return pasted for the same IP. An O&B with no return leg in what you pasted is listed: type e.g. `1330 RTN` in the Add lines box to add one.
- **Notes:** a `Notes` or `Remarks` column goes on the line's Notes.
- **Students:** when what you pasted names students, **Keep the students and missions that were pasted** (ticked to start with) hardcodes the ones FAIS knows, with their mission and callsign. A name that is no FAIS student, or could be more than one, is left off its line and listed. Untick it to get the lines only.
- **Dates:** a line with just a time goes on the day you pick. When lines have their own dates (a date and time in the ETD, a `Date` column, or a date on a row of its own above them), **Keep the dates that were pasted** puts each on its own date and adds a tab for a new day. It starts ticked, unless one of the dates is before the board's first day (yesterday's lines copied to fly again): then they all go on the day you pick. A date more than five years from today is not read as a date (tail numbers like `03-3678` look like one).

Anything that pastes as rows of tab-separated cells is read the same way. Text with no tabs in it is split on `|`, else on runs of two or more spaces.

## Update Syllabi

**Update Syllabi** (toolbar) brings each student's syllabus in line with a training file. Pick the file and FAIS works out which one it is from its headings:

- **The day's flying schedule** (a tab with Student, Mission and Line Status columns). Its **Flying** and **Sims** tabs are read; the other tabs are ignored. For each FAIS student on it:
  - Line Status **CM** or **EXEC**: the line's mission is marked complete, with the line's Instructor and ETD (Start Time on the Sims tab).
  - Line Status **INC** or **CX**: the mission is made not complete (its IP and ETD are cleared).
  - Any other status, or none: nothing changes.
  - If the same student flies the same mission more than once that day, a complete line wins over an INC / CX one.
- **The Big Board** (a Student Name column, then a block of columns for each event: date, status, grade, IP). For each FAIS student on it and each event in their syllabus:
  - Anything in the event's columns: the event is marked complete, with the IP and the date (`MM-DD-YYYY-HHMM`) as the ETD.
  - Nothing there: the event is made not complete, except an event FAIS has planned for later than now (the Big Board can't show it yet), which is left as planned.

**What it leaves alone:**
- Events that aren't in the student's syllabus. Most Big Board columns are academics, and they are simply ignored.
- People who aren't FAIS students. The flying schedule covers the whole wing.
- Unsat flags. Log a hook with the pre-run pop-up as before.

**Names** can be written any of the usual ways. `Quill, Casey B. [2d Lt]` (flying schedule), `Quill, Casey` or `Quill` (MasterData) and `Casey B. Quill` (Big Board) are all the same student.
- A name with a comma is last name, then first names.
- A name without one is read every way it can be:
  - first names, then the last name: `Casey B. Quill`, `Ana M. Vega Ortiz`;
  - a last name on its own: `Quill`, `Vega Ortiz`;
  - last name first (`Quill Casey B`), but only when nothing else fits and the first names agree.
- Ranks and titles (`[2d Lt]`, `2d Lt`, `Capt`), suffixes (`Jr`, `III`), case, periods, hyphens and extra spaces don't matter.
- A student matches on last name **and** first name (and middle name or initial as far as both have one). An initial matches the name it starts: `Quill, C.` matches `Casey B. Quill`. A different first name never matches: `Ann Quill` is not `Quill, Casey`.
- A student MasterData knows by last name only matches when exactly one person on the file can have that last name. A first name doesn't count: student `Casey` is not `Casey Quill`.
- A name that could be more than one student is left alone and listed.
- The IP is written the way MasterData's Instructors sheet spells them when they are on it, otherwise as the file has them, without the rank.

**Before anything is saved** you see what will change, student by student: events marked complete, events marked NOT complete (with the status, e.g. `(CX)`), IP / ETD updates, and each student's SimDebt and Discontinuity change. Then come the people, events and planned events left alone. The console lists everything. **Yes** saves right away:
- the changed events' Instructor, ETD and IsComplete cells on each student's tab in OutputSchedule (nothing else on the tab is touched; a student with no tab gets one);
- SimDebt in MasterData, moved by each changed event, the same way a scheduled event or a logged incomplete moves it;
- DiscontinuityScore in MasterData, moved by what the changes did to the student's strings (a blank cell stays blank and is counted at the next start).

Both files are saved or neither. If they can't be saved (still open), the change is kept for this run and Export writes it. Students already on lines stay there and are checked again against the new syllabi (their corner markers show any rule they now break).

## Discontinuity score

Each student has a **DiscontinuityScore**: how broken up their rides have been. It is counted from the same strings and counters as the String Tracker:

| Each | Points (SoftWeights heading, default) |
|---|---|
| 1-string | `Disc1String`, **+1** |
| unique counter | `DiscCounter`, **+1** |
| 3+ string (3, 4, 5+) | `Disc3PlusString`, **-1** |

A student who keeps getting a new IP (lots of 1-strings and counters) has a high score; a student who has had long strings has a low one.

**What it does:** when a line would **continue the student's string** (the *Continue String* rule: the ride makes a 2- or 3-string with that IP, a zipper back to the string included), the score is added on top, as its own line in the + / − list: `Discontinuity 4, 2 String +4`. So of two students who could stay with an IP, the one with the more broken-up history gets to. A negative score takes points off. String 4 / String 5, String Swap, Zipper (alternating counters included), Break String and Non-Counter lines don't get it.

**It is kept like SimDebt:**
- read from the **DiscontinuityScore** column of MasterData's Students sheet at start;
- moved by every ride that is scheduled (hardcoded lines, the scheduler's picks, wingmen and return legs), logged incomplete, re-planned, or changed by Update Syllabi: by what that ride does to the student's strings. Sims, solos and check rides don't count, as on the String Tracker;
- written back on **Export**, **Log Incomplete Event** and **Update Syllabi**. A number you type in yourself is kept and moved from there.

**A blank cell** (or no DiscontinuityScore column yet, the first time) is counted from the student's syllabus at start, and Export writes it. To have FAIS count a student's score again, clear their cell. The student's puck shows the score when you hover over it.

Add `Disc1String`, `DiscCounter` and `Disc3PlusString` columns to the SoftWeights sheet to change the points; a blank or missing one uses the default. A new weight applies to the rides from then on; clear the DiscontinuityScore cells to count everyone again with it.

## Add Student Absence

**Add Student Absence** (on the Pre-Run menu, and on the puck board's toolbar and File menu) blocks students off for a stretch of time: an appointment, leave, a duty. It does the same as typing a line on MasterData's **StudentAbsences** sheet, without opening Excel.

1. **Put the students in the box.** Any of these, as many students as you like:
   - drag a student from the list on the right into the box;
   - click a student (thick outline: you are holding them), then click the box; **Esc** lets go;
   - double-click a student;
   - copy names (a column in Excel, a list in an email) and press **Ctrl+V**, or **Paste names**. One name per line or cell. Names are matched like *Update Syllabi* does (`Casey B. Quill` or `Quill, Casey [2d Lt]` is `Quill, Casey`); a name that is no one, or more than one student, is listed under the box.

   A student you were holding on the board starts in the box. Drag a student back to the list, or press their **x**, to take them out.
2. **Pick the day** on the calendar. It starts on the day on screen (from the Pre-Run menu: the board's first day).
3. **Type the times** in **From** and **To**: 24-hour (`0730`, `1530`) or 12-hour with AM / PM (`0730 AM`, `0330 PM`; `330pm` and `3:30 p.m.` work too). **on** is the day it ends: the same day unless you change it, for an absence past midnight or over several days.
4. A **Reason** is optional (it shows on the student's puck and in the rule flag).

The box under the form says what will be added, or what is missing. **Add absence** then:
- puts the absence on the students straight away: their pucks show `ABS 0900-1130` on that day, the scheduler keeps them off every line inside it, and a line they are already on turns red (the status line names it);
- saves a line for each student to the StudentAbsences sheet (under the last line there, IsActive TRUE). MasterData open in Excel is saved and closed for the write, then opened again. If it can't be saved, the absence holds for this run and **Export** writes it (the export window lists it).

An absence a student already has (same start and end) is not added twice.

## Add Students

The FAIS module runs for months, and new students join the pipeline. **Add Students** (on the Pre-Run menu, and on the puck board's toolbar and File menu) adds them without leaving FAIS: the same pop-ups as **Add Students** in `RUNME.ps1`. Add a whole class at once from its Big Boards, type a few names, or both.

1. **Upload Big Boards...** and / or **type or paste the names**, then check the names in the box (change or take out any) and press **Next**.
   - **Upload Big Boards...** reads one or more Big Boards at once (hold Ctrl or Shift in the file picker; press it again to add more). Everyone on them goes in the box, written `Last, First` (`Casey B. Quill` is `Quill, Casey B.`, `Ana De La Cruz` is `De La Cruz, Ana`), once each: a student on two boards is one student. Students FAIS already has are left out. A message says how many students each board has, and why a file added no one (it is not a Big Board; a flying schedule lists the whole wing, so it never adds students).
   - **Type or paste** names, one per line, as `Last, First` (a column copied from Excel works). A rank in brackets is left off: `Gunn, Christopher [2d Lt]` is `Gunn, Christopher`.
2. FAIS says which lines it left out and why: a line that is not `Last, First`, a name listed twice, or a student it already has. **No** goes back to the names to fix them.
3. A name that looks like a student FAIS already has, spelled another way (`Quill, Casey B.` and `Quill, Casey`), or a name from a Big Board that could be one (FAIS knows a student only as `Vance` and the boards have two Vances), is asked about: **Yes** adds them as a new student, **No** leaves them out.
4. **Is anyone CAP or International?** **Yes** shows a list with a CAP and an International box for each student; **No** makes everyone FALSE in both.

Then, straight away and both files or neither (a file open in Excel is saved and closed for the write, then opened again):
- **MasterData's Students sheet** gets a row for each, under the last student: the next SPKey, SPName, IsCAP, IsInternational, Priority 1, UnsatSim / UnsatFlight / OnHold FALSE and SimDebt: 0, or, for a student from a Big Board, what their progress adds up to (counted the way FAIS counts it as events are flown). DiscontinuityScore is left blank (FAIS counts it). A name already on the sheet is left as it is.
- **OutputSchedule** gets a syllabus tab for each (from MasterData's Syllabus sheet). A typed name's tab is blank. A student from a Big Board starts with their progress: each event in their syllabus that a board has an entry for is complete, with the entry's IP (spelled the way the Instructors sheet has them) and its date as the ETD (the latest, when two boards have the event). Big Board columns that aren't syllabus events (academics) are ignored. A tab already there for that name is kept as it is, so a student coming back keeps their progress. With no OutputSchedule yet, **Export** makes the tabs, unless a student from a Big Board needs one: then OutputSchedule is made for the new students' tabs (Export adds the rest).
- **String Tracker:** their names go in the StudentName column (OutputSchedule's String Tracker when it has one, else MasterData's).
- They are in the student list on the board now, ready to hardcode or fill.

If a file can't be saved, no one is added; close it and try again.

**FAIS reads the first 200 students** on the Students sheet. When there are more, a window at start names the students left out, and **Add Students** warns when it takes the sheet past 200. Take students who have finished off the Students sheet so new ones are not left out.

## Changing a day you already exported

1. Open FAIS, click **Load a day...**, choose **Last exported schedule (OutputSchedule)** and the day (it is added to the board if it isn't there). Everyone goes back on the board where they were exported, hardcoded.
2. Change what changed (take a student off, swap an IP, add a line).
3. Press **Fill <day>** (the day on screen), change anything you like, then **Export**. Only the open lines are filled, and only that day is replaced in OutputSchedule. Other exported days are filled in as fixed context, so no student is double-booked or flown out of order; if your change breaks a line on another exported day, the status line says which.

## The puck board

| Area | What it does |
|---|---|
| **Add lines** box (top) | Type lines and press Enter. See *Typing lines* below. |
| **Add Bulk Lines** (top) | Asks for a start time, how many lines and the minutes between them (3 by default), then adds them to the day on screen: `0730`, `10` lines, `3` min gives 0730, 0733 ... 0757. Pick the line type too (an O&B gets its return leg). One **Ctrl+Z** takes the whole run off. |
| **Template / Copy previous day's lines** | Reuse a saved wave, or copy the last flying day's times, types and IPs. |
| **Load a day...** | Load one day from MasterData's Schedule sheet or from the last exported schedule. |
| **Paste lines...** | Put lines copied from Excel (the ETD, Sortie Type and Instructor columns) straight on the board. **Ctrl+V** on the board does the same. See *Paste lines*. |
| **Update Syllabi** | Pick the day's flying schedule or the Big Board; FAIS works out which it is and marks each student's events complete or not complete from it. See *Update Syllabi*. |
| **Add Student Absence** | Block students off for a stretch of time: drag, click or paste them in, pick the day on the calendar, type the times (`0730`, `1530` or `0330 PM`). See *Add Student Absence*. |
| **Add Students** | Students new to the pipeline: upload their Big Boards (several at once) and / or paste their names (`Last, First`), say who is CAP or International. They go on MasterData's Students sheet with a tab in OutputSchedule (blank, or with their Big Board progress), and in the student list now. See *Add Students*. |
| **Blue banner** | MasterData's Schedule sheet has lines the board doesn't: load them or keep the board's lines. |
| **Menu bar** (very top) | Every action in one place, with its key: File (load a day, paste lines, templates, Update Syllabi, Add student absence, Add students), Edit (undo, type lines, bulk lines, re-check), **Line** (what can be done to the selected line), Day, Fill, View, Help. |
| **Fill <day> / Fill all N days** (bottom) | Fill the open lines on the day on screen, or on every day on the board. The picks go on the board to move or change; the buttons stay for the next day. |
| **Clear fill / Re-fill** (bottom) | Shown when the day on screen has the scheduler's picks: take them off, or take them off and fill again. |
| **Export** (bottom) | Write the board as it stands (open lines as NEED SP) for the day on screen and every day filled since the board opened. It names the lines that go out flagged OVERRIDE before it writes anything. |
| **Line details** (under the days) | The selected line's student against every rule; **See options** ranks every student for that line. See *Line details* below. |
| **Colors** (top right) | A small window that says what every color on the board means (also Help > What the colors mean). |
| **Day tabs** | One tab per day. **Add day** builds several days at once; crew rest is checked across them. |
| **IP pucks** (left) | Drag onto a line's IP slot. The badge shows how many lines that IP has that day. Non-counter IPs (NC) are purple instead of blue, in the pool and on the lines. |
| **Student pucks** (right) | Drag onto a line's student slot to hardcode them. Badges: CAP, INTL, HOLD, U-SIM, U-FLT, ABS times, turns that day. Hover for the next events, sim debt, discontinuity score and priority. |

- **Two ways to put a puck on a line:** drag it onto the slot, or **click it to pick it up** (it gets a thick outline and a dark banner says what you are holding) and then **click the slot**. Hold **Ctrl** as you click the slot to keep holding the puck for another line; **Esc** or **Let go** puts it down. **Double-click** a puck to put it straight on the selected line.
- **Moving pucks:** drag between lines to move a puck (hold **Ctrl** to copy). Drop it back on its pool to take it off the line.
- **Nothing is checked while you drag or hold a student** (it used to color every slot, which was slow).
- **When you drop a student,** their hard and soft rules are checked once and the line is selected, so the **Line details** panel shows:
  - hard-rule flags (red ✖), for example `Turn time 2.8 hr < 3.25 hr minimum (vs 0730 FT5103)`, `Can't fly FE3102 yet: FT5001 has to be done first` (a sim whose prerequisite is the dollar ride) or `Only 13.5 hr since their last event the day before (Tue 1730 FT5104); crew rest needs 15 hr`. Each reason says what about the student or the line breaks the rule;
  - warnings, for example `Less than 3.5 hr TT, Flt/CC Approval Required`;
  - the **+ / −** score reasons, spelled out, for example `3 String (zipper over Lee) +10`, `Discontinuity 4, 3 String +4`, `Breaks 2 String w/ Lee −5` or `2 Flights and 2 Sims in last 5 Days −6`.
- **Rule breaks are allowed.** The line is hardcoded anyway and marked `OVERRIDE: ...` on the output. On the board you see it before Export: the row is tinted red, the student slot says **OVERRIDE** in red, the counts at the bottom say how many, and Export lists them when it asks to go ahead.
- **Corner marker** on every hardcoded student: green, amber, red, or grey while checking. Hover for the reasons; right-click for more (explain, take off, *Fly wing to...*, duplicate, delete line).
- **Mission dropdown:** `(auto)` picks the best-scoring event that passes the rules. Choose an event to hardcode it. After the events the student can fly on the line come the next ones they are **not opted for** yet (marked `(not opted)`), then **Type a mission...** for anything else.
- **A mission picked or typed in the dropdown that breaks a rule** (not opted, already flown, not in the syllabus, wrong line type) is explained before it goes on, with the mission the scheduler would put there: **Yes** puts the recommended mission on, **No** keeps yours (the line is flagged `OVERRIDE: Can't fly ... yet: ...` on the output), **Cancel** changes nothing. You always have the final say. A line typed with `sp:` and `m:` in the Add lines box goes on as typed and its rule check shows in Line details straight away.
- **Keyboard:** arrow keys on a mission dropdown open it; move with the arrows and press **Enter** to pick.
- **IFT / OFT lines** are never wingmen or direct support.

### Line details
Click anywhere on a line (or right-click it, or tab into it) to select it: it gets a blue outline, and the **Line details** panel under the days shows
- **left:** the line's student against the **hard rules** (✖ broken, or none broken), the **warnings**, and the **soft rules** (the + / − score reasons and the total), the same check you get after a drop. For an open line it explains that the scheduler fills it (or that Export writes it as NEED SP).
- **right:** press **See options** to check **every student against that line** and rank them: ✔ fits, ! fits with warnings, ✖ breaks a hard rule (with the first rule it breaks), each with the mission (auto) would pick and its score. Fits come first, best score first. The list fills in a few students at a time. Nothing is ranked until you ask (it takes a while), and a change to the board clears the list until you press See options again. **Hide rule breaks** leaves out the ✖ students.

Click a student in the list to see their full check on the left. **Double-click** them, or press **Put on this line**, to hardcode them there. Drag the bar above the panel to resize it; **Hide** (or View > Line details panel) closes it.

### Typing lines
| Type this | Get |
|---|---|
| `0730 DL` (or `730 dl`, `7:30 local`) | Day Local at 0730 |
| `1015 O&B` | O&B, plus its **O&B Return** 3 hr later (same IP, linked) |
| `1015 OB 1330` | O&B with the return at 1330 |
| `1330 RTN` | Return line linked to the latest O&B before it |
| `1300 OFT x2` | Two OFT lines (IFT works the same) |
| `0800 DL Jones sp:Smith m:FT5103` | IP Jones, student Smith hardcoded on FT5103 |
| `0730 DL, 0745 DL, 0800 DL` | Several lines at once |

**ETD box:** type a new time and press Enter. **Up/Down** moves it 5 min; **Shift+Up/Down** moves it 30 min. **Esc** cancels.

**Keys:**
- **Ctrl+L**: jump to the Add lines box
- **Ctrl+V**: paste lines copied from Excel (see *Paste lines*); in a box you are typing in it pastes there as usual
- **Ctrl+Z**: undo
- **Delete**: clear the selected slot
- **Ctrl+D** / **Ctrl+Delete**: duplicate / delete the selected line
- **Ctrl+PgUp** / **Ctrl+PgDn**: previous / next day
- **Esc**: let go of a puck you picked up
- **F5**: re-check everything
- **Ctrl+Enter**: fill all days; **Ctrl+Shift+Enter**: fill the day on screen

## Formations

A line whose student flies a formation ride (FF or AA) leads a **formation**. The scheduler gives it a **wingman**: another student on an open Day Local line taking off within `FormLookAhead` minutes (22) of it. With nobody to fly wing, the first of those lines becomes **Direct Support** (`Need Form SP`). A wingman you pair yourself (right-click > *Fly wing to...*) is kept as it is.

- **Two formation solos never fly together.** A formation solo (syllabus Type `FormSolo`, e.g. FF5201) has no IP in the student's jet, so the other jet needs one. Putting FF5201 with FF5201 breaks a hard rule: `No IP in either jet: FF5201 is a formation solo, and so is Smith, Al's FF5201 on the 0800 line. A formation needs an IP in at least one jet.` A wingman who has both the solo and a ride with an IP flies the ride with an IP instead (FF5101), and a solo lead with nobody to fly with an IP gets Direct Support.
- **The wingman flies the same kind of ride as the lead** when they have one: an Airmanship (AA) ride with an AA lead, a Formation (FF) ride with an FF lead.
- **A pair that doesn't match costs points, on both lines** (each shows in the + / − list):

  | The pair | Score (SoftWeights column) |
  |---|---|
  | Rides at different formation levels (the syllabus `Level` column), for example FF5001 with FF5103 | **Formation Level Gap**: `LevelDifference` for each level apart, always taken off, whatever its sign |
  | An Airmanship (AA) ride with a Formation (FF) ride | **AA vs FF**: `AAvFF`, default −50, always taken off |

  A lead with no wingman yet is scored against the ride another student could fly with it that costs the least, so an AA lead is steered away from times when only FF rides are left to fly with it.
- **Callsigns.** Each formation takes the next pair on the FormCallsigns sheet (`HAZE 11` lead, `HAZE 12` wing or Direct Support), starting over each day. Once a day is filled, each line's callsign box shows the callsign Export will write, in blue italics: the formation pairs, the IP's callsign on other lines, the O&B's on its return leg. Hover over it to see which formation a line belongs to. A callsign you type stays as typed, except on a formation's lines, which always take their pair.

`AAvFF` is an optional SoftWeights column: leave it out and −50 applies.

## Files

| Path | What |
|---|---|
| `FAIS.ps1` | Entry point and settings (`$BoardSettings`, `$OutputSettings`; the Teams copy is on and goes to the RUNME Teams folder, next to ATIS.xlsx) |
| `RUNME.ps1` | First-run setup: shortcuts, the ImportExcel copy, Add Students (upload Big Boards and / or paste names; also in FAIS: the Pre-Run menu and the board), and the Teams folder picker (saved to `TeamsLocation.txt`, which FAIS reads for where ATIS.xlsx and the Teams copy go) |
| `Modules\` | Code: engine (`SchedulingEngine`, `Syllabus`), board (`PuckBoard.xaml/.psm1`, `LoadDayDialog.xaml`, `BulkLinesDialog.xaml`, `PasteLinesDialog.xaml`, `AbsenceDialog.xaml`, `ExportResultDialog.xaml`, `BoardLogo.png` (the title-bar logo), `BoardModel`, `Assessment`), Excel in/out (`DataDownload`, `DataUpload`, `ExcelFiles`), Update Syllabi (`SyllabusImport`), pre-run pop-ups (`PreRunMenu`), helpers (`DataManipulation`) |
| `Boards\` | Autosaved board, one file per day (created on first run) |
| `Templates\` | Saved wave templates |
| `OldFunctions.psm1` | Legacy code, kept for reference only; not loaded |
| `Tests\` | Self-test and Pester suites |

The MasterData **Schedule** sheet is optional: without it, paste the lines from Excel (*Paste lines*), type them or use templates.

**Output settings** (`$OutputSettings` in FAIS.ps1):

| Setting | Default | What |
|---|---|---|
| `WriteAtis` | `$true` | Write ATIS.xlsx in the Teams folder from `TeamsLocation.txt` (else the Desktop) |
| `SaveAndCloseExcel` | `$true` | Save and close a workbook in Excel before FAIS writes it |
| `ReopenExcel` | `$true` | Open those workbooks again afterwards |
| `CloseAllExcelWorkbooks` | `$false` | Save and close *every* open workbook before writing, not just FAIS's (never-saved workbooks are left open) |
| `KeepPastDays` | `0` | Exported days MasterSchedule keeps before today |

## Checking an install

```
powershell.exe -STA -ExecutionPolicy Bypass -File .\Tests\Invoke-SelfTest.ps1
```
This checks the engine, an Excel round trip (temp files only) and the puck board window (it may flash briefly). It prints PASS/FAIL and exits 0 when everything passes. The developer suites (`Tests\*.Tests.ps1`) need Pester 5. `DataIO.Tests.ps1` also needs ImportExcel and is skipped without it.

## Strings and counters

The scheduler follows the AETCI instructor continuity rules, counted the same way as the **String Tracker**:

- **An IP who flies a sortie with a student is a counter**, and that sortie is part of a string. Three sorties in a row with one counter is the goal; a 2 or 4-sortie string is acceptable (to prevent BITs); 5 or more is not.
- **Each category (FT, FF, AA) is its own string**, in mission order. A new category starts a new string.
- **One different counter in between doesn't break a string.** `Lee, Lee, Ortiz, Lee` is a 3-string with Lee. Two different counters in a row end it.
- **Non-counters** (supervisors, `IsCounter` FALSE on the Instructors sheet) score 0, break no strings and aren't counters, unless they fly the student two rides in a row: then they count, for that student, and their 2-string can be zippered or broken like anyone's.
- **Sims, solos and check rides** are left out entirely.
- **Counter limit:** the AETCI limit is **6 counters in Fundamental** (FT, FF) and **3 in Airmanship** (AA). FAIS does not enforce it (it is not a hard rule); the score reasons show where a student stands, for example `Diaz is a new counter (4 of 3 Airmanship counters)`.

How a ride with that IP scores (SoftWeights column in brackets):

| The ride | Score |
|---|---|
| Continues a string to 2 or 3 rides, a zipper return (`Lee, Lee, Ortiz` + Lee) included | **Continue String** (`ContString`) |
| Makes it a 4-string / 5+ string | **String 4** (`String4`) / **String 5** (`String5`) |
| The zipper ride itself (`Lee, Lee` + Ortiz): Lee's 2-string waits on the next ride | **Zipper** (`Zipper`) only. Not Break String |
| Really ends a 2-string (two different counters in a row: `Lee, Lee, Ortiz` + Smith) | **Break String** (`BreakString`). A one-ride IP, or a string already 3+, has nothing to lose |
| Ends a 2-string to make a new 2-string (`Lee, Lee, Ortiz` + Ortiz) | **String Swap**, 0: even |
| Alternating counters (`Lee, Ortiz, Lee` + Ortiz, and on: `Lee, Ortiz, Lee, Ortiz` + Lee ...) | **Zipper** (`Zipper`) only, instead of Continue String: it is not a string |
| A non-counter who didn't fly the ride before | **Non-Counter**, 0 (the `NonCounter` column is no longer used) |
| An IP who already counts in this phase | **Counter Continuity** (`CounterContinuity`) |
| A new counter | **New Counter** (`NewCounter`, default 0; shown when it scores or for the phase's last counter) |

`NewCounter` is an optional SoftWeights column: leave it out and the default applies.

## Scoring changes from the old version
These are deliberate fixes, so expect some different picks:
- **Non-Counter now applies:** an IP's `IsCounter` is read. A blank cell counts as a counter.
- **OFT/IFT mismatch penalty now applies:** `OFTIFTPen` is read from SoftWeights.
- **Picks count toward turns:** students the scheduler picks are marked complete, so turn time and triple turns see them.
- **Hardcoded lines later in the day hold the student's time,** so earlier fills respect them.
- **SimDebt moves for every scheduled event:** hardcoded lines, wingmen and return legs included.
- **Taking an event back only takes back its own SimDebt:** for an event logged incomplete, or a planned event on a day being re-planned. A SimDebt you set by hand in MasterData is no longer recalculated from scratch.
- **Unsats clear themselves** once the schedule has the right re-sim or flight (see *Data in and out*).
- **Formation callsigns** restart at the first FormCallsigns pair each day.
- **The formation level gap is always a penalty,** on both lines of a formation: `LevelDifference` comes off for each level apart, whatever its sign. It used to be (wing level − lead level) × LevelDifference on the wingman only, so a gap one way could earn points.
- **AA vs FF** (new): an Airmanship ride flying with a Formation ride costs `AAvFF` (−50). The wingman flies the lead's kind of ride (AA with AA, FF with FF) when they have one.
- **Two formation solos never fly together** (new hard rule, see *Formations*).
- **Teams day sheets** are replaced when a day is exported again (they used to keep the old lines too).
- **SimDebt** is written to the MasterData column headed `SimDebt` (column P only when there is no such heading).
- **Discontinuity score** (new): a Continue String also gets the student's DiscontinuityScore, so students with a lot of 1-strings and counters are kept with an IP first (see *Discontinuity score*).
