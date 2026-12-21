# Check on VREVIEW-03: PR 26 (the 1.1.0 release check's small fixes)

A session on VREVIEW-03 fetches this file's branch and follows everything below the line. Run it when VM 3 is not busy with SABER or MG work. It is short: only the pages PR 26 changed. No Outlook steps: keep emails off throughout.

---

You are testing the Exam Generator, a Microsoft Access app, on this Windows VM. Test only:
- Make no code changes.
- Merge nothing.
- Never push to `main`, to the branch under test, or to any branch except the report branch named at the end.
- No Outlook tests: leave emails off, and skip anything that would send one.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access and Word (desktop, Microsoft 365) must be installed.
- Close every Access and Word window. In Task Manager, end any leftover `MSACCESS.EXE` and `WINWORD.EXE`.

## 1. Get the code
Test branch `claude/eg-release-polish-1797856437` (PR 26) as it is. It is `main` with small fixes for what the 1.1.0 release check found. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-release-polish-1797856437 https://github.com/stephen3303/exam-generator.git $HOME\eg-polish-test
cd $HOME\eg-polish-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-release-polish-1797856437` and `git reset --hard origin/claude/eg-release-polish-1797856437` in it instead. `git log` should print commit `ae965ae` (PR 26 with main merged in), or a later one on that branch; record what it prints.

## 2. Build a fresh data file, seed it, build the app
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1 -NoDocs
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1 -NoDocs` should end with `Seeded:` and a report. Copy the whole report.
- `build.ps1` should end with `Built:`.

Any other ending is a failure: report the full output and stop.

**Personnel file:**
- If `seed-demo.ps1` says this VM already has one and it can't find you, run it again with `-NoDocs -OwnerUser <your sign-in name>`.
- The made-up people's password is `ExamDemo-2026`. To sign in as someone else, use **Sign out** in My settings.

Then trust the build folder and start the app:
```powershell
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenPolish'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```
Maximize the Access window (1920 wide) unless an item says otherwise.

## 3. Items
1. **Question editor.** As the owner, Question bank, **New question**.
   - With Type on **True/False**, **Add option** and the part box beside it should be disabled. Switch Type to **Multiple choice**: both should become enabled. Switch back to True/False: disabled again. Screenshot both states.
   - With everything else empty, press **Submit**. The message should start with a capital letter: "The new question can't be submitted yet:". Copy its exact text. Close the editor without saving.
2. **Word copy, true/false.** As the owner, on **Exams**, pick an approved exam (E1 to E4) and use **Download a copy**. Open the Word file and find a true/false question (a statement with no lettered options, for example about water on an electrical fire or a watertight door). Under it there should be a line "Circle one:    True    False", indented like options, and the page's marking should still cover it. No answer may show anywhere. Try the approved exams until one holds a true/false question; say which. Screenshot the question in Word. Close Word.
3. **Approvals detail.** As the owner, open **Approvals**, Questions tab, and pick a question that has been submitted. Under its number:
   - the first line reads "Written by <name>.";
   - the second line reads "Submitted by <name> at hh:nn on d mmm.";
   - nothing is cut off at the right or the bottom, and the line below ("Waiting on ...") does not overlap them. Hover the text: the tooltip holds the whole sentence on one line.
   Check this at 1920 and with the window restored to 1260 wide. Screenshot both.
4. **Avatar initials.** Wherever an avatar (initials in a circle) shows for **Alex Chen** (`achen`, listed as "Chen, Alex (LT)"), for example on Approvals for a question achen wrote, or in the sidebar while signed in as achen, it should read **AC**, not "C(". Record each place you saw it and what it read. Screenshot one.
5. **My reviews.** Sign in as `achen`. Open **My reviews**, the Open chip.
   - The **Exam for** column: a long name wraps onto a second line instead of being cut. Screenshot the list.
   - Pick a topic of an exam with nothing signed off yet (E13 if listed). In its questions, pick one and use **Swap**; in the swap list pick a question whose note says it was given lately, if any, and swap. The swapped row's **Note** pill should read "Swapped" or "Swapped, given lately" in full, with no letters cut at either end. Screenshot it.
   - With at least three topics in the Open list, pick one in the middle and **Sign off**. After the toast, the topic that was just below it should be picked, not the first row. Then pick the last topic in the list and sign it off: the one above it should be picked. Record which rows were picked. If fewer than three are listed, say so and do what the list allows.
6. **Error log.** As the owner, open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/polish-check-<date>.md` with the VM's name, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 6 with notes, every message's exact text, and the Error log rows. Put screenshots in `review/reports/screenshots/polish-check-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-polish-check`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access check for PR 26 (release check fixes)" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 6 pass.
