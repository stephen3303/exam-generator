# Check on VREVIEW-02 (or any free review VM): PR 26's three display fixes

A session on VREVIEW-02 (VM 3's Claude sign-in has expired; any free review VM works) fetches this file's branch and follows everything below the line. Run it when that VM is not busy with SABER or MG work. It looks only at the three display items the last PR 26 check failed (report review/2026-12-23-polish-check); the VM test runner already builds, seeds and tests the rest. Short: three items. No Outlook steps: keep emails off throughout.

---

You are testing the Exam Generator, a Microsoft Access app, on this Windows VM. Test only:
- Make no code changes.
- Merge nothing.
- Never push to `main`, to the branch under test, or to any branch except the report branch named at the end.
- No Outlook tests: leave emails off, and skip anything that would send one.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access and Word (desktop, Microsoft 365) must be installed.
- If Access or Word is open for another session's run (a SABER, MG or other check still working), stop here and report that the VM is busy; don't close it. Otherwise close every Access and Word window, and in Task Manager end any leftover `MSACCESS.EXE` and `WINWORD.EXE`.

## 1. Get the code
Test branch `claude/eg-release-polish-1797856437` (PR 26) as it is. It is `main` (1.1.0) with fixes for the 17 small findings of the 1.1.0 release check. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-release-polish-1797856437 https://github.com/stephen3303/exam-generator.git $HOME\eg-pr26-display
cd $HOME\eg-pr26-display\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-release-polish-1797856437` and `git reset --hard origin/claude/eg-release-polish-1797856437` in it instead. `git log` should print commit `6f41fc9`, or a later one on that branch; record what it prints.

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
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenPr26'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```

## 3. Items
## 3. Items
1. **Wrapped cells, no strip (was item 3).** As the owner, **Question bank**, window restored and sized 1260 x 1150. Type `the` in the search box. Look at every row (scroll through all of them): under the third line of a row there must be no yellow strip, however thin, and the last line's descenders (g, y, p, commas) must not be cut. The last check saw the strip under Q100, Q85, Q66, Q48, Q46, Q21 and Q18; zoom a screenshot on those. Then maximize (1920) and look again. Also look once at Approvals (Questions tab) and Exams at 1260: no tops of an extra line, no cut descenders.
2. **Approvals detail (was item 4).** Maximize (1920). As the owner, Approvals, Questions tab, pick Q89 or any submitted question. "Written by <name>." and "Submitted by <name> at hh:nn on d mmm." show whole on two lines. Hovering the text shows **no** tooltip now (the one that ran off the screen was removed); that is the expected result. Screenshot it.
3. **My reviews info box (was item 7).** Sign in as `achen`, My reviews, pick a topic. The info box above the questions shows its whole text at 1920 and at 1260, and hovering it shows no tooltip. Screenshot both sizes.

Then, as the owner, **Admin: Logs**, Error log tab: copy every row. It should be empty.

## 4. Report
Write `review/reports/pr26-display-<date>.md` with the VM's name, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 3 with notes, and the Error log rows. Put screenshots in `review/reports/screenshots/pr26-display-<date>/`. Commit only those new files on a new branch `review/<date>-pr26-display` and push that branch. No pull request, no merge.

End with a two-line summary: did it build and seed; did items 1 to 3 pass.
