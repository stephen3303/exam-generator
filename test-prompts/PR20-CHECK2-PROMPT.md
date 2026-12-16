# Second check on any free review VM: PR 20 (Select all on Export, sidebar, Recent activity), changed parts only

A session on VREVIEW-01, 02 or 03 fetches this file's branch and follows everything below the line.

---

You are testing the Exam Generator, a Microsoft Access app, on this Windows VM. Test only:
- Make no code changes.
- Merge nothing.
- Never push to `main`, to the branch under test, or to any branch except the report branch named at the end.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access and Excel (desktop, 2016 or later / Microsoft 365) must be installed. Excel is needed for the export in item 3.
- Close every Access and Excel window. In Task Manager, end any leftover `MSACCESS.EXE` or `EXCEL.EXE`.
- Open Excel once by hand and close it, so a first-run prompt can't stall the hidden Excel later.

## 1. Get the code
Test branch `claude/eg-header-activity-1797422192` (PR 20) as it is. It is `main` (with PR 16 and PR 18) plus small fixes: Select all and Select none on Export the question bank (the first PR 20 check stopped on an error there), the whole app name and subtitle in the sidebar, and shorter Recent activity rows on the Dashboard. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`. It holds the larger demo data seed (PR 12: six topics, 80 approved questions, 13 exams), the question bank Excel export and import (PR 5) and the page-marking fix (PR 11).

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-header-activity-1797422192 https://github.com/stephen3303/exam-generator.git $HOME\eg-pr20b-test
cd $HOME\eg-pr20b-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-header-activity-1797422192` and `git reset --hard origin/claude/eg-header-activity-1797422192` in it instead. `git log` should print commit `cff1d9f`, or a later one on that branch; record what it prints.

## 2. Build a fresh data file, seed it, build the app
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1 -NoDocs
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1 -NoDocs` skips the Word documents (PR 20 doesn't touch them) and should end with `Seeded:` and a report. Copy the whole report.
- `build.ps1` should end with `Built:`.

Any other ending is a failure: report the full output and stop.

**Personnel file:**
- If `seed-demo.ps1` says this VM already has one and it can't find you, run it again with `-NoDocs -OwnerUser <your sign-in name>`.
- If Personnel is not yours to use, delete `access\Personnel` and run the four commands again.
- The made-up people's password is `ExamDemo-2026`.

Then trust the build folder:
```powershell
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenPR20'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```
If the app opens with a yellow security bar, press **Enable Content**.

## 3. Check each fix
PR 20 changes only the sidebar heading, the opening screen's subtitle, Select all and Select none on Export the question bank, and the wording of Recent activity rows on the Dashboard. So test only those, plus a short smoke test. Do not walk the other pages and take no other screenshots. Sign in as the owner (the admin).

Maximize Access at 1920 wide (record the size). Do items 1 to 5 there. Then make the window about 1260 wide and do item 6 only.

1. **Opening screen**: as the app opens, the line under the name reads "Questions and exams". (Record what you saw; no screenshot needed if it passes.)
2. **Sidebar**: the name at the top reads "Exam Generator" in full, with nothing cut, and sits level with the collapse button beside it. The line under it reads "Questions and exams" in full. Collapse the sidebar and open it again: both are still whole. Take one screenshot of the sidebar.
3. **Export** (last time **Select all** here showed "a function containing the wrong number of arguments"): on Question bank, open Export the question bank. Click **Select none**: every topic is unticked and no error appears. Click **Select all**: every topic is ticked, the turned-off one included, and no error appears. Take one screenshot of the dialog after Select all. Export the bank (every topic) to an Excel file. Do not import it.
4. **Recent activity**: on Admin: People and routing, pick a made-up person, give them one role and take it away again. Open the Dashboard. Recent activity shows "Exported questions" and "Changed access" in full, no row in the What column is cut short, and every row's Who column shows a last name and first initial, such as "Brooks, T.", in full. Take one screenshot of Recent activity.
5. **Smoke test and Error log**: the Question bank, Exams and Admin pages each open once without an error message. Then open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.
6. **At about 1260 wide**: look at the sidebar and the Dashboard's Recent activity only. The name, subtitle, What and Who text are still whole. Take one screenshot of the Dashboard.

## 4. Report
Write `review/reports/pr20b-test-<date>.md` with the VM's name, display size and Windows display scaling, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 6 with notes, the Error log rows, and every message's exact text for any FAIL. Put screenshots in `review/reports/screenshots/pr20b-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-pr20b`, and push that branch. Do not open a pull request. Do not merge it.

Name "Second Access check for PR 20" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 6 pass.
