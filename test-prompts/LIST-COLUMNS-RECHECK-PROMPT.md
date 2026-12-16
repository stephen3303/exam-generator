# Short recheck on VREVIEW-03: PR 22 (list columns), only what changed since the first check

A session on VREVIEW-01, 02 or 03 fetches this file's branch and follows everything below the line.

---

You are testing the Exam Generator, a Microsoft Access app, on this Windows VM. Test only:
- Make no code changes.
- Merge nothing.
- Never push to `main`, to the branch under test, or to any branch except the report branch named at the end.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access (desktop, 2016 or later / Microsoft 365) must be installed.
- Close every Access window. In Task Manager, end any leftover `MSACCESS.EXE`.

## 1. Get the code
Test branch `claude/eg-list-columns-1797430328` (PR 22) as it is. The first check (report `review/2026-12-16-cols`, commit `db1e4f0`) found cut captions, clipped three-line names, values sliding off their captions when a scroll bar showed, and a narrow Question column in the Question bank. Commits `9d55147` and `8df48e0` fix those. Check only what they changed (part 3); everything else passed the first time. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-list-columns-1797430328 https://github.com/stephen3303/exam-generator.git $HOME\eg-cols-test
cd $HOME\eg-cols-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-list-columns-1797430328` and `git reset --hard origin/claude/eg-list-columns-1797430328` in it instead. `git log` should print commit `8df48e0`, or a later one on that branch; record what it prints.

## 2. Build a fresh data file, seed it, build the app
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1 -NoDocs
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1 -NoDocs` skips the Word documents (PR 22 doesn't touch them) and should end with `Seeded:` and a report. Copy the whole report.
- `build.ps1` should end with `Built:`.

Any other ending is a failure: report the full output and stop.

**Personnel file:**
- If `seed-demo.ps1` says this VM already has one and it can't find you, run it again with `-NoDocs -OwnerUser <your sign-in name>`.
- If Personnel is not yours to use, delete `access\Personnel` and run the four commands again.
- The made-up people's password is `ExamDemo-2026`.

Then trust the build folder:
```powershell
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenCols'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```
If the app opens with a yellow security bar, press **Enable Content**.

## 3. Check what changed
Sign in as the owner (the admin). Maximize Access at 1920 wide and record the size. Do items 1 to 7 there, then make the window about 1260 wide and do items 1, 2, 4 and 5 again. Take the screenshots named below, and of anything wrong.

Expected on purpose: on the Exams page, both Approvals tabs and the Question bank, the list keeps its vertical scroll bar even when every row fits. That is what keeps the columns under their captions; don't fail it.

1. **Approvals, Exams tab**: rows are three lines high. Exam for and Template show in full, wrapping where needed. Every caption is whole, including "STEP" and "WAITING SINCE", each with its filter funnel. Step and Waiting since sit under their captions. Screenshot the page.
2. **Exams page**: rows are three lines high. "Deck Department Training (demo)", "Engineering Training Unit (demo)" and "Deck and Hazmat Qualification" show in full with no line cut off at the bottom. The column once called "Waits on" is now "Step". Every caption is whole, including "STEP" and "CREATED". Screenshot the page.
3. **Values under captions (1920 only)**: on the Exams page, with the window maximized (all rows fit), the Status, Step and Created values sit under their own captions. Then restore the window and drag its bottom edge up until there are more rows than fit, and check again. In both cases record how far any value is off its caption; within 3px is a PASS. Do the same on Approvals, Questions tab (Kind pill under KIND). Screenshot each.
4. **Approvals, Questions tab**: Topic, Author and the Kind pill show in full and every caption is whole. The Question column is a little narrower than before (it now always allows for the scroll bar); record roughly how many words fit on a line at each size. Screenshot the page.
5. **Question bank**: rows are three lines high. The Question column is the wide one, with no large empty gap before Status. Every caption is whole, including "TOPIC", "TYPE" and "DIFFICULTY". Topic names show in full, wrapping where needed. Screenshot the page.
6. **Logs and Statistics**: on Admin: Logs, the Logs tab's "WHO" caption is whole and names fit. On Statistics, the topic table shows "Communications and Security" in full. Screenshot both.
7. **Error log**: open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/cols-recheck-<date>.md` with the VM's name, display size and Windows display scaling, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 7, with items 1, 2, 4 and 5 at both sizes, and notes, the Error log rows, and every message's exact text for any FAIL. Put screenshots in `review/reports/screenshots/cols-recheck-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-cols2`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access recheck for PR 22 (list columns)" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 7 pass.
