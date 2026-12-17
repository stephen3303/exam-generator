# Fourth check on VREVIEW-03: PR 22 (list columns), error log only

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
Test branch `claude/eg-list-columns-1797430328` (PR 22) as it is. The third check (report `review/2026-12-16-cols3`, commit `5716d9c`) passed every alignment item; its only fail was 40 Error log rows of error 2465 from `modKitUI.GridPlaceFill`. Those were false: the code looked for controls that may not exist and then read the leftover error. Commit `0c54c89` fixes that. This is a short check: do the same page moves as check 3, then confirm the Error log stays empty. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-list-columns-1797430328 https://github.com/stephen3303/exam-generator.git $HOME\eg-cols-test
cd $HOME\eg-cols-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-list-columns-1797430328` and `git reset --hard origin/claude/eg-list-columns-1797430328` in it instead. `git log` should print commit `0c54c89`, or a later one on that branch; record what it prints.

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

## 3. Check the error log
Sign in as the owner (the admin). Make sure **Admin: Logs**, Error log tab, shows 0 entries before you start (the seed ends with "Error log rows: 0").

1. **Move around the four lists** (no screenshots needed unless something looks wrong):
   - Approvals: Questions tab, then Exams tab, maximized. Restore the window to about 1260 wide, switch tabs both ways, maximize again.
   - Exams page: All, then the SME review filter; collapse the sidebar and open it again; restore to about 1260 wide and maximize again.
   - Question bank: open it, filter to Rejected and back to All, restore to about 1260 wide and maximize again.
   - Click a few rows on each list.
2. **Spot check**: on the Exams page at 1920 maximized, Template, Step and Created still start within 3 px of their captions. One screenshot.
3. **Error log**: open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/cols-check4-<date>.md` with the VM's name, display size and Windows display scaling, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 3 (with the offsets for item 2), the Error log rows, and every message's exact text for any FAIL. Put screenshots in `review/reports/screenshots/cols-check4-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-cols4`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access check 4 for PR 22 (list columns)" in the report and the commit message. If this session has a Linear tool, try to file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); if that fails or there is no tool, put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 3 pass.
