# Check on any free review VM: PR 22 (list columns on Approvals and Exams)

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
Test branch `claude/eg-list-columns-1797430328` (PR 22) as it is. It is `main` (release 1.0.0 plus PR 15) with one change: on Approvals and Exams, the list tables no longer cut names. The main column (the question, or who the exam is for) takes the width the window gives, the columns after it stay at the right edge, and rows are two lines high so topics, authors and templates wrap. It changes the shared table code in the UI kit, so every page with a table gets a quick look too. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-list-columns-1797430328 https://github.com/stephen3303/exam-generator.git $HOME\eg-cols-test
cd $HOME\eg-cols-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-list-columns-1797430328` and `git reset --hard origin/claude/eg-list-columns-1797430328` in it instead. `git log` should print commit `db1e4f0`, or a later one on that branch; record what it prints.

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

## 3. Check each fix
Sign in as the owner (the admin). Maximize Access at 1920 wide and record the size. Do items 1 to 6 there, then make the window about 1260 wide and do items 1 to 3 again. Take the screenshots named below, and of anything wrong.

1. **Approvals, Questions tab**: every row is two lines high. The Question column is the wide one. Topic and Author show in full, wrapping onto the second line where needed, for example "Rivera, Sam (CWO2)" and "Engineering Fundamentals". The Kind pill sits under its caption at the right. Every caption (#, Question, Topic, Author, Kind) is whole, with its filter funnel. Click a row: the detail on the right shows it. Screenshot the page.
2. **Approvals, Exams tab**: rows are two lines high. Exam for and Template show in full, wrapping where needed. Step and Waiting since sit under their captions at the right, and every caption is whole. Screenshot the page.
3. **Exams page**: rows are two lines high. Exam for and Template show in full, for example "Engineering Training Unit (demo)" and "Deck and Hazmat Qualification". Status, Waits on and Created sit under their captions, and every caption is whole, including "WAITS ON" and "CREATED". Pick an exam: in the detail on the right, the Topics list shows "Engineering Fundamentals" and "Communications and Security" in full (wrapped), and the Signed off by names in full. Screenshot the page.
4. **Scroll bar and sorting**: on the Exams page at 1920, make the window shorter (restore it and drag its bottom edge up) until the list shows a scroll bar. The Status, Waits on and Created values still sit under their own captions; record how far off they are if not. Click the Created caption twice: the list sorts by date, newest and then oldest first. Screenshot the list with its scroll bar.
5. **Other tables, quick look (1920 only)**: open each other page once: Dashboard, Question bank, My settings, Statistics, Topics, Templates, People and routing, Rules and lists, Help topics and Logs. Each table's columns sit under their captions and nothing looks broken. One screenshot per page is enough only if something looks wrong.
6. **Error log**: open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/cols-test-<date>.md` with the VM's name, display size and Windows display scaling, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 6, with items 1 to 3 at both sizes, and notes, the Error log rows, and every message's exact text for any FAIL. Put screenshots in `review/reports/screenshots/cols-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-cols`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access check for PR 22 (list columns)" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 6 pass.
