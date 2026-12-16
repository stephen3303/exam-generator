# Third check on any free review VM: PR 20 (sidebar captions after collapse, turned-off topic name), changed parts only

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
Test branch `claude/eg-header-activity-1797422192` (PR 20) as it is. The second check passed everything except one thing: after collapsing and reopening the sidebar, the hidden "My reviews" caption was drawn over "Approvals". This branch fixes that in the shared sidebar code (only captions of items the person can see show when the sidebar opens, and none show on the collapsed rail), and renames the demo seed's turned-off topic so the export dialog no longer shows "(turned off) (off)". Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-header-activity-1797422192 https://github.com/stephen3303/exam-generator.git $HOME\eg-pr20c-test
cd $HOME\eg-pr20c-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-header-activity-1797422192` and `git reset --hard origin/claude/eg-header-activity-1797422192` in it instead. `git log` should print commit `c5434a1`, or a later one on that branch; record what it prints.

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
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenPR20c'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```
If the app opens with a yellow security bar, press **Enable Content**.

## 3. Check each fix
This change touches the sidebar (shared by every page) and one demo topic's name. So test those only, plus the Error log. Take screenshots only of the sidebar and of anything wrong. Maximize Access at 1920 wide and record the size; one size is enough, as the sidebar is the same width at every size.

1. **Owner, sidebar on every page**: sign in as the owner (the admin; you have DH, XO and SM but no SME role, so **My reviews** must not show). With the sidebar open, take one screenshot of it. Then open each page in the sidebar in turn, and on each one collapse the sidebar and open it again. Every time, each caption sits beside its own icon, no two captions overlap, and "My reviews" never appears. Take one screenshot of the sidebar after the last reopen.
2. **Collapsed rail**: collapse the sidebar, then open **Admin: People and routing**, pick a made-up person, give them one role and take it away again, all with the sidebar still collapsed. The rail shows icons only, with no caption text on or beside it. Open the sidebar: captions are right as in item 1.
3. **Start collapsed**: leave the sidebar collapsed and close Access. Open `build\ExamGenerator.accdb` again (your Windows account signs you in as the owner; if a sign-in page shows, pick yourself). The sidebar opens collapsed with icons only and no caption text. Open it: captions are right as in item 1.
4. **SME sidebar**: use **My settings**, then **Sign out**, and sign in as `achen` (LT Alex Chen, SME; password `ExamDemo-2026`). The sidebar shows **My reviews**, and no Approvals or Admin pages. Collapse and reopen it on two pages, including My reviews: the captions are right each time. Take one screenshot of the sidebar. Sign out and sign back in as the owner (if you don't know the owner's password, close Access and open the app again; your Windows account signs you in).
5. **Turned-off topic name**: on Question bank, open Export the question bank. The turned-off topic reads "Legacy Seamanship (off)", with "(off)" once. Cancel; export nothing.
6. **Error log**: open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/pr20c-test-<date>.md` with the VM's name, display size and Windows display scaling, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 6 with notes, the Error log rows, and every message's exact text for any FAIL. Put screenshots in `review/reports/screenshots/pr20c-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-pr20c`, and push that branch. Do not open a pull request. Do not merge it.

Name "Third Access check for PR 20" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 6 pass.
