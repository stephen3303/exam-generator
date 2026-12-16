# Third check on VREVIEW-03: PR 22 (list columns), values under their captions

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
Test branch `claude/eg-list-columns-1797430328` (PR 22) as it is. The second check (report `review/2026-12-16-cols2`, commit `8df48e0`) passed everything except alignment: on lists whose rows all fit (no scroll bar), and at 1260 wide, the values after the wide column sat 15 to 19 px right of their captions. Commits `69f6494`, `d8439a7` and `5716d9c` place those columns in code, so they no longer depend on the scroll bar or the window width. Check only alignment (part 3); the rest passed. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-list-columns-1797430328 https://github.com/stephen3303/exam-generator.git $HOME\eg-cols-test
cd $HOME\eg-cols-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-list-columns-1797430328` and `git reset --hard origin/claude/eg-list-columns-1797430328` in it instead. `git log` should print commit `5716d9c`, or a later one on that branch; record what it prints.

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

## 3. Check the alignment
Sign in as the owner (the admin). Record the display size and scaling. "Under its caption" means the value's left edge (a pill's centre for Status and Kind) is within 3 px of its caption's, measured on the screenshot. For every item, record the offsets you measure, not only PASS or FAIL, and take the screenshots named.

Expected on purpose: a list shows its vertical scroll bar only when its rows don't all fit. When it shows, it sits in a strip left free at the right and covers no value.

1. **Approvals, Exams tab** (4 rows, all fit): at 1920 maximized and at about 1260 wide, Template, Step and Waiting since are under their captions. Screenshot both.
2. **Approvals, Questions tab**: at 1920 maximized (rows fit), then with the window about 820 high so it scrolls, then at about 1260 wide: Topic, Author and the Kind pill are under their captions each time, and with the scroll bar showing the Kind pill is not covered by it. Screenshot each.
3. **Exams page**: with All (13 rows, scrolls) and with the SME review filter (2 rows, fit), at 1920 maximized and at about 1260 wide (four cases): Template, the Status pill, Step and Created are under their captions, and "Deck Department Training (demo)" and the other names show in full. Screenshot each.
4. **Question bank**: at 1920 maximized and at about 1260 wide, Topic, Type, Difficulty and the Status pill are under their captions. Then filter or search the list down to two or three questions (so they fit) and check again at 1920. Screenshot each.
5. **Resizing while hidden**: on Approvals, show the Questions tab with the window maximized. Restore the window to about 1260 wide, then pick the Exams tab: its values are under their captions. Maximize again and pick the Questions tab: same. Then collapse the sidebar and open it again on the Exams page: the values follow their captions both times. Screenshot the Exams tab after the switch and the Exams page with the sidebar collapsed.
6. **Other tables, quick look (1920 only)**: open Dashboard, Statistics, Topics, Templates, People and routing, Rules and lists, Help topics and Logs once each. Each table's columns sit under their captions, a long list shows a scroll bar and a short one doesn't, and nothing looks broken. Screenshot only what looks wrong.
7. **Error log**: open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/cols-check3-<date>.md` with the VM's name, display size and Windows display scaling, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 7 with the offsets measured, notes, the Error log rows, and every message's exact text for any FAIL. Put screenshots in `review/reports/screenshots/cols-check3-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-cols3`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access check 3 for PR 22 (list columns)" in the report and the commit message. If this session has a Linear tool, try to file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); if that fails or there is no tool, put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 7 pass.
