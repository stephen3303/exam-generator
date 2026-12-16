# Re-check on any free review VM: PR 18 after the message height fix

A session on VREVIEW-01, 02 or 03 fetches this file's branch and follows everything below the line.

---

You are testing the Exam Generator, a Microsoft Access app, on this Windows VM. Test only:
- Make no code changes.
- Merge nothing.
- Never push to `main`, to the branch under test, or to any branch except the report branch named at the end.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access, Word and Excel (desktop, 2016 or later / Microsoft 365) must be installed. Excel is needed for part 5.
- Close every Access, Word and Excel window. In Task Manager, end any leftover `MSACCESS.EXE`, `WINWORD.EXE` or `EXCEL.EXE`.
- Open Word once by hand and close it, so a first-run prompt can't stall the hidden Word later. Do the same for Excel.

## 1. Get the code
Test branch `claude/eg-rerun-polish-1797373647` (PR 18) as it is. It is `main` (with PR 16) plus small fixes from the PR 16 re-run (Esc on the Reject dialogs, the Exams step tracker, clipped text), and fixes for the two fails of the first PR 18 check (review/2026-12-15-polish): error 2176 on E10, and Save greyed out for a question's author without the SME role. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`. It holds the larger demo data seed (PR 12: six topics, 80 approved questions, 13 exams), the question bank Excel export and import (PR 5) and the page-marking fix (PR 11).

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-rerun-polish-1797373647 https://github.com/stephen3303/exam-generator.git $HOME\eg-polish4-test
cd $HOME\eg-polish4-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-rerun-polish-1797373647` and `git reset --hard origin/claude/eg-rerun-polish-1797373647` in it instead. `git log` should print commit `d6d6e94`, or a later one on that branch; record what it prints.

## 2. Build a fresh data file, seed it, build the app
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1` takes a few minutes and should end with `Seeded:` and a report. Copy the whole report.
- `build.ps1` should end with `Built:`.

Any other ending is a failure: report the full output and stop.

**Personnel file:**
- If `seed-demo.ps1` says this VM already has one and it can't find you, run it again with `-OwnerUser <your sign-in name>`.
- If Personnel is not yours to use, delete `access\Personnel` and run the four commands again.
- The made-up people's password is `ExamDemo-2026`.

Then trust the build folder:
```powershell
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenPolish2'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```
If the app opens with a yellow security bar, press **Enable Content**.

## 3. Check each fix
Maximize Access at 1920 wide (record the size), then repeat the checks at about 1260 wide. Each item is PASS or FAIL, with a screenshot of anything wrong.

The last run stopped partway and left no report. So when every item is done at 1920, write the report so far (part 4) and push it to the report branch, then do 1260 and push again.

1. **Approvals, Questions tab**, signed in as the owner: pick a question, press **Reject**. The subtitle under the heading shows whole (two lines), and the hint under the reason box reads in full on two lines, ending "...and in the editor." Click in the reason box and press **Esc**: the dialog closes and nothing is rejected.
2. **Approvals, Exams tab**: pick an exam, press **Reject**. Under GOES BACK TO every line shows in full, the last one included (last time "starts again at the DH." was cut at the bottom), and the hint under the reason box reads in full on two lines, ending "...and it stays in the exam's history." Pick a single topic and then (Every topic) and check GOES BACK TO again each time. Open the topic list and press **Esc**: only the list closes. Then click in the reason box and press **Esc**: the dialog closes and nothing is sent back.
3. **Exams** (this failed the first time with error 2176, then its hover text ran off the screen at 1920, and last time the message from Read the whole state cut off E11's last line, "DH."): pick each exam from E1 to E13 in turn, E10 included. No error message appears on any of them. Each time, the panel's title, state line, step tracker and topics all belong to the exam picked (last time E10's title sat over E13's state). The step tracker shows done steps as filled circles with a check, the current one filled with its number, and later ones as outline rings with their numbers, the same as on Approvals. A long state line, such as E10's or E11's, ends in "...", and a **Read the whole state** link shows at the right of the TOPICS row; on an exam whose line is short (E1) the link is not there. Hovering the state line shows no tooltip. Click **Read the whole state** on E9, E10 and E11: a message opens with the whole state under the exam's title, every line in full down to the last (E11 ends "then it goes to the DH."; zoom a screenshot to be sure nothing is cut at the bottom), and OK closes it. Then pick E1 and back to E10: the link and the message always belong to the exam picked.
4. **My reviews**, signed in as `jpatel`, pick E11's navigation topic (sent back by the SM): the "Sent back" alert shows its title and the reason, ending in "..." only if long. The questions table and the picked question still show below it, with the buttons at the bottom.
5. **Admin: People and routing**: the hint next to Add person reads in full on one line.
6. **Admin: Topics**: the heading "SMES (THEY REVIEW ITS QUESTIONS AND EXAMS)" shows whole.
7. **Admin: Templates**: pick a template; the line right of "TOPICS, IN ORDER" shows its whole count, such as "6 topics, 50 questions an exam".
8. **Statistics**: the "TOP SHARE" column header shows whole.
9. **Dashboard, Recent activity**: after an export of the question bank, the WHAT column shows more of "Exported the question bank" than before ("Exported the questio..." was the old cut).
10. **Admin: Logs**: the ACTION column shows "Document made" whole; check the "AS" column header shows whole too.
11. **Question bank**, still the owner: pick a draft the owner wrote. The fresh seed has none, so first export the bank and import one new Short Answer question, as in step 5.3 of `test-prompts/RERUN-LAYOUT-TEST-PROMPT.md` on branch `test-prompts/layout-rerun` (901 alone is enough). Pick it and press **Open**. The line under the title ends "Only an SME can change it." and hovering it shows the full reason naming Admin: People and routing. (This failed last time: Save was greyed out.) **Save** and **Submit** are not greyed out. Press **Save**: a message says only an SME can change questions and names Admin: People and routing; nothing is saved. Press **Submit**: the same message; nothing is submitted (the question stays Draft on Question bank). Ctrl+S shows the same message. Every line of that message shows in full. The text boxes stay locked.
12. At the end, open **Admin: Logs**, then the Error log tab, and copy every row there. It should be empty.

## 4. Report
In the steps below, `<date>` is today's date as YYYY-MM-DD.

Write `review/reports/polish4-test-<date>.md` with the VM's name, display size and Windows display scaling (Settings > Display > Scale), the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 12 at both sizes with notes, the Error log rows, and every message's exact text for any FAIL. Put screenshots in `review/reports/screenshots/polish4-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-polish4`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access re-check for PR 18" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 12 pass at both sizes.
