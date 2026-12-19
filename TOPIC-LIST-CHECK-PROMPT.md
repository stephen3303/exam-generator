# Check on any free review VM: PR 24 (anyone writes in any topic; its SMEs review)

A session on VREVIEW-01, 02 or 03 fetches this file's branch and follows everything below the line. Run it after the SABER and MG checks.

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
Test branch `claude/eg-topic-picker-1797449099` (PR 24) as it is. It is `main` with one rule changed. Before, only a topic's SMEs could write its questions, so a topic the admin had just added (no SMEs yet) was in nobody's Topic list. Now anyone who may use the app can write a question in any topic in use. On Submit it goes to that topic's SMEs for review first, unless the writer is one of them; an SME's approval sends it on to the DH. A topic with no SME who can review it skips straight to the DH, and a question left waiting when its last SME is taken off moves on to the DH. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-topic-picker-1797449099 https://github.com/stephen3303/exam-generator.git $HOME\eg-topic-test
cd $HOME\eg-topic-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-topic-picker-1797449099` and `git reset --hard origin/claude/eg-topic-picker-1797449099` in it instead. `git log` should print commit `01f3113` (main with PR 22 merged into the topic picker branch), or a later one on that branch; record what it prints.

## 2. Build a fresh data file, seed it, build the app
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1 -NoDocs
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1 -NoDocs` should end with `Seeded:` and a report. Copy the whole report. It must hold the line `Open topic checks: PASS. ...`. An `ERROR during the open topic checks` line is a FAIL of item 1: copy it whole and stop.
- `build.ps1` should end with `Built:`.

Any other ending is a failure: report the full output and stop.

**Personnel file:**
- If `seed-demo.ps1` says this VM already has one and it can't find you, run it again with `-NoDocs -OwnerUser <your sign-in name>`.
- If Personnel is not yours to use, delete `access\Personnel` and run the four commands again.
- The made-up people's password is `ExamDemo-2026`. To sign in as someone else, use **Sign out** in My settings.

Then trust the build folder:
```powershell
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenTopic'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```
If the app opens with a yellow security bar, press **Enable Content**.

## 3. Check each fix
Take the screenshots named below, and of anything wrong. Record every toast and message word for word.

1. **Seed check**: the seed report has `Open topic checks: PASS`. As the owner, **Admin: Topics** lists "Rules of the Road" with no SMEs.
2. **Anyone can write in a new topic**: as the owner, on Admin: Topics, click **New topic** and name it `Rigging`; add no SMEs. Sign out, sign in as `mhale` (the XO, not an SME). Open **Question bank**: **New question** should be enabled. Click it. In the Topic box type `Rig`: Rigging should be listed. Type `Leg`: Legacy Seamanship (turned off) should not be. Screenshot the open Topic list. Pick Rigging, fill in a short multiple choice question (type, difficulty, points, marking, text, two options with one correct, and a reference) and click **Submit for approval**. The toast should say no SME on its topic can review it, so it went straight to the DH and name them. Screenshot it.
3. **A non-SME's question goes to the topic's SMEs**: sign out, sign in as `dreyes` (the DH, not an SME). Write a Damage Control question the same way and submit it. The toast should say it was submitted to its topic's SMEs and name Chen and Rivera. Sign out, sign in as `achen`: **Approvals** should list it (and the seeded material condition question) with the stepper on SME, and the Dashboard should show it waiting. Screenshot Approvals. Approve dreyes's new question: the toast should say it goes to the DH next. Sign out, sign in as `jpatel` (an SME on other topics): Approvals should list neither Damage Control question.
4. **An SME's own question skips the SME step**: as `achen`, write and submit a Seamanship question. The toast should say it was submitted to the DH (not to SMEs).
5. **Last SME taken off moves it on**: as the owner, on Admin: Topics, add `ckim` as Rigging's SME. Sign in as `mhale`, write and submit another Rigging question: the toast should name Kim as its SME. Sign in as the owner, Admin: Topics, Rigging, take `ckim` off. The toast should say one question waiting on no SME went on to the DH. Screenshot it. On Approvals, that question should now wait at the DH; open its History on the Question bank and record the "Moved on" row.
6. **New reference for anyone**: as `mhale`, on Question bank, open the **References** tab. **New reference** should be enabled; add one and record the toast. Save and More (change, turn off) should stay disabled for mhale.
7. **Error log**: as the owner, open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/topic-test-<date>.md` with the VM's name, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 7 with notes, every message's exact text, and the Error log rows. Put screenshots in `review/reports/screenshots/topic-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-topic`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access check for PR 24 (anyone writes; SMEs review)" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 7 pass.
