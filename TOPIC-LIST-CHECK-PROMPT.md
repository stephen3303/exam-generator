# Check on any free review VM: PR 24 (topic list in the question editor)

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
Test branch `claude/eg-topic-picker-1797449099` (PR 24) as it is. It is `main` with one change: the question editor's Topic list lists only the active topics you're an SME on, so a topic the admin has just added isn't there until the admin adds its SMEs. Before, an empty list gave no reason. Now New question says why and where to fix it, the Topic box's tip says what it lists, and the seed runs an automatic topic list check. Who may write questions is unchanged. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-topic-picker-1797449099 https://github.com/stephen3303/exam-generator.git $HOME\eg-topic-test
cd $HOME\eg-topic-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-topic-picker-1797449099` and `git reset --hard origin/claude/eg-topic-picker-1797449099` in it instead. `git log` should print commit `aa347d4`, or a later one on that branch; record what it prints.

## 2. Build a fresh data file, seed it, build the app
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1 -NoDocs
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1 -NoDocs` should end with `Seeded:` and a report. Copy the whole report. It must hold the line `Topic list check: PASS. ...`. An `ERROR during the topic list check` line is a FAIL of item 1: copy it whole and stop.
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
Take the screenshots named below, and of anything wrong.

1. **Seed check**: the seed report has `Topic list check: PASS`, and the Topics page (as the owner) shows no topic named "Topic list check".
2. **New topic not listed for other SMEs**: as the owner, on **Admin: Topics**, click **New topic** and name it `Rigging`. The toast should say to add its SMEs and that only they can write its questions; record its text. Sign out, sign in as `achen`, open **Question bank** and click **New question**. In the Topic box, the placeholder reads "Type part of one of your topics"; point at the box and record its tip. Type `Rig`: the list should say "No matches". Clear it and type `Dam`: Damage Control should be listed. Screenshot the editor with the tip showing.
3. **Listed once they're its SME**: sign out, sign in as the owner, open Admin: Topics, select Rigging and add `achen` as its SME. Sign out, sign in as `achen`, New question, type `Rig`: Rigging should be listed. Pick it, fill in a short multiple choice question (type, difficulty, points, marking, text and two options with one correct) and click **Save**. It should save with no error.
4. **SME on no topic**: sign out, sign in as the owner. On **Admin: People and routing**, give `dreyes` the SME role, and don't add them to any topic. Sign out, sign in as `dreyes`. On Question bank, click **New question**: a message should say they aren't an SME on any topic and name Admin: Topics, and no blank question should open. Record the text and screenshot it. Then double-click any question in the bank to open it, and pick **More > New question**: the same message should show.
5. **Error log**: as the owner, open **Admin: Logs**, the Error log tab, and copy every row there. It should be empty.

## 4. Report
Write `review/reports/topic-test-<date>.md` with the VM's name, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 5 with notes, every message's exact text, and the Error log rows. Put screenshots in `review/reports/screenshots/topic-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-topic`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access check for PR 24 (topic list)" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 5 pass.
