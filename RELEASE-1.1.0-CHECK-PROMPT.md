# Check on VREVIEW-03: full release build check for Exam Generator 1.1.0

A session on VREVIEW-03 fetches this file's branch and follows everything below the line. Run it when VM 3 is not busy with SABER or MG work.

---

You are testing the release build of the Exam Generator 1.1.0, a Microsoft Access app, on this Windows VM. This is the one full check for the release, so it covers every page and every functional check. Test only:
- Make no code changes.
- Merge nothing.
- Publish nothing: no GitHub release and no tag.
- Never push to `main`, to the branch under test, or to any branch except the report branch named at the end.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access and Word (desktop, Microsoft 365) must be installed. No Outlook tests run on the VMs: leave emails off throughout.
- Close every Access and Word window. In Task Manager, end any leftover `MSACCESS.EXE` and `WINWORD.EXE`.

## 1. Get the code
Test branch `release/v1.1.0-version` (PR 25) as it is. It is `main` with the version raised to 1.1.0. Since 1.0.0, main gained:
- list columns on Approvals, Exams and Question bank that fit their captions (PR 22);
- anyone may write a question in any topic in use, and the topic's SMEs review it; a topic with no SME goes straight to the DH (PR 24).

Run this Access edition only on the fresh data files made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b release/v1.1.0-version https://github.com/stephen3303/exam-generator.git $HOME\eg-release-110
cd $HOME\eg-release-110\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch release/v1.1.0-version` and `git reset --hard origin/release/v1.1.0-version` in it instead. `git log` should print commit `74a21a7 Release v1.1.0: raise APP_VERSION`, or a later one on that branch; record what it prints.

## 2. Build, seed, and make the release copy
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb -Release
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1` (with the Word documents this time, no `-NoDocs`) should end with `Seeded:` and a report. Copy the whole report. It must hold `Open topic checks: PASS. ...` and `Error log rows: 0`.
- `build.ps1 -Release` should end with `Built:` and make `build\ExamGenerator.accde`.

Any other ending is a failure: report the full output and stop.

**Personnel file:**
- If `seed-demo.ps1` says this VM already has one and it can't find you, run it again with `-OwnerUser <your sign-in name>`.
- The made-up people's password is `ExamDemo-2026`. To sign in as someone else, use **Sign out** in My settings.

Then trust the build folder:
```powershell
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenRelease'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
```

Test the locked copy, `build\ExamGenerator.accde`, for everything below unless an item says otherwise. That is the file users get.

## 3. Release basics
1. **Version.** Start `build\ExamGenerator.accde`. The splash should read `Version 1.1.0`. Screenshot it.
2. **Locked copy.** The navigation pane is hidden, design view can't be opened, the special keys (F11, Ctrl+G) do nothing, and holding Shift while the file opens does not skip the sign-in. Record what each did.

## 4. Functional checks
Run every item in `review\functional-checks.md`, 1 to 14, as that file says. Notes:
- Item 1 builds the old data file in a worktree (`git worktree add ..\eg-v1 53aec40`); open it with this build's `.accde`.
- Item 7 is covered by parts 2 and 3 here, plus the page walk in part 5.
- Item 14 repeats the PR 24 check; the seed already holds the topic Rules of the Road with no SMEs.
- No Outlook tests on the VMs. Skip item 4 (Outlook) and item 6 (page timers' emails) whole, and in items 9 to 14 skip only the parts about an email; keep emails off. Mark those parts "skipped, no Outlook on the VMs": they are not failures.

## 5. Every page, every role (visual QA)
Follow `review\qa-visual-review-prompt.md`, with these limits so it finishes:
- **Roles:** the owner (admin with DH, XO and SM), `dreyes` (DH), `mhale` (XO), `achen` (SME), and one person with no SME role and no approver role if the seed has one. For each, list the pages in their sidebar and confirm they can't reach the others.
- **Window sizes:** maximized at 1920 x 1200, and restored at 1260 wide. Windows display scaling 100%; also check the Dashboard and Exams at 125% if the VM allows the change without a sign-out.
- **Themes:** every palette in My settings, light and dark, on the Dashboard, Question bank, Approvals and Exams.
- **Lists:** on Approvals, Exams and Question bank, check that each value sits under its caption (within 2 px) with and without the scroll bar, and that no name is cut.
- **Main flows:** write and submit a question, review it as an SME, approve it through DH, XO and SM; generate an exam, sign off its topics, approve it, and download the Word copy.
- Screenshot each page once per role at 1920 and once at 1260 as the owner. Name them `<nn>-<role>-<page>-<width>.png`.

Severity as the QA prompt says. Any Blocker or Major is a FAIL of the release check.

## 6. Error log
As the owner, open **Admin: Logs**, the Error log tab, and copy every row there at the end. It should be empty, apart from rows an item above caused on purpose; name the item for each such row.

## 7. Report
Write `review/reports/release-1.1.0-<date>.md` with:
- the VM's name, Access and Office versions, display, the commit tested, and the output of the commands in part 2;
- a PASS/FAIL table for part 3 items 1 and 2, functional checks 1 to 14, and the part 5 areas (roles, sizes, themes, lists, flows), with notes;
- every finding with its severity and screenshot;
- every message's exact text that bears on a FAIL, and the Error log rows.

Put screenshots in `review/reports/screenshots/release-1.1.0-<date>/`. Commit only the report folder's new files on a new branch `review/<date>-release-1.1.0`, and push that branch. Do not open a pull request. Do not merge it.

Name "Release check for Exam Generator 1.1.0" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a three-line summary: did it build, seed and make the .accde; did functional checks 1 to 14 pass; did the page walk find any Blocker or Major.
