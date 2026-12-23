# Check on VREVIEW-02 (or any free review VM): PR 26 (fixes for the 1.1.0 release check's findings)

A session on VREVIEW-02 (VM 3's Claude sign-in has expired; any free review VM works) fetches this file's branch and follows everything below the line. Run it when that VM is not busy with SABER or MG work. It covers only what PR 26 changed, including three shared kit changes (wrapped table cells, toast position, pick lists). No Outlook steps: keep emails off throughout.

---

You are testing the Exam Generator, a Microsoft Access app, on this Windows VM. Test only:
- Make no code changes.
- Merge nothing.
- Never push to `main`, to the branch under test, or to any branch except the report branch named at the end.
- No Outlook tests: leave emails off, and skip anything that would send one.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access and Word (desktop, Microsoft 365) must be installed.
- If Access or Word is open for another session's run (a SABER, MG or other check still working), stop here and report that the VM is busy; don't close it. Otherwise close every Access and Word window, and in Task Manager end any leftover `MSACCESS.EXE` and `WINWORD.EXE`.

## 1. Get the code
Test branch `claude/eg-release-polish-1797856437` (PR 26) as it is. It is `main` (1.1.0) with fixes for the 17 small findings of the 1.1.0 release check. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`.

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b claude/eg-release-polish-1797856437 https://github.com/stephen3303/exam-generator.git $HOME\eg-polish-test
cd $HOME\eg-polish-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch claude/eg-release-polish-1797856437` and `git reset --hard origin/claude/eg-release-polish-1797856437` in it instead. `git log` should print commit `7fa94b9`, or a later one on that branch; record what it prints.

## 2. Build a fresh data file, seed it, build the app
```powershell
Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue
.\backend\new-backend.ps1
.\tools\seed-demo.ps1 -NoDocs
.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb
```
Run them one at a time:
- `new-backend.ps1` should end with `Created:`.
- `seed-demo.ps1 -NoDocs` should end with `Seeded:` and a report. Copy the whole report.
- `build.ps1` should end with `Built:`.

Any other ending is a failure: report the full output and stop.

**Personnel file:**
- If `seed-demo.ps1` says this VM already has one and it can't find you, run it again with `-NoDocs -OwnerUser <your sign-in name>`.
- The made-up people's password is `ExamDemo-2026`. To sign in as someone else, use **Sign out** in My settings.

Then trust the build folder and start the app:
```powershell
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenPolish'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```

## 3. Items
Maximize the Access window (1920 wide) unless an item says 1260: for 1260, restore the window and size it 1260 x 1150.

1. **Question editor.** As the owner, Question bank, **New question**.
   - With Type on **True/False**, **Add option** and the part box beside it should be disabled. Switch Type to **Multiple choice**: both enabled. Back to True/False: disabled. Screenshot both states.
   - On the **Parts** tab, **Add part**: type a part text, Points 1, marking UNCLASSIFIED, press OK. The part should be added with no error (the last check stopped here on error 32538, now fixed). Select it and **Edit**, change its text, OK: no error. Then on Answer options with Multiple choice, the part box beside Add option shows and is enabled; with True/False both are disabled.
   - Click into **Topic**, type part of a topic name, and **click** a suggestion with the mouse: it should be picked (the box shows it, the list closes).
   - With everything else empty, press **Submit**. The message should start "The new question can't be submitted yet:". Copy its exact text. Close without saving.
2. **Word copy, true/false.** On **Exams**, pick an approved exam (E1 to E4) and use **Download a copy**. Watch the success toast: it should sit above the **Download a copy** and **History** buttons, not over them; screenshot it. Open the Word file, find a true/false question (a statement with no lettered options) and check the line "Circle one:    True    False" under it, indented like options, covered by the page's marking. No answer may show. Try the approved exams until one has a true/false question; say which. Close Word.
3. **Wrapped table cells.** Screenshot each at 1920 and at 1260: Approvals (Questions tab, 2 lines a row), Approvals (Exams tab), Question bank (3 lines a row; also with "the" typed in its search box), Exams (3 lines a row), My reviews as achen (2 lines a row). In every wrapped cell, no tops of an extra line may show under the last line, and the last line's descenders (g, y, p, commas) must not be cut. Note any row that fails.
4. **Approvals detail and avatars.** As the owner, Approvals, Questions tab, pick a submitted question. The first line reads "Written by <name>."; the second "Submitted by <name> at hh:nn on d mmm."; nothing cut or overlapped, at 1920 and 1260; the tooltip holds the whole sentence. Wherever an avatar shows for Alex Chen ("Chen, Alex (LT)"), it reads **AC**, not "C(". Record each place. Screenshot one.
5. **One approval per press.** The owner holds DH, XO and SM.
   - Questions tab: pick a question waiting at the **DH** step and **double-click** Approve. Only the DH step may be approved: the question should now wait at the XO step (check its stepper or History). Wait 2 seconds, press Approve once: the XO step is approved.
   - Exams tab: the same with an exam waiting at the DH step (E5 if listed).
   - Record what each double-click did.
6. **Pick lists by mouse.** As the owner, **Admin: Topics**, pick a topic, add an SME: type part of a name and **click** a suggestion with the mouse. It should be picked, the list closes, and Add works (then take that SME off again). Do the same on **Admin: People** wherever a name is picked from a suggestion list. Down and Enter should still pick too.
7. **My reviews.** Sign in as `achen`, **My reviews**, Open chip.
   - The **Exam for** column wraps a long name onto a second line instead of cutting it.
   - Pick a topic of an exam with nothing signed off (E13 if listed). Open **Swap**: its subtitle wraps onto a second line, nothing clipped or overlapping, buttons visible. Swap a question for one marked as given lately if there is one. The swapped row's **Note** pill reads "Swapped" or "Swapped, given lately" in full.
   - The info box above the questions shows its whole text (hover it: the tooltip holds all of it). Screenshot it.
   - **Replaced question:** if a topic's info box says a question has a newer version, press **Sign off** on it: the refusal must come before any "can't be undone" question. If no topic shows one, make one: as the owner, on Question bank, take one of that topic's questions in E13, use More > Edit as new version, submit it and approve it at each step; then as achen try Sign off on that E13 topic. Record the messages in order.
   - With at least three topics in the Open list, sign off one in the middle: the topic just below it should be picked after the toast, not the first row. Sign off the last one: the one above it is picked. Record which rows were picked.
8. **Dashboard.** Sign in as someone with nothing waiting (for example `jpatel` after item 7, or anyone whose Dashboard says nothing is waiting): the **Open** button is hidden. As the owner, with items waiting, Open shows and works.
9. **Access turned off.** Sign in as `rford` (seeded with Exam Generator access off). Behind the message that access is off, the sidebar shows no pages (Help and My settings at most). Screenshot it. The app then closes; start it again for the next item.
10. **Error log.** As the owner, open **Admin: Logs**, the Error log tab, and copy every row. It should be empty.

No email steps: if a toast about emails that weren't sent appears on its own, record whether it was amber (warning) and stayed about 8 seconds; otherwise skip it.

## 4. Report
Write `review/reports/polish-check-<date>.md` with the VM's name, the commit tested, the output of the commands in part 2, a PASS/FAIL table for items 1 to 10 with notes, every message's exact text, and the Error log rows. Put screenshots in `review/reports/screenshots/polish-check-<date>/`.

Commit only the report folder's new files on a new branch `review/<date>-polish-check`, and push that branch. Do not open a pull request. Do not merge it.

Name "Access check for PR 26 (release check fixes)" in the report and the commit message. If this session has a Linear tool, file each FAIL as its own Bug issue with the fields AGENTS.md lists (title starting `[Cloud] EG:`); otherwise put those fields in the report under "Linear issues to file". Change no existing issue.

End with a two-line summary: did it build and seed; did items 1 to 10 pass.
