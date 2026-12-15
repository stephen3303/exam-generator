# VM #2 (VREVIEW-02) test run: build, demo seed, pages, Word, bank export and import

Paste everything below the line into the agent on VM #2 (VREVIEW-02).

---

You are testing the Exam Generator, a Microsoft Access app, on this Windows VM. Test only:
- Make no code changes.
- Merge nothing.
- Never push to `main` or to any branch except the report branch named at the end.

If the build prints a compile error, or Access shows a compile or VBA error dialog at any point, stop there. Report the exact text and the step you were on, and do nothing further.

## 0. Before you start
- Access, Word and Excel (desktop, 2016 or later / Microsoft 365) must be installed. Excel is needed for part 5.
- Close every Access, Word and Excel window. In Task Manager, end any leftover `MSACCESS.EXE`, `WINWORD.EXE` or `EXCEL.EXE`.
- Open Word once by hand and close it, so a first-run prompt can't stall the hidden Word later. Do the same for Excel.

## 1. Get the code
Test `main` as it is. Run this Access edition only on the fresh data file made below, never on the web app's data file in `Database Files`. It holds the larger demo data seed (PR 12: six topics, 80 approved questions, 13 exams), the question bank Excel export and import (PR 5) and the page-marking fix (PR 11).

In PowerShell:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
git clone -b main https://github.com/stephen3303/exam-generator.git $HOME\eg-vm2-test
cd $HOME\eg-vm2-test\access
git log --oneline -1
```
If the folder already exists, use `git fetch origin`, `git switch main` and `git reset --hard origin/main` in it instead. `git log` should print commit `0145cd3`, or a later one; record what it prints.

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
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\ExamGenVM2'
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name Path -Value ((Resolve-Path .\build).Path + '\')
Set-ItemProperty $key -Name AllowSubfolders -Value 1 -Type DWord
Start-Process .\build\ExamGenerator.accdb
```
If the app opens with a yellow security bar, press **Enable Content**.

## 3. Walk the pages
Use `access\SEED-DEMO.md`, section "What each page should show".
- Check every bullet signed in as the owner, then each made-up person listed there. Switch people with **My settings**, then **Sign out**.
- To get back to the owner, sign in with the sign-in name on the seed report's "Owner:" line. If the seed made the Personnel file, the password is `ExamDemo-2026`. Or close Access and open the app again: it signs the owner back in by their Windows account (not if you ran the seed with `-OwnerUser`; then sign in with your own sign-in name and password).
- On **Question bank**, use only **Export**, then **Export the list shown**, in this part. Part 5 covers the rest of that menu.
- On **Admin: Logs**, about a dozen role rows (Item "Person <n>") dated today, ahead of the rows spread over 80 days, are expected. Note them, but don't mark them a FAIL.
- Also open each Admin page and Statistics, and press each page's main buttons without saving changes. Here, "main buttons" means New, Edit, History, Export to CSV, the filters and the chips.
- On the Personnel page, don't use **Reset password** or **Import**: a reset replaces that person's demo password. On **My settings**, check that **Change my password** opens, then cancel it.

For each bullet, record:
- PASS or FAIL;
- what you saw, if it differs;
- a screenshot of anything wrong.

A page that shows a placeholder, an error message or a blank list where SEED-DEMO.md expects rows is a FAIL. At the end, open **Admin: Logs**, then the Error log tab, and copy every row there.

## 4. Word documents
- Open `access\build\Exam documents\` and check E1's to E4's documents:
  - the cover page;
  - the topics and the questions in order;
  - each question's and part's portion marking;
  - the page markings.
  The documents have no answer key; reference answers stay in the app.
- Signed in as the owner, go to **Approvals**, then the **Exams** tab. Approve E7 at the SM step. Watch the busy pop-up end and the document appear.
- On **Exams**, use **Download a copy** on E7 and on E1.

Expected:
- Each page should be marked by its own content. A page next to a page break may carry its neighbour's higher marking; the toast after the final approval, and the exam's document entry in **Admin: Logs**, then say Word moved some text across a page break. That is expected, not a failure.
- A page marked lower than its content is a FAIL.

## 5. Question bank export and import (PR 5)
Signed in as the owner, go to **Question bank**, then **Export**.

1. **Export the whole bank.** Use **Export the question bank**. Keep every active topic ticked and save the workbook.
   - The dialog should read "100 questions in 6 topics", and the toast "Exported 100 questions to ...".
   - Open the file in Excel. The sheets should be Read me, Questions, Parts, Options, References, Citations and Lists.
   - **Questions** should have 100 rows. By status: 80 Approved, 6 Draft, 11 In Review, 3 Rejected. By topic: Damage Control 21, Navigation 17, Engineering Fundamentals 17, Communications and Security 17, Seamanship 14, Hazardous Materials 14.
   - These should not be in the file: the draft version 2 of the latitude question, version 2 of the zero psig gauge question (waiting at the DH; its version 1 is in the file), and the retired versions 1 of the fire hose, light list and oily rags questions.
   - Check that the parts, the options with their correct answer, and the citations line up with their questions by Question ID.
   - Close Excel.
2. **Re-import the same file unchanged.** Use **Import questions** and pick it.
   - Expect one message with only OK: "Every question in <file> is already in the bank, so there is nothing to import."
   - Under it come lines like "Question N (row r): already in the bank as Qx vy", then "and 88 more".
   - Nothing should be imported.
3. **Import new questions.** Copy the workbook and leave every row in the copy as it is. Add three new questions at the bottom, with new Question IDs (for example 901, 902 and 903).
   - Fill every column of each new row: Topic, Type, Difficulty, Points, Marking, Question text and Reference answer. Only 903 leaves its own Marking empty. Give 901 and 902 1 point each.
   - Use only names from the **Lists** sheet for Type, Difficulty and Marking, and one of the six active topics (not "Legacy Seamanship (turned off)").
   - **901, Short Answer.** Its text has a comma, a "double quote", a line break (Alt+Enter) and the time 0800 inside the sentence. Type its **Reference answer** cell as exactly `'0800`, with the apostrophe.
   - **902, Multiple Choice.** On **Options**, give it three rows for 902 lettered A, B and C in order, each with Option text, with **Yes** under **Correct** on one of them.
   - **903, Short Answer, 4 points, with parts.** Leave the question's own **Marking** cell empty. On **Parts**, add part A (2 points) and part B (2 points), in that order, each with its own Marking, Part text and reference answer. The parts' points must add up to the question's points.
   - Give 901 a citation on **Citations** of a new reference, added on **References** with Reference ID 901 and a title ending "(test)" that isn't already there.
   - Don't touch Read me or Lists. Save the copy and close Excel.

   Import the copy.
   - The preview should list 3 questions to import and their topics, the new reference, and "Skipped, 100".
   - Warnings such as "cites no reference" under "Before they can be submitted..." are expected.
   - Click OK. On the Question bank, the three should be **Draft**, with you as author.
   - 901's text should come back exactly, with its comma, quotes, line break and 0800. Open 901 in the question editor, read its **Reference answer** box, and close without saving. It should read `0800`; record exactly what you see, since `800` or `'0800` is a FAIL.
4. **A bad file.** In another copy of the 5.3 file, blank question 903's Topic. Change one of 902's options to Question ID 999. Import it.
   - Nothing should be imported.
   - The message should list at least "Questions row r: Topic is empty." and "Options row r: Question ID 999 isn't on the Questions sheet." A line about 902's option lettering may follow; that is fine.
5. **Audit.**
   - The Dashboard's Recent activity should show the export and the import as "the question bank".
   - **Admin: Logs** should show them with the Item "Question bank".
   - Then make one admin change: in **Admin: People and routing**, give `ckim` the XO role, then take it away. Recent activity should show "Changed a person's access". **Admin: Logs** should show Item "Person <n>", with the Note naming the change.
6. **Round trip.** Export the whole bank again. It should have 103 questions (80 Approved, 9 Draft, 11 In Review, 3 Rejected), with the three imported ones as Draft. Check that 901's Reference answer cell reads 0800.

## 6. Report
In the steps below, `<date>` is today's date as YYYY-MM-DD.

Write `review/reports/vm2-test-<date>.md` with:
- the commit tested;
- the full output of the four commands in part 2;
- a PASS/FAIL table for every step in parts 3 to 5, with notes;
- the Error log rows;
- every message's exact text for any FAIL.

Put screenshots in `review/reports/screenshots/vm2-<date>/`. Also save the exported workbook from 5.1 and the import file from 5.3 next to the report.

Commit only the report folder's new files on a new branch `review/<date>-vm2`, and push that branch. Do not open a pull request. Do not merge it.

Linear: this run replaces the canceled STE-173 and has no issue yet, because Linear is refusing new issues. Name "Access seeded run on VM #2" in the report and in the commit message. File each FAIL as its own Bug issue in Linear with the fields AGENTS.md lists (title starting `[Cloud] EG:`), and name its key in the report. If this session has no Linear tool, put those fields in the report under a heading "Linear issues to file" instead. Change no existing issue's status or priority.

End with a three-line summary:
- did it build;
- did the seed and the pages pass;
- did export and import pass.
