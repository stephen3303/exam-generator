# Access check for PR 26 (release check fixes): 2026-12-23

- **VM:** VREVIEW-02
- **Prompt:** `test-prompts/release-polish-check` at 1d01dd6, `RELEASE-POLISH-CHECK-PROMPT.md`
- **Branch tested:** `claude/eg-release-polish-1797856437` (PR 26)
- **Commit tested:** `01114db My reviews: name the questions the counts are about`
- **Outlook:** not used; emails left off.
- **Result: STOPPED at item 1.** The app showed a VBA error dialog (error 32538) when adding a part in the question editor. The prompt says to stop at any VBA error dialog, so items 1 (rest) to 10 were not run.

## 0. Before you start

No Access or Word was open on the VM (no other SABER or MG run working), so the run went ahead. Access and Word (Microsoft 365) are installed.

## 1. Get the code

`$HOME\eg-polish-test` already existed, so it was updated with `git fetch`, `git switch claude/eg-release-polish-1797856437` and `git reset --hard origin/claude/eg-release-polish-1797856437`. `git log --oneline -1` printed:

```
01114db My reviews: name the questions the counts are about
```

## 2. Build output

`.\backend\new-backend.ps1`:

```
BuildBackEndAt: OK
Created: C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.accdb
```

`.\tools\seed-demo.ps1 -NoDocs` (the whole report):

```
Seeding C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.accdb (this takes a few minutes; Word runs hidden for
the documents)...
OK
Data file: C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.seeding.accdb
Personnel file: C:\Users\claude\eg-polish-test\access\Personnel\Personnel_be.accdb
Owner: claude (S. Owner), Exam Generator admin with DH, XO and SM.
People: 0 made-up people added to the Personnel file (8 in the demo), all with the demo password, emails off. rford's
Exam Generator access is turned off.
Topics: 6 in use and 1 turned off (the open topic checks add a seventh). Templates: Basic Qualification Board (9
questions), Damage Control Refresher (4), Deck and Hazmat Qualification (8) and Comprehensive Board (12).
References: 7 made-up references.
Question bank: 80 questions written, submitted and approved by the DH, XO and SM.
Other questions: 6 drafts; 5 waiting on the DH (one of them sent back once and fixed), 3 on the XO and 3 on the SM; 1
rejected by each of the DH, XO and SM; 3 approved versions 2 (versions 1 retired); a version 2 in draft and one
waiting on the DH.
Open topic checks: PASS. A new topic with no SMEs (Rules of the Road) is in everyone's topic list; mhale's question in
it goes to the DH; with an SME added, the next waits on that SME, whose approval sends it to the DH; a third, left
with no SME when the admin took the SME off, moved on to the DH; dreyes's Damage Control question waits on its SMEs,
achen and srivera, and on no one else.
Exams: approved E1, E2 (a question swapped), E3, E4; waiting on the DH E5, on the XO E6, on the SM E7, on the XO again
E8 (version 2); sent back by the DH E9, by the XO E10 (every topic), by the SM E11; with their SMEs E12 (engineering
signed off) and E13 (nothing signed off).
Word documents: skipped (-NoDocs). Download a copy on the Exams page makes them.
Dates: spread over the last 80 days.
Questions by status: Approved 80, Draft 7, In Review 16, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions SME 1, DH 9, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 594. Error log rows: 0.
Seeded: C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.accdb
Made-up people sign in with the password ExamDemo-2026. Open build\ExamGenerator.accdb (built with -BackEnd on this
file).
```

The Personnel file already held the demo people (0 added, 8 in the demo); the owner was found as `claude`, so no `-OwnerUser` rerun was needed.

`.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb`:

```
BuildAll: OK
Built: C:\Users\claude\eg-polish-test\access\build\ExamGenerator.accdb
```

The build folder was trusted (`ExamGenPolish`) and the app started signed in as the owner (S. Owner) on the Dashboard, with 19 approvals waiting.

## 3. Items

Window maximized at 1920 x 1200.

| # | Item | Result | Notes |
|---|------|--------|-------|
| 1 | Question editor | **FAIL (stopped)** | True/False: Add option disabled. Multiple choice: Add option enabled. The part box beside it only shows when the question has parts, so a part was added to check it: **Add part > OK raised error 32538** (below). Run stopped there. Topic mouse pick and the Submit message were not reached. |
| 2 | Word copy, true/false | NOT RUN | Stopped at item 1. |
| 3 | Wrapped table cells | NOT RUN | Stopped at item 1. (Question bank at 1920 seen in passing: 3-line rows, no cut descenders in the visible rows; not checked in full.) |
| 4 | Approvals detail and avatars | NOT RUN | Stopped at item 1. |
| 5 | One approval per press | NOT RUN | Stopped at item 1. |
| 6 | Pick lists by mouse | NOT RUN | Stopped at item 1. |
| 7 | My reviews | NOT RUN | Stopped at item 1. |
| 8 | Dashboard | NOT RUN | Stopped at item 1. (The owner's Dashboard showed Open with 19 items waiting at the start.) |
| 9 | Access turned off | NOT RUN | Stopped at item 1. |
| 10 | Error log | FAIL | Not run as a step, but the error log is not empty: row 1 is the item 1 error (read read-only from the data file). |

### Item 1 in detail

1. Owner, Question bank, **New question**. Type was Multiple choice. Picked **True/false**, opened **Answer options**: the info bar reads "Only multiple choice questions have answer options. Put a true/false or short answer question's answer on the Reference answer tab." **Add option**, Edit, Remove and Mark correct are all greyed. No part box shows (the question has no parts). Screenshot `i1a-truefalse-add-option-disabled.png`.
2. Picked **Multiple choice**: the bar turns amber, "The question needs at least two options (it has 0).", and **Add option** is enabled. Still no part box. Screenshot `i1b-multiple-choice-add-option-enabled.png`.
3. The code (`pgQuestionEdit.vba` lines 1030-1031) shows the "Add to part" box only when the question has parts, so to check it, **Parts** tab > **Add part**. Typed "Part A text" and pressed OK: the dialog refused with "The part can't be kept yet:" / "• Points are missing." / "• Portion marking: pick the part's marking." (correct). Set Points 1 and marking UNCLASSIFIED (`i1c-add-part-filled.png`) and pressed **OK**.
4. **Error dialog** (`i1d-error-32538.png`), title "Exam Generator":

   > Something went wrong, so that action didn't finish.
   >
   > TempVars can only store data. They cannot store objects. (error 32538)
   >
   > The details are saved in the error log as entry 1. If this keeps happening, give that number to your administrator.

The run stopped here, as the prompt requires. The dialog was left open in Access; the question was never saved.

**Cause (read, not changed):** `src/forms/dlgPart.vba:101` is `TempVars("PartID") = rs!id`, which hands TempVars the DAO Field object rather than its value; `rs!id.Value` (or `CLng(rs!id)`) would store the number. `rs.Update` has already run by then, so the part row is written before the error. **This line is the same on `main` (1.1.0)**: `git diff origin/main -- src/forms/dlgPart.vba` is empty. PR 26 didn't cause it, but adding a part fails in the released app too, and it blocks item 1's part-box check.

## Messages (exact text)

1. Answer options, True/false: "Only multiple choice questions have answer options. Put a true/false or short answer question's answer on the Reference answer tab."
2. Answer options, Multiple choice, no options: "The question needs at least two options (it has 0)."
3. Add part with no points or marking, title "Part": "The part can't be kept yet:" then "• Points are missing." and "• Portion marking: pick the part's marking."
4. Add part OK, title "Exam Generator": "Something went wrong, so that action didn't finish. / TempVars can only store data. They cannot store objects. (error 32538) / The details are saved in the error log as entry 1. If this keeps happening, give that number to your administrator."

No email toast appeared.

## Error log rows

Read read-only (ACE, `Mode=Read`) from `build\ExamGen_BE.accdb` table `error_log`, as Admin: Logs could not be opened after the stop:

| id | logged_at | error_number | description | source | page | active_form | active_control | username | computer | fe_build | access_version |
|----|-----------|--------------|-------------|--------|------|-------------|----------------|----------|----------|----------|----------------|
| 1 | 23 Dec 2026 15:55:35 | 32538 | TempVars can only store data. They cannot store objects. | dlgPart.btnOK_Click line 69 | qedit | dlgPart | btnOK | claude | VREVIEW-02 | 2026-12-23 15:53 | 16.0.20625 |

(err_source ExamGenerator; call_trail empty; context 0; windows_user claude.)

## Screenshots

`screenshots/polish-check-2026-12-23/`:
- `00-dashboard-owner.png`: owner Dashboard at start (before maximizing).
- `i1a-truefalse-add-option-disabled.png`
- `i1b-multiple-choice-add-option-enabled.png`
- `i1c-add-part-filled.png`: the Add part dialog with points and marking.
- `i1d-error-32538.png`: the error dialog.

## Linear issues to file

This session has a Linear tool, but Linear refused the new issue: "You've exceeded the free issue limit for this workspace." No existing issue covers it (searched "EG part dialog TempVars", "Add part error 32538"). Fields:

- **Title:** `[Cloud] EG: Add a part in the question editor fails with error 32538 (TempVars object)`
- **Labels:** Location › Cloud; App › Exam Generator; Goal › Modern UI; Bug
- **Project:** Navy Access Solutions
- **Parent:** none (or the PR 26 release check fixes issue, if there is one)
- **Priority:** High (EG first; it breaks any question with parts in 1.1.0)
- **Estimate:** 1 point (the STE team has estimates turned off, so it can't be set in Linear)
- **Description:** As a question writer, I want **Add part** in the question editor to keep the part I typed, so that I can write questions with parts (A, B...) without an error. Cause: `src/forms/dlgPart.vba:101` `TempVars("PartID") = rs!id` stores the Field object; use `rs!id.Value`. The same on `main`.
- **Acceptance criteria:**
  - Given a new or existing question, when I add a part with points, marking and text and press OK, then the dialog closes, the part shows on the Parts tab, and no error is logged.
  - Given the part was added, when I open Answer options with Multiple choice, then the "Add to part" box shows beside Add option, and both are disabled under True/false.
  - Given an existing part, when I edit it and press OK, then no error is logged.

## Summary

Built and seeded: yes (`Created:`, `Seeded:`, `Built:` all clean, at 01114db).
Items 1 to 10: no. Stopped at item 1 on a VBA error (32538, Add part, `dlgPart.vba:101`, also on main); items 2 to 10 not run.
