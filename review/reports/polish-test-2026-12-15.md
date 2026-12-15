# Access check for PR 18: polish test, 15 Dec 2026

- **VM:** VREVIEW-02 (Windows Server 2025), display 1920 x 1200, Access 16.0.20625
- **Branch tested:** `claude/eg-rerun-polish-1797373647` (PR 18), commit `ba4ec63` "Access EG: review fixes for the re-run polish"
- **Sizes:** maximized at 1920 x 1200 ("Max"); window 1260 wide ("1260"). Access would not size the window below 1220 high, so it was 1260 x 1220.
- **Screenshots:** `screenshots/polish-2026-12-15/` (file names start `pol-<item>-<size>-`)
- **Result:** built and seeded with no errors. Items 1, 2 and 4 to 10 pass at both sizes. Item 3 fails at both sizes (error 2176). Item 11 partly fails at both sizes (Save is greyed out, so its message only shows with Ctrl+S).

## Part 0: setup

- Office closed. A leftover Access from another session on this VM (PID 6204, a Message-Generator diag stopped in the VBA editor) was ended with the owner's OK.
- Word and Excel each opened once with no first-run prompts (`polish-0-word.png`, `polish-0-excel.png`).

## Part 2: command output

`.\backend\new-backend.ps1`

```
BuildBackEndAt: OK
Created: C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.accdb
```

`.\tools\seed-demo.ps1`

```
Seeding C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.accdb (this takes a few minutes; Word runs hidden for the documents)...
OK
Data file: C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.seeding.accdb
Personnel file made: C:\Users\claude\eg-polish-test\access\Personnel\Personnel_be.accdb (its key is in Personnel.key beside it)
Owner claude: app password set to the demo password (it had none).
Owner: claude (S. Owner), Exam Generator admin with DH, XO and SM, signed in by this Windows account.
People: 8 made-up people added to the Personnel file (8 in the demo), all with the demo password, emails off. rford's Exam Generator access is turned off.
Topics: 6 in use and 1 turned off. Templates: Basic Qualification Board (9 questions), Damage Control Refresher (4), Deck and Hazmat Qualification (8) and Comprehensive Board (12).
References: 7 made-up references.
Question bank: 80 questions written, submitted and approved by the DH, XO and SM.
Other questions: 6 drafts; 5 waiting on the DH (one of them sent back once and fixed), 3 on the XO and 3 on the SM; 1 rejected by each of the DH, XO and SM; 3 approved versions 2 (versions 1 retired); a version 2 in draft and one waiting on the DH.
Word document for E1: E1 v1 USS Harborview (demo).docx
Word document for E2: E2 v1 USS Ridgeline (demo).docx
Word document for E3: E3 v1 USS Bayfield (demo).docx
Word document for E4: E4 v1 Surface Warfare School (demo).docx
Exams: approved E1, E2 (a question swapped), E3, E4; waiting on the DH E5, on the XO E6, on the SM E7, on the XO again E8 (version 2); sent back by the DH E9, by the XO E10 (every topic), by the SM E11; with their SMEs E12 (engineering signed off) and E13 (nothing signed off).
Word documents: 4 made, in C:\Users\claude\eg-polish-test\access\build\Exam documents
Dates: spread over the last 80 days.
Questions by status: Approved 80, Draft 7, In Review 12, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions DH 6, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 588. Error log rows: 0.
Seeded: C:\Users\claude\eg-polish-test\access\build\ExamGen_BE.accdb
Made-up people sign in with the password ExamDemo-2026. Open build\ExamGenerator.accdb (built with -BackEnd on this file).
```

`.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb`

```
BuildAll: OK
Built: C:\Users\claude\eg-polish-test\access\build\ExamGenerator.accdb
```

Trusted location `ExamGenPolish` added. The app opened with no security bar, and Windows signed in the owner (claude).

## Part 3: items 1 to 12

| # | Check | Max | 1260 | Notes |
|---|---|---|---|---|
| 1 | Reject dialog for a question: subtitle, Esc | PASS | PASS | The subtitle shows two whole lines. Esc in the reason box closes the dialog, and Q89 is still waiting. `pol-1-*` |
| 2 | Send-back dialog for an exam: topic list, Esc | PASS | PASS | Esc in the open topic list closes only the list. Esc in the reason box closes the dialog, and E5 is still waiting. Seen, not part of the check: the last line of the "Goes back to" text is cut at the bottom, and the hint "...and it stays in the exam's histc" is cut at the right. `pol-2-*` |
| 3 | Exams: state line and tracker for each exam | **FAIL** | **FAIL** | Picking E10 shows error 2176 (text below), and the pane is left stale: E10's title with E13's state line, tracker and topics. The tracker is right on E13, E12, E11 and E7: steps done show a check, the current step a filled number, later steps rings. E11's state line ends with "..." and its hover shows the whole text. `pol-3-*` |
| 4 | SME alert as jpatel (E11, Navigation) | PASS | PASS | The alert shows the title and the reason, cut "...G... (the rest is in its History on the Exams page)", with the table, the picked question and the buttons below. Seen: E10's Hazardous Materials alert reads "(the rest is in its History on the Exams page) 3 given lately; the rule allows 0." with no separator. `pol-4-*` |
| 5 | People: hint line | PASS | PASS | The hint reads in full on one line. `pol-5-*` |
| 6 | Topics: SMEs header | PASS | PASS | "SMES (THEY REVIEW ITS QUESTIONS AND EXAMS)" is whole. `pol-6-*` |
| 7 | Templates: size text | PASS | PASS | "6 topics, 12 questions an exam" and "4 topics, 9 questions an exam". `pol-7-*` |
| 8 | Stats: TOP SHARE header | PASS | PASS | Whole. `pol-8-*` |
| 9 | Dashboard after an export | PASS | PASS | Shows "Exported the question ba" / "bar", more than the old "Exported the questio...". Still cut, with no "...". `pol-9-*` |
| 10 | Logs: "Document made" and the AS header | PASS | PASS | Both whole. At 1260 the NOTE column is clipped at the right. `pol-10-*` |
| 11 | Import a question, then open it as a non-SME | **FAIL** (partly) | **FAIL** (partly) | The import of question 901 made Q106 v1, a Draft imported by the owner. The preview said 1 question (Navigation 1), References 1 new, Skipped 100. Open is enabled. The subtitle reads "Q106 v1, Draft. Only an SME can change it." and its hover gives the full reason. **But** Save is greyed out, so pressing it shows nothing. The message naming Admin: People and routing only appears with Ctrl+S. `pol-11-*` |
| 12 | Error log | PASS | PASS | Two rows, both from item 3 (below). No other errors. `pol-12-*` |

Also seen, not part of any item:

- The sidebar title shows "Exam Generato" (cut).
- On the Exams list the header "WA" is cut. At 1260 "CR" and the dates ("7 Dec 2") are cut too.
- Disabled buttons ("Download a copy", "Open", "Save") look embossed rather than plainly greyed.

## Error log rows

| Entry | When | Who | Where | Error | Form / control | Machine | Front end |
|---|---|---|---|---|---|---|---|
| 2 | 15 Dec 2026 17:51:47 | claude | page exams, pgExams.GridClick line 176 (sfList 10) | 2176: The setting for this property is too long. | frmMain / txtFocusSink | claude on VREVIEW-02 | built 2026-12-15 17:39, Access 16.0.20625, source ExamGenerator |
| 1 | 15 Dec 2026 17:41:32 | claude | page exams, pgExams.GridClick line 176 (sfList 10) | 2176: The setting for this property is too long. | frmMain / txtFocusSink | claude on VREVIEW-02 | built 2026-12-15 17:39, Access 16.0.20625, source ExamGenerator |

Entry 1 was at the Max size and entry 2 at 1260.

## Exact text of every message for a FAIL

**Item 3** (picking E10 on Exams), the same at both sizes except the entry number:

> Something went wrong, so that action didn't finish.
>
> The setting for this property is too long. (error 2176)
>
> The details are saved in the error log as entry 1. If this keeps happening, give that number to your administrator.

**Item 11** (Q106 in the editor, signed in as the owner, who has no SME role):

- Subtitle: "Q106 v1, Draft. Only an SME can change it."
- Subtitle hover, and the message box shown by Ctrl+S: "Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing."
- Pressing Save: nothing, because the button is disabled.

## Cause, from reading the code (no change made)

- Item 3: `access/src/forms/pgExams.vba:295` sets `Me.lblState.ControlTipText = s` to the whole state text before it is cut to 170 characters. Access limits ControlTipText to 255 characters. For a rejected exam the text is the rejection text plus " Its SMEs review it again; then it goes to the DH." (modExamApprovals.bas:388), and the audit comment adds " Sent back: <topics>." (modExamApprovals.bas:275). With E10's seeded reason (tools/modSeedDemo.bas:786) it is about 330 characters. `pgQuestionEdit.vba:915` sets `lblSubtitle.ControlTipText` the same way and has the same risk.
- Item 11: `ApplyReadOnly` (pgQuestionEdit.vba:926) disables Save and Submit when the question is read only, so the message from `QuestionWriteProblem` (modQuestions.bas:244), shown by `SaveClicked` (pgQuestionEdit.vba:753), can only be reached by Ctrl+S.

## Data the test changed

The question bank was exported. Question 901 was imported as Q106 v1 (Draft) with the reference "Small Boat Handling Notes (test)". jpatel and the owner signed in and out. Nothing was rejected or sent back.

## Linear issues to file

Linear refused to create these: "You've exceeded the free issue limit for this workspace." No existing issue matched (searched "EG", "2176" and "Save"), and no existing issue was changed.

### 1. [Cloud] EG: picking a rejected exam with a long reason shows error 2176 and leaves the Exams pane stale

- **Team:** Stephen Smitherman. **Project:** Navy Access Solutions.
- **Labels:** Cloud, Exam Generator, Modern UI, Bug.
- **Priority:** High. **Estimate:** 1.
- **Story:** As an owner or DH, I want to pick any exam on the Exams page so that I can see its state and its tracker.
- **Given** the seeded demo data, with E10 sent back by the XO with a long reason covering every topic, **when** I pick E10 in the Exams list, **then** the pane shows E10's state line and tracker, with no error.
- **What happens:** error 2176 "The setting for this property is too long." The pane keeps E10's title but shows E13's state line, tracker and topics. Error log: pgExams.GridClick line 176.
- **Agent notes:** cut the `lblState` tip at pgExams.vba:295 to 255 characters, ending with "...". Guard pgQuestionEdit.vba:915 the same way.

### 2. [Cloud] EG: a non-SME cannot see why a question can't be saved, because Save is greyed out

- **Team:** Stephen Smitherman. **Project:** Navy Access Solutions.
- **Labels:** Cloud, Exam Generator, Modern UI, Bug.
- **Priority:** Medium. **Estimate:** 1.
- **Story:** As an admin without the SME role, I want pressing Save on a question I can't change to tell me why, so that I know to give myself the SME role on Admin: People and routing.
- **Given** an imported Draft question (Q106) opened by the owner, who has no SME role, **when** I press Save, **then** a message says "Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing."
- **What happens:** Save is greyed out and pressing it does nothing. The message only appears with Ctrl+S. The subtitle and its hover do explain it.
- **Agent notes:** `ApplyReadOnly` (pgQuestionEdit.vba:926) disables btnSave and btnSubmit. Either leave Save enabled and let `SaveClicked` show the `QuestionWriteProblem` message, or decide the subtitle is enough and change the check.

## Test notes

- The checks used the real mouse and keyboard, with screen captures. No VBA or COM calls were made into the running app.
- Another Claude session uses Access on this VM. Its later Access (PID 864) shows a "Compile error: Sub or Function not defined" dialog in its own Message-Generator diag. It is not part of the Exam Generator and was not touched.
