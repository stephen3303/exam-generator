# Access re-check for PR 18 (polish3), 2026-12-16

Prompt: `test-prompts/POLISH-RECHECK2-PROMPT.md` on branch `test-prompts/polish-recheck2`.

| | |
|---|---|
| VM | VREVIEW-02 (Windows Server 2025, Access 16.0 / Microsoft 365) |
| Display | 1920 x 1200 at 100% |
| Sizes tested | Access maximized at 1920 x 1200; Access window 1260 wide (MoveWindow 0,-70,1260,1220, which puts the app area at about 1260 x 1150 on screen) |
| Branch | `claude/eg-rerun-polish-1797373647` (PR 18) |
| Commit tested | **`d6d6e94` Kit: review fixes for the message height change** |

## Which commit, and why two runs

The run started at `4ff87a1`, which is what the prompt names. Items 1, 2 and most of 3 were checked at 1920 there. One FAIL came up: **Read the whole state** on E11 opened a message whose last line ("DH.") was cut off at the bottom (screenshot `p3-at-4ff87a1-E11-message-cut.png`). E9 and E10 showed whole.

When the run picked up again, PR 18 had moved on by two commits: `1ae5276` (Kit message dialog: leave room for a long message's last line) and `d6d6e94` (review fixes for that change). As the prompt allows ("or a later one on that branch"), everything was then **run again from the start at `d6d6e94`**: fresh data file, seed, build, and items 1 to 12 at both sizes. Every result below is from `d6d6e94`. This run made no code changes.

## Part 2 output (at d6d6e94)

`.\backend\new-backend.ps1`
```
BuildBackEndAt: OK
Created: C:\Users\claude\eg-polish3-test\access\build\ExamGen_BE.accdb
```

`.\tools\seed-demo.ps1`
```
Seeding C:\Users\claude\eg-polish3-test\access\build\ExamGen_BE.accdb (this takes a few minutes; Word runs hidden for the documents)...
OK
Data file: C:\Users\claude\eg-polish3-test\access\build\ExamGen_BE.seeding.accdb
Personnel file: C:\Users\claude\eg-polish3-test\access\Personnel\Personnel_be.accdb
Owner: claude (S. Owner), Exam Generator admin with DH, XO and SM.
People: 0 made-up people added to the Personnel file (8 in the demo), all with the demo password, emails off. rford's Exam Generator access is turned off.
Topics: 6 in use and 1 turned off. Templates: Basic Qualification Board (9 questions), Damage Control Refresher (4), Deck and Hazmat Qualification (8) and Comprehensive Board (12).
References: 7 made-up references.
Question bank: 80 questions written, submitted and approved by the DH, XO and SM.
Other questions: 6 drafts; 5 waiting on the DH (one of them sent back once and fixed), 3 on the XO and 3 on the SM; 1 rejected by each of the DH, XO and SM; 3 approved versions 2 (versions 1 retired); a version 2 in draft and one waiting on the DH.
Word document for E1: E1 v1 USS Harborview (demo).docx
Word document for E2: E2 v1 USS Ridgeline (demo).docx
Word document for E3: E3 v1 USS Bayfield (demo).docx
Word document for E4: E4 v1 Surface Warfare School (demo).docx
Exams: approved E1, E2 (a question swapped), E3, E4; waiting on the DH E5, on the XO E6, on the SM E7, on the XO again E8 (version 2); sent back by the DH E9, by the XO E10 (every topic), by the SM E11; with their SMEs E12 (engineering signed off) and E13 (nothing signed off).
Word documents: 4 made, in C:\Users\claude\eg-polish3-test\access\build\Exam documents
Dates: spread over the last 80 days.
Questions by status: Approved 80, Draft 7, In Review 12, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions DH 6, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 588. Error log rows: 0.
Seeded: C:\Users\claude\eg-polish3-test\access\build\ExamGen_BE.accdb
Made-up people sign in with the password ExamDemo-2026. Open build\ExamGenerator.accdb (built with -BackEnd on this file).
```
"0 made-up people added": the Personnel file in this clone was made by the first seed at `4ff87a1` (that run said "Personnel file made ... 8 made-up people added"), so the second seed found them already there.

`.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb`
```
BuildAll: OK
Built: C:\Users\claude\eg-polish3-test\access\build\ExamGenerator.accdb
```

No compile error and no VBA error dialog at any point.

## Results (d6d6e94)

| # | Check | 1920 | 1260 | Notes |
|---|---|---|---|---|
| 1 | Approvals, Questions: Reject dialog, Esc | PASS | PASS | Subtitle shows whole on two lines. The hint reads in full and ends "...and in the editor."; it fits on **one** line at this dialog width, not two. Esc in the reason box closes the dialog; Q89 is still waiting. |
| 2 | Approvals, Exams: Send back dialog | PASS | PASS | GOES BACK TO shows every line, "starts again at the DH." included, for (Every topic), Damage Control and (Every topic) again. Hint shows whole on two lines, ending "...and it stays in the exam's history." Esc with the topic list open closes only the list; Esc in the reason box closes the dialog; E5 still waiting. |
| 3 | Exams E1 to E13, state line, Read the whole state | PASS | PASS | No error on any exam, E10 included. Title, state line, step tracker and topics always belong to the exam picked. Tracker: done steps filled with a check, current filled with its number, later ones outline rings. Long states (E9, E10, E11) end in "..." and show the link; short ones (E1 and others) do not. No tooltip on hover. The E10 and E11 messages show the whole state under the exam's title, last line included (E11 was the FAIL at `4ff87a1`, now fixed); E9's also whole. E1 then E10: link and message belong to E10. |
| 4 | My reviews as jpatel, E11 navigation | PASS | PASS | "Sent back" alert shows its title and the reason, shortened with "G... (the rest is in its History on the Exams page)" since it is long. Questions table, picked question and the Sign off / Swap... buttons all show below it. |
| 5 | People and routing hint | PASS | PASS | "Only people in the Personnel file can be picked. Add anyone missing there first." on one line. |
| 6 | Topics SMEs heading | PASS | PASS | "SMES (THEY REVIEW ITS QUESTIONS AND EXAMS)" whole. |
| 7 | Templates count line | PASS | PASS | "4 topics, 9 questions an exam" and "6 topics, 12 questions an exam" whole. |
| 8 | Statistics TOP SHARE | PASS | PASS | Header whole. |
| 9 | Dashboard, Recent activity after export | PASS | PASS | Shows "Exported the question ba" (1920) / "Exported the question bar" (1260), more than the old "Exported the questio...". Still a few letters short of the whole text, and "Imported the question ba" is cut the same way; the prompt only asks for more than before. |
| 10 | Logs ACTION and AS | PASS | PASS | "Document made" whole (E4 v1 row, found by searching "Document"); AS header whole. |
| 11 | Owner's own draft (901 imported as Q106 v1) | PASS | PASS | Line under the title: "Q106 v1, Draft. Only an SME can change it."; hover shows "Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing." Save and Submit for approval are not greyed. Save, Submit and Ctrl+S each show the message "Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing." Typing in the question text changes nothing. Back on Question bank Q106 v1 is still Draft. |
| 12 | Error log | PASS | PASS | Empty: "The error log is empty. Nothing has been recorded yet." (0 entries) |

## Error log rows

None.

## FAIL messages

None at `d6d6e94`. At `4ff87a1` (superseded), item 3: the E11 message read "The SM sent the exam back (Brooks, Taylor (CMDCM) at 21:08 on 7 Dec). The navigation questions are both on buoys. Give the board one on fixes or compass error. Sent back: Navigation. Its SMEs review it again; then it goes to the" with the last line, "DH.", cut off.

## Notes (not FAILs)

- Item 1: the question Reject hint fits on one line, not the two the prompt expected; it reads in full.
- Item 9: Recent activity's WHAT column still cuts "Exported the question bank" and "Imported the question bank" by a few letters.
- The nav header "Exam Generato" is cut at both sizes (not one of this prompt's checks).
- Item 11's 901 workbook was made from the exported bank with Excel by script (question 901, Navigation, Short Answer, a new reference SBH-9 and a citation); the import made it Q106 v1.

## Linear issues to file

None: no FAIL at the commit tested.

## Screenshots

`review/reports/screenshots/polish3-2026-12-16/`: `p3-1920-*` maximized, `p3-1260-*` at 1260 wide, `p3-at-4ff87a1-E11-message-cut.png` the superseded FAIL.
