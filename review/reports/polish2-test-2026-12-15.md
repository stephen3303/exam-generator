# Access re-check for PR 18 (2026-12-15)

Test prompt: `test-prompts/POLISH-RECHECK-PROMPT.md` on branch `test-prompts/polish-recheck`.

- **VM:** VREVIEW-02 (Windows Server 2025, Microsoft 365 Access/Word/Excel 16.0)
- **Display:** 1920 x 1200 at 100%
- **Sizes tested:** Access maximized (1920 wide, full screen), then a window 1260 x 1220 (Access won't size below 1220 high; the window was moved to y = -70 so the taskbar doesn't cover its bottom)
- **Branch tested:** `claude/eg-rerun-polish-1797373647` (PR 18)
- **Commit:** `40856e2 Access EG: review fixes for the two PR 18 fixes`
- **Clone:** `C:\Users\claude\eg-polish2-test` (fresh clone), on a fresh data file built and seeded below

## Summary

| | 1920 (maximized) | 1260 wide |
|---|---|---|
| Build and seed | OK | |
| Items 1, 2, 4 to 12 | PASS | PASS |
| Item 3 (Exams E1 to E13) | **FAIL** (hover tooltip only; error 2176 fix passes) | PASS |

Both fixes from the first PR 18 check pass: no error on any exam E1 to E13 (E10 included), and Save/Submit on a draft the owner wrote are enabled and refuse with the SME message. The one FAIL is new and smaller: at 1920 the hover tooltip on a long Exams state line runs off the right edge of the screen.

## Part 2: build output

`.\backend\new-backend.ps1`
```
BuildBackEndAt: OK
Created: C:\Users\claude\eg-polish2-test\access\build\ExamGen_BE.accdb
```

`.\tools\seed-demo.ps1` (no `-OwnerUser` needed; a new Personnel file was made)
```
Seeding C:\Users\claude\eg-polish2-test\access\build\ExamGen_BE.accdb (this takes a few minutes; Word runs hidden for the documents)...
OK
Data file: C:\Users\claude\eg-polish2-test\access\build\ExamGen_BE.seeding.accdb
Personnel file made: C:\Users\claude\eg-polish2-test\access\Personnel\Personnel_be.accdb (its key is in Personnel.key beside it)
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
Word documents: 4 made, in C:\Users\claude\eg-polish2-test\access\build\Exam documents
Dates: spread over the last 80 days.
Questions by status: Approved 80, Draft 7, In Review 12, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions DH 6, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 588. Error log rows: 0.
Seeded: C:\Users\claude\eg-polish2-test\access\build\ExamGen_BE.accdb
Made-up people sign in with the password ExamDemo-2026. Open build\ExamGenerator.accdb (built with -BackEnd on this file).
```

`.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb`
```
BuildAll: OK
Built: C:\Users\claude\eg-polish2-test\access\build\ExamGenerator.accdb
```

The build folder was trusted (`ExamGenPolish2`) and the app opened with no security bar, signed in as the owner by Windows. No compile or VBA error dialog appeared at any point.

## Part 3: results

Screenshots are in `screenshots/polish2-2026-12-15/`. `p2-` = 1920 maximized, `p2s-` = 1260 wide.

| # | Check | 1920 | 1260 | Notes |
|---|---|---|---|---|
| 1 | Approvals, Questions: Reject subtitle whole; Esc in reason closes, nothing rejected | PASS | PASS | Subtitle "It goes back to its author as rejected, with your reason. Once changed and submitted again, it starts at the DH." shows on two lines. Esc closed the dialog; Q89 v1 still waiting at the DH. `p2-1a`, `p2-1b`, `p2s-1a`, `p2s-1b` |
| 2 | Approvals, Exams: Esc on open topic list closes only the list; Esc in reason closes the dialog, nothing sent back | PASS | PASS | E5 v1 still waiting at the DH. `p2-2a` to `p2-2d`, `p2s-2a`, `p2s-2bc`, `p2s-2d` |
| 3 | Exams: E1 to E13 with no error; title, state, tracker and topics match; tracker style; long state line ends "..." and hover shows the text | **FAIL** | PASS | No error on any exam, E10 included. Every panel matched its exam, and the tracker shows done steps as filled circles with a check, the current step filled with its number and later steps as outline rings (`p2-3-montage`, `p2s-3-montage`). E9, E10 and E11 state lines end in "...". **At 1920:** the hover tooltip appears but is one ~770 px box starting at the cursor. The panel starts at x ≈ 1485, so the tooltip always runs off the right edge of the screen and its end can't be read, wherever the line is hovered (`p2-3-E10-hover`, `p2-3-E11-hover`). At 1260 both tooltips read in full on two lines (`p2s-3-E10-hover`, `p2s-3-E11-hover`). |
| 4 | My reviews as `jpatel`, E11's Navigation topic: Sent back alert, table, picked question, buttons | PASS | PASS | Alert: "The SM sent the exam back (Brooks, Taylor (CMDCM) at 20:34 on 7 Dec). The navigation questions are both on buoys. G... (the rest is in its History on the Exams page)". Q13 v1 and Q48 v1 listed, picked question below, Sign off / Swap... at the bottom. `p2-4-e11nav`, `p2s-4-e11nav` |
| 5 | People and routing: hint by Add person on one line | PASS | PASS | "Only people in the Personnel file can be picked. Add anyone missing there first." `p2-5`, `p2s-5` |
| 6 | Topics: "SMES (THEY REVIEW ITS QUESTIONS AND EXAMS)" whole | PASS | PASS | `p2-6`, `p2s-6` |
| 7 | Templates: count right of TOPICS, IN ORDER whole | PASS | PASS | Comprehensive Board: "6 topics, 12 questions an exam". `p2-7b`, `p2s-7` |
| 8 | Statistics: TOP SHARE header whole | PASS | PASS | `p2-8`, `p2s-8` |
| 9 | Dashboard Recent activity after an export: more of "Exported the question bank" | PASS | PASS | 1920: "Exported the question ba"; 1260: "Exported the question bar" (cut by the column edge, no "..."). Both show more than the old "Exported the questio...". `p2-9-dash`, `p2s-9-dash` |
| 10 | Logs: ACTION "Document made" whole; AS header whole | PASS | PASS | Searched "Document made": 1 row, E4 v1, "Document made" whole. `p2-10`, `p2-10b`, `p2s-10` |
| 11 | Question bank, owner's own draft: Open; line ends "Only an SME can change it."; hover reason; Save/Submit enabled and refuse; Ctrl+S; text locked | PASS | PASS | Imported 901 alone (the preview said "Import 1 question ... Navigation: 1 / References: 1 new ... Skipped, 100"); it came in as **Q106 v1**, Draft, "Imported by Owner, Site". Open was enabled. The line reads "Q106 v1, Draft. Only an SME can change it."; the tooltip reads "Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing." Save, Submit for approval and Ctrl+S each showed "Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing." Typing in the question text and Points boxes changed nothing. Q106 is still Draft, and Admin: Logs shows only its "Imported" row (nothing saved or submitted). `p2-11*`, `p2s-11a`, `p2s-11b-hover`, `p2s-11c-save`, `p2s-11z-seq`, `p2s-11z-seq2`, `p2s-11z5-zoom`, `p2s-11h-back`, `p2-12-q106audit` |
| 12 | Admin: Logs, Errors: empty | PASS | PASS | "The error log is empty. Nothing has been recorded yet." `p2-12-errors`, `p2s-12-errors` |

### Error log rows

None. The Errors tab shows "0 entries" and "The error log is empty".

## FAIL detail

**Item 3, at 1920 only: the state-line tooltip runs off the screen.**
- Steps: maximize Access at 1920 x 1200, open **Exams**, pick E10 v2 (or E11 v2), and hover the state line under the title.
- Seen: a single tooltip box about 770 px wide, starting at the cursor. Its visible start for E10 reads "The XO sent the exam back (Hale, Morgan (CAPT) at 20:34 on 4 Dec). This boar" / "it back to me when they are in. Sent back: Seamanship, Hazardous Materials, D", cut at the screen edge. Read at 1260, the full text is "The XO sent the exam back (Hale, Morgan (CAPT) at 20:34 on 4 Dec). This board is for new deck seamen. Every topic needs easier questions; send it back to me when they are in. Sent back: Seamanship, Hazardous Materials, Damage Control. Its SMEs review i..." and, for E11, "The SM sent the exam back (Brooks, Taylor (CMDCM) at 20:34 on 7 Dec). The navigation questions are both on buoys. Give the board one on fixes or compass error. Sent back: Navigation. Its SMEs review it again; then it goes to the DH."
- No error message appears. This is a layout FAIL, not an error.

## Other observations (not items in this check)

- **Send back dialog (Approvals, Exams), both sizes:** the third line of GOES BACK TO ("starts again at the DH.") is clipped at the bottom, and the hint under the reason box is cut on the right ("...and it stays in the exam's histc"). `p2-2a-reject-e`, `p2s-2a-reject`
- **Ctrl+S while the editor's message is still open** shows a second, plain Windows message box with the same text over the app's own dialog (`p2s-11y-state`). This happened only because a keystroke reached the editor while the first message was open. Each message closed with OK, and nothing was saved.
- **Disabled primary buttons** ("Open" with no row picked, "Download a copy" for an exam that isn't approved) draw their label with a doubled, blurred look rather than a plain grey (`p2-3-exams`). This is cosmetic.
- **Topics, Communications and Security:** QUESTIONS PER EXAM is 4, but the warning says "the overlap rule needs 22 when an exam takes 2". The 2 may come from the templates' per-exam count rather than this field. Not checked further.

## Interference on the VM (not the app)

Other Claude sessions were running Access work (Message Generator) on this VM at the same time:
- A hidden Access instance (`-Embedding`, VBA project `diag-…` in break mode) put its VBA editor in front during the first E1 pick at 1920, so `p2-3-E01` shows that editor. E1 was picked again, and the retake is in `p2-3-montage`.
- During item 11 at 1260, a "Microsoft Access" box appeared for a few seconds: "The command line you used to start Microsoft Access contains an option that Microsoft Access doesn't re[cognize]. Exit and restart Microsoft Access using valid command-line options." (`p2s-11-seq`). It was not owned by the app's process (pid 6160) and was gone a moment later. A PowerShell process started by another session at 20:49 ran just before it. Item 11 at 1260 was redone cleanly afterwards (`p2s-11z-seq`, `p2s-11z-seq2`).

## Linear issues to file

This session has a Linear tool, but Linear refused the issue: "You've exceeded the free issue limit for this workspace." The fields are below.

- **Title:** `[Cloud] EG: Exams state-line tooltip reads in full when Access is maximized`
- **Labels:** Cloud, Exam Generator, Modern UI, Bug
- **Project:** Navy Access Solutions
- **Parent:** none
- **Priority:** Medium
- **Estimate:** 2
- **Description:** As an exam reviewer, I want the full state line of a sent-back exam to be readable when I hover it, so that I can see the whole reason even with Access maximized.
  - Given Access is maximized at 1920 wide, when I hover E10's or E11's state line on Exams, then the whole tooltip text is on screen.
  - Given Access is 1260 wide, when I hover the same lines, then the tooltip still reads in full.
  - Given any exam E1 to E13 is picked, then no error message appears.
  - Found in the Access re-check for PR 18 (commit 40856e2), item 3. Possible approaches: shorter tooltip text, a wrapped tooltip, or the full reason in a click-to-open view.

## Two-line summary

Built and seeded cleanly (Created / Seeded / Built), with no compile or VBA error at any point.
Items 1 to 12 pass at 1260; at 1920 all pass except item 3, whose state-line tooltip runs off the right screen edge (the error 2176 and Save-greyed fixes both pass).
