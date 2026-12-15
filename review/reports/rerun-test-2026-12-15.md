# Access seeded re-run for PR 16 on VREVIEW-02, 2026-12-15

Exam Generator, Access edition: re-run of the VM #2 seeded test on PR 16's branch, which fixes the layout with Access maximized and lets a question's author open it without the SME role. This run re-tests the VM #2 run's **FAIL 3.0** (detail panels covered when maximized) and **BLOCKED 5.3** (owner could not open 901).

- **Commit tested:** `d2e0bed` Access EG: second review's two small fixes. Branch `claude/eg-layout-maximized-1797340380` (PR 16), fresh clone at `C:\Users\claude\eg-rerun-test`.
- **Machine:** VREVIEW-02, Windows Server 2025, Microsoft 365 Access/Word/Excel (desktop, 64-bit). Display **1920x1200**, signed in as `vreview-02\claude`.
- **Sizes tested:** Access maximized at 1920x1200, and Access restored to **1260 wide** (1260x1220; Access would not go below 1220 high, so the window sat at y = -70 to keep the bottom of the form above the taskbar).
- **Linear:** "Access seeded re-run for PR 16". This run has no FAIL, so no Bug issue was filed and no existing issue was changed.
- **How it was driven:** real mouse clicks and keystrokes on the console desktop, real screen captures, and read-only checks through Access, Word and Excel COM. No code was changed. Nothing was merged.

## Summary

| | Result |
|---|---|
| Build (part 2) | PASS: all four commands ended as expected |
| Seed and pages (part 3) | PASS: every page matches SEED-DEMO.md, for the owner and each made-up person |
| Maximized layout (part 3a) | PASS at 1920x1200 maximized and at 1260 wide. **VM #2's FAIL 3.0 is fixed.** |
| Word documents (part 4) | PASS |
| Export and import (part 5) | PASS. **VM #2's BLOCKED 5.3 is fixed**: the owner opens 901 read only and its Reference answer reads `0800`. |

## Part 2: output of the four commands

`git log --oneline -1`:
```
d2e0bed Access EG: second review's two small fixes
```

`Remove-Item .\build\ExamGen_BE.accdb -ErrorAction SilentlyContinue`: no output.

`.\backend\new-backend.ps1`:
```
BuildBackEndAt: OK
Created: C:\Users\claude\eg-rerun-test\access\build\ExamGen_BE.accdb
```

`.\tools\seed-demo.ps1`:
```
Seeding C:\Users\claude\eg-rerun-test\access\build\ExamGen_BE.accdb (this takes a few minutes; Word runs hidden for the documents)...
OK
Data file: C:\Users\claude\eg-rerun-test\access\build\ExamGen_BE.seeding.accdb
Personnel file made: C:\Users\claude\eg-rerun-test\access\Personnel\Personnel_be.accdb (its key is in Personnel.key beside it)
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
Word documents: 4 made, in C:\Users\claude\eg-rerun-test\access\build\Exam documents
Dates: spread over the last 80 days.
Questions by status: Approved 80, Draft 7, In Review 12, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions DH 6, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 588. Error log rows: 0.
Seeded: C:\Users\claude\eg-rerun-test\access\build\ExamGen_BE.accdb
Made-up people sign in with the password ExamDemo-2026. Open build\ExamGenerator.accdb (built with -BackEnd on this file).
```

`.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb`:
```
BuildAll: OK
Built: C:\Users\claude\eg-rerun-test\access\build\ExamGenerator.accdb
```

The clone had no Personnel file, so the seed made one. The build folder was added as trusted location `ExamGenRerun`. The app opened with no security bar, signed in as the owner by Windows (`rr-01-open`). No compile or VBA error dialog appeared at any point in the run.

## Part 3a: maximized window (the fix under test)

Screenshots are in `screenshots/rerun-2026-12-15/`; the names are given without `.png`. Each page was opened, a row was picked, and the panel was checked for: list and panel side by side with nothing covered; every control inside its card; bottom buttons at the bottom of the card with the table or preview filling down to them.

| # | Page | Maximized 1920x1200 | 1260 wide | Notes | Screenshots |
|---|---|---|---|---|---|
| 3a.1 | Question bank, Questions tab | PASS | PASS | Q100 picked; panel with topic, type, difficulty, points, marking, parts, references; Open, History, More at the card's bottom. | rr-3a-max-qbank, rr-3a-1260-qbank |
| 3a.2 | Question bank, References tab | PASS | PASS | Reference picked; detail and its question list fill the card. | rr-3a-max-qbank-refs, rr-3a-1260-qbank-refs |
| 3a.3 | Approvals, Questions tab | PASS | PASS | Step tracker, avatar, question text, Approve, Reject and History all inside the panel. | rr-3a-max-approvals, rr-3a-max-approvals-q93, rr-3a-1260-approvals |
| 3a.4 | Approvals, Exams tab | PASS | PASS | E5 to E8; step tracker, topic table with headers, buttons at the bottom. | rr-3a-max-approvals-exams, rr-3a-1260-approvals-exams |
| 3a.5 | Exams | PASS | PASS | E1, E5 and E10 picked; step tracker, status note, topics table, Download a copy / History at the bottom. | rr-3a-max-exams, rr-3a-max-exams-e1, rr-3a-max-exams-e5, rr-3a-1260-exams-e10 |
| 3a.6 | Admin: People and routing | PASS | PASS | Person picked; roles and routing in the card. | rr-3a-max-people, rr-3a-1260-people |
| 3a.7 | Admin: Topics | PASS | PASS | Topic picked; SMEs list and the rule alert at the bottom. | rr-3a-max-topics, rr-3a-1260-topics |
| 3a.8 | Admin: Templates | PASS | PASS | Template picked; composition table fills to the buttons. | rr-3a-max-templates, rr-3a-1260-templates |
| 3a.9 | Admin: Logs | PASS | PASS | Entry picked; Entry card with Copy at the bottom. | rr-3a-max-logs, rr-3a-1260-logs, rr-5-end-logs |
| 3a.10 | Statistics (References card) | PASS | PASS | References card on the right, inside its own box. | rr-3a-max-stats, rr-3a-1260-stats |
| 3a.11 | Dashboard | PASS | PASS | Recent activity's WHEN/WHO/WHAT headers sit over Recent activity's own list (VM #2 had them in Waiting on you's header). | rr-3a-1260-dashboard, rr-5-5-dashboard |
| 3a.12 | My reviews (`jpatel`, SME) | PASS | PASS | Review picked; panel complete. | rr-3a-max-jpatel-myreviews, rr-3a-1260-jpatel-myreviews |
| 3a.13 | Question bank: More (maximized) | PASS | n/a | The menu opens next to the More button. | rr-3a-max-qbank-more |
| 3a.14 | Topics: rule alert (maximized) | PASS | n/a | The alert's message shows inside its coloured box. | rr-3a-max-topics |
| 3a.15 | Approvals: Approve, Reject, History (maximized) | PASS | n/a | Reject opens; Cancel closes it (Esc did not, see notes). History opens and closes. Approve used for E7 in 4.5. | rr-3a-max-reject, rr-3a-max-reject-esc, rr-3a-max-history, rr-4-e7-approve |

**VM #2's FAIL 3.0 is fixed:** maximized at 1920x1200, no list covers its detail panel on any page, and Approve, Reject and History can be reached.

Smaller things seen at both sizes (cosmetic, not marked FAIL; none of them is a covered or misplaced control):
- Exams, E10: the status note above TOPICS is cut off mid-line (rr-3a-1260-exams-e10).
- Exams: the step tracker draws the steps after the current one as filled dark circles with faint numbers; Approvals draws them as outlines (same as VM #2).
- Admin: Templates: the summary reads "topics, N questions an exam"; the topic count is cut off on the left (same as VM #2).
- People and routing: the hint "Only people in the Personnel file can be picked. Add anyone..." is clipped (same as VM #2).
- Admin: Topics: the heading "SMES (THEY REVIEW THIS TOPIC'S QUESTIONS AND EXA..." is cut off.
- Statistics: the header "TOP SHARE" is clipped.
- Reject dialog: its subtitle is cut on the right.
- My reviews: the one-line "Sent back" alert is truncated.
- Question editor (read only): the line ending "...on Admin: People and routing" is cut to "People and routir".
- Dashboard, Recent activity: the WHAT column truncates ("Imported the questio…", "Exported the questio…", "Changed a person's…").
- Admin: Logs: the ACTION column cuts "Document made" to "Document mac", and ITEM cuts "Reference: Small Boat..." (rr-5-end-logs).
- On Approvals, Esc does not close the Reject dialog; Cancel does.

## Part 3: pages (SEED-DEMO.md, "What each page should show")

| # | Step | Result | Notes | Screenshots |
|---|---|---|---|---|
| 3.1 | Owner: Dashboard | PASS | 16 waiting; Recent activity list. | rr-01-open, rr-3a-1260-dashboard |
| 3.2 | Owner: Approvals | PASS | 12 questions; exams E5, E6, E7, E8. | rr-3a-max-approvals, rr-3a-max-approvals-exams |
| 3.3 | Owner: Question bank chips | PASS | All 102, Draft 7, In review 12, Approved 80, Rejected 3, Retired 3. | rr-3a-max-qbank, rr-3-qb-retired |
| 3.4 | Question bank: History, fire hose Q3 | PASS | v1 retired by v2. | rr-3-qb-water, rr-3-qb-water-history |
| 3.5 | Question bank: History, SDS Q100 | PASS | Rejected by the DH, edited, resubmitted. | rr-3-qb-sds-history |
| 3.6 | Question bank: Export the list shown | PASS | Saved a CSV: header plus 102 rows. | rr-3-qb-export-menu, rr-3-qb-export-list, rr-3-qb-export-list-toast |
| 3.7 | Owner: Exams | PASS | 13 exams; Approved chip 4. | rr-3a-max-exams, rr-3-exams-approved-chip |
| 3.8 | Owner: New exam | PASS | Dialog opens; cancelled. | rr-3-new-exam |
| 3.9 | Statistics | PASS | Last 6 months: 4 exams, 38 given; 12 months and Dates filters work. | rr-3a-max-stats, rr-3-stats-12m, rr-3-stats-dates |
| 3.10 | Admin: People and routing | PASS | 8 people plus the owner; Riley Ford's access Off. | rr-3a-max-people |
| 3.11 | Personnel page | PASS | Opens and closes. Reset password and Import not used. | rr-3-personnel |
| 3.12 | Admin: Topics, New topic | PASS | 6 topics plus Legacy Seamanship (off); New topic opens, cancelled. | rr-3a-max-topics, rr-3-new-topic |
| 3.13 | Admin: Templates, New template | PASS | Basic Qualification Board: DC 3, NAV 2, ENG 2, COM 2. Comprehensive Board: 2 of each of 6. Damage Control Refresher: DC 3, ENG 1. Deck and Hazmat: SEA 3, HAZ 3, DC 2. New template opens, cancelled. | rr-3-tpl-basic, rr-3-tpl-comp, rr-3-tpl-deck, rr-3-new-template |
| 3.14 | Admin: Logs, audit trail | PASS | 133 entries at the time; about a dozen role rows (Item "Person n") dated today ahead of the 80 days of seeded rows, as expected. | rr-3a-max-logs |
| 3.15 | Admin: Logs, Errors | PASS | "The error log is empty". | rr-3-logs-errors |
| 3.16 | My settings, Change my password | PASS | Opens; cancelled. | rr-3-mysettings, rr-3-change-password |
| 3.17 | Sign out | PASS | Back to the sign-in form. | rr-3-signout |
| 3.18 | `achen` | PASS | Dashboard: Q97 sent back by the DH, Q98 by the XO. My reviews 7: E9 (DC), E10 (SEA and DC), E12 (DC), E13 (DC, ENG, SEA). | rr-3-achen-dashboard, rr-3-achen-myreviews |
| 3.19 | `jpatel` | PASS | Drafts Q81 Mercator, Q86 HAZ, Q13 v2 latitude. My reviews 5, with E11 Navigation sent back by the SM. | rr-3-jpatel-dashboard, rr-3-jpatel-qb-draft, rr-3a-max-jpatel-myreviews |
| 3.20 | `srivera` | PASS | My reviews 7 (E9, E10, E12, E13). | rr-3-srivera-dashboard, rr-3-srivera-myreviews, rr-3-srivera-qb-draft |
| 3.21 | `ckim` | PASS | My reviews 3 (E10, E13). | rr-3-ckim-dashboard, rr-3-ckim-myreviews, rr-3-ckim-qb-draft |
| 3.22 | `dreyes` (DH) | PASS | Approvals: 6 questions and E5. | rr-3-dreyes-dashboard, rr-3-dreyes-approvals-q, rr-3-dreyes-approvals-x |
| 3.23 | `dreyes`: New exam, repeats | PASS | Basic Qualification Board shows Repeats for DC and ENG. Generate asks "Generate anyway? Damage Control, Engineering Fundamentals can only be filled with more questions from the last 10 exams than the overlap rule allows..."; cancelled, still 13 exams. | rr-3-dreyes-newexam-combo, rr-3-dreyes-newexam-topics, rr-3-dreyes-generate-ask, rr-3-dreyes-after-cancel |
| 3.24 | `mhale` (XO) | PASS | Approvals: 3 questions; E6 and E8. | rr-3-mhale-dashboard, rr-3-mhale-approvals-q, rr-3-mhale-approvals-x |
| 3.25 | `tbrooks` (SM) | PASS | Approvals: 3 questions; E7. | rr-3-tbrooks-dashboard, rr-3-tbrooks-approvals-q, rr-3-tbrooks-approvals-x |
| 3.26 | Back to the owner | PASS | Signed in as `claude` with the demo password. | rr-3-owner-back |

## Part 4: Word documents

| # | Step | Result | Notes | Screenshots |
|---|---|---|---|---|
| 4.1 | E1 to E4: cover page | PASS | Exam number, for, template, approval date, question and point count, instructions. | |
| 4.2 | Topics and questions in order | PASS | Questions in the template's topic order. The documents carry no topic headings (same as VM #2). | |
| 4.3 | Portion marking of questions and parts | PASS | Every question and part starts with (U) or (CUI). | |
| 4.4 | Page markings | PASS | E4: p1 CUI, p2 CUI (its Q3 is CUI), p3 UNCLASSIFIED. E1 to E3 UNCLASSIFIED by content. A PDF of E4 shows "Page n of 3" correctly. No page marked lower than its content. No answer key. | |
| 4.5 | Approve E7 at the SM step | PASS | Confirm "Give E7 v1 final approval? It is marked UNCLASSIFIED overall..."; busy pop-up "Making the exam's Word document..." ended; E7 v1 USS Glenmore (demo).docx made: 8 questions (SEA 3, HAZ 3, DC 2), 2 pages, UNCLASSIFIED. Approvals' Exams tab down to 3. Log: "Document made, E7 v1 ... marked UNCLASSIFIED", with no page-break note (none needed). | rr-4-exams-e7, rr-4-e7-approve, rr-4-e7-busy, rr-4-e7-done |
| 4.6 | Download a copy, E7 and E1 | PASS | Both saved (24,154 and 24,281 bytes, the same as the stored documents); logged as Downloaded. | rr-4-download-e7, rr-4-download-e7-toast, rr-4-download-e1-toast |

## Part 5: question bank export and import

| # | Step | Result | Notes | Screenshots |
|---|---|---|---|---|
| 5.1a | Export dialog | PASS | "100 questions in 6 topics". | rr-5-1-export-dialog |
| 5.1b | Export toast | PASS (from the log) | The toast was gone before the capture. Admin: Logs has "Exported, Question bank: 100 questions in Communications and Security, Damage Control, Engineering Fundamentals and 3 more to Question bank 2026-...". | rr-5-1-export-toast-a, rr-5-1-export-toast-b, rr-5-end-logs |
| 5.1c | Sheets | PASS | Read me, Questions, Parts, Options, References, Citations, Lists. | |
| 5.1d | Counts | PASS | 100 rows. Approved 80, Draft 6, In Review 11, Rejected 3. DC 21, NAV 17, ENG 17, COM 17, SEA 14, HAZ 14. | |
| 5.1e | Versions left out | PASS | Latitude question as v1 only (draft v2 not in the file); zero psig gauge question as v1 only (v2 waiting on the DH not in the file); fire hose, light list and oily rags only as v2 (retired v1s not in the file). | |
| 5.1f | Parts, options, citations line up | PASS | Cross-check by Question ID: 100 questions, 0 problems. Each of the 49 Multiple Choice questions has exactly one correct option. | |
| 5.2 | Re-import unchanged | PASS | One message with only OK: "Every question in Question bank 2026-12-15.xlsx is already in the bank, so there is nothing to import." followed by "Question N (row r): already in the bank as Qx vy" lines and "and 88 more". Still 102 questions. | rr-5-2-reimport |
| 5.3a | Import preview | PASS | "Import 3 questions from Question bank import 5.3.xlsx as drafts? - Navigation: 1 - Seamanship: 1 - Damage Control: 1  References: 1 new, added to the shared list.  Skipped, 100: - Question 29 (row 2): already in the bank as Q29 v1 ...". No "cites no reference" warnings appeared. | rr-5-3-preview |
| 5.3b | Imported as Draft, owner as author | PASS | 901 = Q106, 902 = Q107, 903 = Q108, all Draft, "Imported by Owner, Site". Questions 105, Draft 10, References 8. | rr-5-3-after-ok, rr-5-3-drafts |
| 5.3c | 901's text | PASS | "At 0800, the boat officer reports "all lines clear" to the bridge." + line break + "What does the bridge do next?": comma, quotes, line break and 0800 all back. Its citation shows "Small Boat Handling Notes (test) (SBH-9) rev 1, para 2.3". | rr-5-3-q106-panel, rr-5-4-bad |
| 5.3d | Owner opens 901 | PASS | **Open is enabled** for the owner (no SME role). The editor opens Q106 read only with the line "Q106 v1, Draft. Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing". **Reference answer box reads `0800`.** Closed with Back, without saving. **VM #2's BLOCKED 5.3 is fixed.** | rr-5-3-q106-editor, rr-5-3-q106-refanswer |
| 5.3e | More > New question; Ctrl+N | PASS | New question is greyed out. Ctrl+N says "Only an SME can change questions, and you don't have the SME role. The admin gives it on Admin: People and routing." | rr-5-3-q106-more, rr-5-3-q106-ctrln |
| 5.4 | Bad file | PASS | "Nothing was imported. Fix these in the file, then import it again: - Questions row 104: Topic is empty. - Options row 199: Question ID 999 isn't on the Questions sheet. - Questions row 103 (question 902): the options of the question must be lettered A, B, C... in order on the Options sheet; option B is "C" (Options row 200). Copy the full list?" Answered No. Still 105 questions. | rr-5-4-bad |
| 5.5a | Dashboard, Recent activity | PASS | Shows the export and the import as "Exported the questio…" and "Imported the questio…" (the WHAT column truncates the text; see the notes under 3a). | rr-5-5-dashboard, rr-5-5-dashboard2 |
| 5.5b | Admin: Logs | PASS | Imported and Exported rows with Item "Question bank". | rr-5-5-logs, rr-5-end-logs |
| 5.5c | `ckim` XO role on and off | PASS | Recent activity: "Changed a person's…" (truncated). Admin: Logs: Item "Person 8", Notes "XO role given to Kim, Casey (ENS)" and "XO role taken from Kim, Casey (ENS)". `ckim` left with SME only. | rr-5-5-xo-on, rr-5-5-xo-off, rr-5-5-logs |
| 5.6 | Round trip | PASS | Dialog: "103 questions in 6 topics". File: 103 rows; Approved 80, Draft 9, In Review 11, Rejected 3; Q106, Q107 and Q108 Draft. 901's Reference answer cell reads `0800` (text). Logged "103 questions ... to Question bank round trip 5.6.xlsx, highest marking CUI". | rr-5-6-export-dialog, rr-5-6-toast, rr-5-end-logs |

How the 5.3 file was made: a copy of the 5.1 export with every row left as it is, plus three questions on Questions rows 102 to 104. 901 is Navigation, Short Answer, Easy, 1 point, UNCLASSIFIED, Reference answer typed `'0800`, cited to new reference 901 "Small Boat Handling Notes (test)" SBH-9 rev 1, para 2.3. 902 is Seamanship, Multiple Choice, Easy, 1 point, options A, B and C with B correct. 903 is Damage Control, Short Answer, Medium, 4 points, Marking empty, with part A (2 points, UNCLASSIFIED) and part B (2 points, CUI). The 5.4 file is a copy of that with 903's Topic blank and 902's option on Options row 199 moved to Question ID 999.

Files next to this report: `rerun-2026-12-15 export 5.1 Question bank.xlsx` (5.1's export) and `rerun-2026-12-15 import 5.3 Question bank.xlsx` (5.3's import file).

## Error log

Admin: Logs, Errors tab, at the end of the run: **empty**, "The error log is empty. Nothing has been recorded yet." 0 entries (rr-5-end-errors). It was also empty at the end of part 3 (rr-3-logs-errors).

## Exact text for any FAIL

None. This run has no FAIL.

## Linear issues to file

None. With no FAIL there is no Bug to file, and no existing issue was changed. VM #2's FAIL 3.0 and BLOCKED 5.3 both pass on `d2e0bed`.

## Three-line summary

- Build: yes, all four part 2 commands ended as expected (`Created:`, `Seeded:` with its report, `Built:`), with no compile or VBA error.
- Seed and pages: PASS, maximized at 1920x1200 and at 1260 wide; no detail panel is covered (VM #2's FAIL 3.0 is fixed), with only small text clipping noted.
- Export and import: PASS, including the owner opening imported 901 read only with Reference answer `0800` (VM #2's BLOCKED 5.3 is fixed).
