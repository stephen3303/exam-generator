# Access recheck for PR 22 (list columns)

- **VM:** VREVIEW-03
- **Display:** 1920 x 1200, Windows display scaling 100% (96 DPI)
- **Office:** Microsoft 365, Access 16.0.20625.20206
- **Commit tested:** `8df48e0 List columns: review fixes (wider Difficulty, roomier Exam for, 3-line bank rows, bar on from build)` (branch `claude/eg-list-columns-1797430328`, PR 22 head)
- **Date:** 2026-12-16
- **Result: FAIL.** The build and seed worked. Items 2, 4, 5, 6 and 7 pass. Items 1 and 3 fail:
  - the vertical scroll bar the PR keeps on does not show when every row fits
  - without the bar, the right-hand values sit 17–19 px right of their captions
  - at 1260 wide they also sit 15–16 px right on lists that do show the bar (a finding outside the numbered items)

## Setup notes

- **Clone folder:** `C:\Users\claude\Projects\review-scratch\eg-pr22` (the first check's clone, reset hard to the PR head), not `$HOME\eg-cols-test`.
  - That folder is already an Access Trusted Location on this VM, so no registry key was added and the yellow security bar never showed.
  - The data file is a fresh one made by part 2 in that clone's `access\build`.
- **Sign-in:** the seed made this Windows account the owner, S. Owner (Exam Generator admin with DH, XO and SM). The app signed in as the owner by itself.
- **Window sizes:**
  - **1920:** maximized, window rect -8,-8 to 1928,1160 (client 1920 wide).
  - **1260:** restored, 1260 x 1150.
  - **Short window for item 3:** restored, 1936 x 820 at 1920 width.
- **How offsets were measured:** the leftmost dark pixel of each caption against that of the first row's value, on the screenshots at 100% scaling. For pills, the pill's edge in the list-fits shot against the same pill in the scroll-bar shot.

## Part 2 output

`.\backend\new-backend.ps1`:
```
BuildBackEndAt: OK
Created: C:\Users\claude\Projects\review-scratch\eg-pr22\access\build\ExamGen_BE.accdb
```

`.\tools\seed-demo.ps1 -NoDocs` (full report):
```
Seeding C:\Users\claude\Projects\review-scratch\eg-pr22\access\build\ExamGen_BE.accdb (this takes a few minutes; Word
runs hidden for the documents)...
OK
Data file: C:\Users\claude\Projects\review-scratch\eg-pr22\access\build\ExamGen_BE.seeding.accdb
Personnel file: C:\Users\claude\Projects\review-scratch\eg-pr22\access\Personnel\Personnel_be.accdb
Owner: claude (S. Owner), Exam Generator admin with DH, XO and SM.
People: 0 made-up people added to the Personnel file (8 in the demo), all with the demo password, emails off. rford's
Exam Generator access is turned off.
Topics: 6 in use and 1 turned off. Templates: Basic Qualification Board (9 questions), Damage Control Refresher (4),
Deck and Hazmat Qualification (8) and Comprehensive Board (12).
References: 7 made-up references.
Question bank: 80 questions written, submitted and approved by the DH, XO and SM.
Other questions: 6 drafts; 5 waiting on the DH (one of them sent back once and fixed), 3 on the XO and 3 on the SM; 1
rejected by each of the DH, XO and SM; 3 approved versions 2 (versions 1 retired); a version 2 in draft and one
waiting on the DH.
Exams: approved E1, E2 (a question swapped), E3, E4; waiting on the DH E5, on the XO E6, on the SM E7, on the XO again
E8 (version 2); sent back by the DH E9, by the XO E10 (every topic), by the SM E11; with their SMEs E12 (engineering
signed off) and E13 (nothing signed off).
Word documents: skipped (-NoDocs). Download a copy on the Exams page makes them.
Dates: spread over the last 80 days.
Questions by status: Approved 80, Draft 7, In Review 12, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions DH 6, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 584. Error log rows: 0.
Seeded: C:\Users\claude\Projects\review-scratch\eg-pr22\access\build\ExamGen_BE.accdb
Made-up people sign in with the password ExamDemo-2026. Open build\ExamGenerator.accdb (built with -BackEnd on this
file).
```
The Personnel file was the one the first check made, so the seed added 0 new people (all 8 were already there).

`.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb`:
```
BuildAll: OK
Built: C:\Users\claude\Projects\review-scratch\eg-pr22\access\build\ExamGenerator.accdb
```

No compile error and no VBA error dialog appeared at any point.

## Results

| # | Item | 1920 | 1260 |
|---|---|---|---|
| 1 | Approvals, Exams tab | **FAIL** (values 18 px off) | **FAIL** (values 18 px off) |
| 2 | Exams page | PASS | PASS (see note on alignment) |
| 3 | Values under captions | **FAIL** when the list fits; PASS when it scrolls | n/a |
| 4 | Approvals, Questions tab | PASS (see item 3) | PASS (see note) |
| 5 | Question bank | PASS | PASS (see note on alignment) |
| 6 | Logs and Statistics | PASS | n/a |
| 7 | Error log | PASS (empty) | n/a |

### The scroll bar does not stay on

The prompt says the Exams page, both Approvals tabs and the Question bank keep their vertical scroll bar even when every row fits. On this VM, they don't:
- **Bar hidden:** Approvals → Questions (12 rows) and Approvals → Exams (4 rows), at both sizes, and the Exams page filtered to SME review (2 rows).
- **Bar shown:** only when the rows don't fit (Exams All with 13 rows, Question bank with 102).

Whenever the bar is hidden, every column after the wide one sits about one scroll bar's width (17–19 px) right of its caption.

### 1. Approvals, Exams tab: FAIL

Screenshots: `w1920-approvals-exams.png`, `w1260-approvals-exams.png`, `w1260-approvals-exams-zoom.png`.

**What passes:**
- Rows are three lines high.
- Exam for and Template show in full, wrapping where needed ("Damage Control School (demo)" and "Fleet Training Center (demo)" wrap at 1260; "Deck and Hazmat Qualification" at both sizes).
- Every caption is whole, each with its funnel: #, EXAM FOR, TEMPLATE, STEP, WAITING SINCE.

**What fails:** Step and Waiting since are not under their captions. The list shows no scroll bar, and the values sit 18 px right:

| Column | 1920 caption → value | 1260 caption → value |
|---|---|---|
| Template | 1101 → 1119 (+18) | 444 → 462 (+18) |
| Step | 1221 → 1239 (+18) | 564 → 582 (+18) |
| Waiting since | 1285 → 1303 (+18) | 628 → 646 (+18) |

\# and Exam for line up.

### 2. Exams page: PASS

Screenshots: `w1920-exams-all-scroll.png`, `w1260-exams.png`.
- Rows are three lines high at both sizes.
- "Deck Department Training (demo)", "Engineering Training Unit (demo)" and "Deck and Hazmat Qualification" show in full, with no line cut off at the bottom. "Basic Qualification Board" shows all three lines.
- The old "Waits on" column is now "Step".
- Every caption is whole, including STEP and CREATED, each with its funnel.

**Note (1260):** the list shows its scroll bar, yet Template, Step and Created sit 16 px right of their captions (428 → 444, 616 → 632, 676 → 692). Status pills shift by the same amount. See `w1260-exams-zoom.png`. Item 2 doesn't ask about alignment, so this is a note here; it is in Linear issue 2 below.

### 3. Values under captions (1920): FAIL

| Case | Template | Status pill | Step | Created / Kind |
|---|---|---|---|---|
| Exams, maximized, All (13 rows, list scrolls) | +2 | centre 1224.5 | +1 | +1 |
| Exams, window 1936 x 820, All (scrolls) | same as above (`w1920-short-exams.png`) | | | |
| Exams, maximized, SME review filter (2 rows, fits, no bar) | **+19** | **+17** (centre 1241.5) | **+18** | **+18** |
| Approvals → Questions, window 1936 x 820 (scrolls) | Topic +1, Author +1 | | | Kind pill left edge 1319 |
| Approvals → Questions, maximized (12 rows fit, no bar) | **Topic +18, Author +18** | | | **Kind pill left edge 1336 (+17)** |

Notes on the cases:
- **Exams, all rows fit:** with the window maximized, all 13 exams don't fit, so the list already scrolls. To get "all rows fit", I used the SME review filter (2 rows).
- **Approvals → Questions, list scrolls:** the window was made 820 high (the Approvals list needs 12 rows). Here the Kind pill is centred at 1358.5, 10 px right of the centre of the KIND text (1348.5), and covers it.

**Verdict:** when the list scrolls, every value is within 3 px (PASS). When the rows fit, every right-hand value is 17–19 px off (FAIL).

Screenshots:
- `w1920-exams-fits.png`, `w1920-exams-fits-zoom.png`
- `w1920-exams-all-scroll.png`, `w1920-exams-scroll-zoom.png`
- `w1920-approvals-questions.png`, `w1920-approvals-questions-fits-zoom.png`
- `w1920-short-approvals-questions.png`, `w1920-approvals-questions-scroll-zoom.png`

### 4. Approvals, Questions tab: PASS

**1920** (`w1920-approvals-questions.png`):
- Topic, Author and the Kind pills ("New", "New version") show in full, and every caption is whole.
- Each question fits on one line, up to the longest at 13 words ("An electrical safety check is needed before portable equipment is used aboard ship.").
- Values are 18 px right with no bar (item 3).

**1260** (`w1260-approvals-questions.png`):
- Captions are whole, and Topic, Author and Kind show in full.
- The Question column is about 130 px wide, so 2 to 4 words fit on a line ("Explain why line / handlers stay clear of the").
- Rows are two lines high, so most questions are cut after the second line, and the tops of the third line's letters show below it.
- Topic and Author sit 18 px right of their captions (448 → 466, 552 → 570).

### 5. Question bank: PASS

**1920** (`w1920-questionbank.png`):
- Rows are three lines high, and Question is the wide column, with no empty gap before Status.
- TOPIC, TYPE, DIFFICULTY and STATUS are whole, and topic names show in full ("Communications and Security" wraps).
- The list scrolls, and values are within 1 px of their captions.

**1260** (`w1260-questionbank.png`, `w1260-questionbank-zoom.png`):
- Rows are three lines high, Question is the widest column (about 140 px against Topic's 90), with no gap, and captions and topic names are whole.
- **Notes:**
  - Longer questions need a fourth line and are cut, and the tops of that fourth line show (Q100, Q96, Q92).
  - Even with the scroll bar showing, Topic, Type and Difficulty sit 15–16 px right of their captions (456 → 472, 568 → 584, 629 → 644).

### 6. Logs and Statistics: PASS

- **Logs** (`w1920-logs.png`): on the Audit trail tab, WHO is whole and names fit, for example "Rivera, Sam (CWO2)", "Patel, Jordan (LTJG)" and "Hale, Morgan (CAPT)".
- **Statistics** (`w1920-statistics.png`): the topic table shows "Communications and Security" in full.

### 7. Error log: PASS

Admin: Logs → Errors: "0 entries", "The error log is empty. Nothing has been recorded yet." There are no rows to copy (`w1920-logs-errors.png`).

## Messages

No error messages or dialogs appeared during the run.

## Linear issues to file

This session has a Linear tool, but creating the first issue failed with: "You've exceeded the free issue limit for this workspace. Please upgrade or contact sales@linear.app for a free trial." Neither issue was filed, so the fields are here.

Both issues have:
- **Labels:** Cloud, Exam Generator, Modern UI, Bug
- **Project:** Navy Access Solutions
- **Priority:** High (EG first)
- **Source:** VREVIEW-03, commit `8df48e0`

1. **[Cloud] EG: Approvals Exams tab Step and Waiting since values sit 18 px right of their captions** (estimate 2)
   - **Story:** As an approver, I want the Step and Waiting since values on Approvals → Exams under their captions, so that I can read the list at a glance.
   - **What happens:** the 4-row list shows no scroll bar. Template, Step and Waiting since sit 18 px right of their captions at both 1920 and 1260.
   - **Acceptance:** Given the seeded demo and the owner signed in, when I open Approvals → Exams at 1920 or 1260 wide, then Template, Step and Waiting since start within 3 px of their captions.
   - **Screenshots:** `w1920-approvals-exams.png`, `w1260-approvals-exams-zoom.png`.
2. **[Cloud] EG: list values drift 15–19 px right of their captions when a list has no scroll bar, and at 1260 wide** (estimate 3)
   - **Story:** As a user, I want every list value under its caption at any window size, so that I can tell which column is which.
   - **What happens:**
     - PR 22 means to keep the scroll bar on, but it is hidden whenever the rows fit, and the right-hand columns then sit 17–19 px right: Exams with the SME review filter, and Approvals → Questions.
     - At 1260, Exams All and Question bank are 15–16 px off even with the bar showing.
   - **Acceptance:**
     - Given the seeded demo, when the Exams, Approvals or Question bank list fits without scrolling at 1920, then each value starts within 3 px of its caption.
     - Given a 1260-wide window, when any of those lists shows, with or without a scroll bar, then each value starts within 3 px of its caption.
   - **Screenshots:** `w1920-exams-fits-zoom.png`, `w1920-approvals-questions-fits-zoom.png`, `w1260-exams-zoom.png`, `w1260-questionbank-zoom.png`.

## Summary

The app built and seeded cleanly (`Created:`, `Seeded:`, `Built:`; no compile or VBA errors).
Items 1 to 7 did not all pass: item 1 (both sizes) and item 3 fail because the vertical scroll bar hides when rows fit and values then sit 17–19 px right of their captions (15–16 px at 1260 even with the bar), while items 2, 4, 5, 6 and 7 pass.
