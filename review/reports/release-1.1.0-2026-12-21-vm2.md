# Release check for Exam Generator 1.1.0 (VM 2, 21 Dec 2026)

Result: **FAIL.** The build, seed and locked copy all completed. Functional checks 1 to 14 passed everywhere they were run. The locked copy fails part 3 item 2: Access's full ribbon stays, so any signed-in user, an SME included, can open a SQL query and read or edit any table (Blocker, F1). The page walk found no Blocker or Major.

## Setup

| | |
|---|---|
| VM | VREVIEW-02 (Windows Server 2025 Standard Evaluation, build 26100) |
| Access / Office | Microsoft 365 Access 16.0.20625.20206, Click-to-Run, 64-bit (Word from the same install; Outlook not used) |
| Display | 1920x1200 at 100% scaling |
| Commit tested | `74a21a77fa27130a025bda10e8129c7e618410f9`, branch `release/v1.1.0-version` (draft PR 25) |
| Prompt | `RELEASE-1.1.0-CHECK-PROMPT.md` on `test-prompts/release-1.1.0-check` |
| Trusted Location | `access\build\` added under HKCU (ExamGenRelease, subfolders on). Not refused. |

### Deviations from the prompt

1. **VM and names.** The prompt is written for VREVIEW-03; Stephen asked for VM 2. The report, screenshots and branch use the `-vm2` names Stephen gave: `review/reports/release-1.1.0-2026-12-21-vm2.md`, `review/reports/screenshots/release-1.1.0-2026-12-21-vm2/`, branch `review/2026-12-21-release-1.1.0-vm2`.
2. **Outlook excluded (Stephen).** Every Outlook or email step in checks 4, 6 and 9 to 14 is marked "Not tested (Outlook excluded for 1.1.0 by Stephen)". The rest of each item was run.
3. **Check 5 not run as written.** The only warning toast with a long note is `modNotify.SendNoticesWithToast`, and its note says why an email notice wasn't sent, so it needs Outlook. A long success toast from the same control *was* cut off (F3), so this check is likely to fail once it can be run. Note: `main` now carries PR 27 (`fix/toast-long-note`), which is not in the commit tested.
4. **Check 1: data version 1 file.** The worktree at `53aec40` failed its own build (error 2104 in `pgAdmRules`), so no v1 front end could be made. A v1 data file was made with that worktree's `new-backend.ps1`, which worked, and was opened with this build.
5. **Check 2: the second copy was a DAO holder, not a second app copy.** The v1 app couldn't be built (deviation 4), and an app copy at version 4 doesn't hold the tables the upgrade needs. A PowerShell DAO session held all 24 tables open (holding only `tblSettings` did not block the upgrade).
6. **Check 9: the two copies were 1.6 s apart, not simultaneous.** Copy A (ckim) signed off at 07:37:39. Copy B (achen) opened My reviews about 1.6 s later.
7. **Check 11 last bullet not tested.** The seed gives the owner an app password, the app can't clear one ("leave it blank to keep it"), and the VM has no second Windows account to sign in from.
8. **125% scaling not tested.** Changing display scaling on this VM needs a sign-out, which would end the session's other work.
9. **Test data side effect.** During the first two-copy attempt for check 9, a click meant for copy A reached copy B, and achen signed off E13 Damage Control by mistake. The test harness now checks which window is in front before it clicks.

## Part 2: build, seed, release copy

`access\backend\new-backend.ps1`:
```
BuildBackEndAt: OK
Created: C:\Users\claude\eg-release-110\access\build\ExamGen_BE.accdb
```

`access\tools\seed-demo.ps1` (paths shortened to `build\`):
```
OK
Owner claude: app password set to the demo password (it had none).
Owner: claude (S. Owner), Exam Generator admin with DH, XO and SM, signed in by this Windows account.
People: 8 made-up people added to the Personnel file (8 in the demo), all with the demo password, emails off. rford's Exam Generator access is turned off.
Topics: 6 in use and 1 turned off (the open topic checks add a seventh). Templates: Basic Qualification Board (9 questions), Damage Control Refresher (4), Deck and Hazmat Qualification (8) and Comprehensive Board (12).
References: 7 made-up references.
Question bank: 80 questions written, submitted and approved by the DH, XO and SM.
Open topic checks: PASS. ...
Word documents: 4 made, in build\Exam documents
Questions by status: Approved 80, Draft 7, In Review 16, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions SME 1, DH 9, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 598. Error log rows: 0.
Seeded: build\ExamGen_BE.accdb
```

`access\build.ps1 -Release`:
```
BuildAll: OK
Locked release copy: build\ExamGenerator.accde
Built: build\ExamGenerator.accdb
```

No compile or VBA error appeared at any point.

## Results

| Check | Result | Notes |
|---|---|---|
| 3.1 Version | PASS | Splash reads "Version 1.1.0" (`rel-01-splash`). |
| 3.2 Locked copy | **FAIL** | Navigation pane hidden; no form design view; F11 and Ctrl+G do nothing; Shift doesn't skip sign-in. But the full ribbon stays, and Create > SQL Query / Query Design / Table Design / Macro / Visual Basic are enabled for every user. See F1. |
| 1 Upgrade | PASS | The v1 data file upgraded to SchemaVersion 4 with no error. |
| 2 Upgrade while open | PASS (deviation 5) | The upgrade stopped with a clear message (below) and logged error 3262. No raw error. |
| 3 Word page markings | PASS | E5 (3 pages): pages marked CUI, CUI, UNCLASSIFIED to match their content; "Page n of 3"; cover and body formatting kept (`rel-27-item3-download`). |
| 4 Outlook | Not tested | Outlook excluded for 1.1.0 by Stephen. |
| 5 Toasts | Not tested (deviation 3) | The long success toast is cut (F3). |
| 6 Page timers | Not tested | Every step is about email. Outlook excluded for 1.1.0 by Stephen. |
| 7 Release build | PASS (with F1) | Every page opened for every role (part 5). |
| 8 Replaced questions | PASS | E14 DC sign-off refused until Q11 was swapped; after the swap, sign-off worked. On E15, signing off Engineering last sent DC back to its SMEs (ChangeNo 2, new tasks 111 and 112), and E15 stayed in SME review instead of reaching the DH. The email part was not tested (Outlook excluded). |
| 9 New SMEs | PASS (deviation 6) | ckim, added to Engineering, had a review for Release check A. Race: after copy A signed off, copy B's My reviews no longer listed it; DAO showed tasks 105/106 Closed, 114 Done, and 0 open tasks on signed-off topics. |
| 10 Speed | PASS | As achen, with E12, E13 and E15 in SME review: My reviews settled in 995 ms, Exams in 859 ms. |
| 11 Sign out | PASS (last bullet not tested, deviation 7) | (a) Reopened on the next person's Dashboard with only their pages. (b) Close app on the sign-in screen closed the app. (c) A no-role person got the message below and the app closed. |
| 12 Who may approve | PASS (email parts not tested) | (a) The owner (DH+XO+SM) kept Q11 v2 on Approvals with Approve enabled through to the SM. (b) **A double-click at E5's DH step approved both the DH and XO steps** (toast "Approved. E5 v1 goes to the SM next."). The check asks only for a yes/no; see F6. (c) achen (DH and SME) wrote Q4 v2, srivera submitted it; it was not on achen's Dashboard; achen's Approvals listed it with the reason and Approve disabled; dreyes's Dashboard listed it. |
| 13 Upgrade backup, skipped checks | PASS | (a) `ExamGen_BE.accdb.v1.bak` sat next to the data file. (b) With a duplicate planted, the upgrade left out uxLevelName, said so once (below), logged error 3022, and didn't repeat the message on a palette switch. |
| 14 Any topic, its SMEs review | PASS (email parts not tested) | (a) A new topic was in mhale's list (the turned-off topic was not); with no SME, Q112 went straight to the DHs. (b) dreyes's DC question Q113 went only to achen and srivera. (c) An SME's own question skipped the SME step. (d) Taking the only SME off a topic moved Q114 on to the DH, with an app entry in History. |
| 5 Roles | PASS | See "Roles" below. |
| 5 Sizes | PASS (125% not tested, deviation 8) | 1920 maximized for every role; 1260 restored as owner on every page. |
| 5 Palettes | PASS | All 8 palettes (Navy, Midnight, Slate, Forest, Harbor, Teal Navy, Graphite, High Contrast) on Dashboard, Approvals, Exams and Question bank. Midnight and Graphite are the dark ones; the app has no separate light/dark switch. Navy restored. |
| 5 Lists | PASS (with F5) | Text columns sit within 2 px of their captions on Approvals, Exams, Question bank and My reviews, with and without a scroll bar (measured in pixels). Status and kind pills sit 7 to 19 px left of their captions (F5). |
| 5 Flows | PASS | Covered by checks 8 to 14: write, submit, review, sign off, swap, approve, reject reason, generate, download, sign out. |
| 6 Error log | PASS | The main data file's Error log is empty (0 rows). Two rows in the upgrade test files come from planned tests (below). |

### Roles (sidebar pages)

| Person | Roles | Sidebar | Not offered |
|---|---|---|---|
| claude (S. Owner) | admin, DH, XO, SM | Dashboard, Approvals, Exams, Question bank, Statistics, Topics, Templates, People and routing, Rules and lists, Help topics, Logs, Help, My settings | My reviews (no SME role) |
| dreyes | DH | Dashboard, Approvals, Exams, Question bank, Statistics, Help, My settings | My reviews and every Admin page |
| mhale | XO | Dashboard, Approvals, Exams, Question bank, Statistics, Help, My settings | My reviews and every Admin page |
| achen | SME | Dashboard, My reviews, Approvals, Exams, Question bank, Statistics, Help, My settings | every Admin page |
| nrole (YN1 Noel Role) | none | none: the app explains and closes (check 11c) | everything |

The sidebar never offered a page a role shouldn't have, and the navigation pane and F11 are blocked. However, the ribbon (F1) gives every role a route to the tables that skips every page.

## Findings

| # | Severity | Finding | Screenshot |
|---|---|---|---|
| F1 | **Blocker** | The locked .accde keeps Access's full ribbon. Create > SQL Query, Query Design, Table Design, Macro and Visual Basic are enabled for every user. As SME achen, `SELECT PersonID, IsAdmin FROM tblPeople` opened an updatable datasheet (it has a new-record row), so an SME could make themselves an admin. As the owner, `SELECT TOP 5 * FROM tblQuestions` opened an editable datasheet. Nothing was edited. `tools\ReleaseLock.ps1` sets only AllowBypassKey, StartUpShowDBWindow and AllowSpecialKeys. | `rel-07-owner-create-tab`, `rel-09-owner-sql-datasheet`, `rel-129-achen-create-tab`, `rel-131-achen-sql-tblpeople` |
| F2 | Minor | dreyes's Dashboard counts and lists Q113 v1 (written by dreyes) as "Approve" at the DH step, and Approvals counts it too, but Approve and Reject are disabled: "You wrote this question, so another DH has to approve or reject it." For achen, an own question (Q4 v2) was left off the Dashboard, so the two cases behave differently. | `08-dreyes-dashboard-1920`, `13-dreyes-approvals-ownq113-1920` |
| F3 | Minor | A long success toast is cut off. After the E15 Engineering sign-off, it showed "...to swap before the exam goes" and lost "to the DH." Full text: "Signed off. Another topic had a question replaced or retired since the draw, so it went back to its SMEs to swap before the exam goes to the DH." | `rel-61-toast-cut` |
| F4 | Minor | Disabled primary buttons keep their fill with grey embossed text, which looks broken: "Download a copy" on Exams, Approve and Reject on an own question. In Graphite, "Download a copy" is faint white on white. | `04-achen-exams-1920`, `13-dreyes-approvals-ownq113-1920`, `69-owner-exams-graphite-1920` |
| F5 | Minor | Status and kind pills don't line up with their captions: the pill's left edge is 9 px left of STATUS on Exams, 7 px on Question bank and 19 px left of KIND on Approvals, but 2 px on My reviews. | `03-achen-approvals-1920`, `22-owner-exams-1920` |
| F6 | Minor | A double-click on Approve at E5's DH step approved both the DH and the XO step for the owner (who holds both roles). A single click stops after one step. | `rel-23-item12b-doubleclick` |
| F7 | Minor | After sign-out, the previous person's page stays visible behind the Sign in dialog (for example achen's My settings with their email address). After a no-role sign-in, the previous owner's admin sidebar stays visible behind the message. | `rel-84-item11c-norole` |
| F8 | Minor | The Swapped note pill is clipped ("apped, given lat"), and the History comment for Q114's move is cut. | `rel-56-item8-swapped`, `rel-128-item14d-history` |
| F9 | Minor | Initials avatars take "(" from the rank: "C(", "H(", "R(". | `03-achen-approvals-1920` |
| F10 | Minor | Check 12c: the submit toast "Submitted to Chen, Alex (LT); Owner, Site; Reyes, Dana (CDR)." names achen, who wrote the question and can't approve it. | `rel-99-item12c-own` |
| F11 | Polish | My reviews truncates EXAM FOR and TOPIC while the row has free space, and shows a lone filter icon at the right of the header. Its "Sent back" box text is cut ("Two damage contr... (the rest is in its History...)"). | `02-achen-myreviews-1920` |
| F12 | Polish | Lists top-align text but vertically centre #, STEP, TYPE, DIFFICULTY and the pills. | `22-owner-exams-1920`, `23-owner-questionbank-1920` |
| F13 | Polish | Text cut at 1260 or in narrow fields: "MOST CITED REFERE" (Statistics), "Communications and Secur" (Question bank pane), "Exporting and importing the b" (Help topics), Approvals "Submitted by ... at (". | `38-owner-statistics-1260`, `33-owner-questionbank-rejected-1920`, `29-owner-helptopics-1920` |
| F14 | Polish | Check 8: the sign-off confirm appears before the refusal, so the user confirms and is then refused. Check 14a: the validation message starts lowercase ("the new question can't be submitted yet: • References: cite at least one reference."). | `rel-51-item8-refused` |
| F15 | Polish | The owner has no email address in the Personnel file, so My settings says "The Personnel file has no email address for you. Ask the admin to add it." to the admin. | `31-owner-settings-1920` |

## Message texts

FAIL F1 has no app message: Access opens the SQL window and the datasheet with no warning.

Check 2 (upgrade while another copy holds the file):
> The shared data file needs an update that this copy of Exam Generator couldn't make, most likely because Exam Generator is open on another computer.
>
> Close Exam Generator on every other computer, then open it here again.

Check 8 (sign-off refused):
> 1 question on this topic was replaced by a newer version or retired since the exam was drawn. Swap it first (Swap lists the newer version), then sign off.

Then: "Swapped. Q11 v2 is on the exam in place of Q11 v1."

Check 11c (no role):
> You're signed in as YN1 N. Role, but you don't have an Exam Generator role yet, so there's nothing here you can open. Ask the Exam Generator admin (S. Owner) to add you under Admin: People and routing.

Check 12c, Approvals detail for achen: "You wrote this question, so another DH has to approve or reject it. A new version of v1, which stays in use until this one's last approval."

Check 13b:
> The last update of the shared data file had to leave out these checks, because rows already in it break them: uxLevelName.
>
> The app's own checks still apply. Admin: Logs has the details. Once the rows are fixed, add the checks in the data file and delete its tblSettings row UpgradeSkipped.

Check 14d: "Taken off this topic. They keep the SME role for any other topic. 1 question waiting on no SME now went on to the DH."

## Error log

As the owner, Admin: Logs > Errors on the main data file shows "The error log is empty. Nothing has been recorded yet." `error_log` has 0 rows (`46-owner-errorlog-1260`).

The upgrade test copies have their own data files, and each has one row from a planned test:

| File | id | When | Number | Source | Description | Context | Cause |
|---|---|---|---|---|---|---|---|
| `build\up4\ExamGen_BE.accdb` | 1 | 21 Dec 2026 07:19:34 | 3262 | modSignIn.UpgradeData line 352 | Could not lock table 'tblExamTopics'; currently in use by user 'admin' on machine 'VREVIEW-02'. | from version 1 | Check 2: the DAO holder kept the tables open on purpose. |
| `build\up3\ExamGen_BE.accdb` | 1 | 21 Dec 2026 07:22:37 | 3022 | modSignIn.UpgradeData line 488 | The changes you requested to the table were not successful because they would create duplicate values in the index, primary key, or relationship. ... | uxLevelName left out: rows in the data file break it (a duplicate, or a row pointing at nothing). The app's own checks still apply. | Check 13b: the duplicate was planted on purpose. |

Both rows show computer VREVIEW-02, front-end build 2026-12-21 07:13, and no user name (the upgrade runs before sign-in).

## Test data left in the seeded data file

- Q11 v2 approved (v1 retired); Q4 v2 waiting on the DH; Q112, Q113 and Q114 waiting on the DH.
- E14 "Release check A" at the DH; E15 "Release check B" in SME review (DC reopened).
- E13 Damage Control signed off by achen by mistake (deviation 9).
- ckim added as an SME on Engineering Fundamentals; "Release Check Topic" added (no SMEs now).
- New person nrole (YN1 Noel Role, no roles).
- achen was given DH and then had it removed again.
- Palette changed during the walk and set back to Navy.

## Screenshots

Everything is in `screenshots/release-1.1.0-2026-12-21-vm2/`.

- `NN-<role>-<page>-<width>.png`: one shot per page for each role at 1920 (01 to 33), and every owner page at 1260 (34 to 46).
- `palettes-grid-0..3.png`: the 32 palette shots, in order Midnight, Slate, Forest, Harbor, Teal Navy, Graphite, High Contrast, Navy, each on Dashboard, Approvals, Exams and Question bank. Two dark ones are also kept at full size.
- `rel-*.png`: evidence from parts 3 and 4.

## Linear issues to file

Linear refused new issues because the workspace has reached its free issue limit, so this one is filed here instead.

**Title:** `[Cloud] EG: the locked release copy lets any signed-in user open Access's query and design tools`
- Labels: Cloud, Exam Generator, Security, Bug
- Project: Navy Access Solutions
- Priority: Urgent (blocks 1.1.0)
- Estimate: 3
- Description: As the Exam Generator admin, I want the locked release copy (.accde) to offer only the app's own pages, so that no signed-in user can read or change the data file outside the app's rules.
  - Given the locked .accde, when any user is signed in, then the ribbon shows no Create, External Data or Database Tools commands, and no query, table or VBA design window can be opened.
  - Given an SME, when they try any route outside the app's pages (ribbon, right-click, keyboard), then they can't open a datasheet on a table or query.
  - Given the unlocked .accdb, when a developer opens it, then the full ribbon is still there.
  - Evidence: F1 above. Likely fix: a custom ribbon (USysRibbons, startFromScratch) plus AllowFullMenus and AllowShortcutMenus off in `tools\ReleaseLock.ps1`, checking that the app's own right-click menus still work.

## Summary

- Build, seed and .accde: yes. BuildBackEndAt OK, seed OK (Open topic checks: PASS, 0 error log rows), BuildAll OK with the locked release copy made.
- Functional checks 1 to 14: every check that was run passed. 4, 5 and 6 were not tested (Outlook excluded), nor were the email parts of 8, 9, 12 and 14 or the last bullet of 11. Part 3.2 failed: the locked copy's ribbon lets any user query and edit the tables (Blocker).
- Page walk: no Blocker or Major. 9 Minor and 5 Polish findings.
