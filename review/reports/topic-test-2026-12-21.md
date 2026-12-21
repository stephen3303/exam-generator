# Access check for PR 24 (anyone writes; SMEs review): 2026-12-21

- **VM:** VREVIEW-03
- **Prompt:** `TOPIC-LIST-CHECK-PROMPT.md` on branch `test-prompts/topic-list-check` (at `fefe8a3`)
- **Branch tested:** `claude/eg-topic-picker-1797449099` (PR 24)
- **Commit tested:** `git log --oneline -1` printed `01f3113 Merge main (PR 22 list columns) into the topic picker branch` (the expected commit)
- **Access:** Microsoft 365 (16.0), desktop
- **Result:** the build and seed worked, and items 1 to 7 all PASS. No compile or VBA error dialog appeared at any point.

## Deviations from the prompt

1. **Clone folder.** The prompt clones into `$HOME\eg-topic-test` and then adds a new HKCU Trusted Location (`ExamGenTopic`). On this VM, adding a Trusted Location is blocked by the session's safety rules and must not be worked around. Instead I cloned into `C:\Users\claude\Projects\review-scratch\eg-topic-test`, which is already a Trusted Location (subfolders allowed). I skipped the registry step. The app opened with no security bar, so no Enable Content was needed. Everything else ran exactly as written.
2. **Close Access first.** No `MSACCESS.EXE` was running at the start.
3. **Personnel file.** No Personnel file existed beside the data file. `seed-demo.ps1` made one in `access\Personnel`, with this Windows account (`claude`) as owner. No `-OwnerUser` was needed.

## Part 2 output

`.\backend\new-backend.ps1`
```
BuildBackEndAt: OK
Created: C:\Users\claude\Projects\review-scratch\eg-topic-test\access\build\ExamGen_BE.accdb
```

`.\tools\seed-demo.ps1 -NoDocs`
```
Seeding C:\Users\claude\Projects\review-scratch\eg-topic-test\access\build\ExamGen_BE.accdb (this takes a few minutes; Word runs hidden for the documents)...
OK
Data file: C:\Users\claude\Projects\review-scratch\eg-topic-test\access\build\ExamGen_BE.seeding.accdb
Personnel file made: C:\Users\claude\Projects\review-scratch\eg-topic-test\access\Personnel\Personnel_be.accdb (its key is in Personnel.key beside it)
Owner claude: app password set to the demo password (it had none).
Owner: claude (S. Owner), Exam Generator admin with DH, XO and SM, signed in by this Windows account.
People: 8 made-up people added to the Personnel file (8 in the demo), all with the demo password, emails off. rford's Exam Generator access is turned off.
Topics: 6 in use and 1 turned off (the open topic checks add a seventh). Templates: Basic Qualification Board (9 questions), Damage Control Refresher (4), Deck and Hazmat Qualification (8) and Comprehensive Board (12).
References: 7 made-up references.
Question bank: 80 questions written, submitted and approved by the DH, XO and SM.
Other questions: 6 drafts; 5 waiting on the DH (one of them sent back once and fixed), 3 on the XO and 3 on the SM; 1 rejected by each of the DH, XO and SM; 3 approved versions 2 (versions 1 retired); a version 2 in draft and one waiting on the DH.
Open topic checks: PASS. A new topic with no SMEs (Rules of the Road) is in everyone's topic list; mhale's question in it goes to the DH; with an SME added, the next waits on that SME, whose approval sends it to the DH; a third, left with no SME when the admin took the SME off, moved on to the DH; dreyes's Damage Control question waits on its SMEs, achen and srivera, and on no one else.
Exams: approved E1, E2 (a question swapped), E3, E4; waiting on the DH E5, on the XO E6, on the SM E7, on the XO again E8 (version 2); sent back by the DH E9, by the XO E10 (every topic), by the SM E11; with their SMEs E12 (engineering signed off) and E13 (nothing signed off).
Word documents: skipped (-NoDocs). Download a copy on the Exams page makes them.
Dates: spread over the last 80 days.
Questions by status: Approved 80, Draft 7, In Review 16, Rejected 3, Retired 3.
Exams by status: Approved 4, In Review 4, Rejected 3, SME Review 2.
Waiting by step: questions SME 1, DH 9, XO 3, SM 3; exams DH 1, XO 2, SM 1.
Open SME reviews: 22. Audit rows: 594. Error log rows: 0.
Seeded: C:\Users\claude\Projects\review-scratch\eg-topic-test\access\build\ExamGen_BE.accdb
Made-up people sign in with the password ExamDemo-2026. Open build\ExamGenerator.accdb (built with -BackEnd on this file).
```

`.\build.ps1 -BackEnd .\build\ExamGen_BE.accdb`
```
BuildAll: OK
Built: C:\Users\claude\Projects\review-scratch\eg-topic-test\access\build\ExamGenerator.accdb
```

## Results

| # | Check | Result | Notes |
|---|---|---|---|
| 1 | Seed check | **PASS** | The seed report has `Open topic checks: PASS. ...`. As the owner, Admin: Topics lists Rules of the Road with SMEs "None yet", 0 approved, Active. Shot `01`. |
| 2 | Anyone can write in a new topic | **PASS** | Owner added the topic Rigging (no SMEs). As `mhale` (XO), **New question** was enabled. Typing `Rig` listed Rigging (shot `02c`). Typing `Leg` showed "No matches", so Legacy Seamanship was not offered (shot `02d`). Submitted an MC question (Easy, 1 pt, UNCLASSIFIED, 2 options with A correct, Seamanship Handbook para 2.1) as Q110. The toast said it went straight to the DH and named them (shot `02f`). The header then read "Q110 v1, In Review. Waiting on the DH." |
| 3 | A non-SME's question goes to the topic's SMEs | **PASS** | As `dreyes` (DH), a Damage Control question was submitted as Q111. The toast named Chen and Rivera (shot `03a`). As `achen`, Approvals listed Q109 (the seeded material condition question) and Q111, with the stepper on SME (shot `03c`). The Dashboard's "Waiting on you" listed both as Approve at step SME (shot `03b`). Approving Q111 gave a toast ending "...to the DH next." (shot `03d`, see the messages section). As `jpatel` (an SME on other topics), Approvals showed Questions (0), "Nothing waiting for you" (shot `03e`). |
| 4 | An SME's own question skips the SME step | **PASS** | As `achen`, a Seamanship question was submitted as Q112. The toast named the DH holders, not SMEs (shot `04`). The header read "Waiting on the DH." |
| 5 | Last SME taken off moves it on | **PASS** | Owner added `ckim` as Rigging's SME (toast "SME added."). As `mhale`, a second Rigging question was submitted as Q113. The toast named Kim (shot `05b`). Owner then took `ckim` off Rigging, and the toast reported 1 question moved on to the DH (shot `05c`). On the owner's Approvals, Q113 waits at DH, with SME ticked (shot `05d`). Its History has a "Moved on" row (shot `05e`, rows below). |
| 6 | New reference for anyone | **PASS** | As `mhale`, the References tab has **New reference** enabled, while Save and More are disabled (shot `06a`). I added a reference with number RM-1, rev A. Toast below (shot `06b`). After the add, Save and More stayed disabled for mhale. |
| 7 | Error log | **PASS** | Owner > Admin: Logs > Errors: "0 entries", "The error log is empty. Nothing has been recorded yet." (shot `07`). A read-only OLEDB count of `error_log` in the data file after all the steps also gave **0 rows**, so the page's date filter was not hiding any. |

## Every message, word for word

**Item 2**
- Admin: Topics > New topic, prompt: "Name of the new topic:"
- Toast after the topic was added: "Topic added. Add its SMEs on the right."
- Submit confirmation (Question editor): "Submit the new question for approval?" followed by "Unless you're an SME on its topic, its SMEs review it first. Then it goes to the department head, the XO and the senior member. You can't change it while it is in review; if it is rejected, it comes back to you."
- Toast after submit (Q110, Rigging, mhale): "No SME on its topic can review it, so it went straight to Owner, Site; Reyes, Dana (CDR)."

**Item 3**
- Toast after submit (Q111, Damage Control, dreyes): "Submitted to its topic's SMEs (Chen, Rivera) for review."
- achen's Approvals detail pane for an SME item: "Waiting on your review as an SME on its topic. Approve sends it on to the DH."
- Toast after achen approved Q111: the Approve button's tooltip covered the start, so the screenshot shows only "...to the DH next." No confirmation dialog appeared. The source builds this toast in `modApprovals.bas:223` as `"Approved. " & QuestionRef(key, ver) & " goes to the " & RoleCodeOf(nextId) & " next."`, so the full text should have been "Approved. Q111 v1 goes to the DH next." The audit trail records "Approved Q111 v1, SME" by Chen, Alex (LT) at 21 Dec 26 0:57.
- jpatel's Approvals: "Nothing waiting for you" / "Questions sent to your step of the chain show here."

**Item 4**
- Toast after submit (Q112, Seamanship, achen): "Submitted to Owner, Site; Reyes, Dana (CDR)."

**Item 5**
- Toast after adding ckim to Rigging: "SME added."
- Toast after submit (Q113, Rigging, mhale): "Submitted to its topic's SMEs (Kim) for review."
- Toast after taking ckim off Rigging: "Taken off this topic. They keep the SME role for any other topic. 1 question waiting on no SME now went on to the DH."
- Question bank detail for Q113: "In Review, waiting on the DH. Moved on by Owner, Site at 01:06 on 21 Dec."
- Q113 History, copied with the dialog's Copy button:
  ```
  History of Q113
  21 Dec 2026 01:06	v1	Moved on	Owner, Site (SME)	Moved on by the app: no SME on its topic can review it now.
  21 Dec 2026 01:05	v1	Submitted	Hale, Morgan (CAPT) (SME)
  21 Dec 2026 01:05	v1	Authored	Hale, Morgan (CAPT)
  ```

**Item 6**
- Add a reference dialog: "It goes into the shared list, where anyone writing a question can cite it. Give the number and revision as the document shows them."
- Toast after adding: "Reference added. Anyone writing a question can cite it now."

**Other messages seen while writing questions**
- Answer options banner with 0 options: "The question needs at least two options (it has 0)."
- Answer options banner with 2 options and none marked: "mark the question's correct option." (it starts with a lowercase letter, see Observations)
- Answer options banner after marking: "The question has its options and one correct answer."
- References banner with none cited: "No references yet. Cite at least one before the question is submitted."
- References banner after citing: "1 reference cited. The paragraph says where in it the answer is."

## Error log rows

None. The Errors tab showed 0 entries, and `SELECT COUNT(*) FROM error_log` on the data file gave 0.

## Observations (not failures, outside what the items test)

1. **Avatar initials.** On Approvals and in History, the author's avatar circle shows the first letter of the surname plus "(" from the rank: "R(" for Reyes, Dana (CDR), "C(" for Chen, Alex (LT), "H(" for Hale, Morgan (CAPT). See shots `03c`, `05d` and `05e`. It looks like the initials are taken from the "Surname, First (RANK)" display string.
2. **Lowercase banner.** The Answer options warning "mark the question's correct option." starts with a lowercase letter.
3. **Approve gives no confirmation.** Approve on Approvals acts at once, and its toast sits under the Approve button's tooltip, so the first words are hidden while the mouse is still on the button.
4. **Not app faults.** The new reference was typed as "Rigging Manual (demo)" but saved as "Rigging Manual demo". The UI driver's keystroke tool (SendKeys) treats "( )" as special characters, so the app is not at fault. On submit, the question editor's Save button keeps its blue look while the header says the question can't be changed. I did not test whether Save does anything there.

## Linear issues to file

None. No item failed. The observations above are minor and outside this check, so I filed no issues and changed no existing ones.

## Screenshots

In `review/reports/screenshots/topic-2026-12-21/`: `01-topics-rules-of-the-road`, `02a-rigging-added`, `02b-mhale-question-bank`, `02c-topic-list-rig`, `02d-topic-list-leg`, `02e-submit-confirm`, `02f-toast-straight-to-dh`, `03a-dreyes-toast-smes`, `03b-achen-dashboard`, `03c-achen-approvals`, `03d-achen-approve-toast`, `03e-jpatel-approvals-empty`, `04-achen-own-question-toast`, `05a-ckim-added`, `05b-mhale-toast-kim`, `05c-ckim-taken-off-toast`, `05d-q113-waits-at-dh`, `05e-q113-history`, `06a-mhale-references`, `06b-reference-added`, `07-error-log` (all .png, 1920x1200).

## Summary

Build and seed: the fresh data file, seed (`Open topic checks: PASS`) and front-end build all succeeded at `01f3113`, with no compile or VBA errors.
Items 1 to 7: all PASS, and the Error log is empty.
