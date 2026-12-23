# Access check for PR 26 (release check fixes): 2026-12-23, rerun

- **VM:** VREVIEW-02
- **Prompt:** `test-prompts/release-polish-check` at 11ef1cc, `RELEASE-POLISH-CHECK-PROMPT.md`
- **Branch tested:** `claude/eg-release-polish-1797856437` (PR 26)
- **Commit tested:** `7fa94b9 Add part: store the part's id, not its Field object, in TempVars` (the branch's latest when the report was written)
- **Outlook:** not used; emails left off.
- **Result: 7 of 10 pass; items 3, 4 and 7 fail, each on a small display fault.** No compile or VBA error appeared, and the error log is empty.

This replaces the report of the first run the same day, which stopped at item 1 on error 32538 at 01114db. That report is in this branch's history (9832934). Its screenshots have no `r2-` prefix; this run's do.

## 0. Before you start

One Access window was open: the first run's own copy, still on its error 32538 dialog. It was ended, as part 0 says. No other run was working.

## 1. Get the code

`$HOME\eg-polish-test` existed, so it was fetched, switched and reset to the branch as the prompt says. `git log --oneline -1`:

```
7fa94b9 Add part: store the part's id, not its Field object, in TempVars
```

The first `seed-demo.ps1` try refused: "The data file is open (...\ExamGen_BE.laccdb exists). Close every Access window and try again." Ending the leftover Access by force had left its lock file behind. With no Access running, `ExamGen_BE.laccdb` and `ExamGenerator.laccdb` were deleted from the build folder and the seed ran clean. This is a result of the test setup, not of PR 26.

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

The build folder was trusted (`ExamGenPolish`) and the app started signed in as the owner on the Dashboard, with 19 approvals waiting.

## 3. Items

| # | Item | Result | Notes |
|---|------|--------|-------|
| 1 | Question editor | **PASS** | Add option: off for True/false, on for Multiple choice, off again. Add part and Edit part: no error. With a part, the part box shows and is on for Multiple choice; both are off for True/false. Topic picked by mouse. Submit first asks for confirmation; the refusal comes after OK (note 1). |
| 2 | Word copy, true/false | **PASS** | E4: three true/false questions (3, 7, 8), each with "Circle one:    True    False" indented like options, under the UNCLASSIFIED page marking, no answers. The toast sits above both buttons. |
| 3 | Wrapped table cells | **FAIL (small)** | Every table is clean at both sizes except Question bank at 1260 with "the" searched: a yellow strip shows under the third line of 7 rows. |
| 4 | Approvals detail and avatars | **FAIL (small)** | Both lines are right and whole at both sizes, and the avatar reads AC. At 1920 the tooltip runs off the right edge of the screen, so its whole sentence can't be read. |
| 5 | One approval per press | **PASS** | Q89 and E5: the double-click approved only the DH step; the next press approved the XO step. |
| 6 | Pick lists by mouse | **PASS** | Topics and People: a mouse click picks and closes the list; Down and Enter also picks. Add worked, and the SME was taken off again. |
| 7 | My reviews | **FAIL (small)** | Every behavior passes. Only the info box's tooltip fails: at 1920 it runs off the screen, as in item 4. The box itself shows its whole text. |
| 8 | Dashboard | **PASS** | ckim with nothing waiting: no Open button. Owner: Open shows, and it opened E6 in Approvals. |
| 9 | Access turned off | **PASS** | rford: the sidebar shows only Help and My settings. The app closed after OK. |
| 10 | Error log | **PASS** | "The error log is empty". |

### Item 3: the strip

1 px high and about 17 px wide, under the third line of Q100 v1, Q85 v1, Q66 v1, Q48 v1, Q46 v1, Q21 v2 and Q18 v1 (all 62 rows were looked at). It looks like the top of the highlight on the hidden fourth line. Likely cause, read but not tested: BuildGrid in `kit/modules/modUIKit.bas` gives wrapped cells 1 px to spare. No letter tops show, and no descenders are cut. At 1920 the text fits on one line and nothing shows.

### Item 4

- Q89: "Written by Chen, Alex (LT)." / "Submitted by Chen, Alex (LT) at 16:52 on 19 Dec."
- **AC** shows in both places an avatar was found: the Approvals detail and the History dialog.
- The tooltip is whole at 1260. At 1920 it was cut at every pointer position tried along the line. Access opens it at the pointer on one line, and `TipText` in `modGlobals.bas` limits its length but adds no line breaks.

### Item 5

| | Double-click | One more press |
|---|---|---|
| Q89 | "Approved. Q89 v1 goes to the XO next." | "Approved. Q89 v1 goes to the SM next." |
| E5 | "Approved. E5 v1 goes to the XO next." | "Approved. E5 v1 goes to the SM next." |

### Item 7

- **Exam for** wraps to two lines. The Swap subtitle wraps, nothing is clipped, and the buttons show.
- Swap on E13: Q25 to Q24 gave the pill "Swapped"; Q68 to Q61 gave "Swapped, given lately", in full at both sizes. One given-lately question (Q22) was refused by the overlap rule (message 9).
- **Replaced question:** no topic showed one, so one was made. The owner's "Edit as new version" is greyed (the owner isn't an SME), so **achen** made Q42 v2 and the owner approved it at all three steps. As achen, Sign off on E13 Damage Control gave the refusal first (message 14), and no "can't be undone" question came before or after it.
- **Row picked after sign-off:** the middle row (4 of 7, E12 Damage Control) went to the row below it (E13 Damage Control). The last row (E13 Seamanship) went to the row above it (E13 Engineering Fundamentals).

### Item 8

Everyone with access had something waiting, so ckim's two open reviews (E10 Seamanship, E13 Communications and Security) were signed off first.

### Notes outside the ten items

1. Submit on an empty question asks "Submit the new question for approval?" before it says the question can't be submitted. The prompt doesn't mention that step, so it isn't counted as a FAIL.
2. The parts bar says "The parts give 1 points."
3. Approvals, Reject dialog: the third line of the "GOES BACK TO" text is cut at the bottom (`r2-i4-note-reject-dialog.png`).
4. My reviews: the Topic column cuts "Engineering Fundamentals" and "Communications and Security" even at 1920, with space to spare beside it.
5. My reviews: the Sent back box shortens the reason ("... (the rest is in its History on the Exams page)") with room for another line.
6. Approving a new version says "Exams that already have v1 keep it", but an SME can't sign off an exam topic that still has v1 until it is swapped.

## Messages (exact text)

" / " marks a new line.

1. Submit, confirmation: "Submit the new question for approval? / Unless you're an SME on its topic, its SMEs review it first. Then it goes to the department head, the XO and the senior member. You can't change it while it is in review; if it is rejected, it comes back to you."
2. Submit, refusal: "The new question can't be submitted yet: / • Difficulty: pick how hard the question is. / • Points are missing. / • Question text: write the question. / • Portion marking: pick the question's marking. / • Answer options: The question needs at least two options (it has 0). / • References: cite at least one reference."
3. Closing the editor: "Save your changes to the new question before you go? Yes saves it as a draft. No drops the changes."
4. Download: "Saved E4.docx."
5. Approvals: the four in item 5.
6. Topics, Add: "SME added."
7. Topics, Remove: "Taken off this topic. They keep the SME role for any other topic."
8. Info boxes: "Check each question and swap any that aren't right, then sign off. One sign-off completes the topic for all its SMEs."; "2 questions were on an exam generated before this one; the overlap rule allows 0."; "1 question was on an exam generated before this one; the overlap rule allows 0."
9. Swap, blocked: "That question was on one of the 10 exams generated before this one. With it, 1 of this topic's 2 questions would have been given lately; the overlap rule allows 0. Pick one that wasn't given lately, or swap out one that was."
10. Swaps: "Swapped. Q24 v1 is on the exam in place of Q25 v1."; "Swapped. Q61 v1 is on the exam in place of Q68 v1."
11. Q42 v2 submitted: "Submitted to Owner, Site; Reyes, Dana (CDR)."
12. Q42 v2, last approval: "Approve Q42 v2? It replaces v1 in the bank: v1 is retired and won't be drawn for new exams. Exams that already have v1 keep it." then "Approved. Q42 v2 is in use now; v1 is retired."
13. Info box, replaced: "1 question has a newer version or was retired since the draw. Swap it (Swap lists the newer version) before you sign off."
14. Sign off, replaced: "1 question on this topic was replaced by a newer version or retired since the exam was drawn. Swap it first (Swap lists the newer version), then sign off."
15. Sign off, confirmation: "Sign off Damage Control on the exam for Engineering Training Unit (demo)? Its 3 questions are then settled for this exam, and the topic's other SMEs' reviews close. It can't be undone." (the same wording for the other topics)
16. Sign-off toasts: "Signed off. That was the exam's last topic, so it goes to the DH for approval."; "Signed off. 5 more topics on this exam wait for their SMEs."; as ckim, the same with 2 and with 4 topics.
17. rford: "You're signed in as ENS R. Ford, but your Exam Generator access is turned off, so there's nothing here you can open. / Ask the Exam Generator admin (S. Owner) to add you under Admin: People and routing."
18. ckim's Dashboard: "Nothing waits on you / Reviews, approvals and questions sent back to you show here."

No toast about unsent emails appeared.

## Error log rows

None. Admin: Logs, Errors tab: "0 entries", "The error log is empty / Nothing has been recorded yet." A read-only count of `error_log` in the data file also gave 0.

## Screenshots

`screenshots/polish-check-2026-12-23/r2-i<item>-*.png`. The FAILs are `r2-i3-FAIL-strip-zoom.png`, `r2-i3-FAIL-strip-rows.png`, `r2-i4-FAIL-tooltip-1920.png` and `r2-i7-FAIL-tooltip-1920.png`.

## Linear issues to file

Linear refused the first new issue ("You've exceeded the free issue limit for this workspace."), so none were filed. A search found no existing issue for these. The 32538 issue from the first run needs no filing for this branch: 7fa94b9 fixes it.

All three: **Labels** Location › Cloud, App › Exam Generator, Goal › Modern UI, Bug. **Project** Navy Access Solutions. **Parent** none. **Priority** Low (suggested). **Estimate** 1 point.

1. **`[Cloud] EG: Search highlight leaves a thin yellow strip under 3-line rows in the Question bank`** (item 3)
   - As a question writer, I want a search in the Question bank to highlight only the text I can see, so that rows don't show stray marks.
   - Given the Question bank in a 1260 px wide window, when I search "the", then no highlight shows below the third line of any row.
   - Given the same search, when I look at the third line, then its descenders are still whole.
2. **`[Cloud] EG: Approvals "Written by" tooltip runs off the screen when maximized`** (item 4)
   - As an approver, I want the tooltip on the "Written by" lines to stay on the screen, so that I can read the whole sentence.
   - Given Access maximized at 1920 wide, when I hover over the lines, then the whole tooltip is on the screen.
   - Given a 1260 px wide window, when I hover over them, then the whole tooltip still shows.
3. **`[Cloud] EG: My reviews info box tooltip runs off the screen when maximized`** (item 7; same cause as 2, so one fix may cover both)
   - As an SME, I want the info box's tooltip to stay on the screen, so that I can read all of it.
   - Given Access maximized at 1920 wide, when I hover over the info box, then the whole tooltip is on the screen.
   - Given an info box about a replaced question, when I hover over it, then the whole tooltip is on the screen.

## Summary

Built and seeded: yes (`Created:`, `Seeded:` and `Built:`, at 7fa94b9).
Items 1 to 10: 7 pass (1, 2, 5, 6, 8, 9, 10); 3, 4 and 7 fail on small display faults (a highlight strip; tooltips off the screen at 1920).
