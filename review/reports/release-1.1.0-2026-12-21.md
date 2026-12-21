# Exam Generator 1.1.0 release check, 2026-12-21 (VM 3, VREVIEW-03)

**Summary**
- Every check that doesn't need Outlook passed, after one fix. Check 5 failed at first: a long toast was cut off at 3 lines. PR 27 fixed it, an independent reviewer checked it, and it was merged into main as d7f57f0. Check 5 passed on the retest.
- No Blocker or Major is left. The Minor and Polish findings below are for Linear and go to the next release, as Stephen decided.
- Not run, because VM 3 has no Outlook: check 4, the email parts of checks 6 and 9 to 14, and 125% display scaling.

Commits tested:
- 74a21a7: PR 25, the version bump to 1.1.0 on top of main 54130d2. Checks 1 to 3, 7 to 9 and 12 to 14 were run on it, with the release build (`build.ps1 -Release`).
- 99c560f: PR 27, the toast fix. Its release build was used to retest check 5 and to run checks 10 and 11 and the visual walk.

Data: the demo seed, plus the release-check changes listed in each row. Test data only. Nothing from it ships.

| # | Check | Result | Notes |
|---|---|---|---|
| — | Build, seed, locked release copy | PASS | `-Release` made the .accde. The splash shows Version 1.1.0. In the locked copy, Ctrl+G, F11, Shift-open and the View menu are all blocked. |
| 1 | Upgrade v1 to v4 | PASS | A data file made at 53aec40 upgraded to version 4 with no errors and no skipped checks. |
| 2 | Upgrade while another copy is open | PASS | The app said the data file needs an update it couldn't make, most likely because Exam Generator is open on another computer, and asked to close it on the other computers. The file stayed at version 1, with one expected 3262 lock row in its log. The old front end at 53aec40 doesn't build (it has a duplicate `lblTitle` on pgAdmRules), so a second Access held the file open instead. |
| 3 | Word page markings | PASS | E5 (12 questions, one CUI scenario question) is 3 pages long. The cover and page 2 are marked CUI, and page 3, which has only (U) questions, is marked UNCLASSIFIED. No page is marked lower than its content, and the formatting is kept. See `E5-word-copy.pdf`. |
| 4 | Outlook | NOT RUN | VM 3 has no Outlook. |
| 5 | Toasts with a long note | FAIL, then PASS | With email notices on for one SME and no Outlook, the send-back toast stopped at "…so the email notices weren't" (`144-toast-a.png`). PR 27 lets a toast grow to 8 lines and stay up 1.5 s longer for each line past 3. On the retest the whole note shows, ending "…weren't sent; the error log has the details." (`150-fix-toast-a.png`). |
| 6 | Page timers | NOT RUN | All of it is email. |
| 7 | Release build, every page | PASS | The .accde was clicked through every page as the owner (admin, DH, XO and SM), as achen, and as dreyes, mhale and tbrooks. |
| 8 | Replaced questions | PASS | 8a: signing off EF on E13 after Q54 v2 was approved was refused until the question was swapped (`105-e13-ef-signoff-try.png`). 8b: Seamanship had been signed off before Q70 v2 was approved. When the last topic was signed off, Seamanship went back to its SMEs (new tasks 107 and 108) and E13 stayed in SME review (`113-e13-last-signoff.png`). The email part was not run. |
| 9 | Reviews for new SMEs | PASS | 9a: jpatel was added as a Seamanship SME and got reviews for E10 and E13 on opening My reviews (`121-jpatel-new-review.png`). 9b: one copy signed off E13 Seamanship (achen) while a second copy opened My reviews (srivera), within about 30 ms. All six Seamanship tasks for that topic are Done or Closed, none is left Open, and E13 went on to the DH (`133-race-after.png`, `134-copy2-myreviews.png`). |
| 10 | Speed | PASS | With E6, E7, E12 and E13 waiting on SME reviews (11 open reviews for achen): My reviews took 1.7 s and 1.7 s, and Exams took 1.6 s and 1.6 s, as achen. Exams took 2.0 s and 2.2 s as the owner. These times run from the click until the page stops changing, and include about 0.9 s of click delay. |
| 11 | Sign out | PASS | Signing out and in as achen opened their Dashboard with only their pages. Closing the sign-in screen closed the app. rford, whose access is off, was told why and the app closed (`155-rford.png`). A Windows-only owner with no app password was asked to choose one first (`156-11d-nopw.png`). Signed in as achen by password on that Windows account, Sign out was refused with the reason (`159-11d-refuse.png`). The Personnel file was put back afterwards. |
| 12 | Who may approve | PASS | 12a: the owner (DH, XO and SM) kept Q89 and E5 on Approvals with Approve enabled at each step. 12b: a double-click on Approve at the DH step approved the XO step too (Q108). 12c: achen (SME and DH) changed Q83 and srivera submitted it. It isn't on achen's Dashboard, Approvals lists it with the reason, and Approve did nothing. Email parts not run. |
| 13 | Upgrade backup and skipped checks | PASS | `ExamGen_BE.accdb.v1.bak` was made. With a duplicate 'Medium' level, the upgrade skipped `uxLevelName`, logged it as 3022, and told the admin once at start-up, not again on a palette switch. |
| 14 | Anyone writes in any topic | PASS | All four parts passed. The email parts were not run. |
| — | Visual walk | PASS, with polish findings | Dashboard, Approvals, Exams and Question bank in all 8 palettes (`170-pal-*`). The owner, dreyes, mhale, tbrooks, achen and rford, at 1920 and 1260 wide (`180-…`, `181-owner-1260.png`). 125% scaling was not run, because changing it needs a Windows sign-out on the VM. |
| — | Error log | PASS | It has only the two expected rows: 429 from `modNotify.OpenOutlook` during check 5 (no Outlook). |

## Fix made during the check

- **exam-generator PR 27** (merged into main as d7f57f0): a toast grows to fit its message, up to 8 lines, instead of being cut at 3, and stays up 1.5 s longer for each line past 3. It changes three things:
  - `access/kit/forms/dlgToast.vba`;
  - the KitToast comment;
  - a note in `KIT_VERSION.txt`, so the change is carried over the next time the kit is updated.
- An independent reviewer agent, not the author, found no defects.

## Linear issues to file (next release)

Already known and deferred by Stephen:
1. **Minor.** The Word copy prints a true/false question with no True/False cue (E5 questions 6, 8 and 10).
2. **Minor.** The My reviews Note cell "Swapped, given lately" is clipped at both ends ("apped, given lat").
3. **Polish.** The avatar initials come out as "C(" from "Chen, Alex (LT)" (also "R(" and "H(").
4. **Polish.** The submit refusal starts with a lowercase letter ("the new question…").

New in this check:
5. **Minor.** A double-click on Approve at the DH step approves the XO step too, for someone who has both roles (12b).
6. **Minor.** Clicking an SME suggestion with the mouse on Admin: Topics doesn't pick it ("Type part of a name… pick the person"). The Down and Enter keys work.
7. **Minor.** A toast that reports emails that weren't sent shows as info, not warning, with the normal hold time.
8. **Polish.** On Approvals, the detail line "Written by… Submitted by…" is cut off at the right edge.
9. **Polish.** The Add option button is enabled for a true/false question.
10. **Polish.** In My reviews, the Exam-for column is cut with no ellipsis, and so is the Approvals Question column at 1260 wide (its third line is cut off).
11. **Polish.** After a sign-off, the selection jumps to the first row.
12. **Polish.** The success toast covers the Download a copy button for a few seconds.
13. **Polish.** The Swap dialog's subtitle is clipped on the right.
14. **Polish.** The My reviews info box cuts off the end of long text.
15. **Polish.** A sign-off is refused for a replaced question only after the "can't be undone" confirm.
16. **Polish.** On an empty data file, the Dashboard's Open button is enabled when nothing is listed.
17. **Polish.** Behind the "access is turned off" message, the sidebar still shows the full admin page list.
