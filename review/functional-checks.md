# Functional checks (VM 3)

Run these on a Windows VM with Access and Word. On the review VMs, leave out the email steps (Stephen, Dec 21: "No outlook tests on the vm"): checks 4, 5 and 6 (the long warning toasts are the ones about unsent emails), and the email parts of checks 8, 12 and 14. Report those as left out; they need a PC with Outlook (desktop, with a mail profile). Build first, as in REVIEW-TASK.md step 2. Report PASS or FAIL for each item, with what you saw, and screenshots where it helps. Make no code changes.

1. **Upgrade.** Build a data file at commit `53aec40` (`git worktree add ..\eg-v1 53aec40`, then that folder's `access\backend\new-backend.ps1`; data version 1), then open it with this build. It should upgrade to version 5 without errors. (The VM test `release` does the same with a data file that release 1.1.0 made: `access\tools\Test-Upgrade.ps1`.)
2. **Upgrade while another copy is open.** Open the data file in a second copy of the app as an admin, then start the upgrade from the first copy. The upgrade should wait and say why, not fail with a raw error.
3. **Word page markings.** Approve an exam long enough to fill three pages, with questions of different classification levels. Download it. Each page should carry its own highest marking, and the cover and body should keep their formatting. Known gap: a multi-page exam may carry the overall marking on every page instead (see the README); that is accepted for now, but a page marked lower than its content is a failure.
4. **Outlook.**
   - When Outlook asks to allow the send, try it once allowing the send and once refusing it. Each time the app should say what happened.
   - With Outlook closed, take a step that sends notices. The emails should leave the Outbox.
   - Give one person in a batch a bad email address. Only that email should fail, and the rest should still go.
5. **Toasts.** Any warning toast with a long note should not be cut off.
6. **Page timers.**
   - Open My reviews and Exams while a dialog is open. Their opening emails should go after the dialog closes.
   - Leave either page straight away. The emails should still go.
7. **Release build.** Make the locked .accde and click through every page.
8. **Replaced questions.**
   - Generate an exam, then approve a newer version of one of its questions. Sign off on that topic should refuse until an SME swaps the question.
   - If that topic was already signed off, it should go back to its SMEs (with an email) when the exam's last topic is signed off. The exam must not reach the DH.
9. **Reviews for new SMEs.**
   - Add an SME to a topic of an exam in SME review, then open My reviews as that SME. They should have a review.
   - Repeat with two copies at the same moment: one signs off the topic while the other opens My reviews. No open review should be left on a topic that is already signed off.
10. **Speed.** With three or more exams in SME review, time how long My reviews and Exams take to open.
11. **Sign out** (My settings).
   - Sign out and sign in as another person. The app should reopen on their Dashboard with only their pages.
   - Sign out and close the sign-in screen. The app should close.
   - Sign out and sign in as someone with no Exam Generator role. The app should say why and close.
   - As a Windows-only user with no app password, Sign out should ask you to choose one first. Signed in by password on someone else's Windows account whose owner has no app password, Sign out should refuse.
12. **Who may approve.**
   - Give one person DH, XO and SM. The DH step should reach them on the Dashboard and by email. After each approval the item should stay on their Approvals tab and Dashboard at the next step, with Approve enabled, until the SM's approval. No email comes for the XO or SM step, since they are the one acting.
   - Double-click Approve at the DH step. Say whether it also approved the XO step.
   - Give SME A the DH role too, and add a second DH. SME A edits and saves a question; SME B submits it. SME A should get no "waits for your approval" email and should not see it on the Dashboard; the second DH should get the email. The Approvals Questions tab may list it for SME A with the reason, and Approve there should be refused.
13. **Upgrade backup and skipped checks.**
   - After check 1, `ExamGen_BE.accdb.v1.bak` should sit next to the data file.
   - Put two rows in the data file that break a check the upgrade adds (for example a duplicate) before upgrading. The upgrade should finish, and an admin should be told once at start-up which check was left out, not again on a palette switch.
14. **Anyone writes in any topic; its SMEs review.**
   - As the admin, add a topic on Admin: Topics and give it no SMEs. Sign in as someone with no SME role (for example the XO) and start a new question. The new topic should be in the Topic list with every other topic in use, and no turned-off topic. Submit a question in it: it should go straight to the DH.
   - As the DH (not an SME on Damage Control), write and submit a Damage Control question. The toast should say it went to the topic's SMEs and name them. Each of them should see it on Approvals and the Dashboard, with an email if emails are on; an SME on other topics only, and the DH, should not. Approving it as one of its SMEs should send it on to the DH.
   - As an SME on a topic, submit a question in that topic: it should skip the SME step and go to the DH.
   - Give a topic one SME, have someone else submit a question in it so it waits on that SME, then take the SME off the topic on Admin: Topics. The question should move on to the DH (History shows "Moved on"), not sit where no one can act on it.
