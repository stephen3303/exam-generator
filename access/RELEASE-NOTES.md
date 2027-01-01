# Exam Generator v1.2.0

What changed since 1.1.0, and what to do before installing it. The release step copies this file into the release folder and adds the build line and the file sizes.

## Before you install

1. **Close Exam Generator on every computer that uses the data file.** The first 1.2.0 copy to open it updates it from data version 4 to 5 and leaves a backup beside it, `ExamGen_BE.accdb.v4.bak`. If someone still has it open, 1.2.0 says so, closes and changes nothing.
2. **Keep the shared data file, and replace everyone's front end on the same day.** Once the data file is updated, a 1.1.0 copy says it is out of date and won't open. There is no way back but the backup.
3. **Have a Personnel admin who is also the Exam Generator admin open 1.2.0 first.** References now come from the shared Reference library, `References_be.accdb` beside the Personnel file. If there is none yet, that person clicks **Reference library** in the sidebar and makes it; the references then move in by themselves. If there is one, they move in at sign-in. A Personnel admin's sign-in also moves the references that had been turned off, as retired ones.
4. **Afterwards, check two things in the library.** Exam Generator never kept a reference's classification, so each one it adds is marked UNCLASSIFIED with a note to check it. And two old references with one number and different titles stay out, marked **Not in library**, until the admin puts them in from the References tab (**More**, **Put it in the library**).

No question, citation or exam is changed by the update.

## New

- **One shared Reference library.** Questions cite publications from the same library as the other apps that use the same Personnel file. **Reference library** in the sidebar opens it. Library editors and Personnel admins change or retire a publication there; SMEs and the Exam Generator admin no longer edit references in the question bank. Anyone signed in can still add one.
- **Fingerprints for linked documents.** Opening the library makes the missing ones, and its export includes them.
- **Data files page**, from My settings. It shows which database files this copy uses and whether each one opens. Only a Personnel admin can switch one.
- **Topic is a drop-down** of every topic in use. Typing finds a topic by the start of its name.
- **The Dashboard tells the admin what is left to set up** on a new data file, in order.
- **My settings shows your sign-in name**, which you need to sign back in after Sign out.

## Fixed

- Adding or changing a part of a question no longer stops with an error.
- A double-click on Approve approves one step, not two, for someone with several roles.
- An edit that only changes capital letters is saved.
- True/false questions print a "Circle one: True False" line in the Word copy.
- A mouse click on a name suggestion picks it.
- A sign-off on a topic with a replaced question is refused before the "can't be undone" question.
- A message about emails that weren't sent shows as a warning and stays longer, and messages no longer cover the buttons at the bottom of a page.
- The Dashboard no longer says every topic has enough questions when no template has topics.
- The help text of every topic nobody edited is brought up to date with the program.
- Smaller ones: initials for names like "Chen, Alex (LT)", text that was cut off on Approvals, My reviews, Swap, Statistics and Admin: Logs, and the page list behind the "access is turned off" message.

## Known, not fixed

- Approve acts on one press and doesn't ask first, and its tooltip can cover the message after it.
- On a multi-page exam, Word may show the exam's highest marking on every page instead of each page's own. It never shows a lower one.

## Changes since v1.1.0 (merged pull requests)

- #37: Release v1.2.0: raise APP_VERSION, and these notes
- #36: Four small fixes, and a test that updates a data file release 1.1.0 made
- #35: Only a Personnel admin can switch the data file
- #34: A test goes from an empty data file to an approved exam through the pages
- #33: The Reference library makes missing fingerprints and exports them
- #32: A Data files page shows the linked database files and lets people change them
- #31: References come from the shared Reference library, with a menu option to open it
- #30: The Topic field on a question is a drop-down of the topics in use
- #29: Agent rules match the corrected shared rules
- #28: Test map: the review machines test pull requests
- #26: Fixes for the 1.1.0 release check's 17 findings
