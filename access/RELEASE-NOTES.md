# Exam Generator v1.2.0

What changed since 1.1.0, and what to do before installing it.

## Before you install

1. **Close Exam Generator on every computer that uses the data file, and check that everyone is out.** The first 1.2.0 copy to open it updates it from data version 4 to 5. If someone is using the references at that moment, 1.2.0 says to close the other copies, closes itself and makes no change to the data. Don't rely on that: it doesn't notice a copy left open on another page.
2. **Keep the shared data file, and replace everyone's front end on the same day.** Once the data file is updated, a 1.1.0 copy that starts says it is out of date and closes.
3. **Know the way back.** The update first leaves a backup beside the data file, `ExamGen_BE.accdb.v4.bak`. If it was refused and you try again, each later try leaves its own, with the date and time in its name; use the newest. To go back, close every copy, put the backup in the data file's place under the data file's name, and give everyone the 1.1.0 front end again, because a 1.2.0 copy would update it once more. Everything saved since the backup was made is lost.
4. **Have a Personnel admin who is also the Exam Generator admin open 1.2.0 first.** References now come from the shared Reference library, `References_be.accdb` beside the Personnel file. If there is none yet, nobody can add a reference until a Personnel admin makes it: click **Reference library** in the sidebar and say yes. It opens empty. Close it, and the references move in; open it again to see them. If there is one already, they move in at sign-in.

## Check after installing

1. **References that read differently.** Every question keeps its citations. But a reference whose number the library already has now shows the library's title and edition, on approved questions too. The **Linked** rows in Admin: Logs say how each one read before.
2. **References left out.** When two old references share a number but not a title, one goes in under that number and the other is marked **Not in library**. If the library already has that number under another title, both stay out. Check that the right one went in. The Exam Generator admin puts in what stayed out from the References tab (**More**, **Put it in the library**).
3. **Classification of the added references.** Exam Generator never kept one, so each reference it adds is marked UNCLASSIFIED with a note to check it.
4. **References that had been turned off.** They move in as cancelled at the next sign-in of a Library editor or Personnel admin. One that the library already has in use can be cited again.

## New

- **One shared Reference library.** Questions cite publications from the same library as the other apps that use the same Personnel file. **Reference library** in the sidebar opens it. Library editors and Personnel admins change or retire a publication there. References can no longer be edited, turned off or deleted in the question bank. Anyone signed in can still add one.
- **A question import uses the library too.** It matches references by number and adds new ones to the library.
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

- Approve acts on one press without asking first, except for an exam's final approval and for a new version that replaces a question in use. Its tooltip can cover the message after it.
- On a multi-page exam, Word may show the exam's highest marking on every page instead of each page's own. When the document is made, no page is marked lower than its content. Word can lay it out again on another computer, so check the page markings before you print it.

## Changes since v1.1.0 (merged pull requests)

- #37: Release v1.2.0: raise APP_VERSION, these notes, a fresh backup on each try of an update, and help topics from 1.0.0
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
