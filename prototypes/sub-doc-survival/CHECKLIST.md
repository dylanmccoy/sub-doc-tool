# SharePoint test checklist

This finds out whether our sub doc format survives normal use. It takes two people about 30 minutes. Everything in
the file is made up, so you can't break anything that matters.

**You need:** the file `test-sub-doc.docx`, the SharePoint folder the journal really uses, one Windows computer, one
Mac, and one of them with a 13-inch screen.

## Set up

1. Put four copies of the file in the SharePoint folder. Name them `test-windows`, `test-mac`, `test-browser` and
   `test-together`.
2. Keep a list of anything that looked odd, and of any step Word wouldn't let you do. "It wouldn't let me" is a
   useful result.

## Part 1: one person, three times

Do all of these steps in each file: `test-windows` in the Word app on Windows, `test-mac` in the Word app on a Mac,
and `test-browser` in Word in a web browser.

1. **Open it.** Did Word show any message about a problem, or offer to repair it? If so, write down what it said.
2. **Look at the comments.** FN 1 should have a comment with two replies. FN 4 should have one open comment and one
   resolved comment.
3. **FN 2, right side:** take a screenshot of anything harmless and paste it there.
4. **FN 2, left side:** type your name in the CC row. Click the date and **pick** today from the calendar.
5. **FN 2, left side:** type a name in the QC row. **Type** a date instead of picking one, such as Oct 12.
6. **FN 2, Notes:** type a sentence.
7. **FN 4:** replace the name Person C with a different name.
8. **FN 1:** reply to the comment. Then resolve that comment.
9. **FN 5, source 1:** split it in two. Right-click in the row, choose Insert, then Insert Below (or Insert Row
   Below). Type "second half" on the left of the new row and paste a screenshot on the right.
10. **FN 3:** cut the screenshot from source 1. In source 2, click just to the right of its screenshot, press Enter,
    and paste. Both screenshots should now be there. (If you click on a picture and paste, Word replaces it.)
11. **FN 7, Notes:** cut the note, and paste it into the Notes of FN 6.
12. **Save and close.** Wait until Word says it is saved.

## Part 2: two people at the same time

Both open `test-together` from SharePoint, one in the Word app and one in a browser. Check that you can see each
other in the file.

1. At the same time, person 1 types a note in FN 1 while person 2 types a note in FN 6.
2. At the same time, person 1 types a name in FN 2's CC row while person 2 types one in FN 2's QC row.
3. Person 1 adds a comment to FN 6. Person 2 replies to it.
4. Person 1 pastes a screenshot into FN 5 source 3 while person 2 adds a row below FN 5 source 1.
5. Both wait until Word says it is saved, then close it.

## Part 3: how it looks

Open any copy on the 13-inch screen, then on a larger one. In FN 3, can you read the text on the left and the
screenshot on the right without scrolling sideways? Write down yes or no for each screen.

## Send back

Download the four files from SharePoint (right-click the file, then Download). Don't copy the text into a new file.
Send them to the lead with your list and these answers:

- Which steps wouldn't work, and in which file?
- Did any message appear when opening a file?
- Part 3: yes or no for each screen?

## For whoever runs the checker

Run `python check.py <file>` on each of the four. Compare the lines marked ADDED, CHANGED, MOVED and NEW ROW with the
steps above. A line marked MISSING, DAMAGED or DOUBLED is a loss, except that moving the FN 7 note in step 11 shows
the note as MISSING from FN 7 and ADDED in FN 6. Put the results in a comment on #5 Run the survival test in the real
SharePoint setup, without anyone's real name.
