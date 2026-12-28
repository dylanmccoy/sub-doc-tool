Role: **attacker**, before the formal reviews. Work read-only.

Assume the branch has a bug its own tests miss, and find it. Read the ticket and the
diff. Skip style, and skip cases a test already covers. Try what applies:

- A confident match or label that is wrong, where Unsure or Changed was right
- Sourcing, a screenshot, a note or a comment that is dropped, duplicated or moved to
  another entry without a warning
- An entry someone edited, split, emptied, copied or deleted in Word
- Repeated footnotes such as "Id.", and footnotes that moved, split, merged or returned
- Word files saved by desktop Word, Word for the web or a Mac, with tracked changes,
  text split across runs, fields, or unusual characters
- An output that Word would repair or refuse to open
- A third round, where the output of one round is the input of the next
- A failure or a second click halfway, and a message that then misleads

Return at most eight scenarios, worst first. For each give the starting files, the
steps, the wrong result, the `file:line` that causes it, and the test that should fail
now. Return none if you find none.
