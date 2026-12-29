# PROTOTYPE: does a sub doc survive real use in Word?

Throwaway code for #4 Make a test sub doc to prove tracking and comments survive. Question: **do the hidden
record, the hidden row markers, the sourcing and the comments survive editing and saving in Word?**

Everything in it is invented. The test sub doc is `tests/fixtures/test-sub-doc.docx`. It is
`../sub-doc-format-v3` run unchanged, with the hidden parts and comments added.

- `python check.py edited.docx` compares an edited copy with the original and names anything missing. It also lists
  every name and date. It needs only Python, and never changes a file.
- [CHECKLIST.md](CHECKLIST.md) is for the people doing #5 Run the survival test in the real SharePoint setup.
- `python make.py` builds the test sub doc again (needs Windows and `python-docx xlsxwriter pillow`). Don't do that
  during that test: the checker compares against the copy in `tests/fixtures`.
- `pwsh -File word_edits.ps1 <folder>` edits copies in real desktop Word. `python damage.py` breaks copies on
  purpose, to show that the checker notices.

## What is hidden in the file

| What | Where | Why |
| --- | --- | --- |
| Record | Custom XML part, namespace `urn:sub-doc-tool:record` | The main copy |
| Backup record | Document variable `SubDocToolRecord` | In case SharePoint drops the main copy |
| Row marker 1 | Invisible content control around "Source 1 of 2", tag `sd:f3.s1` | Is copied along with a row |
| Row marker 2 | Hidden bookmark `_sd_f3_s1` on the same line | Stays with the original when a row is copied |

## What desktop Word did (Windows, version 16.0.20625)

Done by a script driving Word, on ten copies of the file, each saved in Word and then checked. A person also opened
the file, pasted a screenshot, set a date, cut and pasted a screenshot between rows, replied to a comment and saved.

- **Saving, typing names, dates and notes, adding a screenshot, replying, resolving, reopening and commenting:**
  the record, both markers, every screenshot and every comment came through. Comments kept their IDs and exact times.
- **Splitting a row or adding one below:** the original row keeps its markers, and the new row has none.
- **Copying a row:** the copy has the content control but not the bookmark, so the two together tell the original
  from the copy. One marker alone can't.
- **Locking the markers doesn't work.** With either kind of lock, Word refuses to add, split or delete rows, or
  refuses some of them. People have to be able to do that, so the markers are unlocked.
- **Wiping the left cell, or deleting its "Source 1 of 1" line, removes both markers.** The screenshot stays, in a row
  the tool can no longer identify from its markers.
- **Word makes up a year.** The v3 date shows no year. When someone types "Oct 9", Word stores a full date with
  a year nobody chose, and nothing on the page shows which year it is. The date should show its year.
- **Pasting onto a screenshot replaces it.** Clicking a picture selects it, so the next paste overwrites it, and Word
  gives no warning. This happened in the hand test, and the checker named the lost screenshot.
- **Match comments by their durable ID.** When a commented screenshot was cut and pasted, its comment and replies went
  with it. The comment kept its durable ID but got a new paragraph ID.
- **A name or date typed in place of its prompt replaces the prompt**, because each is a real blank control.

Not covered here: Word on a Mac, Word in a browser, SharePoint, and two people at once. #5 Run the survival test in
the real SharePoint setup covers those.
