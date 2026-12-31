# sub-doc-tool

A tool for law review source substantiation. The lead opens one HTML file in a browser, selects a Word draft of
the article, and downloads a Word sub doc with one entry for each numbered footnote. Nothing is installed or
uploaded, and the draft is never changed.

The sub doc opens with an index. "Needs attention this round" lists the footnotes with unfinished sign-offs by person and
job, and "All footnotes" lists every footnote with its ATL, its people and what changed. It shows the round as it was when
it was created. Footnote numbers, and cross-references such as "supra note 1", are links to that footnote's entry, and
every entry links back.

Each entry starts on its own page, 14 x 10 inches, and has one row for each source the footnote cites. On the left are
the ATL, the BTL (first row only), the full sentence when the ATL is only part of it, the part of the BTL that cites the source, its CC and QC sign-offs,
any custom fields, and notes. The screenshot goes on the right. When the tool isn't sure where one source ends, it keeps
those sources together in one row.

A sign-off shows the round, the job, who does it and the date done. A blank date means it isn't done. People can type over
a name, and pick or type a date.

The lead can turn the full sentence off, enter who does CC and QC, and add custom fields. The text keeps its italics, bold,
underlining, small caps, all caps, strikethrough, superscript and subscript.

Each sub doc also stores what a later round needs, where people don't see it: the text the tool read from the draft, an
ID for every footnote and source that stays the same in every round, who was assigned, the settings, the round, the tool's
version, a fingerprint of each screenshot the tool put in, and what each comment that it wrote or carried over said, with
its author and time. Sub docs made before version 0.8.0 don't have this, so a later round can't match anything in them.

Tracked changes are read as if they were all accepted, including the footnote numbers.

Every article comment is copied into the sub doc as a Word comment on the same words, with its author, date, replies and
resolved status. It is in the entry of each footnote whose BTL or sentence has some of those words, or whose mark is among them:

- If the ATL or BTL has them all, the comment is there. If they are in another part of the sentence, it is in the full sentence
  field. If the entry doesn't show the full sentence, it is on the part that is in the ATL, or on the whole ATL.
- If an entry doesn't show all the commented words, a second comment, from "sub-doc-tool", says what the comment was on.
- One on a footnote's mark goes on the whole ATL, and one on something else that the sub doc doesn't show, such as hidden text,
  goes on the whole ATL, full sentence or BTL it is in, with a comment from "sub-doc-tool" that says so.
- If a tracked change deleted all the commented words, the comment goes on the next word of their sentence, or on the whole
  ATL if the footnote's mark is all that is left. If they were moved, it follows them. A comment from "sub-doc-tool" then shows what the article had.

The others, such as those on a sentence without a footnote, on a deleted footnote or in a text box, are under "Other article
comments" near the end. Each has a line there that says what it was on in the article, as far as the tool can tell. The page says how many there are. Every round makes that section again from its draft.

## Later rounds

For the next round, the lead selects the current sub doc and a new draft, and gets a new sub doc. Everyone should stop editing
the current one first. The new index and headings give each footnote a label, its old number if it changed, and a short reason:

- **Unchanged** and **Renumbered**: the same text, on the same words of the same sentence.
- **Changed**: the same footnote, but its BTL, sentence or ATL changed, a cross-reference or "Id." in it may point to something else
  now, or it has something the tool can't compare, such as an equation or a picture. The reason says which.
- **Minor**: only formatting changed. The footnote may also have a new number.
- **Unsure**: this might be the old footnote rewritten or a new one. Compare the previous ATL and BTL with the current
  ones. Keep the sourcing that still applies and delete the rest. The earlier file still has it. A damaged sub doc
  can also give this label, as described below.
- **New**: no match in the previous round. Its sign-offs are blank unless it returned from an earlier round.
- **Deleted**: no match in the new draft. Its entry goes in a section at the end, and stays there until it returns.

When a footnote returns with the same ATL, full sentence and BTL, the index says it returned and asks for CC and QC again.
The entry keeps its sourcing, comments and sign-off history. As with changes, undated work stays open. If there are
competing edits, identical candidates, missing words the tool cannot compare, or references such as “Id.” that might mean something
else now, look under “Deleted footnotes” for earlier work.
If a return could also be an edit, the entry is Unsure. Check the earlier deletion separately.
Only a candidate from the last round that isn't already paired elsewhere can be reviewed on the page.

When the ATL or BTL changes, the first source row shows its previous text just below the current text. Green shading marks
the new wording or formatting and pink shading marks the old. A changed paragraph break marks the start of the next line.
For a very long rewrite the shading can cover the whole section between the first and last edit. The comparison lasts one
round. If someone highlights words in a previous field, a note keeps those words and the highlight when the field expires.
Earlier sourcing stays in its own rows. A change elsewhere in the full sentence can give the entry a new label even when
neither field changed and the lead turned off full sentences.

The comparison uses the text stored in the previous sub doc, so typing over the visible text doesn't matter. An edited footnote
is matched by its BTL, its sentence and ATL, and the footnotes around it. Nearly always, two of these must agree. A long sentence
that is there only once is enough by itself, even if it moved and has a new BTL. "Id." and other BTLs that name no source don't
count as a sign, but one that moved with exactly the same sentence is matched. When that isn't enough to be certain, or another
footnote fits about as well, the best guess is marked Unsure. Each source needs CC and QC again. A Changed footnote asks
again for each job that someone has already dated. Work counts as done when it has a name and nothing but a date, so "by Oct 15"
still needs attention.

Before creating the next round, the lead can open **Review Unsure entries** and compare the texts. **Same footnote**
uses the usual comparison. **New footnote** starts a fresh entry and keeps the earlier work under Deleted footnotes.
Leave any others to the people working in Word. **Skip all and create** clears the choices and leaves every pair Unsure.
If you make no choices, just use **Create sub doc**. Nobody has to record a decision in Word. The next round takes
the sourcing people left in the document.

Everything people added follows its source, as Word stored it: screenshots with their size and quality, notes, custom fields,
formatting, lists, tables, links, text boxes, and sign-offs with their names and dates. A deleted footnote's entry keeps its
sourcing. Tracked changes in the sub doc are accepted.

- A row that someone added, copied or split off stays below the row it follows.
- A row that people split stays split if its rows have the whole part of the BTL between them. Otherwise each row shows the
  whole part, with the shorter line below it, because that line can also be someone's correction.
- When the BTL changed, each source that it still cites keeps its row, also when it moved, or when only its page, its signal or its
  form changed, such as a full citation that is now "supra note 1". If its words changed, a line asks someone to check that the
  proof still fits.
- What people did for a source that is no longer cited stays in the entry below the others, with its old part of the BTL, and says so.
  If anything in the new BTL may still name it, as in "(quoting Moss, Wax 7)" or "(applying 42 U.S.C. § 1983)", or shares a name, a
  number or initials with it, someone has to place it.
- When the tool isn't certain which source some sourcing is for, it also stays there, marked for someone to place, and the lead is
  told. Two sources by one author, or an "Id." that may mean another source now, are never matched by how alike they look. A number
  counts as a page only where nothing else can be, such as after a first page or "at". In "Jane Doe, Lamps 88 (1850)" it can also be the
  number of a document, so when it changes, someone has to place the sourcing. What someone placed by hand stays where they put it.
- A sign-off that nobody has started moves to the new rows if the same people have that job for the whole footnote.
- The tool keeps some lists of citations in one row. If people split such a row between two citations, each half is a source
  of its own from the next change of the BTL on.
- Words between the entries stay in their entry, and words in the index go to the entry on that line. What fits nowhere goes
  under "Unplaced" at the end, and the lead is told.
- Something added to the draft's own text, such as "(check the year)", moves below that text with a word on where it was. If
  someone changed the text itself, their whole line is there.
- Words in the header or footer of a page aren't carried over, and neither is a picture in a sub doc comment. The lead is told
  about both.

The comments are kept up to date too:

- Article comments always come from the new draft, so ones that are gone from it are gone here, and none is there twice. The index
  lists each new or edited comment and reply under "New article comments", also for Unchanged footnotes. A comment never changes a
  label. It is recognized by its lasting ID or, if it has none or Word gave a pasted copy a new one, by its author, UTC time and
  words. If several are alike, what they are on tells them apart. When that doesn't settle it, the index says that a comment "may
  be new" or "may be edited".
- A comment that someone started in the sub doc stays with what it is on, with its author, time and replies. If that isn't in the
  entry any more, it goes on the entry's first ATL, with a reply from "sub-doc-tool" that says what it was on. A comment outside
  the entries goes to the entry on its line of the index, or under "Unplaced".
- A reply that someone wrote in the sub doc to an article comment stays below that comment in the same entry. If the comment was
  edited, or the tool doesn't find it on that footnote in the new draft, a comment from "sub-doc-tool" says what it was.
- An article comment that someone edited in the sub doc says what the article says again, with the edited words in a reply.
- Only the article decides whether an article comment is resolved.

### A damaged sub doc

If something in the current sub doc is damaged or needs a look, the page lists it before it makes the new one, and the lead can go on
or cancel. The same list is on the page afterwards. Damage never makes the tool leave out what people added:

- When a heading is missing, its rows are still in their entry, because each row knows its source. Something between two entries that
  could belong to either goes under "Unplaced", with a word on where it was.
- When a source's row was deleted, emptied, merged or copied over, the source gets a new row, with the sign-offs from the start
  of the round. What is left of the old row stays in the entry.
- When a line of the sign-offs is gone from a source's own row, it comes back there as it was at the start of the round, and the lead is
  told whose it was. If someone moved it to another row or table, it is there too. Only a finished line of an old part of the BTL that is in
  another row of its entry now doesn't come back, because that is how people place it. The sign-offs in a row that someone added and that was deleted later don't come back, but the lead is told about them.
- In a copied row, only one of the two hidden markers is there. The row with both is the original.
- The lead is told about screenshots the tool put in that are missing or were replaced, but not about ones that someone added and lost in
  the same round, because nothing shows that they were there.
- A row that someone pasted inside another row becomes a row of its own, and one that was cut goes back to its entry.
- Only a row's own table of sign-offs counts. One that came with something pasted there, or that was pasted over the row's own, stays
  in the row, and a line above it says that it doesn't count. That is also so for finished lines without the names of the columns. A
  table is the row's own if it still has something that was asked for or finished there, unless all of it can be from one other source.
  What was finished for an old part of the same BTL, or in a row below one, can be in it too. When someone deletes a table that doesn't
  count and leaves the line above it, the line goes too, if the tool can still tell which table is the row's own.
- When someone copies finished lines from another source into a row's own table, they count, and the lead is told whose they are. That
  is also so when they are above the row's own.
- When a table was pasted over one with the same rounds and jobs, and nothing in that one was finished at the start of the round, the
  tool can't tell them apart, and the pasted sign-offs count. The lead is told that they are in another row too, but not if both
  tables were finished in that round, because nothing shows that the other names were there.
- A row for an old part of a BTL that someone deleted doesn't come back, because that is how people clear it after placing what still
  fits. If its screenshot, notes or finished sign-offs aren't anywhere else in the sub doc, the lead is told which. The row comes back
  when every other row of its entry is gone too, or when it was only emptied.
- Changes to the draft's text, and dates that have no name, can't be read or update themselves, are listed too.
- When the information the tool stores is missing or damaged, every footnote is labeled **Unsure**, and everything from the old sub doc
  is under "Unplaced". Article comments that it recognizes in the new draft are in their entries, with the answers to them. The tool can't
  tell which of the others were the article's, so the lead has to look at those.
- A sub doc from a newer version of the tool gives a warning. If this version can't read it at all, no sub doc is made.

The formatting of a name or date in a sign-off isn't kept, but a date that someone struck out doesn't count as done.

Status: early version. Round 1 works. **Later rounds aren't ready for real use.** Keep earlier files and check the
deleted entries for edits the tool missed. When it isn't certain which source
some sourcing belongs to, someone has to move it to the right one.

## Use it

Build the tool, then open `dist/sub-doc-tool.html` in a current version of Chrome, Edge, Firefox or Safari. The
page shows the tool's version. See the one-page [lead guide](docs/lead-guide.md) for Round 1, later rounds, and
what each label means.

## Build

Needs [Node.js](https://nodejs.org) 20 or later.

```
npm install
npm run build
```

This writes the whole tool to one file, `dist/sub-doc-tool.html`.

## Test

Download the test browsers once:

```
npx playwright install chromium firefox webkit
```

Then one command checks the types, builds the tool and runs every test:

```
npm test
```

## Test drafts with known answers

`tests/fixtures/known-answer/` holds an invented article in two drafts, `round-1.docx` and `round-2.docx`, with every kind
of change made on purpose. `answer-key.json` gives the expected match, label and new sign-offs for each footnote and
source, and says where Unsure is acceptable too. `tests/known-answer/answer-key.ts` explains each field.

To change them, edit `tests/known-answer/invented.ts`, then run:

```
npm run test-drafts
```

If a real article with 210 footnotes is in `private/test-articles/`, this also makes a full-length pair from it in
`private/known-answer/`. Both folders are ignored by Git. Without the article, that pair and its tests are skipped.

## A sub doc edited in Word

`tests/fixtures/worked-in.docx` is an invented sub doc that desktop Word edited and saved. To make it again after changing
what the tool writes, run this on Windows with Word installed:

```
pwsh -File tests/worked-in/edit-in-word.ps1
```

## Sub docs that people worked in

`tests/carry-over.spec.ts` checks that every image and note is still there two rounds later. It also does that for each sub doc
in `private/worked-in/`, which Git ignores. Without any, those tests are skipped.

`tests/fixtures/round-2-from-0.9.0.docx` is an invented sub doc from the version that left sourcing out, and
`round-2-from-0.10.0.docx` is one from the version that didn't recognize edited footnotes.

## Where things are

- `src/create-sub-doc.ts`: the one operation that makes a sub doc, for round 1 or a later one, and a check of the lead's settings that does its first
  half. Neither depends on the page.
- `src/draft-reader.ts` and `src/sub-doc-writer.ts`: read the draft and write the sub doc.
- `src/index-page.ts`: writes the index. `src/bookmarks.ts` makes every bookmark and the links, and `src/cross-references.ts` finds where a text
  names another footnote. `tests/clickable-index.spec.ts` lists the shapes it must read.
- `src/entry.ts` and `src/markup.ts`: what an entry holds, and the Word markup that the index and the entries share.
- `src/record.ts` and `src/markers.ts`: what a sub doc stores for later rounds, and the hidden markers that tie each
  row to its source, and each heading to its footnote. Later versions of the tool must still be able to read both.
- `src/sub-doc-reader.ts`: reads a sub doc back, with what people added. Later rounds start from it.
- `src/carry-over.ts`: finds which entry and row everything people added belongs to. `src/sourcing.ts` tells it from what the
  tool wrote in a row, `src/edited-lines.ts` works out what people changed in the tool's lines, and `src/marks.ts` finds
  highlights on the draft's words. `src/words.ts` finds the words in a text.
- `src/damage.ts`: tells the lead what is wrong with the current sub doc. `tests/damaged-sub-docs.spec.ts` lists the kinds of damage.
- `src/sign-off-lines.ts`: looks for every sign-off that the tool wrote in the whole sub doc, and says which are gone, moved or changed.
- `src/carried-file.ts`: copies that to the new sub doc with the files, styles and lists it needs.
- `src/accept-changes.ts` and `src/edit-paragraph.ts`: accept tracked changes, and take words out of a paragraph or
  put an explanation in front of it.
- `src/screenshots.ts`: a screenshot and its fingerprint.
- `src/entry-fields.ts`: the words the tool writes in a row, so that the reader can tell them from what people add.
- `src/next-round.ts`: makes the entries of a later round. `src/comparer.ts` labels the footnotes of two rounds, and knows
  nothing about Word. `src/matcher.ts` finds the matches and the Unsure pairs by how alike
  `src/likeness.ts` says they are. `src/meaning.ts` tells whether "Id." or a note number still means the
  same source. `tests/comparer.spec.ts` lists the cases it must get right.
- `src/source-matcher.ts`: finds the sources that a matched footnote still cites, and the ones that are gone. Only the same words or
  the same work make a match. `tests/source-matching.spec.ts` lists its cases, and `tests/kept-sourcing.spec.ts` checks where the
  proof goes over several rounds.
- `src/sign-offs.ts`: a source's sign-offs, when one is done, and when it has to be asked for again.
- `src/placeholders.ts`: the words that stand for what the tool doesn't read, such as an equation.
- `src/labels.ts`: the labels that say what changed since the previous round, and their colors.
- `src/paragraphs.ts` and `src/styles.ts`: read a paragraph with its tracked changes accepted, and work out the
  formatting Word shows. `tests/fixtures/tracked-shapes.ts` and `styled-shapes.ts` list what Word does in each case.
- `src/sources.ts`: divides a footnote into the sources it cites. `tests/sources.spec.ts` lists the citation shapes it must read.
- `src/assignments.ts` and `src/custom-fields.ts`: read what the lead typed, and list gaps and overlaps.
- `src/page/`: the page itself.
- `tests/fixtures/`: test drafts. Everything in them is invented, and real articles must never be added.

The version comes from `package.json`. Raise it whenever the tool changes for the people who use it.
