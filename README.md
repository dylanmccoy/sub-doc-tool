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

Tracked changes are read as if they were all accepted, including the footnote numbers. Article comments are left out.

Status: early version. It creates a round 1 sub doc. Later rounds and article comments are still to come.

## Use it

Build the tool, then open `dist/sub-doc-tool.html` in a current version of Chrome, Edge, Firefox or Safari. The
page shows the tool's version.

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

## Where things are

- `src/create-sub-doc.ts`: the one operation that makes a sub doc, and a check of the lead's settings that does its first
  half. Neither depends on the page.
- `src/draft-reader.ts` and `src/sub-doc-writer.ts`: read the draft and write the sub doc.
- `src/index-page.ts`: writes the index. `src/bookmarks.ts` makes the links, and `src/cross-references.ts` finds where a text
  names another footnote. `tests/clickable-index.spec.ts` lists the shapes it must read.
- `src/entry.ts` and `src/markup.ts`: what an entry holds, and the Word markup that the index and the entries share.
- `src/labels.ts`: the labels that say what changed since the previous round, and their colors.
- `src/paragraphs.ts` and `src/styles.ts`: read a paragraph with its tracked changes accepted, and work out the
  formatting Word shows. `tests/fixtures/tracked-shapes.ts` and `styled-shapes.ts` list what Word does in each case.
- `src/sources.ts`: divides a footnote into the sources it cites. `tests/sources.spec.ts` lists the citation shapes it must read.
- `src/assignments.ts` and `src/custom-fields.ts`: read what the lead typed, and list gaps and overlaps.
- `src/page/`: the page itself.
- `tests/fixtures/`: test drafts. Everything in them is invented, and real articles must never be added.

The version comes from `package.json`. Raise it whenever the tool changes for the people who use it.
