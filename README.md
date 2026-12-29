# sub-doc-tool

A tool for law review source substantiation. The lead opens one HTML file in a browser, selects a Word draft of
the article, and downloads a Word sub doc with one entry for each numbered footnote. Nothing is installed or
uploaded, and the draft is never changed.

Each entry shows the ATL, the BTL and, when the ATL is only part of its sentence, the full sentence. The lead can
turn the full sentence off, enter who does CC and QC, and add custom fields. The text keeps its italics, bold,
underlining, small caps, all caps, strikethrough, superscript and subscript.

A footnote that cites several sources is divided into them, and each source gets its own room for sourcing. When the tool
isn't sure where one source ends, it keeps those citations together.

Tracked changes are read as if they were all accepted, including the footnote numbers. Article comments are left out.

Status: early version. It creates a basic round 1 sub doc. Later rounds, article comments and the final format are
still to come.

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
- `src/paragraphs.ts` and `src/styles.ts`: read a paragraph with its tracked changes accepted, and work out the
  formatting Word shows. `tests/fixtures/tracked-shapes.ts` and `styled-shapes.ts` list what Word does in each case.
- `src/sources.ts`: divides a footnote into the sources it cites. `tests/sources.spec.ts` lists the citation shapes it must read.
- `src/assignments.ts` and `src/custom-fields.ts`: read what the lead typed, and list gaps and overlaps.
- `src/page/`: the page itself.
- `tests/fixtures/`: test drafts. Everything in them is invented, and real articles must never be added.

The version comes from `package.json`. Raise it whenever the tool changes for the people who use it.
