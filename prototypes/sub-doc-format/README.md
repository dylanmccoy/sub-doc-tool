# PROTOTYPE: sub doc formats

Throwaway code. Question: **what should a sub doc look like, and should it be Word or Excel?**

Four versions of the same made-up round 2 sub doc:

- `A-word-pages.docx`: one page per entry, stacked fields, previous text underneath
- `B-word-side-by-side.docx`: landscape, article text on the left and sourcing on the right
- `C-word-redline.docx`: continuous, changes marked inline in a single copy of the text
- `D-excel-rows.xlsx`: one row per entry, change report on its own sheet

**Verdict:** Word, format A (one page per entry, previous text shown separately) with C's coloured headings.
Screenshots need the room, and separate old and new text is easier to read when a footnote is heavily rewritten.

Everything in it is invented: article, cases, sources, and people.

Run: `python build.py` (needs `python-docx xlsxwriter pillow`). Files go to `out/`, which Git ignores.
