import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { readDraft } from "../src/draft-reader";
import { buildDraft, customFn, fn, p, t } from "./fixtures/draft";

const footnotePr = (xml: string) => `<w:footnotePr>${xml}</w:footnotePr>`;
const sectPr = (xml = "") => `<w:sectPr>${xml}</w:sectPr>`;
/** A paragraph that ends a section. */
const lastInSection = (section: string, ...content: string[]) => p(`<w:pPr>${section}</w:pPr>`, ...content);
const numbers = (bytes: Uint8Array) => readDraft(bytes).footnotes.map((note) => note.number);
const footnotes = { 1: "One.", 2: "Two.", 3: "Three." };

test.describe("footnote numbers match the ones Word shows", () => {
  test("a draft saved by desktop Word, with an author note marked *", () => {
    const draft = readDraft(readFileSync("tests/fixtures/saved-by-word.docx"));
    expect(draft.footnotes).toEqual([
      { number: 1, fullSentence: "Lanterns were taxed by weight.", btl: "Lantern Act 4 (invented)." },
      {
        number: 2,
        fullSentence: "Few towns objected at first, although several wrote letters.",
        btl: "Id. at 7.",
      },
      {
        number: 3,
        fullSentence: "The tax ended in 1911.",
        btl: "See Example v. Sample, 12 Inv. Rep. 34 (1911).",
      },
    ]);
    expect(draft.warnings).toEqual([
      "1 note with its own mark, such as *, was left out because it has no footnote number.",
    ]);
  });

  test("a number the author typed over is not part of the sentence", () => {
    const body = p(t("Lanterns glow"), customFn(1, "†"), t(" at night."), fn(2));
    expect(readDraft(buildDraft({ body, footnotes })).footnotes).toEqual([
      { number: 1, fullSentence: "Lanterns glow at night.", btl: "Two." },
    ]);
  });

  test("numbering that starts later", () => {
    const start = footnotePr('<w:numStart w:val="5"/>');
    const body = p(t("A."), fn(1), fn(2)) + sectPr(start);
    expect(numbers(buildDraft({ body, footnotes, settings: start }))).toEqual([5, 6]);
  });

  test("a later section with its own start adds to the count so far, as Word does", () => {
    const body =
      lastInSection(sectPr(), t("A."), fn(1), fn(2)) + p(t("B."), fn(3)) + sectPr(footnotePr('<w:numStart w:val="9"/>'));
    expect(numbers(buildDraft({ body, footnotes }))).toEqual([1, 2, 11]);
  });

  for (const [name, xml] of [
    ["restart in each section", '<w:numRestart w:val="eachSect"/>'],
    ["restart on each page", '<w:numRestart w:val="eachPage"/>'],
    ["are not 1, 2, 3", '<w:numFmt w:val="lowerRoman"/>'],
  ] as const) {
    test(`numbers that ${name} are refused, not guessed`, () => {
      const body = p(t("A."), fn(1)) + sectPr(footnotePr(xml));
      expect(() => readDraft(buildDraft({ body, footnotes }))).toThrow(
        "This draft's footnotes aren't numbered 1, 2, 3 straight through. In Word, open the Footnote and Endnote " +
          "settings, set the number format to 1, 2, 3 and the numbering to Continuous, then save and try again.",
      );
    });
  }
});

const r = (xml: string) => `<w:r>${xml}</w:r>`;
const tracked = (tag: string, ...content: string[]) => `<w:${tag} w:id="90" w:author="A" w:date="2026-01-01T00:00:00Z">${content.join("")}</w:${tag}>`;
const drawing = (kind: "inline" | "anchor") =>
  r(`<w:drawing><wp:${kind}><w:txbxContent>${p(t("Text in a box."))}</w:txbxContent></wp:${kind}></w:drawing>`);

test.describe("the sentence shows the article's words, whatever Word stores around them", () => {
  const shapes: [name: string, content: string[], sentence: string][] = [
    ["text split across runs", [t("Lan"), t("terns "), t("glow."), fn(1)], "Lanterns glow."],
    ["a tab and a line break", [r("<w:t>Lanterns</w:t><w:tab/><w:t>glow</w:t><w:br/><w:t>here.</w:t>"), fn(1)], "Lanterns glow here."],
    ["a non-breaking hyphen", [r("<w:t>Oil</w:t><w:noBreakHyphen/><w:t>lit.</w:t>"), fn(1)], "Oil\u2011lit."],
    ["an optional hyphen", [r("<w:t>Lan</w:t><w:softHyphen/><w:t>terns.</w:t>"), fn(1)], "Lanterns."],
    ["a link", [`<w:hyperlink>${t("Lanterns glow.")}</w:hyperlink>`, fn(1)], "Lanterns glow."],
    ["a content control", [`<w:sdt><w:sdtPr><w:alias w:val="x"/></w:sdtPr><w:sdtContent>${t("Lanterns glow.")}${fn(1)}</w:sdtContent></w:sdt>`], "Lanterns glow."],
    [
      "a cross-reference field",
      [
        t("See Part "),
        r('<w:fldChar w:fldCharType="begin"/>'),
        r("<w:instrText> REF _Ref1 </w:instrText>"),
        r('<w:fldChar w:fldCharType="separate"/>'),
        t("IV"),
        r('<w:fldChar w:fldCharType="end"/>'),
        t("."),
        fn(1),
      ],
      "See Part IV.",
    ],
    ["a symbol from a symbol font", [t("Under "), r('<w:sym w:font="Wingdings" w:char="F0A7"/>'), t(" 4."), fn(1)], "Under [symbol] 4."],
    ["an equation", [t("Let "), "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>", t(" glow."), fn(1)], "Let [equation] glow."],
    ["a picture in the line", [t("The "), drawing("inline"), t(" glows."), fn(1)], "The [image] glows."],
    ["a text box floating beside the text", [t("Lanterns"), drawing("anchor"), t(" glow."), fn(1)], "Lanterns glow."],
    [
      "alternate content for older versions of Word",
      [`<mc:AlternateContent><mc:Choice Requires="x">${t("Lanterns glow.")}</mc:Choice><mc:Fallback>${t("Old.")}</mc:Fallback></mc:AlternateContent>`, fn(1)],
      "Lanterns glow.",
    ],
    ["a mark with no text in its paragraph", [fn(1)], ""],
  ];
  for (const [name, content, fullSentence] of shapes) {
    test(name, () => {
      const draft = readDraft(buildDraft({ body: p(...content), footnotes }));
      expect(draft).toEqual({ footnotes: [{ number: 1, fullSentence, btl: "One." }], warnings: [] });
    });
  }

  test("a footnote inside a table comes where the table does", () => {
    const table = `<w:tbl><w:tr><w:tc>${p(t("Cell."), fn(2))}</w:tc></w:tr></w:tbl>`;
    const draft = readDraft(buildDraft({ body: p(t("Before."), fn(1)) + table + p(t("After."), fn(3)), footnotes }));
    expect(draft.footnotes.map((note) => [note.number, note.fullSentence, note.btl])).toEqual([
      [1, "Before.", "One."],
      [2, "Cell.", "Two."],
      [3, "After.", "Three."],
    ]);
  });

  test("a footnote with several paragraphs keeps them apart", () => {
    const note = p(r("<w:footnoteRef/>"), t(" First.")) + p(t("Second."));
    const draft = readDraft(buildDraft({ body: p(t("A."), fn(1)), footnotes: { 1: note } }));
    expect(draft.footnotes[0]!.btl).toBe("First.\nSecond.");
  });
});

test("tracked changes are read as if accepted, with a warning", () => {
  const body = p(
    t("Lanterns "),
    tracked("del", r("<w:delText>never </w:delText>"), fn(1)),
    tracked("ins", t("often ")),
    tracked("moveFrom", t("gone ")),
    tracked("moveTo", t("here ")),
    t("glow."),
    fn(2),
  );
  expect(readDraft(buildDraft({ body, footnotes }))).toEqual({
    footnotes: [{ number: 1, fullSentence: "Lanterns often here glow.", btl: "Two." }],
    warnings: [
      "This draft has tracked changes. This version of the tool leaves out deleted text and keeps inserted text, but " +
        "can miss other tracked changes. For a reliable sub doc, accept or reject them all in Word first.",
    ],
  });
});

test("a tracked change inside a footnote is also reported", () => {
  const note = p(t("Id. "), tracked("ins", t("at 9.")));
  const draft = readDraft(buildDraft({ body: p(t("A."), fn(1)), footnotes: { 1: note } }));
  expect(draft.footnotes[0]!.btl).toBe("Id. at 9.");
  expect(draft.warnings).toHaveLength(1);
});

test("endnotes are reported, not silently left out", () => {
  const body = p(t("A."), fn(1), r('<w:endnoteReference w:id="1"/>'));
  expect(readDraft(buildDraft({ body, footnotes })).warnings).toEqual([
    "This draft also has endnotes. They are not in the sub doc.",
  ]);
});

test.describe("each footnote gets the sentence it is attached to", () => {
  // "^" is where the footnote mark is.
  const cases: [text: string, sentence: string][] = [
    ["First one. Second one.^ Third one.", "Second one."],
    ["First one. Second^ one. Third one.", "Second one."],
    ["First one. Second one^. Third one.", "Second one."],
    ["First one. Second one. ^Third one.", "Second one."],
    ["First one? Second one!^ Third one.", "Second one!"],
    ["He said “stop.”^ Then he left.", "He said “stop.”"],
    ["He said “stop.^” Then he left.", "He said “stop.”"],
    ["He left. “Stop,” she said.^", "“Stop,” she said."],
    ["^Starts the paragraph. Then more.", "Starts the paragraph."],
    ["No final period^", "No final period"],
    // A sentence that is too long is safer than one cut short, so unclear periods don't end one.
    ["It ended. In Smith v. Jones the court agreed.^", "In Smith v. Jones the court agreed."],
    ["It ended. The U.S. Lantern Act applies.^", "The U.S. Lantern Act applies."],
    ["It ended. Mr. J. Doe of Lamp Co. Ltd. agreed.^", "Mr. J. Doe of Lamp Co. Ltd. agreed."],
    ["It ended. See No. 5 and Id. at 7.^", "See No. 5 and Id. at 7."],
    ["It ended. Glow, e.g., lamps etc. are lit.^", "Glow, e.g., lamps etc. are lit."],
    ["It rose 2.5 percent. It fell.^", "It fell."],
  ];
  for (const [text, fullSentence] of cases) {
    test(text, () => {
      const [before, after] = text.split("^") as [string, string];
      const draft = readDraft(buildDraft({ body: p(t(before), fn(1), t(after)), footnotes }));
      expect(draft.footnotes[0]!.fullSentence).toBe(fullSentence);
    });
  }
});
