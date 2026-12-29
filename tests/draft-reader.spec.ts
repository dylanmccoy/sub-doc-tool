import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { readDraft } from "../src/draft-reader";
import { LeadError } from "../src/lead-error";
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
      { number: 1, atl: "Lanterns were taxed by weight.", fullSentence: "Lanterns were taxed by weight.", btl: "Lantern Act 4 (invented)." },
      {
        number: 2,
        atl: "Few towns objected at first,",
        fullSentence: "Few towns objected at first, although several wrote letters.",
        btl: "Id. at 7.",
      },
      {
        number: 3,
        atl: "The tax ended in 1911.",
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
      { number: 1, atl: "Lanterns glow at night.", fullSentence: "Lanterns glow at night.", btl: "Two." },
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

  const eachSection = sectPr(footnotePr('<w:numRestart w:val="eachSect"/>'));

  test("restarting in each section is fine while no earlier section has numbered footnotes", () => {
    const body = lastInSection(eachSection, t("Title"), customFn(1)) + p(t("A."), fn(2), fn(3)) + eachSection;
    expect(numbers(buildDraft({ body, footnotes }))).toEqual([1, 2]);
  });

  test("only an earlier section restarting doesn't change the later numbers", () => {
    const body = lastInSection(eachSection, t("A."), fn(1)) + p(t("B."), fn(2)) + sectPr();
    expect(numbers(buildDraft({ body, footnotes }))).toEqual([1, 2]);
  });

  const continuous =
    "In Word, open the Footnote and Endnote settings, set Numbering to Continuous, then save and try again.";
  const refused: [name: string, body: string, message: string][] = [
    [
      "numbers that restart in a later section",
      lastInSection(eachSection, t("A."), fn(1)) + p(t("B."), fn(2)) + eachSection,
      `This draft's footnote numbers restart in a later section, so two footnotes can have the same number. ${continuous}`,
    ],
    [
      "numbers set to restart on each page",
      p(t("A."), fn(1)) + sectPr(footnotePr('<w:numRestart w:val="eachPage"/>')),
      `This draft's footnote numbers are set to restart on each page, which the tool can't follow. ${continuous}`,
    ],
    [
      "numbers in another format",
      p(t("A."), fn(1)) + sectPr(footnotePr('<w:numFmt w:val="lowerRoman"/>')),
      "This draft's footnotes use a number format other than 1, 2, 3. In Word, open the Footnote and Endnote " +
        "settings, set Number format to 1, 2, 3, then save and try again.",
    ],
  ];
  for (const [name, body, message] of refused) {
    test(`${name} are refused, not guessed`, () => {
      expect(() => readDraft(buildDraft({ body, footnotes }))).toThrow(new LeadError(message));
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
    ["an older-style picture in the line", [t("The "), r('<w:pict><v:shape xmlns:v="urn:v" style="width:9pt"/></w:pict>'), t(" glows."), fn(1)], "The [image] glows."],
    ["an older-style picture beside the text", [t("Lanterns"), r('<w:pict><v:shape xmlns:v="urn:v" style="position:absolute;width:9pt"/></w:pict>'), t(" glow."), fn(1)], "Lanterns glow."],
    ["an emoji", [t("Lanterns "), r('<mc:AlternateContent><mc:Choice Requires="w16se"><s:symEx xmlns:s="urn:s"/></mc:Choice><mc:Fallback><w:t>x</w:t></mc:Fallback></mc:AlternateContent>'), t("."), fn(1)], "Lanterns [symbol]."],
    ["anything else a run can hold", [t("The "), r("<w:ruby><w:rubyBase/></w:ruby>"), t(" glows."), fn(1)], "The [content not copied] glows."],
    [
      "parts of a run that a reader never sees",
      [t("Lanterns"), r('<w:lastRenderedPageBreak/><w:commentReference w:id="4"/><w:annotationRef/>'), t(" glow."), fn(1)],
      "Lanterns glow.",
    ],
    ["a mark with no text in its paragraph", [fn(1)], ""],
  ];
  for (const [name, content, fullSentence] of shapes) {
    test(name, () => {
      const draft = readDraft(buildDraft({ body: p(...content), footnotes }));
      expect(draft).toEqual({ footnotes: [{ number: 1, atl: fullSentence, fullSentence, btl: "One." }], warnings: [] });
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

  test("a footnote in alternate content is counted once", () => {
    const choice = `<mc:Choice Requires="x">${p(t("New."), fn(1))}</mc:Choice>`;
    const body = `<mc:AlternateContent>${choice}<mc:Fallback>${p(t("Old."), fn(1))}</mc:Fallback></mc:AlternateContent>`;
    expect(readDraft(buildDraft({ body, footnotes })).footnotes.map((note) => note.fullSentence)).toEqual(["New."]);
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
    footnotes: [{ number: 1, atl: "Lanterns often here glow.", fullSentence: "Lanterns often here glow.", btl: "Two." }],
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
    // Common abbreviations don't end a sentence.
    ["It ended. In Smith v. Jones the court agreed.^", "In Smith v. Jones the court agreed."],
    ["It ended. The U.S. Lantern Act applies.^", "The U.S. Lantern Act applies."],
    ["It ended. Mr. J. Doe of Lamp Co. Ltd. agreed.^", "Mr. J. Doe of Lamp Co. Ltd. agreed."],
    ["It ended. See No. 5 and Id. at 7.^", "See No. 5 and Id. at 7."],
    ["It ended. Glow, e.g., lamps etc. are lit.^", "Glow, e.g., lamps etc. are lit."],
    ["It ended. Under Pub. L. No. 5 and 12 Fed. Reg. 345 lamps glow.^", "Under Pub. L. No. 5 and 12 Fed. Reg. 345 lamps glow."],
    ["It ended. See 9 Harv. L. Rev. 1 and Lamp Bros. Inc. by Exec. Order 7.^", "See 9 Harv. L. Rev. 1 and Lamp Bros. Inc. by Exec. Order 7."],
    ["It ended. The Civ. Code and Dist. Comm. Rules apply.^", "The Civ. Code and Dist. Comm. Rules apply."],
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

test.describe("marks and text that share a run", () => {
  const ref = (id: number) => `<w:footnoteReference w:id="${id}"/>`;
  const star = '<w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>*</w:t>';
  const text = (words: string) => `<w:t xml:space="preserve">${words}</w:t>`;
  const read = (...content: string[]) =>
    readDraft(buildDraft({ body: p(...content), footnotes })).footnotes.map((note) => [
      note.number,
      note.fullSentence,
      note.btl,
    ]);

  test("two marks in one run are two footnotes", () => {
    expect(read(t("Lamps glow."), r(ref(1) + ref(2)), t(" Then dim."), fn(3))).toEqual([
      [1, "Lamps glow.", "One."],
      [2, "Lamps glow.", "Two."],
      [3, "Then dim.", "Three."],
    ]);
  });

  test("a mark keeps its place among the words of its run", () => {
    expect(read(r(text("First one. Second one.") + ref(1) + text(" Third one.")))).toEqual([[1, "Second one.", "One."]]);
  });

  test("a numbered mark after a typed mark is kept", () => {
    expect(read(t("Lamps glow"), r(star + ref(2)), t(" here."), fn(3))).toEqual([
      [1, "Lamps glow here.", "Two."],
      [2, "Lamps glow here.", "Three."],
    ]);
  });

  test("a word joined to a typed mark is kept", () => {
    expect(read(r(star.replace("*", "*glow bright.")), fn(2))).toEqual([[1, "glow bright.", "Two."]]);
  });

  test("punctuation after a typed mark is kept", () => {
    expect(read(t("Lamps glow"), r(star.replace("*", "*. Then lamps dim.")), fn(2))).toEqual([[1, "Then lamps dim.", "Two."]]);
  });

  test("words before and after a typed mark are kept", () => {
    expect(read(r(text("Lamps glow") + star.replace("*", "* at")), t(" night."), fn(2))).toEqual([
      [1, "Lamps glow at night.", "Two."],
    ]);
  });
});

test.describe("hidden text is left out, with a warning", () => {
  const warnings = ["This draft has hidden text. It is not in the sub doc."];
  const hidden = (words: string, format = "<w:vanish/>") => r(`<w:rPr>${format}</w:rPr><w:t xml:space="preserve">${words}</w:t>`);

  test("in the article and in a footnote", () => {
    const note = p(t("Id. "), hidden("CHECK "), t("at 9."));
    const body = p(t("Lamps "), hidden("CHECK "), t("glow."), fn(1));
    expect(readDraft(buildDraft({ body, footnotes: { 1: note } }))).toEqual({
      footnotes: [{ number: 1, atl: "Lamps glow.", fullSentence: "Lamps glow.", btl: "Id. at 9." }],
      warnings,
    });
  });

  test("hidden by a character style, directly or through the style it is based on", () => {
    const styles =
      '<w:style w:type="character" w:styleId="Private"><w:rPr><w:vanish/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="Note"><w:basedOn w:val="Private"/></w:style>';
    const body = p(t("Lamps "), hidden("CHECK ", '<w:rStyle w:val="Note"/>'), t("glow."), fn(1));
    const draft = readDraft(buildDraft({ body, footnotes, styles }));
    expect(draft.footnotes[0]!.fullSentence).toBe("Lamps glow.");
    expect(draft.warnings).toEqual(warnings);
  });

  test("hidden by a paragraph style, in the article and in a footnote", () => {
    const styles =
      '<w:style w:type="paragraph" w:styleId="Private"><w:rPr><w:vanish/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="Note"><w:rPr><w:vanish/></w:rPr></w:style>';
    const style = '<w:pPr><w:pStyle w:val="Private"/></w:pPr>';
    // As Word shows it: a hidden character style inside a hidden paragraph style is visible again.
    const body = p(style, t("CHECK "), hidden("Lamps ", '<w:rStyle w:val="Note"/>'), hidden("glow.", '<w:vanish w:val="0"/>'), fn(1));
    const note = p(t("Id.")) + p(style, t("CHECK"));
    expect(readDraft(buildDraft({ body, footnotes: { 1: note }, styles }))).toEqual({
      footnotes: [{ number: 1, atl: "Lamps glow.", fullSentence: "Lamps glow.", btl: "Id." }],
      warnings,
    });
  });

  test("hidden by the style of paragraphs that don't name one", () => {
    const styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:vanish/></w:rPr></w:style>';
    const body = p(t("CHECK "), hidden("Lamps glow.", '<w:vanish w:val="0"/>'), fn(1));
    expect(readDraft(buildDraft({ body, footnotes, styles })).footnotes[0]!.fullSentence).toBe("Lamps glow.");
  });

  test("a hidden emoji", () => {
    const emoji = r('<w:rPr><w:vanish/></w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"><s:symEx xmlns:s="urn:s"/></mc:Choice></mc:AlternateContent>');
    const draft = readDraft(buildDraft({ body: p(t("Lamps "), emoji, t("glow."), fn(1)), footnotes }));
    expect(draft).toEqual({ footnotes: [{ number: 1, atl: "Lamps glow.", fullSentence: "Lamps glow.", btl: "One." }], warnings });
  });

  test("text that is explicitly not hidden stays", () => {
    const body = p(t("Lamps "), hidden("often ", '<w:vanish w:val="0"/>'), t("glow."), fn(1));
    expect(readDraft(buildDraft({ body, footnotes }))).toMatchObject({
      footnotes: [{ fullSentence: "Lamps often glow." }],
      warnings: [],
    });
  });

  test("a hidden mark keeps its entry, because Word still counts it", () => {
    const mark = r('<w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="1"/>');
    expect(numbers(buildDraft({ body: p(t("A."), mark, fn(2)), footnotes }))).toEqual([1, 2]);
  });
});

test.describe("the instruction inside a field is not the article's text", () => {
  const field = (type: string) => r(`<w:fldChar w:fldCharType="${type}"/>`);

  test("a field nested in another field's instruction", () => {
    const nested = [field("begin"), r("<w:instrText>REF a</w:instrText>"), field("separate"), t("SRC"), field("end")];
    const body = p(t("Lamps "), field("begin"), ...nested, field("separate"), t("glow"), field("end"), t("."), fn(1));
    expect(readDraft(buildDraft({ body, footnotes })).footnotes[0]!.fullSentence).toBe("Lamps glow.");
  });

  test("a field that never ends hides nothing after its paragraph", () => {
    const body = p(t("A."), field("begin")) + p(t("Lamps glow."), fn(1));
    expect(readDraft(buildDraft({ body, footnotes })).footnotes[0]!.fullSentence).toBe("Lamps glow.");
  });
});
