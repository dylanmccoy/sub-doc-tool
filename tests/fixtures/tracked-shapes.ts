/**
 * Tracked changes in the shapes Word stores them, with what Word shows once they are all accepted. Each answer was
 * checked against desktop Word.
 */
import { fn, p, t, type DraftParts } from "./draft";

let nextId = 9000;
const by = () => `w:id="${nextId++}" w:author="Editor A" w:date="2026-01-01T00:00:00Z"`;
/** Content that was inserted, deleted or moved: "ins", "del", "moveFrom" or "moveTo". */
export const tracked = (tag: string, ...content: string[]) => `<w:${tag} ${by()}>${content.join("")}</w:${tag}>`;
export const gone = (text: string) => `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`;
/** The settings of a paragraph whose own mark (its end) was inserted, deleted or moved. */
export const parMark = (tag: string, { style = "", section = "" } = {}) =>
  `<w:pPr>${style && `<w:pStyle w:val="${style}"/>`}<w:rPr>${tracked(tag)}</w:rPr>${section}</w:pPr>`;

const r = (xml: string) => `<w:r>${xml}</w:r>`;
const field = (type: string) => r(`<w:fldChar w:fldCharType="${type}"/>`);
const section = (settings = "") => `<w:sectPr>${settings && `<w:footnotePr>${settings}</w:footnotePr>`}</w:sectPr>`;
const cell = (content: string, settings = "") =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${settings}</w:tcPr>${content}</w:tc>`;
const row = (cells: string[], settings = "") => `<w:tr>${settings && `<w:trPr>${settings}</w:trPr>`}${cells.join("")}</w:tr>`;
const table = (...rows: string[]) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>' +
  `</w:tblGrid>${rows.join("")}</w:tbl>`;
const ref = r("<w:footnoteRef/>");

export interface TrackedShape {
  name: string;
  parts: DraftParts;
  /** Each footnote's number, full sentence and BTL. */
  footnotes: [number: number, fullSentence: string, btl: string][];
}

const footnotes = { 1: "One.", 2: "Two.", 3: "Three.", 4: "Four." };
const shape = (name: string, body: string, expected: TrackedShape["footnotes"], parts: Partial<DraftParts> = {}): TrackedShape => ({
  name,
  parts: { body, footnotes, ...parts },
  footnotes: expected,
});

export const trackedShapes: TrackedShape[] = [
  shape(
    "words inserted and deleted",
    p(t("Lamps "), tracked("del", gone("never ")), tracked("ins", t("often ")), t("glow."), fn(1)),
    [[1, "Lamps often glow.", "One."]],
  ),
  shape(
    "words inserted by one person and deleted by another",
    p(t("Lamps "), tracked("ins", t("often "), tracked("del", gone("never "), fn(1))), t("glow."), fn(2)),
    [[1, "Lamps often glow.", "Two."]],
  ),
  shape(
    "a deleted footnote mark, with the later numbers moving up",
    p(t("Lamps glow."), fn(1), t(" Oil burns."), tracked("del", fn(2)), t(" Wicks last."), fn(3)),
    [[1, "Lamps glow.", "One."], [2, "Wicks last.", "Three."]],
  ),
  shape(
    "an inserted footnote mark, with the later numbers moving down",
    p(t("Lamps glow."), tracked("ins", fn(1)), t(" Oil burns."), fn(2)),
    [[1, "Lamps glow.", "One."], [2, "Oil burns.", "Two."]],
  ),
  shape(
    "a sentence moved with its footnote",
    p(tracked("moveFrom", t("Lamps glow."), fn(1)), t("Oil burns."), fn(2), tracked("moveTo", t(" Lamps glow."), fn(3))),
    [[1, "Oil burns.", "Two."], [2, "Lamps glow.", "Three."]],
  ),
  shape(
    "a paragraph moved with its footnote",
    p(parMark("moveFrom"), tracked("moveFrom", t("Lamps glow."), fn(1))) +
      p(t("Oil burns."), fn(2)) +
      p(parMark("moveTo"), tracked("moveTo", t("Lamps glow."), fn(3))) +
      p(t("The end.")),
    [[1, "Oil burns.", "Two."], [2, "Lamps glow.", "Three."]],
  ),
  shape(
    "a paragraph split in two",
    p(parMark("ins"), t("Lamps glow"), fn(1)) + p(t("Oil burns."), fn(2)),
    [[1, "Lamps glow", "One."], [2, "Oil burns.", "Two."]],
  ),
  shape(
    "two paragraphs joined, so that a sentence runs across them",
    p(parMark("del"), t("Lamps glow"), fn(1)) + p(t(" at night."), fn(2)),
    [[1, "Lamps glow at night.", "One."], [2, "Lamps glow at night.", "Two."]],
  ),
  shape(
    "three paragraphs joined",
    p(parMark("del"), t("Lamps"), fn(1)) + p(parMark("del"), t(" glow"), fn(2)) + p(t(" at night."), fn(3)),
    [1, 2, 3].map((n) => [n, "Lamps glow at night.", footnotes[n as 1]] as [number, string, string]),
  ),
  shape(
    "a paragraph inserted by one person and joined to the next by another",
    p(`<w:pPr><w:rPr>${tracked("ins")}${tracked("del")}</w:rPr></w:pPr>`, t("Lamps glow"), fn(1)) + p(t(" at night.")),
    [[1, "Lamps glow at night.", "One."]],
  ),
  shape(
    "a deleted paragraph with its footnote",
    p(t("Lamps glow."), fn(1)) + p(parMark("del"), tracked("del", gone("Gone."), fn(2))) + p(t("Oil burns."), fn(3)),
    [[1, "Lamps glow.", "One."], [2, "Oil burns.", "Three."]],
  ),
  shape(
    "a paragraph joined to the table after it",
    p(parMark("del"), t("Lamps "), fn(1)) + table(row([cell(p(t("glow."), fn(2))), cell(p(t("Oil.")))])) + p(t("The end."), fn(3)) + section(),
    [[1, "Lamps glow.", "One."], [2, "Lamps glow.", "Two."], [3, "The end.", "Three."]],
  ),
  shape(
    "a table cell joined to the next one",
    table(row([cell(p(parMark("del"), t("Lamps "), fn(1))), cell(p(t("glow."), fn(2)))])) + p(t("The end.")) + section(),
    [[1, "Lamps glow.", "One."], [2, "Lamps glow.", "Two."]],
  ),
  shape(
    "a deleted table row, even when the text in it isn't marked",
    p(t("Lamps glow."), fn(1)) +
      table(row([cell(p(t("Kept."))), cell(p(t("Kept.")))]), row([cell(p(t("Gone."), fn(2))), cell(p(t("Gone.")))], tracked("del"))) +
      p(t("Oil burns."), fn(3)) +
      section(),
    [[1, "Lamps glow.", "One."], [2, "Oil burns.", "Three."]],
  ),
  shape(
    "a deleted table cell, even when the text in it isn't marked",
    table(row([cell(p(t("Gone."), fn(1)), tracked("cellDel")), cell(p(t("Kept."), fn(2)))])) + p(t("Oil burns."), fn(3)) + section(),
    [[1, "Kept.", "Two."], [2, "Oil burns.", "Three."]],
  ),
  shape(
    "an inserted table row and cell",
    table(row([cell(p(t("Lamps glow."), fn(1))), cell(p(t("Oil burns."), fn(2)), tracked("cellIns"))], tracked("ins"))) + p(t("The end.")) + section(),
    [[1, "Lamps glow.", "One."], [2, "Oil burns.", "Two."]],
  ),
  shape(
    "a deleted section break, whose footnote settings go with it",
    p(parMark("del", { section: section('<w:numStart w:val="9"/>') }), t("Lamps glow"), fn(1)) + p(t(" at night."), fn(2)) + section(),
    [[1, "Lamps glow at night.", "One."], [2, "Lamps glow at night.", "Two."]],
  ),
  shape(
    "a deleted section break, so that numbers no longer restart after it",
    p(parMark("del", { section: section() }), t("Lamps glow"), fn(1)) +
      p(t(" at night."), fn(2)) +
      section('<w:numRestart w:val="eachSect"/>'),
    [[1, "Lamps glow at night.", "One."], [2, "Lamps glow at night.", "Two."]],
  ),
  shape(
    "a deleted section break at the end of the article",
    p(parMark("del", { section: section('<w:numStart w:val="9"/>') }), t("Lamps glow."), fn(1)) + section(),
    [[1, "Lamps glow.", "One."]],
  ),
  shape(
    "a paragraph joined to a section break that was kept",
    p(parMark("del"), t("Lamps glow."), fn(1)) +
      p(`<w:pPr>${section('<w:numStart w:val="9"/>')}</w:pPr>`, tracked("del", gone("Gone."))) +
      p(t("The end.")) +
      section(),
    [[9, "Lamps glow.", "One."]],
  ),
  shape(
    "changed footnote settings, which are the ones that count",
    p(t("Lamps glow."), fn(1)) +
      `<w:sectPr><w:footnotePr><w:numStart w:val="5"/></w:footnotePr><w:sectPrChange ${by()}>${section('<w:numStart w:val="9"/>')}</w:sectPrChange></w:sectPr>`,
    [[5, "Lamps glow.", "One."]],
  ),
  shape(
    "a deleted equation",
    p(
      t("Lamps "),
      tracked("del", "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"),
      `<m:oMath>${tracked("del", "<m:r><m:t>y</m:t></m:r>")}</m:oMath>`,
      t("glow."),
      fn(1),
    ),
    [[1, "Lamps glow.", "One."]],
  ),
  shape(
    "a cross-reference that was replaced",
    p(t("See Part "), field("begin"), r("<w:instrText> REF a </w:instrText>"), field("separate"), tracked("del", gone("IV")), tracked("ins", t("V")), field("end"), t("."), fn(1)),
    [[1, "See Part V.", "One."]],
  ),
  shape(
    "a deleted cross-reference",
    p(t("Lamps "), tracked("del", field("begin"), r("<w:delInstrText> REF a </w:delInstrText>"), field("separate"), gone("IV "), field("end")), t("glow."), fn(1)),
    [[1, "Lamps glow.", "One."]],
  ),
  shape("changes in the text of a footnote", p(t("Lamps glow."), fn(1)), [[1, "Lamps glow.", "See Lamp 9."]], {
    footnotes: {
      1: p(
        ref,
        t(" See "),
        tracked("del", gone("Wick ")),
        tracked("ins", t("Lamp ")),
        tracked("moveFrom", t("at ")),
        tracked("del", gone("7")),
        tracked("ins", t("9")),
        t("."),
      ),
    },
  }),
  shape(
    "paragraphs joined, split and deleted in the text of a footnote",
    p(t("Lamps glow."), fn(1)),
    [[1, "Lamps glow.", "See Lamp 9.\nId.\nWick 4."]],
    {
      footnotes: {
        1:
          p(parMark("del"), ref, t(" See ")) +
          p(parMark("ins"), t("Lamp 9.")) +
          p(parMark("del"), tracked("del", gone("Gone."))) +
          p(t("Id.")) +
          p(parMark("moveFrom"), tracked("moveFrom", t("Moved."))) +
          p(t("Wick 4.")),
      },
    },
  ),
];
