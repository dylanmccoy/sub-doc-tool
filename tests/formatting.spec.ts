import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, parStyle, t, type DraftParts } from "./fixtures/draft";
import { styledShapes } from "./fixtures/styled-shapes";
import { gone, parMark, tracked } from "./fixtures/tracked-shapes";
import { readBack } from "./support/read-back";

/** A run with formatting. */
const f = (format: string, text: string) => `<w:r><w:rPr>${format}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const change = 'w:id="1" w:author="Editor A" w:date="2026-01-01T00:00:00Z"';
/** The fields of each entry, with formatted words written as "{i:See}". */
const fieldsOf = (parts: DraftParts) =>
  readBack(createSubDoc({ draft: buildDraft(parts) }).subDoc, { showFormatting: true }).map(({ fields }) => fields);
const note = (...content: string[]) => ({ 1: p("<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteRef/></w:r>", ...content) });

test.describe("text formatting carries into the ATL, the BTL and the full sentence", () => {
  const kinds: [name: string, format: string, seen: string][] = [
    ["italics", "<w:i/>", "i"],
    ["bold", "<w:b/>", "b"],
    ["underline", '<w:u w:val="single"/>', "u=single"],
    ["small caps", "<w:smallCaps/>", "smallCaps"],
    ["superscript", '<w:vertAlign w:val="superscript"/>', "vertAlign=superscript"],
    ["subscript", '<w:vertAlign w:val="subscript"/>', "vertAlign=subscript"],
    ["all caps", "<w:caps/>", "caps"],
    ["strikethrough", "<w:strike/>", "strike"],
    [
      "all of them at once, in the order Word needs",
      '<w:vertAlign w:val="superscript"/><w:u w:val="double"/><w:strike/><w:smallCaps/><w:caps/><w:i/><w:b/>',
      "b i caps smallCaps strike u=double vertAlign=superscript",
    ],
  ];
  for (const [name, format, seen] of kinds) {
    test(name, () => {
      const [fields] = fieldsOf({
        body: p(t("Lamps "), f(format, "glow"), t(" here"), fn(1), t(" and "), f(format, "there"), t(".")),
        footnotes: note(t(" "), f(format, "See"), t(" Lamp 9.")),
      });
      expect(fields).toMatchObject({
        ATL: [`Lamps {${seen}:glow} here`],
        BTL: [`{${seen}:See} Lamp 9.`],
        "Full sentence": [`Lamps {${seen}:glow} here and {${seen}:there}.`],
      });
    });
  }

  test("formatting that is turned off is not carried", () => {
    const off = '<w:b w:val="0"/><w:i w:val="false"/><w:caps w:val="off"/><w:u w:val="none"/><w:vertAlign w:val="baseline"/>';
    expect(fieldsOf({ body: p(f(off, "Lamps glow."), fn(1)), footnotes: { 1: "One." } })[0]!.ATL).toEqual(["Lamps glow."]);
  });
});

test("each ATL gets only its own part of formatted words", () => {
  const seen = fieldsOf({
    body: p(t("Oil burns. "), f("<w:i/>", "Lamps glow"), fn(1), f("<w:i/>", " at"), t(" night."), fn(2)),
    footnotes: { 1: "One.", 2: "Two." },
  });
  expect(seen.map(({ ATL }) => ATL)).toEqual([["{i:Lamps glow}"], ["{i:at} night."]]);
  expect(seen.map((fields) => fields["Full sentence"])).toEqual([["{i:Lamps glow at} night."], ["{i:Lamps glow at} night."]]);
});

test("formatting carries across the paragraphs and line breaks of a footnote", () => {
  const twoLines = "<w:r><w:rPr><w:i/></w:rPr><w:t>See</w:t><w:br/><w:t>Lamp</w:t></w:r>";
  const footnotes = { 1: p(t("Id. "), twoLines, t(" 9.")) + p(f("<w:b/>", "Wick")) };
  expect(fieldsOf({ body: p(t("Lamps glow."), fn(1)), footnotes })[0]!.BTL).toEqual(["Id. {i:See}", "{i:Lamp} 9.", "{b:Wick}"]);
});

test("special characters, and characters stored in two halves, keep their formatting", () => {
  const body = p(t("𝒜 & "), f("<w:i/>", "𝒞 &lt; É"), t(" glow."), fn(1));
  expect(fieldsOf({ body, footnotes: { 1: "One." } })[0]!.ATL).toEqual(["𝒜 & {i:𝒞 < É} glow."]);
});

test("messages the tool writes are not formatted", () => {
  // The first footnote is in the middle of italic words, but has none of its own.
  const body = p(f("<w:i/>", " "), fn(1), f("<w:i/>", " Lamps glow."), fn(2));
  expect(fieldsOf({ body, footnotes: { 1: "One.", 2: "Two." } }).map(({ ATL }) => ATL)).toEqual([
    ["(This footnote comes before all the text in its paragraph.)"],
    ["{i:Lamps glow.}"],
  ]);
  expect(fieldsOf({ body: p(fn(1), f("<w:i/>", "Lamps glow.")), footnotes: { 1: p(f("<w:i/>", " ")) } })[0]).toMatchObject({
    BTL: ["(This footnote has no visible text.)"],
  });
});

test.describe("formatting from styles is what Word shows", () => {
  for (const { name, parts, format } of styledShapes) {
    test(name, () => expect(fieldsOf(parts)[0]!.ATL).toEqual([format ? `{${format}:Lamps}` : "Lamps"]));
  }

  test("in a footnote too", () => {
    const styles = '<w:style w:type="character" w:styleId="Book"><w:rPr><w:smallCaps/></w:rPr></w:style>';
    const footnotes = note(t(" "), f('<w:rStyle w:val="Book"/>', "Ledger"), t(" 14."));
    expect(fieldsOf({ body: p(t("Lamps glow."), fn(1)), footnotes, styles })[0]!.BTL).toEqual(["{smallCaps:Ledger} 14."]);
  });
});

test.describe("tracked formatting is read as accepted", () => {
  const was = (now: string, before: string) => `${now}<w:rPrChange ${change}><w:rPr>${before}</w:rPr></w:rPrChange>`;

  test("in the article and in a footnote", () => {
    const [fields] = fieldsOf({
      body: p(f(was("<w:i/>", ""), "Lamps"), f(was("", "<w:b/>"), " glow"), t("."), fn(1)),
      footnotes: note(t(" "), f(was("<w:smallCaps/>", "<w:i/>"), "Ledger"), t(" 14.")),
    });
    expect(fields).toMatchObject({ ATL: ["{i:Lamps} glow."], BTL: ["{smallCaps:Ledger} 14."] });
  });

  test("a changed paragraph style", () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Old"><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="New"><w:rPr><w:i/></w:rPr></w:style>';
    const settings = `<w:pPr><w:pStyle w:val="New"/><w:pPrChange ${change}><w:pPr><w:pStyle w:val="Old"/></w:pPr></w:pPrChange></w:pPr>`;
    expect(fieldsOf({ body: p(settings, t("Lamps glow."), fn(1)), footnotes: { 1: "One." }, styles })[0]!.ATL).toEqual(["{i:Lamps glow.}"]);
  });

  test("inserted and moved words keep their formatting", () => {
    const body = p(tracked("ins", f("<w:i/>", "Lamps ")), tracked("del", gone("never ")), tracked("moveTo", f("<w:b/>", "glow.")), fn(1));
    expect(fieldsOf({ body, footnotes: { 1: "One." } })[0]!.ATL).toEqual(["{i:Lamps }{b:glow.}"]);
  });

  test("joined paragraphs take the style of the last one, as in Word", () => {
    const styles = '<w:style w:type="paragraph" w:styleId="BoldPar"><w:rPr><w:b/></w:rPr></w:style>';
    const footnotes = { 1: "One.", 2: "Two." };
    const plainLast = p(parMark("del", { style: "BoldPar" }), t("Lamps ")) + p(t("glow."), fn(1));
    const boldLast = p(parMark("del"), t("Lamps ")) + p(parStyle("BoldPar"), t("glow."), fn(2));
    expect(fieldsOf({ body: plainLast + boldLast, footnotes, styles }).map(({ ATL }) => ATL)).toEqual([["Lamps glow."], ["{b:Lamps glow.}"]]);
  });
});
