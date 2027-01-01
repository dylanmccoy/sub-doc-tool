import { existsSync, readdirSync, readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { addFiles, both, editRow, picture, prove, REL, ROW, screenshots, sign, type } from "./support/edit-rows";
import { editBody, editEntries, editPart } from "./support/edit-word";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";
import { findDamage, readPictures, readWords } from "./support/sourcing";

const draftOf = (...footnotes: string[]) => {
  const parts = footnotes.map((one) => one.split(" | ") as [string, string]);
  return buildDraft({ body: parts.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(parts.map(([, btl], i) => [i + 1, btl])) });
};
const LAMPS = "Lamps glow. | See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).";
const OILS = "Oils burn. | Moss, Tar 7 (1805).";
const WAX = "Wax melts. | Reed, Wax 8 (1806).";
const ICE = "Ice cracks. | Hale, Ice 9 (1807).";

const NO_PROOF = "No proof yet. Paste the screenshot over this line.";
/** Rows 0 and 1 are the sources of FN 1. Row 2 is FN 2. */
const round1 = (...footnotes: string[]) =>
  createSubDoc({ draft: draftOf(...(footnotes.length > 0 ? footnotes : [LAMPS, OILS])), cc: [{ person: "Ana Lark", footnotes: "1" }], customFields: ["Topic"] }).subDoc;
const next = (previousSubDoc: Uint8Array, ...footnotes: string[]) => createSubDoc({ draft: draftOf(...footnotes), previousSubDoc });

const sourcesOf = (subDoc: Uint8Array, heading: string) => readBack(subDoc, { hasSourcing: true }).find((entry) => entry.heading.startsWith(heading))!.sources;
const xmlOf = (subDoc: Uint8Array, part = "word/document.xml") => strFromU8(unzipSync(subDoc)[part]!);

test("every screenshot in a row carries over in order, with its file, size, crop and rotation, and the words around it", () => {
  const before = editRow(
    screenshots(round1(), 1, 2, 3),
    1,
    prove(
      p(t("Page 5:")) +
        p(picture("rIdShot2", 2743200, 1371600, { crop: 'l="10000" t="5000" b="20000"' }), picture("rIdShot1", 914400, 457200)) +
        p() +
        p(t("left of it "), picture("rIdShot3", 7000000, 3000000, { turn: 5400000 }), t(" right of it")) +
        p(picture("rIdShot2", 1000000, 500000)),
    ),
  );
  const { subDoc, warnings } = next(before, ICE, LAMPS, OILS);
  expect(warnings).toEqual([]);
  expect(readPictures(before)).toHaveLength(4);
  expect(readPictures(subDoc)).toEqual(readPictures(before));
  expect(sourcesOf(subDoc, "FN 2 (was 1)").map(({ proof }) => proof)).toEqual([[NO_PROOF], ["Page 5:", "", "", "left of it  right of it", ""]]);
  expect(findDamage(subDoc)).toEqual([]);
  // The same file is only in the sub doc once, and the record knows the screenshots.
  expect(Object.keys(unzipSync(subDoc)).filter((name) => name.endsWith(".png"))).toHaveLength(3);
  const [source] = readSubDoc(subDoc).record.footnotes.find(({ number }) => number === 2)!.sources.slice(1);
  expect(source!.screenshots).toHaveLength(4);
});

const LIST = (text: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr>${t(text)}</w:p>`;
const NUMBERING = `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="*"/></w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
const styled = (settings: string, text: string) => `<w:r><w:rPr>${settings}</w:rPr><w:t>${text}</w:t></w:r>`;
const FORMATTED = styled('<w:rFonts w:ascii="Georgia"/><w:b/><w:color w:val="C00000"/><w:sz w:val="30"/><w:highlight w:val="yellow"/>', "Check this");
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>${p(t("Notes"))}</w:tc><w:tc>${p(t("CC"))}</w:tc></w:tr></w:tbl>`;
const TEXT_BOX =
  '<w:r><w:drawing><wp:inline><wp:extent cx="900000" cy="300000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:txbx><w:txbxContent>${p(t("In a box"))}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

test("notes and custom fields keep their formatting, lists, tables, links and text boxes", () => {
  const files = addFiles(round1(), {
    rIdWeb: { type: "hyperlink", target: "https://example.org/a?b=1&amp;c=2" },
    rIdList: { type: "numbering", target: "numbering.xml", contents: strToU8(NUMBERING), contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml" },
  });
  const web = `<w:hyperlink r:id="rIdWeb">${t("the scan")}</w:hyperlink>`;
  const before = editRow(files, 0, both(type("Notes", FORMATTED, LIST("One") + LIST("Two") + TABLE + p(t("See "), web, TEXT_BOX)), type("Topic", FORMATTED, p(t("Line two")))));
  const { subDoc, warnings } = next(before, ICE, LAMPS, OILS);
  expect(warnings).toEqual([]);
  expect(findDamage(subDoc)).toEqual([]);
  const { fields } = sourcesOf(subDoc, "FN 2 (was 1)")[0]!;
  expect(fields.Topic).toEqual(["Check this", "Line two"]);
  expect(fields.Notes).toEqual(["Check this", "One", "Two", expect.stringContaining("See the scan")]);

  const xml = xmlOf(subDoc);
  expect(xml.split(FORMATTED)).toHaveLength(3);
  for (const same of [LIST("One"), LIST("Two"), TABLE]) expect(xml).toContain(same);
  expect(xmlOf(subDoc, "word/numbering.xml")).toBe(NUMBERING);
  expect(xmlOf(subDoc, "word/_rels/document.xml.rels")).toContain('Target="https://example.org/a?b=1&amp;c=2" TargetMode="External"');
  expect(xml).toMatch(/<wps:txbx>.*In a box/s);
  // It is still a note after another round.
  expect(sourcesOf(next(subDoc, LAMPS, OILS).subDoc, "FN 1 (was 2)")[0]!.fields).toEqual({ ...fields, ATL: expect.anything() });
});

test("sourcing on a deleted footnote moves with its entry, and stays in later rounds", () => {
  const before = editRow(screenshots(round1(), 1), 2, both(prove(p(picture("rIdShot1", 914400, 457200))), type("Notes", t("Ask Ana"))));
  const second = next(before, LAMPS, ICE).subDoc;
  const third = next(second, LAMPS, WAX).subDoc;
  for (const subDoc of [second, third]) {
    const deleted = readBack(subDoc, { hasSourcing: true }).find(({ fields }) => fields.ATL![0] === "Oils burn.")!;
    expect(deleted).toMatchObject({ heading: expect.stringMatching(/^Old FN 2   Deleted/), sources: [{ fields: { Notes: ["Ask Ana"] }, proof: [""] }] });
    expect(readPictures(subDoc)).toEqual(readPictures(before));
    expect(findDamage(subDoc)).toEqual([]);
  }
  // A deleted row without a screenshot doesn't ask for one.
  expect(sourcesOf(next(round1(), LAMPS, ICE).subDoc, "Old FN 2")[0]!.proof).toEqual(["This row had no screenshot when the footnote was deleted."]);
});

test("a changed footnote keeps its sourcing", () => {
  const before = editRow(screenshots(round1(), 1), 2, both(prove(p(picture("rIdShot1", 914400, 457200))), type("Notes", t("Ask Ana"))));
  const [source] = sourcesOf(next(before, LAMPS, "Most oils burn. | Moss, Tar 7 (1805).").subDoc, "FN 2   Changed");
  expect(source).toMatchObject({ fields: { ATL: ["Most oils burn."], Notes: ["Ask Ana"] }, proof: [""] });
});

test.describe("rows that people added or split off", () => {
  const added = (left: string, right: string) => `<w:tr><w:tc>${left}</w:tc><w:tc>${right}</w:tc></w:tr>`;
  const headings = (subDoc: Uint8Array, heading: string) => sourcesOf(subDoc, heading).map(({ fields, proof }) => [Object.values(fields)[0]![0], proof[0]]);

  test("stay in their entry without a marker, directly below the row they follow, in every round", () => {
    const before = editRow(screenshots(round1(), 1), 0, (row) => row + added(p(t("Split off: Oils 6")), p(picture("rIdShot1", 914400, 457200), t("p. 6"))) + added(p(t("And Oils 7")), p(t("on loan"))));
    let subDoc = before;
    for (const drafts of [[ICE, LAMPS, OILS], [LAMPS, ICE, OILS], [WAX, LAMPS]]) {
      const round = next(subDoc, ...drafts);
      subDoc = round.subDoc;
      expect(round.warnings).toEqual([]);
      const heading = readBack(subDoc, { hasSourcing: true }).find(({ fields }) => fields.ATL![0] === "Lamps glow.")!.heading;
      expect(headings(subDoc, heading)).toEqual([["Lamps glow.", NO_PROOF], ["Split off: Oils 6", "p. 6"], ["And Oils 7", "on loan"], ["Lamps glow.", NO_PROOF]]);
      expect(readSubDoc(subDoc).rows.filter(({ heading: one }) => heading.startsWith(one)).map(({ markers }) => markers.length)).toEqual([1, 0, 0, 1]);
      expect(readPictures(subDoc)).toEqual(readPictures(before));
      expect(findDamage(subDoc)).toEqual([]);
    }
  });

  test("a row above the first source stays there", () => {
    const before = editRow(round1(), 0, (row) => added(p(t("Read this first")), p()) + row);
    expect(headings(next(before, ICE, LAMPS, OILS).subDoc, "FN 2 (was 1)").map(([first]) => first)).toEqual(["Read this first", "Lamps glow.", "Lamps glow."]);
  });

  test("a copied row shows its source's current number, and its sign-offs still need attention", () => {
    const copy = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "").replace(/Ana Lark/, "Bo Finch");
    const before = editRow(round1(), 0, (row) => row + copy(row));
    let subDoc = before;
    for (const drafts of [[ICE, LAMPS, OILS], [ICE, WAX, LAMPS, OILS]]) {
      subDoc = next(subDoc, ...drafts).subDoc;
      const number = drafts.length - 1;
      const sources = sourcesOf(subDoc, `FN ${number} (was`);
      expect(sources.map(({ footnote, signOffs }) => [footnote, signOffs[0]!.who])).toEqual(["Ana Lark", "Bo Finch", "Ana Lark"].map((who) => [`FN ${number}`, who]));
      expect(readIndexTable(subDoc, "Needs attention this round").map(([who, job]) => [who, job].join())).toContain("Bo Finch,CC");
      expect(findDamage(subDoc)).toEqual([]);
    }
  });

  test("two rows that were merged keep everything, and the lead is told", () => {
    const sides = (row: string) => /^(<w:tr>.*?<\/w:tcPr>)(.*)(<\/w:tc><w:tc><w:tcPr>(?:(?!<\/w:tcPr>).)*<\/w:tcPr>)(<w:p>(?:(?!<w:p>).)*<\/w:p>)<\/w:tc><\/w:tr>$/s.exec(row)!;
    const before = editEntries(round1(), (xml) => {
      const [first, second] = [...xml.matchAll(ROW)].map(([row]) => row) as [string, string];
      const [a, b] = [sides(type("Notes", t("Note one"))(first)), sides(type("Notes", t("Note two"))(second))];
      return xml.replace(first + second, () => `${a[1]}${a[2]}${b[2]}${a[3]}${a[4]}${b[4]}</w:tc></w:tr>`);
    });
    const { subDoc, warnings } = next(before, LAMPS, OILS, ICE);
    expect(warnings).toEqual([expect.stringMatching(/^The tool can't tell which row .*: FN 1 \(BTL part 1 of 2\), FN 1 \(BTL part 2 of 2\)\. /), expect.stringMatching(/^Rows in these entries have a table of sign-offs that isn't their own.*: FN 1\. /)]);
    const words = readWords(subDoc).join("\n");
    for (const note of ["Note one", "Note two"]) expect(words).toContain(note);
    expect(findDamage(subDoc)).toEqual([]);
  });
});

test("sign-offs carry over with their names and dates, and people's own colors", () => {
  const before = editRow(round1(), 0, (row) => row.replace(/w:fill="FFF8E5"\/>(?=(?:(?!<w:tc>).)*Ana Lark)/s, 'w:fill="DCFCE7"/>'));
  const { subDoc } = next(next(before, ICE, LAMPS, OILS).subDoc, LAMPS, OILS);
  expect(sourcesOf(subDoc, "FN 1 (was 2)")[0]!.signOffs).toEqual([{ round: "1", job: "CC", who: "Ana Lark", date: "[pick a date]" }, { round: "1", job: "QC", who: NOBODY, date: "[pick a date]" }]);
  expect(xmlOf(subDoc).split('w:fill="DCFCE7"')).toHaveLength(2);
});

test("what someone put in the sign-offs that isn't one stays there", () => {
  const line = `<w:tr>${["1", "CC (2nd)", "Dana Reed", "Oct 7, 2026"].map((words) => `<w:tc>${p(t(words))}</w:tc>`).join("")}</w:tr>`;
  const before = editRow(round1(), 2, (row) => row.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, (all) => all + line));
  const { subDoc } = next(before, LAMPS, OILS, ICE);
  expect(sourcesOf(subDoc, "FN 2")[0]!.signOffs.map(({ job, who }) => `${job} ${who}`)).toEqual([`CC ${NOBODY}`, `QC ${NOBODY}`, "CC (2nd) Dana Reed"]);
});

test.describe("words that people typed in the draft's text", () => {
  const leftOf = (subDoc: Uint8Array, heading: string) => Object.entries(sourcesOf(subDoc, heading)[0]!.fields).flatMap(([name, lines]) => lines.map((line) => `${name}: ${line}`));
  const inAtl = (edit: (text: string) => string) => editRow(round1(), 2, (row) => row.replace("Oils burn.", edit));

  test("at its end, are kept with a word on where they were, and only once", () => {
    const second = next(inAtl((text) => `${text} (check the year)`), LAMPS, OILS, ICE).subDoc;
    const third = next(second, LAMPS, OILS).subDoc;
    for (const subDoc of [second, third]) {
      const lines = leftOf(subDoc, "FN 2");
      expect(lines).toContain("ATL: Oils burn.");
      expect(lines.filter((line) => line.includes("check the year"))).toEqual(["BTL part 1 of 1: Someone added this to the ATL in round 1: (check the year)"]);
    }
  });

  test("inside it, keep the whole line, and the draft's own text is there too", () => {
    const lines = leftOf(next(inAtl(() => "Oils often burn."), LAMPS, OILS, ICE).subDoc, "FN 2");
    expect(lines).toEqual(expect.arrayContaining(["ATL: Oils burn.", "BTL part 1 of 1: Someone changed this line in round 1: FN 2 ATL  Oils often burn."]));
  });

  test("a highlight on them goes back on the same words", () => {
    const highlighted = '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">burn.</w:t></w:r>';
    const before = editRow(round1(), 2, (row) => row.replace(t("Oils burn."), () => t("Oils ") + highlighted));
    let { subDoc } = next(before, LAMPS, ICE, OILS);
    expect(readBack(subDoc, { showFormatting: true })[2]!.fields.ATL).toEqual(["Oils {highlight=yellow:burn.}"]);
    ({ subDoc } = next(subDoc, LAMPS, "Most oils will burn. | Moss, Tar 7 (1805)."));
    expect(readBack(subDoc, { showFormatting: true })[1]!.fields.ATL).toEqual(["Most oils will {highlight=yellow:burn.}"]);
    ({ subDoc } = next(subDoc, LAMPS, "Most oils dry. | Moss, Tar 7 (1805)."));
    expect(readBack(subDoc, { showFormatting: true })[1]!.fields.ATL).toEqual(["Most oils dry."]);
  });
});

test.describe("what people put outside the rows", () => {
  const entry = (subDoc: Uint8Array, heading: string) => readBack(subDoc, { hasSourcing: true }).find((one) => one.heading.startsWith(heading))!;

  test("stays in its entry, above or below the rows", () => {
    const before = editEntries(round1(), (xml) =>
      xml
        .replace(/(<w:pStyle w:val="Heading2"\/>.*?<\/w:p>)/s, (all) => all + p(t("above FN 1")))
        .replace(/(<\/w:tbl>)(?=<w:p><w:pPr><w:pStyle w:val="Heading2"\/>)/, (end) => end + p(t("below FN 1")))
        .replace(/(FN 2<\/w:t><\/w:r>)/, (all) => all + t(" same as FN 1")),
    );
    const { subDoc, warnings } = next(before, ICE, OILS, LAMPS);
    expect(warnings).toEqual([]);
    expect(entry(subDoc, "FN 3 (was 1)")).toMatchObject({ above: ["above FN 1"], below: ["below FN 1"] });
    expect(entry(subDoc, "FN 2   ")).toMatchObject({ above: ["same as FN 1"], below: [] });
    expect(findDamage(subDoc)).toEqual([]);
  });

  test("in the index, goes to the entry on the same line, or in a part of its own", () => {
    const before = editBody(round1(), (xml) => {
      const at = xml.indexOf("All footnotes");
      const cell = xml.slice(0, at) + xml.slice(at).replace(/(>Oils burn\.<\/w:t><\/w:r>)(<\/w:p>)/, (_, words: string, end: string) => words + end + p(t("Ask Bo")));
      return cell.replace(/(<w:t xml:space="preserve">Needs attention this round<\/w:t><\/w:r><\/w:p>)/, (all) => all + p(t("Due on Friday")));
    });
    const { subDoc, warnings } = next(before, ICE, OILS, LAMPS);
    expect(entry(subDoc, "FN 2   ").above).toEqual(["Someone put this in the index in round 1: Ask Bo"]);
    expect(readWords(subDoc).slice(-3)).toEqual(["Unplaced", expect.stringContaining("Move each one to its entry"), "Due on Friday"]);
    expect(warnings).toEqual([expect.stringContaining("under “Unplaced” at the end")]);
    // It stays until someone moves it.
    expect(readWords(next(subDoc, ICE, LAMPS).subDoc).at(-1)).toBe("Due on Friday");
  });
});

test("tracked changes in a note are carried over as they look once they are accepted", () => {
  const ins = (runs: string) => `<w:ins w:id="90" w:author="Bo" w:date="2026-10-06T00:00:00Z">${runs}</w:ins>`;
  const del = (text: string) => `<w:del w:id="91" w:author="Bo" w:date="2026-10-06T00:00:00Z"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
  const before = editRow(round1(), 2, type("Notes", t("Page ") + del("4") + ins(t("5")), `<w:p><w:pPr><w:rPr><w:ins w:id="92" w:author="Bo"/></w:rPr></w:pPr>${ins(t("New line"))}</w:p>`));
  const { subDoc } = next(before, LAMPS, OILS, ICE);
  expect(sourcesOf(subDoc, "FN 2")[0]!.fields.Notes).toEqual(["Page 5", "New line"]);
  expect(findDamage(subDoc)).toEqual([]);
});

test("a style with the ID or name of one of the tool's doesn't replace it", () => {
  const own = '<w:style w:type="paragraph" w:styleId="ATL"><w:name w:val="Quote Block"/></w:style><w:style w:type="paragraph" w:styleId="Fld"><w:name w:val="ToFillIn2"/><w:basedOn w:val="ATL"/></w:style>';
  const styled1 = editPart(round1(), "word/styles.xml", (xml) => xml.replace('w:styleId="ATL"', 'w:styleId="ATL1"').replace("</w:styles>", `${own}</w:styles>`));
  const before = editRow(styled1, 2, type("Notes", t("Quoted:"), `<w:p><w:pPr><w:pStyle w:val="ATL"/></w:pPr>${t("words")}</w:p><w:p><w:pPr><w:pStyle w:val="Fld"/></w:pPr>${t("more")}</w:p>`));
  const { subDoc } = next(before, LAMPS, OILS, ICE);
  expect(findDamage(subDoc)).toEqual([]);
  const nameOf = (text: string) => {
    const id = new RegExp(`<w:pStyle w:val="([^"]*)"/></w:pPr>${t(text).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}`).exec(xmlOf(subDoc))![1];
    return new RegExp(`w:styleId="${id}"[^>]*><w:name w:val="([^"]*)"`).exec(xmlOf(subDoc, "word/styles.xml"))![1];
  };
  expect([nameOf("words"), nameOf("more")]).toEqual(["Quote Block", "ToFillIn2"]);
});

test("a file inside the sub doc keeps the files it needs itself", () => {
  const chart = '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:externalData r:id="rId1"/></c:chartSpace>';
  const withChart = addFiles(round1(), { rIdChart: { type: "chart", target: "charts/chart1.xml", contents: strToU8(chart), contentType: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml" } });
  const parts = unzipSync(withChart);
  parts["word/charts/_rels/chart1.xml.rels"] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/package" Target="../embeddings/book.xlsx"/></Relationships>`);
  parts["word/embeddings/book.xlsx"] = strToU8("a workbook");
  parts["[Content_Types].xml"] = strToU8(strFromU8(parts["[Content_Types].xml"]!).replace("</Types>", '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/></Types>'));
  const drawing = '<w:r><w:drawing><wp:inline><wp:extent cx="900" cy="900"/><wp:docPr id="1" name="Chart"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const { subDoc } = next(editRow(zipSync(parts), 2, prove(p(drawing))), LAMPS, OILS, ICE);
  expect(findDamage(subDoc)).toEqual([]);
  expect(Object.values(unzipSync(subDoc)).filter((bytes) => ["a workbook", chart].includes(strFromU8(bytes)))).toHaveLength(2);
});

/** What the tool writes in other words in every round, or on purpose not at all. */
const TOOLS_OWN = /^(?:(?:Old )?FN \d+(?: \(was \d+\))?(?: .*)?|Previous [AB]TL .*|.*Back to index.*|BTL part \d+ of \d+ .*|Full sentence .*|No proof yet\..*|pick a date|Unassigned: type a name)$/;

/** Makes the next round, with one more footnote first, one that is gone and one whose sentence changed. */
function nextOf(subDoc: Uint8Array) {
  const live = readSubDoc(subDoc).record.footnotes.filter(({ change }) => change?.label !== "Deleted");
  const kept = live.filter((_, i) => i !== 1).map(({ fullSentence, btl }, i) => [i === 2 ? `Now ${fullSentence}` : fullSentence, btl] as const);
  const all = [["A new line.", "New, Thing 1 (1808)."] as const, ...kept];
  return createSubDoc({ draft: buildDraft({ body: all.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(all.map(([, btl], i) => [i + 1, btl])) }), previousSubDoc: subDoc }).subDoc;
}

/** Real sub docs never leave this computer, so these only run where there are some. */
const LOCAL = "private/worked-in";
const files = ["tests/fixtures/worked-in.docx", ...(existsSync(LOCAL) ? readdirSync(LOCAL).filter((name) => /^[^~].*\.docx$/.test(name)).map((name) => `${LOCAL}/${name}`) : [])];
for (const file of files) {
  test(`every image and note in the previous sub doc is in the next two: ${file}`, () => {
    let before: Uint8Array = readFileSync(file);
    for (const round of [2, 3]) {
      const after = nextOf(before);
      const sorted = (subDoc: Uint8Array) => readPictures(subDoc).map((one) => JSON.stringify(one)).sort();
      expect(sorted(after), `the pictures in round ${round}`).toEqual(sorted(before));
      const words = readWords(after).join("\n");
      // Only the first copy of a guessed number is in the index. Someone's note could say the same thing.
      const previous = readWords(before);
      for (const row of readIndexTable(before, "All footnotes")) {
        const old = row[1]![0]!;
        if (old.startsWith("Maybe ") && previous.includes(old)) previous.splice(previous.indexOf(old), 1);
      }
      // The index has a new label and reason for each footnote in every round.
      const labels = new Set(readSubDoc(before).record.footnotes.flatMap(({ change }) => [change?.label, change?.reason]));
      const missing = previous.map((line) => line.replace(/^– |^pick a date /, "")).filter((line) => !TOOLS_OWN.test(line) && !labels.has(line as never) && !words.includes(line));
      expect(missing, `the words that round ${round} lost`).toEqual([]);
      expect(findDamage(after), `the damage in round ${round}`).toEqual([]);
      before = after;
    }
  });
}

test("a round 2 sub doc from version 0.9.0, which left sourcing out, is read right, and still says where the proof is", () => {
  const before = readFileSync("tests/fixtures/round-2-from-0.9.0.docx");
  const { rows, outsideRows } = readSubDoc(before);
  expect([outsideRows, rows.flatMap(({ otherText }) => otherText)]).toEqual([[], []]);
  const { subDoc, warnings } = next(before, LAMPS);
  expect(warnings).toEqual([expect.stringContaining("didn't record link destinations")]);
  expect(readBack(subDoc).flatMap(({ heading, sources }) => sources.map(({ proof }) => [heading.split("   ")[0], proof[0]]))).toEqual([
    ["FN 1 (was 2)", expect.stringMatching(/Look in the earlier sub docs first\./)],
    ["FN 1 (was 2)", expect.stringMatching(/Look in the earlier sub docs first\./)],
    ["Old FN 1", "This row had no screenshot when the footnote was deleted."],
    ["Old FN 2", expect.stringMatching(/they are in the earlier sub docs\.$/)],
  ]);
});

test.describe("edits to the text that the tool wrote", () => {
  const HARBOR = "Lamps glow. | Compare the harbor oil records with the guild wick ledger.";
  const withoutBookmarks = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  const partsOf = (subDoc: Uint8Array) => {
    const entry = readBack(subDoc, { hasSourcing: true }).find(({ fields }) => Object.values(fields).flat().includes("Lamps glow."))!;
    return entry.sources.map(({ fields }) => (fields["BTL part 1 of 1"] ?? Object.values(fields)[0]!).join(" / "));
  };
  const firstHalf = (row: string) => row.replace(/(BTL part 1 of 1.*?)Compare the harbor oil records with the guild wick ledger\./s, "$1Compare the harbor oil records");
  const secondHalf = (row: string) => row.replace(/(BTL part 1 of 1.*?)Compare the harbor oil records with the guild wick ledger\./s, "$1with the guild wick ledger.");

  test("a row that someone split by copying it stays split, in every round", () => {
    let subDoc = editRow(round1(HARBOR, ICE), 0, (row) => firstHalf(row) + withoutBookmarks(secondHalf(row)));
    for (const drafts of [[ICE, HARBOR], [WAX, ICE, HARBOR]]) {
      const round = next(subDoc, ...drafts);
      subDoc = round.subDoc;
      expect(round.warnings).toEqual([]);
      expect(partsOf(subDoc)).toEqual(["Compare the harbor oil records", "with the guild wick ledger."]);
      expect(sourcesOf(subDoc, `FN ${drafts.length} (was`).map(({ footnote }) => footnote)).toEqual([`FN ${drafts.length}`, `FN ${drafts.length}`]);
      expect(findDamage(subDoc)).toEqual([]);
    }
  });

  test("a row that someone split by typing the rest in a new row stays split", () => {
    const typed = `<w:tr><w:tc>${p(t("with the guild wick ledger."))}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
    const { subDoc } = next(editRow(round1(HARBOR, ICE), 0, (row) => firstHalf(row) + typed), ICE, HARBOR);
    expect(partsOf(subDoc)).toEqual(["Compare the harbor oil records", "with the guild wick ledger."]);
  });

  test("a row split in three stays split", () => {
    const LIST = "Lamps glow. | Compare the harbor oil records, the guild wick ledger, and the wax tariff rolls.";
    const only = (words: string) => (row: string) => row.replace(/(BTL part 1 of 1.*?)Compare the harbor[^<]*/s, `$1${words}`);
    const words = ["Compare the harbor oil records", "the guild wick ledger", "the wax tariff rolls."];
    const before = editRow(round1(LIST, ICE), 0, (row) => only(words[0]!)(row) + withoutBookmarks(only(words[1]!)(row)) + withoutBookmarks(only(words[2]!)(row)));
    expect(partsOf(next(before, ICE, LIST).subDoc)).toEqual(words);
  });

  test("a row below that only has some of the same words doesn't make it a split", () => {
    const note = `<w:tr><w:tc>${p(t("Work with Bo on the guild. He has a wick and the ledger."))}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
    const { subDoc } = next(editRow(round1(HARBOR, ICE), 0, (row) => firstHalf(row) + note), ICE, HARBOR);
    expect(partsOf(subDoc)[0]).toMatch(/^Compare the harbor oil records with the guild wick ledger\./);
  });

  test("a part that was shortened with the rest nowhere is whole again, and the shorter line is kept too", () => {
    const { subDoc } = next(editRow(round1(HARBOR, ICE), 0, firstHalf), ICE, HARBOR);
    expect(partsOf(subDoc)).toEqual(["Compare the harbor oil records with the guild wick ledger. / Someone changed this line in round 1: BTL part 1 of 1  Compare the harbor oil records"]);
  });

  const part = (edit: (text: string) => string) => (row: string) => row.replace(/(BTL part 1 of 1.*?)(<w:r><w:t xml:space="preserve">Moss, Tar 7 \(1805\)\.<\/w:t><\/w:r>)/s, (_, before: string, text: string) => before + edit(text));
  const roundOf = (edit: (row: string) => string, before = round1(), ...drafts: string[]) => next(editRow(before, 2, edit), ...(drafts.length > 0 ? drafts : [ICE, LAMPS, OILS])).subDoc;

  test("a web link on the draft's words is kept", () => {
    const linked = addFiles(round1(), { rIdWeb: { type: "hyperlink", target: "https://example.org/scan" } });
    for (const more of ["", t(" and a note")]) {
      const subDoc = roundOf(part((text) => `<w:hyperlink r:id="rIdWeb">${text}</w:hyperlink>${more}`), linked);
      expect(xmlOf(subDoc, "word/_rels/document.xml.rels")).toContain("https://example.org/scan");
      expect(readWords(subDoc)).toContain("Someone added this link to the BTL part in round 1: Moss, Tar 7 (1805).");
      expect(findDamage(subDoc)).toEqual([]);
    }
  });

  test("a note after a line break on the ATL's line stays when the previous ATL changes", () => {
    const second = roundOf((row) => row.replace(t("Oils burn."), (text) => `${text}<w:r><w:br/></w:r>${t("check the year")}`), round1(), LAMPS, "Most oils burn. | Moss, Tar 7 (1805).");
    const third = next(second, LAMPS, "Most oils burn brightly. | Moss, Tar 7 (1805).").subDoc;
    for (const subDoc of [second, third]) {
      const words = readWords(subDoc);
      expect(words).toContain("Someone added this to the ATL in round 1: check the year");
      expect(words.filter((line) => /^FN 2 ATL/.test(line))).toHaveLength(1);
      expect(words.filter((line) => line.includes("Oils burn."))).toEqual(subDoc === second ? ["Previous ATL Oils burn."] : []);
      expect(words.filter((line) => line.startsWith("Previous ATL "))).toEqual([subDoc === second ? "Previous ATL Oils burn." : "Previous ATL Most oils burn."]);
    }
  });

  test("a correction is kept even if it only repeats or takes away a character", () => {
    const TAR = "Oils burn. | Moss, Tar 10 (1805).";
    for (const page of ["100", "1", "12"]) {
      const subDoc = roundOf((row) => row.replace(/(BTL part 1 of 1.*?)Tar 10 /s, `$1Tar ${page} `), round1(LAMPS, TAR), ICE, LAMPS, TAR);
      expect(readWords(subDoc)).toContain(`Someone changed this line in round 1: BTL part 1 of 1 Moss, Tar ${page} (1805).`);
    }
  });

  test("a highlight stays when something was typed on the same line", () => {
    const subDoc = roundOf(part(() => `${t("Moss, Tar ")}${styled('<w:highlight w:val="yellow"/>', "7")}${t(" (1805).")}${t(" check pin")}`));
    expect(sourcesOf(subDoc, "FN 3 (was 2)")[0]!.fields["BTL part 1 of 1"]).toEqual(["Moss, Tar 7 (1805).", "Someone added this to the BTL part in round 1: check pin"]);
    expect(xmlOf(subDoc)).toMatch(/<w:highlight w:val="yellow"\/><\/w:rPr><w:t xml:space="preserve">7</);
  });
});

test("an entry that someone copied stays with its own footnote, below its rows", () => {
  const before = editEntries(round1(), (xml) => {
    const [entry] = /^.*?<\/w:tbl>(?=<w:p><w:pPr><w:pStyle w:val="Heading2"\/>)/s.exec(xml)!;
    const copy = entry.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "").replaceAll("Ana Lark", "Dana Reed");
    return xml.replace(/(?=<w:sectPr)/, () => copy);
  });
  const { subDoc } = next(before, ICE, OILS, LAMPS);
  expect(sourcesOf(subDoc, "FN 2   ").map(({ footnote }) => footnote)).toEqual(["FN 2"]);
  expect(sourcesOf(subDoc, "FN 3 (was 1)").map(({ footnote, signOffs }) => [footnote, signOffs[0]!.who])).toEqual(["Ana Lark", "Ana Lark", "Dana Reed", "Dana Reed"].map((who) => ["FN 3", who]));
  expect(findDamage(subDoc)).toEqual([]);
});

test("a link that someone made to an entry's heading goes to where that entry is now", () => {
  const before = editRow(
    editEntries(round1(), (xml) => xml.replace(/(<w:r><w:t[^>]*>FN 2<\/w:t><\/w:r>)/, '<w:bookmarkStart w:id="900" w:name="_FN_2"/>$1<w:bookmarkEnd w:id="900"/>')),
    0,
    type("Notes", `<w:hyperlink w:anchor="_FN_2">${t("same case")}</w:hyperlink>`),
  );
  const { subDoc } = next(before, OILS, ICE, LAMPS);
  expect(findDamage(subDoc)).toEqual([]);
  const { fields } = readBack(subDoc, { showLinks: true })[2]!;
  expect(fields.Notes).toEqual([expect.stringMatching(/^\[same case → FN 1 \(was 2\)/)]);
});

test("a source whose row is gone says where its proof may be", () => {
  const { subDoc, warnings } = next(editRow(round1(), 1, () => ""), LAMPS, OILS, ICE);
  expect(warnings).toEqual([expect.stringMatching(/^The rows of these sources are gone: FN 1 \(BTL part 2 of 2\)\. /)]);
  expect(sourcesOf(subDoc, "FN 1")[1]!.proof).toEqual([expect.stringMatching(/^The tool couldn't find this source's own row in the earlier sub doc\./)]);
});

test.describe("a copied row that someone edited", () => {
  const withoutBookmarks = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  const partWith = (words: (text: string) => string) => (row: string) => row.replace(/(BTL part 1 of 1.*?)(<w:r><w:t xml:space="preserve">Moss, Tar 7 \(1805\)\.<\/w:t><\/w:r>)/s, (_, before: string, text: string) => before + words(text));
  const edits: Record<string, (row: string) => string> = {
    "a note after its part of the BTL": partWith((text) => text + t(" second scan")),
    "its part of the BTL in other words": partWith(() => t("The ledger, page 4")),
    "nothing left of its part of the BTL": partWith(() => ""),
    "a note after its ATL": (row) => row.replace(t("Oils burn."), (text) => text + t(" (check)")),
    "its ATL in other words": (row) => row.replace(t("Oils burn."), t("Oil burns.")),
  };
  for (const [name, edit] of Object.entries(edits)) {
    test(`shows its footnote's current text in every round: ${name}`, () => {
      const second = next(editRow(round1(), 2, (row) => row + edit(withoutBookmarks(row))), ICE, LAMPS, OILS).subDoc;
      // The same edit again, now that the row has no marker of its own.
      const third = next(editRow(second, 4, edit), ICE, LAMPS, OILS).subDoc;
      const fourth = next(third, WAX, ICE, LAMPS, "Oils never burn. | Moss, Tar 7 (1805).").subDoc;
      for (const [subDoc, footnote, atl] of [[second, "FN 3", "Oils burn."], [third, "FN 3", "Oils burn."], [fourth, "FN 4", "Oils never burn."]] as const) {
        const sources = sourcesOf(subDoc, footnote);
        expect(sources.map((source) => source.footnote)).toEqual([footnote, footnote]);
        expect(sources.map(({ fields }) => fields.ATL![0])).toEqual([atl, atl]);
        expect(sources.map(({ fields }) => fields["BTL part 1 of 1"]![0])).toEqual(["Moss, Tar 7 (1805).", "Moss, Tar 7 (1805)."]);
        expect(readWords(subDoc).filter((line) => /^FN \d+ ATL/.test(line) && line.includes("Oil") && !line.includes(atl))).toEqual([]);
      }
    });
  }

  test("asks for new sign-offs when the footnote it shows changed, whichever entry it is in", () => {
    let copy = "";
    const noted = editRow(round1(), 2, (row) => {
      copy = withoutBookmarks(sign("Di Reed", "Oct 6, 2026")(row));
      return type("Notes", t("Copied"))(row);
    });
    const { subDoc } = next(editRow(noted, 1, (row) => row + copy), LAMPS, "Most oils never burn. | Moss, Tar 7 (1805).");
    const row = sourcesOf(subDoc, "FN 1").at(-1)!;
    expect(row.fields.ATL).toEqual(["Most oils never burn."]);
    expect(row.signOffs.map(({ round, job, date }) => `${round} ${job} ${date}`)).toEqual(["1 CC Oct 6, 2026", "1 QC Oct 6, 2026", expect.stringMatching(/^2 CC/), expect.stringMatching(/^2 QC/)]);
  });
});

test.describe("other ways to split a row", () => {
  const HARBOR = "Lamps glow. | Compare the harbor oil records with the guild wick ledger.";
  const LIST_OF_3 = "Lamps glow. | Compare the harbor oil records, the guild wick ledger, and the wax tariff rolls.";
  const [ONE, TWO, THREE] = ["Compare the harbor oil records", "the guild wick ledger", "the wax tariff rolls."] as const;
  const only = (words: string) => (row: string) => row.replace(/(BTL part 1 of 1.*?)Compare the harbor[^<]*/s, `$1${words}`);
  const copy = (words: string) => (row: string) => only(words)(row).replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  const typed = (words: string) => () => `<w:tr><w:tc>${p(t(words))}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
  const partsOf = (subDoc: Uint8Array, number: number) => sourcesOf(subDoc, `FN ${number} (was`).map(({ fields }) => (fields["BTL part 1 of 1"] ?? Object.values(fields)[0]!).join(" / "));

  const ways: [string, string, ((row: string) => string)[], string[]][] = [
    ["with the copy above the first row", HARBOR, [copy(ONE), only("with the guild wick ledger.")], [ONE, "with the guild wick ledger."]],
    ["with a period typed at the end of the first half", HARBOR, [only(`${ONE}.`), copy("with the guild wick ledger.")], [`${ONE}.`, "with the guild wick ledger."]],
    ["with a capital typed at the start of the second half", HARBOR, [only(ONE), copy("With the guild wick ledger.")], [ONE, "With the guild wick ledger."]],
    ["in three, in another order", LIST_OF_3, [only(ONE), copy(THREE), copy(TWO)], [ONE, THREE, TWO]],
    ["in three, one of them typed", LIST_OF_3, [only(ONE), copy(TWO), typed(THREE)], [ONE, TWO, THREE]],
  ];
  for (const [name, footnote, rows, parts] of ways) {
    test(`it stays split ${name}`, () => {
      const second = next(editRow(round1(footnote, ICE), 0, (row) => rows.map((make) => make(row)).join("")), ICE, footnote).subDoc;
      expect(partsOf(second, 2)).toEqual(parts);
      expect(partsOf(next(second, WAX, ICE, footnote).subDoc, 3)).toEqual(parts);
    });
  }

  test("a row that still has the whole part doesn't show that a shorter one is from a split, so nobody's correction looks like the draft's text", () => {
    const whole = HARBOR.split(" | ")[1]!;
    const changed = `${whole} / Someone changed this line in round 1: BTL part 1 of 1  ${ONE}`;
    const keep = (row: string) => row;
    for (const [rows, parts] of [[[only(ONE), copy(whole)], [changed, whole]], [[keep, copy(ONE)], [whole, changed]]] as const) {
      const second = next(editRow(round1(HARBOR, ICE), 0, (row) => rows.map((make) => make(row)).join("")), ICE, HARBOR).subDoc;
      expect(partsOf(second, 2)).toEqual(parts);
      expect(partsOf(next(second, WAX, ICE, HARBOR).subDoc, 3)).toEqual(parts);
    }
  });

  test("it stays split when the first row was left whole and two copies have the halves, or was deleted", () => {
    const halves = [copy(ONE), copy("with the guild wick ledger.")];
    for (const first of [(row: string) => row, () => ""]) {
      const { subDoc } = next(editRow(round1(HARBOR, ICE), 0, (row) => [first, ...halves].map((make) => make(row)).join("")), ICE, HARBOR);
      expect(partsOf(subDoc, 2).sort()).toEqual([HARBOR.split(" | ")[1], ONE, "with the guild wick ledger."].sort());
    }
  });

  test("it stays split between two paragraphs", () => {
    const draft = (sentence: string) => buildDraft({ body: p(t(sentence), fn(1)) + p(t("Ice cracks."), fn(2)), footnotes: { 1: p("<w:r><w:footnoteRef/></w:r>", t(" Compare harbor records")) + p(t("with guild ledgers.")), 2: "Hale, Ice 9 (1807)." } });
    const first = createSubDoc({ draft: draft("Lamps glow.") }).subDoc;
    const withoutLast = (row: string) => {
      const start = row.lastIndexOf("<w:p>", row.lastIndexOf("with guild ledgers."));
      return row.slice(0, start) + row.slice(row.indexOf("</w:p>", start) + "</w:p>".length);
    };
    const secondOnly = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "").replace(/(BTL part 1 of 1.*?)Compare harbor records/s, "$1");
    let subDoc = editRow(first, 0, (row) => withoutLast(row) + secondOnly(row));
    for (const sentence of ["Lamps never glow.", "Lamps hardly glow."]) {
      subDoc = createSubDoc({ draft: draft(sentence), previousSubDoc: subDoc }).subDoc;
      expect(readBack(subDoc, { hasSourcing: true })[0]!.sources.map(({ fields }) => fields["BTL part 1 of 1"])).toEqual([["Compare harbor records"], ["with guild ledgers."]]);
    }
  });
});

test("a deleted row doesn't say that it had no screenshot when there is one beside its notes or in its sign-offs", () => {
  const line = `<w:tr>${["1", "CC (2nd)", "Dana"].map((words) => `<w:tc>${p(t(words))}</w:tc>`).join("")}<w:tc>${p(picture("rIdShot1", 914400, 457200))}</w:tc></w:tr>`;
  const inSignOffs = (row: string) => row.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, (all) => all + line);
  for (const edit of [type("Notes", picture("rIdShot1", 914400, 457200)), inSignOffs]) {
    const second = next(editRow(screenshots(round1(), 1), 2, edit), LAMPS, ICE).subDoc;
    for (const subDoc of [second, next(second, LAMPS, ICE).subDoc]) {
      expect(readPictures(subDoc)).toHaveLength(1);
      expect(sourcesOf(subDoc, "Old FN 2")[0]!.proof.filter(Boolean)).toEqual([]);
    }
  }
});

test("a mark isn't put on part of another word or number", () => {
  const cases: [string, string, string, string][] = [
    ["In 7 states lamps glow.", "7", "In 17 states lamps glow.", "In 7.5 states lamps glow."],
    ["It is not legal.", "not", "It is nothing legal.", "It is a knot legal."],
  ];
  for (const [sentence, words, ...changed] of cases) {
    const [before, after] = sentence.split(words) as [string, string];
    const marked = editRow(round1(`${sentence} | Moss, Tar 7 (1805).`, ICE), 0, (row) => row.replace(t(sentence), t(before) + styled('<w:highlight w:val="green"/>', words) + t(after)));
    for (const one of changed) expect(xmlOf(next(marked, `${one} | Moss, Tar 7 (1805).`, ICE).subDoc)).not.toContain('w:val="green"');
    expect(xmlOf(next(marked, `Now ${sentence} | Moss, Tar 7 (1805).`, ICE).subDoc)).toMatch(new RegExp(`<w:highlight w:val="green"/></w:rPr><w:t xml:space="preserve">${words}<`));
  }
});

test("a row that someone added for a remark doesn't ask for a screenshot", () => {
  const remark = `<w:tr><w:tc>${p(t("Ask the library first"))}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
  expect(sourcesOf(next(editRow(round1(), 2, (row) => row + remark), ICE, LAMPS, OILS).subDoc, "FN 3")[1]!.proof.filter(Boolean)).toEqual([]);
});

test("a date that someone struck out doesn't count as done", () => {
  const struck = (row: string) => sign("Di Reed", "Oct 6, 2026")(row).replaceAll(t("Oct 6, 2026"), styled("<w:strike/>", "Oct 6, 2026"));
  const { subDoc } = next(editRow(round1(), 2, struck), ICE, LAMPS, OILS);
  expect(sourcesOf(subDoc, "FN 3")[0]!.signOffs.map(({ date }) => date)).toEqual(["Oct 6, 2026 (struck out)", "Oct 6, 2026 (struck out)"]);
});

test("the lead is told that words in a page header aren't carried over", () => {
  const header = `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${p(t("QC due Friday"))}</w:hdr>`;
  const before = addFiles(round1(), { rIdTop: { type: "header", target: "header1.xml", contents: strToU8(header), contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml" } });
  const { warnings } = next(editBody(before, (xml) => xml.replace("<w:sectPr>", '<w:sectPr><w:headerReference w:type="default" r:id="rIdTop"/>')), ICE, LAMPS, OILS);
  expect(warnings).toEqual(["Words in the header or footer of the round 1 sub doc's pages aren't carried over: “QC due Friday”."]);
});

test("lists from a sub doc in Word's Strict format get the names that the new file uses", () => {
  const strict = NUMBERING.replace("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://purl.oclc.org/ooxml/wordprocessingml/main");
  const files = addFiles(round1(), {
    rIdList: { type: "numbering", target: "numbering.xml", contents: strToU8(strict), contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml" },
  });
  expect(xmlOf(next(editRow(files, 0, type("Notes", t("Two"), LIST("One"))), ICE, LAMPS, OILS).subDoc, "word/numbering.xml")).toBe(NUMBERING);
});

test.describe("a corrected line or a retyped copy isn't taken for the tool's text", () => {
  const PART = "BTL part 1 of 1";
  const withoutBookmarks = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  /** Replaces the last place with some words, which is in the part of the BTL. */
  const last = (from: string, to: string) => (row: string) => {
    const at = row.lastIndexOf(from);
    expect(at).toBeGreaterThan(0);
    return row.slice(0, at) + to + row.slice(at + from.length);
  };
  const changed = (line: string) => `Someone changed this line in round 1: ${line}`;
  const SEE = "Oils burn. | see Moss, Tar 7 (1805).";
  const TEXT = "see Moss, Tar 7 (1805).";

  for (const typed of ["See Moss, Tar 7 (1805).", "see Moss, Tar 7 (1805);", "see Moss, Tar 7 (1805)", "See Moss, Tar 7 (1805);"]) {
    const rows: [string, (row: string) => string, string[][]][] = [
      ["alone", last(TEXT, typed), [[TEXT, changed(`${PART}  ${typed}`)]]],
      ["above a whole copy", (row) => last(TEXT, typed)(row) + withoutBookmarks(row), [[TEXT, changed(`${PART}  ${typed}`)], [TEXT]]],
      ["in a copy", (row) => row + withoutBookmarks(last(TEXT, typed)(row)), [[TEXT], [TEXT, changed(`${PART}  ${typed}`)]]],
    ];
    for (const [where, edit, expected] of rows) {
      test(`a correction to “${typed}” is kept below the draft's text in every round: ${where}`, () => {
        const second = next(editRow(round1(LAMPS, SEE), 2, edit), LAMPS, SEE, ICE).subDoc;
        for (const subDoc of [second, next(second, LAMPS, SEE).subDoc]) expect(sourcesOf(subDoc, "FN 2").map(({ fields }) => fields[PART])).toEqual(expected);
      });
    }
  }

  test("a half that is in two rows, with the rest in none, isn't a split", () => {
    const HARBOR = "Compare the harbor oil records with the guild wick ledger.";
    const half = last(HARBOR, "Compare the harbor oil records");
    const { subDoc } = next(editRow(round1(`Lamps glow. | ${HARBOR}`, ICE), 0, (row) => half(row) + withoutBookmarks(half(row))), ICE, `Lamps glow. | ${HARBOR}`);
    for (const { fields } of sourcesOf(subDoc, "FN 2 (was 1)")) expect(fields[PART]).toEqual([HARBOR, changed(`${PART}  Compare the harbor oil records`)]);
  });

  /** Puts a signed copy of FN 2's row at the end of FN 1's entry, with other words typed over it. */
  const template = (retype: (row: string) => string) => {
    let copy = "";
    const noted = editRow(round1(), 2, (row) => ((copy = withoutBookmarks(sign("Di Reed", "Oct 6, 2026")(retype(row)))), type("Notes", t("Copied"))(row)));
    return editRow(noted, 1, (row) => row + copy);
  };
  const jobs = (subDoc: Uint8Array) => sourcesOf(subDoc, "FN 1").at(-1)!.signOffs.map(({ round, job }) => `${round} ${job}`);
  const forFn1 = (part: string) => (row: string) => row.replace("FN 2 ATL", "FN 1 ATL").replaceAll("Oils burn.", "Lamps glow.").replace(PART, part).replaceAll("Moss, Tar 7 (1805).", "second scan");
  const LAMPS_2 = LAMPS.replace("Lamps glow.", "Lamps never glow.");

  test("a copy that was retyped for another footnote shows that one's text, and only what is certain", () => {
    const subDoc = next(template(forFn1(PART)), LAMPS_2, OILS).subDoc;
    const { fields } = sourcesOf(subDoc, "FN 1").at(-1)!;
    expect(fields.ATL).toEqual(["Lamps never glow."]);
    expect(Object.values(fields).flat()).toEqual(expect.arrayContaining([changed("BTL  second scan"), changed(`${PART}  second scan`)]));
    expect(Object.keys(fields)).not.toContain(PART);
    expect(Object.values(fields).flat().join()).not.toContain("Moss");
    expect(jobs(subDoc)).toEqual(["1 CC", "1 QC", "2 CC", "2 QC"]);
  });

  test("a copy that was retyped with the name of a part shows that part", () => {
    const { fields } = sourcesOf(next(template(forFn1("BTL part 2 of 2")), LAMPS_2, OILS).subDoc, "FN 1").at(-1)!;
    expect(fields["BTL part 2 of 2"]).toEqual(["Roe, Wicks 6 (1804).", changed("BTL  second scan"), changed("BTL part 2 of 2  second scan")]);
  });

  test("a copy whose names were left asks for new sign-offs when the footnote of its entry changed, or its own", () => {
    const before = template((row) => row.replaceAll("Moss, Tar 7 (1805).", "second scan"));
    for (const drafts of [[LAMPS_2, OILS], [LAMPS, "Oils never burn. | Moss, Tar 7 (1805)."]]) expect(jobs(next(before, ...drafts).subDoc)).toEqual(["1 CC", "1 QC", "2 CC", "2 QC"]);
    expect(jobs(next(before, LAMPS, OILS, ICE).subDoc)).toEqual(["1 CC", "1 QC"]);
  });

  test("a copy without an ATL still shows its own part of the BTL in later rounds", () => {
    let subDoc = template((row) => row.replace(/<w:p>(?:(?!<w:p>).)*?FN 2 ATL.*?<\/w:p>/s, ""));
    for (const drafts of [[LAMPS, OILS, ICE], [LAMPS, OILS]]) {
      subDoc = next(subDoc, ...drafts).subDoc;
      expect(sourcesOf(subDoc, "FN 1").at(-1)!.fields[PART]).toEqual(["Moss, Tar 7 (1805)."]);
    }
  });

  test("a line that starts with the name of a field, in a row that shows no source, isn't left looking like the tool's", () => {
    const before = template((row) => row.replace(/<w:p>(?:(?!<w:p>).)*?FN 2 ATL.*?<\/w:p>/s, "").replaceAll("Moss, Tar 7 (1805).", "second scan"));
    expect(readWords(next(before, LAMPS, OILS, ICE).subDoc)).toContain(changed(`${PART} second scan`));
  });

  test("two edited paragraphs of one part are both kept", () => {
    const draft = (sentence: string) => buildDraft({ body: p(t(sentence), fn(1)), footnotes: { 1: p("<w:r><w:footnoteRef/></w:r>", t(" Compare harbor records")) + p(t("with guild ledgers.")) } });
    const before = editRow(createSubDoc({ draft: draft("Lamps glow.") }).subDoc, 0, (row) => last("with guild ledgers.", "With guild ledgers;")(last("Compare harbor records", "Look at records")(row)));
    const words = readWords(createSubDoc({ draft: draft("Lamps never glow."), previousSubDoc: before }).subDoc).join("\n");
    for (const typed of ["Look at records", "With guild ledgers;"]) expect(words).toContain(typed);
  });
});

test("a returning footnote brings back its sourcing and history and asks for fresh checks in the index", () => {
  const worked = editRow(screenshots(round1(), 1), 0, both(sign("Di Reed", "Oct 6, 2026"), prove(p(picture("rIdShot1", 914400, 457200))), type("Notes", t("Page five"))));
  const absent = next(next(worked, OILS).subDoc, OILS);
  const back = next(absent.subDoc, OILS, LAMPS);
  expect(back).toMatchObject({ entryCount: 2, deletedEarlier: 0, labels: { New: 1, Unchanged: 1 } });
  const rows = sourcesOf(back.subDoc, "FN 2");
  expect(rows[0]!.fields.Notes).toEqual(["Page five"]);
  expect(readPictures(back.subDoc)).toEqual(readPictures(worked));
  expect(rows[0]!.signOffs.map(({ round, job, who, date }) => [round, job, who, date])).toEqual([
    ["1", "CC", "Di Reed", "Oct 6, 2026"], ["1", "QC", "Di Reed", "Oct 6, 2026"],
    ["4", "CC", NOBODY, "[pick a date]"], ["4", "QC", NOBODY, "[pick a date]"],
  ]);
  expect(readIndexTable(back.subDoc, "All footnotes")[1]![4]!.join()).toMatch(/Returned.*new CC and QC/);
  expect(readIndexTable(back.subDoc, "Needs attention this round").flat(2).join()).toContain("FN 2");
});

test("ten rounds keep each row once, including while deleted, and show only the latest comparison", () => {
  let previous = editRow(screenshots(round1(), 1), 1, both(sign("Di Reed", "Oct 6, 2026"), prove(p(picture("rIdShot1", 914400, 457200))), type("Notes", t("Page six")), type("Topic", t("Fuel"))));
  const pictures = readPictures(previous);
  const ids = (doc: Uint8Array) => readSubDoc(doc).record.footnotes.map(({ id, sources }) => [id, ...sources.map((one) => one.id)]).sort();
  const original = ids(previous);
  const edited = LAMPS.replace("Lamps", "Most lamps");
  for (let round = 2; round <= 10; round++) {
    const gone = round >= 4 && round <= 7;
    const result = next(previous, ...(gone ? [OILS] : [edited, OILS]));
    expect(result.round).toBe(round);
    const entries = readBack(result.subDoc, { hasSourcing: true });
    expect(entries).toHaveLength(2);
    const lamps = entries[gone ? 1 : 0]!;
    expect(lamps.section).toBe(gone ? "Deleted footnotes" : undefined);
    expect(lamps.heading).toContain(gone ? "Deleted" : round === 2 ? "Changed" : round === 8 ? "Returned" : "Unchanged");
    expect(lamps.fields["Previous ATL"]).toEqual(round === 2 ? ["Lamps glow."] : undefined);
    expect(lamps.sources).toHaveLength(2);
    const row = lamps.sources[1]!;
    expect(row.fields.Notes).toEqual(["Page six"]);
    expect(row.fields.Topic).toEqual(["Fuel"]);
    expect(row.signOffs.map(({ round, job }) => round + job)).toEqual(["1CC", "1QC", "2CC", "2QC"]);
    expect(ids(result.subDoc)).toEqual(original);
    const saved = readSubDoc(result.subDoc).record.footnotes[gone ? 1 : 0]!;
    expect(saved.sources.map(({ screenshots }) => screenshots.length)).toEqual([0, 1]);
    expect(readPictures(result.subDoc)).toEqual(pictures);
    if (!gone) expect(lamps.sources[0]!.proof).toEqual([NO_PROOF]);
    previous = result.subDoc;
  }
});

test("unchanged rounds keep the Word file within one percent of round two", () => {
  const worked = editRow(screenshots(round1(), 1), 1, both(sign("Di Reed", "Oct 6, 2026"), prove(p(picture("rIdShot1", 914400, 457200))), type("Notes", t("Page six"))));
  for (const draft of [[LAMPS, OILS], [OILS]]) {
    let previous = next(worked, ...draft).subDoc;
    const size = previous.byteLength;
    for (let round = 3; round <= 10; round++) {
      previous = next(previous, ...draft).subDoc;
      expect(previous.byteLength).toBeLessThanOrEqual(size * 1.01);
    }
  }
});

test("a page edit of an active citation can look exactly like an earlier deletion", () => {
  const old = "Lamps glow. | 17 Guild 12, 19.";
  const current = "Lamps glow. | 17 Guild 12, 20.";
  const worked = editRow(editRow(round1(old, current), 0, type("Notes", t("First copy"))), 1, type("Notes", t("Second copy")));
  const previousSubDoc = next(worked, current).subDoc;
  const back = next(previousSubDoc, old);
  const entries = readBack(back.subDoc, { hasSourcing: true });
  expect(back.labels.Unsure).toBe(1);
  expect(entries[0]!.heading).toContain("May be an edit or a returning footnote");
  expect(entries[0]!.heading).toContain("Deleted footnotes");
  expect(entries[0]!.fields["Previous BTL"]).toEqual(["17 Guild 12, 20."]);
  expect(entries[0]!.sources.map(({ fields }) => fields.Notes)).toEqual([[""], ["Second copy"]]);
  expect(entries).toHaveLength(2);
  expect(entries.filter(({ section }) => section).flatMap(({ fields }) => fields.Notes)).toContain("First copy");
  expect(entries.flatMap(({ sources }) => sources.flatMap(({ fields }) => fields.Notes)).filter((note) => note === "Second copy")).toHaveLength(1);
  const separate = createSubDoc({ draft: draftOf(old), previousSubDoc, choices: new Map([[0, "new"]]) });
  expect(separate.labels.New).toBe(1);
  expect(readBack(separate.subDoc, { hasSourcing: true }).filter(({ section }) => section).flatMap(({ fields }) => fields.Notes).sort()).toEqual(["First copy", "Second copy"]);
});

test("a return between identical active footnotes keeps both copies in order", () => {
  const first = round1(ICE, OILS, OILS, WAX, LAMPS);
  const worked = editRow(editRow(first, 1, type("Notes", t("First copy"))), 2, type("Notes", t("Second copy")));
  const back = next(next(worked, ICE, OILS, OILS, LAMPS).subDoc, ICE, OILS, WAX, OILS, LAMPS);
  expect(back.entryCount).toBe(5);
  const entries = readBack(back.subDoc, { hasSourcing: true });
  expect(entries[2]!.heading).toContain("Returned");
  expect([entries[1]!.fields.Notes, entries[3]!.fields.Notes]).toEqual([["First copy"], ["Second copy"]]);
});

test("a possible edit still competes with a return when another footnote got the suggestion", () => {
  const cite = (page: number) => `Lamps glow. | 17 Guild 12, ${page}.`;
  const worked = editRow(round1(cite(19), cite(20)), 0, type("Notes", t("First copy")));
  const back = next(next(worked, cite(20)).subDoc, cite(21), cite(19));
  const entries = readBack(back.subDoc, { hasSourcing: true });
  expect(entries[1]!.heading).toContain("May be an edit or a returning footnote");
  expect(entries[1]!.heading).toContain("Unsure");
  expect(entries.filter(({ section }) => section).flatMap(({ fields }) => fields.Notes)).toContain("First copy");
});

test("Id. after its own full citation returns with its sourcing", () => {
  for (const sentence of ["Lamps glow.", ""]) {
    const local = sentence + " | P. Wax, The Lamp 12 (1805). See id. at 19.";
    const worked = editRow(round1(local, OILS), 1, type("Notes", t("Check page nineteen")));
    const back = next(next(worked, OILS).subDoc, OILS, local);
    expect(back.entryCount).toBe(2);
    expect(sourcesOf(back.subDoc, "FN 2")[1]!.fields.Notes).toEqual(["Check page nineteen"]);
  }
});

test.describe("Word references in Notes", () => {
  const heading = (file: Uint8Array) => editEntries(file, (xml) =>
    xml.replace(/(<w:r><w:t[^>]*>FN 2<\/w:t><\/w:r>)/, '<w:bookmarkStart w:id="900" w:name="_Ref98765"/>$1<w:bookmarkEnd w:id="900"/>'));
  const field = (simple: boolean, code: string, result: string) => simple
    ? `<w:fldSimple w:instr="${code}">${result}</w:fldSimple>`
    : '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      `<w:r><w:instrText>${code.slice(0, 3)}</w:instrText></w:r><w:r><w:instrText>${code.slice(3)}</w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + result + '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

  for (const simple of [true, false]) {
    test(`an otherwise blank note or last line keeps a ${simple ? "simple" : "complex"} reference`, () => {
      const missing = field(simple, "PAGEREF Missing", "");
      const first = editRow(round1(WAX, OILS), 0, type("Notes", missing));
      const second = editRow(first, 1, type("Notes", t("Look"), p(missing)));
      const file = next(second, OILS, WAX).subDoc;
      for (const number of [1, 2]) expect(sourcesOf(file, `FN ${number}`)[0]!.fields.Notes!.at(-1)).toContain("[Check PAGEREF Missing");
    });
  }

  test("missing fields lose an enclosing hyperlink without breaking adjacent links", () => {
    const link = (runs: string) => `<w:hyperlink w:anchor="Missing">${runs}</w:hyperlink>`;
    const notes = link(t("before") + field(true, "REF Missing", t("cached")) + t("after")) + link(field(false, "PAGEREF Missing", t("7")));
    const file = next(editRow(round1(WAX, OILS), 0, type("Notes", notes)), WAX, OILS).subDoc;
    const xml = xmlOf(file);
    expect(xml).toContain(link(t("before")));
    expect(xml).toContain(link(t("after")));
    expect(xml.match(/w:anchor="Missing"/g)).toHaveLength(2);
    expect(sourcesOf(file, "FN 1")[0]!.fields.Notes).toEqual([expect.stringMatching(/beforecached \[Check REF Missing.*after7 \[Check PAGEREF Missing/)]);
  });

  test("a merged heading cannot redirect one entry to another", () => {
    const merged = editEntries(round1(WAX, OILS), (xml) => {
      const [one, two] = [...xml.matchAll(/<w:bookmarkStart w:id="([12])" w:name="Entry_[12]"\/>.*?<w:bookmarkEnd w:id="\1"\/>/gs)];
      return xml.replace(two![0], "").replace(one![0], one![0] + two![0]);
    });
    const file = next(editRow(merged, 0, type("Notes", field(true, "REF Entry_1", t("FN 1")))), OILS, WAX).subDoc;
    expect(xmlOf(file)).toContain("[Check REF Entry_1");
    expect(xmlOf(file)).not.toContain('w:instr="REF Entry_1"');
  });

  test("field data stays out of a missing field's plain text", () => {
    const notes = field(true, "REF Gone", "<w:fldData>AAAA</w:fldData>" + t("cached"));
    const file = next(editRow(round1(WAX, OILS), 0, type("Notes", notes)), WAX, OILS).subDoc;
    expect(xmlOf(file)).not.toContain("fldData");
    expect(sourcesOf(file, "FN 1")[0]!.fields.Notes).toEqual([expect.stringContaining("cached [Check REF Gone")]);
  });

  test("a multi-paragraph result keeps its field or warns after the last line", () => {
    const between = "</w:p><w:p>";
    const notes = field(false, "REF Entry_2", t("page") + between + t("2")) + field(false, "PAGEREF Missing", t("page") + between + t("3"));
    const file = next(editRow(round1(WAX, OILS), 0, type("Notes", notes)), OILS, WAX).subDoc;
    expect(xmlOf(file)).toContain(">REF Entry_1<");
    expect(sourcesOf(file, "FN 2")[0]!.fields.Notes!.at(-1)).toContain("3 [Check PAGEREF Missing");
  });

  test("a hyphen in the Word namespace prefix does not hide a field", () => {
    const notes = '<word-main:fldSimple xmlns:word-main="http://schemas.openxmlformats.org/wordprocessingml/2006/main" word-main:instr="REF Entry_2">' + t("FN 2") + '</word-main:fldSimple>';
    const file = next(editRow(round1(WAX, OILS), 0, type("Notes", notes)), OILS, WAX).subDoc;
    expect(xmlOf(file)).toContain(':instr="REF Entry_1"');
  });

  test("a bookmark starting in the preceding row still ends on its heading", () => {
    const before = editEntries(round1(WAX, OILS), (xml) => {
      const [start] = /<w:bookmarkStart w:id="2" w:name="Entry_2"\/>/.exec(xml)!;
      return xml.replace(start, "").replace("</w:p></w:tc>", start + "</w:p></w:tc>");
    });
    const file = next(editRow(before, 0, type("Notes", field(true, "REF Entry_2", t("FN 2")))), OILS, WAX).subDoc;
    expect(xmlOf(file)).toContain('w:instr="REF Entry_1"');
  });

  test("a hyperlink ending inside a missing field leaves the result unlinked", () => {
    const notes = '<w:hyperlink w:anchor="Gone">' + field(false, "REF Gone", t("cached") + "</w:hyperlink>");
    const file = next(editRow(round1(WAX, OILS), 0, type("Notes", notes)), WAX, OILS).subDoc;
    expect(xmlOf(file)).not.toContain('w:anchor="Gone"');
    expect(sourcesOf(file, "FN 1")[0]!.fields.Notes).toEqual([expect.stringContaining("cached [Check REF Gone")]);
  });

  test("a missing reference freezes nested fields in its result", () => {
    const notes = field(false, "REF Gone", field(true, "REF Entry_2", t("2"))) + field(true, "REF Gone", field(false, "REF Entry_2", t("2")));
    const file = next(editRow(round1(WAX, OILS), 0, type("Notes", notes)), OILS, WAX).subDoc;
    expect(xmlOf(file)).not.toMatch(/<w:(?:fldSimple|fldChar|instrText)/);
    expect(sourcesOf(file, "FN 2")[0]!.fields.Notes).toEqual([expect.stringMatching(/2 \[Check REF Gone.*2 \[Check REF Gone/)]);
  });

  test("a reversed selection on a heading cannot be identified reliably", () => {
    const before = editEntries(round1(WAX, OILS), (xml) => xml
      .replace(/(<w:r><w:t[^>]*>FN 2<\/w:t><\/w:r>)/, '<w:bookmarkEnd w:id="912"/>$1<w:bookmarkStart w:id="912" w:name="_Ref912"/>'));
    const file = next(editRow(before, 0, type("Notes", field(false, "REF _Ref912", t("cached")))), OILS, WAX).subDoc;
    expect(sourcesOf(file, "FN 2")[0]!.fields.Notes).toEqual([expect.stringContaining("cached [Check REF _Ref912")]);
  });

  test("a selection across headings cannot become a reference to just the last one", () => {
    const before = editEntries(round1(WAX, OILS), (xml) => xml
      .replace(/(<w:r><w:t[^>]*>FN 1<\/w:t><\/w:r>)/, '<w:bookmarkStart w:id="912" w:name="_Ref912"/>$1')
      .replace(/(<w:r><w:t[^>]*>FN 2<\/w:t><\/w:r>)/, '$1<w:bookmarkEnd w:id="912"/>'));
    const file = next(editRow(before, 0, type("Notes", field(true, "REF _Ref912", t("cached")))), OILS, WAX).subDoc;
    expect(sourcesOf(file, "FN 2")[0]!.fields.Notes).toEqual([expect.stringContaining("cached [Check REF _Ref912")]);
    expect(xmlOf(file)).not.toContain("<w:fldSimple");
  });
  test("a personal bookmark starting in another entry's row cannot narrow to the next heading", () => {
    const before = editEntries(round1(WAX, OILS), (xml) => xml
      .replace("</w:p></w:tc>", '<w:bookmarkStart w:id="912" w:name="_Ref912"/></w:p></w:tc>')
      .replace(/(<w:r><w:t[^>]*>FN 2<\/w:t><\/w:r>)/, '$1<w:bookmarkEnd w:id="912"/>'));
    const file = next(editRow(before, 0, type("Notes", field(false, "PAGEREF _Ref912", t("cached")))), OILS, WAX).subDoc;
    expect(sourcesOf(file, "FN 2")[0]!.fields.Notes).toEqual([expect.stringContaining("cached [Check PAGEREF _Ref912")]);
    expect(xmlOf(file)).not.toContain("<w:instrText");
  });

  test("a reference to words in another note keeps its own bookmark", () => {
    const marked = '<w:bookmarkStart w:id="981" w:name="Own"/>' + t("a source") + '<w:bookmarkEnd w:id="981"/>';
    const before = editRow(editRow(round1(WAX, OILS), 1, type("Notes", marked)), 0, type("Notes", field(true, "REF Own", t("a source"))));
    const file = next(before, OILS, WAX).subDoc;
    expect(xmlOf(file)).toContain('w:instr="REF Own"');
    expect(findDamage(file)).toEqual([]);
  });

  test("a bookmark shared by two headings is too uncertain to carry as a reference", () => {
    const before = editEntries(heading(round1(WAX, OILS)), (xml) =>
      xml.replace(/(<w:r><w:t[^>]*>FN 1<\/w:t><\/w:r>)/, '<w:bookmarkStart w:id="901" w:name="_REF98765"/>$1<w:bookmarkEnd w:id="901"/>'));
    const file = next(editRow(before, 0, type("Notes", field(false, 'ref &quot;_Ref98765&quot;', t("2")))), OILS, WAX).subDoc;
    expect(sourcesOf(file, "FN 2")[0]!.fields.Notes).toEqual([expect.stringContaining("2 [Check ref _Ref98765")]);
  });

  for (const kind of ["REF", "PAGEREF"]) for (const simple of [true, false]) {
    const form = simple ? "simple" : "complex";
    for (const name of ["Entry_3", "_Ref98765"]) {
      test(`${form} ${kind} warns beside missing ${name}, with or without a result`, () => {
        const code = `${kind} ${name} \\h`;
        const result = `<w:hyperlink w:anchor="${name}">${t("cached")}</w:hyperlink>`;
        const notes = field(simple, code, result) + t(" then ") + field(simple, code, "");
        const before = editRow(round1(WAX, OILS), 0, type("Notes", notes));
        const file = next(before, WAX, OILS, ICE).subDoc;
        const xml = xmlOf(file);
        expect(xml).not.toMatch(/<w:(?:fldSimple|fldChar|instrText)|<w:hyperlink [^>]*><w:r><w:t[^>]*>cached/);
        const warning = `[Check ${kind} ${name}. Could not find its bookmark.]`;
        expect(sourcesOf(file, "FN 1")[0]!.fields.Notes).toEqual([`cached ${warning} then  ${warning}`]);
        expect(findDamage(file)).toEqual([]);
      });
    }
    for (const name of ["Entry_2", "_Ref98765"]) {
      test(`${form} ${kind} to ${name} follows the heading`, () => {
        const code = (target: string) => ` ${kind} ${target} \\h `;
        const link = `<w:hyperlink w:anchor="${name}">${t("same case")}</w:hyperlink>`;
        const before = editRow(heading(round1(WAX, OILS)), 0, type("Notes", field(simple, code(name), t("2")) + link));
        for (const [file, target] of [[next(before, OILS, WAX).subDoc, "Entry_1"], [next(before, WAX, OILS).subDoc, "Entry_2"]] as const) {
          expect(findDamage(file)).toEqual([]);
          const xml = xmlOf(file);
          expect(xml).toContain(`w:name="${target}"`);
          expect(xml).toContain(`w:anchor="${target}">${t("same case")}`);
          const actual = simple ? /<w:fldSimple [^>]*w:instr="([^"]*)"/.exec(xml)?.[1]
            : [...xml.matchAll(/<w:instrText[^>]*>([^<]*)</g)].map((match) => match[1]).join("");
          expect(actual).toBe(code(target));
        }
      });
    }
  }
});
