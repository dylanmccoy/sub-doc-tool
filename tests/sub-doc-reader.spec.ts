import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { version } from "../package.json";
import { createSubDoc } from "../src/create-sub-doc";
import { readDraft } from "../src/draft-reader";
import { LeadError } from "../src/lead-error";
import { readSubDoc } from "../src/sub-doc-reader";
import type { Screenshot } from "../src/screenshots";
import type { EntrySource } from "../src/entry";
import { writeSubDoc } from "../src/sub-doc-writer";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editBody, editEntries, editPart } from "./support/edit-word";

const italic = (text: string) => t(text).replace("<w:r>", "<w:r><w:rPr><w:i/></w:rPr>");
/** FN 1 cites two sources, and FN 2 cites one. */
const draft = buildDraft({
  body: p(t("Lamps glow"), fn(1), t(" and dim.")) + p(t("Oils burn."), fn(2)),
  footnotes: { 1: p(italic("See"), t(" Doe, Oils 5 (1803); Roe, Wicks 6 (1804).")), 2: "Id." },
});

test("a new sub doc gives back everything a later round needs", () => {
  const { subDoc } = createSubDoc({
    draft,
    cc: [{ person: "Ana Lark", footnotes: "1" }],
    qc: [
      { person: "Ben Moss", footnotes: "1-2" },
      { person: "Cy Fenn", footnotes: "2" },
    ],
    showFullSentence: false,
    customFields: ["Topic"],
  });

  const see = { start: 0, end: 3, format: { italic: true } };
  expect(readSubDoc(subDoc).record).toEqual({
    format: 1,
    toolVersion: version,
    round: 1,
    settings: { showFullSentence: false, customFields: ["Topic"] },
    comments: [],
    footnotes: [
      {
        id: "f1",
        number: 1,
        atl: "Lamps glow",
        fullSentence: "Lamps glow and dim.",
        btl: "See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).",
        formats: { atl: [], fullSentence: [], btl: [see] },
        sources: [
          { id: "s1", text: "See Doe, Oils 5 (1803); ", formats: [see], cc: ["Ana Lark"], qc: ["Ben Moss"], screenshots: [] },
          { id: "s2", text: "Roe, Wicks 6 (1804).", formats: [], cc: ["Ana Lark"], qc: ["Ben Moss"], screenshots: [] },
        ],
      },
      {
        id: "f2",
        number: 2,
        atl: "Oils burn.",
        fullSentence: "Oils burn.",
        btl: "Id.",
        formats: { atl: [], fullSentence: [], btl: [] },
        sources: [{ id: "s3", text: "Id.", formats: [], cc: [], qc: ["Ben Moss", "Cy Fenn"], screenshots: [] }],
      },
    ],
  });
});

test("every footnote and source of a draft is stored as it was read, with an ID of its own", () => {
  const bytes = readFileSync("tests/fixtures/known-answer/round-1.docx");
  const { record, rows, outsideRows } = readSubDoc(createSubDoc({ draft: bytes }).subDoc);
  const withoutIds = record.footnotes.map(({ id, sources, ...rest }) => ({ ...rest, sources: sources.map(({ text, formats }) => ({ text, formats })) }));
  expect(withoutIds).toEqual(readDraft(bytes).footnotes.map(({ comments: _, ...rest }) => rest));
  const sourceIds = record.footnotes.flatMap(({ id, sources }) => sources.map((source) => ({ footnoteId: id, sourceId: source.id, isCopy: false })));
  expect(new Set(record.footnotes.map(({ id }) => id)).size).toBe(record.footnotes.length);
  expect(new Set(sourceIds.map(({ sourceId }) => sourceId)).size).toBe(sourceIds.length);
  expect(rows.map(({ markers }) => markers)).toEqual(sourceIds.map((ids) => [ids]));
  expect(rows.flatMap(({ otherText, notes }) => [...otherText, notes]).filter(Boolean)).toEqual([]);
  expect(outsideRows).toEqual([]);
});

test("characters that Word or XML could change are stored exactly", () => {
  // A no-break space, a line separator, an invisible joiner, an emoji, a control character, and XML's own characters.
  const odd = "a\u00a0b\u2028c\u200dd\u{1f3ee}e\u0085f <&> ]]> \"q\" \\u0041 'z'";
  const formats = { atl: [], fullSentence: [], btl: [] };
  const sources = [{ id: "s1", text: odd, formats: [] }];
  const entry = { id: "f1", number: 1, atl: odd, fullSentence: odd, btl: odd, formats, sources, cc: [odd], qc: [] };
  const { record } = readSubDoc(writeSubDoc([entry], { customFields: [odd] }));
  const { atl, fullSentence, btl, sources: stored } = record.footnotes[0]!;
  expect([atl, fullSentence, btl, stored[0]!.text, stored[0]!.cc[0], record.settings.customFields[0]]).toEqual(Array(6).fill(odd));
});

const NONE = { atl: [], fullSentence: [], btl: [] };
/** A footnote with one source for each text given. Its IDs are far from its number, because later rounds change numbers. */
const entry = (number: number, ...sources: string[]) => ({
  id: `f${number + 20}`,
  number,
  atl: `Lamp ${number} glows.`,
  fullSentence: `Lamp ${number} glows.`,
  btl: sources.join(""),
  formats: NONE,
  sources: sources.map((text, i): EntrySource => ({ id: `s${number * 10 + i}`, text, formats: [] })),
  cc: ["Ana Lark"],
  qc: [] as string[],
});
const ids = (footnote: number, source: number) => ({ footnoteId: `f${footnote + 20}`, sourceId: `s${source}` });

/** A made-up picture. Word isn't asked to show it, so any bytes do. */
const picture = (name: string): Screenshot => ({ bytes: strToU8(`picture ${name}`), type: "png", width: 914400, height: 457200 });
const sha256 = (bytes: Uint8Array) => createHash("sha256").update(bytes).digest("hex");

test("a fingerprint of each screenshot the tool puts in is stored with its source, and matches the screenshot in the row", () => {
  const [a, b, c] = ["a", "b", "c"].map(picture) as [Screenshot, Screenshot, Screenshot];
  const one = entry(1, "Doe 5; ", "Roe 6.");
  one.sources[0]!.screenshots = [a, b];
  const two = entry(2, "Id.");
  two.sources[0]!.screenshots = [c];
  const { record, rows } = readSubDoc(writeSubDoc([one, two]));

  const fingerprints = [[a, b], [], [c]].map((shots) => shots.map(({ bytes }) => sha256(bytes)));
  expect(record.footnotes.flatMap(({ sources }) => sources.map(({ screenshots }) => screenshots))).toEqual(fingerprints);
  expect(rows.map((row) => row.screenshots.map(({ fingerprint }) => fingerprint))).toEqual(fingerprints);
  expect(rows.map((row) => row.screenshots.map(({ bytes }) => bytes))).toEqual([[a.bytes, b.bytes], [], [c.bytes]]);
  expect(rows.map((row) => row.markers)).toEqual([[1, 10], [1, 11], [2, 20]].map(([f, s]) => [{ ...ids(f!, s!), isCopy: false }]));
});

test("Word is told not to compress screenshots when it saves, since that would change their fingerprints", () => {
  const settings = strFromU8(unzipSync(writeSubDoc([entry(1, "Id.")]))["word/settings.xml"]!);
  expect(settings).toContain("</w:compat><w:doNotAutoCompressPictures/>");
});

test.describe("what people add to a row", () => {
  const signOff = (job: string, name: string, date = "", storedDate?: string) => ({ round: "1", job, name, date, ...(storedDate && { storedDate }) });
  const UNTOUCHED = {
    heading: "FN 1",
    markers: [{ ...ids(1, 10), isCopy: false }],
    signOffs: [signOff("CC", "Ana Lark"), signOff("QC", "")],
    customFields: [{ name: "Topic", text: "" }],
    notes: "",
    otherText: [] as string[],
    screenshots: [] as unknown[],
    linkedPictures: [] as string[],
  };
  const written = () => writeSubDoc([{ ...entry(1, "Id."), fullSentence: "Lamp 1 glows and dims.", btl: "First.\nSecond." }], { customFields: ["Topic"] });

  /** The end of the line where a field is filled in. */
  const blank = (name: string) => `>${name}</w:t></w:r><w:r><w:t xml:space="preserve">  </w:t></w:r></w:p>`;
  const typeIn = (name: string, ...more: string[]) => (xml: string) =>
    xml.replace(blank(name), blank(name).replace(/<\/w:p>$/, () => `${more.join("")}</w:p>`));
  const NOTES_GAP = '>Notes</w:t></w:r><w:r><w:t xml:space="preserve">  <';
  const PROOF = /<w:p><w:pPr><w:pStyle w:val="NoProof"\/><\/w:pPr>.*?<\/w:p>/;
  const datePrompt = '<w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t xml:space="preserve">pick a date</w:t></w:r>';
  const date = (attribute: string, content: string) => (xml: string) =>
    xml.replace("<w:showingPlcHdr/><w:date>", `<w:date${attribute}>`).replace(datePrompt, content);
  const ins = (content: string) => `<w:ins w:id="90" w:author="Ana">${content}</w:ins>`;
  const del = (text: string) => `<w:del w:id="91" w:author="Ana"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
  const textBox = (text: string) =>
    `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><w:txbxContent>${p(t(text))}</w:txbxContent></wp:anchor></w:drawing></mc:Choice>` +
    `<mc:Fallback><w:pict><w:txbxContent>${p(t(text))}</w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;

  const cases: [name: string, edit: (xml: string) => string, expected: Partial<typeof UNTOUCHED>][] = [
    ["a note", typeIn("Notes", t("See p. 4.")), { notes: "See p. 4." }],
    ["a note of several lines", typeIn("Notes", t("One."), "</w:p><w:p>", t("Two."), "<w:r><w:br/></w:r>", t("Three.")), { notes: "One.\nTwo.\nThree." }],
    ["a note typed on the line below its name", typeIn("Notes", "</w:p><w:p>", t("Below.")), { notes: "Below." }],
    ["a note after its gap became a no-break space", (xml) => typeIn("Notes", t("Kept."))(xml).replace('>Notes</w:t></w:r><w:r><w:t xml:space="preserve">  <', '>Notes</w:t></w:r><w:r><w:t>\u00a0 <'), { notes: "Kept." }],
    ["a note in a table", typeIn("Notes", "</w:p><w:tbl><w:tr><w:tc>", p(t("A1")), "</w:tc><w:tc>", p(t("B1")), "</w:tc></w:tr></w:tbl><w:p>"), { notes: "A1\nB1" }],
    ["a note with the same words as a prompt", typeIn("Notes", t("We should pick a date for this.")), { notes: "We should pick a date for this." }],
    ["a note that starts with the name of a field", typeIn("Notes", t("x"), "</w:p><w:p>", t("Topic  is wide")), { notes: "x\nTopic  is wide" }],
    ["a note typed with Track Changes on", typeIn("Notes", ins(t("New.")), del("Old.")), { notes: "New." }],
    ["a custom field", typeIn("Topic", t("Taxes")), { customFields: [{ name: "Topic", text: "Taxes" }] }],
    ["a name in place of another", (xml) => xml.replace(">Ana Lark<", ">Di Reed<"), { signOffs: [signOff("CC", "Di Reed"), signOff("QC", "")] }],
    ["a name in several runs", (xml) => xml.replace('<w:t xml:space="preserve">Ana Lark</w:t></w:r>', '<w:t xml:space="preserve">Ana </w:t></w:r><w:r><w:t>Reed</w:t></w:r>'), { signOffs: [signOff("CC", "Ana Reed"), signOff("QC", "")] }],
    ["a name that was cleared, so Word shows its own prompt", (xml) => xml.replace(">Ana Lark<", ">Click or tap here to enter text.<"), { signOffs: [signOff("CC", ""), signOff("QC", "")] }],
    ["a name typed beside the prompt", (xml) => xml.replace("Unassigned: type a name</w:t></w:r></w:sdtContent></w:sdt>", (all) => all + t(" Di Reed")), { signOffs: [signOff("CC", "Ana Lark"), signOff("QC", "Di Reed")] }],
    ["a picked date", date(' w:fullDate="2026-10-06T00:00:00Z"', t("Oct 6, 2026")), { signOffs: [signOff("CC", "Ana Lark", "Oct 6, 2026", "2026-10-06"), signOff("QC", "")] }],
    ["a typed date that Word didn't store", date("", t("Oct 9")), { signOffs: [signOff("CC", "Ana Lark", "Oct 9"), signOff("QC", "")] }],
    ["a date that was cleared after it was picked", date(' w:fullDate="2026-10-06T00:00:00Z"', t("Click or tap to enter a date.")), {}],
    ["words beside the screenshot", (xml) => xml.replace(PROOF, (all) => all + p(t("Page 4 is cut off."))), { otherText: ["Page 4 is cut off."] }],
    ["words after the line that asks for a screenshot", (xml) => xml.replace("over this line.<", "over this line. Not online.<"), { otherText: ["Not online."] }],
    ["words between the tool's fields", (xml) => xml.replace("Second.</w:t></w:r></w:p>", (all) => all + p(t("Check this."))), { otherText: ["Check this."] }],
    ["an edit to the visible BTL", (xml) => xml.replace(">First.<", ">First edition.<"), { otherText: ["BTL  First edition."] }],
    ["a text box over the screenshot", (xml) => xml.replace(PROOF, p(textBox("Look here."))), { otherText: ["Look here."] }],
    ["a line added to the sign-offs that isn't one", (xml) => xml.replace(">QC</w:t>", ">CC and QC</w:t>"), { signOffs: [signOff("CC", "Ana Lark")], otherText: ["1", "CC and QC"] }],
    ["a picture that Word shows from a website", (xml) => xml.replace(PROOF, p('<w:r><w:drawing><wp:inline><a:blip r:link="rIdWeb"/></wp:inline></w:drawing></w:r>')), { linkedPictures: ["https://example.com/a.png"] }],
    ["an arrow or ink drawn over the screenshot", (xml) => xml.replace(PROOF, p("<w:r><w:drawing><wp:anchor><a:graphic/></wp:anchor></w:drawing></w:r>")), { otherText: ["[drawing]"] }],
    ["a footnote in a note", typeIn("Notes", t("See this."), fn(4)), { notes: "See this.", otherText: ["Made-up pin cite."] }],
    ["a picture in a footnote in a note", typeIn("Notes", t("See this."), fn(5)), { notes: "See this.", otherText: ["[image]"] }],
    ["a custom field below a date whose cell had its end deleted with Track Changes on", (xml) => typeIn("Topic", t("Taxes"))(xml).replace(/<w:p>(<w:pPr><w:pStyle w:val="SignOff"\/>)(<\/w:pPr>(?:(?!<w:p>).)*<\/w:p><\/w:tc><\/w:tr><\/w:tbl>)/, `<w:p>$1<w:rPr>${ins("").replace("w:ins", "w:del").replace("</w:ins>", "</w:del>")}</w:rPr>$2`), { customFields: [{ name: "Topic", text: "Taxes" }] }],
    ["a note in hidden text", typeIn("Notes", t("Quiet.").replace("<w:r>", "<w:r><w:rPr><w:vanish/></w:rPr>")), { notes: "Quiet." }],
    ["a note after one space of its gap was deleted", (xml) => typeIn("Notes", t("See p. 4."))(xml).replace(NOTES_GAP, NOTES_GAP.replace("  <", " <")), { notes: "See p. 4." }],
    ["a note typed between the spaces of its gap", (xml) => xml.replace(NOTES_GAP, NOTES_GAP.replace("  <", " See p. 4. <")), { notes: "See p. 4." }],
    ["a note after a tab in place of its gap", (xml) => typeIn("Notes", t("See p. 4."))(xml).replace(NOTES_GAP, ">Notes</w:t></w:r><w:r><w:tab/><w:t><"), { notes: "See p. 4." }],
    ["a note after a colon typed in the name", (xml) => xml.replace(NOTES_GAP, NOTES_GAP.replace(">Notes<", ">Notes: see p. 4<")), { notes: "see p. 4" }],
    ["a line in another field that starts with the name of the notes field", typeIn("Topic", t("Taxes"), "</w:p><w:p>", t("Notes on wax")), { customFields: [{ name: "Topic", text: "Taxes\nNotes on wax" }] }],
    // Without its name, nothing shows where the note starts, so it isn't put in the field above.
    ["the name of the notes field deleted, with the note kept", (xml) => typeIn("Notes", t("Kept."))(typeIn("Topic", t("Taxes"))(xml)).replace(">Notes<", "><"), { customFields: [{ name: "Topic", text: "Taxes" }], otherText: ["Kept."] }],
    ["a picture pasted in a note", typeIn("Notes", t("See this: "), "<w:r><w:drawing><wp:inline><a:blip r:link=\"rIdWeb\"/></wp:inline></w:drawing></w:r>"), { notes: "See this:", linkedPictures: ["https://example.com/a.png"] }],
  ];

  test("nothing yet", () => {
    expect(readSubDoc(written()).rows).toEqual([UNTOUCHED]);
  });
  for (const [name, edit, expected] of cases) {
    test(name, () => {
      const linked = editPart(written(), "word/_rels/document.xml.rels", (xml) =>
        xml.replace("</Relationships>", '<Relationship Id="rIdWeb" Type="x/image" Target="https://example.com/a.png" TargetMode="External"/><Relationship Id="rIdNotes" Type="x/footnotes" Target="footnotes.xml"/></Relationships>'),
      );
      const footnotes = `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="4">${p("<w:r><w:footnoteRef/></w:r>", t(" Made-up pin cite."))}</w:footnote><w:footnote w:id="5">${p("<w:r><w:drawing><wp:inline xmlns:wp=\"x\"/></w:drawing></w:r>")}</w:footnote></w:footnotes>`;
      const withFootnotes = zipSync({ ...unzipSync(linked), "word/footnotes.xml": strToU8(footnotes) });
      expect(readSubDoc(editEntries(withFootnotes, edit)).rows).toEqual([{ ...UNTOUCHED, ...expected }]);
    });
  }
});

test("a footnote's text that looks like a field isn't taken for one", () => {
  const btl = "See Doe.\nTopic\nNotes  on wax.\nMore.";
  const subDoc = writeSubDoc([{ ...entry(1, btl), fullSentence: "Lamp 1 glows and dims." }], { customFields: ["Topic"] });
  const read = (file: Uint8Array) => readSubDoc(file).rows.map(({ customFields, notes, otherText }) => [customFields[0]!.text, notes, otherText]);
  expect(read(subDoc)).toEqual([["", "", []]]);
  // Someone also edited that line in the visible BTL, and wrote a note.
  const edited = editEntries(subDoc, (xml) => xml.replace(">Notes  on wax.<", ">Notes  on tallow.<").replace(/(>Notes<\/w:t><\/w:r>)/, `$1${t("  Mine.")}`));
  expect(read(edited)).toEqual([["", "Mine.", ["Notes  on tallow."]]]);
  // The sign-offs, which show where people's fields start, were deleted.
  const withoutSignOffs = editEntries(edited, (xml) => xml.replace(/(<w:tc>(?:(?!<w:tbl>).)*)<w:tbl>.*?<\/w:tbl>/, (all, before) => (before.includes("BTL part") ? before : all)));
  expect(read(withoutSignOffs)[0]!.slice(0, 2)).toEqual(["", "Mine."]);
});

test.describe("rows that people copied, added or cleared", () => {
  const base = () => writeSubDoc([entry(1, "Doe 5; ", "Roe 6."), entry(2, "Id.")]);
  const ROW = /<w:tr><w:trPr><w:cantSplit\/>.*?<\/w:tc><\/w:tr>(?=<w:tr><w:trPr><w:cantSplit|<\/w:tbl>(?:<w:p><w:pPr><w:pStyle w:val="Heading2"|<w:sectPr))/g;
  const withoutBookmark = (row: string) => row.replace(/<w:bookmark(Start|End)[^>]*>/g, "");
  const markersOf = (edit: (rows: string[]) => string[]) => {
    const edited = editEntries(base(), (xml) => {
      const rows = xml.match(ROW)!;
      expect(rows).toHaveLength(3);
      let i = 0;
      const changed = edit([...rows]);
      return xml.replace(ROW, () => changed[i++]!);
    });
    return readSubDoc(edited).rows.map(({ heading, markers }) => [heading, ...markers.map(({ sourceId, isCopy }) => sourceId + (isCopy ? " copy" : ""))]);
  };

  test("a copied row is told from the original, wherever it was pasted", () => {
    expect(markersOf(([a, b, c]) => [a!, b!, withoutBookmark(a!) + c!])).toEqual([["FN 1", "s10"], ["FN 1", "s11"], ["FN 2", "s10 copy"], ["FN 2", "s20"]]);
  });
  test("when nothing shows which row is the original, both are copies", () => {
    expect(markersOf(([a, b, c]) => [withoutBookmark(a!) + withoutBookmark(a!), b!, c!])).toEqual([["FN 1", "s10 copy"], ["FN 1", "s10 copy"], ["FN 1", "s11"], ["FN 2", "s20"]]);
  });
  test("a row that lost one of its markers is still the original", () => {
    expect(markersOf(([a, b, c]) => [withoutBookmark(a!), b!.replace(/<w:tag [^>]*>/, ""), c!])).toEqual([["FN 1", "s10"], ["FN 1", "s11"], ["FN 2", "s20"]]);
  });
  test("a row someone added has no marker and stays below the row it follows", () => {
    const added = `<w:tr><w:tc>${p(t("Mine"))}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
    expect(markersOf(([a, b, c]) => [a! + added, b!, c!])).toEqual([["FN 1", "s10"], ["FN 1"], ["FN 1", "s11"], ["FN 2", "s20"]]);
  });
  test("a merged row has the markers of both", () => {
    expect(markersOf(([a, b, c]) => [a!.replace("</w:tc>", `${/<w:bookmarkStart.*?<\/w:sdt>/.exec(b!)![0]}</w:tc>`), "", c!])).toEqual([["FN 1", "s10", "s11"], ["FN 2", "s20"]]);
  });
  test.describe("a row with every paragraph end in it deleted with Track Changes on", () => {
    const deleted = '<w:del w:id="9" w:author="Ana"/>';
    const clear = (row: string) =>
      row
        .replace(/<w:p>(?:<w:pPr>(.*?)<\/w:pPr>)?/g, (_, style = "") => `<w:p><w:pPr>${style}<w:rPr>${deleted}</w:rPr></w:pPr>`)
        .replace(/<w:r>.*?<\/w:r>/g, (run) => `<w:del w:id="9" w:author="Ana">${run}</w:del>`);
    const put = (row: string, content: string) => row.replace(/<\/w:p><\/w:tc><\/w:tr>$/, `${content}</w:p></w:tc></w:tr>`);
    const read = (edit: (rows: string[]) => string[]) => {
      const one = entry(1, "Doe 5; ", "Roe 6.");
      one.sources[0]!.screenshots = [picture("a")];
      const { rows, outsideRows } = readSubDoc(
        editEntries(writeSubDoc([one, entry(2, "Id.")]), (xml) => {
          const changed = edit([...xml.match(ROW)!]);
          let i = 0;
          return xml.replace(ROW, () => changed[i++]!);
        }),
      );
      expect(outsideRows).toEqual([]);
      return rows.map(({ heading, markers, otherText, screenshots }) => [heading, markers[0]?.sourceId, screenshots.length, ...otherText]);
    };

    test("keeps what was put in it afterwards", () => {
      const seen = read(([a, b, c]) => [clear(a!), put(clear(b!), /<w:r><w:drawing>.*?<\/w:drawing><\/w:r>/.exec(a!)![0] + t("Mine")), c!]);
      expect(seen).toEqual([["FN 1", "s10", 0], ["FN 1", "s11", 1, "Mine"], ["FN 2", "s20", 0]]);
    });
    test("takes nothing from the row or the heading below it", () => {
      expect(read(([a, b, c]) => [clear(a!), b!, c!])).toEqual([["FN 1", "s10", 0], ["FN 1", "s11", 0], ["FN 2", "s20", 0]]);
      expect(read(([a, b, c]) => [a!, clear(b!), c!])).toEqual([["FN 1", "s10", 1], ["FN 1", "s11", 0], ["FN 2", "s20", 0]]);
    });
  });
  test("a row deleted with Track Changes on is gone", () => {
    expect(markersOf(([a, b, c]) => [a!, b!.replace("<w:cantSplit/>", '<w:cantSplit/><w:del w:id="9" w:author="Ana"/>'), c!])).toEqual([["FN 1", "s10"], ["FN 2", "s20"]]);
  });
});

test("words and screenshots that people put between entries are found too", () => {
  const a = picture("a");
  const one = entry(1, "Id.");
  one.sources[0]!.screenshots = [a];
  const edited = editEntries(writeSubDoc([one, entry(2, "Id.")]), (xml) => {
    const [drawing] = /<w:r><w:drawing>.*?<\/w:drawing><\/w:r>/.exec(xml)!;
    return xml.replace(/<\/w:tbl>(?=<w:p><w:pPr><w:pStyle w:val="Heading2")/, `</w:tbl>${p()}${p(t("Loose note."))}${p(drawing)}`);
  });
  const { rows, outsideRows } = readSubDoc(edited);
  expect(rows).toHaveLength(2);
  const shot = { fingerprint: sha256(a.bytes), bytes: a.bytes };
  expect(outsideRows).toEqual([
    { heading: "FN 1", otherText: ["Loose note."], screenshots: [], linkedPictures: [] },
    { heading: "FN 1", otherText: [], screenshots: [shot], linkedPictures: [] },
  ]);
});

test.describe("what people put in the index is found, and nothing that the tool wrote there", () => {
  const a = picture("a");
  const shot = { fingerprint: sha256(a.bytes), bytes: a.bytes };
  const NOTHING = { heading: "", otherText: [] as string[], screenshots: [] as unknown[], linkedPictures: [] };
  const people = { cc: ["Ana Lark"], qc: ["Ben Moss", "Cy Fenn"] };
  const inline = (xml: string) => /<w:r><w:drawing>.*?<\/w:drawing><\/w:r>/.exec(xml)![0];
  const read = (edit: (xml: string) => string) => {
    const one = { ...entry(1, "Id."), ...people };
    one.sources[0]!.screenshots = [a];
    const { rows, outsideRows } = readSubDoc(editBody(writeSubDoc([one, { ...entry(2, "Id., supra note 1."), cc: [] }]), edit));
    return { rows: rows.map(({ heading, markers }) => [heading, markers[0]?.sourceId]), outsideRows };
  };
  const ROWS = [["FN 1", "s10"], ["FN 2", "s20"]];
  const cases: [name: string, edit: (xml: string) => string, expected: Partial<typeof NOTHING>][] = [
    ["a line of its own", (xml) => xml.replace(/<w:p><w:pPr><w:pStyle w:val="Heading3"/, (heading) => p(t("Ana is away.")) + heading), { otherText: ["Ana is away."] }],
    ["words in a cell", (xml) => xml.replace(/(?<=>Lamp 1 glows\.<\/w:t><\/w:r>)/, t(" Ask Cy.")), { otherText: ["Lamp 1 glows. Ask Cy."] }],
    ["a name in place of Unassigned that the tool wrote for another footnote", (xml) => xml.replace(/(?<=>Lamp 2 glows\.<(?:(?!<\/w:tr>).)*)>Unassigned</, ">Ben Moss<"), { otherText: ["Ben Moss"] }],
    ["words on its heading that name a footnote", (xml) => xml.replace(/(?<=>Index<\/w:t><\/w:r>)/, t(" - start with FN 2")), { otherText: ["Index - start with FN 2"] }],
    ["a screenshot in a cell", (xml) => xml.replace(/(?<=>Lamp 1 glows\.<\/w:t><\/w:r>)/, inline(xml)), { screenshots: [shot] }],
    ["a row of its own", (xml) => xml.replace("</w:tbl>", `<w:tr><w:tc>${p(t("Di Reed"))}</w:tc></w:tr></w:tbl>`), { otherText: ["Di Reed"] }],
  ];
  for (const [name, edit, expected] of cases) {
    test(name, () => expect(read(edit)).toEqual({ rows: ROWS, outsideRows: [{ ...NOTHING, ...expected }] }));
  }

  test("a source's row moved to the end of it is still that source's", () => {
    const moved = read((xml) => {
      const row = /<w:tr>(?:(?!<w:tr>).)*?>FN 1 ATL<.*?<\/w:tr>(?=<\/w:tbl><w:p>)/.exec(xml)![0];
      return xml.replace(row, "").replace(/<\/w:tbl>(?=<w:p><w:pPr><w:pStyle w:val="Heading2")/, () => `${row}</w:tbl>`);
    });
    expect(moved).toEqual({ rows: [["", "s10"], ["FN 2", "s20"]], outsideRows: [] });
  });
});

test("a screenshot is counted once when the line above its row had its end deleted with Track Changes on", () => {
  const one = entry(1, "Id.");
  const a = picture("a");
  one.sources[0]!.screenshots = [a];
  const edited = editEntries(writeSubDoc([one]), (xml) => {
    const [drawing] = /<w:r><w:drawing>.*?<\/w:drawing><\/w:r>/.exec(xml)!;
    const loose = `<w:p><w:pPr><w:rPr><w:del w:id="9" w:author="Ana"/></w:rPr></w:pPr>${t("Loose.")}</w:p>`;
    return xml.replace(drawing, "").replace("<w:tbl>", `${loose}<w:tbl>`).replace(">Lamp 1 glows.</w:t></w:r>", (all) => all + drawing);
  });
  const { rows, outsideRows } = readSubDoc(edited);
  expect([rows, outsideRows].map((found) => found.map(({ otherText, screenshots }) => [otherText, screenshots.length]))).toEqual([[[[], 1]], [[["Loose."], 0]]]);
});

test.describe("what people put on the line of a heading is found, and the entry keeps its heading", () => {
  const a = picture("a");
  const shot = { fingerprint: sha256(a.bytes), bytes: a.bytes };
  const NOTHING = { heading: "FN 2", otherText: [] as string[], screenshots: [] as unknown[], linkedPictures: [] };
  const HEADING = '<w:r><w:t xml:space="preserve">FN 2</w:t></w:r>';
  /** The link at the end of the heading of FN 2, which is where people type when they click at the end of the line. */
  const LINK = /(?<=>FN 2<(?:(?!<\/w:p>).)*)<\/w:hyperlink>/;
  const inline = (xml: string) => /<w:r><w:drawing>.*?<\/w:drawing><\/w:r>/.exec(xml)![0];
  const floating = (xml: string) => inline(xml).replaceAll("wp:inline", "wp:anchor");
  const cases: [name: string, edit: (xml: string) => string, expected: Partial<typeof NOTHING>][] = [
    ["a screenshot after it", (xml) => xml.replace(HEADING, HEADING + inline(xml)), { screenshots: [shot] }],
    ["a floating screenshot", (xml) => xml.replace(HEADING, HEADING + floating(xml)), { screenshots: [shot] }],
    ["a screenshot before it", (xml) => xml.replace(HEADING, inline(xml) + HEADING), { screenshots: [shot] }],
    ["words after it", (xml) => xml.replace(HEADING, HEADING + t(" - Roe is on p. 9")), { otherText: ["- Roe is on p. 9"] }],
    ["words after its link to the index", (xml) => xml.replace(LINK, (link) => link + t(" see p. 9")), { otherText: ["see p. 9"] }],
    ["words before it", (xml) => xml.replace(HEADING, t("Ask Ana: ") + HEADING), { otherText: ["Ask Ana:"] }],
  ];
  for (const [name, edit, expected] of cases) {
    test(name, () => {
      const one = entry(1, "Id.");
      one.sources[0]!.screenshots = [a];
      const { rows, outsideRows } = readSubDoc(editEntries(writeSubDoc([one, entry(2, "Id."), entry(20, "Id.")]), edit));
      expect(rows.map(({ heading }) => heading)).toEqual(["FN 1", "FN 2", "FN 20"]);
      expect(outsideRows).toEqual([{ ...NOTHING, ...expected }]);
    });
  }

  for (const [where, words] of [["after", " same source as FN 20"], ["after", " see FN 1"], ["before", "Unlike FN 1, "], ["before", "Unlike FN 20, "]] as const) {
    test(`words that name another footnote, typed ${where} it: ${words}`, () => {
      const added = `<w:tr><w:tc>${p(t("Mine"))}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
      const { rows, outsideRows } = readSubDoc(
        editEntries(writeSubDoc([entry(1, "Id."), entry(2, "Id."), entry(20, "Id.")]), (xml) =>
          xml
            .replace(HEADING, where === "after" ? HEADING + t(words) : t(words) + HEADING)
            .replace(/<\/w:tbl>(?=<w:p><w:pPr><w:pStyle w:val="Heading2"\/><\/w:pPr>(?:<w:bookmarkStart[^>]*>)*<w:r><w:t xml:space="preserve">FN 20<)/, `${added}</w:tbl>`),
        ),
      );
      expect(rows.map(({ heading, markers }) => [heading, markers.length])).toEqual([["FN 1", 1], ["FN 2", 1], ["FN 2", 0], ["FN 20", 1]]);
      expect(outsideRows).toEqual([{ ...NOTHING, otherText: [words.trim()] }]);
    });
  }

  test("the heading keeps its entry when the row below it has lost its markers, or one was moved in from the footnote it names", () => {
    const read = (edit: (xml: string) => string) => readSubDoc(editEntries(writeSubDoc([entry(1, "Doe 5; ", "Roe 6."), entry(2, "Id.")]), edit)).rows.map(({ heading }) => heading);
    const before = (xml: string) => xml.replace(HEADING, t("Unlike FN 1, ") + HEADING);
    expect(read((xml) => before(xml).replace(/_sd_f22_s20|sd:f22\.s20/g, "gone"))).toEqual(["FN 1", "FN 1", "FN 2"]);
    const [moved] = /<w:tr><w:trPr><w:cantSplit\/>(?:(?!<w:cantSplit).)*?s11(?:(?!<w:cantSplit).)*<\/w:tr>(?=<\/w:tbl><w:p>)/.exec(strFromU8(unzipSync(writeSubDoc([entry(1, "Doe 5; ", "Roe 6."), entry(2, "Id.")]))["word/document.xml"]!))!;
    expect(read((xml) => before(xml.replace(moved, "")).replace(/<w:tr><w:trPr><w:cantSplit\/>(?=(?:(?!<w:cantSplit).)*_sd_f22_s20)/, (row) => moved + row))).toEqual(["FN 1", "FN 2", "FN 2"]);
  });

  test("the heading keeps its entry when a row was pasted right above it, which makes Word start its bookmark in that row", () => {
    const START = /<w:bookmarkStart [^>]*w:name="_sd_f22"\/>/;
    const { rows, outsideRows } = readSubDoc(
      editEntries(writeSubDoc([entry(1, "Id."), entry(2, "Id.")]), (xml) => {
        const row = `<w:tr><w:tc><w:p>${START.exec(xml)![0]}${t("Pasted")}</w:p></w:tc><w:tc>${p()}</w:tc></w:tr>`;
        return xml.replace(START, "").replace(/<\/w:tbl>(?=<w:p><w:pPr><w:pStyle w:val="Heading2")/, `${row}</w:tbl>`).replace(HEADING, HEADING + "<w:r><w:t> see FN 1</w:t></w:r>");
      }),
    );
    expect(rows.map(({ heading, otherText }) => [heading, ...otherText])).toEqual([["FN 1"], ["FN 1", "Pasted"], ["FN 2"]]);
    expect(outsideRows).toEqual([{ ...NOTHING, otherText: ["see FN 1"] }]);
  });

  test("a copied heading that names another footnote isn't taken for that one's", () => {
    const { rows } = readSubDoc(
      editEntries(writeSubDoc([entry(1, "Id."), entry(2, "Id.")]), (xml) => xml.replace(/<w:bookmarkStart [^>]*w:name="_sd_f22"\/>/, "").replace(HEADING, HEADING + t(" see FN 1"))),
    );
    expect(rows.map(({ heading }) => heading)).toEqual(["FN 1", "FN 2 see FN 1"]);
  });

  test("a heading whose number someone changed is still a heading, and its words are reported", () => {
    const { rows, outsideRows } = readSubDoc(editEntries(writeSubDoc([entry(1, "Id."), entry(2, "Id.")]), (xml) => xml.replace(HEADING, t("FN 7"))));
    expect(rows.map(({ heading }) => heading)).toEqual(["FN 1", "FN 7"]);
    expect(outsideRows).toEqual([{ ...NOTHING, heading: "FN 7", otherText: ["FN 7"] }]);
  });

  test("the words the tool puts in a heading in a later round aren't a person's", () => {
    const changed = { ...entry(2, "Id."), change: { label: "Changed" as const, previousNumber: 1, reason: "BTL" } };
    const { rows, outsideRows } = readSubDoc(writeSubDoc([changed, { ...entry(3, "Id."), change: { label: "New" as const } }]));
    expect(rows.map(({ heading }) => heading)).toEqual(["FN 2 (was 1)   Changed   BTL", "FN 3   New"]);
    expect(outsideRows).toEqual([]);
  });
});

test("other data that SharePoint or an add-in stored in the file doesn't matter, even if it can't be read", () => {
  const subDoc = writeSubDoc([entry(1, "Id.")]);
  const linked = editPart(subDoc, "word/_rels/document.xml.rels", (xml) =>
    xml.replace(/(<Relationship [^>]*)Id="rId3"([^>]*)item1\.xml"\/>/, (all, before, middle) => `${before}Id="rIdOther"${middle}item9.xml"/>${all}`),
  );
  const utf16 = new Uint8Array([0xff, 0xfe, ...[...'<?xml version="1.0" encoding="UTF-16"?><other/>'].flatMap((c) => [c.charCodeAt(0), 0])]);
  const file = zipSync({ ...unzipSync(linked), "customXml/item9.xml": utf16 });
  expect(readSubDoc(file).record).toEqual(readSubDoc(subDoc).record);
});

test.describe("a file that isn't a usable sub doc gets a clear message", () => {
  const good = writeSubDoc([entry(1, "Id.")]);
  const record = "customXml/item1.xml";
  const DAMAGED = "The information this tool stored in this sub doc is damaged, so the tool can't use it. Select an earlier copy of the sub doc.";
  const cases: [name: string, file: () => Uint8Array, message: string][] = [
    ["not a Word file", () => strToU8("made up"), "This isn't a Word document. Select the current sub doc, saved as a Word Document (.docx)."],
    [
      "an article draft",
      () => draft,
      "This Word document doesn't have the information this tool stores in a sub doc. Select a sub doc made with version 0.8.0 of the tool or later.",
    ],
    [
      "a newer version's sub doc",
      () => editPart(good, record, (xml) => xml.replace('"format":1', '"format":3').replace(`"toolVersion":"${version}"`, '"toolVersion":"9.1.0"')),
      "This sub doc was made with a newer version of the tool (9.1.0). Use that version or a later one.",
    ],
    ["a record cut short", () => editPart(good, record, (xml) => xml.replace(/"footnotes".*(?=<)/, "")), DAMAGED],
    ["a record that isn't one", () => editPart(good, record, (xml) => xml.replace(/\{.*\}/, "[]")), DAMAGED],
  ];
  for (const [name, file, message] of cases) {
    test(name, () => {
      expect(() => readSubDoc(file())).toThrow(new LeadError(message));
    });
  }
});
