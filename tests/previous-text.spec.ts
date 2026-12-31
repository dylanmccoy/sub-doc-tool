import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { DOMParser, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { version } from "../package.json";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import type { AnswerKey } from "./known-answer/answer-key";
import { sayIn } from "./support/comment-in-word";
import { editRow, type as typeIn } from "./support/edit-rows";
import { editEntries, editPart } from "./support/edit-word";
import { readShownComments } from "./support/read-comments";
import { readWords } from "./support/sourcing";
import { readBack, readIndexTable } from "./support/read-back";

const draft = (atl: string, btl: string) => buildDraft({ body: p(t(atl), fn(1)), footnotes: { 1: btl } });
const round = (article: Uint8Array, previousSubDoc?: Uint8Array) => createSubDoc({ draft: article, previousSubDoc }).subDoc;

test("the previous ATL or BTL follows only the field that changed, for one round", () => {
  const first = round(draft("Several lamps glow.", "Lamp Act § 4."));
  const second = round(draft("Most lamps glow.", "Lamp Act § 4."), first);
  const third = round(draft("Most lamps glow.", "Lamp Act § 5."), second);
  const fourth = round(draft("Most lamps glow.", "Lamp Act § 5."), third);
  const fields = [first, second, third, fourth].map((doc) => readBack(doc)[0]!.fields);
  expect(fields.map((one) => [one["Previous ATL"], one["Previous BTL"]])).toEqual([
    [undefined, undefined],
    [["Several lamps glow."], undefined],
    [undefined, ["Lamp Act § 4."]],
    [undefined, undefined],
  ]);
  expect(readBack(fourth)[0]!.heading).toContain("Unchanged");
  // Older versions would mistake the tool's comparison for notes someone typed.
  expect([first, second, third, fourth].map((doc) => readSubDoc(doc).record.format)).toEqual([1, 4, 4, 1]);
});

/** Read the shading Word applies through character styles, independently of people's highlights. */
function shaded(doc: Uint8Array, property = "shd") {
  const files = unzipSync(doc);
  const xml = (name: string) => new DOMParser().parseFromString(strFromU8(files[`word/${name}.xml`]!), "text/xml");
  const first = (el: Element, name: string) => el.getElementsByTagNameNS("*", name)[0];
  const colors = new Map(Array.from(xml("styles").getElementsByTagNameNS("*", "style"), (style) =>
    [style.getAttribute("w:styleId"), first(style, property)?.getAttribute(property === "shd" ? "w:fill" : "w:val")]));
  return Array.from(xml("document").getElementsByTagNameNS("*", "p")).flatMap((paragraph) => {
    const runs = Array.from(paragraph.getElementsByTagNameNS("*", "r"));
    const label = runs[0] && first(runs[0], "rStyle")?.getAttribute("w:val") === "FieldLabel" ? runs.shift() : undefined;
    const marked = runs.flatMap((run) => {
      const color = colors.get(first(run, "rStyle")?.getAttribute("w:val") ?? "");
      return color ? [`${color}:${run.textContent}`] : [];
    });
    return marked.length ? [[label?.textContent ?? "", ...marked]] : [];
  });
}

test("both sides mark each edit, leaving the words between them alone", () => {
  const first = round(draft("Several lamps along the harbor wall still glow in fog.", "Jane Doe, Lamps, 5 Inv. L. Rev. 1, 4 (1801)."));
  const edited = draft("Most lamps along the harbor wall still glow in rain.", "Jane Doe, Lamps, 5 Inv. L. Rev. 1, 6 (1801).");
  const second = round(edited, first);
  expect(readBack(second)[0]!.heading).toContain("Changed");
  expect(shaded(second)).toEqual([
    ["FN 1 ATL", "D9F2E3:Most", "D9F2E3:rain"],
    ["Previous ATL", "FCE0DC:Several", "FCE0DC:fog"],
    ["BTL", "D9F2E3:6"],
    ["Previous BTL", "FCE0DC:4"],
  ]);
  expect(shaded(round(edited, second))).toEqual([]);
});

const italic = (text: string) => t(text).replace("<w:r>", "<w:r><w:rPr><w:i/></w:rPr>");

test("a person's shading leaves a visible border on the changed word", () => {
  const first = round(draft("Lamps glow.", "Lamp Act § 4."));
  const yellow = t("Lamp").replace("<w:r>", '<w:r><w:rPr><w:shd w:val="clear" w:fill="FFFF00"/></w:rPr>');
  const worked = editEntries(first, (xml) => xml.replace(t("Lamp Act § 4."), yellow + t(" Act § 4.")));
  const second = round(draft("Lamps glow.", p(italic("Lamp"), t(" Act § 4."))), worked);
  expect(strFromU8(unzipSync(second)["word/document.xml"]!)).toContain('w:fill="FFFF00"/></w:rPr><w:t xml:space="preserve">Lamp<');
  expect(shaded(second, "bdr")).toEqual([["BTL", "single:Lamp"], ["Previous BTL", "dashed:Lamp"]]);
});

test("a comment on previous wording never moves silently onto a different draft", () => {
  const act = (name: string) => draft("Section Four of the " + name + " Act governs.", "Lamp Act § 4.");
  const second = round(act("Wick"), round(act("Lamp")));
  const text = "Was this about the Lamp Act?";
  const worked = sayIn(second, { on: "Four", after: "Previous ATL", text });
  const third = round(act("Oil"), worked);
  for (const doc of [third, round(act("Oil"), third)]) {
    expect(readShownComments(doc)).toMatchObject([
      { field: "ATL", on: "Section Four of the Oil Act governs.", text: [text] },
      { replyTo: text, text: ["In round 2, this sub doc comment was on “Four” in the Previous ATL."] },
    ]);
  }
});

test("a pre-existing Current Text style still makes people's notes bold", () => {
  const article = draft("Lamps glow.", "Lamp Act § 4.");
  const legacy = editPart(round(article), "customXml/item1.xml", (xml) => xml.replace(version, "0.18.0"));
  const styled = editPart(legacy, "word/styles.xml", (xml) => xml.replace(/<w:style [^>]*w:styleId="CurrentText">.*?<\/w:style>/,
    '<w:style w:type="character" w:styleId="CurrentText"><w:name w:val="Current Text"/><w:rPr><w:b/></w:rPr></w:style>'));
  const worked = editRow(styled, 0, typeIn("Notes", t("Check chapter").replace("<w:r>", '<w:r><w:rPr><w:rStyle w:val="CurrentText"/></w:rPr>')));
  const next = round(article, worked);
  for (const doc of [next, round(article, next)]) {
    const files = unzipSync(doc);
    const xml = (path: string) => new DOMParser().parseFromString(strFromU8(files[path]!), "text/xml");
    const note = Array.from(xml("word/document.xml").getElementsByTagName("w:r")).find((run) => run.textContent === "Check chapter")!;
    const id = note.getElementsByTagName("w:rStyle")[0]?.getAttribute("w:val");
    const style = Array.from(xml("word/styles.xml").getElementsByTagName("w:style")).find((one) => one.getAttribute("w:styleId") === id);
    expect(style?.getElementsByTagName("w:b").length).toBe(1);
    expect(shaded(doc)).toEqual([]);
  }
});

test("a reader without color history cannot prove that a font color changed", () => {
  const first = round(draft("Lamps glow.", "Lamp Act § 4."));
  // A 0.18 draft with red text produced exactly the same record as a plain one.
  const legacy = editPart(first, "customXml/item1.xml", (xml) => xml.replace(version, "0.18.0"));
  const red = t("Lamp").replace("<w:r>", '<w:r><w:rPr><w:color w:val="FF1010"/></w:rPr>');
  const colored = (section: number) => draft("Lamps glow.", p(red, t(` Act § ${section}.`)));
  const upgraded = round(colored(4), legacy);
  const { fields, heading } = readBack(upgraded, { showFormatting: true })[0]!;
  expect(heading).toMatch(/Changed .*didn't record text colors/);
  expect(fields.BTL).toEqual(["{color=FF1010:Lamp} Act § 4."]);
  expect(fields["Previous BTL"]).toBeUndefined();
  expect(shaded(upgraded)).toEqual([]);
  expect(shaded(round(colored(5), legacy))).toEqual([["BTL", "D9F2E3:5"], ["Previous BTL", "FCE0DC:4"]]);
  expect(readBack(round(colored(4), upgraded))[0]!.heading).toContain("Unchanged");
  expect(readSubDoc(round(colored(4))).record.format).toBe(4);
});

test("Word's underline values and font colors are compared without becoming people's marks", () => {
  const normal = draft("Lamps glow.", "Lamp Act § 4.");
  const first = round(normal);
  // Desktop Word shows no underline for a w:u without a value.
  for (const [setting, expected] of [["<w:u/>", ""], ['<w:u w:val="single"/>', "u=single"], ['<w:color w:val="ff1010"/>', "color=FF1010"]] as const) {
    const run = t("Lamp").replace("<w:r>", `<w:r><w:rPr>${setting}</w:rPr>`);
    const article = draft("Lamps glow.", p(run, t(" Act § 4.")));
    const second = round(article, first);
    const { fields, heading } = readBack(second, { showFormatting: true })[0]!;
    expect(heading, setting).toContain(expected ? "Minor" : "Unchanged");
    expect(fields.BTL).toEqual([expected ? `{${expected}:Lamp} Act § 4.` : "Lamp Act § 4."]);
    expect(shaded(second)).toEqual(expected ? [["BTL", "D9F2E3:Lamp"], ["Previous BTL", "FCE0DC:Lamp"]] : []);
    const third = round(normal, second);
    expect(readBack(third, { showFormatting: true })[0]!.fields.BTL).toEqual(["Lamp Act § 4."]);
    expect(readWords(round(normal, third)).join()).not.toContain("Someone marked");
  }
});

test("an older custom field called Previous ATL keeps its own name and notes", () => {
  const article = draft("Several lamps glow.", "Lamp Act § 4.");
  const first = createSubDoc({ draft: article, customFields: ["Topic"] }).subDoc;
  const legacy = editPart(first, "customXml/item1.xml", (xml) => xml.replace("Topic", "Previous ATL").replace(version, "0.18.0"));
  const worked = editEntries(legacy, (xml) => xml.replace(/>Topic(<\/w:t>.*?)(<\/w:p>)/, `>Previous ATL$1${t("Keep this note")}$2`));
  const second = round(draft("Most lamps glow.", "Lamp Act § 4."), worked);
  expect(readBack(second)[0]!.fields).toMatchObject({ "Previous ATL (draft)": ["Several lamps glow."], "Previous ATL": ["Keep this note"] });
  const third = round(article, second);
  expect(readBack(third)[0]!.fields).toMatchObject({ "Previous ATL (draft)": ["Most lamps glow."], "Previous ATL": ["Keep this note"] });
});

test("empty BTL explanations are never compared as draft words", () => {
  const empty = draft("Lamps glow.", p());
  for (const text of ["Lamp Act § 4.", "(This footnote has no visible text.)"]) {
    const added = round(draft("Lamps glow.", text), round(empty));
    expect(shaded(added)).toEqual([["BTL", `D9F2E3:${text}`]]);
    expect(shaded(round(empty, added))).toEqual([["Previous BTL", `FCE0DC:${text}`]]);
  }
});

test("a changed paragraph break has a visible mark at the start of the next line", () => {
  const article = (extra: string) => draft("Lamps glow.", p(t("Lamp Act § 4.")) + extra + p(t("Compare Wick Act § 7.")));
  const second = round(article(p()), round(article("")));
  expect(shaded(second)).toEqual([["", "D9F2E3:Compare"], ["", "FCE0DC:Compare"]]);
});

test("a correction on the previous ATL survives without last round's shading", () => {
  const first = round(draft("Several lamps glow.", "Lamp Act § 4."));
  const current = draft("Most lamps glow.", "Lamp Act § 4.");
  const corrected = editEntries(round(current, first), (xml) => xml.replace(">Several<", ">Some<"));
  const third = round(current, corrected);
  expect(readWords(third)).toContain("Someone changed this line in round 2: Previous ATL Some lamps glow.");
  expect(shaded(third)).toEqual([]);
});

test("a person's highlight on previous wording stays with that wording, never on a later comparison", () => {
  const first = round(draft("Several lamps glow.", "Lamp Act § 4."));
  const second = round(draft("Most lamps glow.", "Lamp Act § 4."), first);
  const marked = editEntries(second, (xml) => xml.replace(/<w:rPr>([^<]*<w:rStyle [^>]+\/>)<\/w:rPr>(<w:t [^>]+>Several<)/,
    '<w:rPr>$1<w:highlight w:val="yellow"/></w:rPr>$2'));
  const third = round(draft("Several lamps glow.", "Lamp Act § 4."), marked);
  const fourth = round(draft("Most lamps glow.", "Lamp Act § 4."), third);
  for (const doc of [third, fourth]) {
    const fields = readBack(doc, { showFormatting: true, hasSourcing: true })[0]!.fields;
    expect(fields.ATL?.[0]).not.toContain("highlight");
    expect(fields["Previous ATL"]?.[0]).not.toContain("highlight");
    expect(Object.values(fields).flat().filter((line) => line.includes("highlight"))).toEqual([
      "Someone marked this in the Previous ATL in round 2: {highlight=yellow:Several}",
    ]);
  }
});

test("a formatting-only edit is Minor and marks just the affected letters on both sides", () => {
  const first = round(draft("Several lamps glow.", "Lamp Act § 4."));
  const article = buildDraft({ body: p(t("Several lamps glow."), fn(1)), footnotes: { 1: p(t("La"), italic("mp"), t(" Act § 4.")) } });
  const second = round(article, first);
  const { fields } = readBack(second, { showFormatting: true })[0]!;
  expect(readIndexTable(second, "All footnotes")[0]!.slice(2, 5)).toEqual([["Minor"], ["Several lamps glow."], ["Only formatting changed"]]);
  expect(fields["Previous ATL"]).toBeUndefined();
  expect(fields["Previous BTL"]).toEqual(["Lamp Act § 4."]);
  expect(fields.BTL).toEqual(["La{i:mp} Act § 4."]);
  expect(shaded(second)).toEqual([["BTL", "D9F2E3:mp"], ["Previous BTL", "FCE0DC:mp"]]);
  const third = round(draft("Several lamps glow.", "Lamp Act § 4."), second);
  expect(readBack(third, { showFormatting: true })[0]!.fields["Previous BTL"]).toEqual(["La{i:mp} Act § 4."]);
  expect(shaded(third)).toEqual(shaded(second));
});

test("small wording edits outweigh formatting, including outside the ATL with the full sentence hidden", () => {
  const article = (word: string) => buildDraft({
    body: p(word === "Most" ? italic(word) : t(word), t(" lamps glow,"), fn(1), t(" but some flicker."), fn(2)),
    footnotes: { 1: "Lamp Act § 4.", 2: "Wick Act § 7." },
  });
  const first = createSubDoc({ draft: article("Several"), showFullSentence: false }).subDoc;
  const second = round(article("Most"), first);
  const [one, two] = readBack(second);
  expect(one!.fields["Previous ATL"]).toEqual(["Several lamps glow,"]);
  expect(two!.fields["Previous ATL"]).toBeUndefined();
  expect(two!.fields["Full sentence"]).toBeUndefined();
  expect(readIndexTable(second, "All footnotes").map((row) => [row[2], row[4]])).toEqual([
    [["Changed"], ["The sentence changed"]],
    [["Changed"], ["The sentence changed"]],
  ]);
});

test("the index gives every entry a reason and matches the key for wording and formatting", () => {
  const file = (name: string) => readFileSync(`tests/fixtures/known-answer/${name}`);
  const key: AnswerKey = JSON.parse(file("answer-key.json").toString());
  const second = round(file("round-2.docx"), round(file("round-1.docx")));
  const rows = readIndexTable(second, "All footnotes");
  // All three formatting edits also moved to another number.
  for (const number of [23, 24, 25]) expect(rows[number - 1]![4]).toEqual(["Formatting and number changed"]);
  expect(rows.length).toBe(readSubDoc(second).record.footnotes.length);
  for (const row of rows) expect(row[4]?.join(" ").trim()).toBeTruthy();
  // Uncertain identity, splits and combinations, plus FN 36 (volumes) whose target FN 14->13 lost a source and FN 37 (Id. after it).
  const deferred = new Set([11, 17, 19, 21, 22, 36, 37]);
  for (const { number, label, change } of key.round2.footnotes) {
    if (!deferred.has(number)) expect(rows[number - 1]![2], change).toEqual([label]);
  }
});

test("a floating picture the tool cannot compare takes precedence over formatting", () => {
  const first = round(draft("Several lamps glow.", "Lamp Act § 4."));
  for (const drawing of ["<w:drawing><wp:anchor/></w:drawing>", '<w:pict><shape style="position:absolute"/></w:pict>']) {
    const article = buildDraft({ body: p(t("Several lamps glow."), fn(1)), footnotes: { 1: p(italic("Lamp"), t(" Act § 4."), `<w:r>${drawing}</w:r>`) } });
    const second = round(article, first);
    for (const doc of [second, round(article, second)]) {
      expect(readBack(doc)[0]!.heading).toMatch(/Changed .*can't compare/);
    }
  }
});
