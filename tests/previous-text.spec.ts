import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { DOMParser, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import type { AnswerKey } from "./known-answer/answer-key";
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
function shaded(doc: Uint8Array) {
  const files = unzipSync(doc);
  const xml = (name: string) => new DOMParser().parseFromString(strFromU8(files[`word/${name}.xml`]!), "text/xml");
  const first = (el: Element, name: string) => el.getElementsByTagNameNS("*", name)[0];
  const colors = new Map(Array.from(xml("styles").getElementsByTagNameNS("*", "style"), (style) =>
    [style.getAttribute("w:styleId"), first(style, "shd")?.getAttribute("w:fill")]));
  return Array.from(xml("document").getElementsByTagNameNS("*", "p")).flatMap((paragraph) => {
    const [label, ...runs] = Array.from(paragraph.getElementsByTagNameNS("*", "r"));
    const marked = runs.flatMap((run) => {
      const color = colors.get(first(run, "rStyle")?.getAttribute("w:val") ?? "");
      return color ? [`${color}:${run.textContent}`] : [];
    });
    return marked.length ? [[label?.textContent, ...marked]] : [];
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
  // Uncertain identity, splits and combinations, then renumbered references and the Id. following them.
  const deferred = new Set([11, 17, 19, 21, 22, 32, 33, 36, 37]);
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
