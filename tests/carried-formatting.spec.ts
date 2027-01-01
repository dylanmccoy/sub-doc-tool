import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editEntries } from "./support/edit-word";
import { readBack } from "./support/read-back";

for (const [field, text] of [["ATL", "Lights glow."], ["BTL", "Lamp Act § 5."]] as const) {
  for (const property of ['<w:dstrike/>', '<w:smallCaps/>', '<w:caps/>', '<w:vertAlign w:val="superscript"/>', '<w:vertAlign w:val="subscript"/>']) {
    test(`reviewer formatting ${property} stays on unchanged ${field}`, () => {
      const draft = buildDraft({ body: p(t("Lights glow."), fn(1)), footnotes: { 1: "Lamp Act § 5." } });
      const before = createSubDoc({ draft }).subDoc;
      const marked = `<w:r><w:rPr>${property}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
      const previousSubDoc = editEntries(before, (xml) => xml.replace(t(text), marked));

      const { subDoc } = createSubDoc({ draft, previousSubDoc });
      expect(strFromU8(unzipSync(subDoc)["word/document.xml"]!)).toContain(marked);
    });
  }
}

const formatted = (property: string, text: string) => t(text).replace("<w:r>", `<w:r><w:rPr>${property}</w:rPr>`);

test("a reviewer mark can extend across a boundary in draft formatting", () => {
  const property = "<w:smallCaps/>";
  const draftRuns = formatted(property, "Lights ") + t("glow.");
  const draft = buildDraft({ body: p(draftRuns, fn(1)), footnotes: { 1: "Lamp Act § 5." } });
  const before = createSubDoc({ draft }).subDoc;
  const previousSubDoc = editEntries(before, (xml) => xml.replace(draftRuns, formatted(property, "Lights glow.")));

  const { subDoc } = createSubDoc({ draft, previousSubDoc });
  expect(strFromU8(unzipSync(subDoc)["word/document.xml"]!)).toContain(formatted(property, "glow."));
});

for (const [original, reviewer] of [["strike", "dstrike"], ["dstrike", "strike"], ["smallCaps", "caps"], ["caps", "smallCaps"]]) {
  test(`reviewer ${reviewer} replaces draft ${original} on unchanged words`, () => {
    const text = "Lights glow.";
    const draftRun = formatted(`<w:${original}/>`, text);
    const reviewerRun = formatted(`<w:${reviewer}/>`, text);
    const draft = buildDraft({ body: p(draftRun, fn(1)), footnotes: { 1: "Lamp Act § 5." } });
    const before = createSubDoc({ draft }).subDoc;
    let previousSubDoc = editEntries(before, (xml) => xml.replace(draftRun, reviewerRun));

    for (const round of [2, 3]) {
      previousSubDoc = createSubDoc({ draft, previousSubDoc }).subDoc;
      expect(strFromU8(unzipSync(previousSubDoc)["word/document.xml"]!), `round ${round}`).toContain(reviewerRun);
    }
  });
}

test("a mark on repeated words moves with the full reviewer run", () => {
  const first = t("Lights ") + formatted("<w:i/>", "glow") + t(" brightly, then glow dimly.");
  const draftOf = (prefix: string) => buildDraft({ body: p(prefix + first, fn(1)), footnotes: { 1: "Lamp Act § 5." } });
  const before = createSubDoc({ draft: draftOf("") }).subDoc;
  const highlight = '<w:i/><w:highlight w:val="yellow"/>';
  const previousSubDoc = editEntries(before, (xml) => xml.replace(first, formatted(highlight, "Lights glow brightly,") + t(" then glow dimly.")));

  const { subDoc } = createSubDoc({ draft: draftOf(t("Now ")), previousSubDoc });
  const xml = strFromU8(unzipSync(subDoc)["word/document.xml"]!);
  expect(xml).toContain(formatted(highlight, "glow"));
  expect(xml).toContain(t(" then glow dimly."));
});

test("a reviewer highlight spans a separately formatted space", () => {
  const draftRuns = t("Lights") + formatted("<w:i/>", " ") + t("glow.");
  const draft = buildDraft({ body: p(draftRuns, fn(1)), footnotes: { 1: "Lamp Act § 5." } });
  const before = createSubDoc({ draft }).subDoc;
  const highlight = '<w:i/><w:highlight w:val="yellow"/>';
  const previousSubDoc = editEntries(before, (xml) => xml.replace(draftRuns, formatted(highlight, "Lights glow.")));

  const { subDoc } = createSubDoc({ draft, previousSubDoc });
  expect(strFromU8(unzipSync(subDoc)["word/document.xml"]!)).toContain(formatted(highlight, " "));
});

test("the reviewer run still anchors repeated words when a whole BTL becomes a part", () => {
  const oldSecond = t("Roe, Oils and ") + formatted("<w:i/>", "Oils") + t(" Wells 6 (1802).");
  const before = createSubDoc({
    draft: buildDraft({
      body: p(t("Lamps glow."), fn(1)) + p(t("Lamps glow."), fn(2)),
      footnotes: { 1: "Smith, Lamps 5 (1801).", 2: p("<w:r><w:footnoteRef/></w:r>", oldSecond) },
    }),
  }).subDoc;
  const highlight = '<w:highlight w:val="yellow"/>';
  const previousSubDoc = editEntries(before, (xml) => xml.replace(oldSecond, formatted(highlight, "Roe, Oils and Oils Wells") + t(" 6 (1802).")));
  const draft = buildDraft({
    body: p(t("Lamps glow."), fn(1)),
    footnotes: { 1: "Smith, Lamps 5 (1801); Roe, Oils and  Oils Wells 6 (1802)." },
  });

  const { subDoc } = createSubDoc({ draft, previousSubDoc });
  const [entry] = readBack(subDoc, { hasSourcing: true, showFormatting: true });
  expect(entry!.sources[1]!.fields["BTL part 2 of 2"]).toEqual(["{highlight=yellow:Roe, Oils and } {highlight=yellow:Oils}{highlight=yellow: Wells} 6 (1802)."]);
});

test("a highlight keeps its space inside the unchanged part of an edited BTL", () => {
  const btl = (pin: number) => t("See Green,") + formatted("<w:i/>", " ") + t(`Lamps, at ${pin} (1801).`);
  const draftOf = (pin: number) => buildDraft({ body: p(t("Lights glow."), fn(1)), footnotes: { 1: p(btl(pin)) } });
  const before = createSubDoc({ draft: draftOf(8) }).subDoc;
  const highlight = '<w:i/><w:highlight w:val="yellow"/>';
  const previousSubDoc = editEntries(before, (xml) => {
    const at = xml.lastIndexOf(btl(8));
    return xml.slice(0, at) + formatted(highlight, "See Green, Lamps, at 8 (1801).") + xml.slice(at + btl(8).length);
  });

  const { subDoc } = createSubDoc({ draft: draftOf(9), previousSubDoc });
  expect(strFromU8(unzipSync(subDoc)["word/document.xml"]!)).toContain(formatted(highlight, " "));
});

test("a removed source keeps the highlight that crosses its separator", () => {
  const draftOf = (runs: string) => buildDraft({ body: p(t("Lights glow."), fn(1)), footnotes: { 1: p(runs) } });
  const runs = t("See ") + formatted("<w:i/>", "Green") + t(", Lamps 5 (1801); Green, Wax 7 (1802).");
  const before = createSubDoc({ draft: draftOf(runs) }).subDoc;
  const highlight = '<w:i/><w:highlight w:val="yellow"/>';
  const previousSubDoc = editEntries(before, (xml) => xml.replace(runs, formatted(highlight, "See Green, Lamps 5 (1801); Green, Wax") + t(" 7 (1802).")));

  const { subDoc } = createSubDoc({ draft: draftOf(t("See Green, Wax 7 (1802).")), previousSubDoc });
  const [entry] = readBack(subDoc, { hasSourcing: true, showFormatting: true });
  expect(entry!.sources[1]!.fields["Old BTL part 1 of 2, round 1"]).toEqual(["{i highlight=yellow:See }{i highlight=yellow:Green}{i highlight=yellow:, Lamps 5 (1801);}", expect.stringContaining("couldn't match")]);
});
