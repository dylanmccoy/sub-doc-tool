import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editEntries } from "./support/edit-word";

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
