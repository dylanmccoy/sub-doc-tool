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
