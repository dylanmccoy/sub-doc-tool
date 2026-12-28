import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { readBack } from "./support/read-back";

test("a draft becomes a sub doc with one entry per numbered footnote, in article order", () => {
  const draft = buildDraft({
    body:
      p(t("Lanterns were taxed by weight."), fn(7), t(" Few towns objected"), fn(2), t(" at first.")) +
      p(t("The tax ended in 1911."), fn(5)),
    footnotes: { 2: "Second & last <notice>.", 5: "Third note.", 7: "First note." },
  });

  const { subDoc, entryCount, warnings } = createSubDoc({ draft });

  expect(entryCount).toBe(3);
  expect(warnings).toEqual([]);
  expect(readBack(subDoc)).toEqual([
    {
      heading: "FN 1",
      inNavigation: true,
      startsNewPage: true,
      fields: { "Full sentence": ["Lanterns were taxed by weight."], BTL: ["First note."], Sourcing: ["", "", ""] },
    },
    {
      heading: "FN 2",
      inNavigation: true,
      startsNewPage: true,
      fields: { "Full sentence": ["Few towns objected at first."], BTL: ["Second & last <notice>."], Sourcing: ["", "", ""] },
    },
    {
      heading: "FN 3",
      inNavigation: true,
      startsNewPage: true,
      fields: { "Full sentence": ["The tax ended in 1911."], BTL: ["Third note."], Sourcing: ["", "", ""] },
    },
  ]);
});
