import { expect, test } from "@playwright/test";
import { compare } from "../src/comparer";
import { createSubDoc } from "../src/create-sub-doc";
import { readDraft } from "../src/draft-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { readBack, readIndexTable } from "./support/read-back";

const quotePairs = [
  ["curly double quotes", "“", "”"],
  ["straight double quotes", '"', '"'],
  ["curly single quotes", "‘", "’"],
  ["straight single quotes", "'", "'"],
  ["guillemets", "«", "»"],
  ["low-high double quotes", "„", "“"],
] as const;

const draftWith = (btl: string, section = 5) =>
  buildDraft({
    body: p(t("Oil burns."), fn(1)) + p(t("Wax melts."), fn(2)),
    footnotes: { 1: `Lamp Act § ${section}.`, 2: btl },
  });

for (const [style, open, close] of quotePairs) {
  test(`references inside ${style} stay plain while outside references link`, () => {
    const quoted = `${open}See supra note 1.${close}`;
    const btl = `Oil Act § 7 (${quoted}); see supra note 1.`;
    const { subDoc } = createSubDoc({ draft: draftWith(btl) });
    expect(readBack(subDoc, { showLinks: true })[1]!.fields.BTL).toEqual([
      `Oil Act § 7 (${quoted}); see supra [note 1 → FN 1].`,
    ]);
  });

  test(`a changed footnote mentioned only inside ${style} requires no new sign-offs`, () => {
    const btl = `Oil Act § 7 (${open}See supra note 1.${close}).`;
    const before = draftWith(btl);
    const draft = draftWith(btl, 6);
    const round1 = createSubDoc({ draft: before });
    const round2 = createSubDoc({ draft, previousSubDoc: round1.subDoc });
    expect(readIndexTable(round2.subDoc, "All footnotes")[1]![2]).toEqual(["Unchanged"]);
    expect(compare(readDraft(before).footnotes, readDraft(draft).footnotes, 1).footnotes[1]).toMatchObject({
      change: { label: "Unchanged" },
      needsNewSignOffs: [false],
    });
  });
}

test("references outside a quotation still require new sign-offs when their target changes", () => {
  const btl = "Oil Act § 7 (‘See the appendix.’); see supra note 1.";
  const before = readDraft(draftWith(btl)).footnotes;
  const after = readDraft(draftWith(btl, 6)).footnotes;
  expect(compare(before, after, 1).footnotes[1]).toMatchObject({
    change: { label: "Changed" },
    needsNewSignOffs: [false, true],
  });
});

