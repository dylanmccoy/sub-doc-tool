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

for (const [owner, changed] of [["the statute", false], ["this Article", true]] as const) {
  test(`a nested reference to ${owner}’s preceding footnote`, () => {
    const btl = `See this Article’s “discussion of ${owner}’s ‘preceding footnote’.”`;
    const before = readDraft(draftWith(btl)).footnotes;
    const after = readDraft(draftWith(btl, 6)).footnotes;
    expect(compare(before, after, 1).footnotes[1]).toMatchObject({
      change: { label: changed ? "Changed" : "Unchanged" },
      needsNewSignOffs: [changed],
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

const quotationCases = [
  {
    name: "an abbreviated year before a quotation",
    btl: "Under the '90s rule, see supra note 1. The report calls it 'final.'",
    linked: "Under the '90s rule, see supra [note 1 → FN 1]. The report calls it 'final.'",
    label: "Changed",
  },
  {
    name: "curly possessive apostrophes within single quotes",
    btl: "Oil Act § 7 (‘The lamps’ clocks are described supra note 1.’).",
    label: "Unchanged",
  },
  {
    name: "straight possessive apostrophes within single quotes",
    btl: "Oil Act § 7 ('The lamps' clocks are described supra note 1.').",
    label: "Unchanged",
  },
  {
    name: "a straight quote immediately after a colon",
    btl: "Oil Act § 7 (quoting:'See supra note 1.').",
    label: "Unchanged",
  },
  {
    name: "an English double quotation inside a low-high double quotation",
    btl: "Oil Act § 7 (quoting „The guide says “lamps” are described supra note 1.“).",
    label: "Unchanged",
  },
  {
    name: "an abbreviated reference inside single quotes",
    btl: "Oil Act § 7 (‘Consult fn. 1 for details.’).",
    label: "Unchanged",
  },
  {
    name: "separate single quotations before and after a genuine reference",
    btl: "Oil Act § 7 ('Lamps'); see supra note 1 (using the word 'wicks').",
    linked: "Oil Act § 7 ('Lamps'); see supra [note 1 → FN 1] (using the word 'wicks').",
    label: "Changed",
  },
  {
    name: "a curly s-ending quote followed by a genuine reference and a trailing possessive",
    btl: "See the ‘lamps’ rule; supra note 1; and the workers’.",
    linked: "See the ‘lamps’ rule; supra [note 1 → FN 1]; and the workers’.",
    label: "Changed",
  },
  {
    name: "a straight s-ending quote followed by a genuine reference and a trailing possessive phrase",
    btl: "See the 'lamps' rule; supra note 1; and the workers' Act.",
    linked: "See the 'lamps' rule; supra [note 1 → FN 1]; and the workers' Act.",
    label: "Changed",
  },
  {
    name: "a curly s-ending quote followed by a genuine reference and a new curly quote",
    btl: "See the ‘lamps’ rule; supra note 1; and ‘the wicks’.",
    linked: "See the ‘lamps’ rule; supra [note 1 → FN 1]; and ‘the wicks’.",
    label: "Changed",
  },
  {
    name: "a straight s-ending quote followed by a genuine reference and a new straight quote",
    btl: "See the 'lamps' rule; supra note 1; and 'the wicks'.",
    linked: "See the 'lamps' rule; supra [note 1 → FN 1]; and 'the wicks'.",
    label: "Changed",
  },
  {
    name: "a straight s-ending quote followed by a genuine reference and a second straight quote containing a possessive",
    btl: "See the 'lamps' rule; supra note 1; and 'The Judges' Rules, supra note 1.'.",
    linked: "See the 'lamps' rule; supra [note 1 → FN 1]; and 'The Judges' Rules, supra note 1.'.",
    label: "Changed",
  },
  {
    name: "a decade apostrophe inside straight single quotes",
    btl: "Oil Act § 7 ('In the '90s, see supra note 1.').",
    label: "Unchanged",
  },
  {
    name: "a leading elision apostrophe inside curly single quotes",
    btl: "Oil Act § 7 (‘See ’em, supra note 1.’).",
    label: "Unchanged",
  },
  {
    name: "a leading elision apostrophe inside straight single quotes",
    btl: "Oil Act § 7 ('See 'em, supra note 1.').",
    label: "Unchanged",
  },
  {
    name: "a plural possessive before a capitalized word inside curly single quotes",
    btl: "Oil Act § 7 (‘The Judges’ Rules, supra note 1.’).",
    label: "Unchanged",
  },
  {
    name: "a plural possessive before a capitalized word inside straight single quotes",
    btl: "Oil Act § 7 ('Workers' Comp. Act, supra note 1.').",
    label: "Unchanged",
  },
  {
    name: "a plural possessive before a digit inside curly single quotes",
    btl: "Oil Act § 7 (‘The lamps’ 2 rules, supra note 1.’).",
    label: "Unchanged",
  },
  {
    name: "a nested double quote starting with punctuation inside low-high quotes",
    btl: "Oil Act § 7 (quoting „See “(a)” supra note 1.“).",
    label: "Unchanged",
  },
  {
    name: "a nested double quote starting with single quotes inside low-high quotes",
    btl: "Oil Act § 7 (quoting „See “‘lamps’” and supra note 1.“).",
    label: "Unchanged",
  },
];

for (const { name, btl, linked, label } of quotationCases) {
  test(`footnote links and rechecks with ${name}`, () => {
    const before = draftWith(btl);
    const { subDoc } = createSubDoc({ draft: before });
    expect.soft(readBack(subDoc, { showLinks: true })[1]!.fields.BTL).toEqual([linked ?? btl]);
    const after = draftWith(btl, 6);
    const compared = compare(readDraft(before).footnotes, readDraft(after).footnotes, 1).footnotes[1]!;
    expect(compared.change.label).toBe(label);
    expect(compared.needsNewSignOffs.some(Boolean)).toBe(label === "Changed");
  });
}

