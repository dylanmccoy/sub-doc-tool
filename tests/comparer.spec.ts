import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { compare } from "../src/comparer";
import { readDraft, type Footnote } from "../src/draft-reader";
import type { AnswerKey } from "./known-answer/answer-key";
import { findLocalArticle, makeFullLengthPair } from "./known-answer/full-length";
import { citesItself, splitSources } from "../src/sources";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { countPlaced, fromKey } from "./support/placed-sources";
import { makeRandomPair } from "./support/random-drafts";

/** A footnote as "sentence | BTL", or "ATL | full sentence | BTL". */
function footnotes(...all: string[]): Footnote[] {
  return all.map((one, i) => {
    const parts = one.split(" | ");
    const [atl, btl] = [parts[0]!.trim(), parts.at(-1)!];
    const fullSentence = parts.length === 3 ? parts[1]! : atl;
    return { number: i + 1, atl, fullSentence, btl, formats: { atl: [], fullSentence: [], btl: [] }, sources: splitSources({ text: btl, formats: [] }) };
  });
}

/** Each footnote as "old number > new number label", with "-" for none. The deleted ones come last. */
function seen(before: Footnote[], now: Footnote[]): string[] {
  const { footnotes, deleted } = compare(before, now, 1);
  return [
    ...footnotes.map(({ previous, change }, i) => {
      expect(change.previousNumber).toBe(previous === undefined ? undefined : before[previous]!.number);
      return `${change.previousNumber ?? "-"} > ${now[i]!.number} ${change.label}`;
    }),
    ...deleted.map(({ previous, change }) => {
      expect(change.previousNumber).toBe(before[previous]!.number);
      return `${change.previousNumber} > - ${change.label}`;
    }),
  ];
}

const cases: [name: string, before: string[], now: string[], expected: string[]][] = [
  ["nothing changed", ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6."], ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6."], ["1 > 1 Unchanged", "2 > 2 Unchanged"]],
  [
    "one added footnote renumbers the later ones",
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6."],
    ["Wax melts. | Moss 7.", "Lamps glow. | Doe 5.", "Oils burn. | Roe 6."],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Renumbered"],
  ],
  ["a deleted footnote", ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6."], ["Oils burn. | Roe 6."], ["2 > 1 Renumbered", "1 > - Deleted"]],
  [
    "a footnote that moved",
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Oils burn. | Roe 6.", "Wax melts. | Moss 7.", "Lamps glow. | Doe 5."],
    ["2 > 1 Renumbered", "3 > 2 Renumbered", "1 > 3 Renumbered"],
  ],
  ["an edited footnote", ["Lamps glow. | Doe 5."], ["Lamps glow. | Doe 6."], ["1 > 1 Changed"]],
  [
    "repeated footnotes are told apart by their sentences, even when they change places",
    ["Lamps glow. | Doe 5.", "Oils burn. | Doe 5.", "Wax melts. | Doe 5."],
    ["Wax melts. | Doe 5.", "Lamps glow. | Doe 5.", "Oils burn. | Doe 5."],
    ["3 > 1 Renumbered", "1 > 2 Renumbered", "2 > 3 Renumbered"],
  ],
  [
    "one of several repeated footnotes was deleted",
    ["Lamps glow. | Doe 5.", "Oils burn. | Doe 5.", "Wax melts. | Doe 5."],
    ["Lamps glow. | Doe 5.", "Wax melts. | Doe 5."],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "2 > - Deleted"],
  ],
  [
    "one more of several repeated footnotes was added",
    ["Lamps glow. | Doe 5.", "Oils burn. | Id."],
    ["Lamps glow. | Doe 5.", "Oils burn. | Id.", "Wax melts. | Id."],
    ["1 > 1 Unchanged", "2 > 2 Unchanged", "- > 3 New"],
  ],
  [
    "repeated footnotes on the same sentence are told apart by their ATLs",
    ["Lamps glow, | Lamps glow, oils burn. | Doe 5.", "oils burn. | Lamps glow, oils burn. | Doe 5."],
    ["Wax melts. | Roe 6.", "Lamps glow, | Lamps glow, oils burn. | Doe 5.", "oils burn. | Lamps glow, oils burn. | Doe 5."],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Renumbered"],
  ],
  [
    "repeated footnotes on repeated sentences are matched by the footnotes around them",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "See below. | Id.", "Oils burn. | Roe, Wicks 9 (1850).", "See below. | Id.", "Wax melts. | Moss 7."],
    ["Oils burn. | Roe, Wicks 9 (1850).", "See below. | Id.", "Wax melts. | Moss 7.", "Lamps glow. | Doe, Lamps 5 (1801).", "See below. | Id."],
    ["3 > 1 Renumbered", "4 > 2 Renumbered", "5 > 3 Renumbered", "1 > 4 Renumbered", "2 > 5 Renumbered"],
  ],
  [
    "it isn't certain which of two identical footnotes is left",
    ["Lamps glow. | Doe 5.", "See below. | Id.", "See below. | Id.", "Oils burn. | Roe 6."],
    ["Lamps glow. | Doe 5.", "See below. | Id.", "Oils burn. | Roe 6."],
    ["1 > 1 Unchanged", "2 > 2 Unsure", "4 > 3 Renumbered", "3 > - Deleted"],
  ],
  [
    "a repeated footnote whose sentence changed is matched by its position",
    ["Lamps glow. | Doe 5.", "Oils burn. | Id.", "Wax melts. | Roe 6.", "Tar sticks. | Id."],
    ["Lamps glow. | Doe 5.", "Most oils burn. | Id.", "Wax melts. | Roe 6.", "Tar sticks. | Id."],
    ["1 > 1 Unchanged", "2 > 2 Changed", "3 > 3 Unchanged", "4 > 4 Unchanged"],
  ],
  [
    "a repeated footnote on another sentence, in another position, is not the same one",
    ["Lamps glow. | Doe 5.", "Oils burn. | Id.", "Wax melts. | Roe 6.", "Tar sticks. | Moss 7."],
    ["Lamps glow. | Doe 5.", "Wax melts. | Roe 6.", "Tar sticks. | Moss 7.", "Glass breaks. | Id."],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "4 > 3 Renumbered", "- > 4 New", "2 > - Deleted"],
  ],
  [
    "two repeated footnotes whose sentences both changed and only one has a word in common",
    ["Lamps glow. | Doe 5.", "Oils burn. | Id.", "Tar sticks. | Id.", "Wax melts. | Roe 6."],
    ["Lamps glow. | Doe 5.", "Tar is sticky. | Id.", "Glass breaks. | Id.", "Wax melts. | Roe 6."],
    ["1 > 1 Unchanged", "3 > 2 Unsure", "- > 3 New", "4 > 4 Unchanged", "2 > - Deleted"],
  ],
  ["the same citation on a changed sentence that moved", ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6."], ["Most oils burn. | Roe 6.", "Lamps glow. | Doe 5."], ["2 > 1 Changed", "1 > 2 Renumbered"]],
  [
    "a repeated citation that is gone from one sentence and now on a different one",
    ["Lamps glow. | Doe 5.", "Oils burn. | Doe 5.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe 5.", "Wax melts. | Moss 7.", "Glass breaks. | Doe 5."],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "- > 3 New", "2 > - Deleted"],
  ],
  ["words without a citation on a changed sentence that moved", ["Lamps glow. | Emphasis added.", "Oils burn. | Roe 6."], ["Oils burn. | Roe 6.", "Wax melts. | Emphasis added."], ["2 > 1 Renumbered", "- > 2 New", "1 > - Deleted"]],
  [
    "the ATL is shorter, because a footnote was added before it in the sentence",
    ["Lamps glow and dim. | Doe 5."],
    ["Lamps glow | Lamps glow and dim. | Roe 6.", "and dim. | Lamps glow and dim. | Doe 5."],
    ["- > 1 New", "1 > 2 Changed"],
  ],
  ["an Id. that follows another footnote now", ["Lamps glow. | Doe 5.", "Oils burn. | Id. at 6."], ["Lamps glow. | Doe 5.", "Wax melts. | Roe 6.", "Oils burn. | Id. at 6."], ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Changed"]],
  [
    "an Id. after an Id. that follows another footnote now",
    ["Lamps glow. | Doe 5.", "Oils burn. | See id. at 6.", "Tar sticks. | Ibid 7."],
    ["Oils burn. | See id. at 6.", "Tar sticks. | Ibid 7."],
    ["2 > 1 Changed", "3 > 2 Changed", "1 > - Deleted"],
  ],
  ...[["Roe, Wicks 9 (1850)."], []].map((first, i): (typeof cases)[number] => [
    `an Id. behind a footnote that cites nothing, when the source before it was ${i === 0 ? "replaced" : "deleted"}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Oil was scarce in 1801.", "Tar sticks. | Id. at 7."],
    [...first.map((btl) => `Lamps glow. | ${btl}`), "Oils burn. | Oil was scarce in 1801.", "Tar sticks. | Id. at 7."],
    i === 0 ? ["1 > 1 Changed", "2 > 2 Unchanged", "3 > 3 Changed"] : ["2 > 1 Renumbered", "3 > 2 Changed", "1 > - Deleted"],
  ]),
  ...["The Act took effect on May 5, 1801.", "Whether lamps v. Oils goes on.", "Lamps glow (emphasis added in 1802).", "Section 5 took effect in 12 towns in 1801."].map((btl): (typeof cases)[number] => [
    `an Id. behind words that only look a bit like a citation: ${btl}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["Lamps glow. | Moss, Tar 7 (1805).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["1 > 1 Changed", "2 > 2 Unchanged", "3 > 3 Changed"],
  ]),
  ...["See infra Part II.", "See supra Part I.A.", "See infra Table 1.", "See infra Appendix A.", "Supra Part II, supra note 9.", "See supra note 9 and accompanying text.", "See (n 9).", "See infra Part II (discussing Lamp v. Oil, 34 Inv. Rep. 5 (1850))."].map((btl): (typeof cases)[number] => [
    `an Id. behind words that only point to a place in the article: ${btl}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["Lamps glow. | Moss, Tar 7 (1805).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["1 > 1 Changed", "2 > 2 Unchanged", "3 > 3 Changed"],
  ]),
  ...["See infra Part II; id. at 7.", "See infra Part II. See also id. at 7."].map((btl): (typeof cases)[number] => [
    `an Id. behind a pointer in the same footnote: ${btl}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", `Oils burn. | ${btl}`],
    ["Lamps glow. | Moss, Tar 7 (1805).", `Oils burn. | ${btl}`],
    ["1 > 1 Changed", "2 > 2 Changed"],
  ]),
  [
    "an Id. behind a source of its own footnote",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | See infra Part II; Roe, supra note 9, at 4; id. at 7."],
    ["Lamps glow. | Moss, Tar 7 (1805).", "Oils burn. | See infra Part II; Roe, supra note 9, at 4; id. at 7."],
    ["1 > 1 Changed", "2 > 2 Unchanged"],
  ],
  [
    "an Id. behind a footnote with nothing but content the tool can't compare",
    ["Lamps glow. | [content not copied]", "Oils burn. | Id. at 7."],
    ["Lamps glow. | [content not copied]", "Oils burn. | Id. at 7."],
    ["1 > 1 Changed", "2 > 2 Changed"],
  ],
  ["an Id without its period", ["Lamps glow. | Doe 5.", "Oils burn. | Id at 7."], ["Lamps glow. | Roe 6.", "Oils burn. | Id at 7."], ["1 > 1 Changed", "2 > 2 Changed"]],
  ...["Roe, supra note 9, at 4.", "Roe, Moss & Hale, supra note 9.", "Roe, ‘Wicks’ (n 9) 5.", "See infra Part II; Roe, supra note 9.", "Roe, Wicks 9 (1850).", "See Lamp v. Oil, 34 Inv. Rep. 5 (1850).", "42 U.S.C. § 5.", "Lamps glow. See Roe, Wicks 9 (1850).", "Lamp Act § 5."].map((btl): (typeof cases)[number] => [
    `an Id. behind a footnote that cites something of its own: ${btl}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    [`Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["2 > 1 Renumbered", "3 > 2 Renumbered", "1 > - Deleted"],
  ]),
  ...["[symbol]", "[equation]", "[image]", "[object]", "[content not copied]"].map((shown): (typeof cases)[number] => [
    `what the tool shows as ${shown} could be something else now`,
    [`Lamps glow. | Lamps with ${shown} 5 oils. Lamp Act § 4.`, `Oils ${shown} burn. | Roe 6.`, "Wax melts. | Moss 7."],
    [`Lamps glow. | Lamps with ${shown} 5 oils. Lamp Act § 4.`, `Oils ${shown} burn. | Roe 6.`, "Wax melts. | Moss 7."],
    ["1 > 1 Changed", "2 > 2 Changed", "3 > 3 Unchanged"],
  ]),
  ["an Id. that still follows the same footnote", ["Wax melts. | Roe 6.", "Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Id."], ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Id."], ["2 > 1 Renumbered", "3 > 2 Renumbered", "1 > - Deleted"]],
  [
    "a cross-reference whose number is a different footnote now",
    ["Lamps glow. | Doe 5.", "Oils burn. | Doe, supra note 1, at 4."],
    ["Wax melts. | Roe 6.", "Lamps glow. | Doe 5.", "Oils burn. | Doe, supra note 1, at 4."],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Changed"],
  ],
  [
    "a cross-reference whose number is still the same footnote",
    ["Lamps glow. | Doe 5.", "Oils burn. | Doe, supra note 1, at 4."],
    ["Lamps glow. | Doe 5.", "Wax melts. | Roe 6.", "Oils burn. | Doe, supra note 1, at 4."],
    ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Renumbered"],
  ],
  [
    "a cross-reference in a form the tool doesn't link",
    ["Lamps glow. | Doe 5.", "Oils burn. | Doe, supra, note 1. See also footnote 1."],
    ["Wax melts. | Roe 6.", "Lamps glow. | Doe 5.", "Oils burn. | Doe, supra, note 1. See also footnote 1."],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Changed"],
  ],
  ...["See fn. 1.", "See n. 1 above.", "See n.1.", "Doe, n. 1 supra, at 9.", "See FN 1.", "See nn. 1–2.", "Doe, Lamps 5, n. 1 above."].map((btl): (typeof cases)[number] => [
    `a cross-reference in another form: ${btl}`,
    ["Lamps glow. | Doe 5.", `Oils burn. | ${btl}`],
    ["Wax melts. | Roe 6.", "Lamps glow. | Doe 5.", `Oils burn. | ${btl}`],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Changed"],
  ]),
  ...["Doe, 5 Inv. L. Rev. 4, 34 n.1.", "Doe, 5 Inv. L. Rev. 4, 34 & nn.1–2."].map((btl): (typeof cases)[number] => [
    `a note in the source itself isn't a cross-reference: ${btl}`,
    ["Lamps glow. | Doe 5.", `Oils burn. | ${btl}`],
    ["Wax melts. | Roe 6.", "Lamps glow. | Doe 5.", `Oils burn. | ${btl}`],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Renumbered"],
  ]),
  ...["See the case cited in the preceding note.", "See the previous footnote.", "See the last two notes.", "See the note above.", "See the above note.", "See the note just above.", "See the note directly above.", "See the note before this one."].map((btl): (typeof cases)[number] => [
    `a mention of the footnote before it, which was replaced: ${btl}`,
    ["Lamps glow. | Doe 5.", `Oils burn. | ${btl}`, "Wax melts. | Moss 7."],
    ["Lamps glow. | Roe 6.", `Oils burn. | ${btl}`, "Wax melts. | Moss 7."],
    ["1 > 1 Changed", "2 > 2 Changed", "3 > 3 Unchanged"],
  ]),
  [
    "a mention of the footnote after it, when one was added there",
    ["Lamps glow. | See the next note.", "Oils burn. | See the preceding note.", "Wax melts. | See the preceding note."],
    ["Lamps glow. | See the next note.", "Tar sticks. | Roe 6.", "Oils burn. | See the preceding note.", "Wax melts. | See the preceding note."],
    // The last one refers to a footnote that refers to another one now.
    ["1 > 1 Changed", "- > 2 New", "2 > 3 Changed", "3 > 4 Changed"],
  ],
  [
    "a mention of the note after this one, when a footnote was added there",
    ["Lamps glow. | See the note after this one.", "Oils burn. | Doe 5."],
    ["Lamps glow. | See the note after this one.", "Wax melts. | Roe 6.", "Oils burn. | Doe 5."],
    ["1 > 1 Changed", "- > 2 New", "2 > 3 Renumbered"],
  ],
  [
    "the second of two cross-references, whose footnote was replaced",
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "Wax melts. | See n. 1 and n. 2."],
    ["Lamps glow. | Doe 5.", "Tar sticks. | Moss 7.", "Wax melts. | See n. 1 and n. 2."],
    ["1 > 1 Unchanged", "- > 2 New", "3 > 3 Changed", "2 > - Deleted"],
  ],
  ["a mention of a footnote before the first one", ["Lamps glow. | See the preceding note."], ["Lamps glow. | See the preceding note."], ["1 > 1 Unchanged"]],
  [
    "a footnote inside a range of cross-references was replaced",
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "Wax melts. | Moss 7.", "Tar sticks. | See supra notes 1–3."],
    ["Lamps glow. | Doe 5.", "Glass breaks. | Reed 8.", "Wax melts. | Moss 7.", "Tar sticks. | See supra notes 1–3."],
    ["1 > 1 Unchanged", "- > 2 New", "3 > 3 Unchanged", "4 > 4 Changed", "2 > - Deleted"],
  ],
  [
    "a cross-reference in the sentence",
    ["Lamps glow. | Doe 5.", "Oils burn, as note 1 says. | Roe 6."],
    ["Wax melts. | Moss 7.", "Lamps glow. | Doe 5.", "Oils burn, as note 1 says. | Roe 6."],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Changed"],
  ],
  ["footnotes without a sentence are matched only by what they cite or their position", [" | Id.", "Lamps glow. | Doe 5.", " | Roe 6."], ["Lamps glow. | Doe 5.", " | Id.", "Wax melts. | Moss 7.", " | Roe 6."], ["2 > 1 Renumbered", "- > 2 New", "- > 3 New", "3 > 4 Renumbered", "1 > - Deleted"]],
];
for (const [name, before, now, expected] of cases) test(name, () => expect(seen(footnotes(...before), footnotes(...now))).toEqual(expected));

const GLASS = "Ruth Roe, Glass and Its Many Uses in the Harbor, 5 Inv. L. Rev. 4, 9 (1801).";
const SMITH = "Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999).";
/** Edits, moves and look-alikes. */
const edits: [name: string, before: string[], now: string[], expected: string[]][] = [
  ...["42 U.S.C. § 1983", "12 INV. CODE § 9", "N.Y. Gen. Bus. Law § 349"].map((statute): (typeof edits)[number] => [
    `a moved short sentence shares only a statute while the case changed: ${statute}`,
    [`The court agreed. | ${statute}; Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).`, "Wax melts. | Moss 7."],
    ["Wax melts. | Moss 7.", `The court agreed. | ${statute}; Brown v. Green, 88 F.3d 21 (2d Cir. 1999).`],
    ["2 > 1 Renumbered", "1 > 2 Unsure"],
  ]),
  ...[[], ["Police may look inside a vehicle without a warrant. | Reed 8."]].map((added): (typeof edits)[number] => [
    `a moved citation with only the form of its old sentence in common and ${added.length} other candidates`,
    [`The court held that the search of the car was lawful. | ${SMITH}`, "Wax melts. | Moss 7."],
    [...added, "Wax melts. | Moss 7.", `The court held that the sale of the farm was void. | ${SMITH}`],
    added.length ? ["- > 1 New", "2 > 2 Unchanged", "1 > 3 Unsure"] : ["2 > 1 Renumbered", "1 > 2 Unsure"],
  ]),
  [
    "an Id. shares the form of its old sentence but two of five telling words changed",
    ["Wax melts. | Moss 7.", "The court held that the senate of the winter was reversed. | Id."],
    ["Wax melts. | Roe 8.", "The court held that the senate of the storms was proved. | Id."],
    ["1 > 1 Changed", "2 > 2 Unsure"],
  ],
  [
    "a moved short citation with two notes in the source itself",
    ["Lamps in every town glow at night. | Doe, 5 Inv. L. Rev. 4, 34 n.3 & n.4.", "Oils burn. | Roe 6."],
    ["Oils burn. | Roe 6.", "Lamps in every city glow at night. | Doe, 5 Inv. L. Rev. 4, 34 n.3 & n.4."],
    ["2 > 1 Renumbered", "1 > 2 Changed"],
  ],
  ...[
    ["34 n.3 & n.4", "Unchanged"],
    ["34 n.3 and n.4", "Unchanged"],
    ["34 n.3 & n.4 above", "Changed"],
    ["34 n.3 and n.4 below", "Changed"],
    ["supra n.3 & n.4", "Changed"],
    ["34 n.3 & n.4, supra", "Changed"],
    ["34 n.3 & n.4 (above)", "Changed"],
    ["34 n. 3 and n. 4 of this article", "Changed"],
    ["34 n.3 and n.4 immediately above", "Changed"],
  ].map(([where, label]): (typeof edits)[number] => {
    const one = `Lamps glow. | Doe, 5 Inv. L. Rev. 4, ${where}.`;
    const common = [one, "Oils burn. | Roe 6.", "Wax melts. | Moss 7."];
    return [`a second short note after ${where}`, [...common, "Tar sticks. | Ash 3."], [...common, "Tar sticks. | Hale 9."],
      [`1 > 1 ${label}`, "2 > 2 Unchanged", "3 > 3 Unchanged", "4 > 4 Changed"]];
  }),
  ["a completely rewritten BTL on the same sentence", ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Roe 6."], ["Lamps glow. | Moss, Wicks 77.", "Oils burn. | Roe 6."], ["1 > 1 Changed", "2 > 2 Unchanged"]],
  [
    "a completely rewritten BTL on the same sentence, which moved",
    ["Lamps in every town glow. | Doe, Lamps 5 (1801).", "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Oils burn. | Roe 6.", "Wax melts. | Moss 7.", "Lamps in every town glow. | Hale, Wicks 77."],
    ["2 > 1 Renumbered", "3 > 2 Renumbered", "1 > 3 Changed"],
  ],
  [
    "a completely rewritten BTL on a short sentence in another place",
    ["This is so. | Doe, Lamps 5 (1801).", "Oils burn. | Roe 6."],
    ["Oils burn. | Roe 6.", "This is so. | Hale, Wicks 77."],
    ["2 > 1 Renumbered", "1 > 2 Unsure"],
  ],
  [
    "both the sentence and the BTL replaced, in the same place",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Tar sticks. | Hale, Ice 88.", "Wax melts. | Moss 7."],
    ["1 > 1 Unchanged", "- > 2 New", "3 > 3 Unchanged", "2 > - Deleted"],
  ],
  [
    "a few words of the sentence changed, and a number that may be a page or a part of the title",
    ["Most lamps in town glow at night. | Doe, Lamps 5 (1801)."],
    ["Many lamps in town glow at night. | Doe, Lamps 9 (1801)."],
    ["1 > 1 Unsure"],
  ],
  [
    "the same source with another page, on another sentence",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Roe 6."],
    ["Oils burn. | Roe 6.", "Wax melts slowly. | Doe, Lamps 9 (1801)."],
    ["2 > 1 Renumbered", "1 > 2 Unsure"],
  ],
  [
    "a similar sentence and BTL in another place",
    ["Section 5 of the act bars oil lamps. | Lamp Act § 5.", "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Oils burn. | Roe 6.", "Wax melts. | Moss 7.", "Section 8 of the act bars oil lamps. | Lamp Act § 8."],
    ["2 > 1 Renumbered", "3 > 2 Renumbered", "1 > 3 Unsure"],
  ],
  [
    "a lightly edited sentence with a completely different BTL",
    ["Most lamps in town glow at night. | Doe, Lamps 5 (1801)."],
    ["Many lamps in town glow at night. | Hale, Ice 88."],
    ["1 > 1 Unsure"],
  ],
  [
    "two edited footnotes in one sentence are told apart by their ATLs",
    ["Lamps glow, | Lamps glow, but oils burn. | Doe, Lamps 5.", "but oils burn. | Lamps glow, but oils burn. | Roe, Oils 6."],
    ["Lamps glow, | Lamps glow, but oils burn. | Hale, Ice 88.", "but oils burn. | Lamps glow, but oils burn. | Moss, Tar 99."],
    ["1 > 1 Changed", "2 > 2 Changed"],
  ],
  [
    "two edited footnotes in one sentence that seem to have changed places",
    ["Lamps glow, | Lamps glow, but oils burn. | Doe, Lamps 5.", "but oils burn. | Lamps glow, but oils burn. | Roe, Oils 6."],
    ["Lamps glow, | Lamps glow, but oils burn. | Roe, Oils 7.", "but oils burn. | Lamps glow, but oils burn. | Doe, Lamps 8."],
    ["1 > 1 Unsure", "2 > 2 Unsure"],
  ],
  [
    "one of two footnotes on the same words is left, with a new BTL",
    ["Lamps glow. | Doe, Lamps 5.", "Lamps glow. | Roe, Oils 6."],
    ["Lamps glow. | Hale, Ice 88."],
    ["1 > 1 Unsure", "2 > - Deleted"],
  ],
  [
    "the first mark of a sentence is gone, and the BTL at its end is different",
    ["Lamps glow, | Lamps glow, but oils burn. | Doe, Lamps 5.", "but oils burn. | Lamps glow, but oils burn. | Roe, Oils 6."],
    ["Lamps glow, but oils burn. | Hale, Ice 88."],
    ["2 > 1 Unsure", "1 > - Deleted"],
  ],
  [
    "a BTL that moved to a sentence whose own footnote is gone",
    ["Lamps in every town glow. | Doe, Lamps 5 (1801).", "Oils in every shop burn. | Roe, Oils 6 (1802)."],
    ["Lamps in every town glow. | Roe, Oils 6 (1802)."],
    ["1 > 1 Unsure", "2 > - Deleted"],
  ],
  [
    "a BTL that moved with a small edit, and a new one on its old sentence",
    ["Lamps in every town glow. | Doe, Lamps of the Harbor 5 (1801)."],
    ["Lamps in every town glow. | Hale, Ice 88.", "Oils burn in every shop. | Doe, Lamps of the Harbor 9 (1801)."],
    ["1 > 1 Unsure", "- > 2 New"],
  ],
  [
    "a cross-reference that was renumbered on an edited sentence",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils in every town burn. | Doe, supra note 1, at 9."],
    ["Wax melts. | Moss 7.", "Lamps glow. | Doe, Lamps 5 (1801).", "Oils in most towns burn. | Doe, supra note 2, at 9."],
    ["- > 1 New", "1 > 2 Renumbered", "2 > 3 Changed"],
  ],
  [
    "cross-references alone don't show which footnote it is",
    ["Lamps in every town glow at night. | See supra note 9.", "Oils burn. | Roe 6."],
    ["Oils burn. | Roe 6.", "Lamps in every town glow by day. | See supra note 12."],
    ["2 > 1 Renumbered", "1 > 2 Unsure"],
  ],
  [
    "a split: each part has one of the sources",
    ["Lamps glow and oils burn. | Doe, Lamps 5 (1801); Roe, Oils 6 (1802)."],
    ["Lamps glow | Lamps glow and oils burn. | Doe, Lamps 5 (1801).", "and oils burn. | Lamps glow and oils burn. | Roe, Oils 6 (1802)."],
    ["- > 1 New", "1 > 2 Unsure"],
  ],
  [
    "footnotes around an edited one were also edited",
    ["Lamps glow. | Doe, Lamps 5.", "Oils burn. | Roe, Oils 6.", "Wax melts. | Moss, Wax 7."],
    ["Lamps glow. | Doe, Lamps 55.", "Oils burn. | Roe, Oils 66.", "Wax melts. | Moss, Wax 77."],
    ["1 > 1 Changed", "2 > 2 Changed", "3 > 3 Changed"],
  ],
  [
    "a footnote that still has its number, but was rewritten, is behind a cross-reference",
    ["Lamps glow. | Doe, Lamps 5.", "Oils burn. | Doe, supra note 1, at 4.", "Tar sticks. | See supra note 4.", "Wax melts. | Moss, Wax 7 (1801)."],
    ["Lamps glow. | Hale, Ice 88.", "Oils burn. | Doe, supra note 1, at 4.", "Tar sticks. | See supra note 4.", "Wax melts. | Moss, Wax 9 (1801)."],
    ["1 > 1 Changed", "2 > 2 Changed", "3 > 3 Changed", "4 > 4 Changed"],
  ],
  [
    "notes in the source itself, on a sentence that moved and changed a little",
    ["Lamps in every town glow at night. | Jane Doe, Lamps, 5 Inv. L. Rev. 4, 34 n.3 & n.4.", "Oils burn. | Roe 6."],
    ["Oils burn. | Roe 6.", "Lamps in every city glow at night. | Jane Doe, Lamps, 5 Inv. L. Rev. 4, 34 n.3 & n.4."],
    ["2 > 1 Renumbered", "1 > 2 Changed"],
  ],
  ...[
    ["The court of appeals held that the search of the car was lawful. | See Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).", "The court of appeals held that the sale of the farm was void. | See Brown v. Green, 88 F.3d 21 (2d Cir. 1999)."],
    ["The act defines a covered lamp broadly. | 17 U.S.C. § 101.", "The act defines a fair use narrowly. | 17 U.S.C. § 107."],
  ].map(([before, now]): (typeof edits)[number] => [
    `other sources that only have the form of a citation in common: ${now}`,
    ["Lamps glow. | Doe 5.", before!, "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe 5.", now!, "Wax melts. | Moss 7."],
    ["1 > 1 Unchanged", "2 > 2 Unsure", "3 > 3 Unchanged"],
  ]),
  [
    "one of the sources behind a cross-reference is gone",
    ["Lamps glow. | See Jane Doe, Lamps and Their Uses, 12 Inv. L. Rev. 34 (1804); Richard Roe, Harbor Oils and Wicks, 55 Inv. L. Rev. 7 (1803).", "Ice cracks. | Doe, supra note 1, at 36."],
    ["Lamps glow. | See Richard Roe, Harbor Oils and Wicks, 55 Inv. L. Rev. 7 (1803).", "Ice cracks. | Doe, supra note 1, at 36."],
    ["1 > 1 Changed", "2 > 2 Changed"],
  ],
  [
    "only a page changed behind a cross-reference",
    ["Lamps glow. | Jane Doe, Lamps 34 (1804).", "Ice cracks. | Doe, supra note 1, at 36."],
    ["Lamps glow. | Jane Doe, Lamps 35 (1804).", "Ice cracks. | Doe, supra note 1, at 36."],
    ["1 > 1 Changed", "2 > 2 Changed"],
  ],
  [
    "a source was added behind a cross-reference",
    ["Lamps glow. | Jane Doe, Lamps 34 (1804).", "Ice cracks. | Doe, supra note 1, at 36."],
    ["Lamps glow. | Jane Doe, Lamps 34 (1804). See also Hale, Ice 9.", "Ice cracks. | Doe, supra note 1, at 36."],
    ["1 > 1 Changed", "2 > 2 Unchanged"],
  ],
  ...[["Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).", "Smith v. Brown, 12 F.3d 45 (2d Cir. 1999)."], ["Doe, Lamps 5.", "Roe, Lamps 5."], ["17 U.S.C. § 101.", "17 U.S.C. § 107."]].map(([before, now]): (typeof edits)[number] => [
    `a single word or number that can mean another source, behind a cross-reference: ${now}`,
    [`Lamps glow. | ${before}`, "Ice cracks. | See supra note 1."],
    [`Lamps glow. | ${now}`, "Ice cracks. | See supra note 1."],
    ["1 > 1 Changed", "2 > 2 Changed"],
  ]),
  ...[
    ["See Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).", "See Brown v. Green, 88 F.3d 21 (2d Cir. 1999)."],
    ["Id. at 5.", "Id. at 9."],
    ["Doe, supra note 1.", "Roe, supra note 2."],
  ].map(([before, now]): (typeof edits)[number] => [
    `a short sentence that is also somewhere else: ${now}`,
    ["Lamps glow. | Doe 5.", `The court agreed. | ${before}`, "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", `The court agreed. | ${now}`, "Wax melts. | Moss 7."],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "2 > 3 Unsure", "4 > 4 Unchanged"],
  ]),
  [
    "one of two sources replaced, on a short sentence that moved",
    ["Lamps glow. | Doe 5.", "The court agreed. | Hale, Ice Report 20 (1860); Ash, Tar Diary 2 (1861).", "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "The court agreed. | Hale, Ice Report 20 (1860); Reed, Wick Ledger 9 (1863).", "Wax melts. | Moss 7."],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "2 > 3 Changed", "4 > 4 Unchanged"],
  ],
  [
    "an Id. on a sentence that only has the form of the old one",
    ["Lamps glow. | Doe 5.", "The court of appeals held that the search of the car was lawful. | Id.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe 5.", "Ice cracks. | Hale 9.", "The court of appeals held that the sale of the farm was void. | Id.", "Wax melts. | Moss 7."],
    ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Unsure", "3 > 4 Renumbered"],
  ],
  ...[
    ["See United States v. Jones, 12 F.3d 45 (2d Cir. 1999).", "See United States v. Brown, 88 F.3d 21 (2d Cir. 1999)."],
    ["See Smith v. United States, 12 F.3d 45 (2d Cir. 1999).", "See Brown v. United States, 88 F.3d 21 (2d Cir. 1999)."],
    ["See United States v. Jones, 12 F.3d 45 (2d Cir. 1999).", "See United States v. Jones, 88 F.3d 21 (2d Cir. 1999)."],
    ["See United States v. Jones, 12 F.3d 45 (2d Cir. 1999).", "See United States v. Jones, 12 F.3d 99 (2d Cir. 1999)."],
    ["See Oil Commission, Lamp Report 5 (1801).", "See Oil Commission, Lamp Report 6 (1801)."],
    ["Jane Doe, Lamps, https://lamps.test (on file; Last visited May 2, 2024).", "Richard Roe, Lamps, https://oils.test (on file; Last visited May 2, 2024)."],
  ].flatMap(([before, now]): (typeof edits)[number][] => [
    [
      `another source that shares a name or a form, on a short sentence that moved: ${before} ${now}`,
      ["Lamps glow. | Doe 5.", `The court agreed. | ${before}`, "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
      ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", `The court agreed. | ${now}`, "Wax melts. | Moss 7."],
      ["1 > 1 Unchanged", "3 > 2 Renumbered", "2 > 3 Unsure", "4 > 4 Unchanged"],
    ],
    [
      `another source that shares a name or a form, on a similar sentence in the same place: ${before} ${now}`,
      ["Lamps glow. | Doe 5.", `The court of appeals held that the search of the car was lawful. | ${before}`, "Wax melts. | Moss 7."],
      ["Lamps glow. | Doe 5.", `The court of appeals held that the sale of the farm was void. | ${now}`, "Wax melts. | Moss 7."],
      ["1 > 1 Unchanged", "2 > 2 Unsure", "3 > 3 Unchanged"],
    ],
  ]),
  [
    "a citation in common that other footnotes also have",
    ["Lamps glow. | 42 U.S.C. § 1983.", "The court agreed. | See 42 U.S.C. § 1983; Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).", "Oils burn. | Roe 6."],
    ["Lamps glow. | 42 U.S.C. § 1983.", "Oils burn. | Roe 6.", "The court agreed. | See 42 U.S.C. § 1983; Brown v. Green, 88 F.3d 21 (2d Cir. 1999)."],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "2 > 3 Unsure"],
  ],
  ...["Doe, supra note 2.", "Doe, supra note 2, at 9."].map((now): (typeof edits)[number] => [
    `another work by the same author, behind a cross-reference: ${now}`,
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn. | Jane Doe, Oils 6 (1802).", `The court of appeals held that the search of the car was lawful. | ${now.replace("2", "1").replace("9", "5")}`],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn. | Jane Doe, Oils 6 (1802).", `The court of appeals held that the sale of the farm was void. | ${now}`],
    ["1 > 1 Unchanged", "2 > 2 Unchanged", "3 > 3 Unsure"],
  ]),
  ...[
    ["Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999).", "Smith v. Jones, 12 F.3d 45, 49–50 (2d Cir. 1999)."],
    ["Doe, supra note 1, at 5.", "Doe, supra note 1, at 9."],
    ["Doe (n 1) 5.", "Doe (n 1) 9."],
    ["Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).", "Smith v. Jones, 12 F.3d 45 (2d Cir. 1999). But see Hale, Ice 9."],
  ].map(([before, now]): (typeof edits)[number] => [
    `another page or source beside what was cited, and a few words of the sentence: ${now}`,
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Most lamps in town glow at night. | ${before}`],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Many lamps in town glow at night. | ${now}`],
    ["1 > 1 Unchanged", "2 > 2 Changed"],
  ]),
  [
    "an ATL that grew, and another source that shares a name",
    ["Lamps glow, | Lamps glow, but oils burn. | See United States v. Jones, 12 F.3d 45 (2d Cir. 1999)."],
    ["Lamps glow, but oils burn. | See United States v. Brown, 12 F.3d 99 (2d Cir. 1999)."],
    ["1 > 1 Unsure"],
  ],
  [
    "an Id. with another page, on a longer ATL of the same sentence",
    ["Lamps glow | Lamps glow in every town. | Id. at 5.", "Oils burn. | Roe 6."],
    ["Lamps glow in every town. | Id. at 9.", "Oils burn. | Roe 6."],
    ["1 > 1 Changed", "2 > 2 Unchanged"],
  ],
  [
    "an Id. with another page, on a sentence that only has the form of the old one",
    ["Lamps glow. | Doe 5.", "The court of appeals held that the search of the car was lawful. | Id. at 5."],
    ["Lamps glow. | Doe 5.", "The court of appeals held that the sale of the farm was void. | Id. at 9."],
    ["1 > 1 Unchanged", "2 > 2 Unsure"],
  ],
  [
    "a note behind a cross-reference that refers to another note now",
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "Wax melts. | See supra note 1.", "Ice cracks. | See supra note 3."],
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "Wax melts. | See supra note 2.", "Ice cracks. | See supra note 3."],
    ["1 > 1 Unchanged", "2 > 2 Unchanged", "3 > 3 Changed", "4 > 4 Changed"],
  ],
  ...[
    ["42 U.S.C. § 2000e.", "42 U.S.C. § 2000e-5."],
    ["Fed. R. Civ. P. 4.", "Fed. R. Civ. P. 4.1."],
    ["Lamp Act § 5.", "Oil Lamp Act § 5."],
    ["Jane Doe, Lamps, 5 Inv. L. Rev. 4 (1801).", "Jane Doe, Lamps and Oils, 5 Inv. L. Rev. 4 (1801)."],
    ["Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).", "Brown v. Green, 88 F.3d 21 (2d Cir. 1999) (citing Smith v. Jones, 12 F.3d 45 (2d Cir. 1999))."],
  ].flatMap(([before, now]): (typeof edits)[number][] => [
    [
      `a citation that only has another one's words in it: ${now}`,
      ["Lamps glow. | Doe 5.", `The court of appeals held that the search of the car was lawful. | ${before}`, "Wax melts. | Moss 7."],
      ["Lamps glow. | Doe 5.", `The court of appeals held that the sale of the farm was void. | ${now}`, "Wax melts. | Moss 7."],
      ["1 > 1 Unchanged", "2 > 2 Unsure", "3 > 3 Unchanged"],
    ],
    [
      `a citation that only has another one's words in it, behind a cross-reference: ${now}`,
      [`Lamps glow. | ${before}`, "Ice cracks. | See supra note 1."],
      [`Lamps glow. | ${now}`, "Ice cracks. | See supra note 1."],
      ["1 > 1 Changed", "2 > 2 Changed"],
    ],
  ]),
  ...[
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn. | Jane Doe, Oils 7 (1802).", "Tar sticks. | Jane Doe, Tar 9 (1803)."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Wax melts. | Moss 7.", "Tar sticks. | Jane Doe, Tar 9 (1803)."],
  ].map((notes, i): (typeof edits)[number] => [
    `one of two cross-references leads to another note, and the old one was ${i === 0 ? "edited" : "deleted"}`,
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn. | Jane Doe, Oils 6 (1802).", ...(i === 0 ? notes.slice(2) : notes.slice(1, 2)), "The court of appeals held that the search of the car was lawful. | Doe, supra note 1; Doe, supra note 2, at 5."],
    [...notes, "The court of appeals held that the sale of the farm was void. | Doe, supra note 1; Doe, supra note 3, at 5."],
    i === 0 ? ["1 > 1 Unchanged", "2 > 2 Changed", "3 > 3 Unchanged", "4 > 4 Unsure"] : ["1 > 1 Unchanged", "3 > 2 Renumbered", "- > 3 New", "4 > 4 Unsure", "2 > - Deleted"],
  ]),
  [
    "the same numbers in another order, on a similar sentence",
    ["Lamps glow. | Doe 5.", "The court of appeals held that the search of the car was lawful. | Fed. R. Civ. P. 4.1."],
    ["Lamps glow. | Doe 5.", "The court of appeals held that the sale of the farm was void. | Fed. R. Civ. P. 1.4."],
    ["1 > 1 Unchanged", "2 > 2 Unsure"],
  ],
  [
    "the same numbers in another order, on a short sentence that moved",
    ["Lamps glow. | Doe 5.", "The court agreed. | Fed. R. Civ. P. 4.1.", "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "The court agreed. | Fed. R. Civ. P. 1.4.", "Wax melts. | Moss 7."],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "2 > 3 Unsure", "4 > 4 Unchanged"],
  ],
  [
    "another source on a short sentence that moved past footnotes that were also edited",
    ["The court agreed. | See United States v. Jones, 12 F.3d 45 (2d Cir. 1999).", "Oils in every town burn at night. | Jane Doe, Oils 5 (1801).", "Wax melts. | Moss 7."],
    ["Oils in every town burn at night. | Hale, Ice 88.", "The court agreed. | See United States v. Brown, 88 F.3d 21 (2d Cir. 1999).", "Wax melts. | Moss 7."],
    ["2 > 1 Changed", "1 > 2 Unsure", "3 > 3 Unchanged"],
  ],
  ...["See the source in the preceding note, at 5.", "Doe, op. cit., at 5.", "Doe, above, at 5.", "Doe, ante, at 5.", "At 5.", "Section 5 of the same act."].map((btl): (typeof edits)[number] => [
    `words for a source somewhere else, on another sentence in another place: ${btl}`,
    ["Lamps glow. | Doe 5.", `Glass breaks. | ${btl}`, "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe 5.", "Oils burn. | Roe 6.", "Wax melts. | Moss 7.", `Ice cracks. | ${btl}`],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "4 > 3 Renumbered", "- > 4 New", "2 > - Deleted"],
  ]),
  [
    "a number behind a comma that may not be a page",
    ["Lamps glow. | Doe 5.", "The court of appeals held that the search of the car was lawful. | Lamp Act, pt. 5, 7 (1801)."],
    ["Lamps glow. | Doe 5.", "The court of appeals held that the sale of the farm was void. | Lamp Act, pt. 5, 9 (1801)."],
    ["1 > 1 Unchanged", "2 > 2 Unsure"],
  ],
  [
    "only words that aren't a citation in common",
    ["Lamps glow. | Doe 5.", "The court of appeals held that the search of the car was lawful. | Smith v. Jones, 12 F.3d 45 (2d Cir. 1999); The rule took effect in May 1999."],
    ["Lamps glow. | Doe 5.", "The court of appeals held that the sale of the farm was void. | Brown v. Green, 88 F.3d 21 (2d Cir. 1999); The rule took effect in May 1999."],
    ["1 > 1 Unchanged", "2 > 2 Unsure"],
  ],
  [
    "the same cross-reference on a similar sentence in another place, where its number is another note",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Most of the lamps in every town in the county glow at night. | Doe, supra note 1.", "Oils burn. | Roe 6.", "Wax melts. | Moss 7."],
    ["Tar sticks. | Jane Doe, Tar 9 (1803).", "Lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn. | Roe 6.", "Wax melts. | Moss 7.", "Most of the lamps in every town in the county glow at dawn. | Doe, supra note 1."],
    ["- > 1 New", "1 > 2 Renumbered", "3 > 3 Unchanged", "4 > 4 Unchanged", "2 > 5 Unsure"],
  ],
  // Between the same two footnotes, words that name no source themselves show nothing about an unrelated sentence.
  ...[
    ["Id. at 7.", "Ruth Roe, Glass 88 (1850)."],
    ["See supra note 1.", "Ruth Roe, Glass 88 (1850)."],
    ["See the preceding note.", "Ruth Roe, Glass 88 (1850)."],
    ["Doe, supra note 1.", "Jane Doe, Tar 9 (1803)."],
    ["Id.", undefined],
    ["Emphasis added.", undefined],
    ["See infra Part II.", undefined],
  ].flatMap(([btl, other]): (typeof edits)[number][] => {
    const first = "Lamps glow. | Jane Doe, Lamps 5 (1801).";
    const label = other ? "Changed" : "Unchanged";
    const now = [other ? `Lamps glow. | ${other}` : first, "Wax melts. | Moss, Wax 7 (1805)."];
    return [
      [
        `${btl} on an unrelated sentence in the same place, ${other ? "behind another source" : "with nothing else changed"}`,
        [first, `Oils burn in shops. | ${btl}`, now[1]!],
        [now[0]!, `The senate rejected a treaty. | ${btl}`, now[1]!],
        [`1 > 1 ${label}`, "- > 2 New", "3 > 3 Unchanged", "2 > - Deleted"],
      ],
      [
        `${btl} on a sentence with one more word in the same place, ${other ? "behind another source" : "with nothing else changed"}`,
        [first, `Oils burn in shops. | ${btl}`, now[1]!],
        [now[0]!, `Most oils burn in shops. | ${btl}`, now[1]!],
        [`1 > 1 ${label}`, "2 > 2 Changed", "3 > 3 Unchanged"],
      ],
    ];
  }),
  [
    "an Id. on a partly rewritten sentence, behind the same source",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn in many shops. | Id. at 7.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils often burn in the shops. | Id. at 7.", "Wax melts. | Moss 7."],
    ["1 > 1 Unchanged", "2 > 2 Changed", "3 > 3 Unchanged"],
  ],
  [
    "an Id. on a partly rewritten sentence, behind another source",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn in many shops. | Id. at 7.", "Wax melts. | Moss 7."],
    ["Lamps glow. | Roe, Glass 88 (1850).", "Oils often burn in the shops. | Id. at 7.", "Wax melts. | Moss 7."],
    ["1 > 1 Changed", "2 > 2 Unsure", "3 > 3 Unchanged"],
  ],
  [
    "a full citation that moved to a new footnote, while its old footnote refers back to it",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", `Most courts reject this rule because it burdens small shops. | ${GLASS}`],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Oils burn in shops. | ${GLASS}`, "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", "Many courts now reject the rule since it burdens every shop. | Roe, supra note 2, at 12."],
    ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Renumbered", "3 > 4 Renumbered", "4 > 5 Unsure"],
  ],
  [
    "a full citation that moved to a later footnote, because the first one that had it is gone",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Oils burn in shops. | ${GLASS}`, "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", "Most courts reject this rule because it burdens small shops. | Roe, supra note 2, at 12."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", `Many courts now reject the rule since it burdens every shop. | ${GLASS}`],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "4 > 3 Renumbered", "5 > 4 Unsure", "2 > - Deleted"],
  ],
  [
    "a full citation in the place of its old footnote, which now comes later and refers back to it",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Most courts reject this rule because it burdens small shops. | ${GLASS}`, "Wax melts. | Moss, Wax 7 (1805)."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Oils burn in shops. | ${GLASS}`, "Many courts now reject the rule since it burdens every shop. | Roe, supra note 2, at 12.", "Wax melts. | Moss, Wax 7 (1805)."],
    ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Unsure", "3 > 4 Renumbered"],
  ],
  [
    "a full citation on an unrelated sentence in another place, with nothing left of its old footnote",
    [`Oils burn in shops. | ${GLASS}`, "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807)."],
    ["Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", `The senate rejected a treaty. | ${GLASS}`],
    ["2 > 1 Renumbered", "3 > 2 Renumbered", "1 > 3 Unsure"],
  ],
  [
    "a full citation on a rewritten sentence in the same place",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Oils burn in shops. | ${GLASS}`, "Wax melts. | Moss, Wax 7 (1805)."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The senate rejected a treaty. | ${GLASS}`, "Wax melts. | Moss, Wax 7 (1805)."],
    ["1 > 1 Unchanged", "2 > 2 Changed", "3 > 3 Unchanged"],
  ],
  [
    "a full citation on an unrelated sentence, beside an added footnote",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `Oils burn in shops. | ${GLASS}`, "Wax melts. | Moss, Wax 7 (1805)."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The senate rejected a treaty. | ${GLASS}`, "Ice cracks. | Hale, Ice 9 (1807).", "Wax melts. | Moss, Wax 7 (1805)."],
    ["1 > 1 Unchanged", "2 > 2 Unsure", "- > 3 New", "3 > 4 Renumbered"],
  ],
  // Sentences of the same form are alike without being the same, so the words that differ have to tell.
  [
    "a full citation that moved to a new sentence of the same form, while its old footnote refers back to it",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", `The court held that the search of the car was lawful. | ${SMITH}`],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The court held that the sale of the farm was void. | ${SMITH}`, "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", "The court held that a search of the car was lawful. | Smith, supra note 2, at 47."],
    ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Renumbered", "3 > 4 Renumbered", "4 > 5 Unsure"],
  ],
  [
    "a full citation in the place of its old footnote, on a new sentence of the same form",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The court held that the search of the car was lawful. | ${SMITH}`, "Wax melts. | Moss, Wax 7 (1805)."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The court held that the sale of the farm was void. | ${SMITH}`, "The court held that a search of the car was lawful. | Id. at 47.", "Wax melts. | Moss, Wax 7 (1805)."],
    ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Unsure", "3 > 4 Renumbered"],
  ],
  [
    "a full citation that moved to a later sentence of the same form, because the first one that had it is gone",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The court held that the sale of the farm was void. | ${SMITH}`, "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", "The court held that the search of the car was lawful. | Smith, supra note 2, at 47."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807).", `The court held that a search of the car was lawful. | ${SMITH}`],
    ["1 > 1 Unchanged", "3 > 2 Renumbered", "4 > 3 Renumbered", "5 > 4 Unsure", "2 > - Deleted"],
  ],
  [
    "a full citation that moved to a new sentence of the same form, while its old sentence lost that form",
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The court held that the search of the car was lawful. | ${SMITH}`, "Wax melts. | Moss, Wax 7 (1805)."],
    ["Lamps glow. | Jane Doe, Lamps 5 (1801).", `The court held that the sale of the farm was void. | ${SMITH}`, "The search of the car is lawful under the treaty. | Smith, supra note 2, at 47.", "Wax melts. | Moss, Wax 7 (1805)."],
    ["1 > 1 Unchanged", "- > 2 New", "2 > 3 Unsure", "3 > 4 Renumbered"],
  ],
  [
    "a word changed in one of several sentences of the same form",
    ["The court held that the sale of the farm was void. | Doe, Lamps 5 (1801).", `The court held that the search of the car was lawful. | ${SMITH}`, "The court held that the theft of the horse was proved. | Moss, Wax 7 (1805)."],
    ["The court held that the lease of the farm was void. | Doe, Lamps 5 (1801).", `The court held that the search of the van was lawful. | ${SMITH}`, "The court held that the theft of the mule was proved. | Moss, Wax 7 (1805)."],
    ["1 > 1 Changed", "2 > 2 Changed", "3 > 3 Changed"],
  ],
  [
    "a cross-reference to a note that refers to a third one, which was replaced",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | See supra note 1.", "Wax melts. | See supra note 2."],
    ["Lamps glow. | Roe, Glass 88 (1850).", "Oils burn. | See supra note 1.", "Wax melts. | See supra note 2."],
    ["1 > 1 Changed", "2 > 2 Changed", "3 > 3 Changed"],
  ],
  ["empty footnotes without a sentence", [" | ", "Lamps glow. | Doe 5."], [" | Roe 6.", "Lamps glow. | Doe 5."], ["- > 1 New", "2 > 2 Unchanged", "1 > - Deleted"]],
  [
    "a small wording change, from several to most",
    ["Several lamps glow. | Doe, Lamps 5 (1801)."],
    ["Most lamps glow. | Doe, Lamps 5 (1801)."],
    ["1 > 1 Changed"],
  ],
];
for (const [name, before, now, expected] of edits) {
  test(`edited: ${name}`, () => {
    expect(seen(footnotes(...before), footnotes(...now))).toEqual(expected);
  });
}

test("the reason says which parts were edited, and an Id. after an edited BTL may mean another source", () => {
  const before = footnotes("Lamps in town glow. | Jane Doe, Lamps, 5 Inv. L. Rev. 4, 34.", "Oils burn. | Id.", "Wax melts. | See supra note 1.");
  const now = footnotes("Lamps in towns glow. | Jane Doe, Lamps, 5 Inv. L. Rev. 4, 35.", "Oils burn. | Id.", "Wax melts. | See supra note 2.");
  expect(compare(before, now, 1).footnotes.map(({ change }) => `${change.label}: ${change.reason}`)).toEqual([
    "Changed: The BTL changed. The sentence changed",
    "Changed: “Id.” may refer to a different source now",
    "Changed: Note 2 may be a different footnote now, or cite something else",
  ]);
});

test("only formatting changed", () => {
  const [before, now] = [footnotes("Lamps glow. | Doe 5."), footnotes("Lamps glow. | Doe 5.")];
  now[0]!.formats.btl = [{ start: 0, end: 3, format: { italic: true } }];
  expect(seen(before, now)).toEqual(["1 > 1 Minor"]);
  expect(seen(now, structuredClone(now))).toEqual(["1 > 1 Unchanged"]);
});

test("each reason says only what is certain", () => {
  const before = footnotes("Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Id.", "Tar sticks. | Roe 6.", "Air cools. | Doe, supra note 1.", "Ice melts. | Hale 9.");
  const now = footnotes("Wax melts. | Moss 7.", "Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | Id.", "Wax drips. | Id.", "Air cools. | Doe, supra note 1.", "Most ice melts. | Hale 9.");
  const { footnotes: compared, deleted } = compare(before, now, 1);
  expect(compared.map(({ change }) => `${change.label}: ${change.reason}`)).toEqual([
    "New: Added or edited in round 2. No footnote in round 1 has the same text",
    "Renumbered: Only the number changed",
    "Renumbered: Only the number changed",
    "New: Added in round 2. Each footnote in round 1 with the same text matches another one",
    "Changed: Note 1 may be a different footnote now, or cite something else",
    "Changed: The sentence changed",
  ]);
  expect(deleted.map(({ change }) => `${change.label}: ${change.reason}`)).toEqual(["Deleted: Deleted or edited in round 2, where no footnote has the same text"]);
});

test("the reasons for a match that isn't certain, and for what else changed", () => {
  const reasons = (before: string[], now: string[]) => {
    const { footnotes: compared, deleted } = compare(footnotes(...before), footnotes(...now), 1);
    return [...compared, ...deleted].map(({ change }) => `${change.label}: ${change.reason}`);
  };
  expect(reasons(["Lamps glow. | Doe 5.", "Most oils burn in shops. | Id."], ["Lamps glow. | Doe 5.", "Wax melts. | Roe 6.", "Some oils burn in stores. | Id."]).slice(2)).toEqual([
    expect.stringContaining("Unsure: This may be old FN 2 rewritten or a new footnote"),
  ]);
  expect(reasons(["Lamps glow and dim. | Doe 5."], ["and dim. | Lamps glow and dim. | Doe 5."])).toEqual(["Changed: The ATL covers a different part of the sentence"]);
  expect(reasons(["Lamps glow. | Doe 5.", "Oils burn. | Id."], ["Lamps glow. | Roe 6.", "Oils burn. | Id."])[1]).toBe("Changed: “Id.” may refer to a different source now");
  expect(reasons(["Lamps glow. | Doe 5.", "Oils burn. | See the preceding note."], ["Lamps glow. | Roe 6.", "Oils burn. | See the preceding note."])[1]).toBe(
    "Changed: It mentions the footnotes before or after it, which may be different ones now, or cite something else",
  );
});

const invented = {
  before: readDraft(readFileSync("tests/fixtures/known-answer/round-1.docx")).footnotes,
  now: readDraft(readFileSync("tests/fixtures/known-answer/round-2.docx")).footnotes,
  key: JSON.parse(readFileSync("tests/fixtures/known-answer/answer-key.json", "utf8")) as AnswerKey,
};

/** Checks what the tool finds against an answer key, and returns the footnotes it could have matched but didn't. */
function checkAgainst({ before, now, key }: typeof invented) {
  const { footnotes, deleted } = compare(before, now, 1);
  const missed: number[] = [];
  footnotes.forEach(({ previous, combinedFrom, change }, i) => {
    const answer = key.round2.footnotes[i]!;
    const at = `footnote ${answer.number}, ${change.label}: ${answer.change}`;
    const split = answer.splitFrom !== undefined || key.round2.footnotes.some(({ splitFrom }) => splitFrom === answer.previous[0] && splitFrom !== undefined);
    if (change.label === "Unsure" && !split && answer.previous.length < 2) expect(answer.orUnsure?.previous ?? [], at).toContain(change.previousNumber);
    if (combinedFrom) {
      expect(combinedFrom.map((b) => before[b]!.number), at).toEqual(answer.previous);
    } else if (previous !== undefined) {
      expect(change.label === "Unsure" && answer.orUnsure ? answer.orUnsure.previous : answer.previous, at).toContain(before[previous]!.number);
    }
    // Changed is the more cautious label. The others say that nothing has to be checked again.
    if (["Unchanged", "Renumbered", "Minor"].includes(change.label)) expect(change.label, at).toBe(answer.label);
    if (answer.previous.length > 1 && !combinedFrom) missed.push(answer.number);
    const isOneToOne = answer.previous.length === 1 && !split;
    if (isOneToOne && !answer.orUnsure && previous === undefined) missed.push(answer.number);
    if (split && answer.splitFrom === undefined && !answer.orUnsure && previous === undefined) missed.push(answer.number);
    if (answer.splitFrom !== undefined && !answer.orUnsure) expect(change.reason, at).toContain(`old FN ${answer.splitFrom}`);
  });
  const found = deleted.map(({ previous }) => before[previous]!.number);
  expect(found).toEqual(expect.arrayContaining(key.deleted.map(({ number }) => number)));
  const matched = footnotes.flatMap(({ previous, combinedFrom }) => (combinedFrom ? combinedFrom : previous === undefined ? [] : [previous])).map((b) => before[b]!.number);
  expect([...matched, ...found].sort((a, b) => a - b)).toEqual(before.map(({ number }) => number));
  return missed;
}

test("no match or label is wrong in the invented pair, and every footnote including splits and combinations is found", () => {
  expect(checkAgainst(invented)).toEqual([]);
});

/** How the sources of the footnotes whose BTL changed are matched: how many old ones there are, and what became of them. */
function checkSources({ before, now, key }: typeof invented) {
  const { wrong, counts } = countPlaced([["key", fromKey(before, now, key)]]);
  expect(wrong).toEqual([]);
  const sum = (of: keyof (typeof counts)[string]) => Object.values(counts).reduce((total, one) => total + one[of], 0);
  return { all: sum("all"), matched: sum("matched"), removed: sum("removed"), toPlace: sum("toPlace"), couldBePlaced: sum("couldBePlaced") };
}

test("no source of the invented pair gets the proof of another one", () => {
  expect(checkSources(invented)).toEqual({ all: 20, matched: 9, removed: 0, toPlace: 11, couldBePlaced: 5 });
});

test.describe("the full-length pair, made from the local article", () => {
  const article = findLocalArticle();
  test.skip(!article, "The article isn't on this computer.");
  test("no match or label is wrong, and every footnote that wasn't split or combined is found", () => {
    const { round1, round2, key } = makeFullLengthPair(article!);
    expect(key.round1.footnotes).toHaveLength(210);
    expect(checkAgainst({ before: readDraft(round1).footnotes, now: readDraft(round2).footnotes, key })).toEqual([]);
  });
  test("no source gets the proof of another one", () => {
    const { round1, round2, key } = makeFullLengthPair(article!);
    expect(checkSources({ before: readDraft(round1).footnotes, now: readDraft(round2).footnotes, key })).toEqual({ all: 518, matched: 496, removed: 0, toPlace: 22, couldBePlaced: 12 });
  });
});

test("a draft compared with itself has nothing but unchanged footnotes", () => {
  const draft = readDraft(buildDraft({ body: p(t("Lamps glow"), fn(1), t(" and dim."), fn(2), fn(3)), footnotes: { 1: "Id.", 2: "Id.", 3: "Id." } })).footnotes;
  expect(seen(draft, structuredClone(draft))).toEqual(["1 > 1 Unchanged", "2 > 2 Unchanged", "3 > 3 Unchanged"]);
});

test("a later round doesn't call a footnote Renumbered whose Id. was put on an unrelated sentence behind another source", () => {
  const second = footnotes("Lamps glow. | Ruth Roe, Glass 88 (1850).", "The senate rejected a treaty. | Id. at 7.", "Wax melts. | Moss, Wax 7 (1805).");
  const first = footnotes("Lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn in shops. | Id. at 7.", "Wax melts. | Moss, Wax 7 (1805).");
  const third = footnotes("Ice cracks. | Hale, Ice 9 (1807).", "Lamps glow. | Ruth Roe, Glass 88 (1850).", "The senate rejected a treaty. | Id. at 7.", "Wax melts. | Moss, Wax 7 (1805).");
  // The signed entry of the first round stays with the deleted ones, so nothing in the third round leads back to it.
  expect(seen(first, second)).toEqual(["1 > 1 Changed", "- > 2 New", "3 > 3 Unchanged", "2 > - Deleted"]);
  expect(seen(second, third)).toEqual(["- > 1 New", "1 > 2 Renumbered", "2 > 3 Renumbered", "3 > 4 Renumbered"]);
});

test("random edits give no wrong match, and most small edits are recognized", () => {
  const wrong: string[] = [];
  /** Matches whose BTL means another source now with the same words, where nothing says so. */
  const unmarked: string[] = [];
  const counts: Record<string, { all: number; matched: number }> = {};
  for (let seed = 1; seed <= 200; seed++) {
    const { before, now, truth } = makeRandomPair(seed);
    const { footnotes } = compare(before, now, 1);
    // An Unsure entry is explicitly a guess, never a confident match.
    const matches = footnotes.map(({ previous, change }) => change.label === "Unsure" ? undefined : previous);
    matches.forEach((b, n) => {
      const { previous, edit, isOnOtherSource } = truth[n]!;
      const count = (counts[edit] ??= { all: 0, matched: 0 });
      count.all++;
      if (b === previous && b !== undefined) count.matched++;
      const isSameBtl = b !== undefined && before[b]!.btl === now[n]!.btl;
      // The answer key calls a footnote with the same source in the same place the same one, even on a different sentence.
      const matchAt = (place: number) => (place < 0 ? -1 : place === now.length ? before.length : matches[place]);
      const isMovedMark = isSameBtl && citesItself(before[b]!.btl) && matchAt(n - 1) === b - 1 && matchAt(n + 1) === b + 1;
      // Nothing tells a repeated short sentence with the same BTL from a new one with both.
      const isCopy = isSameBtl && before[b]!.fullSentence === now[n]!.fullSentence && before[b]!.atl === now[n]!.atl;
      if (isSameBtl && b === previous && isOnOtherSource && !footnotes[n]!.citesAnother) unmarked.push(`${seed}: ${n + 1}`);
      if (b !== undefined && b !== previous && !isMovedMark && !isCopy) wrong.push(`${seed}: ${b + 1} > ${n + 1} (${edit})`);
    });
  }
  expect(wrong).toEqual([]);
  expect(unmarked).toEqual([]);
  const share = (edit: string) => counts[edit]!.matched / counts[edit]!.all;
  expect(share("none")).toBeGreaterThan(0.85);
  expect(share("page")).toBeGreaterThan(0.7);
  expect(share("word")).toBeGreaterThan(0.55);
});

test("notes that refer to ranges of other such notes are compared in a moment", () => {
  const draft = (changed: string) =>
    footnotes(
      ...Array.from({ length: 360 }, (_, i) => {
        const number = i + 1;
        const isRange = number > 20 && number % 10 === 0;
        const btl = isRange ? `See supra notes ${number - 20}–${number - 1} and accompanying text.` : `Jane Doe, Lamps, ${number} Inv. L. Rev. ${number === 15 ? changed : 100 + number} (1801).`;
        return `Lamp number ${number} glows. | ${btl}`;
      }),
    );
  const mayCiteAnother = (now: Footnote[]) => compare(draft("115"), now, 1).footnotes.flatMap(({ citesAnother }, i) => (citesAnother ? [i + 1] : []));
  const start = performance.now();
  expect(mayCiteAnother(draft("115"))).toEqual([]);
  // Note 30 refers to note 15, note 40 to note 30, and so on.
  expect(mayCiteAnother(draft("999"))).toEqual(Array.from({ length: 34 }, (_, i) => 30 + i * 10));
  // This takes about a tenth of a second. Without remembering what came out for each pair of notes, it takes nearly a minute, and ten
  // more footnotes make that half as long again. Playwright's own time limit doesn't stop a test that never waits.
  expect(performance.now() - start).toBeLessThan(15_000);
});
