import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { compare } from "../src/comparer";
import { readDraft, type Footnote } from "../src/draft-reader";
import type { AnswerKey } from "./known-answer/answer-key";
import { findLocalArticle, makeFullLengthPair } from "./known-answer/full-length";
import { splitSources } from "../src/sources";
import { buildDraft, fn, p, t } from "./fixtures/draft";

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
  ["an edited footnote isn't recognized yet", ["Lamps glow. | Doe 5."], ["Lamps glow. | Doe 6."], ["- > 1 New", "1 > - Deleted"]],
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
    ["1 > 1 Unchanged", "- > 2 New", "4 > 3 Renumbered", "2 > - Deleted", "3 > - Deleted"],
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
    "two repeated footnotes whose sentences both changed aren't guessed at",
    ["Lamps glow. | Doe 5.", "Oils burn. | Id.", "Tar sticks. | Id.", "Wax melts. | Roe 6."],
    ["Lamps glow. | Doe 5.", "Tar is sticky. | Id.", "Glass breaks. | Id.", "Wax melts. | Roe 6."],
    ["1 > 1 Unchanged", "- > 2 New", "- > 3 New", "4 > 4 Unchanged", "2 > - Deleted", "3 > - Deleted"],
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
    i === 0 ? ["- > 1 New", "2 > 2 Unchanged", "3 > 3 Changed", "1 > - Deleted"] : ["2 > 1 Renumbered", "3 > 2 Changed", "1 > - Deleted"],
  ]),
  ...["The Act took effect on May 5, 1801.", "Whether lamps v. Oils goes on.", "Lamps glow (emphasis added in 1802).", "Section 5 took effect in 12 towns in 1801."].map((btl): (typeof cases)[number] => [
    `an Id. behind words that only look a bit like a citation: ${btl}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["Lamps glow. | Moss, Tar 7 (1805).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["- > 1 New", "2 > 2 Unchanged", "3 > 3 Changed", "1 > - Deleted"],
  ]),
  ...["See infra Part II.", "See supra Part I.A.", "See infra Table 1.", "See infra Appendix A.", "Supra Part II, supra note 9.", "See supra note 9 and accompanying text.", "See (n 9).", "See infra Part II (discussing Lamp v. Oil, 34 Inv. Rep. 5 (1850))."].map((btl): (typeof cases)[number] => [
    `an Id. behind words that only point to a place in the article: ${btl}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["Lamps glow. | Moss, Tar 7 (1805).", `Oils burn. | ${btl}`, "Tar sticks. | Id. at 7."],
    ["- > 1 New", "2 > 2 Unchanged", "3 > 3 Changed", "1 > - Deleted"],
  ]),
  ...["See infra Part II; id. at 7.", "See infra Part II. See also id. at 7."].map((btl): (typeof cases)[number] => [
    `an Id. behind a pointer in the same footnote: ${btl}`,
    ["Lamps glow. | Doe, Lamps 5 (1801).", `Oils burn. | ${btl}`],
    ["Lamps glow. | Moss, Tar 7 (1805).", `Oils burn. | ${btl}`],
    ["- > 1 New", "2 > 2 Changed", "1 > - Deleted"],
  ]),
  [
    "an Id. behind a source of its own footnote",
    ["Lamps glow. | Doe, Lamps 5 (1801).", "Oils burn. | See infra Part II; Roe, supra note 9, at 4; id. at 7."],
    ["Lamps glow. | Moss, Tar 7 (1805).", "Oils burn. | See infra Part II; Roe, supra note 9, at 4; id. at 7."],
    ["- > 1 New", "2 > 2 Unchanged", "1 > - Deleted"],
  ],
  [
    "an Id. behind a footnote with nothing but content the tool can't compare",
    ["Lamps glow. | [content not copied]", "Oils burn. | Id. at 7."],
    ["Lamps glow. | [content not copied]", "Oils burn. | Id. at 7."],
    ["1 > 1 Changed", "2 > 2 Changed"],
  ],
  ["an Id without its period", ["Lamps glow. | Doe 5.", "Oils burn. | Id at 7."], ["Lamps glow. | Roe 6.", "Oils burn. | Id at 7."], ["- > 1 New", "2 > 2 Changed", "1 > - Deleted"]],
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
    ["- > 1 New", "2 > 2 Changed", "3 > 3 Unchanged", "1 > - Deleted"],
  ]),
  [
    "a mention of the footnote after it, when one was added there",
    ["Lamps glow. | See the next note.", "Oils burn. | See the preceding note.", "Wax melts. | See the preceding note."],
    ["Lamps glow. | See the next note.", "Tar sticks. | Roe 6.", "Oils burn. | See the preceding note.", "Wax melts. | See the preceding note."],
    ["1 > 1 Changed", "- > 2 New", "2 > 3 Changed", "3 > 4 Renumbered"],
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
    "Changed: Note 1 may be a different footnote now",
    "Changed: The sentence changed",
  ]);
  expect(deleted.map(({ change }) => `${change.label}: ${change.reason}`)).toEqual(["Deleted: Deleted or edited in round 2, where no footnote has the same text"]);
});

test("the reasons for a match that isn't certain, and for what else changed", () => {
  const reasons = (before: string[], now: string[]) => {
    const { footnotes: compared, deleted } = compare(footnotes(...before), footnotes(...now), 1);
    return [...compared, ...deleted].map(({ change }) => `${change.label}: ${change.reason}`);
  };
  expect(reasons(["Lamps glow. | Doe 5.", "Oils burn. | Id."], ["Lamps glow. | Doe 5.", "Wax melts. | Roe 6.", "Glass breaks. | Id."]).slice(2)).toEqual([
    "New: Added or moved in round 2. A footnote in round 1 has the same text, but it isn't clear that it's this one",
    "Deleted: Deleted or moved in round 2. A footnote there has the same text, but it isn't clear that it's this one",
  ]);
  expect(reasons(["Lamps glow and dim. | Doe 5."], ["and dim. | Lamps glow and dim. | Doe 5."])).toEqual(["Changed: The ATL covers a different part of the sentence"]);
  expect(reasons(["Lamps glow. | Doe 5.", "Oils burn. | Id."], ["Lamps glow. | Roe 6.", "Oils burn. | Id."])[1]).toBe("Changed: “Id.” may refer to a different source now");
  expect(reasons(["Lamps glow. | Doe 5.", "Oils burn. | See the preceding note."], ["Lamps glow. | Roe 6.", "Oils burn. | See the preceding note."])[1]).toBe(
    "Changed: It mentions the footnotes before or after it, which may be different ones now",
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
  footnotes.forEach(({ previous, change }, i) => {
    const answer = key.round2.footnotes[i]!;
    const at = `footnote ${answer.number}, ${change.label}: ${answer.change}`;
    if (previous !== undefined) expect(answer.previous, at).toContain(before[previous]!.number);
    // Changed is the more cautious label. The others say that nothing has to be checked again.
    if (["Unchanged", "Renumbered", "Minor"].includes(change.label)) expect(change.label, at).toBe(answer.label);
    if (["Unchanged", "Renumbered"].includes(answer.label) && previous === undefined) missed.push(answer.number);
  });
  const found = deleted.map(({ previous }) => before[previous]!.number);
  expect(found).toEqual(expect.arrayContaining(key.deleted.map(({ number }) => number)));
  const matched = footnotes.flatMap(({ previous }) => (previous === undefined ? [] : [before[previous]!.number]));
  expect([...matched, ...found].sort((a, b) => a - b)).toEqual(before.map(({ number }) => number));
  return missed;
}

test("no match or label is wrong in the invented pair, and every footnote that stayed the same is found", () => {
  expect(checkAgainst(invented)).toEqual([]);
});

test.describe("the full-length pair, made from the local article", () => {
  const article = findLocalArticle();
  test.skip(!article, "The article isn't on this computer.");
  test("no match or label is wrong, and every footnote that stayed the same is found", () => {
    const { round1, round2, key } = makeFullLengthPair(article!);
    expect(checkAgainst({ before: readDraft(round1).footnotes, now: readDraft(round2).footnotes, key })).toEqual([]);
  });
});

test("a draft compared with itself has nothing but unchanged footnotes", () => {
  const draft = readDraft(buildDraft({ body: p(t("Lamps glow"), fn(1), t(" and dim."), fn(2), fn(3)), footnotes: { 1: "Id.", 2: "Id.", 3: "Id." } })).footnotes;
  expect(seen(draft, structuredClone(draft))).toEqual(["1 > 1 Unchanged", "2 > 2 Unchanged", "3 > 3 Unchanged"]);
});
