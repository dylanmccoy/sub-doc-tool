import { expect, test } from "@playwright/test";
import { readDraft } from "../src/draft-reader";
import { buildDraft, customFn, fn, p, t } from "./fixtures/draft";

/** Reads one paragraph, where each "^" is a footnote mark, as [ATL, full sentence] for each footnote. */
function read(text: string): [atl: string, fullSentence: string][] {
  const pieces = text.split("^");
  const body = p(...pieces.flatMap((piece, i) => (i === 0 ? [t(piece)] : [fn(i), t(piece)])));
  const footnotes = Object.fromEntries(pieces.slice(1).map((_, i) => [i + 1, "Id."]));
  return readDraft(buildDraft({ body, footnotes })).footnotes.map((note) => [note.atl, note.fullSentence]);
}

test.describe("the ATL is the part of the sentence after the previous footnote", () => {
  // Every ATL in order. The full sentence is the same for all of them.
  const cases: [text: string, fullSentence: string, atls: string[]][] = [
    ["Lamps glow.^", "Lamps glow.", ["Lamps glow."]],
    ["Lamps glow at night,^ but they dim at dawn.^", "Lamps glow at night, but they dim at dawn.", ["Lamps glow at night,", "but they dim at dawn."]],
    ["Lamps glow^ and dim^ at dawn.", "Lamps glow and dim at dawn.", ["Lamps glow", "and dim"]],
    ["Lamps,^ oils^ and wicks^ burn.^", "Lamps, oils and wicks burn.", ["Lamps,", "oils", "and wicks", "burn."]],
    ["Oil burned.^ Lamps glow^ here.^ Wicks last.", "Lamps glow here.", ["Oil burned.", "Lamps glow", "here."]],
  ];
  for (const [text, fullSentence, atls] of cases) {
    test(text, () => {
      const seen = read(text);
      expect(seen.map(([atl]) => atl)).toEqual(atls);
      expect(seen.at(-1)![1]).toBe(fullSentence);
    });
  }
});

test.describe("marks beside punctuation, quotation marks and each other", () => {
  // The last sentence's ATLs, in order, then its full sentence.
  const cases: [text: string, atls: string[], fullSentence: string][] = [
    ["Lamps glow^.", ["Lamps glow."], "Lamps glow."],
    ["Lamps glow^, but they dim^.", ["Lamps glow,", "but they dim."], "Lamps glow, but they dim."],
    ["Lamps glow;^ oils^; wicks^: all burn?^", ["Lamps glow;", "oils;", "wicks:", "all burn?"], "Lamps glow; oils; wicks: all burn?"],
    ["He said “stop.”^", ["He said “stop.”"], "He said “stop.”"],
    ["He said “stop.^”", ["He said “stop.”"], "He said “stop.”"],
    ["He said “stop^.”", ["He said “stop.”"], "He said “stop.”"],
    ["He said “stop”^.", ["He said “stop”."], "He said “stop”."],
    ['He said "stop^."', ['He said "stop."'], 'He said "stop."'],
    ["He said ‘stop^’, then left.^", ["He said ‘stop’,", "then left."], "He said ‘stop’, then left."],
    ["He said^ “stop”^ and left.", ["He said", "“stop”"], "He said “stop” and left."],
    ['He said^ "stop"^ and left.', ["He said", '"stop"'], 'He said "stop" and left.'],
    ["Lamps (new^ and old^) glow.^", ["Lamps (new", "and old)", "glow."], "Lamps (new and old) glow."],
    ["Lamps^ (new and old) glow.^", ["Lamps", "(new and old) glow."], "Lamps (new and old) glow."],
    ["Lamps glow^—but dim.^", ["Lamps glow", "—but dim."], "Lamps glow—but dim."],
    ["Lamps glow. ^", ["Lamps glow."], "Lamps glow."],
    // Marks with no words between them cover the same words.
    ["Lamps glow.^^", ["Lamps glow.", "Lamps glow."], "Lamps glow."],
    ["Lamps glow.^ ^ ^", ["Lamps glow.", "Lamps glow.", "Lamps glow."], "Lamps glow."],
    ["Lamps glow^.^", ["Lamps glow.", "Lamps glow."], "Lamps glow."],
    ["Lamps glow^,^ but they dim.^", ["Lamps glow,", "Lamps glow,", "but they dim."], "Lamps glow, but they dim."],
    ["Lamps^, ^oils^ burn.", ["Lamps,", "Lamps,", "oils"], "Lamps, oils burn."],
    // Nothing comes before these marks in their paragraph.
    ["^Lamps glow.", [""], "Lamps glow."],
    ["^^Lamps glow.^", ["", "", "Lamps glow."], "Lamps glow."],
  ];
  for (const [text, atls, fullSentence] of cases) {
    test(text, () => {
      expect(read(text)).toEqual(atls.map((atl) => [atl, fullSentence]));
    });
  }

  test("a mark typed by the author doesn't end an ATL, because it has no entry", () => {
    const body = p(t("Lamps"), customFn(1), t(" glow."), fn(2));
    expect(readDraft(buildDraft({ body, footnotes: { 1: "Note.", 2: "Id." } })).footnotes[0]!.atl).toBe("Lamps glow.");
  });
});
