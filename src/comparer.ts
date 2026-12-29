import { mentionedFootnotes, mentionedNeighbors } from "./cross-references";
import type { Footnote } from "./draft-reader";
import { sameFormats } from "./formatted-text";
import type { Change } from "./labels";
import { hasPlaceholder } from "./placeholders";
import { citesItself, PREVIOUS_SOURCE } from "./sources";

export interface Comparison {
  /** One for each footnote of the new draft, in order. */
  footnotes: { change: Change; /** Its place in the previous round, if it was there. */ previous?: number }[];
  /** The footnotes of the previous round that the new draft doesn't have, in order. */
  deleted: { change: Change; previous: number }[];
}

/**
 * Compares the footnotes of two rounds. Only footnotes with the same BTL are matched, so one that was edited counts as
 * deleted and new, and the reasons say that it may have been edited. A wrong match is worse than a missed one.
 */
export function compare(before: Footnote[], now: Footnote[], previousRound: number): Comparison {
  const matches = new Matcher(before, now).run();
  const previousOf = new Map([...matches].map(([b, n]) => [n, b]));
  const changes = new Differences(before, now, matches, previousOf);
  const [then, current] = [`round ${previousRound}`, `round ${previousRound + 1}`];

  /** Tells whether other footnotes have this text, and whether one of them has no match. */
  const sameText = (btl: string, others: Footnote[], isMatched: (i: number) => boolean) => {
    const same = others.flatMap((other, i) => (other.btl === btl ? [i] : []));
    return same.length === 0 ? "none" : same.every(isMatched) ? "matched" : "unclear";
  };
  return {
    footnotes: now.map(({ btl }, n) => {
      const previous = previousOf.get(n);
      if (previous !== undefined) return { previous, change: changes.describe(previous, n) };
      const reason = {
        none: `Added or edited in ${current}. No footnote in ${then} has the same text`,
        matched: `Added in ${current}. Each footnote in ${then} with the same text matches another one`,
        unclear: `Added or moved in ${current}. A footnote in ${then} has the same text, but it isn't clear that it's this one`,
      }[sameText(btl, before, (b) => matches.has(b))];
      return { change: { label: "New", reason } };
    }),
    deleted: before.flatMap(({ number, btl }, previous) => {
      if (matches.has(previous)) return [];
      const reason = {
        none: `Deleted or edited in ${current}, where no footnote has the same text`,
        matched: `Deleted in ${current}. Each footnote there with the same text matches another one`,
        unclear: `Deleted or moved in ${current}. A footnote there has the same text, but it isn't clear that it's this one`,
      }[sameText(btl, now, (n) => previousOf.has(n))];
      return [{ previous, change: { label: "Deleted", previousNumber: number, reason } }];
    }),
  };
}

type Key = (footnote: Footnote) => string;
const BTL: Key = ({ btl }) => btl;
const BTL_AND_SENTENCE: Key = ({ btl, fullSentence }) => JSON.stringify([btl, fullSentence]);
const EVERYTHING: Key = ({ btl, fullSentence, atl }) => JSON.stringify([btl, fullSentence, atl]);

const hasWords = (text: string) => /\p{L}/u.test(text);
/** "Id." and "See Doe, supra note 5" can be the text of any footnote. A full citation nearly always has a number. */
const standsAlone = ({ btl }: Footnote) => /\d/.test(btl) && !PREVIOUS_SOURCE.test(btl) && !/\b(?:supra|infra)\b/i.test(btl) && mentionedFootnotes(btl).length === 0;

/** Finds the footnotes that are the same in both rounds, by their places in each. */
class Matcher {
  /** The place in the new round of each place in the previous one. */
  private readonly found = new Map<number, number>();
  private readonly taken = new Set<number>();

  constructor(private readonly before: Footnote[], private readonly now: Footnote[]) {}

  run(): Map<number, number> {
    // The surest comes first. Each match can make others sure, so it starts over after any that finds something.
    const rules = [
      () => this.matchUnique(EVERYTHING, (footnote) => hasWords(footnote.fullSentence) || standsAlone(footnote)),
      () => this.matchByPosition(),
      () => this.matchUnique(BTL_AND_SENTENCE, ({ fullSentence }) => hasWords(fullSentence)),
      () => this.matchUnique(BTL, (footnote) => standsAlone(footnote) && !this.isRepeated(footnote)),
    ];
    while (rules.some((rule) => rule()));
    return this.found;
  }

  private match(before: number, now: number): void {
    this.found.set(before, now);
    this.taken.add(now);
  }

  private freeBefore = () => this.before.flatMap((_, b) => (this.found.has(b) ? [] : [b]));
  private freeNow = () => this.now.flatMap((_, n) => (this.taken.has(n) ? [] : [n]));

  /** Whether either round has several footnotes with this text, matched or not. */
  private isRepeated = ({ btl }: Footnote) => [this.before, this.now].some((round) => round.filter((one) => one.btl === btl).length > 1);

  /** Matches footnotes that only one footnote in each round could be. */
  private matchUnique(key: Key, isEnough: (footnote: Footnote) => boolean): boolean {
    const groups = this.group(key, this.freeBefore(), this.freeNow());
    const sure = groups.filter(({ before, now }) => before.length === 1 && now.length === 1 && isEnough(this.before[before[0]!]!));
    for (const { before, now } of sure) this.match(before[0]!, now[0]!);
    return sure.length > 0;
  }

  /** Matches footnotes that are between the same two footnotes in both rounds. */
  private matchByPosition(): boolean {
    const sizeBefore = this.found.size;
    for (const { before, now } of this.gaps()) {
      // Identical in every way, so their order is all that tells them apart.
      for (const same of this.group(EVERYTHING, before, now)) {
        if (same.before.length === same.now.length) same.before.forEach((b, i) => this.match(b, same.now[i]!));
      }
      // Nothing was added or deleted here, so a footnote whose text is there once is the same one, even on a changed sentence.
      const texts = (places: number[], footnotes: Footnote[]) => JSON.stringify(places.map((i) => footnotes[i]!.btl));
      if (texts(before, this.before) !== texts(now, this.now)) continue;
      for (const same of this.group(BTL, before, now)) {
        if (same.before.length === 1 && !this.found.has(same.before[0]!)) this.match(same.before[0]!, same.now[0]!);
      }
    }
    return this.found.size > sizeBefore;
  }

  /** The footnotes without a match that come right after one another, where the same footnotes are around them in both rounds. */
  private gaps(): { before: number[]; now: number[] }[] {
    const gaps: { before: number[]; now: number[] }[] = [];
    for (let start = 0; start < this.before.length; start++) {
      if (this.found.has(start)) continue;
      let end = start;
      while (end < this.before.length && !this.found.has(end)) end++;
      const from = start === 0 ? 0 : this.found.get(start - 1)! + 1;
      const to = end === this.before.length ? this.now.length : this.found.get(end)!;
      const now = range(from, to);
      if (now.length > 0 && !now.some((n) => this.taken.has(n))) gaps.push({ before: range(start, end), now });
      start = end;
    }
    return gaps;
  }

  private group(key: Key, before: number[], now: number[]): { before: number[]; now: number[] }[] {
    const groups = new Map<string, { before: number[]; now: number[] }>();
    const groupOf = (footnote: Footnote) => {
      const name = key(footnote);
      if (!groups.has(name)) groups.set(name, { before: [], now: [] });
      return groups.get(name)!;
    };
    for (const b of before) groupOf(this.before[b]!).before.push(b);
    for (const n of now) groupOf(this.now[n]!).now.push(n);
    return [...groups.values()];
  }
}

const range = (from: number, to: number) => Array.from({ length: Math.max(0, to - from) }, (_, i) => from + i);

/** Works out what else changed about footnotes that have the same BTL. */
class Differences {
  /** For each footnote, what may be a different source now, although its text is the same. */
  private readonly mayCiteAnother: { notes: number[]; neighbor: boolean; previousSource: boolean }[] = [];

  constructor(
    private readonly before: Footnote[],
    private readonly now: Footnote[],
    private readonly matches: Map<number, number>,
    previousOf: Map<number, number>,
  ) {
    /** Whether an "Id." right after the footnote before this one may refer to a different source now. */
    let mayDiffer = false;
    now.forEach((footnote, n) => {
      const b = previousOf.get(n);
      const text = `${footnote.btl}\n${footnote.fullSentence}`;
      const notes = mentionedFootnotes(text).filter((number) => !this.isSameNote(number));
      const neighbor = mentionedNeighbors(text).some((steps) => b === undefined || !this.isSameNeighbor(b, n, steps));
      const followsAnother = mayDiffer || b === undefined || !this.isSameNeighbor(b, n, -1);
      // Up to the first source that is certainly named, "Id." can refer to a source in an earlier footnote.
      const named = footnote.sources.findIndex(({ text }) => citesItself(text));
      const refersBack = footnote.sources.slice(0, named < 0 ? undefined : named + 1).some(({ text }) => PREVIOUS_SOURCE.test(text));
      this.mayCiteAnother.push({ notes, neighbor, previousSource: refersBack && followsAnother });
      // An "Id." after a footnote that names no source refers to one before that footnote.
      mayDiffer = b === undefined || notes.length > 0 || neighbor || (followsAnother && (refersBack || named < 0)) || (named < 0 && hasPlaceholder(footnote.btl));
    });
  }

  /** Whether a number belongs to the same footnote in both rounds, or to none. */
  private isSameNote(number: number): boolean {
    const [b, ...moreBefore] = this.before.flatMap((one, i) => (one.number === number ? [i] : []));
    const [n, ...moreNow] = this.now.flatMap((one, i) => (one.number === number ? [i] : []));
    if (moreBefore.length + moreNow.length > 0) return false;
    return b === undefined ? n === undefined : n !== undefined && this.matches.get(b) === n;
  }

  /** Whether the footnote so many steps from a matched one is the same in both rounds, or there is none in either. */
  private isSameNeighbor(b: number, n: number, steps: number): boolean {
    const isInBoth = this.before[b + steps] !== undefined && this.now[n + steps] !== undefined;
    return isInBoth ? this.matches.get(b + steps) === n + steps : this.before[b + steps] === this.now[n + steps];
  }

  describe(b: number, n: number): Change {
    const [before, now] = [this.before[b]!, this.now[n]!];
    const { notes, neighbor, previousSource } = this.mayCiteAnother[n]!;
    const reasons = [
      now.fullSentence !== before.fullSentence && "The sentence changed",
      now.fullSentence === before.fullSentence && now.atl !== before.atl && "The ATL covers a different part of the sentence",
      notes.length === 1 && `Note ${notes[0]} may be a different footnote now`,
      notes.length > 1 && `Notes ${notes.join(", ")} may be different footnotes now`,
      neighbor && "It mentions the footnotes before or after it, which may be different ones now",
      previousSource && "“Id.” may refer to a different source now",
      hasPlaceholder(`${now.btl}\n${now.fullSentence}`) && "It has a symbol, equation, picture or other content that the tool can't compare",
    ].filter((reason) => reason !== false);
    const previousNumber = before.number;
    if (reasons.length > 0) return { label: "Changed", previousNumber, reason: reasons.join(". ") };
    const texts = ["btl", "atl", "fullSentence"] as const;
    if (!texts.every((text) => sameFormats(now.formats[text], before.formats[text]))) return { label: "Minor", previousNumber, reason: "Only formatting changed" };
    if (now.number !== before.number) return { label: "Renumbered", previousNumber, reason: "Only the number changed" };
    return { label: "Unchanged", previousNumber, reason: "Nothing changed" };
  }
}
