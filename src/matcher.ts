import { mentionedFootnotes, mentionedNeighbors } from "./cross-references";
import type { Footnote } from "./draft-reader";
import { btlLikeness, citesSame, sentenceLikeness, stillCites, withoutPages, wordCount } from "./likeness";
import { citesItself, FIRST_SIGNAL, PREVIOUS_SOURCE } from "./sources";

type Key = (footnote: Footnote) => string;
const BTL: Key = ({ btl }) => btl;
const BTL_AND_SENTENCE: Key = ({ btl, fullSentence }) => JSON.stringify([btl, fullSentence]);
const EVERYTHING: Key = ({ btl, fullSentence, atl }) => JSON.stringify([btl, fullSentence, atl]);

const hasWords = (text: string) => /\p{L}/u.test(text);
/** Other words for a source or a place somewhere else, as in "Doe, op. cit., at 5", "Doe, above, at 5", "the same act" or only "At 5". */
const POINTS_BACK =
  /(?<!\p{L})(?:(?:op|loc)\.?\s+cit|same\s+(?:source|act|statute|case|article|book|author|section|page|opinion|work)|(?:ante|post|above|below),?\s+(?:at|pp?\.|\d))(?!\p{L})|^(?:see\s+)?(?:at|pp?\.)\s+\d/iu;
/** "Id." and "See Doe, supra note 5" can be the text of any footnote. A full citation nearly always has a number. */
const standsAlone = (btl: string) => /\d/.test(btl) && !POINTS_BACK.test(btl) && mentionedNeighbors(btl).length === 0 && !PREVIOUS_SOURCE.test(btl) && !/\b(?:supra|infra)\b/i.test(btl) && mentionedFootnotes(btl).length === 0;

/** Any longer word in lowercase can mean that a text isn't a citation, as in "The rule took effect in May 1999". */
const SAYS_SOMETHING = /(?<![\p{L}\p{N}.'’-])\p{Ll}[\p{L}'’]{3,}/u;
/** The whole citations between the semicolons of a BTL, without their signals. The sources aren't used, because BTLs that can't be cut up with certainty are a single one. */
const citationsIn = (btl: string) =>
  btl
    .split(";")
    .map((part) => part.trim().replace(FIRST_SIGNAL, "").replace(/\.$/, ""))
    // A semicolon inside brackets isn't between two citations, as in "(on file; last visited May 2, 2024)".
    .filter((part) => /^[\p{Lu}\d][^()]*(?:\([^()]*\)[^()]*)*$/u.test(part) && wordCount(part) >= 4 && !SAYS_SOMETHING.test(part.replace(/\([^()]*\)/g, "")) && standsAlone(part));

export interface Matches {
  /** The place in the new round of each place in the previous one, for the footnotes that are certainly the same. */
  matches: Map<number, number>;
  /** The same for footnotes that may be the same, or may not. Each is in no more than one of these pairs. */
  possible: Map<number, number>;
}

/** Finds the footnotes that are the same in both rounds, by their places in each. A wrong match is worse than a missed one. */
export const matchFootnotes = (before: Footnote[], now: Footnote[]): Matches => new Matcher(before, now).run();

/** How alike two footnotes are. Each part goes from 0 to 1, and their sum from 0 to 2. */
interface Likeness {
  btl: number;
  /** The sentence and the ATL. Only the ATL tells footnotes in the same sentence apart. */
  text: number;
  sum: number;
}

/** Another footnote whose sum is within this of a pair's makes that pair uncertain. */
const MARGIN = 0.3;
/** Enough words for a sentence that is there once to be the same one, wherever it is now. */
const LONG_SENTENCE = 5;

class Matcher {
  /** The place in the new round of each place in the previous one. */
  private readonly found = new Map<number, number>();
  private readonly taken = new Set<number>();

  private readonly likenesses = new Map<string, Likeness>();

  constructor(private readonly before: Footnote[], private readonly now: Footnote[]) {}

  run(): Matches {
    // The surest comes first. Each match can make others sure, so it starts over after any that finds something.
    const rules = [
      () => this.matchUnique(EVERYTHING, (footnote) => hasWords(footnote.fullSentence) || standsAlone(footnote.btl)),
      () => this.matchByPosition(),
      () => this.matchUnique(BTL_AND_SENTENCE, ({ fullSentence }) => hasWords(fullSentence)),
      // A mark that moved, unless its old or new sentence shows that another footnote was rewritten.
      () => this.matchUnique(BTL, (footnote) => standsAlone(footnote.btl) && !this.isRepeated(footnote), true),
      () => this.matchEdited(),
    ];
    while (rules.some((rule) => rule()));
    return { matches: this.found, possible: this.findPossible() };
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
  private matchUnique(key: Key, isEnough: (footnote: Footnote) => boolean, checkRivals = false): boolean {
    const groups = this.group(key, this.freeBefore(), this.freeNow());
    const sure = groups.filter(({ before, now }) => before.length === 1 && now.length === 1 && isEnough(this.before[before[0]!]!) && !(checkRivals && this.hasRival(before[0]!, now[0]!)));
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
        if (same.before.length === 1 && !this.found.has(same.before[0]!) && !this.hasRival(same.before[0]!, same.now[0]!)) this.match(same.before[0]!, same.now[0]!);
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

  /** Matches footnotes that were edited, where nothing else comes close. */
  private matchEdited(): boolean {
    const now = this.freeNow();
    const pairs = this.freeBefore().flatMap((b) => now.map((n) => [b, n] as const));
    const sure = pairs.filter(([b, n]) => this.isSureEdit(b, n) && !this.hasRival(b, n));
    // Where two footnotes changed places, neither is certainly in its old one.
    const others = [...sure, ...pairs.filter(([b, n]) => this.likeness(b, n).sum >= 1.4)];
    const hasMoved = ([b, n]: readonly [number, number]) => others.some(([before, after]) => (before < b && after > n) || (before > b && after < n));
    const kept = sure.filter((pair) => this.isSureEdit(...pair, false) || !hasMoved(pair));
    for (const [b, n] of kept) this.match(b, n);
    return kept.length > 0;
  }

  /** Whether another footnote without a match is nearly as much like one of these two as they are like each other. */
  private hasRival(b: number, n: number): boolean {
    const pair = this.likeness(b, n);
    // A footnote on exactly the same words can always be a rewritten one.
    const isRival = (other: Likeness) => other.sum > pair.sum - MARGIN || (other.text === 1 && pair.text < 1);
    return this.freeNow().some((other) => other !== n && isRival(this.likeness(b, other))) || this.freeBefore().some((other) => other !== b && isRival(this.likeness(other, n)));
  }

  /** Whether two footnotes would certainly be the same one if no other footnote were like either of them. */
  private isSureEdit(b: number, n: number, isInPlace = this.isInSamePlace(b, n)): boolean {
    const { btl, text, sum } = this.likeness(b, n);
    const { fullSentence, btl: oldBtl } = this.before[b]!;
    // "Id." and "See supra note 5" can be the text of any footnote, and "The court agreed." the sentence of any.
    const namesSource = citesItself(oldBtl);
    const isSameBtl = btl === 1 && citesSame(oldBtl, this.now[n]!.btl) && this.haveSameNotes(b, n);
    if (isInPlace) return text === 1 || (isSameBtl && text >= (namesSource ? 0.5 : 0.8)) || (Math.min(btl, text) >= 0.5 && sum >= 1.4 && (this.keepsSources(b, n) || this.shareCitation(b, n)));
    if (namesSource && isSameBtl && text >= 0.8) return true;
    return text === 1 && ((btl >= 0.5 && this.shareCitation(b, n)) || (wordCount(fullSentence) >= LONG_SENTENCE && this.isOnlyOneThere(b, n)));
  }

  /**
   * Whether two footnotes have a whole citation in common that no other footnote has. How alike two citations are shows nothing:
   * "United States v. Doe" and "United States v. Roe" differ only in the word that counts.
   */
  private shareCitation(b: number, n: number): boolean {
    const isOnlyOne = (round: Footnote[], citation: string) => round.filter(({ btl }) => btl.includes(citation)).length === 1;
    const others = citationsIn(this.now[n]!.btl);
    return citationsIn(this.before[b]!.btl).some((one) => others.includes(one) && isOnlyOne(this.before, one) && isOnlyOne(this.now, one));
  }

  /** Whether the new BTL still cites everything that the old one did, maybe on other pages, whatever was added. */
  private keepsSources(b: number, n: number): boolean {
    const [before, now] = [this.before[b]!, this.now[n]!];
    // Words that name no source, such as "Id. at 5", are still the same ones only on the same sentence.
    if (!citesItself(before.btl) && before.fullSentence !== now.fullSentence) return false;
    return stillCites(withoutPages(before.btl), withoutPages(now.btl)) && this.haveSameNotes(b, n);
  }

  /** Whether the footnotes that the old BTL refers to are still behind the new one. "Doe, supra note 1" and "Doe, supra note 2" can be two works. */
  private haveSameNotes(b: number, n: number): boolean {
    const [before, now] = [this.before[b]!.btl, this.now[n]!.btl];
    const [notes, notesNow] = [mentionedFootnotes(before), mentionedFootnotes(now)];
    // Drafts can have numbers that nobody updated. In another place it's more likely that another note is meant.
    if ((before === now && this.isInSamePlace(b, n)) || notes.length === 0) return true;
    // One without a match yet can still get one, and then this is asked again.
    return notes.every((number) => {
      const place = this.before.findIndex((one) => one.number === number);
      return notesNow.includes(place < 0 ? number : this.now[this.found.get(place) ?? -1]?.number ?? -1);
    });
  }

  /** Whether the nearest footnotes with a match before these two match each other, and the nearest ones after them too. */
  private isInSamePlace(b: number, n: number): boolean {
    let [first, last] = [b - 1, b + 1];
    while (first >= 0 && !this.found.has(first)) first--;
    while (last < this.before.length && !this.found.has(last)) last++;
    let [firstNow, lastNow] = [n - 1, n + 1];
    while (firstNow >= 0 && !this.taken.has(firstNow)) firstNow--;
    while (lastNow < this.now.length && !this.taken.has(lastNow)) lastNow++;
    return (this.found.get(first) ?? -1) === firstNow && (this.found.get(last) ?? this.now.length) === lastNow;
  }

  /** Whether no other footnote of either round is on the same words. */
  private isOnlyOneThere(b: number, n: number): boolean {
    const isAlone = (round: Footnote[], one: Footnote) => round.filter(({ fullSentence, atl }) => fullSentence === one.fullSentence && atl === one.atl).length === 1;
    return isAlone(this.before, this.before[b]!) && isAlone(this.now, this.now[n]!);
  }

  private likeness(b: number, n: number): Likeness {
    const known = this.likenesses.get(`${b} ${n}`);
    if (known) return known;
    const [before, now] = [this.before[b]!, this.now[n]!];
    const btl = btlLikeness(before.btl, now.btl);
    const sentence = sentenceLikeness(before.fullSentence, now.fullSentence);
    const text = sentence && (sentence + sentenceLikeness(before.atl, now.atl)) / 2;
    const likeness = { btl, text, sum: btl + text };
    this.likenesses.set(`${b} ${n}`, likeness);
    return likeness;
  }

  /** Pairs up what is left where a footnote could be an edited version of another one, the most alike first. */
  private findPossible(): Map<number, number> {
    const now = this.freeNow();
    const pairs = this.freeBefore().flatMap((b) => now.map((n) => ({ b, n, ...this.likeness(b, n) })));
    const possible = new Map<number, number>();
    const used = new Set<number>();
    for (const { b, n, btl, text } of pairs.sort((one, other) => other.sum - one.sum)) {
      if (possible.has(b) || used.has(n)) continue;
      if (text < 0.5 && !(btl >= 0.6 && (citesItself(this.before[b]!.btl) || this.isInSamePlace(b, n)))) continue;
      possible.set(b, n);
      used.add(n);
    }
    return possible;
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

