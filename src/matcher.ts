import { mentionedFootnotes, mentionedNeighbors } from "./cross-references";
import type { Footnote } from "./draft-reader";
import { btlLikeness, citesSame, numberless, sentenceLikeness, stillCites, tellingLikeness, withoutPages, wordCount, wordsOnlyIn } from "./likeness";
import { hasPlaceholder } from "./placeholders";
import { meanSame, Meanings } from "./meaning";
import { citesItself, FIRST_SIGNAL, PREVIOUS_SOURCE, refersToEarlier, splitAtSemicolons } from "./sources";

type Key = (footnote: Footnote) => string;
const BTL: Key = ({ btl }) => btl;
const BTL_AND_SENTENCE: Key = ({ btl, fullSentence }) => JSON.stringify([btl, fullSentence]);
const EVERYTHING: Key = ({ btl, fullSentence, atl }) => JSON.stringify([btl, fullSentence, atl]);

const hasWords = (text: string) => /\p{L}/u.test(text);
/** Other words for a source or a place somewhere else, as in "Doe, op. cit., at 5", "Doe, above, at 5", "the same act" or only "At 5". */
export const POINTS_BACK =
  /(?<!\p{L})(?:(?:op|loc)\.?\s+cit|same\s+(?:source|act|statute|case|article|book|author|section|page|opinion|work)|(?:ante|post|above|below),?\s+(?:at|pp?\.|\d))(?!\p{L})|^(?:see\s+)?(?:at|pp?\.)\s+\d/iu;
/** "Id." and "See Doe, supra note 5" can be the text of any footnote. A full citation nearly always has a number. */
const independent = (btl: string, usesPrevious = PREVIOUS_SOURCE.test(btl)) => !POINTS_BACK.test(btl) && mentionedNeighbors(btl, 1).length === 0 && !usesPrevious && !/\b(?:supra|infra)\b/i.test(btl) && mentionedFootnotes(btl).length === 0;
const standsAlone = (btl: string) => /\d/.test(btl) && independent(btl);

/** Any longer word in lowercase can mean that a text isn't a citation, as in "The rule took effect in May 1999". */
const SAYS_SOMETHING = /(?<![\p{L}\p{N}.'’-])\p{Ll}[\p{L}'’]{3,}/u;
/** The whole citations between the semicolons of a BTL, without their signals. The sources aren't used, because BTLs that can't be cut up with certainty are a single one. */
const citationsIn = (btl: string) =>
  btl
    .split(";")
    .map((part) => part.trim().replace(FIRST_SIGNAL, "").replace(/\.$/, ""))
    // A semicolon inside brackets isn't between two citations, as in "(on file; last visited May 2, 2024)".
    .filter((part) => /^[\p{Lu}\d][^()]*(?:\([^()]*\)[^()]*)*$/u.test(part) && wordCount(part) >= 4 && !SAYS_SOMETHING.test(part.replace(/\([^()]*\)/g, "")) && standsAlone(part));

const plainPart = (part: string) => part.trim().replace(/[.;\s]+$/, "").replace(/\s+/g, " ").toLowerCase();
export const citeParts = (btl: string): string[] =>
  splitAtSemicolons(btl)
    .map((part) => numberless(part).trim().replace(/[.;\s]+$/, "").replace(/\s+/g, " ").toLowerCase())
    .filter(Boolean);

function sameMultiset(a: string[], b: string[]): boolean {
  if (a.length !== b.length || a.length === 0) return false;
  const counts = new Map<string, number>();
  for (const part of a) counts.set(part, (counts.get(part) ?? 0) + 1);
  for (const part of b) {
    const left = counts.get(part) ?? 0;
    if (left === 0) return false;
    counts.set(part, left - 1);
  }
  return true;
}

export interface Split {
  /** Place of the old footnote in `before`. */
  before: number;
  /** Places of the new footnotes in `now`, in article order. */
  now: number[];
  /** Which place in `now` gets the old sourcing (the closest match, or the best guess when unclear). */
  kept: number;
  /** Whether it is clear which new footnote is the closest match. When false, `kept` is marked Unsure. */
  isClear: boolean;
}

export interface Combination {
  /** Places of the old footnotes in `before`, in article order. */
  before: number[];
  /** Place of the new footnote in `now`. */
  now: number;
}

export interface Matches {
  /** The place in the new round of each place in the previous one, for the footnotes that are certainly the same. */
  matches: Map<number, number>;
  /** The same for footnotes that may be the same, or may not. Each is in no more than one of these pairs. */
  possible: Map<number, number>;
  /** Every plausible new location, including alternatives left out of the one-to-one suggestions. */
  candidates: Set<number>;
  /** The matches, by their place in the new round, whose BTL has the same words but may mean another source now, such as "Id." */
  citesAnother: Set<number>;
  /** Old footnotes that were split into two or more new ones, keyed by place in `before`. */
  splits: Map<number, Split>;
  /** New footnotes formed by combining two or more old ones, keyed by place in `now`. */
  combinations: Map<number, Combination>;
}

const wordsIn = ({ atl, fullSentence }: Footnote) => `${atl} ${fullSentence}`;

/** Finds the footnotes that are the same in both rounds, by their places in each. A wrong match is worse than a missed one. */
export const matchFootnotes = (before: Footnote[], now: Footnote[]): Matches => new Matcher(before, now).run();

/** No neighbors survive in the deleted section. Require unique, identical wording and no dependence on a missing citation context. */
export function returningFootnotes(before: Footnote[], now: Footnote[], deleted: Footnote[]): Map<number, number> {
  const returned = new Map<number, number>();
  if (!deleted.length) return returned;
  const active = new Set(before.map(EVERYTHING));
  const unique = new Map<string, number | undefined>();
  deleted.forEach((one, i) => {
    const key = EVERYTHING(one);
    unique.set(key, unique.has(key) ? undefined : i);
  });
  const keys = now.map(EVERYTHING);
  keys.forEach((key, n) => {
    const old = unique.get(key);
    if (old === undefined || active.has(key) || keys.indexOf(key) !== keys.lastIndexOf(key)) return;
    const { btl, fullSentence, sources } = now[n]!;
    if (!hasPlaceholder(key) && independent(btl, refersToEarlier(sources)) && (hasWords(fullSentence) || /\d/.test(btl))) returned.set(n, old);
  });
  return returned;
}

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
/** From here on, two sentences may be versions of one. */
const RELATED = 0.4;
/** From here on, two sentences agree enough to support a match. */
const SIMILAR = 0.5;
/** From here on, two sentences are the same one with a small edit. */
const NEARLY_SAME = 0.8;

/**
 * A certain match nearly always takes two signs that agree, out of what a footnote cites, its sentence and its place. A sign
 * that says nothing, such as the text "Id.", doesn't count, and a better sentence somewhere else tells against a match.
 */
class Matcher {
  /** The place in the new round of each place in the previous one. */
  private readonly found = new Map<number, number>();
  private readonly taken = new Set<number>();
  private readonly splits = new Map<number, Split>();
  private readonly combinations = new Map<number, Combination>();
  /** Old footnotes reserved for a combination or unclear split so findPossible skips them. */
  private readonly reservedBefore = new Set<number>();
  /** New footnotes reserved for a split so findPossible skips them. */
  private readonly reservedNow = new Set<number>();
  private readonly splitPossible = new Map<number, number>();

  private readonly likenesses = new Map<string, Likeness>();

  constructor(private readonly before: Footnote[], private readonly now: Footnote[]) {}

  run(): Matches {
    // The surest comes first. Each match can make others sure, so it starts over after any that finds something.
    const exactRules = [
      () => this.matchUnique(EVERYTHING, (b) => hasWords(this.before[b]!.fullSentence) || standsAlone(this.before[b]!.btl)),
      // When the wording repeats, an exact destination can distinguish otherwise
      // identical notes before their position breaks the tie.
      () => this.matchUnique((one) => JSON.stringify([EVERYTHING(one), one.links]), (b) => {
        const note = this.before[b]!;
        return !!note.links?.btl.length && independent(note.btl) && hasWords(note.fullSentence);
      }),
      () => this.matchByPosition(),
      () => this.matchUnique(BTL_AND_SENTENCE, (b, n) => hasWords(this.before[b]!.fullSentence) && !this.hasExactRival(b, n)),
      () => this.matchUnique(BTL, (b, n) => standsAlone(this.before[b]!.btl) && !this.isRepeated(this.before[b]!) && this.hasSupport(b, n) && !this.hasRival(b, n)),
    ];
    const rules = [...exactRules, () => this.matchEdited()];
    while (exactRules.some((rule) => rule()));
    // Detect exact contiguous combinations and splits before fuzzy 1-to-1 edit matching
    // grabs the larger part (e.g. a 5-source footnote split into 4 + 1, or 2 + 1 combined into 3).
    this.matchCombinations();
    const unconfirmedSplits = this.matchSplits();
    while (rules.some((rule) => rule()));
    while (this.confirmSplits(unconfirmedSplits)) {
      while (rules.some((rule) => rule()));
    }
    const [meant, means] = [new Meanings(this.before), new Meanings(this.now)];
    const { possible, candidates } = this.findPossible();
    for (const [b, n] of this.splitPossible) {
      possible.set(b, n);
      candidates.add(n);
    }
    for (const split of this.splits.values()) for (const n of split.now) candidates.add(n);
    for (const n of this.combinations.keys()) candidates.add(n);
    const citesAnother = [...this.found, ...possible].flatMap(([b, n]) => (this.before[b]!.btl === this.now[n]!.btl && !meanSame(meant.of(b), means.of(n)) ? [n] : []));
    return { matches: this.found, possible, candidates, citesAnother: new Set(citesAnother), splits: this.splits, combinations: this.combinations };
  }

  private match(before: number, now: number): void {
    this.found.set(before, now);
    this.taken.add(now);
  }

  private freeBefore = () => this.before.flatMap((_, b) => (this.found.has(b) || this.reservedBefore.has(b) ? [] : [b]));
  private freeNow = () => this.now.flatMap((_, n) => (this.taken.has(n) || this.reservedNow.has(n) ? [] : [n]));

  private canGroupNotes(notes: Footnote[], fullSentence: string): boolean {
    if (!hasWords(fullSentence) || hasPlaceholder(fullSentence)) return false;
    return notes.every((note) => {
      if (note.fullSentence !== fullSentence || hasPlaceholder(note.btl)) return false;
      const parts = citeParts(note.btl);
      return parts.length > 0 && parts.some(standsAlone);
    });
  }

  private matchCombinations(): void {
    const freeB = new Set(this.freeBefore());
    const freeN = this.freeNow();
    const found: { bs: number[]; n: number; key: string }[] = [];
    for (const n of freeN) {
      const target = this.now[n]!;
      if (!hasWords(target.fullSentence) || hasPlaceholder(target.fullSentence) || hasPlaceholder(target.btl)) continue;
      const targetParts = citeParts(target.btl);
      if (targetParts.length < 2) continue;
      const key = JSON.stringify([target.fullSentence, [...targetParts].sort()]);
      for (let start = 0; start < this.before.length; start++) {
        if (!freeB.has(start) || this.before[start]!.fullSentence !== target.fullSentence) continue;
        const parts: string[] = [];
        const bs: number[] = [];
        for (let end = start; end < this.before.length && freeB.has(end); end++) {
          const note = this.before[end]!;
          if (note.fullSentence !== target.fullSentence) break;
          const own = citeParts(note.btl);
          if (own.length === 0) break;
          bs.push(end);
          parts.push(...own);
          if (parts.length > targetParts.length) break;
          if (bs.length >= 2 && parts.length === targetParts.length && sameMultiset(parts, targetParts) && this.canGroupNotes(bs.map((b) => this.before[b]!), target.fullSentence)) {
            found.push({ bs: [...bs], n, key });
          }
        }
      }
    }
    const nowKeys = freeN.map((n) => JSON.stringify([this.now[n]!.fullSentence, [...citeParts(this.now[n]!.btl)].sort()]));
    const unique = found.filter(({ bs, n, key }) =>
      nowKeys.filter((other) => other === key).length === 1 &&
      found.every((other) => (other.n === n && other.bs.join() === bs.join()) || (other.n !== n && !other.bs.some((b) => bs.includes(b)))));
    for (const { bs, n } of unique) {
      this.match(bs[0]!, n);
      for (const b of bs.slice(1)) this.reservedBefore.add(b);
      this.combinations.set(n, { before: bs, now: n });
    }
  }

  private matchSplits(): { b: number; ns: number[]; kept: number }[] {
    const freeB = this.freeBefore();
    const freeN = new Set(this.freeNow());
    const found: { b: number; ns: number[]; key: string }[] = [];
    for (const b of freeB) {
      const source = this.before[b]!;
      if (!hasWords(source.fullSentence) || hasPlaceholder(source.fullSentence) || hasPlaceholder(source.btl)) continue;
      const sourceParts = citeParts(source.btl);
      if (sourceParts.length < 2) continue;
      const key = JSON.stringify([source.fullSentence, [...sourceParts].sort()]);
      for (let start = 0; start < this.now.length; start++) {
        if (!freeN.has(start) || this.now[start]!.fullSentence !== source.fullSentence) continue;
        const parts: string[] = [];
        const ns: number[] = [];
        for (let end = start; end < this.now.length && freeN.has(end); end++) {
          const note = this.now[end]!;
          if (note.fullSentence !== source.fullSentence) break;
          const own = citeParts(note.btl);
          if (own.length === 0) break;
          ns.push(end);
          parts.push(...own);
          if (parts.length > sourceParts.length) break;
          if (ns.length >= 2 && parts.length === sourceParts.length && sameMultiset(parts, sourceParts) && this.canGroupNotes(ns.map((n) => this.now[n]!), source.fullSentence)) {
            found.push({ b, ns: [...ns], key });
          }
        }
      }
    }
    const beforeKeys = freeB.map((b) => JSON.stringify([this.before[b]!.fullSentence, [...citeParts(this.before[b]!.btl)].sort()]));
    const unique = found.filter(({ b, ns, key }) =>
      beforeKeys.filter((other) => other === key).length === 1 &&
      found.every((other) => (other.b === b && other.ns.join() === ns.join()) || (other.b !== b && !other.ns.some((n) => ns.includes(n)))));
    const pending: { b: number; ns: number[]; kept: number }[] = [];
    for (const { b, ns } of unique) {
      const ranked = ns
        .map((n) => ({ n, parts: citeParts(this.now[n]!.btl).length, words: wordCount(this.now[n]!.btl), sum: this.likeness(b, n).sum }))
        .sort((a, other) => other.parts - a.parts || other.words - a.words || other.sum - a.sum || a.n - other.n);
      const hasLarger = ranked[0]!.parts > ranked[1]!.parts;
      const isClear = hasLarger && this.splitRefsMatch(this.before[b]!.btl, ns.map((n) => this.now[n]!.btl).join("; "));
      const kept = ranked[0]!.n;
      this.splits.set(b, { before: b, now: ns, kept, isClear });
      for (const n of ns) if (n !== kept) this.reservedNow.add(n);
      if (isClear) {
        this.match(b, kept);
      } else {
        this.reservedBefore.add(b);
        this.reservedNow.add(kept);
        this.splitPossible.set(b, kept);
        // Cross-references may point to footnotes that match only after edit matching runs.
        if (hasLarger) pending.push({ b, ns, kept });
      }
    }
    return pending;
  }

  /** Promotes pending splits with a strictly larger part once referenced footnotes have matched. */
  private confirmSplits(pending: { b: number; ns: number[]; kept: number }[]): boolean {
    let confirmed = false;
    for (let i = pending.length - 1; i >= 0; i--) {
      const { b, ns, kept } = pending[i]!;
      if (!this.splitRefsMatch(this.before[b]!.btl, ns.map((n) => this.now[n]!.btl).join("; "))) continue;
      this.splits.get(b)!.isClear = true;
      this.reservedBefore.delete(b);
      this.reservedNow.delete(kept);
      this.splitPossible.delete(b);
      this.match(b, kept);
      pending.splice(i, 1);
      confirmed = true;
    }
    return confirmed;
  }

  /** Whether every cross-reference in a split still maps to the same matched footnote and still names its sources. */
  private splitRefsMatch(oldBtl: string, joinedNewBtl: string): boolean {
    const oldParts = splitAtSemicolons(oldBtl);
    const newParts = splitAtSemicolons(joinedNewBtl);
    const oldKey = (p: string) => plainPart(numberless(p));
    const remaining = [...newParts];
    for (const oldP of oldParts) {
      const exactAt = remaining.findIndex((q) => plainPart(q) === plainPart(oldP));
      const key = oldKey(oldP);
      const matchAt = exactAt >= 0 ? exactAt : remaining.findIndex((q) => oldKey(q) === key);
      if (matchAt < 0) return false;
      const newP = remaining.splice(matchAt, 1)[0]!;
      const oldNums = mentionedFootnotes(oldP);
      const newNums = mentionedFootnotes(newP);
      if (oldNums.length !== newNums.length) return false;
      for (let i = 0; i < oldNums.length; i++) {
        const bIdx = this.before.findIndex((f) => f.number === oldNums[i]!);
        const nIdx = bIdx >= 0 ? this.found.get(bIdx) : undefined;
        if (nIdx === undefined || this.now[nIdx]!.number !== newNums[i]! || !this.stillNames(bIdx, nIdx)) return false;
      }
    }
    return true;
  }

  /** Whether either round has several footnotes with this text, matched or not. */
  private isRepeated = ({ btl }: Footnote) => [this.before, this.now].some((round) => round.filter((one) => one.btl === btl).length > 1);

  /** Matches footnotes that only one footnote in each round could be. */
  private matchUnique(key: Key, isEnough: (b: number, n: number) => boolean): boolean {
    const groups = this.group(key, this.freeBefore(), this.freeNow());
    const sure = groups.filter(({ before, now }) => before.length === 1 && now.length === 1 && isEnough(before[0]!, now[0]!));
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
      // Nothing was added or deleted here, so a footnote that is there once is probably the same one, even on a changed sentence.
      const texts = (places: number[], footnotes: Footnote[]) => JSON.stringify(places.map((i) => footnotes[i]!.btl));
      if (texts(before, this.before) !== texts(now, this.now)) continue;
      for (const same of this.group(BTL, before, now)) {
        const [b, n] = [same.before[0]!, same.now[0]!];
        if (same.before.length === 1 && !this.found.has(b) && this.isSameThere(b, n) && !this.hasRival(b, n)) this.match(b, n);
      }
    }
    return this.found.size > sizeBefore;
  }

  /** Whether two footnotes with the same text in the same place are one. Only a text that names its source is a sign of its own. */
  private isSameThere(b: number, n: number): boolean {
    if (this.haveNoSentence(b, n) || (standsAlone(this.before[b]!.btl) && this.isBetweenSame(b, n))) return true;
    if (this.onlySameForm(b, n)) return false;
    const { text } = this.likeness(b, n);
    // With nearly the same sentence, the place and the sentence agree. The label then says that an "Id." may mean another source.
    return text >= NEARLY_SAME || (text >= SIMILAR && this.pointsToSame(b, n));
  }

  /** Whether the sentence or the place agrees with the same full citation. A citation can move to another footnote on its own. */
  private hasSupport = (b: number, n: number) => (this.likeness(b, n).text >= SIMILAR && !this.onlySameForm(b, n)) || this.haveNoSentence(b, n) || this.isBetweenSame(b, n);

  /** Be cautious when common words account for much of the apparent similarity. */
  private onlySameForm(b: number, n: number): boolean {
    const { text } = this.likeness(b, n);
    if (text === 1) return false;
    const telling = tellingLikeness(wordsIn(this.before[b]!), wordsIn(this.now[n]!));
    return telling <= 0.6 && text - telling >= 0.2;
  }

  /** Whether neither footnote has a sentence, so that it says nothing. */
  private haveNoSentence = (b: number, n: number) => !hasWords(this.before[b]!.fullSentence) && !hasWords(this.now[n]!.fullSentence);

  /** Whether two footnotes are right between the same two, or at the start or end of the article. */
  private isBetweenSame(b: number, n: number): boolean {
    const isBefore = b === 0 ? n === 0 : this.found.get(b - 1) === n - 1;
    const isAfter = b === this.before.length - 1 ? n === this.now.length - 1 : this.found.get(b + 1) === n + 1;
    return isBefore && isAfter;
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

  /** Whether two footnotes are on different words, and one without a match is on exactly the words of either, such as another part of the same sentence. */
  private hasExactRival(b: number, n: number): boolean {
    if (this.likeness(b, n).text === 1) return false;
    return this.freeNow().some((other) => this.likeness(b, other).text === 1) || this.freeBefore().some((other) => this.likeness(other, n).text === 1);
  }

  /** Whether another footnote without a match is nearly as much like one of these two as they are like each other. */
  private hasRival(b: number, n: number): boolean {
    const pair = this.likeness(b, n);
    const [before, now] = [this.before[b]!, this.now[n]!];
    /** Whether another footnote has as many of a sentence's own words, so that the pair may only have the form of a sentence in common. */
    const hasBetterSentence = (sentence: Footnote, inPair: Footnote, other: Footnote) => {
      const [onlyInPair, onlyInOther] = wordsOnlyIn(wordsIn(sentence), wordsIn(inPair), wordsIn(other));
      return onlyInOther >= onlyInPair;
    };
    const isRival = (other: Likeness, isBetter: () => boolean) => other.sum > pair.sum - MARGIN || (pair.text < 1 && (other.text === 1 || (other.text >= RELATED && isBetter())));
    return (
      this.freeNow().some((other) => other !== n && isRival(this.likeness(b, other), () => hasBetterSentence(before, now, this.now[other]!))) ||
      this.freeBefore().some((other) => other !== b && isRival(this.likeness(other, n), () => hasBetterSentence(now, before, this.before[other]!)))
    );
  }

  /** Whether two footnotes would certainly be the same one if no other footnote were like either of them. */
  private isSureEdit(b: number, n: number, isInPlace = this.isInSamePlace(b, n)): boolean {
    const { btl, text, sum } = this.likeness(b, n);
    if (text >= SIMILAR && this.onlySameForm(b, n)) return false;
    const { fullSentence, btl: oldBtl } = this.before[b]!;
    // "Id." and "See supra note 5" can be the text of any footnote, and "The court agreed." the sentence of any.
    const namesSource = citesItself(oldBtl);
    const isSameBtl = btl === 1 && citesSame(oldBtl, this.now[n]!.btl) && this.pointsToSame(b, n);
    if (isInPlace) return text === 1 || (oldBtl === this.now[n]!.btl && text >= NEARLY_SAME) || (isSameBtl && text >= (namesSource ? SIMILAR : NEARLY_SAME)) || (Math.min(btl, text) >= SIMILAR && sum >= 1.4 && (this.keepsSources(b, n) || this.shareCitation(b, n)));
    if (namesSource && isSameBtl && text >= NEARLY_SAME) return true;
    return text === 1 && ((btl >= 0.5 && this.shareCitation(b, n, true)) || (wordCount(fullSentence) >= LONG_SENTENCE && this.isOnlyOneThere(b, n)));
  }

  /**
   * Whether two footnotes have a whole citation in common that no other footnote has. How alike two citations are shows nothing:
   * "United States v. Doe" and "United States v. Roe" differ only in the word that counts.
   */
  private shareCitation(b: number, n: number, moved = false): boolean {
    const isOnlyOne = (round: Footnote[], citation: string) => round.filter(({ btl }) => btl.includes(citation)).length === 1;
    const others = citationsIn(this.now[n]!.btl);
    // A bare section number such as 42 U.S.C. § 1983 can accompany many different cases.
    return citationsIn(this.before[b]!.btl).some((one) =>
      (!moved || !one.includes("§")) && others.includes(one) && isOnlyOne(this.before, one) && isOnlyOne(this.now, one));
  }

  /** Whether the new BTL still cites everything that the old one did, maybe on other pages, whatever was added. */
  private keepsSources(b: number, n: number): boolean {
    const [before, now] = [this.before[b]!, this.now[n]!];
    // Words that name no source, such as "Id. at 5", are still the same ones only on the same sentence.
    if (!citesItself(before.btl) && before.fullSentence !== now.fullSentence) return false;
    return stillCites(withoutPages(before.btl), withoutPages(now.btl)) && this.pointsToSame(b, n);
  }

  /**
   * Whether everything that the old BTL refers to is still behind the new one: the notes it numbers, the ones beside it and the
   * source before an "Id.". One without a match yet can still get one, and then this is asked again.
   */
  private pointsToSame(b: number, n: number): boolean {
    const [before, now] = [this.before[b]!, this.now[n]!];
    const notesNow = mentionedFootnotes(now.btl);
    const isSameNote = (number: number) => {
      const place = this.before.findIndex((one) => one.number === number);
      if (place < 0) return notesNow.includes(number);
      const placeNow = this.found.get(place);
      return placeNow !== undefined && notesNow.includes(this.now[placeNow]!.number) && this.stillNames(place, placeNow);
    };
    const isSameNeighbor = (steps: number) => (this.before[b + steps] ? this.stillNames(b + steps, n + steps) : !this.now[n + steps]);
    return mentionedFootnotes(before.btl).every(isSameNote) && mentionedNeighbors(before.btl, Math.max(this.before.length, this.now.length)).every(isSameNeighbor) && (!refersToEarlier(before.sources) || this.followsSame(b, n));
  }

  /** Whether two footnotes match, and the new one still has every source of the old one. */
  private stillNames = (b: number, n: number) => this.found.get(b) === n && stillCites(withoutPages(this.before[b]!.btl), withoutPages(this.now[n]!.btl));

  /** Whether an "Id." in two footnotes can only refer to the same source, in the nearest footnote before them that names one. */
  private followsSame(b: number, n: number): boolean {
    for (let steps = 1; steps <= b && steps <= n; steps++) {
      if (!this.stillNames(b - steps, n - steps)) return false;
      if (citesItself(this.before[b - steps]!.btl)) return true;
    }
    return b === n;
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
  private findPossible(): Pick<Matches, "possible" | "candidates"> {
    const candidates = new Set<number>();
    const now = this.freeNow();
    const pairs = this.freeBefore().flatMap((b) => now.map((n) => ({ b, n, ...this.likeness(b, n), telling: tellingLikeness(wordsIn(this.before[b]!), wordsIn(this.now[n]!)) })));
    const possible = new Map<number, number>();
    const used = new Set<number>();
    // Two sentences can have only their form in common, so the telling words count most. A citation can move on its own, so it
    // only decides between sentences that are about as good.
    const score = ({ btl, text, telling }: Likeness & { telling: number }) => (text >= RELATED ? 1 + (text + 2 * telling) / 3 + btl / 10 : btl / 2);
    for (const { b, n, btl, text } of pairs.sort((one, other) => score(other) - score(one))) {
      if (text < RELATED && !(btl >= 0.6 && (citesItself(this.before[b]!.btl) || this.isInSamePlace(b, n)))) continue;
      candidates.add(n);
      if (possible.has(b) || used.has(n)) continue;
      // Position alone can't make an "Id." on unrelated words a candidate for carrying proof.
      if (text < RELATED && !(btl >= 0.6 && standsAlone(this.before[b]!.btl) && citesItself(this.before[b]!.btl))) continue;
      possible.set(b, n);
      used.add(n);
    }
    return { possible, candidates };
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
