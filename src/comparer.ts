import { crossReferenceRanges, findCrossReferences, mentionedFootnotes, mentionedNeighbors, unlinkedMentionedFootnotes } from "./cross-references";
import { linkChanges, linkEdits, linksBySource } from "./draft-links";
import type { Footnote } from "./draft-reader";
import { sameFormat, sameFormats, slice, withoutColors, type FormattedText, type FormatSpan } from "./formatted-text";
import { DELETED_TITLE, type Change } from "./labels";
import { numberless, stillCites } from "./likeness";
import { citeParts, matchFootnotes, returningFootnotes, type Split } from "./matcher";
import { fullCitation, meanSame, Meanings } from "./meaning";
import { hasPlaceholder } from "./placeholders";
import { matchSources, needsFullCitation, type SourceMatches } from "./source-matcher";
import { citesItself, PREVIOUS_SOURCE, refersToEarlier, splitAtSemicolons } from "./sources";

/** The lead's choices for this comparison only, by position in the new draft. */
export type UnsureChoices = ReadonlyMap<number, "same" | "new">;

export interface Comparison {
  /** One for each footnote of the new draft, in order. */
  footnotes: {
    change: Change;
    /** Its place in the previous round, if it was there. For combined footnotes, the first one. */
    previous?: number;
    /** All places in the previous round, in order, when two or more footnotes were combined into this one. */
    combinedFrom?: number[];
    /** Its place among earlier deletions, if it returned. */
    returned?: number;
    /** Whether its BTL has the same words as before but may mean another source now, so that its sourcing may be for the old one. */
    citesAnother?: boolean;
    /** Which of its sources are the ones that its footnote in the previous round had. */
    sources?: SourceMatches;
    /** For each source of the new draft, in order: whether it needs new CC and QC sign-offs. */
    needsNewSignOffs: boolean[];
  }[];
  /** The footnotes of the previous round that the new draft doesn't have, in order. */
  deleted: { change: Change; previous: number }[];
}

/**
 * Only certain matches can establish that a cross-reference still points to the same footnote.
 * A possible match carries work too, but asks for new checks on every source.
 */
export function compare(before: Footnote[], now: Footnote[], previousRound: number, hasColorHistory = true, deleted: Footnote[] = [], choices?: UnsureChoices): Comparison {
  const returns = returningFootnotes(before, now, deleted);
  for (const n of returns.keys()) if (needsFullCitation(now[n]!)) returns.delete(n);
  // An edit can reproduce a deletion exactly. Leave the archived work separate and
  // offer the active candidate only as a guess.
  const { matches, possible, candidates, citesAnother, splits, combinations } = matchFootnotes(before, now);
  const splitOffOf = new Map<number, Split>();
  for (const split of splits.values()) {
    for (const n of split.now) if (n !== split.kept) splitOffOf.set(n, split);
  }
  const combinedBefore = new Set([...combinations.values()].flatMap((combo) => combo.before));
  const disputed = new Set<number>();
  for (const n of candidates) if (returns.delete(n)) disputed.add(n);
  for (const [b, n] of matches) {
    if (!returns.delete(n)) continue;
    matches.delete(b);
    possible.set(b, n);
    disputed.add(n);
  }
  // Resolve only the pairs shown to the lead. Don't let one answer change the next question.
  for (const [b, n] of possible) {
    const choice = choices?.get(n);
    if (choice === "same") matches.set(b, n);
    if (choice === "same" || choice === "new") possible.delete(b);
  }
  const swap = (pairs: Map<number, number>) => new Map([...pairs].map(([b, n]) => [n, b]));
  const [previousOf, possiblePreviousOf] = [swap(matches), swap(possible)];
  const [meant, means] = [new Meanings(before), new Meanings(now)];
  const changes = new Differences(before, now, matches, previousOf, citesAnother, meant, means);
  const clearSplitRemoved = (split: Split, oldSources: FormattedText[], matched: SourceMatches): SourceMatches => {
    if (matched.removed.size === 0) return matched;
    const moved = new Set(split.now.filter((i) => i !== split.kept).flatMap((i) => citeParts(now[i]!.btl)));
    const removed = new Set([...matched.removed].filter((i) => !splitAtSemicolons(oldSources[i]!.text).some((part) => citeParts(part).some((p) => moved.has(p)))));
    return removed.size === matched.removed.size ? matched : { ...matched, removed };
  };
  const sourcesOf = (b: number, n: number): SourceMatches => {
    const [old, footnote] = [before[b]!, now[n]!];
    if (old.btl === footnote.btl && !citesAnother.has(n)) return sameSources(old, footnote);
    if (changes.isOnlyRenumberedRefs(b, n)) {
      const renumbered = divideLikeNumberless(old.sources, old.btl, footnote);
      if (renumbered) return { sources: renumbered.map((source, previous) => ({ ...source, previous, isEdited: false })), removed: new Set(), meant: new Map() };
    }
    const sources = old.btl === footnote.btl ? divideLike(old.sources, footnote) : footnote.sources;
    const matched = matchSources({ footnotes: before, meanings: meant, place: b, sources: old.sources }, { footnotes: now, meanings: means, place: n, sources });
    const split = splits.get(b);
    return split && split.kept === n ? clearSplitRemoved(split, old.sources, matched) : matched;
  };
  const [then, current] = [`round ${previousRound}`, `round ${previousRound + 1}`];

  /** Tells whether other footnotes have this text, and whether one of them has no match. */
  const sameText = (btl: string, others: Footnote[], isMatched: (i: number) => boolean) => {
    const same = others.flatMap((other, i) => (other.btl === btl ? [i] : []));
    return same.length === 0 ? "none" : same.every(isMatched) ? "matched" : "unclear";
  };
  return {
    footnotes: now.map(({ btl, sources: ownSources }, n) => {
      const returned = returns.get(n);
      if (returned !== undefined) {
        const old = deleted[returned]!;
        const reason = `Returned from “${DELETED_TITLE}” (old footnote ${old.number}). Check the earlier sourcing and get new CC and QC sign-offs`;
        const sources = sameSources(old, now[n]!);
        const links = compareSourceLinks([old], now[n]!, sources);
        if (old.links) links.push(...linkChanges("ATL", old.links.atl, now[n]!.links?.atl ?? [], [old.atl, now[n]!.atl]));
        return { returned, ...(links.length && { sources }), change: { label: "New", reason: [reason, ...links].join(". ") }, needsNewSignOffs: old.sources.map(() => true) };
      }
      const combo = combinations.get(n);
      if (combo) {
        const oldNumbers = combo.before.map((b) => before[b]!.number);
        const olds = combo.before.map((b) => ({ footnotes: before, meanings: meant, place: b, sources: before[b]!.sources }));
        const sources = matchSources(olds, { footnotes: now, meanings: means, place: n, sources: ownSources });
        const oldNotes = combo.before.map((b) => before[b]!);
        const linkReasons = compareSourceLinks(oldNotes, now[n]!, sources);
        for (const old of oldNotes) {
          if (old.links) linkReasons.push(...linkChanges(`Old FN ${old.number} ATL`, old.links.atl, now[n]!.links?.atl ?? [], [old.atl, now[n]!.atl]));
        }
        const ownerOf = combo.before.flatMap((b) => before[b]!.sources.map(() => b));
        const localSources = combo.before.flatMap((b) => before[b]!.sources);
        if (disputed.has(n)) {
          const reason = `May be combined from ${listFns(oldNumbers, "old FN ")} or a returning footnote. Check ${listFns(oldNumbers, "old FN ")} here and earlier work under “${DELETED_TITLE}”. Keep any old sourcing that still applies and delete the rest. Round ${previousRound} still has it.`;
          const change: Change = { label: "Unsure", previousNumber: oldNumbers[0], previousNumbers: oldNumbers, reason };
          return { previous: combo.before[0], combinedFrom: combo.before, change, sources, needsNewSignOffs: sources.sources.map(() => true) };
        }
        const needsNewSignOffs = sources.sources.map((source) =>
          source.previous === undefined ? true : changes.needsNewSignOffsForCombined(ownerOf[source.previous]!, n, source, localSources[source.previous]!, hasColorHistory),
        );
        const extraReasons = changes.combinedReasons(combo.before, n, sources, ownerOf, localSources, hasColorHistory);
        const reason = [`Combined from ${listFns(oldNumbers, "old FN ")}`, ...extraReasons, ...linkReasons].join(". ");
        const change: Change = { label: "Changed", previousNumber: oldNumbers[0], previousNumbers: oldNumbers, reason };
        return { previous: combo.before[0], combinedFrom: combo.before, change, sources, needsNewSignOffs };
      }
      const previous = previousOf.get(n) ?? possiblePreviousOf.get(n);
      if (previous !== undefined) {
        const sources = sourcesOf(previous, n);
        const old = before[previous]!;
        const linkReasons = compareSourceLinks([old], now[n]!, sources);
        const split = splits.get(previous);
        const splitNumbers = split ? split.now.map((i) => now[i]!.number) : undefined;
        const change: Change = possiblePreviousOf.has(n) ? {
          label: "Unsure",
          previousNumber: old.number,
          reason: (disputed.has(n)
            ? `May be an edit or a returning footnote. Check old FN ${old.number} here and earlier work under “${DELETED_TITLE}”.`
            : splitNumbers
              ? `This may be old FN ${old.number} split into ${listFns(splitNumbers)}, or a new footnote.`
              : `This may be old FN ${old.number} rewritten or a new footnote.`) +
            ` Keep any old sourcing that still applies and delete the rest. Round ${previousRound} still has it.`,
          previousAtl: { text: old.atl, formats: old.formats.atl },
          previousBtl: { text: old.btl, formats: old.formats.btl },
        } : changes.describe(previous, n, hasColorHistory, sources, splitNumbers, linkReasons);
        const needsNewSignOffs = changes.needsNewSignOffs(previous, n, change, sources, hasColorHistory);
        return { previous, change, sources, needsNewSignOffs, ...(citesAnother.has(n) && { citesAnother: true }) };
      }
      const needsNewSignOffs = ownSources.map(() => true);
      const splitOff = splitOffOf.get(n);
      if (splitOff && disputed.has(n)) {
        const oldNumber = before[splitOff.before]!.number;
        const keptNumber = now[splitOff.kept]!.number;
        const reason = `May have been split off old FN ${oldNumber} (see FN ${keptNumber}) or a returning footnote. Check FN ${keptNumber} and “${DELETED_TITLE}”, and copy only the sourcing that applies.`;
        return { change: { label: "Unsure", reason }, needsNewSignOffs };
      }
      if (splitOff) {
        const oldNumber = before[splitOff.before]!.number;
        const keptNumber = now[splitOff.kept]!.number;
        const reason = choices?.get(splitOff.kept) === "new"
          ? `May have been split off old FN ${oldNumber} (now under “${DELETED_TITLE}”). Check there for earlier sourcing`
          : matches.has(splitOff.before)
            ? `Split off old FN ${oldNumber} (now FN ${keptNumber}). Check FN ${keptNumber} for earlier sourcing`
            : `May have been split off old FN ${oldNumber} (see FN ${keptNumber}). Check FN ${keptNumber} for earlier sourcing`;
        return { change: { label: "New", reason }, needsNewSignOffs };
      }
      const keptSplit = [...splits.values()].find((split) => split.kept === n && choices?.get(n) === "new");
      if (keptSplit) {
        const oldNumber = before[keptSplit.before]!.number;
        const reason = `Starting fresh. May have been split off old FN ${oldNumber} (now under “${DELETED_TITLE}”). Check there for earlier sourcing`;
        return { change: { label: "New", reason }, needsNewSignOffs };
      }
      if (disputed.has(n)) {
        const isNew = choices?.get(n) === "new";
        const reason = (isNew ? "Starting fresh." : "May be an edit or a returning footnote.") +
          ` Check “${DELETED_TITLE}” and copy only the sourcing that applies.`;
        return { change: { label: isNew ? "New" : "Unsure", reason }, needsNewSignOffs };
      }
      const reason = {
        none: `Added or edited in ${current}. No footnote in ${then} has the same text`,
        matched: `Added in ${current}. Each footnote in ${then} with the same text matches another one`,
        unclear: `Added or moved in ${current}. A footnote in ${then} has the same text, but it isn't clear that it's this one`,
      }[sameText(btl, before, (b) => matches.has(b))];
      return { change: { label: "New", reason }, needsNewSignOffs };
    }),
    deleted: before.flatMap(({ number, btl }, previous) => {
      if (matches.has(previous) || possible.has(previous) || combinedBefore.has(previous)) return [];
      const reason = {
        none: `Deleted or edited in ${current}, where no footnote has the same text`,
        matched: `Deleted in ${current}. Each footnote there with the same text matches another one`,
        unclear: `Deleted or moved in ${current}. A footnote there has the same text, but it isn't clear that it's this one`,
      }[sameText(btl, now, (n) => previousOf.has(n))];
      return [{ previous, change: { label: "Deleted", previousNumber: number, reason } }];
    }),
  };
}

/** Cuts a BTL where the previous round did, so that every row keeps its source. The words are the same in both. */
export function divideLike(sources: FormattedText[], { btl, formats }: Pick<Footnote, "btl" | "formats">): FormattedText[] {
  let at = 0;
  return sources.map(({ text }) => slice({ text: btl, formats: formats.btl }, at, (at += text.length)));
}

/** Cuts a BTL whose only changes are cross-reference numbers along the previous round's source boundaries. */
function divideLikeNumberless(sources: FormattedText[], oldBtl: string, { btl, formats }: Pick<Footnote, "btl" | "formats">): FormattedText[] | undefined {
  const [oldRefs, newRefs] = [findCrossReferences(oldBtl), findCrossReferences(btl)];
  if (oldRefs.length !== newRefs.length) return undefined;
  const mapOffset = (offset: number): number | undefined => {
    let delta = 0;
    for (let i = 0; i < oldRefs.length; i++) {
      const [before, now] = [oldRefs[i]!, newRefs[i]!];
      if (before.start < offset && offset < before.end) return undefined;
      if (before.end <= offset) delta += (now.end - now.start) - (before.end - before.start);
    }
    return offset + delta;
  };
  let at = 0;
  const result: FormattedText[] = [];
  for (const { text } of sources) {
    const start = mapOffset(at);
    const end = mapOffset((at += text.length));
    if (start === undefined || end === undefined) return undefined;
    result.push(slice({ text: btl, formats: formats.btl }, start, end));
  }
  return result;
}

/** Replaces each cross-reference number's characters with a single "#" for comparing formatting across digit-length changes. */
function normalizeRefFormats(text: string, spans: FormatSpan[]): FormatSpan[] | undefined {
  const refs = findCrossReferences(text);
  const at = new Array(text.length).fill({});
  for (const { start, end, format } of spans) at.fill(format, start, end);
  const normalized: FormatSpan[] = [];
  let cursor = 0;
  let outLength = 0;
  const pushChar = (format: FormatSpan["format"]) => {
    if (Object.keys(format).length > 0) {
      const last = normalized.at(-1);
      if (last?.end === outLength && sameFormat(last.format, format)) last.end++;
      else normalized.push({ start: outLength, end: outLength + 1, format });
    }
    outLength++;
  };
  for (const { start, end } of refs) {
    for (let i = cursor; i < start; i++) pushChar(at[i]!);
    const span = text.slice(start, end);
    const firstDigit = span.search(/\d/);
    let i = start;
    while (i < end) {
      if (i >= start + firstDigit && /\d/.test(text[i]!)) {
        const format = at[i]!;
        while (i < end && /\d/.test(text[i]!)) {
          if (!sameFormat(at[i]!, format)) return undefined;
          i++;
        }
        pushChar(format);
      } else {
        pushChar(at[i++]!);
      }
    }
    cursor = end;
  }
  for (let i = cursor; i < text.length; i++) pushChar(at[i]!);
  return normalized;
}

function sameSources(old: Footnote, now: Footnote): SourceMatches {
  const sources = divideLike(old.sources, now).map((source, previous) => ({ ...source, previous, isEdited: false }));
  return { sources, removed: new Set(), meant: new Map() };
}

/** Match proof only where the words and destinations agree, even after combining footnotes. */
function compareSourceLinks(before: Footnote[], now: Footnote, { sources }: SourceMatches): string[] {
  if (!before.some((one) => one.links?.btl.length) && !now.links?.btl.length) return [];
  const old = before.flatMap((one) => one.sources);
  const was = before.flatMap((one) => one.links ? linksBySource(one.links.btl, one.sources) : one.sources.map(() => undefined));
  const current = linksBySource(now.links?.btl ?? [], sources);
  const taken = new Set(sources.map((source) => source.previous));
  const unmatched = old.flatMap((_, i) => !taken.has(i) && was[i]?.length ? [i] : []);
  const reasons = before.every((one) => one.links) ? linkChanges("BTL",
    was.flatMap((links, i) => !taken.has(i) && links ? links : []),
    current.flatMap((links, i) => sources[i]!.previous === undefined ? links : []),
  ) : [];
  sources.forEach((source, i) => {
    if (source.previous === undefined || !was[source.previous]) return;
    const changes = linkChanges(`BTL part ${i + 1}`, was[source.previous]!, current[i]!, [old[source.previous]!.text, source.text]);
    if (changes.length) {
      reasons.push(...changes);
      unmatched.push(source.previous);
      delete source.previous;
    }
  });
  // Identically worded citations can exchange places. Reuse only an unclaimed row.
  sources.forEach((source, i) => {
    if (source.previous !== undefined || !current[i]!.length) return;
    const matches = unmatched.filter((j) => cleanSource(source.text) === cleanSource(old[j]!.text) && !linkChanges("", was[j]!, current[i]!, [old[j]!.text, source.text]).length);
    if (matches.length !== 1) return;
    const same = sources.filter((other, k) => other.previous === undefined && cleanSource(other.text) === cleanSource(source.text) && !linkChanges("", current[k]!, current[i]!).length);
    if (same.length !== 1) return;
    source.previous = matches[0]!;
    source.isEdited = false;
    unmatched.splice(unmatched.indexOf(source.previous), 1);
  });
  // “Id.” depends on the last named source, including through another “Id.”.
  const previousLinks = (parts: FormattedText[], links: typeof was) => {
    let last: (typeof was)[number];
    return parts.map(({ text }, i) => {
      const earlier = last;
      if (citesItself(text) || links[i]?.length) last = links[i];
      return earlier;
    });
  };
  const earlier = previousLinks(old, was);
  const preceding = previousLinks(sources, current);
  sources.forEach((source, i) => {
    if (source.previous === undefined || !PREVIOUS_SOURCE.test(source.text)) return;
    const then = earlier[source.previous];
    const here = preceding[i];
    if (then && here && linkChanges("BTL", then, here).length) delete source.previous;
  });
  return reasons;
}

const cleanSource = (text: string) => text.trim().replace(/[.;\s]+$/, "");
const listFns = (numbers: number[], prefix = "FN ") =>
  numbers.length === 2
    ? `${prefix}${numbers[0]} and ${prefix}${numbers[1]}`
    : `${numbers.slice(0, -1).map((num) => `${prefix}${num}`).join(", ")}, and ${prefix}${numbers.at(-1)}`;

interface ChangedRef {
  number: number;
  start: number;
  end: number;
  unlinked?: true;
  old?: { number: number; start: number };
}

/** Works out what changed about footnotes that are in both rounds. */
class Differences {
  /** For each footnote, what may be a different source now, although the words for it are the same. */
  private readonly mayCiteAnother: {
    notes: number[];
    neighbor: boolean;
    previousSource: boolean;
    sentenceNotes: number[];
    sentenceNeighbor: boolean;
    btlNotes: number[];
    btlRefs: ChangedRef[];
    btlNeighbor: boolean;
    meansDiffer: boolean;
  }[] = [];

  private get neighborLimit(): number {
    return Math.max(this.before.length, this.now.length);
  }

  constructor(
    private readonly before: Footnote[],
    private readonly now: Footnote[],
    private readonly matches: Map<number, number>,
    previousOf: Map<number, number>,
    citesAnother: Set<number>,
    meant: Meanings,
    means: Meanings,
  ) {
    /** Whether an "Id." right after the footnote before this one may refer to a different source now. */
    let mayDiffer = false;
    now.forEach((footnote, n) => {
      const b = previousOf.get(n);
      const isSameWording = b !== undefined && numberless(before[b]!.btl) === numberless(footnote.btl);
      const isEdited = b !== undefined && !isSameWording;
      const btlRefs = b === undefined ? this.changedRefSpans(undefined, footnote.btl) : this.changedRefSpans(before[b]!.btl, footnote.btl)
        .filter((ref) => !this.stillNamesSameSource(ref, b, n, meant, means));
      const btlNotes = [...new Set(btlRefs.map(({ number }) => number))];
      const sentenceBefore = b === undefined ? undefined : new Set(mentionedFootnotes(before[b]!.fullSentence));
      const sentenceNotes = mentionedFootnotes(footnote.fullSentence).filter((number) => (sentenceBefore?.has(number) ?? true) && !this.isSameNote(number));
      const notes = [...new Set([...btlNotes, ...sentenceNotes])];
      const btlNeighbor = mentionedNeighbors(footnote.btl, this.neighborLimit).some((steps) => b === undefined || !this.isSameNeighbor(b, n, steps));
      const sentenceNeighbor = mentionedNeighbors(footnote.fullSentence, this.neighborLimit).some((steps) => b === undefined || !this.isSameNeighbor(b, n, steps));
      const neighbor = btlNeighbor || sentenceNeighbor;
      const followsAnother = mayDiffer || b === undefined || !this.isSameNeighbor(b, n, -1);
      const namesNone = !footnote.sources.some(({ text }) => citesItself(text));
      const refersBack = refersToEarlier(footnote.sources);
      const meansDiffer = citesAnother.has(n) || (isSameWording && before[b]!.btl !== footnote.btl && !meanSame(meant.of(b), means.of(n)));
      this.mayCiteAnother.push({ notes, neighbor, previousSource: refersBack && followsAnother, sentenceNotes, sentenceNeighbor, btlNotes, btlRefs, btlNeighbor, meansDiffer });
      // An "Id." after a footnote that names no source refers to one before that footnote.
      mayDiffer = b === undefined || isEdited || notes.length > 0 || neighbor || meansDiffer || (followsAnother && (refersBack || namesNone)) || (namesNone && hasPlaceholder(footnote.btl));
    });
  }

  /** Whether the only BTL difference is cross-reference numbers that still point to the same footnotes. */
  isOnlyRenumberedRefs(b: number, n: number): boolean {
    // The reference checks compare both texts only for a confirmed pair.
    if (this.matches.get(b) !== n) return false;
    const [before, now] = [this.before[b]!, this.now[n]!];
    const info = this.mayCiteAnother[n]!;
    return (
      before.btl !== now.btl &&
      numberless(before.btl) === numberless(now.btl) &&
      !hasPlaceholder(now.btl) &&
      info.btlRefs.length === 0 &&
      !info.btlNeighbor &&
      !info.previousSource &&
      !info.meansDiffer
    );
  }

  /** The single place of a footnote number in a round, or `undefined` if missing or duplicated. */
  private findUnique(round: Footnote[], number: number): number | undefined {
    const [first, duplicate] = round.flatMap((one, i) => (one.number === number ? [i] : []));
    return duplicate === undefined ? first : undefined;
  }

  /** Whether an old footnote number and a new footnote number point to the same footnote, still citing its sources. */
  private isSameRefPair(oldNumber: number, newNumber: number): boolean {
    if (oldNumber === newNumber) return this.isSameNote(oldNumber);
    const [b, n] = [this.findUnique(this.before, oldNumber), this.findUnique(this.now, newNumber)];
    return b !== undefined && n !== undefined && this.isSameTarget(b, n);
  }

  /** Cross-reference numbers in `nowText` that may point to a different footnote than in `beforeText`, with their spans when aligned. */
  private changedRefSpans(beforeText: string | undefined, nowText: string): ChangedRef[] {
    if (beforeText !== undefined && numberless(beforeText) === numberless(nowText)) {
      const [oldRanges, newRanges] = [crossReferenceRanges(beforeText), crossReferenceRanges(nowText)];
      if (oldRanges.length === newRanges.length) {
        const changed: ChangedRef[] = [];
        for (let i = 0; i < newRanges.length; i++) {
          const [oldRange, newRange] = [oldRanges[i]!, newRanges[i]!];
          if (oldRange.isTooLarge || newRange.isTooLarge || oldRange.numbers.length !== newRange.numbers.length) {
            for (const number of newRange.numbers) changed.push({ number, start: newRange.start, end: newRange.end });
            continue;
          }
          for (let k = 0; k < newRange.numbers.length; k++) {
            if (!this.isSameRefPair(oldRange.numbers[k]!, newRange.numbers[k]!)) {
              changed.push({ number: newRange.numbers[k]!, start: newRange.start, end: newRange.end, old: { number: oldRange.numbers[k]!, start: oldRange.start } });
            }
          }
        }
        // Any reference outside crossReferenceRanges (such as "fn. 1", "supra, note 1", or a trailing list item) kept the same wording and number.
        for (const number of unlinkedMentionedFootnotes(nowText)) {
          if (!this.isSameNote(number)) changed.push({ number, start: 0, end: 0, unlinked: true });
        }
        return changed;
      }
    }
    const notesBefore = beforeText === undefined ? undefined : new Set(mentionedFootnotes(beforeText));
    return mentionedFootnotes(nowText)
      .filter((number) => (notesBefore?.has(number) ?? true) && !this.isSameNote(number))
      .map((number) => ({ number, start: 0, end: 0, unlinked: true }));
  }

  /** A named supra can identify just one of several sources in a note with an edited link. */
  private stillNamesSameSource(ref: ChangedRef, b: number, n: number, meant: Meanings, means: Meanings): boolean {
    if (!ref.old) return false;
    const previous = this.findUnique(this.before, ref.old.number);
    const target = this.findUnique(this.now, ref.number);
    if (previous === undefined || target === undefined || this.matches.get(previous) !== target) return false;
    const [old, now] = [this.before[previous]!, this.now[target]!];
    if (!old.links || !linkEdits(old.links.btl, now.links?.btl ?? [], [old.btl, now.btl]).length) return false;

    // Resolve each reference in its own round. A single row can hold several
    // citations, so compare only the links on the named citation, relative to it.
    const cited = (round: Footnote[], meanings: Meanings, place: number, start: number, note: Footnote) => {
      let end = 0;
      const part = round[place]!.sources.find(({ text }) => (end += text.length) > start);
      if (!part) return;
      const name = fullCitation(meanings.ofParts(place, [part.text])[0]!)?.written;
      if (!name) return;
      const at = note.btl.indexOf(name);
      if (at < 0 || at !== note.btl.lastIndexOf(name)) return;
      const links = linksBySource(note.links?.btl ?? [], [{ text: note.btl.slice(0, at) }, { text: name }])[1]!;
      return { name, links };
    };
    const then = cited(this.before, meant, b, ref.old.start, old);
    const here = cited(this.now, means, n, ref.start, now);
    return !!then && !!here && then.name === here.name && !linkEdits(then.links, here.links, [then.name, here.name]).length;
  }

  /** Whether two footnotes are the same one, and it still has the source that a reference to it can mean. */
  private isSameTarget(b: number, n: number): boolean {
    const [before, now] = [this.before[b]!.btl, this.now[n]!.btl];
    const oldLinks = this.before[b]!.links;
    if (oldLinks && linkEdits(oldLinks.btl, this.now[n]!.links?.btl ?? [], [before, now]).length) return false;
    return this.matches.get(b) === n && (before === now || (stillCites(before, now) && this.keepsNotes(before, now)));
  }

  /** Whether the footnotes that an old BTL refers to are still in the new one, by the numbers they have now. */
  private keepsNotes(before: string, now: string): boolean {
    const notesNow = mentionedFootnotes(now);
    return mentionedFootnotes(before).every((number) => {
      const n = this.matches.get(this.before.findIndex((one) => one.number === number));
      return n !== undefined && notesNow.includes(this.now[n]!.number);
    });
  }

  /** Whether a number belongs to the same footnote in both rounds, or to none. */
  private isSameNote(number: number): boolean {
    const [hasBefore, hasNow] = [this.before.some((one) => one.number === number), this.now.some((one) => one.number === number)];
    if (!hasBefore && !hasNow) return true;
    const [b, n] = [this.findUnique(this.before, number), this.findUnique(this.now, number)];
    return b !== undefined && n !== undefined && this.isSameTarget(b, n);
  }

  /** Whether the footnote so many steps from a matched one is the same in both rounds, or there is none in either. */
  private isSameNeighbor(b: number, n: number, steps: number): boolean {
    const isInBoth = this.before[b + steps] !== undefined && this.now[n + steps] !== undefined;
    return isInBoth ? this.isSameTarget(b + steps, n + steps) : this.before[b + steps] === this.now[n + steps];
  }

  private unknownColor(now: Footnote, hasColorHistory: boolean): boolean {
    return !hasColorHistory && Object.values(now.formats).some((spans) => spans.some(({ format }) => format.color));
  }

  /** Whether a matched, unedited source only changed cross-reference numbers pointing to the same footnotes. */
  private isValidRenumberedSource(b: number, source: SourceMatches["sources"][number]): boolean {
    if (source.previous === undefined || source.isEdited) return false;
    const oldSource = this.before[b]!.sources[source.previous];
    if (!oldSource) return false;
    const [oldText, newText] = [cleanSource(oldSource.text), cleanSource(source.text)];
    return numberless(oldText) === numberless(newText) && this.changedRefSpans(oldText, newText).length === 0;
  }

  needsNewSignOffs(b: number, n: number, change: Change, { sources }: SourceMatches, hasColorHistory: boolean): boolean[] {
    if (change.label === "Unsure") return sources.map(() => true);
    if (change.label !== "Changed") return sources.map(() => false);
    const [before, now] = [this.before[b]!, this.now[n]!];
    const { sentenceNotes, sentenceNeighbor, btlRefs, btlNeighbor, previousSource } = this.mayCiteAnother[n]!;
    const wholeChanged =
      (before.links && linkChanges("ATL", before.links.atl, now.links?.atl ?? [], [before.atl, now.atl]).length > 0) ||
      now.fullSentence !== before.fullSentence ||
      now.atl !== before.atl ||
      this.unknownColor(now, hasColorHistory) ||
      sentenceNotes.length > 0 ||
      sentenceNeighbor ||
      hasPlaceholder(now.fullSentence);
    if (wholeChanged) return sources.map(() => true);
    const sameWording = numberless(before.btl) === numberless(now.btl);
    let seenSource = false;
    let seenPlaceholder = false;
    let at = 0;
    return sources.map((source) => {
      const start = at;
      const end = (at += source.text.length);
      const hasUnknown = hasPlaceholder(source.text);
      const refersBefore = PREVIOUS_SOURCE.test(source.text) && ((previousSource && !seenSource) || seenPlaceholder);
      if (citesItself(source.text)) {
        seenSource = true;
        seenPlaceholder = hasUnknown;
      } else if (hasUnknown) {
        seenPlaceholder = true;
      }
      const hasBadRef = !sameWording && this.isValidRenumberedSource(b, source)
        ? false
        : btlRefs.some((ref) =>
            ref.unlinked
              ? (sameWording ? unlinkedMentionedFootnotes(source.text) : mentionedFootnotes(source.text)).includes(ref.number)
              : ref.start < end && ref.end > start,
          );
      return (
        source.previous === undefined ||
        source.isEdited === true ||
        hasUnknown ||
        hasBadRef ||
        (btlNeighbor && mentionedNeighbors(source.text, this.neighborLimit).some((steps) => !this.isSameNeighbor(b, n, steps))) ||
        refersBefore
      );
    });
  }

  needsNewSignOffsForCombined(oldB: number, n: number, source: SourceMatches["sources"][number], oldSource: FormattedText, hasColorHistory: boolean): boolean {
    if (source.previous === undefined || source.isEdited) return true;
    const [before, now] = [this.before[oldB]!, this.now[n]!];
    if (before.links && linkChanges("ATL", before.links.atl, now.links?.atl ?? [], [before.atl, now.atl]).length) return true;
    const sentenceBefore = new Set(mentionedFootnotes(before.fullSentence));
    const sentenceNotes = mentionedFootnotes(now.fullSentence).filter((number) => sentenceBefore.has(number) && !this.isSameNote(number));
    const sentenceNeighbor = mentionedNeighbors(now.fullSentence, this.neighborLimit).some((steps) => !this.isSameNeighbor(oldB, n, steps));
    if (
      now.fullSentence !== before.fullSentence ||
      now.atl !== before.atl ||
      this.unknownColor(now, hasColorHistory) ||
      sentenceNotes.length > 0 ||
      sentenceNeighbor ||
      hasPlaceholder(now.fullSentence) ||
      hasPlaceholder(source.text)
    ) return true;
    const [oldText, newText] = [cleanSource(oldSource.text), cleanSource(source.text)];
    const btlRefs = this.changedRefSpans(oldText, newText);
    const btlNeighbor = mentionedNeighbors(source.text, this.neighborLimit).some((steps) => !this.isSameNeighbor(oldB, n, steps));
    return btlRefs.length > 0 || btlNeighbor || (PREVIOUS_SOURCE.test(source.text) && !this.isSameNeighbor(oldB, n, -1));
  }

  combinedReasons(
    oldBs: number[],
    n: number,
    matched: SourceMatches,
    ownerOf: number[],
    localSources: FormattedText[],
    hasColorHistory: boolean,
  ): string[] {
    const now = this.now[n]!;
    const sentenceChanged = oldBs.some((b) => now.fullSentence !== this.before[b]!.fullSentence);
    const atlChanged = !sentenceChanged && oldBs.some((b) => now.atl !== this.before[b]!.atl);
    const btlNotes = new Set<number>();
    const sentenceNotes = new Set<number>();
    let neighbor = false;
    let previousSource = false;
    for (const source of matched.sources) {
      if (source.previous === undefined) {
        for (const { number } of this.changedRefSpans(undefined, source.text)) btlNotes.add(number);
        if (oldBs.some((oldB) => mentionedNeighbors(source.text, this.neighborLimit).some((steps) => !this.isSameNeighbor(oldB, n, steps)))) neighbor = true;
        if (oldBs.some((oldB) => PREVIOUS_SOURCE.test(source.text) && !this.isSameNeighbor(oldB, n, -1))) previousSource = true;
        continue;
      }
      const oldB = ownerOf[source.previous]!;
      const before = this.before[oldB]!;
      const oldText = cleanSource(localSources[source.previous]!.text);
      const newText = cleanSource(source.text);
      for (const { number } of this.changedRefSpans(oldText, newText)) btlNotes.add(number);
      const sentenceBefore = new Set(mentionedFootnotes(before.fullSentence));
      for (const number of mentionedFootnotes(now.fullSentence)) {
        if (sentenceBefore.has(number) && !this.isSameNote(number)) sentenceNotes.add(number);
      }
      if (mentionedNeighbors(source.text, this.neighborLimit).some((steps) => !this.isSameNeighbor(oldB, n, steps))) neighbor = true;
      if (mentionedNeighbors(now.fullSentence, this.neighborLimit).some((steps) => !this.isSameNeighbor(oldB, n, steps))) neighbor = true;
      if (PREVIOUS_SOURCE.test(source.text) && !this.isSameNeighbor(oldB, n, -1)) previousSource = true;
    }
    const notes = [...new Set([...btlNotes, ...sentenceNotes])];
    return [
      this.unknownColor(now, hasColorHistory) && "The earlier sub doc didn't record text colors. Check them in the earlier draft",
      sentenceChanged && "The sentence changed",
      atlChanged && "The ATL covers a different part of the sentence",
      notes.length === 1 && `Note ${notes[0]} may be a different footnote now, or cite something else`,
      notes.length > 1 && `Notes ${notes.join(", ")} may be different footnotes now, or cite something else`,
      neighbor && "It mentions the footnotes before or after it, which may be different ones now, or cite something else",
      previousSource && "“Id.” may refer to a different source now",
      hasPlaceholder(`${now.btl}\n${now.fullSentence}`) && "It has a symbol, equation, picture or other content that the tool can't compare",
    ].filter((reason): reason is string => reason !== false);
  }

  describe(b: number, n: number, hasColorHistory: boolean, matched?: SourceMatches, splitNumbers?: number[], linkReasons: string[] = []): Change {
    const [before, now] = [this.before[b]!, this.now[n]!];
    const { btlRefs, sentenceNotes, neighbor, previousSource, meansDiffer } = this.mayCiteAnother[n]!;
    const unknownColor = this.unknownColor(now, hasColorHistory);
    const isSameWording = numberless(before.btl) === numberless(now.btl);
    const refsChanged = isSameWording && before.btl !== now.btl;
    const btlNotes = !isSameWording && matched
      ? [...new Set(btlRefs.flatMap(({ number }) => (matched.sources.some((source) => !this.isValidRenumberedSource(b, source) && mentionedFootnotes(source.text).includes(number)) ? [number] : [])))]
      : [...new Set(btlRefs.map(({ number }) => number))];
    const notes = [...new Set([...btlNotes, ...sentenceNotes])];
    const splitText = splitNumbers ? `Split into ${listFns(splitNumbers)}` : false;
    const reasons = [
      splitText,
      ...linkReasons,
      ...(before.links ? linkChanges("ATL", before.links.atl, now.links?.atl ?? [], [before.atl, now.atl]) : []),
      !isSameWording && "The BTL changed",
      unknownColor && "The earlier sub doc didn't record text colors. Check them in the earlier draft",
      now.fullSentence !== before.fullSentence && "The sentence changed",
      now.fullSentence === before.fullSentence && now.atl !== before.atl && "The ATL covers a different part of the sentence",
      notes.length === 1 && `Note ${notes[0]} may be a different footnote now, or cite something else`,
      notes.length > 1 && `Notes ${notes.join(", ")} may be different footnotes now, or cite something else`,
      neighbor && "It mentions the footnotes before or after it, which may be different ones now, or cite something else",
      previousSource && "“Id.” may refer to a different source now",
      meansDiffer && notes.length === 0 && !neighbor && !previousSource && "The footnote it refers to may cite something else now",
      hasPlaceholder(`${now.btl}\n${now.fullSentence}`) && "It has a symbol, equation, picture or other content that the tool can't compare",
    ].filter((reason) => reason !== false);
    const previousNumber = before.number;
    const formatOf = (text: string, spans: FormatSpan[]) => (unknownColor ? withoutColors({ text, formats: spans }).formats : spans);
    const formatDiffers = (key: "atl" | "btl" | "fullSentence") => {
      const [oldFmt, newFmt] = [formatOf(before[key], before.formats[key]), formatOf(now[key], now.formats[key])];
      if (key === "btl" && refsChanged) {
        const [a, b] = [normalizeRefFormats(before.btl, oldFmt), normalizeRefFormats(now.btl, newFmt)];
        return !a || !b || !sameFormats(a, b);
      }
      return !sameFormats(oldFmt, newFmt);
    };
    const differs = (key: "atl" | "btl" | "fullSentence") => before[key] !== now[key] || formatDiffers(key);
    const previousText = {
      ...(differs("atl") && { previousAtl: { text: before.atl, formats: before.formats.atl } }),
      ...(differs("btl") && { previousBtl: { text: before.btl, formats: before.formats.btl } }),
    };
    if (reasons.length > 0) return { label: "Changed", previousNumber, reason: reasons.join(". "), ...previousText };
    if (previousText.previousAtl || previousText.previousBtl || differs("fullSentence")) {
      const formatChanged = formatDiffers("atl") || formatDiffers("btl") || formatDiffers("fullSentence");
      const numberChanged = now.number !== previousNumber;
      const reason = refsChanged
        ? formatChanged
          ? numberChanged
            ? "Cross-reference numbers, formatting and number changed"
            : "Cross-reference numbers and formatting changed"
          : numberChanged
            ? "Cross-reference numbers and footnote number changed"
            : "Only cross-reference numbers changed"
        : numberChanged
          ? "Formatting and number changed"
          : "Only formatting changed";
      return { label: "Minor", previousNumber, reason, ...previousText };
    }
    if (now.number !== before.number) return { label: "Renumbered", previousNumber, reason: "Only the number changed" };
    return { label: "Unchanged", previousNumber, reason: "Nothing changed" };
  }
}
