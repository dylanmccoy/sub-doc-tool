import { mentionedFootnotes, mentionedNeighbors } from "./cross-references";
import type { Footnote } from "./draft-reader";
import { sameFormats, slice, withoutColors, type FormattedText } from "./formatted-text";
import type { Change } from "./labels";
import { stillCites } from "./likeness";
import { matchFootnotes } from "./matcher";
import { Meanings } from "./meaning";
import { hasPlaceholder } from "./placeholders";
import { matchSources, type SourceMatches } from "./source-matcher";
import { citesItself, PREVIOUS_SOURCE, refersToEarlier } from "./sources";

/** The lead's choices for this comparison only, by position in the new draft. */
export type UnsureChoices = ReadonlyMap<number, "same" | "new">;

export interface Comparison {
  /** One for each footnote of the new draft, in order. */
  footnotes: {
    change: Change;
    /** Its place in the previous round, if it was there. */
    previous?: number;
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
export function compare(before: Footnote[], now: Footnote[], previousRound: number, hasColorHistory = true, choices?: UnsureChoices): Comparison {
  const { matches, possible, citesAnother } = matchFootnotes(before, now);
  // Resolve only the pairs shown to the lead. Don't let one answer change the next question.
  for (const [b, n] of possible) {
    const choice = choices?.get(n);
    if (choice === "same") matches.set(b, n);
    if (choice === "same" || choice === "new") possible.delete(b);
  }
  const swap = (pairs: Map<number, number>) => new Map([...pairs].map(([b, n]) => [n, b]));
  const [previousOf, possiblePreviousOf] = [swap(matches), swap(possible)];
  const changes = new Differences(before, now, matches, previousOf, citesAnother);
  const [meant, means] = [new Meanings(before), new Meanings(now)];
  const sourcesOf = (b: number, n: number): SourceMatches => {
    const [old, footnote] = [before[b]!, now[n]!];
    if (old.btl === footnote.btl && !citesAnother.has(n)) return { sources: divideLike(old.sources, footnote).map((source, previous) => ({ ...source, previous, isEdited: false })), removed: new Set(), meant: new Map() };
    const sources = old.btl === footnote.btl ? divideLike(old.sources, footnote) : footnote.sources;
    return matchSources({ footnotes: before, meanings: meant, place: b, sources: old.sources }, { footnotes: now, meanings: means, place: n, sources });
  };
  const [then, current] = [`round ${previousRound}`, `round ${previousRound + 1}`];

  /** Tells whether other footnotes have this text, and whether one of them has no match. */
  const sameText = (btl: string, others: Footnote[], isMatched: (i: number) => boolean) => {
    const same = others.flatMap((other, i) => (other.btl === btl ? [i] : []));
    return same.length === 0 ? "none" : same.every(isMatched) ? "matched" : "unclear";
  };
  return {
    footnotes: now.map(({ btl, sources: ownSources }, n) => {
      const previous = previousOf.get(n) ?? possiblePreviousOf.get(n);
      if (previous !== undefined) {
        const old = before[previous]!;
        const change: Change = possiblePreviousOf.has(n) ? {
          label: "Unsure",
          previousNumber: old.number,
          reason: `This may be old FN ${old.number} rewritten or a new footnote. Keep any old sourcing that still applies and delete the rest. Round ${previousRound} still has it.`,
          previousAtl: { text: old.atl, formats: old.formats.atl },
          previousBtl: { text: old.btl, formats: old.formats.btl },
        } : changes.describe(previous, n, hasColorHistory);
        const sources = sourcesOf(previous, n);
        const needsNewSignOffs = changes.needsNewSignOffs(previous, n, change, sources, hasColorHistory);
        return { previous, change, sources, needsNewSignOffs, ...(citesAnother.has(n) && { citesAnother: true }) };
      }
      const needsNewSignOffs = ownSources.map(() => true);
      const reason = {
        none: `Added or edited in ${current}. No footnote in ${then} has the same text`,
        matched: `Added in ${current}. Each footnote in ${then} with the same text matches another one`,
        unclear: `Added or moved in ${current}. A footnote in ${then} has the same text, but it isn't clear that it's this one`,
      }[sameText(btl, before, (b) => matches.has(b))];
      return { change: { label: "New", reason }, needsNewSignOffs };
    }),
    deleted: before.flatMap(({ number, btl }, previous) => {
      if (matches.has(previous) || possible.has(previous)) return [];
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
    btlNeighbor: boolean;
  }[] = [];

  constructor(
    private readonly before: Footnote[],
    private readonly now: Footnote[],
    private readonly matches: Map<number, number>,
    previousOf: Map<number, number>,
    private readonly citesAnother: Set<number>,
  ) {
    /** Whether an "Id." right after the footnote before this one may refer to a different source now. */
    let mayDiffer = false;
    now.forEach((footnote, n) => {
      const b = previousOf.get(n);
      const textOf = ({ btl, fullSentence }: Footnote) => `${btl}\n${fullSentence}`;
      const isEdited = b !== undefined && before[b]!.btl !== footnote.btl;
      // A number that is new in the text is part of what was edited.
      const notesBefore = b === undefined ? undefined : new Set(mentionedFootnotes(textOf(before[b]!)));
      const changedNotes = (part: string) => mentionedFootnotes(part).filter((number) => (notesBefore?.has(number) ?? true) && !this.isSameNote(number));
      const btlNotes = changedNotes(footnote.btl);
      const sentenceNotes = changedNotes(footnote.fullSentence);
      const notes = [...new Set([...btlNotes, ...sentenceNotes])];
      const btlNeighbor = mentionedNeighbors(footnote.btl).some((steps) => b === undefined || !this.isSameNeighbor(b, n, steps));
      const sentenceNeighbor = mentionedNeighbors(footnote.fullSentence).some((steps) => b === undefined || !this.isSameNeighbor(b, n, steps));
      const neighbor = btlNeighbor || sentenceNeighbor;
      const followsAnother = mayDiffer || b === undefined || !this.isSameNeighbor(b, n, -1);
      const namesNone = !footnote.sources.some(({ text }) => citesItself(text));
      const refersBack = refersToEarlier(footnote.sources);
      this.mayCiteAnother.push({ notes, neighbor, previousSource: refersBack && followsAnother, sentenceNotes, sentenceNeighbor, btlNotes, btlNeighbor });
      // An "Id." after a footnote that names no source refers to one before that footnote.
      mayDiffer = b === undefined || isEdited || notes.length > 0 || neighbor || (followsAnother && (refersBack || namesNone)) || (namesNone && hasPlaceholder(footnote.btl));
    });
  }

  /** Whether two footnotes are the same one, and it still has the source that a reference to it can mean. */
  private isSameTarget(b: number, n: number): boolean {
    const [before, now] = [this.before[b]!.btl, this.now[n]!.btl];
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
    const [b, ...moreBefore] = this.before.flatMap((one, i) => (one.number === number ? [i] : []));
    const [n, ...moreNow] = this.now.flatMap((one, i) => (one.number === number ? [i] : []));
    if (moreBefore.length + moreNow.length > 0) return false;
    return b === undefined ? n === undefined : n !== undefined && this.isSameTarget(b, n);
  }

  /** Whether the footnote so many steps from a matched one is the same in both rounds, or there is none in either. */
  private isSameNeighbor(b: number, n: number, steps: number): boolean {
    const isInBoth = this.before[b + steps] !== undefined && this.now[n + steps] !== undefined;
    return isInBoth ? this.isSameTarget(b + steps, n + steps) : this.before[b + steps] === this.now[n + steps];
  }

  private unknownColor(now: Footnote, hasColorHistory: boolean): boolean {
    return !hasColorHistory && Object.values(now.formats).some((spans) => spans.some(({ format }) => format.color));
  }

  needsNewSignOffs(b: number, n: number, change: Change, { sources }: SourceMatches, hasColorHistory: boolean): boolean[] {
    if (change.label === "Unsure") return sources.map(() => true);
    if (change.label !== "Changed") return sources.map(() => false);
    const [before, now] = [this.before[b]!, this.now[n]!];
    const { sentenceNotes, sentenceNeighbor, btlNotes, btlNeighbor, previousSource } = this.mayCiteAnother[n]!;
    const wholeChanged =
      now.fullSentence !== before.fullSentence ||
      now.atl !== before.atl ||
      this.unknownColor(now, hasColorHistory) ||
      sentenceNotes.length > 0 ||
      sentenceNeighbor ||
      hasPlaceholder(now.fullSentence);
    if (wholeChanged) return sources.map(() => true);
    let seenSource = false;
    let seenPlaceholder = false;
    return sources.map((source) => {
      const hasUnknown = hasPlaceholder(source.text);
      const refersBefore = PREVIOUS_SOURCE.test(source.text) && ((previousSource && !seenSource) || seenPlaceholder);
      if (citesItself(source.text)) {
        seenSource = true;
        seenPlaceholder = hasUnknown;
      } else if (hasUnknown) {
        seenPlaceholder = true;
      }
      return (
        source.previous === undefined ||
        source.isEdited === true ||
        hasUnknown ||
        btlNotes.some((number) => mentionedFootnotes(source.text).includes(number)) ||
        (btlNeighbor && mentionedNeighbors(source.text).some((steps) => !this.isSameNeighbor(b, n, steps))) ||
        refersBefore
      );
    });
  }

  describe(b: number, n: number, hasColorHistory: boolean): Change {
    const [before, now] = [this.before[b]!, this.now[n]!];
    const { notes, neighbor, previousSource } = this.mayCiteAnother[n]!;
    const unknownColor = this.unknownColor(now, hasColorHistory);
    const reasons = [
      now.btl !== before.btl && "The BTL changed",
      unknownColor && "The earlier sub doc didn't record text colors. Check them in the earlier draft",
      now.fullSentence !== before.fullSentence && "The sentence changed",
      now.fullSentence === before.fullSentence && now.atl !== before.atl && "The ATL covers a different part of the sentence",
      notes.length === 1 && `Note ${notes[0]} may be a different footnote now, or cite something else`,
      notes.length > 1 && `Notes ${notes.join(", ")} may be different footnotes now, or cite something else`,
      neighbor && "It mentions the footnotes before or after it, which may be different ones now, or cite something else",
      previousSource && "“Id.” may refer to a different source now",
      this.citesAnother.has(n) && notes.length === 0 && !neighbor && !previousSource && "The footnote it refers to may cite something else now",
      hasPlaceholder(`${now.btl}\n${now.fullSentence}`) && "It has a symbol, equation, picture or other content that the tool can't compare",
    ].filter((reason) => reason !== false);
    const previousNumber = before.number;
    const differs = (key: "atl" | "btl" | "fullSentence") => before[key] !== now[key] ||
      !sameFormats(before.formats[key], unknownColor ? withoutColors({ text: now[key], formats: now.formats[key] }).formats : now.formats[key]);
    const previousText = {
      ...(differs("atl") && { previousAtl: { text: before.atl, formats: before.formats.atl } }),
      ...(differs("btl") && { previousBtl: { text: before.btl, formats: before.formats.btl } }),
    };
    if (reasons.length > 0) return { label: "Changed", previousNumber, reason: reasons.join(". "), ...previousText };
    if (previousText.previousAtl || previousText.previousBtl || differs("fullSentence")) {
      const reason = now.number === previousNumber ? "Only formatting changed" : "Formatting and number changed";
      return { label: "Minor", previousNumber, reason, ...previousText };
    }
    if (now.number !== before.number) return { label: "Renumbered", previousNumber, reason: "Only the number changed" };
    return { label: "Unchanged", previousNumber, reason: "Nothing changed" };
  }
}
