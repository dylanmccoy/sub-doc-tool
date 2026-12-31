import { mentionedFootnotes, mentionedNeighbors } from "./cross-references";
import type { Footnote } from "./draft-reader";
import { numberless, stillCites, withoutExplanation, withoutPages } from "./likeness";
import { hasPlaceholder } from "./placeholders";
import { citesItself, FIRST_SIGNAL, PREVIOUS_SOURCE, splitAtSemicolons, splitSources } from "./sources";
import { findWords } from "./words";

/** What a source means, with everything that it refers to. */
export interface Meaning {
  /** Its words, without its signal, pages and note numbers. */
  words: string;
  /** The same with its pages and note numbers, for people to read. */
  written?: string;
  /** What "Id." in it means. */
  earlier: Meaning[];
  /** The words that say which page an "Id." without a page means. */
  page: string;
  /** For each footnote that it refers to: what that one cites. */
  notes: Meaning[][];
  isUnknown?: boolean;
  /** For an "Id." after a text such as "id. at 5, with Doe, Lamps 6": that text, because the "Id." can mean either source. */
  unclearAfter?: string;
}

/** What an "Id." means at some place in the article. */
interface Last {
  meanings: Meaning[];
  page: string;
  unclearAfter?: string;
}

const NOTHING: Last = { meanings: [], page: "" };
const ownPage = (text: string) => /(?<!\p{L})at\s+\d/u.test(text);
/** "Id." after it can only mean this source, even where it isn't certain that these are the words of a citation. */
const SHORT_FORM = /^[^,;]+,\s+supra\s+note\s+\d/iu;
const clean = (text: string) => text.trim().replace(FIRST_SIGNAL, "").replace(/[.;\s]+$/, "");

/** Works out what the BTLs of one round mean, by following "Id.", note numbers and words such as "the preceding note". */
export class Meanings {
  private readonly known = new Map<number, { cited: Meaning[]; last: Last }>();
  private readonly started = new Set<number>();
  private unclear = 0;

  constructor(private readonly footnotes: Footnote[]) {}

  of = (place: number): Meaning[] => this.read(place).cited;

  /** What each part of a footnote means, however its BTL was divided. */
  ofParts = (place: number, parts: string[]): Meaning[] => this.cite(place, parts).cited;

  private read(place: number): { cited: Meaning[]; last: Last } {
    const known = this.known.get(place);
    if (known) return known;
    // Two footnotes can refer to each other. Then the words are all there is.
    if (this.started.has(place)) return { cited: [{ words: this.footnotes[place]!.btl, earlier: [], page: "", notes: [] }], last: NOTHING };
    this.started.add(place);
    // People can divide the rows of a sub doc, so the parts have to come from the BTL itself.
    const result = this.cite(place, splitSources({ text: this.footnotes[place]!.btl, formats: [] }).map(({ text }) => text));
    this.known.set(place, result);
    return result;
  }

  private cite(place: number, parts: string[]): { cited: Meaning[]; last: Last } {
    const cited: Meaning[] = [];
    let last: Last | undefined;
    // Only an "Id." needs what came before, and a footnote that names no source leaves it as it was.
    const lastSoFar = () => (last ??= place > 0 ? this.read(place - 1).last : NOTHING);
    for (const text of parts) {
      const isPrevious = PREVIOUS_SOURCE.test(text);
      const earlier = isPrevious ? lastSoFar() : NOTHING;
      const page = isPrevious && !ownPage(text) ? earlier.page : clean(numberless(text));
      // One missing target records that the reference extends beyond the draft.
      const neighbors = mentionedNeighbors(text, place + 1, this.footnotes.length - place);
      const notes = [...mentionedFootnotes(text).map((number) => this.byNumber(number)), ...neighbors.map((steps) => this.byPlace(place + steps))];
      const meaning: Meaning = { words: clean(withoutPages(text)), written: clean(text), earlier: earlier.meanings, page: isPrevious && !ownPage(text) ? page : "", notes, unclearAfter: earlier.unclearAfter };
      cited.push(meaning);
      if (citesItself(text) || SHORT_FORM.test(clean(text))) last = { meanings: [meaning], page };
      else if (isPrevious) last = { meanings: earlier.meanings, page, unclearAfter: ONLY_A_PLACE.test(withoutExplanation(meaning.words)) ? earlier.unclearAfter : `${earlier.unclearAfter ?? ""} ${meaning.words}` };
      // It isn't clear whether an "Id." after "See supra note 5" means that note or the source before it.
      else last = { meanings: [...lastSoFar().meanings, hasPlaceholder(text) ? this.unknown() : meaning], page: lastSoFar().page };
    }
    return { cited, last: lastSoFar() };
  }

  private byNumber(number: number): Meaning[] {
    const places = this.footnotes.flatMap((one, i) => (one.number === number ? [i] : []));
    return places.length > 1 ? [this.unknown()] : places.length === 1 ? this.of(places[0]!) : [{ words: `no note ${number}`, earlier: [], page: "", notes: [] }];
  }

  private byPlace = (place: number): Meaning[] => (this.footnotes[place] ? this.of(place) : [{ words: "no such note", earlier: [], page: "", notes: [] }]);

  /** Something that is never the same as anything else. */
  private unknown = (): Meaning => ({ words: `unknown ${this.unclear++}`, isUnknown: true, earlier: [], page: "", notes: [] });
}

/** Whether two lists of sources plainly mean the same ones, one by one. */
export const meanSame = (before: Meaning[], now: Meaning[]): boolean => before.length === now.length && before.every((one, i) => isSame(one, now[i]!));

/**
 * What came out for each pair, because notes that refer to ranges of other notes lead to the same ones again and again. A meaning
 * never leads back to itself, so nothing here can rest on a comparison that isn't finished.
 */
const compared = new WeakMap<Meaning, Map<Meaning, boolean>>();

/** Whether two sources plainly mean the same one, apart from pages that are certainly pages. */
export function isSame(before: Meaning, now: Meaning): boolean {
  if (!compared.has(before)) compared.set(before, new Map());
  const results = compared.get(before)!;
  if (!results.has(now)) results.set(now, workOutSame(before, now));
  return results.get(now)!;
}

function workOutSame(before: Meaning, now: Meaning): boolean {
  if (before.isUnknown || now.isUnknown) return false;
  if (before.words === now.words) {
    return (
      before.page === now.page &&
      meanSame(before.earlier, now.earlier) &&
      before.notes.length === now.notes.length &&
      before.notes.every((note, i) => {
        const [name, noteNow] = [nameIn(before), now.notes[i]!];
        const withName = name === undefined ? [] : note.filter(({ words }) => words.includes(name));
        const mentions = (all: Meaning[]) => all.reduce((sum, { words }) => sum + words.split(name!).length - 1, 0);
        // A note can cite more than it did, but not more that has the name.
        if (withName.length > 0 && mentions(note) !== mentions(noteNow)) return false;
        return (withName.length > 0 ? withName : note).every((one) => noteNow.some((other) => isSame(one, other) || isPartOf(one, other)));
      })
    );
  }
  // "Doe, supra note 1" is the full citation in note 1, if that is the only one there.
  const [fullBefore, fullNow] = [inFull(before), inFull(now)];
  return (fullBefore !== before || fullNow !== now) && isSame(fullBefore, fullNow);
}

/** The name in "Doe, supra note 1" or "Doe (n 1)", which tells which source of that note it means. */
const nameIn = ({ words, notes }: Meaning) => (notes.length === 1 ? /^(\p{Lu}[^,;(]*?)(?:,\s+supra\s|\s+\()/u.exec(words)?.[1] : undefined);

/** Whether a citation that refers to nothing else is one of several that couldn't be cut up. */
const isPartOf = (one: Meaning, several: Meaning) => one.earlier.length === 0 && one.notes.length === 0 && stillCites(one.words, several.words);

/** The full citation that a short one such as "Doe, supra note 1" stands for, where only one is there. */
function inFull(meaning: Meaning): Meaning {
  const [note, ...others] = meaning.notes;
  const isShort = /^[^,;]+,\s+supra\s+note\s+#(?:,\s+at\s+#)?$/iu.test(meaning.words) && others.length === 0 && meaning.earlier.length === 0;
  return isShort && note?.length === 1 ? inFull(note[0]!) : meaning;
}

/** "Id. § 6", "id. at 8, 9" or "id. at 8 n.3": nothing in it but a place in the source. */
const ONLY_A_PLACE = /^(?:id|ibid|ibidem|idem)\.?(?:[\s\d#§¶*.,()&–-]|(?<!\p{L})(?:at|and|nn?|cmts?|arts?|cls?|chs?|pts?|secs?|paras?|pp?|[a-z]|[ivxlc]+)(?!\p{L}))*$/iu;
const PREVIOUS_ONE = /^(?:id|ibid|ibidem|idem)\.?(?:,?\s+at\s+#)?$/i;
/** "Doe, supra note 1, at 5", "Doe, Lamps, supra note 1" or "Doe (n 1) 5". Groups: the name, and a title that tells two works by Doe apart. */
const NAMED_NOTE = /^(\p{Lu}[^,;(]*?)(?:,\s+([^,;(]+))??(?:,\s+supra\s+note\s+#(?:,\s+at\s+#)?|\s+\(n\s+#\)(?:\s+#)?)$/u;
const REFERS = /(?<!\p{L})(?:id|ibid|ibidem|idem|supra|infra|(?:foot)?notes?)(?!\p{L})|\(nn?\s+#/iu;

/** Without a semicolon, as in "Compare Doe, Lamps 5 (1801), with Doe, Oils 6 (1802)", it isn't certain which one a short form means. */
const HAS_SEVERAL = /\(([^()]*\d{4})\).*\(([^()]*\d{4})\)|(?:,|\))\s+with\s/;
const onlyOne = <T extends { words: string }>(citation: T | undefined): T | undefined => (citation && !HAS_SEVERAL.test(withoutExplanation(citation.words)) ? citation : undefined);

/**
 * The one full citation that a source stands for: its own, or the one that "Id." or "Doe, supra note 1" leads to. It gives
 * nothing if that isn't certain, such as when the note has no source or several with that name.
 */
export function fullCitation(meaning: Meaning): { words: string; written: string } | undefined {
  const { words, written = words, earlier, notes, isUnknown } = meaning;
  const own = withoutExplanation(words);
  if (isUnknown || splitAtSemicolons(own).length > 1) return undefined;
  if (PREVIOUS_ONE.test(own)) return earlier.length === 1 && !meaning.unclearAfter ? onlyOne(fullCitation(earlier[0]!)) : undefined;
  const [, name, title = ""] = NAMED_NOTE.exec(own) ?? [];
  if (name && notes.length === 1) {
    // A source can be several citations that couldn't be cut up.
    const cited = notes[0]!.flatMap((one) => {
      const parts = splitAtSemicolons(one.words);
      return parts.length === 1 ? [one] : parts.map((words, i): Meaning => ({ words: clean(words), written: clean(splitAtSemicolons(one.written ?? "")[i] ?? words), earlier: [], page: "", notes: [], isUnknown: one.isUnknown }));
    });
    const [named, another] = cited.filter((one) => findWords(one.words, name) >= 0 && findWords(one.words, title) >= 0);
    return named && !another && findWords(named.words.split(",")[0]!, name) >= 0 ? onlyOne(fullCitation(named)) : undefined;
  }
  return earlier.length + notes.length > 0 || REFERS.test(own) || !/\d/.test(own) ? undefined : { words, written };
}
