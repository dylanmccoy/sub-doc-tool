/** The words that name one other footnote, as offsets into a text. */
export interface CrossReference {
  start: number;
  end: number;
  /** The number of the footnote it names. */
  footnote: number;
}

/**
 * "supra note ", "infra notes ", "supra text accompanying note " or "(n ", in front of a number. A comma after "supra" can
 * mean a note in the source itself, as in "Lamp, supra, note 3". Group 1 is the word for "note".
 */
const NOTE =
  /(?:(?<![\p{L}\p{N}])(?:[Ss]upra|SUPRA|[Ii]nfra|INFRA)\s+(?:text\s+(?:(?:and|&)\s+)?(?:accompanying|surrounding|following|preceding|at)\s+)?((?:[Ff]oot)?[Nn]otes?|(?:FOOT)?NOTES?|f?nn?\.?|F?NN?\.?)\s*|\((nn?)\s+)(?=\d)/gu;
const IS_PLURAL = /^(?:(?:foot)?notes|f?nn\.?)$/i;
/** The end of a number: not "3a", "4.5" or "1,200". */
const END = String.raw`(?![\p{L}\p{N}]|\.\d|,\d{3}(?!\d))`;
const NUMBER = new RegExp(String.raw`(\d+)${END}`, "uy");
/** The rest of a range. A longer dash isn't one: "notes 12–14—3 of which were reversed". Group 1 is there for a dash. */
const RANGE_END = new RegExp(String.raw`(?:\s*([-\u2010-\u2013\u2212])\s*|\s+(?:to|through)\s+)(\d+)${END}`, "uy");
/** The last of a list, but not a volume, as in "notes 3 and 5 Lamp Code § 7". */
const LAST = new RegExp(String.raw`\s+(?:and|or|&)\s+(\d+)${END}(?!\s+[\p{Lu}§])`, "uy");
/**
 * One more number where the list could be finished and the sentence go on, as in "notes 3–4, 12 lamps" or "notes 3–4 and 12 lamps". So what
 * follows has to show that it's a note. Explicit "and"/"or"/"&" also allows "in" or "on" (as in "notes 1, 2, and 3 on lamps").
 */
const AFTER_MORE = String.raw`(?=$|[.,;:?!)\]”"’'\u2010-\u2015-]|\s+(?:[(\[&\u2014]|passim\b|(?:and|or|to|through|at|for|with)\s))`;
const AFTER_LIST_END = String.raw`(?=$|[.,;:?!)\]”"’'\u2010-\u2015-]|\s+(?:[(\[&\u2014]|passim\b|(?:and|or|to|through|at|for|with|in|on)\s))`;
const ONE_MORE = new RegExp(String.raw`,\s*(\d+)${END}${AFTER_MORE}`, "uy");
const ONE_MORE_LAST = new RegExp(String.raw`(?:,\s*|(?=\s+(?:and|or|&)\s))(\s*(?:and|or|&)\s+)(\d+)${END}${AFTER_LIST_END}`, "uy");
const QUOTE_START_BEFORE = /[\s([{:—–«„“‘]/;
const WORD_CHAR = /[\p{L}\p{N}]/u;
const DECADE_APOSTROPHE = /\d{2}s\b/y;
const POSSESSIVE_AFTER = /\s+[\p{L}\p{N}]/uy;

interface TextSpan {
  start: number;
  end: number;
}

const matchesAt = (pattern: RegExp, text: string, index: number): boolean => {
  pattern.lastIndex = index;
  return pattern.test(text);
};

const isQuoteStart = (text: string, index: number): boolean =>
  index === 0 || QUOTE_START_BEFORE.test(text[index - 1]!);

const isWordChar = (char: string | undefined): boolean =>
  char !== undefined && WORD_CHAR.test(char);

const isS = (char: string | undefined): boolean =>
  char === "s" || char === "S";

interface SingleQuoteResult {
  close: number;
  /** When no strong close exists up to `stopAt`, later `s`-ending quotes before it can stop immediately. */
  noStrongUntil: number;
  /** True when the scan reached EOF without finding even a candidate closing mark. */
  noCloseAtAll?: boolean;
}

/**
 * Finds the end of a single-quoted span starting at `openIndex`.
 * Keeps scanning past apostrophes and possible plural possessives only when a clear
 * non-`s` closing mark follows before a new quotation starts, so a genuine reference
 * between an `s`-ending quote and a later possessive is never swallowed.
 */
function findSingleQuoteEnd(
  text: string,
  openIndex: number,
  open: "‘" | "'",
  close: "’" | "'",
  noStrongCloseUntil: number,
): SingleQuoteResult {
  const next = text[openIndex + 1];
  if (!isQuoteStart(text, openIndex) || !next || /\s/.test(next)) return { close: -1, noStrongUntil: -1 };
  if (open === "'" && matchesAt(DECADE_APOSTROPHE, text, openIndex + 1)) return { close: -1, noStrongUntil: -1 };

  let firstClose = -1;
  let stopAt = text.length;
  for (let j = openIndex + 1; j < text.length; j++) {
    const ch = text[j]!;
    if (open === "‘" && ch === "‘") {
      stopAt = j;
      break;
    }
    if (ch !== close) continue;

    const prev = text[j - 1];
    const after = text[j + 1];
    // Within-word apostrophe, e.g. don't, O'Connor, d'état.
    if (isWordChar(prev) && isWordChar(after)) continue;
    // Leading apostrophe inside curly quotes (’em, ’90s) or decade apostrophe inside straight quotes ('90s).
    if (isQuoteStart(text, j) && after && !/\s/.test(after)) {
      if (open === "‘" && isWordChar(after)) continue;
      if (open === "'" && matchesAt(DECADE_APOSTROPHE, text, j + 1)) continue;
      if (open === "'") {
        if (firstClose !== -1) {
          stopAt = j;
          break;
        }
        continue;
      }
    }
    if (isWordChar(after)) continue;

    // Possible plural possessive before another word/number (e.g. ‘The Judges’ Rules, supra note 1.’).
    if (isS(prev) && matchesAt(POSSESSIVE_AFTER, text, j + 1)) {
      if (firstClose === -1) firstClose = j;
      if (j < noStrongCloseUntil) return { close: firstClose, noStrongUntil: -1 };
      continue;
    }

    // Wait past a second `s`-ending mark (e.g. `workers’.`) after an earlier possible possessive,
    // so `‘lamps’ rule; supra note 1; and the workers’.` closes at `lamps’`.
    if (isS(prev) && firstClose !== -1) {
      if (j < noStrongCloseUntil) return { close: firstClose, noStrongUntil: -1 };
      continue;
    }

    return { close: j, noStrongUntil: -1 };
  }
  return {
    close: firstClose,
    noStrongUntil: firstClose === -1 ? -1 : stopAt,
    noCloseAtAll: firstClose === -1 && stopAt === text.length,
  };
}

/** Finds the end of a German low-high quotation („…“), allowing nested English double quotes (“…”). */
function findLowHighQuoteEnd(text: string, openIndex: number, lastRightDouble: number): number {
  for (let j = openIndex + 1; j < text.length; j++) {
    if (text[j] !== "“") continue;
    if (j < lastRightDouble && isQuoteStart(text, j) && text[j + 1] && !/\s/.test(text[j + 1]!)) {
      const innerClose = text.indexOf("”", j + 1);
      if (innerClose !== -1) {
        const nextOpen = text.indexOf("“", j + 1);
        if (nextOpen === -1 || nextOpen > innerClose) {
          j = innerClose;
          continue;
        }
      }
    }
    return j;
  }
  return -1;
}

/** A quotation refers to the footnotes of what it quotes. */
function findQuotationSpans(text: string): TextSpan[] {
  const spans: TextSpan[] = [];
  const lastClose = {
    "“": text.lastIndexOf("“"),
    "”": text.lastIndexOf("”"),
    "»": text.lastIndexOf("»"),
    '"': text.lastIndexOf('"'),
    "’": text.lastIndexOf("’"),
    "'": text.lastIndexOf("'"),
  };
  const noStrongCloseUntil: Record<"‘" | "'", number> = { "‘": -1, "'": -1 };
  const noCloseSingle: Record<"‘" | "'", boolean> = { "‘": false, "'": false };
  let noCloseLowHigh = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    let close = -1;
    if (ch === "„") {
      if (noCloseLowHigh || i >= lastClose["“"]) continue;
      close = findLowHighQuoteEnd(text, i, lastClose["”"]);
      if (close === -1) noCloseLowHigh = true;
    } else if (ch === "“") {
      if (i >= lastClose["”"]) continue;
      close = text.indexOf("”", i + 1);
    } else if (ch === "«") {
      if (i >= lastClose["»"]) continue;
      close = text.indexOf("»", i + 1);
    } else if (ch === '"') {
      if (i >= lastClose['"']) continue;
      if (isQuoteStart(text, i) && text[i + 1] && !/\s/.test(text[i + 1]!)) {
        close = text.indexOf('"', i + 1);
      }
    } else if (ch === "‘" || ch === "'") {
      const closeChar = ch === "‘" ? "’" : "'";
      if (noCloseSingle[ch] || i >= lastClose[closeChar]) continue;
      const result = findSingleQuoteEnd(text, i, ch, closeChar, noStrongCloseUntil[ch]);
      close = result.close;
      if (result.noCloseAtAll) noCloseSingle[ch] = true;
      if (result.noStrongUntil > noStrongCloseUntil[ch]) {
        noStrongCloseUntil[ch] = result.noStrongUntil;
      }
    }
    if (close !== -1) {
      spans.push({ start: i, end: close + 1 });
      i = close;
    }
  }
  return spans;
}

function matchesOutsideQuotations(text: string, ...patterns: RegExp[]): RegExpExecArray[] {
  const quotations = findQuotationSpans(text);
  return patterns.flatMap((pattern) =>
    Array.from(text.matchAll(pattern)).filter(({ index }) => !quotations.some(({ start, end }) => start < index && index < end)),
  );
}

/** Finds where a text refers to other footnotes, such as "note 12" in "supra note 12". */
export function findCrossReferences(text: string): CrossReference[] {
  return matchesOutsideQuotations(text, NOTE).flatMap((match) => {
    const word = match[1] ?? match[2]!;
    const at = match.index + match[0].length;
    return readNumbers(text, match.index + match[0].lastIndexOf(word), at, IS_PLURAL.test(word));
  });
}

interface FoundNumber {
  digits: string;
  end: number;
  /** What it means is said where each form is defined. */
  group1?: string;
}

/** Reads the numbers from a place in a text. The first one's words start before it. After "note", only one number is meant. */
function readNumbers(text: string, start: number, at: number, isPlural: boolean): CrossReference[] {
  const read = (form: RegExp, from: number): FoundNumber | null => {
    form.lastIndex = from;
    const match = form.exec(text);
    return match && { digits: match.at(-1)!, end: form.lastIndex, group1: match[1] };
  };
  const first = read(NUMBER, at);
  if (!first) return [];
  const found: CrossReference[] = [{ start, end: first.end, footnote: Number(first.digits) }];
  // A list needs an "and" before its last number, so until then a number after "and" is a note.
  let isFinished: boolean = false;
  while (true) {
    const { end: from, footnote: previous } = found.at(-1)!;
    const range = read(RANGE_END, from);
    // Singular "note" can still introduce a single range such as "note 1–3", but not a list.
    if (!isPlural) {
      if (range) {
        const footnote = range.group1 ? endOfRange(previous, range.digits) : Number(range.digits);
        if (footnote > previous) found.push({ start: range.end - range.digits.length, end: range.end, footnote });
      }
      break;
    }
    const last: FoundNumber | null = range || isFinished ? null : read(LAST, from);
    const ending: FoundNumber | null = range || last ? null : read(ONE_MORE_LAST, from);
    const next: FoundNumber | null = range ?? last ?? ending ?? read(ONE_MORE, from);
    if (!next) break;
    const footnote = range?.group1 ? endOfRange(previous, next.digits) : Number(next.digits);
    if (range && footnote <= previous) break;
    found.push({ start: next.end - next.digits.length, end: next.end, footnote });
    isFinished ||= range !== null || last !== null || ending !== null;
  }
  return found;
}

/** After a dash, the end of a range can leave out the digits that both numbers share: "112–15" is 112 to 115. */
function endOfRange(first: number, digits: string): number {
  const shared = String(first).slice(0, -digits.length);
  return Number(digits) < first ? Number(shared + digits) : Number(digits);
}

const NUMBERS = String.raw`\d+(?:\s*(?:,|&|and|or|to|through|[-\u2010-\u2015\u2212])\s*(?:(?:and|or|&)\s*)?\d+)*`;
/** "note 3", "notes 3, 5 and 7–9" or "footnote 3", wherever it is. Group 1 is there for more than one, and group 2 has the numbers. */
const ANY_NOTE = new RegExp(String.raw`(?<![\p{L}\p{N}])(?:foot)?note(s)?\s*(${NUMBERS})`, "giu");
/**
 * "n. 3", "nn. 3–5" or "fn. 3", with the same groups. After a page it is a note in the source itself, as in "34 n.3", unless
 * the text says where it is, as in "34, n. 3 above".
 */
const SHORT_NOTE = new RegExp(
  String.raw`(?<![\p{L}\p{N}])(?:(?<!(?<!\d|(?<!\p{L})f?n[ns]?\.?\s*)\d+[\s,]*(?:(?:&|and)\s*)?)|(?=f?n[ns]?\.?\s*${NUMBERS}\s+(?:above|below|supra|infra)))f?n([ns])?\.?\s*(${NUMBERS})`,
  "giu",
);
const UNITS = "zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen".split(" ");
const TENS = "twenty thirty forty fifty sixty seventy eighty ninety".split(" ");
const COUNT_SEPARATOR = String.raw`[-\u2010\u2011\s]+`;
const ONES = UNITS.slice(1, 10).join("|");
const UNDER_HUNDRED = String.raw`(?:(?:${TENS.join("|")})(?:${COUNT_SEPARATOR}(?:${ONES}))?|${UNITS.join("|")})`;
const HUNDREDS = String.raw`(?:${ONES}|a)\s+hundred(?:\s+(?:and\s+)?${UNDER_HUNDRED})?`;
const UNDER_THOUSAND = String.raw`(?:${HUNDREDS}|${UNDER_HUNDRED})`;
const WORD_COUNT = String.raw`(?:(?:${UNDER_THOUSAND}|a)\s+thousand(?:\s+(?:and\s+)?${UNDER_THOUSAND})?|${UNDER_THOUSAND})`;

/** "the preceding note", "the next two footnotes" or "the note above". */
const NEIGHBOR = new RegExp(
  String.raw`(?<!\p{L})(?:(preceding|previous|prior|foregoing|last|next|following|subsequent|succeeding|(?:above|below)(?!\s+(?:foot)?notes?\s*\d))\s+(?:(${WORD_COUNT}|\d{1,3}(?:,\d{3})+|\d+|\p{L}+)\s+)?(?:foot)?note(s)?|(?:foot)?note(s)?\s+(?:(?:immediately|just|directly|right)\s+)?(above|below|(?:before|after)\s+this))(?!\p{L})`,
  "giu",
);
const TO = /^\s*(?:to|through|[-\u2010-\u2015\u2212])\s*$/;

/**
 * The numbers of every footnote that a text may refer to, with the ones inside a range. It takes more than
 * findCrossReferences, which leaves out what isn't certain, because here a missed one could hide a change.
 */
export function mentionedFootnotes(text: string): number[] {
  const found = new Set<number>();
  const certain = findCrossReferences(text);
  certain.forEach(({ start, footnote }, i) => {
    const previous = i > 0 && TO.test(text.slice(certain[i - 1]!.end, start)) ? certain[i - 1]! : undefined;
    addSpan(found, { from: previous ? previous.footnote : footnote, to: footnote });
  });
  for (const mention of rawMentionSpans(text)) addSpan(found, mention);
  return [...found].sort((a, b) => a - b);
}

/**
 * Footnote numbers matched by the broader note patterns whose spans were not already covered by `crossReferenceRanges`.
 * Catches both unlinked forms (like "fn. 3" or "supra, note 3") and trailing items where `findCrossReferences` stopped early.
 */
export function unlinkedMentionedFootnotes(text: string): number[] {
  const found = new Set<number>();
  const covered = crossReferenceRanges(text);
  for (const mention of rawMentionSpans(text)) {
    if (!covered.some((range) => range.start <= mention.start && mention.end <= range.end)) {
      addSpan(found, mention);
    }
  }
  return [...found].sort((a, b) => a - b);
}

interface RawMentionSpan {
  start: number;
  end: number;
  from: number;
  to: number;
}

function addSpan(found: Set<number>, { from, to }: { from: number; to: number }): void {
  for (let number = Math.min(from, to); number <= to && to - from < 1000; number++) found.add(number);
}

function rawMentionSpans(text: string): RawMentionSpan[] {
  return matchesOutsideQuotations(text, ANY_NOTE, SHORT_NOTE).flatMap((match) => {
    const [words, isPlural, list] = match;
    // Only a bare pair at the end of a citation. Following words can point back to the article.
    if (/^n\./i.test(words) && /\d+\s+n\.\s*\d+\s*(?:&|and)\s*$/i.test(text.slice(0, match.index)) &&
        /^\s*\.?\s*$/u.test(text.slice(match.index + words.length))) return [];
    const listStart = match.index + match[0].length - list!.length;
    const parts = Array.from(list!.matchAll(/(\D*)(\d+)/g), (m) => {
      const [, gap, digits] = m;
      const end = listStart + m.index + m[0].length;
      return { footnote: Number(digits), isEndOfRange: TO.test(gap!), start: end - digits!.length, end };
    });
    // After "note", a comma leads to a page, as in "note 3, 5".
    const kept = isPlural ? parts : parts.slice(0, parts[1]?.isEndOfRange ? 2 : 1);
    return kept.map((entry, i) => {
      const previous = entry.isEndOfRange ? kept[i - 1] : undefined;
      const from = previous ? previous.footnote : entry.footnote;
      const to = previous && entry.footnote < from ? endOfRange(from, String(entry.footnote)) : entry.footnote;
      return { start: previous ? previous.start : entry.start, end: entry.end, from, to };
    });
  });
}

/** A single cross-reference or contiguous range of cross-references in a text. */
export interface CrossReferenceRange {
  start: number;
  end: number;
  /** Every footnote number covered by this reference or range, in order. */
  numbers: number[];
  /** Set when a range is too large to expand safely. */
  isTooLarge?: boolean;
}

/**
 * Groups the references from findCrossReferences into individual footnotes and expanded ranges, preserving their offsets.
 * For example, "supra notes 1, 13–15" yields [1] and [13, 14, 15].
 */
export function crossReferenceRanges(text: string): CrossReferenceRange[] {
  const ranges: CrossReferenceRange[] = [];
  const refs = findCrossReferences(text);
  refs.forEach((ref, i) => {
    const previous = refs[i - 1];
    if (previous && TO.test(text.slice(previous.end, ref.start))) {
      const last = ranges.at(-1)!;
      const from = last.numbers.at(-1)!;
      last.end = ref.end;
      if (ref.footnote > from && ref.footnote - from < 1000 && !last.isTooLarge) {
        for (let n = from + 1; n <= ref.footnote; n++) last.numbers.push(n);
      } else {
        last.isTooLarge = true;
      }
      return;
    }
    ranges.push({ start: ref.start, end: ref.end, numbers: [ref.footnote] });
  });
  return ranges;
}

function explicitCount(text: string | undefined): number | undefined {
  if (text === undefined) return undefined;
  if (/^\d/.test(text)) return Number(text.replaceAll(",", ""));
  if (text.toLowerCase() === "a") return undefined;
  const words = text.toLowerCase().split(/[-\u2010\u2011\s]+/);
  let total = 0;
  let group = 0;
  for (const word of words) {
    if (word === "and") continue;
    if (word === "hundred") group *= 100;
    else if (word === "thousand") {
      total += group * 1000;
      group = 0;
    } else {
      const units = UNITS.indexOf(word);
      const tens = TENS.indexOf(word);
      if (word === "a") group++;
      else if (units !== -1) group += units;
      else if (tens !== -1) group += (tens + 2) * 10;
      else return undefined;
    }
  }
  return total + group;
}

/** Only look inside a quotation if it explicitly belongs to this article. */
function externalQuotations(text: string, offset = 0): TextSpan[] {
  return findQuotationSpans(text).flatMap(({ start, end }) => {
    if (/\bthis\s+article[’']s\s*$/iu.test(text.slice(0, start))) {
      return externalQuotations(text.slice(start + 1, end - 1), offset + start + 1);
    }
    return [{ start: offset + start, end: offset + end }];
  });
}

/**
 * Offsets of relative footnote references. A plural without a recognized count means the nearest five.
 * Callers bound the offsets by the positions they can observe, even when the text names a huge number.
 */
export function mentionedNeighbors(text: string, limit: number, forwardLimit = limit): number[] {
  const quotations = externalQuotations(text);
  return Array.from(text.matchAll(NEIGHBOR)).flatMap((match) => {
    if (quotations.some(({ start, end }) => start < match.index && match.index < end)) return [];
    const [, place, count, isPlural, isPluralBeside, beside] = match;
    const forward = /^(?:next|following|subsequent|succeeding|below|after\s+this)$/i.test(place ?? beside!);
    const length = Math.min(forward ? forwardLimit : limit, explicitCount(count) ?? (isPlural || isPluralBeside ? 5 : 1));
    return Array.from({ length }, (_, i) => (forward ? i + 1 : -i - 1));
  });
}
