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
  /(?:(?<![\p{L}\p{N}])(?:[Ss]upra|SUPRA|[Ii]nfra|INFRA)\s+(?:text\s+(?:(?:and|&)\s+)?(?:accompanying|surrounding|following|preceding|at)\s+)?((?:[Ff]oot)?[Nn]otes?|f?nn?\.?)\s*|\((nn?)\s+)(?=\d)/gu;
const IS_PLURAL = /^(?:(?:foot)?notes|f?nn\.?)$/i;
/** The end of a number: not "3a", "4.5" or "1,200". */
const END = String.raw`(?![\p{L}\p{N}]|\.\d|,\d{3}(?!\d))`;
const NUMBER = new RegExp(String.raw`(\d+)${END}`, "uy");
/** The rest of a range. A longer dash isn't one: "notes 12–14—3 of which were reversed". Group 1 is there for a dash. */
const RANGE_END = new RegExp(String.raw`(?:([-\u2010-\u2013\u2212])|\s+(?:to|through)\s+)(\d+)${END}`, "uy");
/** The last of a list, but not a volume, as in "notes 3 and 5 Lamp Code § 7". */
const LAST = new RegExp(String.raw`\s+(?:and|or|&)\s+(\d+)${END}(?!\s+[\p{Lu}§])`, "uy");
/**
 * One more number where the list could be finished and the sentence go on, as in "notes 3–4, 12 lamps" or "notes 3–4 and 12 lamps". So what
 * follows has to show that it's a note. Group 1 is there when the list says that this is the last one.
 */
const ONE_MORE = new RegExp(
  String.raw`(?:,\s*|(?=\s+(?:and|or|&)\s))(\s*(?:and|or|&)\s+)?(\d+)${END}(?=$|[.,;:?!)\]”"’'\u2010-\u2015-]|\s+(?:[(\[&]|(?:and|or|to|through|at|for|with)\s))`,
  "uy",
);
/** A quotation refers to the footnotes of what it quotes. */
const QUOTATION = /“[^”]*”|(?<![^\s([—–])"(?=\S)[^"]*"/gu;

/** Finds where a text refers to other footnotes, such as "note 12" in "supra note 12". */
export function findCrossReferences(text: string): CrossReference[] {
  const quotations = Array.from(text.matchAll(QUOTATION), ({ index, 0: quotation }) => ({ start: index, end: index + quotation.length }));
  return Array.from(text.matchAll(NOTE))
    .filter(({ index }) => !quotations.some(({ start, end }) => start < index && index < end))
    .flatMap((match) => {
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
  while (isPlural) {
    const { end: from, footnote: previous } = found.at(-1)!;
    const range = read(RANGE_END, from);
    const last: FoundNumber | null = range || isFinished ? null : read(LAST, from);
    const next: FoundNumber | null = range ?? last ?? read(ONE_MORE, from);
    if (!next) break;
    const footnote = range?.group1 ? endOfRange(previous, next.digits) : Number(next.digits);
    if (range && footnote <= previous) break;
    found.push({ start: next.end - next.digits.length, end: next.end, footnote });
    isFinished ||= range !== null || last !== null || next.group1 !== undefined;
  }
  return found;
}

/** After a dash, the end of a range can leave out the digits that both numbers share: "112–15" is 112 to 115. */
function endOfRange(first: number, digits: string): number {
  const shared = String(first).slice(0, -digits.length);
  return Number(digits) < first ? Number(shared + digits) : Number(digits);
}
