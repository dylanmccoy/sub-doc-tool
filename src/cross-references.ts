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
  /(?:(?<![\p{L}\p{N}])(?:[Ss]upra|SUPRA|[Ii]nfra|INFRA)\s+(?:text\s+(?:accompanying|at)\s+)?((?:foot)?notes?|f?nn?\.?)\s*|\((nn?)\s+)(?=\d)/gu;
const IS_PLURAL = /^(?:(?:foot)?notes|f?nn\.?)$/;
/** Not "3a" or "4.5". */
const NUMBER = /(\d+)(?![\p{L}\p{N}]|\.\d)/uy;
/** One more number in a list or a range, but not a volume, as in "notes 3, 5, 12 Lamp Code § 7". */
const NEXT_NUMBER = /(?:,\s*(?:(?:and|or|&)\s*)?|\s+(?:and|or|&)\s+|(\s*[-\u2010-\u2015\u2212]\s*|\s+(?:to|through)\s+))(\d+)(?![\p{L}\p{N}]|\.\d|\s+[\p{Lu}§])/uy;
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

/** Reads the numbers from a place in a text. The first one's words start before it. After "note", only one number is meant. */
function readNumbers(text: string, start: number, at: number, isPlural: boolean): CrossReference[] {
  NUMBER.lastIndex = at;
  const first = NUMBER.exec(text);
  if (!first) return [];
  const found = [{ start, end: NUMBER.lastIndex, footnote: Number(first[1]) }];
  NEXT_NUMBER.lastIndex = NUMBER.lastIndex;
  for (let next; isPlural && (next = NEXT_NUMBER.exec(text)); ) {
    const [, isRange, digits] = next as unknown as [string, string | undefined, string];
    const end = NEXT_NUMBER.lastIndex;
    const footnote = isRange ? endOfRange(found.at(-1)!.footnote, digits) : Number(digits);
    found.push({ start: end - digits.length, end, footnote });
  }
  return found;
}

/** The end of a range can leave out the digits that both numbers share: "112–15" is 112 to 115. */
function endOfRange(first: number, digits: string): number {
  const shared = String(first).slice(0, -digits.length);
  return Number(digits) < first ? Number(shared + digits) : Number(digits);
}
