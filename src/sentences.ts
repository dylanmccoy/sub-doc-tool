// Punctuation, any closing quotes or brackets, then a space and what could start a sentence.
const POSSIBLE_END = /([.?!])(["'”’)\]]*)\s+(?=["'“‘([]*[\p{Lu}\d])/gu;

// Simple on purpose. An abbreviation that isn't listed still cuts a sentence short when a capital or number follows.
const ABBREVIATIONS = new Set(
  ("v vs id no nos mr mrs ms dr prof hon jr sr st co corp inc ltd ed eds vol art sec ch cl pt para fig cf see e.g i.e " +
    "etc al supp rev stat cir ct app const amend gen gov sen rep dept univ ass'n int'l l.j u.s.c f.supp " +
    "pub fed reg harv bros civ exec dist comm " +
    "jan feb mar apr jun jul aug sept oct nov dec").split(" "),
);

function endsInAbbreviation(textBeforePeriod: string): boolean {
  const word = /[\p{L}\p{M}.'’]*$/u.exec(textBeforePeriod)![0].replace("’", "'").replace(/^'+/, "");
  // Single letters cover initials and "U.S.".
  return /(^|\.)\p{L}$/u.test(word) || ABBREVIATIONS.has(word.toLowerCase());
}

interface Range {
  start: number;
  end: number;
}

/** The article text one footnote is attached to. */
export interface AttachedText {
  /** The part of the sentence after the previous footnote. */
  atl: string;
  fullSentence: string;
}

// Punctuation right after a mark closes the words before it. A quote with a letter after it opens or shortens a word.
const CLOSING = /(?:[.,;:?!…)\]”»]|['"’](?![\p{L}\p{N}]))*/uy;

function skipClosing(paragraph: string, mark: number): number {
  CLOSING.lastIndex = mark;
  return mark + CLOSING.exec(paragraph)![0].length;
}

/** Finds what each footnote mark in a paragraph is attached to. The marks are offsets into its text, in order. */
export function attachedText(paragraph: string, marks: number[]): AttachedText[] {
  const sentences = findSentences(paragraph);
  let previous: { atl: string; end: number; sentence: Range } | undefined;
  return marks.map((mark) => {
    // A mark after "end. " still belongs to the sentence before it.
    const last = Math.max(0, paragraph.slice(0, mark).trimEnd().length - 1);
    const sentence = sentences.find(({ end }) => end > last) ?? sentences.at(-1)!;
    const start = Math.max(sentence.start, previous?.end ?? 0);
    const end = Math.max(start, skipClosing(paragraph, mark));
    let atl = paragraph.slice(start, end).trim();
    // Marks with no words between them cover the same words.
    if (previous?.sentence === sentence && !/[\p{L}\p{N}]/u.test(atl)) atl = previous.atl;
    previous = { atl, end, sentence };
    return { atl, fullSentence: paragraph.slice(sentence.start, sentence.end).trim() };
  });
}

function findSentences(paragraph: string): Range[] {
  const sentences: Range[] = [];
  let start = 0;
  for (const match of paragraph.matchAll(POSSIBLE_END)) {
    if (match[1] === "." && endsInAbbreviation(paragraph.slice(0, match.index))) continue;
    const end = match.index + match[0].length;
    sentences.push({ start, end });
    start = end;
  }
  return [...sentences, { start, end: paragraph.length }];
}
