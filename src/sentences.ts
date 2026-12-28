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

/** The sentence that a footnote mark at this offset is attached to. */
export function sentenceAt(paragraph: string, offset: number): string {
  // A mark after "end. " still belongs to the sentence before it.
  const last = Math.max(0, paragraph.slice(0, offset).trimEnd().length - 1);
  let start = 0;
  for (const match of paragraph.matchAll(POSSIBLE_END)) {
    if (match[1] === "." && endsInAbbreviation(paragraph.slice(0, match.index))) continue;
    const end = match.index + match[0].length;
    if (end > last) return paragraph.slice(start, end).trim();
    start = end;
  }
  return paragraph.slice(start).trim();
}
