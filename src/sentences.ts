const SENTENCE_END = /[.?!]\s+/g;

/** The sentence that a footnote mark at this offset is attached to. */
export function sentenceAt(paragraph: string, offset: number): string {
  // A mark after "end. " still belongs to the sentence before it.
  const last = Math.max(0, paragraph.slice(0, offset).trimEnd().length - 1);
  let start = 0;
  for (const match of paragraph.matchAll(SENTENCE_END)) {
    const end = match.index + match[0].length;
    if (end > last) return paragraph.slice(start, end).trim();
    start = end;
  }
  return paragraph.slice(start).trim();
}
