import { isAbbreviation } from "./abbreviations";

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
  const sentences = findSentences(paragraph, marks);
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

// Punctuation, any closing quotes or brackets, then what could start a sentence, such as "The", "42", "§ 5" or "eBay".
const POSSIBLE_END = /[.?!](?:["'”’)\]]|\s”)*(\s*)(?=["'“‘([]*(?:\p{Ll}?\p{Lu}|[\d§$£€]))/gu;

/**
 * Splits a paragraph into sentences. The rules can't be certain, so when in doubt they keep the longer sentence: an
 * extra sentence is easy to see, but missing words are not.
 */
function findSentences(paragraph: string, marks: number[]): Range[] {
  const keptWhole = [...findEnclosed(paragraph), ...findCitations(paragraph)];
  const sentences: Range[] = [];
  let start = 0;
  for (const match of paragraph.matchAll(POSSIBLE_END)) {
    const end = match.index + match[0].length;
    const textEnd = end - match[1]!.length;
    // Without a space, a footnote mark has to be there instead.
    if (textEnd === end && !marks.includes(end)) continue;
    if (keptWhole.some((range) => range.start < textEnd && textEnd < range.end)) continue;
    if (continues(paragraph, match.index, textEnd, end)) continue;
    sentences.push({ start, end });
    start = end;
  }
  return [...sentences, { start, end: paragraph.length }];
}

/** "“Why?” Judge Doe asked" is one sentence. */
const SPEAKER =
  /^(?:\p{Lu}[\p{L}.'’-]*\s+){1,4}(?:asks?|asked|says?|said|writes?|wrote|replie[sd]|answer(?:s|ed)|argue[sd]|wonder(?:s|ed)|exclaim(?:s|ed))(?!\p{L})/u;

/** Whether a question is part of a title, as in "Who Owns the Lamps? The Case for Oil", because every main word is capitalized. */
function isInTitle(before: string, after: string): boolean {
  const mainWords = (text: string) =>
    (text.match(/[\p{L}\p{M}'’-]+/gu) ?? []).filter((word) => !/^(?:an?|the|and|or|of|in|on|to|for|by|with|from|as|at)$/i.test(word));
  const words = [...mainWords(before).slice(-3), ...mainWords(after.slice(0, 80)).slice(0, 1)];
  return words.length === 4 && words.every((word) => /^\p{Lu}/u.test(word));
}

/** Whether the sentence goes on after this punctuation. */
function continues(paragraph: string, at: number, textEnd: number, next: number): boolean {
  const before = paragraph.slice(0, at);
  const after = paragraph.slice(next).replace(/^["'“‘([]+/, "");
  const quoteEnds = /["'”’]/.test(paragraph.slice(at, textEnd));
  if (paragraph[at] !== ".") {
    return quoteEnds ? SPEAKER.test(after) : /^(?:Inc|Co|Corp|Ltd)\./.test(after) || isInTitle(before, after);
  }
  // Three dots stand for words left out. A fourth is the period that ends the sentence, and so is a closing quote.
  const dots = /(?:\.\s?)+$/.exec(before + ".")![0].replace(/\s/g, "").length;
  if (dots > 1) return dots === 3 && (!quoteEnds || SPEAKER.test(after));
  return isAbbreviation(before, after);
}

const CLOSED_BY: Record<string, string> = { "(": ")", "[": "]", "“": "”", "‘": "’" };

/** Finds what is inside each complete pair of brackets or quotation marks, up to and including the closing one. */
function findEnclosed(paragraph: string): Range[] {
  const enclosed: Range[] = [];
  let open: { closing: string; start: number }[] = [];
  for (const { 0: character, index } of paragraph.matchAll(/[()[\]“”‘’"]/g)) {
    const opensHere = index === 0 || /[\s([“‘—–]/.test(paragraph[index - 1]!);
    const isApostrophe = character === "’" && /^\p{L}/u.test(paragraph.slice(index + 1));
    const isYear = character === "‘" && /^\d/.test(paragraph.slice(index + 1)); // Word turns '90s into ‘90s.
    const at = isApostrophe ? -1 : open.map(({ closing }) => closing).lastIndexOf(character);
    if (at >= 0) {
      enclosed.push({ start: open[at]!.start, end: index + 1 });
      open = open.slice(0, at);
    } else if (character === '"' ? opensHere : CLOSED_BY[character] && !isYear) {
      open.push({ closing: CLOSED_BY[character] ?? '"', start: index });
    }
  }
  return enclosed;
}

/** A volume, a reporter or journal, then a page, as in "12 Harv. L. Rev. 34", whether or not the name is a known one. */
const CITATION = /(?<![\p{L}\p{N}])\d+\s+(?:\p{Lu}[\p{L}'’.]*\.\s*|&\s+){1,7}\d/gu;

function findCitations(paragraph: string): Range[] {
  return Array.from(paragraph.matchAll(CITATION), ({ 0: text, index }) => ({ start: index, end: index + text.length }));
}
