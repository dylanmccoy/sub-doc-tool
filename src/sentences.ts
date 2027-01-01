import { isAbbreviation } from "./abbreviations";

/** Part of a paragraph, as offsets into its text. */
export interface Span {
  start: number;
  end: number;
}

/** The article text one footnote is attached to. */
export interface AttachedText {
  /** The part of the sentence after the previous footnote, if there is one. */
  atl: Span;
  fullSentence: Span;
}

// Punctuation right after a mark closes the words before it. A quote with a letter after it opens or shortens a word.
const CLOSING = /(?:[.,;:?!…)\]”»]|['"’](?![\p{L}\p{N}]))*/uy;

function skipClosing(paragraph: string, mark: number): number {
  CLOSING.lastIndex = mark;
  return mark + CLOSING.exec(paragraph)![0].length;
}

const trimSpan = (paragraph: string, { start, end }: Span): Span => {
  const text = paragraph.slice(start, end);
  const from = start + text.length - text.trimStart().length;
  return { start: from, end: Math.max(from, start + text.trimEnd().length) };
};

/** Finds what each footnote mark in a paragraph is attached to. The marks are offsets into its text, in order. */
export function attachedText(paragraph: string, marks: number[]): AttachedText[] {
  const sentences = findSentences(paragraph, marks);
  let previous: { atl: Span; end: number; sentence: Span } | undefined;
  return marks.map((mark) => {
    // A mark after "end. " still belongs to the sentence before it.
    const last = Math.max(0, paragraph.slice(0, mark).trimEnd().length - 1);
    const sentence = sentences.find(({ end }) => end > last) ?? sentences.at(-1)!;
    const start = Math.max(sentence.start, previous?.end ?? 0);
    const end = Math.max(start, skipClosing(paragraph, mark));
    let atl = trimSpan(paragraph, { start, end });
    // Marks with no words between them cover the same words.
    if (previous?.sentence === sentence && !/[\p{L}\p{N}]/u.test(paragraph.slice(atl.start, atl.end))) atl = previous.atl;
    previous = { atl, end, sentence };
    return { atl, fullSentence: trimSpan(paragraph, sentence) };
  });
}

// Punctuation, any closing quotes or brackets, then what could start a sentence, such as "The", "42", "§ 5" or "eBay".
const POSSIBLE_END = /[.?!](?:["'”’)\]]|\s”)*(\s*)(?=["'“‘([]*(?:\p{Ll}?\p{Lu}|[\d§$£€]))/gu;

/**
 * Splits a paragraph into sentences. The rules can't be certain, so when in doubt they keep the longer sentence: an
 * extra sentence is easy to see, but missing words are not.
 */
export function findSentences(paragraph: string, marks: number[]): Span[] {
  const keptWhole = [...findEnclosed(paragraph), ...findCitations(paragraph)];
  const sentences: Span[] = [];
  let start = 0;
  for (const match of paragraph.matchAll(POSSIBLE_END)) {
    const end = match.index + match[0].length;
    const textEnd = end - match[1]!.length;
    // Without a space, a footnote mark has to be there instead.
    if (textEnd === end && !marks.includes(end)) continue;
    if (keptWhole.some((range) => range.start < textEnd && textEnd < range.end)) continue;
    const following = paragraph.slice(end);
    // A parenthetical about Congress could still belong to the same sentence.
    const newAction = match[0].startsWith(".") && NEW_ACTION.test(following) && EVENT.test(paragraph.slice(start, match.index).trimStart());
    const after = following.replace(/^["'“‘([]+/, "");
    if (!newAction && continues(paragraph.slice(0, match.index), paragraph.slice(match.index, textEnd), after)) continue;
    sentences.push({ start, end });
    start = end;
  }
  return [...sentences, { start, end: paragraph.length }];
}

/** "“Why?” Judge Doe asked" is one sentence. */
const SPEAKER =
  /^(?:\p{Lu}[\p{L}.'’-]*\s+){1,4}(?:asks?|asked|says?|said|writes?|wrote|replie[sd]|answer(?:s|ed)|argue[sd]|wonder(?:s|ed)|exclaim(?:s|ed))(?!\p{L})/u;

// Require a complete thought on both sides. "At 4 p.m. Congress acted" needs its time,
// and "We met at 4 in D.C. Circuit chambers" needs the rest of the name.
const EVENT = new RegExp(
  /^(?:(?:after|before|during)\s+\p{L}+,\s+)?/u.source +
    /(?:I|we|you|he|she|they|Congress|the\s+\p{L}+)\s+/u.source +
    /(?:met|left|arrived|adjourned|reconvened)\s+(?:(?:yesterday|today|tomorrow)\s+)?/.source +
    /(?:at\s+\d{1,2}(?::\d{2})?\s+(?:[ap]\.m|in\s+D\.C)|in\s+D\.C)$/.source,
  "iu",
);
const NEW_ACTION = /^(?:Congress|(?:Judge|Justice)\s+\p{Lu}[\p{L}'’-]+)\s+(?:acted|did|voted|met|adjourned|passed|enacted|amended|repealed|approved|ruled|held|wrote)(?=$|[\s.,!?;:—–…])/u;

/** Whether the sentence goes on after this punctuation, which can include closing quotes and brackets. */
function continues(before: string, punctuation: string, after: string): boolean {
  const quoteEnds = /["'”’]/.test(punctuation);
  if (punctuation[0] !== ".") return quoteEnds ? SPEAKER.test(after) : /^(?:Inc|Co|Corp|Ltd)\./.test(after); // "Glow! Inc."
  // Three dots stand for words left out. A fourth is the period that ends the sentence, and so is a closing quote.
  const dots = /(?:\.\s?)+$/.exec(before + ".")![0].replace(/\s/g, "").length;
  if (dots > 1) return dots === 3 && (!quoteEnds || SPEAKER.test(after));
  return isAbbreviation(before, after);
}

const CLOSED_BY: Record<string, string> = { "(": ")", "[": "]", "“": "”", "‘": "’" };

/** Finds what is inside each complete pair of brackets or quotation marks, up to and including the closing one. */
function findEnclosed(paragraph: string): Span[] {
  const enclosed: Span[] = [];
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

/**
 * A volume, a reporter or journal, then a page, as in "12 Harv. L. Rev. 34", whether or not the name is a known one. Each
 * name is taken whole, because trying every way to divide a long run such as "L.L.L.L." takes too long.
 */
const CITATION = /(?<![\p{L}\p{N}])\d+\s+(?:\p{Lu}[\p{L}'’.]*\.(?![\p{L}'’.])\s*|&\s+){1,7}\d/gu;

function findCitations(paragraph: string): Span[] {
  return Array.from(paragraph.matchAll(CITATION), ({ 0: text, index }) => ({ start: index, end: index + text.length }));
}
