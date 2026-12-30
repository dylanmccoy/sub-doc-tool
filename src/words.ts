/** Whether a place in a text is inside a word or a number, such as in "1|7", "7|.5" or "don|’t". */
export function isInWord(text: string, at: number): boolean {
  const [before, after] = [text.slice(Math.max(at - 2, 0), at), text.slice(at, at + 2)];
  return (
    (/[\p{L}\p{N}_]$/u.test(before) && /^[\p{L}\p{N}_]/u.test(after)) ||
    (/\p{N}$/u.test(before) && /^[.,:/–-]\p{N}/u.test(after)) ||
    (/\p{N}[.,:/–-]$/u.test(before) && /^\p{N}/u.test(after)) ||
    (/\p{L}$/u.test(before) && /^['’-]\p{L}/u.test(after)) ||
    (/\p{L}['’-]$/u.test(before) && /^\p{L}/u.test(after))
  );
}

/** Finds words in a text where they aren't part of longer ones, or gives -1. */
export function findWords(text: string, words: string, from = 0): number {
  for (let at = text.indexOf(words, from); at >= 0; at = text.indexOf(words, at + 1)) {
    if (!isInWord(text, at) && !isInWord(text, at + words.length)) return at;
  }
  return -1;
}

interface Word {
  word: string;
  start: number;
  end: number;
}

/** The words of a text, without the "and" and the marks between them, which people leave out when they split a citation. */
export const wordsIn = (text: string): Word[] =>
  Array.from(text.matchAll(/[\p{L}\p{N}]+/gu), ({ 0: word, index }) => ({ word: word.toLowerCase(), start: index, end: index + word.length })).filter(({ word }) => word !== "and");

/** Whether words in a text start or end inside a longer word. */
export const cutsWord = (text: string, start: number, length: number): boolean => isInWord(text, start) || isInWord(text, start + length);
