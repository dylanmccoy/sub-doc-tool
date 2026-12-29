/**
 * Works out every label and sign-off from the two drafts and the spec's rules, given only which footnotes and sources
 * match. An answer key that disagrees with its own drafts is wrong.
 */
import type { AnswerKey, Label } from "./answer-key";
import { readFootnotes, textOf, trim, type Char } from "./read-draft-text";

export interface Derived {
  number: number;
  label: Label;
  needsNewSignOffs: boolean[];
}

/** What one footnote says, taken from the Word file. */
interface Reading {
  sentence: Char[];
  atl: string;
  btl: Char[];
}

/**
 * Reads each footnote's sentence, ATL and BTL. Only the extent of each sentence has to be supplied, because where a
 * sentence ends can't be read from the file.
 */
export function readAll(docx: Uint8Array, sentences: string[]): Reading[] {
  let atl = "";
  return readFootnotes(docx).map(({ paragraph, offset, previousOffset, btl }, i) => {
    const text = textOf(paragraph);
    // The last place where the sentence occurs at or before the mark.
    const start = text.lastIndexOf(sentences[i]!, offset);
    if (start < 0) throw new Error(`Footnote ${i + 1} isn't attached to its sentence`);
    const covered = text.slice(Math.max(start, previousOffset), offset).trim();
    if (/[\p{L}\p{N}]/u.test(covered)) atl = covered;
    return { sentence: trim(paragraph.slice(start, start + sentences[i]!.length)), atl, btl };
  });
}

const CROSS_REFERENCE = /(?<![\p{L}\p{N}])(?:notes?|n)\s+(\d+(?:[-–]\d+)?(?:, \d+(?:[-–]\d+)?)*)/gu;

/** The text with each cross-reference's number taken out, and those numbers. */
function withoutNumbers(chars: Char[]): { chars: Char[]; numbers: number[] } {
  const kept: Char[] = [];
  const numbers: number[] = [];
  let end = 0;
  for (const match of textOf(chars).matchAll(CROSS_REFERENCE)) {
    const listStart = match.index + match[0].length - match[1]!.length;
    for (const digits of match[1]!.matchAll(/\d+/g)) {
      const at = listStart + digits.index;
      kept.push(...chars.slice(end, at), { text: "#", format: chars[at]!.format });
      numbers.push(Number(digits[0]));
      end = at + digits[0].length;
    }
  }
  return { chars: [...kept, ...chars.slice(end)], numbers };
}

const plain = (text: string): Char[] => Array.from(text, (character) => ({ text: character, format: "" }));
const refersToPreviousFootnote = (text: string) => /^(?:see (?:also )?)?(?:id\.|ibid)/i.test(text);
/** The ";" or "." after a source depends on its place, so it isn't part of the source's wording. */
const withoutEnding = (text: string) => text.replace(/[;.]$/, "");
const sameFormat = (a: Char[], b: Char[]) => a.length === b.length && a.every((c, i) => c.format === b[i]!.format);

export function deriveAnswers(key: AnswerKey, round1: Reading[], round2: Reading[]): Derived[] {
  const matches = (now: number, before: number) => key.round2.footnotes[now - 1]?.previous.includes(before) ?? false;
  const sameTargets = (now: number[], before: number[]) => now.every((number, i) => matches(number, before[i]!));
  const sameWords = (now: Char[], before: Char[]) => {
    const [a, b] = [withoutNumbers(now), withoutNumbers(before)];
    return textOf(a.chars) === textOf(b.chars) && sameTargets(a.numbers, b.numbers);
  };
  const sameAttachedText = (now: Reading, before: Reading) =>
    textOf(now.sentence) === textOf(before.sentence) && now.atl === before.atl;
  const samePredecessor = (text: string, now: number, before: number) =>
    !refersToPreviousFootnote(text) || (now === 1 && before === 1) || matches(now - 1, before - 1);

  return key.round2.footnotes.map(({ number, previous, sources }) => {
    const now = round2[number - 1]!;
    const label = (): Label => {
      if (previous.length === 0) return "New";
      const old = previous[0]!;
      const before = round1[old - 1]!;
      const sameWording =
        previous.length === 1 &&
        sameAttachedText(now, before) &&
        sameWords(now.btl, before.btl) &&
        samePredecessor(textOf(now.btl), number, old);
      if (!sameWording) return "Changed";
      const [a, b] = [withoutNumbers(now.btl), withoutNumbers(before.btl)];
      const onlyWordingSame =
        !sameFormat(now.sentence, before.sentence) || !sameFormat(a.chars, b.chars) || a.numbers.join() !== b.numbers.join();
      if (onlyWordingSame) return "Minor";
      return number === old ? "Unchanged" : "Renumbered";
    };
    return {
      number,
      label: label(),
      needsNewSignOffs: sources.map(({ text, previous: source }) => {
        if (!source) return true;
        const before = round1[source.footnote - 1]!;
        const oldText = key.round1.footnotes[source.footnote - 1]!.sources[source.source - 1]!;
        return !(
          sameAttachedText(now, before) &&
          sameWords(plain(withoutEnding(text)), plain(withoutEnding(oldText))) &&
          samePredecessor(text, number, source.footnote)
        );
      }),
    };
  });
}

/** The cross-reference numbers in a footnote's text. */
export const crossReferences = (text: string) => withoutNumbers(plain(text)).numbers;
export { withoutEnding };
