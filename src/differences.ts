import { append, pieces, sameFormat, withoutColors, type Format, type FormattedText } from "./formatted-text";

/** Match whole words, punctuation and spaces. Offsets, like the draft's, count UTF-16 code units. */
const tokens = (text: string) => Array.from(text.matchAll(/[\p{L}\p{N}\p{M}_]+|\s+|./gu), ({ 0: word, index }) => ({ word, index }));
type Token = ReturnType<typeof tokens>[number];

/** The longest common subsequence, with a limit on the space and time spent on a long citation. */
function align(a: Token[], b: Token[], match: (left: Token, right: Token) => void) {
  let i = 0, j = 0, endA = a.length, endB = b.length;
  while (i < endA && j < endB && a[i]!.word === b[j]!.word) match(a[i++]!, b[j++]!);
  while (i < endA && j < endB && a[endA - 1]!.word === b[endB - 1]!.word) match(a[--endA]!, b[--endB]!);
  // If the middle is too long, leave the whole of it marked.
  if (i === endA || j === endB || (endA - i) * (endB - j) > 1_000_000) return;
  const width = endB - j + 1;
  const lengths = new Uint32Array((endA - i + 1) * width);
  const at = (x: number, y: number) => (endA - x) * width + endB - y;
  for (let x = endA - 1; x >= i; x--) {
    for (let y = endB - 1; y >= j; y--) {
      lengths[at(x, y)] = a[x]!.word === b[y]!.word
        ? 1 + lengths[at(x + 1, y + 1)]!
        : Math.max(lengths[at(x + 1, y)]!, lengths[at(x, y + 1)]!);
    }
  }
  while (i < endA && j < endB) {
    if (a[i]!.word === b[j]!.word) match(a[i++]!, b[j++]!);
    else if (lengths[at(i + 1, j)]! >= lengths[at(i, j + 1)]!) i++;
    else j++;
  }
}

/** Aligned text and offsets in two drafts, using the same bounded comparison as the Word shading. */
export function alignWords(before: string, now: string, match: (left: Token, right: Token) => void) {
  align(tokens(before), tokens(now), match);
}

function formatsOf({ text, formats }: FormattedText) {
  const at = new Array<Format>(text.length).fill({});
  for (const { start, end, format } of formats) at.fill(format, start, end);
  return at;
}

/** Only the displayed copies have shading. The draft, its comment offsets and people's own marks stay intact. */
export function differences(previous: FormattedText, current: FormattedText, hasColorHistory: boolean) {
  const [before, after] = [formatsOf(previous), formatsOf(hasColorHistory ? current : withoutColors(current))];
  const old = new Uint8Array(previous.text.length).fill(1);
  const now = new Uint8Array(current.text.length).fill(1);
  const [left, right] = [tokens(previous.text), tokens(current.text)];
  align(left, right, (a, b) => {
    for (let i = 0; i < a.word.length; i++) {
      if (sameFormat(before[a.index + i]!, after[b.index + i]!)) old[a.index + i] = now[b.index + i] = 0;
    }
  });
  return { previous: shade(previous, left, old, "PreviousText"), current: shade(current, right, now, "CurrentText") };
}

function shade(content: FormattedText, words: Token[], changed: Uint8Array, difference: "PreviousText" | "CurrentText"): FormattedText {
  // A paragraph break has no run in Word. Show a changed break on its first visible word.
  words.forEach(({ index, word }, i) => {
    const next = words[i + 1];
    if (next && word.includes("\n") && changed.subarray(index, next.index).includes(1)) changed.fill(1, next.index, next.index + next.word.length);
  });
  const result: FormattedText = { text: "", formats: [] };
  for (const { text, format } of pieces(content)) {
    let start = 0;
    while (start < text.length) {
      const marked = changed[result.text.length];
      let end = start + 1;
      while (end < text.length && changed[result.text.length + end - start] === marked) end++;
      append(result, text.slice(start, end), marked ? { ...format, difference } : format);
      start = end;
    }
  }
  return result;
}
