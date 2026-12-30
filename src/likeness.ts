import { findCrossReferences } from "./cross-references";

const wordsOf = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];

export const wordCount = (text: string) => wordsOf(text).length;

/** A text without the numbers of the footnotes it refers to. Those change when a footnote is added somewhere else. */
function numberless(text: string): string {
  let at = 0;
  let left = "";
  for (const { start, end } of findCrossReferences(text)) {
    left += text.slice(at, start) + text.slice(start, end).replace(/\d+/g, "#");
    at = end;
  }
  return left + text.slice(at);
}

/** How much of two BTLs is the same, from 0 to 1. The order doesn't count, because sources can change places. */
export function btlLikeness(a: string, b: string): number {
  const [some, others] = [a, b].map((text) => wordsOf(numberless(text))) as [string[], string[]];
  const left = new Map<string, number>();
  for (const word of others) left.set(word, (left.get(word) ?? 0) + 1);
  let shared = 0;
  for (const word of some) {
    const count = left.get(word) ?? 0;
    if (count > 0) shared++;
    left.set(word, count - 1);
  }
  return share(shared, some.length + others.length);
}

/**
 * The page in a source, in "Doe, supra note 1, at 5", "34 Inv. Rep. 5, 7" or "Doe (n 1) 5". No other number counts as one, because it
 * can be all that tells two sources apart: "Lamp Act § 5", "Lamp Report 5 (1801)", or the first page of a case.
 */
const PAGE = /(?<=\bat\s|[\d#][,)]\s)(?!(?:1[5-9]|20)\d\d(?!\d))\d+(?:[–-]\d+)?(?=[.;,](?:\s|$)|\s\(|$)/g;

/** A BTL without its pages and the numbers of the footnotes it refers to. */
export const withoutPages = (btl: string) => numberless(btl).replace(PAGE, "#");

/**
 * Whether a BTL still has every word and number that it had before, whatever was added. The numbers of
 * the footnotes it refers to don't count. Nothing less is certain: a name or a
 * number can be all that tells two sources apart.
 */
export function stillCites(before: string, now: string): boolean {
  const left = wordsOf(numberless(now));
  return wordsOf(numberless(before)).every((word) => {
    const at = left.indexOf(word);
    if (at >= 0) left.splice(at, 1);
    return at >= 0;
  });
}

/** How much of two sentences is the same, from 0 to 1. Only words in the same order count. */
export function sentenceLikeness(a: string, b: string): number {
  const [some, others] = [a, b].map((text) => wordsOf(numberless(text))) as [string[], string[]];
  // The longest list of words that both have in the same order.
  let row = others.map(() => 0);
  for (const word of some) {
    const next: number[] = [];
    others.forEach((other, i) => next.push(word === other ? (row[i - 1] ?? 0) + 1 : Math.max(row[i]!, next[i - 1] ?? 0)));
    row = next;
  }
  return share(row.at(-1) ?? 0, some.length + others.length);
}

const share = (shared: number, total: number) => (total === 0 ? 0 : (2 * shared) / total);
