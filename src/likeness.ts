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

/** The words of a BTL that can tell sources apart, without numbers, abbreviations and the words that many citations have. */
const tellingWords = (btl: string) => (btl.toLowerCase().match(/(?<![\p{L}\p{N}.])\p{L}{3,}(?![\p{L}\p{N}]|\.(?=\s*[^\s]))/gu) ?? []).filter((word) => !COMMON.has(word));
const COMMON = new Set(["see", "also", "but", "accord", "and", "the", "for", "supra", "infra", "note", "notes", "ibid", "idem", "text", "accompanying"]);

/** The same for only the words that can tell sources apart. It is 0 when there are none. */
export const sourceLikeness = (a: string, b: string) => btlLikeness(tellingWords(a).join(" "), tellingWords(b).join(" "));

/** Whether a BTL has nearly everything that it cited before. One word can be a signal, and a number a page. */
export function stillCites(before: string, now: string): boolean {
  const left = wordsOf(now);
  const lost = wordsOf(numberless(before)).filter((word) => {
    const at = left.indexOf(word);
    if (at >= 0) left.splice(at, 1);
    return at < 0 && /\p{L}/u.test(word);
  });
  return lost.length < 2 && btlLikeness(before, now) >= 0.5;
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
