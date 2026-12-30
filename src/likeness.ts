import { findCrossReferences } from "./cross-references";
import { FIRST_SIGNAL, SIGNAL } from "./sources";

const wordsOf = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];

export const wordCount = (text: string) => wordsOf(text).length;

/** A text without the numbers of the footnotes it refers to. Those change when a footnote is added somewhere else. */
export function numberless(text: string): string {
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
  return sharedWords(wordsOf(numberless(a)), wordsOf(numberless(b)));
}

/** How many of two texts' telling words are the same, from 0 to 1, in any order. Two sentences can have a form in common and little else. */
export const tellingLikeness = (a: string, b: string) => sharedWords(tellingWords(a), tellingWords(b));

function sharedWords(some: string[], others: string[]): number {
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
 * The page in a source, in "Doe, supra note 1, at 5", "34 Inv. Rep. 5, 7", "Doe (n 1) 5" or "Doe, Lamps (Lamp Press 1801) 5". No other
 * number counts as one, because it can be all that tells two sources apart: "Lamp Act § 5", "Lamp Report 5 (1801)", or the first
 * page of a case.
 */
const NUMBERS = "\\d+(?:[–-]\\d+)?";
const AFTER_FIRST_PAGE = `(?<![\\p{L}\\p{N}.])\\d+\\s(?:(?:[\\p{Lu}&]|\\d+\\p{Ll})[^\\s,;()§]*\\s)+(?:${NUMBERS},\\s)+`;
const PAGE = new RegExp(`(?<=(?<!\\p{L})at\\s|#,\\s|#\\)\\s|\\(\\p{Lu}[^()]*\\d\\)\\s|${AFTER_FIRST_PAGE})(?!(?:1[5-9]|20)\\d\\d(?!\\d))${NUMBERS}(?=[.;,](?:\\s|$)|\\s\\(|$)`, "gu");

/** A BTL without its pages and the numbers of the footnotes it refers to. */
export const withoutPages = (btl: string) => numberless(btl).replace(PAGE, "#");

/** What an author can add at the end to explain a citation, such as "(holding that lamps are goods)" or "(emphasis added)". */
const EXPLANATION =
  /\s+\((?:(?:holding|finding|quoting|citing|discussing|arguing|explaining|noting|describing|stating|observing|concluding|rejecting|collecting|reporting|emphasizing|suggesting|applying|interpreting|recognizing|upholding|analyzing|examining|summarizing|comparing|criticizing|providing|requiring|defining|listing|showing|asserting|claiming|declining|dismissing|affirming|reversing|vacating|remanding|overruling|adopting|extending|limiting|distinguishing|detailing|documenting|reviewing|surveying|tracing|calling|allowing|permitting|prohibiting|barring|granting|denying|striking|outlining|highlighting|identifying|acknowledging|reasoning|ruling|deciding|declaring|recounting|mentioning|proposing|recommending|advocating|defending|questioning|warning)|emphasis|citations?|alterations?|internal|footnotes?|on\s+file|per\s+curiam|en\s+banc)(?!\p{L})(?:[^()]|\([^()]*\))*\)$/u;

/** A citation without the explanations at its end. */
export function withoutExplanation(citation: string): string {
  const left = citation.replace(EXPLANATION, "");
  return left === citation ? citation : withoutExplanation(left);
}

/** Where a citation can start or end: at a semicolon, at either end of the BTL, or at a sentence that starts with a signal. */
const STARTS = new RegExp(`(?:^|;\\s+)(?:${SIGNAL})?$|\\.\\s+${SIGNAL}$`, "iu");
const ENDS = new RegExp(`^(?:\\.?\\s*$|\\.?;|\\.\\s+${SIGNAL})`, "iu");

/**
 * Whether a BTL still has each citation that it had before, word for word, whatever was added between them. The numbers of the
 * footnotes it refers to don't count. A word or number inside a citation can mean another source: "Rule 4" isn't "Rule 4.1", and
 * "Lamp Act § 5" isn't "Oil Lamp Act § 5".
 */
export function stillCites(before: string, now: string): boolean {
  const text = numberless(now);
  const hasWhole = (citation: string) => {
    for (let at = text.indexOf(citation); at >= 0; at = text.indexOf(citation, at + 1)) {
      if (STARTS.test(text.slice(0, at)) && ENDS.test(text.slice(at + citation.length))) return true;
    }
    return false;
  };
  const citations = numberless(before).split(";").map((part) => part.trim().replace(FIRST_SIGNAL, "").replace(/\.$/, ""));
  return citations.every((citation) => citation === "" || hasWhole(citation));
}

/** Whether two BTLs have the same citations, in any order. The words and numbers inside each one must be in the same order: "Rule 4.1" isn't "Rule 1.4". */
export function citesSame(a: string, b: string): boolean {
  const [some, others] = [a, b].map((btl) => numberless(btl).split(";").map((part) => wordsOf(part.trim().replace(FIRST_SIGNAL, "")).join(" ")).sort().join(";"));
  return some === others;
}

/** Words that any sentence can have. */
export const COMMON_WORDS = new Set("a an and any are as at be been but by for from had has have if in into is it its may no not of on or so such than that the their these this those to under was were which who will with would".split(" "));

const tellingWords = (text: string) => wordsOf(numberless(text)).filter((word) => !COMMON_WORDS.has(word));

/** How many telling words of a sentence each of two others has that the other one doesn't. The form that all three share says nothing. */
export function wordsOnlyIn(sentence: string, one: string, another: string): [one: number, another: number] {
  const count = (text: string) => {
    const counts = new Map<string, number>();
    for (const word of tellingWords(text)) counts.set(word, (counts.get(word) ?? 0) + 1);
    return counts;
  };
  const [own, inOne, inAnother] = [count(sentence), count(one), count(another)];
  let [onlyOne, onlyAnother] = [0, 0];
  for (const [word, times] of own) {
    const difference = Math.min(times, inOne.get(word) ?? 0) - Math.min(times, inAnother.get(word) ?? 0);
    onlyOne += Math.max(0, difference);
    onlyAnother += Math.max(0, -difference);
  }
  return [onlyOne, onlyAnother];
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
