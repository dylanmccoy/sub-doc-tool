/** Counts where the sourcing of each old source goes, against what the drafts really cite. */
import type { FormattedText } from "../../src/formatted-text";
import { compare } from "../../src/comparer";
import type { Footnote } from "../../src/draft-reader";
import type { AnswerKey, Footnote as KeyFootnote } from "../known-answer/answer-key";
import type { CitedAt } from "./random-drafts";

/** Two drafts, with what each footnote of them really cites. */
export interface AnsweredPair {
  before: Footnote[];
  now: Footnote[];
  /** For each footnote of the second draft: which ones it can be matched to, and what was done to it. */
  truth: { previous: number | number[] | undefined; edit: string }[];
  cited: { before: CitedAt[][]; now: CitedAt[][] };
}

/** The same for an answer key. Sources that it calls the same have the same number. */
export function fromKey(before: Footnote[], now: Footnote[], { round1, round2 }: AnswerKey): AnsweredPair {
  let last = 0;
  const numbers = new Map<string, number>();
  const read = ({ sources }: Pick<KeyFootnote, "sources">, numberOf: (i: number) => number) => {
    let start = 0;
    return sources.map((text, i): CitedAt => {
      const cited = { start, end: start + text.length, source: numberOf(i) };
      start = cited.end + 1;
      return cited;
    });
  };
  const old = round1.footnotes.map((one) => read(one, (i) => (numbers.set(`${one.number}.${i + 1}`, ++last), last)));
  const current = round2.footnotes.map((one) => {
    const places = one.sources.map(({ previous }) => previous && `${previous.footnote}.${previous.source}`);
    return read({ sources: one.sources.map(({ text }) => text) }, (i) => numbers.get(places[i] ?? "") ?? ++last);
  });
  return {
    before,
    now,
    truth: round2.footnotes.map(({ previous, change }) => ({ previous: previous.map((number) => before.findIndex((one) => one.number === number)), edit: change })),
    cited: { before: old, now: current },
  };
}

/** The works that a footnote cites in any way, also inside the brackets of another source. */
export const everyWorkIn = (cited: CitedAt[]) => new Set(cited.flatMap(({ source, quoted }) => (quoted === undefined ? [source] : [source, quoted])));

/** The works that each row of a footnote cites. */
export function worksIn(rows: Pick<FormattedText, "text">[], cited: CitedAt[]): Set<number>[] {
  let at = 0;
  return rows.map(({ text }) => {
    const [from, to] = [at, (at += text.length)];
    return new Set(cited.filter(({ start, end }) => start < to && from < end).map(({ source }) => source));
  });
}

export interface Placed {
  /** Proof that is beside a source it isn't for, or that is called "no longer cited" though it is. */
  wrong: string[];
  /** By the edit, how many old rows of edited BTLs were in a footnote that was matched, and what became of them. */
  counts: Record<string, { all: number; matched: number; removed: number; toPlace: number; couldBePlaced: number }>;
}

export function countPlaced(pairs: Iterable<[name: string, pair: AnsweredPair]>): Placed {
  const placed: Placed = { wrong: [], counts: {} };
  for (const [name, { before, now, truth, cited }] of pairs) {
    compare(before, now, 1).footnotes.forEach(({ previous, citesAnother, sources: found }, n) => {
      if (previous === undefined || ![truth[n]!.previous].flat().includes(previous) || (before[previous]!.btl === now[n]!.btl && !citesAnother)) return;
      const count = (placed.counts[truth[n]!.edit] ??= { all: 0, matched: 0, removed: 0, toPlace: 0, couldBePlaced: 0 });
      const { sources, removed } = found!;
      const works = worksIn(sources, cited.now[n]!);
      const at = (i: number) => `${name}, FN ${n + 1}, old part ${i + 1}: ${before[previous]!.btl} > ${now[n]!.btl}`;
      worksIn(before[previous]!.sources, cited.before[previous]!).forEach((old, i) => {
        count.all++;
        const row = sources.findIndex((source) => source.previous === i);
        const isIn = (some: Set<number>) => [...old].every((work) => some.has(work));
        if (row >= 0) {
          count.matched++;
          if (!isIn(works[row]!)) placed.wrong.push(at(i));
        } else if (removed.has(i)) {
          count.removed++;
          const still = everyWorkIn(cited.now[n]!);
          if ([...old].some((work) => still.has(work))) placed.wrong.push(`${at(i)} (called removed)`);
        } else {
          count.toPlace++;
          if (works.some(isIn)) count.couldBePlaced++;
        }
      });
    });
  }
  return placed;
}
