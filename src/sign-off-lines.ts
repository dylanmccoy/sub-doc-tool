import type { RecordedFootnote } from "./record";
import { isDone, type SignOff } from "./sign-offs";
import type { SubDocRow } from "./sub-doc-reader";

/** A line of sign-offs that is in the sub doc now. One in a table outside the rows has no row. */
export interface SignOffLine {
  signOff: SignOff;
  row?: SubDocRow;
}

/** What became of the sign-offs that the tool wrote. The lead's messages and the new sub doc both come from this, so they agree. */
export interface GoneSignOffs {
  /** By source, the lines that are gone from its own row and come back there. */
  restored: Map<string, { signOff: SignOff; isElsewhere: boolean }[]>;
  /** By footnote, the lines that were in rows that people added. */
  added: Map<string, { signOff: SignOff; fate: "gone" | "copyGone" | "unsure" }[]>;
}

interface Written {
  footnotes: RecordedFootnote[];
  writtenIn: (source: RecordedFootnote["sources"][number]) => SignOff[];
  /** The row that is certainly the source's own, if there is one. */
  ownRow: (sourceId: string) => SubDocRow | undefined;
  /** The footnote whose entry the new sub doc has a row in. */
  entryOf: (row: SubDocRow) => string | undefined;
}

const isSameLine = (a: SignOff, b: SignOff) => a.round === b.round && a.job === b.job && a.name === b.name && a.date === b.date;

/**
 * Looks for every sign-off that the tool wrote in the whole sub doc, because people move and copy rows and tables. Each line
 * there stands for one of them at most, and lines that are still the same come before ones that someone may have changed.
 */
export function findGoneSignOffs(lines: SignOffLine[], { footnotes, writtenIn, ownRow, entryOf }: Written): GoneSignOffs {
  const unclaimed = new Set(lines);
  const claim = (isFor: (line: SignOffLine) => boolean): SignOffLine | undefined => {
    const line = [...unclaimed].find(isFor);
    if (line) unclaimed.delete(line);
    return line;
  };
  const isIn = (footnoteId: string, { row }: SignOffLine) => row !== undefined && entryOf(row) === footnoteId;
  /**
   * Gives the ones that aren't there. Nearly every row has a line that nobody filled in, so in another entry one only counts in
   * a row that moved there with others of these.
   */
  const claimSame = (some: SignOff[], footnoteId: string): SignOff[] => {
    const moved = new Set<SubDocRow>();
    const find = (one: SignOff) => {
      const isSame = (line: SignOffLine) => isSameLine(line.signOff, one);
      const line = claim((other) => isSame(other) && other.row !== undefined && moved.has(other.row)) ?? claim((other) => isSame(other) && isIn(footnoteId, other)) ?? (one.name ? claim(isSame) : undefined);
      if (line?.row && one.name) moved.add(line.row);
      return line;
    };
    const found = new Set([...some.filter(({ name }) => name), ...some.filter(({ name }) => !name)].filter(find));
    return some.filter((one) => !found.has(one));
  };

  const sources = footnotes.flatMap((footnote) => footnote.sources.map((source) => ({ source, footnoteId: footnote.id, row: ownRow(source.id) })));
  const left = new Map<string, SignOff[]>();
  for (const { source, row } of sources) if (row) left.set(source.id, writtenIn(source).filter((one) => !claim((line) => line.row === row && isSameLine(line.signOff, one))));
  // A source without a row of its own gets all of them again, wherever they are now.
  const leftWithoutRow = sources.filter(({ row }) => !row).map(({ source, footnoteId }) => ({ id: footnoteId, signOffs: claimSame(writtenIn(source), footnoteId) }));
  const leftAdded = footnotes.map(({ id, added }) => ({ id, signOffs: claimSame(added?.signOffs ?? [], id) }));

  const isSameJob = (a: SignOff, b: SignOff) => a.round === b.round && a.job === b.job;
  for (const { source, row } of sources) {
    // Someone filled in an unfinished line, took it over, or corrected a finished one. The surest go first.
    for (const isFor of [(a: SignOff, b: SignOff) => a.name === b.name, (a: SignOff) => a.name === "", (a: SignOff) => !isDone(a), (a: SignOff, b: SignOff) => a.date === b.date]) {
      const rest = left.get(source.id) ?? [];
      left.set(source.id, rest.filter((one) => {
        // A finished line that is also in another row was pasted over this one. That is no correction.
        const isPasted = (signOff: SignOff) => isDone(one) && lines.some((other) => other.row !== row && isSameLine(other.signOff, signOff));
        return !claim((line) => line.row === row && isSameJob(line.signOff, one) && isFor(one, line.signOff) && !isPasted(line.signOff));
      }));
    }
  }
  const ownRows = new Set(sources.flatMap(({ row }) => row ?? []));
  const isInOwnRow = (signOff: SignOff) => lines.some(({ row, signOff: other }) => row && ownRows.has(row) && isSameLine(other, signOff));
  for (const one of [...leftWithoutRow, ...leftAdded]) {
    for (const isFor of [(a: SignOff, b: SignOff) => a.name === b.name, (a: SignOff) => a.name === ""]) {
      one.signOffs = one.signOffs.filter((signOff) => isDone(signOff) || !claim((line) => isIn(one.id, line) && isSameJob(line.signOff, signOff) && isFor(signOff, line.signOff) && !isInOwnRow(line.signOff)));
    }
  }

  /** Whether a line that stands for nothing else can be this one, moved or changed. */
  const canBe = (one: SignOff, footnoteId: string) =>
    [...unclaimed].some((line) => isSameJob(line.signOff, one) && (one.name === "" ? isIn(footnoteId, line) || !line.row : line.signOff.name === one.name));
  const canBeChanged = (one: SignOff) => [...unclaimed].some(({ signOff }) => isSameJob(signOff, one) && (!isDone(one) || signOff.name === one.name || signOff.date === one.date));
  /** In another entry, the same person and date are usually other work of that day. */
  const isInAnother = (one: SignOff) => one.name !== "" && lines.some(({ signOff }) => isSameLine(signOff, one));
  const fateOf = (one: SignOff, footnoteId: string) => {
    if (canBeChanged(one)) return "unsure";
    if (lines.some((line) => isIn(footnoteId, line) && isSameLine(line.signOff, one))) return "copyGone";
    return isInAnother(one) ? "unsure" : "gone";
  };
  return {
    restored: new Map(sources.flatMap(({ source, footnoteId, row }) => (row ? [[source.id, left.get(source.id)!.map((signOff) => ({ signOff, isElsewhere: canBe(signOff, footnoteId) }))]] : []))),
    added: new Map(leftAdded.map(({ id, signOffs }) => [id, signOffs.map((signOff) => ({ signOff, fate: fateOf(signOff, id) }))])),
  };
}
