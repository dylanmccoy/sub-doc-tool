import type { RecordedFootnote } from "./record";
import { isDone, type SignOff } from "./sign-offs";
import type { SubDocRow } from "./sub-doc-reader";

/** A line of sign-offs that is in the sub doc now. One in a table outside the rows has no row. */
export interface SignOffLine {
  signOff: SignOff;
  row?: SubDocRow;
  /** It is in a table that came with something pasted in the row, so it doesn't count for the row's source. */
  isExtra?: boolean;
}

/** What became of the sign-offs that the tool wrote. The lead's messages and the new sub doc both come from this, so they agree. */
export interface GoneSignOffs {
  /** By source, the lines that are gone from its own row and come back there. */
  restored: Map<string, { signOff: SignOff; isElsewhere: boolean }[]>;
  /** By footnote, the lines that were in rows that people added. */
  added: Map<string, { signOff: SignOff; fate: "gone" | "copyGone" | "unsure" }[]>;
  /** By source, the finished lines of an old part whose row is gone, that are nowhere else. */
  notMoved: Map<string, { signOff: SignOff }[]>;
  /** By source, the finished lines in its own row that the tool didn't write there, and that are in another row now, or were at the start of the round. */
  pasted: Map<string, { signOff: SignOff }[]>;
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

const isOwn = ({ row, isExtra }: SignOffLine, own: SubDocRow | undefined) => row === own && !isExtra;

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
  const sources = footnotes.flatMap((footnote) => footnote.sources.map((source) => ({ source, footnoteId: footnote.id, row: ownRow(source.id) })));
  const left = new Map<string, SignOff[]>();
  for (const { source, row } of sources) if (row) left.set(source.id, writtenIn(source).filter((one) => !claim((line) => isOwn(line, row) && isSameLine(line.signOff, one))));

  /**
   * Nothing shows whose the other rows are but what they say. Lines with a name go first and show it. Nearly every row has
   * lines that nobody filled in, so those only count in the same entry, or in a row that moved with others of the footnote.
   */
  const withoutOwnRow = (footnoteId: string, signOffs: SignOff[]) => ({ id: footnoteId, signOffs, rows: new Set<SubDocRow>() });
  const added = footnotes.map((footnote) => withoutOwnRow(footnote.id, footnote.added?.signOffs ?? []));
  // These get all of their lines again anyway, so rows that people added come before them.
  const rowless = sources.filter(({ row }) => !row).map(({ source, footnoteId }) => withoutOwnRow(footnoteId, writtenIn(source)));
  type Group = (typeof added)[number];
  const claimSame = (groups: Group[], isFor: (one: SignOff) => boolean, places: ((group: Group, line: SignOffLine) => boolean)[]) => {
    for (const group of groups) {
      group.signOffs = group.signOffs.filter((one) => {
        if (!isFor(one)) return true;
        const line = places.map((isPlace) => () => claim((other) => isSameLine(other.signOff, one) && isPlace(group, other))).reduce<SignOffLine | undefined>((found, look) => found ?? look(), undefined);
        if (line?.row && one.name) group.rows.add(line.row);
        return !line;
      });
    }
  };
  const isNamed = ({ name }: SignOff) => name !== "";
  const isBlank = ({ name }: SignOff) => name === "";
  const isInItsRows = ({ rows }: Group, { row }: SignOffLine) => row !== undefined && rows.has(row);
  const isInItsEntry = ({ id }: Group, line: SignOffLine) => isIn(id, line);
  /** Whether a row may have been the own row of a source, before it lost what shows that. */
  const wasOwnRow = ({ row }: SignOffLine) => rowless.some(({ rows }) => row !== undefined && rows.has(row));
  claimSame(added, isNamed, [isInItsRows, isInItsEntry, () => true]);
  claimSame(added, isBlank, [isInItsRows]);
  claimSame(rowless, isNamed, [isInItsRows, isInItsEntry, () => true]);
  claimSame(added, isBlank, [(group, line) => isInItsEntry(group, line) && !wasOwnRow(line)]);
  claimSame(rowless, isBlank, [isInItsRows, isInItsEntry]);

  const isSameJob = (a: SignOff, b: SignOff) => a.round === b.round && a.job === b.job;
  // The sub doc asks people to move what was finished for an old part of the BTL to the footnote's other rows, or they type it there.
  const oldParts = new Set(footnotes.flatMap((footnote) => footnote.sources.flatMap(({ id, oldPart }) => (oldPart ? [id] : []))));
  const isMoved = (one: SignOff, footnoteId: string, row: SubDocRow | undefined) => {
    // While the old row is there, only a line that counts in another one shows that someone moved it.
    const isThere = (line: SignOffLine) => line.row !== undefined && line.row !== row && isIn(footnoteId, line) && !(row && line.isExtra);
    return isDone(one) && (claim((line) => isThere(line) && isSameLine(line.signOff, one)) ?? claim((line) => isThere(line) && isSameJob(line.signOff, one) && line.signOff.name === one.name && isDone(line.signOff))) !== undefined;
  };
  for (const { source, footnoteId, row } of sources) if (row && oldParts.has(source.id)) left.set(source.id, left.get(source.id)!.filter((one) => !isMoved(one, footnoteId, row)));
  const notMoved = sources.flatMap(({ source, row }, i) => {
    if (row || !oldParts.has(source.id)) return [];
    const group = rowless[sources.slice(0, i).filter((one) => !one.row).length]!;
    return [[source.id, group.signOffs.filter((one) => isDone(one) && !isMoved(one, group.id, undefined)).map((signOff) => ({ signOff }))] as const];
  });
  for (const { source, row } of sources) {
    // Someone filled in an unfinished line, took it over, or corrected a finished one. The surest go first.
    for (const isFor of [(a: SignOff, b: SignOff) => a.name === b.name, (a: SignOff) => a.name === "", (a: SignOff) => !isDone(a), (a: SignOff, b: SignOff) => a.date === b.date]) {
      const rest = left.get(source.id) ?? [];
      left.set(source.id, rest.filter((one) => {
        // A finished line that is also in another row was pasted over this one. That is no correction.
        const isPasted = (signOff: SignOff) => isDone(one) && lines.some((other) => other.row !== row && isSameLine(other.signOff, signOff));
        return !claim((line) => isOwn(line, row) && isSameJob(line.signOff, one) && isFor(one, line.signOff) && !isPasted(line.signOff));
      }));
    }
  }
  const ownRows = new Set(sources.flatMap(({ row }) => row ?? []));
  const isInOwnRow = (signOff: SignOff) => lines.some(({ row, isExtra, signOff: other }) => row && !isExtra && ownRows.has(row) && isSameLine(other, signOff));
  for (const one of [...added, ...rowless]) {
    for (const isFor of [(a: SignOff, b: SignOff) => a.name === b.name, (a: SignOff) => a.name === ""]) {
      one.signOffs = one.signOffs.filter((signOff) => isDone(signOff) || !claim((line) => isIn(one.id, line) && (rowless.includes(one) || !wasOwnRow(line)) && isSameJob(line.signOff, signOff) && isFor(signOff, line.signOff) && !isInOwnRow(line.signOff)));
    }
  }

  const isInOtherRow = ({ signOff }: SignOffLine, row: SubDocRow | undefined) => lines.some((other) => other.row !== undefined && other.row !== row && !other.isExtra && isSameLine(other.signOff, signOff));
  const wasDone = footnotes.flatMap(({ sources: all, added: more }) => [...all.map((source) => ({ id: source.id, signOffs: writtenIn(source) })), { id: "", signOffs: more?.signOffs ?? [] }]);
  /** Nobody filled it in this round, if the same one was finished elsewhere before. */
  const wasAnothers = (sourceId: string, { signOff }: SignOffLine) =>
    wasDone.some(({ id, signOffs }) => id !== sourceId && signOffs.some((one) => isSameLine(one, signOff))) && !wasDone.some(({ id, signOffs }) => id === sourceId && signOffs.some((one) => isSameLine(one, signOff)));
  const isForOldPart = (footnoteId: string, { signOff }: SignOffLine) => sources.some((one) => one.footnoteId === footnoteId && oldParts.has(one.source.id) && writtenIn(one.source).some((line) => isSameLine(line, signOff)));
  const pasted = sources.map(({ source, footnoteId, row }) => [source.id, lines.filter((line) => row && isOwn(line, row) && isDone(line.signOff) && !isForOldPart(footnoteId, line) && (wasAnothers(source.id, line) || (isInOtherRow(line, row) && unclaimed.has(line))))] as const);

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
    notMoved: new Map(notMoved),
    pasted: new Map(pasted),
    restored: new Map(sources.flatMap(({ source, footnoteId, row }) => (row ? [[source.id, left.get(source.id)!.map((signOff) => ({ signOff, isElsewhere: canBe(signOff, footnoteId) }))]] : []))),
    added: new Map(added.map(({ id, signOffs }) => [id, signOffs.map((signOff) => ({ signOff, fate: fateOf(signOff, id) }))])),
  };
}
