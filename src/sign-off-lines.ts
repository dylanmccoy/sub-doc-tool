import { oneSpace } from "./entry";
import { addedSignOffs, type RecordedFootnote } from "./record";
import { isDone, type SignOff } from "./sign-offs";
import type { SubDocRow } from "./sub-doc-reader";
import { findWords } from "./words";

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

const keyOf = ({ round, job, name, date }: SignOff) => JSON.stringify([round, job, name, date]);
const isSameLine = (a: SignOff, b: SignOff) => keyOf(a) === keyOf(b);

/** The lines that people wrote in a row. */
const linesOfRow = ({ otherText, notes, customFields }: SubDocRow) => [...otherText, notes, ...customFields.map(({ text }) => text)].flatMap((text) => text.split("\n")).map(oneSpace);

const isOwn = ({ row, isExtra }: SignOffLine, own: SubDocRow | undefined) => row === own && !isExtra;

/**
 * Looks for every sign-off that the tool wrote in the whole sub doc, because people move and copy rows and tables. Each line
 * there stands for one of them at most, and lines that are still the same come before ones that someone may have changed.
 */
export function findGoneSignOffs(lines: SignOffLine[], { footnotes, writtenIn, ownRow, entryOf }: Written): GoneSignOffs {
  const unclaimed = new Set(lines);
  const rowsByKey = new Map<string, Set<SubDocRow | undefined>>();
  const nonExtraRowsByKey = new Map<string, Set<SubDocRow>>();
  const ownByRowAndKey = new Map<SubDocRow, Map<string, SignOffLine[]>>();
  for (const line of lines) {
    const key = keyOf(line.signOff);
    let rows = rowsByKey.get(key);
    if (!rows) rowsByKey.set(key, (rows = new Set()));
    rows.add(line.row);
    if (line.row && !line.isExtra) {
      let nonExtra = nonExtraRowsByKey.get(key);
      if (!nonExtra) nonExtraRowsByKey.set(key, (nonExtra = new Set()));
      nonExtra.add(line.row);
      let bucket = ownByRowAndKey.get(line.row);
      if (!bucket) ownByRowAndKey.set(line.row, (bucket = new Map()));
      let list = bucket.get(key);
      if (!list) bucket.set(key, (list = []));
      list.push(line);
    }
  }
  const claim = (isFor: (line: SignOffLine) => boolean): SignOffLine | undefined => {
    const line = [...unclaimed].find(isFor);
    if (line) unclaimed.delete(line);
    return line;
  };
  const claimOwnExact = (row: SubDocRow, one: SignOff): SignOffLine | undefined => {
    const list = ownByRowAndKey.get(row)?.get(keyOf(one));
    if (!list) return undefined;
    for (const line of list) {
      if (unclaimed.has(line)) {
        unclaimed.delete(line);
        return line;
      }
    }
    return undefined;
  };
  const isIn = (footnoteId: string, { row }: SignOffLine) => row !== undefined && entryOf(row) === footnoteId;
  const sources = footnotes.flatMap((footnote) => footnote.sources.map((source) => ({ source, footnoteId: footnote.id, row: ownRow(source.id) })));
  const left = new Map<string, SignOff[]>();
  for (const { source, row } of sources) if (row) left.set(source.id, writtenIn(source).filter((one) => !claimOwnExact(row, one)));

  const isNamed = ({ name }: SignOff) => name !== "";
  const isBlank = ({ name }: SignOff) => name === "";
  const isSameJob = (a: SignOff, b: SignOff) => a.round === b.round && a.job === b.job;
  const ownRows = new Set(sources.flatMap(({ row }) => row ?? []));
  const oldParts = new Set(footnotes.flatMap((footnote) => footnote.sources.flatMap(({ id, oldPart }) => (oldPart ? [id] : []))));

  /**
   * Nothing shows whose the other rows are but what they say. Lines with a name go first and show it. Nearly every row has
   * lines that nobody filled in, so those only count in the same entry, or in a row that moved with others of the footnote.
   */
  interface Group {
    /** Of the footnote. */
    id: string;
    source?: RecordedFootnote["sources"][number];
    own?: SubDocRow;
    signOffs: SignOff[];
    rows: Set<SubDocRow>;
  }
  const belowOldParts = footnotes.map(({ id, added: more }): Group => ({ id, signOffs: more?.belowOldParts ?? [], rows: new Set() }));
  const added = [...footnotes.map((footnote): Group => ({ id: footnote.id, signOffs: footnote.added?.signOffs ?? [], rows: new Set() })), ...belowOldParts];
  const rowless = sources.filter(({ row }) => !row).map(({ source, footnoteId }): Group => ({ id: footnoteId, source, signOffs: writtenIn(source), rows: new Set() }));
  // The sub doc asks people to move what was finished for an old part of the BTL to the footnote's other rows, or they type it there.
  const emptied = sources.filter(({ source, row }) => row && oldParts.has(source.id)).map(({ source, footnoteId, row }): Group => ({ id: footnoteId, source, own: row!, signOffs: left.get(source.id)!.filter(isDone), rows: new Set() }));
  const deleted = rowless.filter(({ source }) => oldParts.has(source!.id));
  // These get all of their lines again anyway, so the others come first.
  const renewed = rowless.filter((group) => !deleted.includes(group));

  type IsPlace = (group: Group, line: SignOffLine) => boolean;
  const claimFor = (groups: Group[], isFor: (one: SignOff) => boolean, isPlace: IsPlace, isLine = isSameLine) => {
    for (const group of groups) {
      group.signOffs = group.signOffs.filter((one) => {
        if (!isFor(one)) return true;
        const line = claim((other) => isLine(other.signOff, one) && isInItsRows(group, other)) ?? claim((other) => isLine(other.signOff, one) && isPlace(group, other));
        if (line?.row && one.name) group.rows.add(line.row);
        return !line;
      });
    }
  };
  const isInItsRows: IsPlace = ({ rows }, { row }) => row !== undefined && rows.has(row);
  const isInItsEntry: IsPlace = ({ id }, line) => isIn(id, line);
  const isInAddedRow: IsPlace = (group, line) => isInItsEntry(group, line) && !ownRows.has(line.row!);
  /** While the old row is there, only a line that counts in another one shows that someone moved it. */
  const isPlaced: IsPlace = (group, line) => isInItsEntry(group, line) && line.row !== group.own && !(group.own && line.isExtra);
  /** Someone who places a line usually brings the proof too. */
  const isBesideItsProof: IsPlace = ({ source }, { row }) =>
    row !== undefined && source !== undefined && (row.screenshots.some(({ fingerprint }) => source.screenshots.includes(fingerprint)) || (source.notes ?? []).some((note) => linesOfRow(row).some((line) => findWords(line, note) >= 0)));
  /** Two footnotes can have the same proof, so what is in the entry goes first. */
  const isBesideItsProofInEntry: IsPlace = (group, line) => isInItsEntry(group, line) && isBesideItsProof(group, line);

  const wasFinished = new Set(footnotes.flatMap((one) => [...one.sources.flatMap(writtenIn), ...addedSignOffs(one)]).filter(isDone).map(keyOf));
  /** The lines in sources' own rows that stand for one that wasn't finished before. */
  const finishedNow = new Set<SignOffLine>();
  /** Someone filled in an unfinished line of a row, took it over, or corrected a finished one. The surest go first. */
  const claimChanged = (isAbout: (one: SignOff) => boolean) => {
    for (const { source, row } of sources) {
      const ownLines = lines.filter((line) => isOwn(line, row));
      for (const isFor of [(a: SignOff, b: SignOff) => a.name === b.name, (a: SignOff) => a.name === "", (a: SignOff) => !isDone(a), (a: SignOff, b: SignOff) => a.date === b.date]) {
        const rest = left.get(source.id) ?? [];
        left.set(source.id, rest.filter((one) => {
          if (!isAbout(one)) return true;
          const isElsewhere = ({ signOff }: SignOffLine) => {
            const rows = rowsByKey.get(keyOf(signOff));
            return rows !== undefined && (rows.size > 1 || !rows.has(row));
          };
          // A finished line that is also in another row was pasted over this one. That is no correction.
          const canBeIt = (line: SignOffLine) => unclaimed.has(line) && isSameJob(line.signOff, one) && isFor(one, line.signOff) && !(isDone(one) && isElsewhere(line));
          // Someone can have placed or pasted another row's line next to it.
          const isNew = (line: SignOffLine) => canBeIt(line) && !wasFinished.has(keyOf(line.signOff));
          const line = ownLines.find((other) => isNew(other) && !isElsewhere(other)) ?? ownLines.find(isNew) ?? ownLines.find(canBeIt);
          if (line) {
            unclaimed.delete(line);
            if (!isDone(one)) finishedNow.add(line);
          }
          return !line;
        }));
      }
    }
  };

  // One person often signs many rows on one day, so the same line can stand for any of them. Whoever is nearest to it gets it, over
  // all the rows together: the row that it is in, then one whose proof is beside it, one of the same entry, and at last any other.
  claimChanged((one) => !isDone(one));
  claimFor(emptied, isDone, (group, line) => isPlaced(group, line) && isBesideItsProof(group, line));
  claimFor(deleted, isNamed, isBesideItsProofInEntry);
  claimFor(added, isNamed, isInAddedRow);
  // Nobody empties a row that stays, except to place what was in it. A deleted one can be gone with all that it had.
  claimFor(emptied, isDone, isPlaced);
  // A source can be in another footnote now, and people place what it had there.
  claimFor(deleted, isNamed, isBesideItsProof);
  claimFor(deleted, isNamed, isInItsEntry);
  claimFor(added, isNamed, isInItsEntry);
  claimFor(renewed, isNamed, isInItsEntry);
  /** With another date, such as when someone typed it again. */
  const isTypedAgain = (now: SignOff, one: SignOff) => isSameJob(now, one) && now.name === one.name && isDone(now);
  claimFor([...emptied, ...deleted], isDone, isPlaced, isTypedAgain);
  for (const { source, signOffs } of emptied) left.set(source!.id, left.get(source!.id)!.filter((one) => !isDone(one) || signOffs.includes(one)));
  claimChanged(isDone);
  // These can be for the same round as the lines of the source's own row, so a correction there goes first.
  claimFor(belowOldParts, isDone, (group, line) => isPlaced(group, line) && !line.isExtra, isTypedAgain);
  // Someone can place one over a line that was still blank.
  for (const group of belowOldParts) {
    group.signOffs = group.signOffs.filter((one) => {
      const line = [...finishedNow].find((other) => isInItsEntry(group, other) && isSameLine(other.signOff, one));
      return !(line && finishedNow.delete(line));
    });
  }
  for (const groups of [added, deleted, renewed]) claimFor(groups, isNamed, () => true);

  /** Whether a row may have been the own row of a source, before it lost what shows that. */
  const wasOwnRow = ({ row }: SignOffLine) => rowless.some(({ rows }) => row !== undefined && rows.has(row));
  claimFor(added, isBlank, isInItsRows);
  claimFor(rowless, isBlank, isInItsRows);
  claimFor(added, isBlank, (group, line) => isInItsEntry(group, line) && !wasOwnRow(line));
  claimFor(rowless, isBlank, isInItsEntry);
  const notMoved = deleted.map(({ source, signOffs }) => [source!.id, signOffs.filter(isDone).map((signOff) => ({ signOff }))] as const);

  const isInOwnRow = (signOff: SignOff) => lines.some(({ row, isExtra, signOff: other }) => row && !isExtra && ownRows.has(row) && isSameLine(other, signOff));
  /** One person often signs a source's row and a row that was split off on the same day. What was finished before this round was pasted. */
  const isFilledIn = ({ row, signOff }: SignOffLine) => !isInOwnRow(signOff) || (row !== undefined && !ownRows.has(row) && !wasFinished.has(keyOf(signOff)));
  for (const one of [...added, ...rowless]) {
    for (const isFor of [(a: SignOff, b: SignOff) => a.name === b.name, (a: SignOff) => a.name === ""]) {
      one.signOffs = one.signOffs.filter((signOff) => isDone(signOff) || !claim((line) => isIn(one.id, line) && (rowless.includes(one) || !wasOwnRow(line)) && isSameJob(line.signOff, signOff) && isFor(signOff, line.signOff) && isFilledIn(line)));
    }
  }

  const isInOtherRow = ({ signOff }: SignOffLine, row: SubDocRow | undefined) => {
    const rows = nonExtraRowsByKey.get(keyOf(signOff));
    return rows !== undefined && (rows.size > 1 || (row === undefined ? rows.size > 0 : !rows.has(row)));
  };
  const doneSourcesByKey = new Map<string, Set<string>>();
  for (const { sources: all, added: more } of footnotes) {
    for (const source of all) {
      for (const one of writtenIn(source)) {
        const k = keyOf(one);
        let ids = doneSourcesByKey.get(k);
        if (!ids) doneSourcesByKey.set(k, (ids = new Set()));
        ids.add(source.id);
      }
    }
    for (const one of addedSignOffs({ added: more })) {
      const k = keyOf(one);
      let ids = doneSourcesByKey.get(k);
      if (!ids) doneSourcesByKey.set(k, (ids = new Set()));
      ids.add("");
    }
  }
  const oldPartKeysByFootnote = new Map<string, Set<string>>();
  for (const footnote of footnotes) {
    const keys = new Set<string>();
    for (const one of footnote.added?.belowOldParts ?? []) keys.add(keyOf(one));
    for (const source of footnote.sources) if (oldParts.has(source.id)) for (const one of writtenIn(source)) keys.add(keyOf(one));
    oldPartKeysByFootnote.set(footnote.id, keys);
  }
  /** Nobody filled it in this round, if the same one was finished elsewhere before. */
  const wasAnothers = (sourceId: string, { signOff }: SignOffLine) => {
    const ids = doneSourcesByKey.get(keyOf(signOff));
    return ids !== undefined && !ids.has(sourceId) && ids.size > 0;
  };
  const isForOldPart = (footnoteId: string, { signOff }: SignOffLine) => oldPartKeysByFootnote.get(footnoteId)?.has(keyOf(signOff)) ?? false;
  const linesByOwnRow = new Map<SubDocRow, SignOffLine[]>();
  for (const line of lines) {
    if (!line.row || line.isExtra) continue;
    let list = linesByOwnRow.get(line.row);
    if (!list) linesByOwnRow.set(line.row, (list = []));
    list.push(line);
  }
  const pasted = sources.map(({ source, footnoteId, row }) => [
    source.id,
    row ? (linesByOwnRow.get(row) ?? []).filter((line) => isDone(line.signOff) && !isForOldPart(footnoteId, line) && (wasAnothers(source.id, line) || (isInOtherRow(line, row) && unclaimed.has(line)))) : [],
  ] as const);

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
    added: new Map(footnotes.map(({ id }) => [id, added.filter((group) => group.id === id).flatMap(({ signOffs }) => signOffs.map((signOff) => ({ signOff, fate: fateOf(signOff, id) })))])),
  };
}
