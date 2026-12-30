import { headingParts, sourceName } from "./entry-fields";
import { isDeleted } from "./labels";
import { isFromNewerVersion } from "./record";
import { whyNotDone } from "./sign-offs";
import type { SubDoc, SubDocRow } from "./sub-doc-reader";

/** What is wrong with a sub doc, each with the names of the entries where it is. */
export type Damage = Partial<Record<"entries" | "headings" | "missingRows" | "unclearRows" | "unplacedRows" | "movedRows" | "copies" | "nestedRows" | "pastedSignOffs" | "edits" | "lostOldParts" | "restored" | "restoredMaybeMoved" | "lostSignOffs" | "lostCopies" | "unsureSignOffs", string[]>>;

/** Names each entry once. */
export function addDamage(damage: Damage, kind: keyof Damage, name: string): void {
  const names = (damage[kind] ??= []);
  if (!names.includes(name)) names.push(name);
}

/** Says it all in plain words, for the lead to decide whether to go on. */
export function describeDamage(subDoc: SubDoc, damage: Damage, lostScreenshots: string[], nameOf: (row: SubDocRow) => string, isMadeAgain: (row: SubDocRow) => boolean): string[] {
  const { record, isRecordLost } = subDoc;
  const { round } = record;
  const list = (names: string[]) => names.join(", ");
  const messages: string[] = [];
  const say = (names: string[] | undefined, words: (names: string) => string) => {
    if (names?.length) messages.push(words(list(names)));
  };
  if (isRecordLost) {
    messages.push(
      "The information that this tool stores in a sub doc is missing or damaged, so it can't match anything to the new draft. If you have an " +
        "earlier copy of this round, use that one. Without it, every footnote is labeled Unsure, with blank sign-offs, and everything from the " +
        `current sub doc goes under “Unplaced” at the end, except article comments that the tool recognizes in the new draft and the answers to them. Full sentences are shown, even if you had turned them off. The new one is round ${round + 1}, because this one looks like round ${round}.`,
    );
  }
  if (isFromNewerVersion(record)) {
    messages.push(`This sub doc was made with a newer version of the tool (${record.toolVersion}). Use that version if you can, because this older one may leave something out.`);
  }
  say(damage.entries, (names) => `These entries are gone: ${names}. The new sub doc has them again, with only the sign-offs from the start of round ${round}.`);
  say(damage.headings, (names) => `These entries have lost their headings: ${names}. The new sub doc has them again. Check that each row is in the right entry.`);
  say(damage.missingRows, (names) => `The rows of these sources are gone: ${names}. The new sub doc has a row for each, with only the sign-offs from the start of round ${round}.`);
  say(
    damage.unclearRows,
    (names) =>
      `The tool can't tell which row belongs to these sources, because rows were merged or copied, or lost what ties them to a source: ${names}. Everything in those rows is ` +
      "kept, but someone has to move it to the source's new row. That row also has the sign-offs from the start of the round, so some can be there twice.",
  );
  say(damage.unplacedRows, (names) => `Some rows can't be matched to an entry: ${names}.`);
  say(damage.movedRows, (names) => `Rows of these footnotes were outside their own entries: ${names}. In the new sub doc they are back in them.`);
  say(damage.copies, (names) => `Someone copied these entries: ${names}. The rows of the copy are below the entry's own rows.`);
  say(damage.nestedRows, (names) => `Rows in these entries were inside another row: ${names}. In the new sub doc each is a row of its own. Check that it is for the right source.`);
  say(lostScreenshots, (names) => `Screenshots that were in the sub doc at the start of round ${round} are missing or were replaced: ${names}. Look for them in an earlier sub doc.`);
  say(
    damage.lostOldParts,
    (names) =>
      `Rows for old parts of a BTL were deleted, and these things from them aren't anywhere else in the sub doc. ${names}. The new sub doc won't have them. ` +
      "That is fine if nobody needs them. Otherwise, get them from an earlier sub doc.",
  );
  say(damage.edits, (names) => `Someone changed the ATL, BTL or other text from the draft in these entries: ${names}. That doesn't affect the comparison. The new sub doc shows the draft's text, with anything they typed below it.`);
  say(damage.restored, (names) => `These sign-offs are no longer in their sources' rows. ${names}. The new sub doc has them there again, as they were at the start of round ${round}.`);
  say(
    damage.restoredMaybeMoved,
    (names) =>
      `These sign-offs are no longer in their sources' rows, but may have been moved. ${names}. The new sub doc has them there again, as they were at the start of round ${round}. ` +
      "If they are in another row or table too, delete the ones that you don't need.",
  );
  say(damage.pastedSignOffs, (names) => `These finished sign-offs were added to a source's row, and are or were in another row too. ${names}. Check that they aren't there because someone pasted another source's.`);
  say(damage.lostSignOffs, (names) => `These sign-offs were in rows that someone added, and are gone. ${names}. They won't be in the new sub doc.`);
  say(damage.lostCopies, (names) => `Rows that someone added are gone, or no longer have these sign-offs. ${names}. Another row in the same entry still has the same ones.`);
  say(damage.unsureSignOffs, (names) => `These sign-offs were in rows that someone added, and were changed, moved or deleted. ${names}. Compare them with an earlier sub doc.`);
  say(datesToCheck(subDoc, nameOf), (names) => `These sign-offs have a date but count as unfinished: ${names}. They are kept as they are.`);
  say(extraSignOffs(subDoc, nameOf, isMadeAgain), (names) => `Rows in these entries have a table of sign-offs that isn't their own, such as one that was copied from another row: ${names}. It is kept in the row, but its sign-offs don't count. If any of them belong to the row, move them to its own table.`);
  return messages;
}

/**
 * Where the screenshots were that the tool put in and that aren't anywhere in the sub doc now. The ones in rows of old parts
 * that someone deleted are apart, because that is how people clear a row after they place what still fits.
 */
export function missingScreenshots({ record, rows, outsideRows }: SubDoc, deletedOldParts: Map<string, string>): { inRows: string[]; inDeletedOldParts: Set<string> } {
  const left = new Map<string, number>();
  for (const { fingerprint } of [...rows, ...outsideRows].flatMap(({ screenshots }) => screenshots)) left.set(fingerprint, (left.get(fingerprint) ?? 0) + 1);
  /** The ones still in the row they were in count first, so that a missing one has the right name. */
  const places = record.footnotes.flatMap((footnote) => {
    const name = headingParts(footnote)[0];
    const { sources, added } = footnote;
    return [
      ...sources.map(({ id, screenshots }, i) => ({ id, name: sourceName(footnote, i), screenshots, own: rows.find(({ markers }) => markers.some((one) => one.sourceId === id && !one.isCopy)) })),
      { id: "", name, screenshots: added?.screenshots ?? [], own: undefined },
    ];
  });
  places.push({ id: "", name: "Unplaced", screenshots: record.unplacedScreenshots ?? [], own: undefined });
  const take = (fingerprint: string) => {
    const count = left.get(fingerprint) ?? 0;
    left.set(fingerprint, count - 1);
    return count > 0;
  };
  const notInRow = places.map(({ id, name, screenshots, own }) => {
    const here = own?.screenshots.map(({ fingerprint }) => fingerprint) ?? [];
    const others = screenshots.filter((one) => {
      const at = here.indexOf(one);
      if (at < 0) return true;
      here.splice(at, 1);
      take(one);
      return false;
    });
    return { id, name, others };
  });
  const missing = notInRow.filter(({ others }) => others.map(take).includes(false));
  return {
    inRows: [...new Set(missing.filter(({ id }) => !deletedOldParts.has(id)).map(({ name }) => name))],
    inDeletedOldParts: new Set(missing.map(({ id }) => id).filter((id) => deletedOldParts.has(id))),
  };
}

/** The sign-offs with a date that aren't done, with the reason. Nobody has to finish those of a deleted footnote or an old part of a BTL. */
function datesToCheck({ record, rows }: SubDoc, nameOf: (row: SubDocRow) => string): string[] {
  const deleted = new Set(record.footnotes.filter(isDeleted).map((footnote) => headingParts(footnote)[0]));
  const oldParts = new Set(record.footnotes.flatMap(({ sources }) => sources.flatMap(({ id, oldPart }) => (oldPart ? [id] : []))));
  return rows.flatMap((row) => {
    const name = nameOf(row);
    if (!name || deleted.has(name) || row.markers.some(({ sourceId, isCopy }) => !isCopy && oldParts.has(sourceId))) return [];
    return row.signOffs.flatMap((one) => {
      const why = whyNotDone(one);
      return why ? [`${name} (${one.job}: ${why})`] : [];
    });
  });
}

/** Rows that go under "Unplaced" keep their tables as they are. */
const extraSignOffs = ({ stored }: SubDoc, nameOf: (row: SubDocRow) => string, isMadeAgain: (row: SubDocRow) => boolean) => [
  ...new Set([...stored.rows.values()].flatMap(({ row, extraTables }) => (extraTables.some(({ isNew }) => isNew) && isMadeAgain(row) && nameOf(row) ? [nameOf(row)] : []))),
];
