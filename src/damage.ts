import { headingParts, sourceName } from "./entry-fields";
import { isDeleted } from "./labels";
import { isFromNewerVersion } from "./record";
import { whyNotDone } from "./sign-offs";
import type { SubDoc, SubDocRow } from "./sub-doc-reader";

/** What is wrong with a sub doc, each with the names of the entries where it is. */
export type Damage = Partial<Record<"entries" | "headings" | "missingRows" | "unclearRows" | "unplacedRows" | "movedRows" | "copies" | "edits" | "restored" | "lostSignOffs", string[]>>;

/** Names each entry once. */
export function addDamage(damage: Damage, kind: keyof Damage, name: string): void {
  const names = (damage[kind] ??= []);
  if (!names.includes(name)) names.push(name);
}

/** Says it all in plain words, for the lead to decide whether to go on. */
export function describeDamage(subDoc: SubDoc, damage: Damage, nameOf: (row: SubDocRow) => string): string[] {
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
        `current sub doc goes under “Unplaced” at the end. Full sentences are shown, even if you had turned them off. The new one is round ${round + 1}, because this one looks like round ${round}.`,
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
      "kept, but someone has to move it to the source's new row.",
  );
  say(damage.unplacedRows, (names) => `Some rows can't be matched to an entry: ${names}.`);
  say(damage.movedRows, (names) => `Rows of these footnotes were outside their own entries: ${names}. In the new sub doc they are back in them.`);
  say(damage.copies, (names) => `Someone copied these entries: ${names}. The rows of the copy are below the entry's own rows.`);
  say(missingScreenshots(subDoc), (names) => `Screenshots that were in the sub doc at the start of round ${round} are missing or were replaced: ${names}. Look for them in an earlier sub doc.`);
  say(damage.edits, (names) => `Someone changed the ATL, BTL or other text from the draft in these entries: ${names}. That doesn't affect the comparison. The new sub doc shows the draft's text, with anything they typed below it.`);
  say(damage.restored, (names) => `Lines in the sign-offs of these sources are gone. ${names}. The new sub doc has them again, as they were at the start of round ${round}.`);
  say(damage.lostSignOffs, (names) => `These sign-offs were in rows that someone added, and are gone. ${names}. They won't be in the new sub doc.`);
  say(datesToCheck(subDoc, nameOf), (names) => `These sign-offs have a date but count as unfinished: ${names}. They are kept as they are.`);
  say(doubledSignOffs(subDoc, nameOf), (names) => `Rows in these entries have more than one table of sign-offs: ${names}. The new sub doc has them in one table. Check that each one belongs there.`);
  return messages;
}

/** Where the screenshots were that the tool put in and that aren't anywhere in the sub doc now. */
function missingScreenshots({ record, rows, outsideRows }: SubDoc): string[] {
  const left = new Map<string, number>();
  for (const { fingerprint } of [...rows, ...outsideRows].flatMap(({ screenshots }) => screenshots)) left.set(fingerprint, (left.get(fingerprint) ?? 0) + 1);
  /** The ones still in the row they were in count first, so that a missing one has the right name. */
  const places = record.footnotes.flatMap((footnote) => {
    const name = headingParts(footnote)[0];
    const { sources, added } = footnote;
    return [
      ...sources.map(({ id, screenshots }, i) => ({ name: sourceName(footnote, i), screenshots, own: rows.find(({ markers }) => markers.some((one) => one.sourceId === id && !one.isCopy)) })),
      { name, screenshots: added?.screenshots ?? [], own: undefined },
    ];
  });
  places.push({ name: "Unplaced", screenshots: record.unplacedScreenshots ?? [], own: undefined });
  const take = (fingerprint: string) => {
    const count = left.get(fingerprint) ?? 0;
    left.set(fingerprint, count - 1);
    return count > 0;
  };
  const notInRow = places.map(({ name, screenshots, own }) => {
    const here = own?.screenshots.map(({ fingerprint }) => fingerprint) ?? [];
    const others = screenshots.filter((one) => {
      const at = here.indexOf(one);
      if (at < 0) return true;
      here.splice(at, 1);
      take(one);
      return false;
    });
    return { name, others };
  });
  return [...new Set(notInRow.flatMap(({ name, others }) => (others.map(take).includes(false) ? [name] : [])))];
}

/** The sign-offs with a date that aren't done, with the reason. Nobody has to finish those of a deleted footnote. */
function datesToCheck({ record, rows }: SubDoc, nameOf: (row: SubDocRow) => string): string[] {
  const deleted = new Set(record.footnotes.filter(isDeleted).map((footnote) => headingParts(footnote)[0]));
  return rows.flatMap((row) => {
    const name = nameOf(row);
    if (!name || deleted.has(name)) return [];
    return row.signOffs.flatMap((one) => {
      const why = whyNotDone(one);
      return why ? [`${name} (${one.job}: ${why})`] : [];
    });
  });
}

const doubledSignOffs = ({ stored }: SubDoc, nameOf: (row: SubDocRow) => string) => [
  ...new Set([...stored.rows.values()].flatMap(({ row, signOffTables }) => (signOffTables.length > 1 && row.markers.length < 2 && nameOf(row) ? [nameOf(row)] : []))),
];
