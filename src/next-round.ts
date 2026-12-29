import { compare } from "./comparer";
import type { Footnote } from "./draft-reader";
import type { Entry, EntrySource } from "./entry";
import { HEADING_GAP, headingParts } from "./entry-fields";
import { slice, type FormattedText } from "./formatted-text";
import { isDeleted, type Change } from "./labels";
import { footnoteId, sourceId } from "./markers";
import type { RecordedFootnote, RecordedSource, SubDocRecord } from "./record";
import { isWorkedOn, JOBS, toSignOff } from "./sign-offs";
import { DRAWING, type Content, type SubDoc, type SubDocRow } from "./sub-doc-reader";

/**
 * Makes the entries of the next round from the previous sub doc and the footnotes of the new draft. Sign-offs and custom
 * fields follow their sources. Screenshots, notes and sub doc comments don't yet.
 */
export function nextRound(footnotes: Footnote[], subDoc: SubDoc): { entries: Entry[]; deletedEarlier: number; round: number; warnings: string[] } {
  const { record } = subDoc;
  const round = record.round + 1;
  const before = record.footnotes.filter((one) => !isDeleted(one));
  const { footnotes: compared, deleted } = compare(before, footnotes, record.round);
  const rows = new Rows(subDoc);
  const newIds = idsAfter(record);

  const carry = (source: RecordedSource, content: FormattedText, isChanged: boolean): EntrySource => {
    const { signOffs, customFields } = rows.contentsOf(source);
    // Work that nobody has started will be done on the new text. The rest was for the old one.
    const again = isChanged ? JOBS.filter((job) => isWorkedOn(signOffs, job)) : [];
    return { ...content, id: source.id, customFields, signOffs: [...signOffs, ...again.flatMap((job) => toSignOff(round, job, []))] };
  };
  const carryDeleted = (footnote: RecordedFootnote, change = footnote.change): Entry => ({
    ...footnote,
    change,
    // The sign-offs have the names.
    cc: [],
    qc: [],
    sources: footnote.sources.map((source) => carry(source, { text: source.text, formats: source.formats }, false)),
  });

  const current = footnotes.map((footnote, i): Entry => {
    const { change, previous } = compared[i]!;
    const people = { cc: [], qc: [] };
    if (previous === undefined) {
      const sources = footnote.sources.map((source) => ({ ...source, id: newIds.source() }));
      return { ...footnote, id: newIds.footnote(), change, ...people, sources };
    }
    const old = before[previous]!;
    const parts = divideLike(old.sources, { text: footnote.btl, formats: footnote.formats.btl });
    const sources = old.sources.map((source, at) => carry(source, parts[at]!, change.label === "Changed"));
    return { ...footnote, id: old.id, change, ...people, sources };
  });
  const deletedEarlier = record.footnotes.filter(isDeleted).map((one) => carryDeleted(one));
  const entries = [
    ...current,
    ...deleted.map(({ previous, change }) => carryDeleted(before[previous]!, change)),
    ...deletedEarlier,
  ];
  const warnings = [...wrongFileWarnings(compared.map(({ change }) => change), deleted.length, record.round), ...rows.warnings()];
  return { entries, deletedEarlier: deletedEarlier.length, round, warnings };
}

/** Cuts a BTL where the previous round did, so that every row keeps its source. The words are the same in both. */
function divideLike(sources: RecordedSource[], btl: FormattedText): FormattedText[] {
  let at = 0;
  return sources.map(({ text }) => slice(btl, at, (at += text.length)));
}

/** Makes IDs that no footnote or source has had in any round. The record keeps the deleted ones, so none is used again. */
function idsAfter({ footnotes }: SubDocRecord): { footnote: () => string; source: () => string } {
  const last = (ids: string[]) => ids.reduce((highest, id) => Math.max(highest, Number(id.slice(1))), 0);
  let lastFootnote = last(footnotes.map(({ id }) => id));
  let lastSource = last(footnotes.flatMap(({ sources }) => sources.map(({ id }) => id)));
  return { footnote: () => footnoteId(++lastFootnote), source: () => sourceId(++lastSource) };
}

function wrongFileWarnings(changes: Change[], deletedCount: number, previousRound: number): string[] {
  if (changes.every(({ label }) => label === "New") && deletedCount > 0) {
    return [`No footnote in this draft matches one in the round ${previousRound} sub doc. Check that both files are for the same article.`];
  }
  if (changes.every(({ label }) => label === "Unchanged") && deletedCount === 0) {
    return [`Every footnote in this draft is the same as in round ${previousRound}. Check that you selected the new draft.`];
  }
  return [];
}

type Contents = Required<Pick<EntrySource, "signOffs" | "customFields">>;

/** Finds what people filled in for each source, and remembers where that isn't certain. */
class Rows {
  private readonly unclear = new Set<string>();
  /** The one row of each source that is certainly its own. */
  private readonly own = new Map<string, SubDocRow>();

  constructor(private readonly subDoc: SubDoc) {
    const { record, rows, outsideRows } = subDoc;
    const isKnown = new Set(record.footnotes.flatMap(({ sources }) => sources.map(({ id }) => id)));
    const rowsOf = new Map<string, SubDocRow[]>();
    for (const row of rows) {
      // A copied line brings its marker with it, and the row is still the other marker's.
      const [marker, another] = row.markers.filter(({ isCopy }) => !isCopy);
      if (marker && !another && isKnown.has(marker.sourceId)) rowsOf.set(marker.sourceId, [...(rowsOf.get(marker.sourceId) ?? []), row]);
    }
    for (const [id, [row, another]] of rowsOf) if (!another) this.own.set(id, row!);

    const owned = new Set(this.own.values());
    for (const row of rows) {
      const hasContents = row.customFields.some(({ text }) => text) || row.signOffs.some(({ name, date }) => name || date);
      if (hasContents && !owned.has(row)) this.addUnclear(row);
    }
    // Words that aren't in a field could be a sign-off, or a custom field whose name was typed over.
    for (const content of [...rows, ...outsideRows]) if (content.otherText.some((line) => line !== DRAWING)) this.addUnclear(content);
    for (const footnote of record.footnotes) {
      if (!footnote.sources.every(({ id }) => this.hasEveryJob(id))) this.unclear.add(headingParts(footnote)[0]);
    }
  }

  private addUnclear = ({ heading }: Content) => this.unclear.add(heading.split(HEADING_GAP)[0] || "text outside the entries");

  private hasEveryJob = (id: string) => JOBS.every((job) => this.own.get(id)?.signOffs.some((one) => one.job === job));

  /** Where a sign-off is missing, it has the one the tool wrote, so that nobody's assignment is lost. */
  contentsOf({ id, cc, qc, signOffs: written }: RecordedSource): Contents {
    const { round, settings } = this.subDoc.record;
    const row = this.own.get(id);
    const found = row?.signOffs ?? [];
    const original = written ?? [...toSignOff(round, "CC", cc), ...toSignOff(round, "QC", qc)];
    return {
      signOffs: [...found, ...original.filter(({ job }) => !found.some((one) => one.job === job))],
      customFields: row?.customFields.map(({ text }) => text) ?? settings.customFields.map(() => ""),
    };
  }

  warnings(): string[] {
    if (this.unclear.size === 0) return [];
    const { round, footnotes } = this.subDoc.record;
    // In the order of the entries, then anything that isn't in one.
    const names = footnotes.map((footnote) => headingParts(footnote)[0]).filter((name) => this.unclear.has(name));
    return [
      `The tool wasn't certain about every sign-off and custom field in the round ${round} sub doc. Compare these entries with it, because ` +
        `some may be missing or out of date: ${[...new Set([...names, ...this.unclear])].join(", ")}.`,
    ];
  }
}
