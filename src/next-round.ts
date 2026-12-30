import { compare } from "./comparer";
import type { Footnote } from "./draft-reader";
import { NO_CONTENT, type AddedRow, type Entry, type EntrySource } from "./entry";
import { LOST_PROOF } from "./entry-fields";
import { CarryOver, type Previous } from "./carry-over";
import { slice, type FormattedText } from "./formatted-text";
import { isDeleted, type Change } from "./labels";
import { footnoteId, sourceId } from "./markers";
import type { RecordedFootnote, RecordedSource, SubDocRecord } from "./record";
import { isWorkedOn, JOBS, toSignOff, type SignOff } from "./sign-offs";
import type { SubDoc } from "./sub-doc-reader";

/**
 * Makes the entries of the next round from the previous sub doc and the footnotes of the new draft. Sign-offs and sourcing
 * follow their sources. Sub doc comments don't yet.
 */
export function nextRound(footnotes: Footnote[], subDoc: SubDoc): { entries: Entry[]; deletedEarlier: number; round: number; warnings: string[]; previousWarnings: string[]; previous: Previous } {
  const { record } = subDoc;
  const round = record.round + 1;
  const before = record.footnotes.filter((one) => !isDeleted(one));
  const { footnotes: compared, deleted } = compare(before, footnotes, record.round);
  const carryOver = new CarryOver(subDoc);
  const newIds = idsAfter(record);

  /** Work that nobody has started will be done on the new text. The rest was for the old one. */
  const askAgain = (signOffs: SignOff[], isChanged: boolean) => [
    ...signOffs,
    ...(isChanged ? JOBS.filter((job) => isWorkedOn(signOffs, job)) : []).flatMap((job) => toSignOff(round, job, [])),
  ];
  const changedSources = new Set(compared.flatMap(({ change, previous }) => (previous !== undefined && change.label === "Changed" ? before[previous]!.sources.map(({ id }) => id) : [])));
  /** A row that was copied to another entry can be for that one, or still for the footnote whose text it shows. */
  const carryRows = (rows: AddedRow[], isEntryChanged: boolean) =>
    rows.map((row) => ({ ...row, signOffs: askAgain(row.signOffs, isEntryChanged || row.shown.some(({ sourceId }) => changedSources.has(sourceId))) }));
  const carry = (source: RecordedSource, text: FormattedText, isChanged: boolean): EntrySource => {
    const { signOffs, content, added } = carryOver.contentOf(source);
    return { ...text, id: source.id, content, signOffs: askAgain(signOffs, isChanged), added: carryRows(added, isChanged) };
  };
  const carryAround = (footnote: RecordedFootnote, isChanged: boolean) => {
    const around = carryOver.aroundRows(footnote);
    return { ...around, added: carryRows(around.added, isChanged) };
  };
  const carryDeleted = (footnote: RecordedFootnote, change = footnote.change): Entry => ({
    ...footnote,
    ...carryAround(footnote, false),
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
      const sources = footnote.sources.map((source) => ({ ...source, id: newIds.source(), ...(subDoc.isRecordLost && { content: { ...NO_CONTENT, prompt: LOST_PROOF } }) }));
      if (subDoc.isRecordLost) {
        const reason = `The tool couldn't read what round ${record.round} had, so it can't tell if this is new or changed`;
        return { ...footnote, id: newIds.footnote(), change: { label: "Unsure", reason }, ...people, sources };
      }
      return { ...footnote, id: newIds.footnote(), change, ...people, sources };
    }
    const old = before[previous]!;
    const parts = divideLike(old.sources, { text: footnote.btl, formats: footnote.formats.btl });
    const isChanged = change.label === "Changed";
    const sources = old.sources.map((source, at) => carry(source, parts[at]!, isChanged));
    return { ...footnote, ...carryAround(old, isChanged), id: old.id, change, ...people, sources };
  });
  const deletedEarlier = record.footnotes.filter(isDeleted).map((one) => carryDeleted(one));
  const entries = [
    ...current,
    ...deleted.map(({ previous, change }) => carryDeleted(before[previous]!, change)),
    ...deletedEarlier,
  ];
  const warnings = wrongFileWarnings(compared.map(({ change }) => change), deleted.length, record.round);
  return { entries, deletedEarlier: deletedEarlier.length, round, warnings, previousWarnings: carryOver.warnings(), previous: carryOver.previous };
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
