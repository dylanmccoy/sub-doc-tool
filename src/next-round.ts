import { compare } from "./comparer";
import type { Draft, Footnote } from "./draft-reader";
import { hasSourcing, NO_CONTENT, type AddedRow, type CommentPlace, type Entry, type EntrySource, type RowContent } from "./entry";
import { EARLIER_PROOF, EDITED_PROOF, headingParts, LOST_PROOF, NEW_PROOF, NO_PROOF, oldPartName } from "./entry-fields";
import { CarryOver, type Previous } from "./carry-over";
import { addMarks, type Mark } from "./marks";
import { slice, type FormattedText } from "./formatted-text";
import { isDeleted, type Change } from "./labels";
import { footnoteId, sourceId } from "./markers";
import { currentSources, type RecordedFootnote, type RecordedSource, type SubDocRecord } from "./record";
import { isWorkedOn, JOBS, toSignOff, type SignOff } from "./sign-offs";
import { findNewComments, matchComments, placeAll, placeAnswers, type NewComment } from "./sub-doc-comments";
import type { SubDoc } from "./sub-doc-reader";

export interface NextRound {
  entries: Entry[];
  deletedEarlier: number;
  round: number;
  warnings: string[];
  previousWarnings: string[];
  previous: Previous;
  /** Nothing if the previous sub doc doesn't say which article comments it had. */
  newComments?: NewComment[];
}

/**
 * Makes the entries of the next round from the previous sub doc and the footnotes of the new draft. Sign-offs and sourcing
 * follow their sources. When a BTL changed, or may mean another source with the same words, its sources start with new rows, and
 * what people did for the old ones stays in the entry for someone to place. Sub doc comments follow what they are on.
 */
export function nextRound({ footnotes, otherComments }: Pick<Draft, "footnotes" | "otherComments">, subDoc: SubDoc): NextRound {
  const { record } = subDoc;
  const round = record.round + 1;
  const before = record.footnotes.filter((one) => !isDeleted(one));
  const { footnotes: compared, deleted } = compare(before.map((one) => ({ ...one, sources: currentSources(one.sources) })), footnotes, record.round);
  const carryOver = new CarryOver(subDoc);
  const newIds = idsAfter(record);

  /** Work that nobody has started will be done on the new text. The rest was for the old one. */
  const askAgain = (signOffs: SignOff[], isChanged: boolean) => [
    ...signOffs,
    ...(isChanged ? JOBS.filter((job) => isWorkedOn(signOffs, job)) : []).flatMap((job) => toSignOff(round, job, [])),
  ];
  const changedSources = new Set(compared.flatMap(({ change, previous }) => (previous !== undefined && change.label === "Changed" ? currentSources(before[previous]!.sources).map(({ id }) => id) : [])));
  /** A row that was copied to another entry can be for that one, or still for the footnote whose text it shows. */
  const carryRows = (rows: AddedRow[], isEntryChanged: boolean) =>
    rows.map((row) => ({ ...row, signOffs: askAgain(row.signOffs, isEntryChanged || row.shown.some(({ sourceId }) => changedSources.has(sourceId))) }));
  const carry = (source: RecordedSource, text: FormattedText, isChanged: boolean): EntrySource => {
    const { signOffs, content, added } = carryOver.contentOf(source);
    return { ...text, id: source.id, content, signOffs: askAgain(signOffs, isChanged), added: carryRows(added, isChanged) };
  };
  /** An old part's row also stays when it shows who had it, when a comment is on it, or when a copy of it needs its text. */
  const isNeeded = (old: EntrySource) => hasSourcing(old) || (old.content?.comments.length ?? 0) > 0 || carryOver.isUsed(old.id) || (old.signOffs ?? []).some(({ name, date }) => name || date);
  /** The sourcing for old parts of the BTL is for nobody to check again, and it is gone once someone placed all of it. */
  const carryOld = (sources: RecordedSource[]): EntrySource[] =>
    sources.flatMap((source) => {
      if (!source.oldPart || !(carryOver.keepsRow(source.id) || carryOver.isUsed(source.id))) return [];
      const { signOffs, content, added } = carryOver.contentOf(source);
      const { id, oldPart, text, formats } = source;
      const old = { id, oldPart, text, formats, signOffs, content, added: carryRows(added, false) };
      return isNeeded(old) ? [old] : [];
    });
  /** Gives a BTL that changed, or that may mean another source now, new rows, and keeps the old ones that have anything in them. */
  const replace = (old: RecordedSource[], { btl, formats, sources: now }: Footnote): EntrySource[] => {
    const replaced = currentSources(old).map((source) => ({ source, ...carryOver.contentOf(source) }));
    // Work that nobody has started moves to the new rows, if everyone who has it has it for the whole footnote.
    const moved = JOBS.filter((job) => {
      const [first, ...others] = replaced.map(({ signOffs }) => JSON.stringify(signOffs.filter((one) => one.job === job)));
      return others.every((one) => one === first) && !isWorkedOn(replaced[0]!.signOffs, job);
    });
    const signOffs = JOBS.flatMap((job) => (moved.includes(job) ? replaced[0]!.signOffs.filter((one) => one.job === job) : toSignOff(round, job, [])));
    // Only the first row shows the whole BTL. A mark on words that are gone goes with the old parts.
    const marks = replaced.flatMap(({ content }) => content.marks.filter(({ field }) => field === "BTL"));
    // The new text is the place for a comment on the ATL, the full sentence or the BTL.
    const isOnText = ({ on }: CommentPlace) => on !== undefined && on.field !== "BTL part";
    const comments = replaced.flatMap(({ content }) => content.comments.filter(isOnText));
    const fits = (mark: Mark) => addMarks({ text: btl, formats: formats.btl }, [mark]).formats !== formats.btl;
    const parts = replaced.map(({ source }) => source.text);
    const toPlace = replaced
      .map(({ source: { id, text, formats }, signOffs, content, added }, i): EntrySource & { content: RowContent } => ({
        id,
        text,
        formats,
        oldPart: oldPartName(i + 1, replaced.length, record.round),
        signOffs: signOffs.filter(({ job }) => !moved.includes(job)),
        content: { ...content, comments: content.comments.filter((one) => !isOnText(one)), marks: [...content.marks.filter(({ field }) => field !== "BTL"), ...marksInPart(marks.filter((mark) => !fits(mark)), parts, i)] },
        added: carryRows(added, false),
      }))
      .filter(isNeeded);
    const earlier = carryOld(old);
    const pointer = [LOST_PROOF, EARLIER_PROOF, NEW_PROOF].find((words) => replaced.some(({ content }) => content.prompt === words));
    const prompt = [...toPlace, ...earlier].some(hasSourcing) ? EDITED_PROOF : (pointer ?? NO_PROOF);
    const rows = now.map((text, i) => {
      const id = newIds.source();
      const own = comments.map((one) => ({ ...one, on: { ...one.on!, sourceId: id } }));
      return { ...text, id, signOffs, content: { ...NO_CONTENT, prompt, marks: i === 0 ? marks.filter(fits) : [], comments: i === 0 ? own : [] } };
    });
    return [...rows, ...toPlace, ...earlier];
  };
  const carryAll = (sources: RecordedSource[], texts: FormattedText[], isChanged: boolean): EntrySource[] => {
    const old = carryOld(sources);
    const current = currentSources(sources).map((source, i) => carry(source, texts[i]!, isChanged));
    // Nothing is left to look at once someone placed all of it.
    if (!old.some(hasSourcing)) for (const { content } of current) if (content?.prompt === EDITED_PROOF) content.prompt = NO_PROOF;
    return [...current, ...old];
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
    sources: carryAll(footnote.sources, footnote.sources.map(({ text, formats }) => ({ text, formats })), false),
  });

  const current = footnotes.map((footnote, i): Entry => {
    const { change, previous, citesAnother } = compared[i]!;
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
    const isChanged = change.label === "Changed";
    const btl = { text: footnote.btl, formats: footnote.formats.btl };
    const sources = footnote.btl === old.btl && !citesAnother ? carryAll(old.sources, divideLike(old.sources, btl), isChanged) : replace(old.sources, footnote);
    return { ...footnote, ...carryAround(old, isChanged), id: old.id, change, ...people, sources };
  });
  const deletedEarlier = record.footnotes.filter(isDeleted).map((one) => carryDeleted(one));
  const entries = [
    ...current,
    ...deleted.map(({ previous, change }) => carryDeleted(before[previous]!, change)),
    ...deletedEarlier,
  ];
  const placed = placeAll(entries, otherComments);
  if (subDoc.isRecordLost) carryOver.leaveOutArticleComments(placed);
  const { comments } = carryOver.previous;
  const found = matchComments(comments, placed);
  placeAnswers(comments, found, record);
  const toPlace = current.filter(({ sources }) => sources.some((source) => source.oldPart && hasSourcing(source))).map((one) => headingParts(one)[0]);
  const newComments = record.comments ? findNewComments(found) : found.placed.length === 0 ? [] : undefined;
  const warnings = [
    ...wrongFileWarnings(compared.map(({ change }) => change), deleted.length, record.round),
    ...(toPlace.length > 0 ? [`The BTL of these footnotes changed or may mean another source now, so someone has to move their earlier sourcing to the right source: ${toPlace.join(", ")}.`] : []),
    ...(newComments ? [] : [`The tool can't tell which article comments are new, because the round ${record.round} sub doc doesn't say which ones it had. Look at all of them.`]),
  ];
  return { entries, deletedEarlier: deletedEarlier.length, round, warnings, previousWarnings: carryOver.warnings(), previous: carryOver.previous, newComments };
}

/** Moves marks on a whole BTL to one of its parts. */
function marksInPart(marks: Mark[], parts: string[], i: number): Mark[] {
  const from = parts.slice(0, i).join("").length;
  const to = from + parts[i]!.length;
  return marks.flatMap(({ start, words, before, after, format }) => {
    const [first, last] = [Math.max(start, from), Math.min(start + words.length, to)];
    const own = words.slice(first - start, Math.max(last - start, 0)).trimEnd();
    if (first >= last || !own) return [];
    return [{ field: "BTL part" as const, start: first - from, words: own, before: first === start ? before : "", after: last === start + words.length ? after : "", format }];
  });
}

/** Cuts a BTL where the previous round did, so that every row keeps its source. The words are the same in both. */
function divideLike(sources: RecordedSource[], btl: FormattedText): FormattedText[] {
  let at = 0;
  return currentSources(sources).map(({ text }) => slice(btl, at, (at += text.length)));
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
