import { compare, divideLike, type UnsureChoices } from "./comparer";
import { linkEdits } from "./draft-links";
import type { Draft, Footnote } from "./draft-reader";
import { hasSourcing, NO_CONTENT, type AddedRow, type CommentPlace, type Entry, type EntrySource, type PartOfBtl, type RowContent } from "./entry";
import { EARLIER_PROOF, EDITED_PROOF, headingParts, LOST_PROOF, NEW_PROOF, NO_PROOF, oldPartName } from "./entry-fields";
import { CarryOver, type Previous } from "./carry-over";
import { addMarks, clipRunContext, keepMark, type Mark } from "./marks";
import { slice, type FormattedText } from "./formatted-text";
import { isDeleted, type Change } from "./labels";
import { footnoteId, sourceId } from "./markers";
import { currentSources, recordsColors, type RecordedFootnote, type RecordedSource, type SubDocRecord } from "./record";
import { isDone, isWorkedOn, JOBS, lastAsked, toSignOff, type SignOff } from "./sign-offs";
import { mayCiteSame, mayHaveAdded, type SourceMatches } from "./source-matcher";
import { findNewComments, matchComments, placeAll, placeAnswers, type NewComment } from "./sub-doc-comments";
import type { SubDoc } from "./sub-doc-reader";
import { findWords, wordsIn } from "./words";

export interface NextRound {
  entries: Entry[];
  deletedEarlier: Set<Entry>;
  round: number;
  warnings: string[];
  previousWarnings: string[];
  previous: Previous;
  /** Nothing if the previous sub doc doesn't say which article comments it had. */
  newComments?: NewComment[];
}

/**
 * Makes the entries of the next round from the previous sub doc and the footnotes of the new draft. Sign-offs and sourcing
 * follow their sources, also when the BTL changed. What people did for a source that is gone, or that can't be found with certainty,
 * stays in the entry. Sub doc comments follow what they are on.
 */
export function nextRound({ footnotes, otherComments }: Pick<Draft, "footnotes" | "otherComments">, subDoc: SubDoc, choices?: UnsureChoices): NextRound {
  const { record } = subDoc;
  const round = record.round + 1;
  const before = record.footnotes.filter((one) => !isDeleted(one));
  const carryOver = new CarryOver(subDoc);
  const newIds = idsAfter(record);

  /** Work that nobody has started will be done on the new text. The rest was for the old one. */
  const askAgain = (signOffs: SignOff[], isChanged: boolean) => [
    ...signOffs,
    ...(isChanged ? JOBS.filter((job) => isWorkedOn(signOffs, job)) : []).flatMap((job) => toSignOff(round, job, [])),
  ];
  /** The sources of a BTL that changed, as people divided them. Each row that they split off is a source of its own from now on. */
  const divide = (sources: RecordedSource[]): OldSource[] =>
    currentSources(sources).flatMap((source): OldSource[] => {
      const rows = carryOver.splitRows(source);
      if (!rows) {
        const own = carryOver.contentOf(source);
        return [{ source, ...own, rowContent: own.content }];
      }
      return rows.map(({ start, end, isOwn, signOffs, content, rowContent, ...row }) => {
        const id = isOwn ? source.id : newIds.source();
        const comments = isOwn ? content.comments : content.comments.map((one) => (one.on?.sourceId === source.id ? { ...one, on: { ...one.on, sourceId: id } } : one));
        return {
          ...row,
          rowContent,
          content: { ...content, comments },
          signOffs: [...signOffs, ...JOBS.filter((job) => !signOffs.some((one) => one.job === job)).flatMap((job) => toSignOff(record.round, job, []))],
          source: { ...source, ...slice(source, start, end), id },
        };
      });
    });
  const earlier = record.footnotes.filter(isDeleted);
  const all = [...before, ...earlier];
  const divided = all.map(({ sources }) => divide(sources));
  const skeleton = all.map((one, i) => ({ ...one, sources: divided[i]!.map(({ source }) => source) }));
  const comparison = compare(skeleton.slice(0, before.length), footnotes, record.round, recordsColors(record), skeleton.slice(before.length), choices);
  const restored = new Set<number>();
  const { deleted } = comparison;
  const compared = comparison.footnotes.map((one) => {
    if (one.returned === undefined) return one;
    restored.add(one.returned);
    return { ...one, previous: before.length + one.returned };
  });
  const changedSources = new Set(compared.flatMap(({ needsNewSignOffs, previous, combinedFrom, sources: matched }) => {
    if (previous === undefined) return [];
    const oldSources = (combinedFrom ?? [previous]).flatMap((b) => divided[b]!);
    if (!matched) return oldSources.map(({ source }) => source.id);
    const isAllChanged = needsNewSignOffs.length > 0 && needsNewSignOffs.every(Boolean);
    const matchedFrom = new Set(matched.sources.flatMap(({ previous: from }) => (from === undefined ? [] : [from])));
    const changed = matched.sources.flatMap(({ previous: from }, i) => (from !== undefined && needsNewSignOffs[i] ? [oldSources[from]!.source.id] : []));
    const unmatched = oldSources.flatMap(({ source }, from) => (!matchedFrom.has(from) && (isAllChanged || !matched.removed.has(from)) ? [source.id] : []));
    return [...changed, ...unmatched];
  }));
  /** A row that was copied to another entry can be for that one, or still for the footnote whose text it shows. */
  const carryRow = (row: AddedRow, isEntryChanged: boolean) => ({ ...row, content: { ...row.content, mustCheckProof: stillToCheck(row.content, row.signOffs) }, signOffs: askAgain(row.signOffs, isEntryChanged || row.shown.some(({ sourceId }) => changedSources.has(sourceId))) });
  const carryRows = (rows: AddedRow[], isEntryChanged: boolean) => rows.map((row) => carryRow(row, isEntryChanged));
  const carry = (source: RecordedSource, text: FormattedText, needByRow: Map<RowContent, boolean>): EntrySource => {
    const { signOffs, content, added } = carryOver.contentOf(source);
    const isChanged = needByRow.get(content) ?? false;
    let rowChanged = isChanged;
    const carriedAdded = added.map((row) => {
      const splitFlag = needByRow.get(row.content);
      if (splitFlag !== undefined) rowChanged = splitFlag;
      return carryRow(row, splitFlag ?? rowChanged);
    });
    return { ...text, id: source.id, content: { ...content, mustCheckProof: stillToCheck(content, signOffs) }, signOffs: askAgain(signOffs, isChanged), added: carriedAdded };
  };
  /** An old part's row also stays when it shows who had it, when a comment is on it, or when a copy of it needs its text. */
  const isNeeded = (old: EntrySource) => hasSourcing(old) || (old.content?.comments.length ?? 0) > 0 || carryOver.isUsed(old.id) || (old.signOffs ?? []).some(({ name, date }) => name || date);
  /** The sourcing for old parts of the BTL is for nobody to check again, and it is gone once someone placed all of it. */
  const carryOld = (sources: RecordedSource[]): EntrySource[] =>
    sources.flatMap((source) => {
      if (!source.oldPart || !(carryOver.keepsRow(source.id) || carryOver.isUsed(source.id))) return [];
      const { signOffs, content, added } = carryOver.contentOf(source);
      const { id, oldPart, isRemoved, meant, text, formats } = source;
      const old = { id, oldPart, isRemoved, meant, text, formats, signOffs, content, added: carryRows(added, false) };
      return isNeeded(old) ? [old] : [];
    });
  /**
   * For a BTL that changed, or that may mean another source now. A source that it still cites keeps its row. The others get new rows, and
   * the old rows without a source stay below if they have anything in them.
   */
  const replace = (recorded: RecordedSource[], old: OldSource[], { btl, formats, links }: Footnote, { sources: now, removed, meant }: SourceMatches, needsNewSignOffs: boolean[], isCombined = false): EntrySource[] => {
    // Work that nobody has started is also for the new rows, if everyone who has it has it for the whole footnote. Finished work from an
    // earlier round stays with the source that it was for.
    const shared = JOBS.filter((job) => {
      const first = lastAsked(old[0]!.signOffs, job);
      if (first.length === 0) return false;
      const key = JSON.stringify(first);
      return old.slice(1).every(({ signOffs }) => JSON.stringify(lastAsked(signOffs, job)) === key) && !isWorkedOn(old[0]!.signOffs, job);
    });
    const signOffs = JOBS.flatMap((job) => (shared.includes(job) ? lastAsked(old[0]!.signOffs, job) : toSignOff(round, job, [])));
    // Only the first row shows the whole BTL. A mark on words that are gone goes with the part they were in.
    // For combined footnotes, scope each old footnote's BTL marks strictly to its own sources and offsets
    // so a mark from one footnote never jumps onto another footnote's citation.
    const marks = isCombined ? [] : old.flatMap(({ content }) => content.marks.filter(({ field }) => field === "BTL"));
    const parts = old.map(({ source }) => source.text);
    const moved = (start: number, words: string): number | undefined => {
      let from = 0;
      for (const [index, part] of parts.entries()) {
        if (start >= from && start + words.length <= from + part.length) {
          const i = now.findIndex(({ previous }) => previous === index);
          if (i < 0) return;
          const text = now[i]!.text;
          const at = part === text ? start - from : findWords(text, words);
          if (at < 0 || (part !== text && findWords(text, words, at + 1) >= 0)) return;
          return now.slice(0, i).reduce((sum, one) => sum + one.text.length, 0) + at;
        }
        from += part.length;
      }
    };
    const placedMarks: Mark[] = [];
    const gone = marks.filter((mark) => {
      const { before, after } = mark.runContext ?? mark;
      const at = moved(mark.start - before.length, before + mark.words + after);
      if (at === undefined) return true;
      placedMarks.push({ ...mark, start: at + before.length });
      return false;
    });
    const placedComments: CommentPlace[] = [];
    if (!isCombined) old = old.map((one) => {
      const comments = one.content.comments.filter((place) => {
        const { on } = place;
        if (on?.field !== "BTL" || !on.words) return true;
        const at = moved(on.start, on.words);
        if (at === undefined) return true;
        placedComments.push({ ...place, on: { ...on, start: at } });
        return false;
      });
      return { ...one, content: { ...one.content, comments } };
    });
    const marksOf = (i: number) => {
      const own = old[i]!.content.marks;
      if (!isCombined) return [...own.filter(({ field }) => field !== "BTL"), ...marksInPart(gone, parts, i)];
      const groupId = old[i]!.groupId;
      const groupIndices = old.flatMap((one, idx) => (one.groupId === groupId ? [idx] : []));
      const localIdx = groupIndices.indexOf(i);
      const groupParts = groupIndices.map((idx) => old[idx]!.source.text);
      const groupMarks = groupIndices.flatMap((idx) => old[idx]!.content.marks.filter(({ field }) => field === "BTL"));
      return [...own.filter(({ field }) => field !== "BTL"), ...marksInPart(groupMarks, groupParts, localIdx)];
    };

    const isKept = new Set(now.flatMap(({ previous }) => previous ?? []));
    // The new text is the place for a comment on the ATL, full sentence or BTL from a row that has no source now.
    const isOnText = ({ on }: CommentPlace) => on !== undefined && on.field !== "BTL part" && on.field !== "Meant" && on.field !== "From";
    const movedComments = placedComments.concat(now.length > 0 ? old.flatMap(({ content }, i) => (isKept.has(i) ? [] : content.comments.filter(isOnText))) : []);
    const toPlace = old
      .flatMap(({ source: { id, text, formats }, signOffs, content, added, fromNumber, localIndex, localCount }, i): (EntrySource & { content: RowContent })[] => {
        if (isKept.has(i)) return [];
        const partNumber = isCombined && localIndex !== undefined ? localIndex + 1 : i + 1;
        const partTotal = isCombined && localCount !== undefined ? localCount : old.length;
        return [{
          id,
          text,
          formats,
          oldPart: oldPartName(partNumber, partTotal, record.round, isCombined ? fromNumber : undefined),
          ...(removed.has(i) && { isRemoved: true as const }),
          ...(meant.has(i) && { meant: meant.get(i)! }),
          signOffs: signOffs.filter((one) => !shared.includes(one.job) || !lastAsked(signOffs, one.job).includes(one)),
          content: { ...content, comments: now.length > 0 ? content.comments.filter((one) => !isOnText(one)) : content.comments, marks: marksOf(i), mustCheckProof: false },
          added: carryRows(added, false).map((row) => ({ ...row, content: { ...row.content, mustCheckProof: false } })),
        }];
      })
      .filter(isNeeded);
    const isBack = ({ text }: EntrySource) =>
      now.some((one) => (one.previous === undefined ? mayCiteSame(text, one.text) : one.isEdited !== false && mayHaveAdded(text, old[one.previous]!.source.text, one.text)));
    const earlier = carryOld(recorded).map((one) => (one.isRemoved && isBack(one) ? { ...one, isRemoved: undefined } : one));
    const pointer = [LOST_PROOF, EARLIER_PROOF, NEW_PROOF].find((words) => old.some(({ content }) => content.prompt === words));
    const isAnyToPlace = [...toPlace, ...earlier].some(hasToBePlaced);
    const prompt = isAnyToPlace && !links?.atl.length ? EDITED_PROOF : (pointer ?? NO_PROOF);
    const rows = now.map(({ previous, isEdited, text, formats }, i): EntrySource => {
      const wholeMarks = i === 0 ? placedMarks : [];
      if (previous === undefined) {
        const id = newIds.source();
        const own = i === 0 ? movedComments.map((one) => ({ ...one, on: { ...one.on!, sourceId: id } })) : [];
        return { text, formats, id, signOffs, content: { ...NO_CONTENT, prompt, marks: wholeMarks, comments: own } };
      }
      const { source, signOffs: own, content, added, fromNumber } = old[previous]!;
      // People can split a citation over rows. Only the rows whose own words changed have proof to check.
      const partOf = (row: RowContent) => row.parts.find(({ sourceId }) => sourceId === source.id);
      const isPart = (row: AddedRow) => partOf(row.content) !== undefined;
      const newParts = divideAgain([content, ...added.map((row) => row.content)].flatMap((row) => partOf(row) ?? []), source.text, text);
      const withNewPart = (row: RowContent) => ({ ...row, parts: row.parts.flatMap((part) => (part.sourceId === source.id ? (newParts.get(part) ?? []) : [part])) });
      const mustCheck = (own: RowContent, proof = [own]) => {
        const part = partOf(own);
        const isOwnEdited = isEdited && !(part && newParts.get(part)?.words === part.words);
        return isOwnEdited && proof.some(({ rightSide, hasObjectOnLeft }) => rightSide.length > 0 || hasObjectOnLeft);
      };
      const needsNew = needsNewSignOffs[i]!;
      return {
        text,
        formats,
        id: source.id,
        ...(isCombined && fromNumber !== undefined && { fromNote: fromNumber }),
        signOffs: askAgain(own, needsNew),
        content: {
          ...withNewPart(content),
          comments: i === 0 ? [...content.comments, ...movedComments.map((one) => ({ ...one, on: { ...one.on!, sourceId: source.id } }))] : content.comments,
          marks: [...marksOf(previous).flatMap((mark) => (mark.field === "BTL part" ? keepMark(mark, source.text, text) : [mark])), ...wholeMarks],
          prompt: content.prompt === EDITED_PROOF && !isAnyToPlace ? NO_PROOF : content.prompt,
          mustCheckProof: mustCheck(content, [content, ...added.filter((row) => !isPart(row)).map((row) => row.content)]) || stillToCheck(content, own),
        },
        added: carryRows(added, needsNew).map((row) => ({ ...row, content: { ...withNewPart(row.content), ...(isPart(row) && mustCheck(row.content) && { mustCheckProof: true }) } })),
      };
    });
    return [...rows, ...toPlace, ...earlier];
  };
  const carryAll = (sources: RecordedSource[], texts: FormattedText[], needByRow = new Map<RowContent, boolean>()): EntrySource[] => {
    const old = carryOld(sources);
    const current = currentSources(sources).map((source, i) => carry(source, texts[i]!, needByRow));
    // Nothing is left to look at once someone placed all of it.
    if (!old.some(hasToBePlaced)) for (const { content } of current) if (content?.prompt === EDITED_PROOF) content.prompt = NO_PROOF;
    return [...current, ...old];
  };
  const carryAround = (footnote: RecordedFootnote, isChanged: boolean) => {
    const around = carryOver.aroundRows(footnote);
    return { ...around, added: carryRows(around.added, isChanged) };
  };
  const carryAroundAll = (footnotes: RecordedFootnote[], isChanged: boolean) => {
    if (footnotes.length === 1) return carryAround(footnotes[0]!, isChanged);
    const arounds = footnotes.map((one) => carryOver.aroundRows(one));
    return {
      above: arounds.flatMap(({ above }) => above),
      below: arounds.flatMap(({ below }) => below),
      added: carryRows(arounds.flatMap(({ added }) => added), isChanged),
      screenshotsAround: arounds.flatMap(({ screenshotsAround }) => screenshotsAround),
    };
  };
  const carryDeleted = (footnote: RecordedFootnote, change = footnote.change): Entry => ({
    ...footnote,
    ...carryAround(footnote, false),
    change,
    // The sign-offs have the names.
    cc: [],
    qc: [],
    sources: carryAll(footnote.sources, footnote.sources.map(({ text, formats }) => ({ text, formats }))),
  });

  const current = footnotes.map((footnote, i): Entry => {
    const { change, previous, combinedFrom, citesAnother, sources: matches, needsNewSignOffs } = compared[i]!;
    const people = { cc: [], qc: [] };
    if (previous === undefined) {
      const sources = footnote.sources.map((source) => ({ ...source, id: newIds.source(), ...(subDoc.isRecordLost && { content: { ...NO_CONTENT, prompt: LOST_PROOF } }) }));
      if (subDoc.isRecordLost) {
        const reason = `The tool couldn't read what round ${record.round} had, so it can't tell if this is new or changed`;
        return { ...footnote, id: newIds.footnote(), change: { label: "Unsure", reason }, ...people, sources };
      }
      return { ...footnote, id: newIds.footnote(), change, ...people, sources };
    }
    const old = all[previous]!;
    const isAnyChanged = needsNewSignOffs.some(Boolean);
    // An ATL replacement affects every supporting source, including those brought
    // together from several old footnotes. Keep prior proof in the old rows.
    const from = combinedFrom ?? [previous];
    if (matches && from.some((b) => {
      const prior = all[b]!;
      return linkEdits(prior.links?.atl ?? [], footnote.links?.atl ?? [], [prior.atl, footnote.atl]).some(({ old, url }) => old && url);
    })) {
      const oldRows = from.flatMap((b) => divided[b]!);
      for (const source of matches.sources) {
        if (source.previous !== undefined && hasSourcing(oldRows[source.previous]!)) delete source.previous;
      }
    }
    if (combinedFrom && combinedFrom.length > 1) {
      const oldFootnotes = combinedFrom.map((b) => all[b]!);
      const oldRecorded = oldFootnotes.flatMap((one) => one.sources);
      const oldSources: OldSource[] = combinedFrom.flatMap((b) =>
        divided[b]!.map((one, localIndex) => ({ ...one, groupId: b, fromNumber: all[b]!.number, localIndex, localCount: divided[b]!.length })),
      );
      const sources = replace(oldRecorded, oldSources, footnote, matches!, needsNewSignOffs, true);
      return { ...footnote, ...carryAroundAll(oldFootnotes, isAnyChanged), id: old.id, change, ...people, sources };
    }
    const isSame = footnote.btl === old.btl && !citesAnother && (!matches || matches.sources.every(({ previous }, k) => previous === k));
    const needByRow = new Map(divided[previous]!.map(({ rowContent }, k) => [rowContent, needsNewSignOffs[k]!]));
    const sources = isSame ? carryAll(old.sources, divideLike(currentSources(old.sources), footnote), needByRow) : replace(old.sources, divided[previous]!, footnote, matches!, needsNewSignOffs);
    return { ...footnote, ...carryAround(old, isAnyChanged), id: old.id, change, ...people, sources };
  });
  const deletedEarlier = earlier.filter((_, i) => !restored.has(i)).map((one) => carryDeleted(one));
  const entries = [
    ...current,
    ...deleted.map(({ previous, change }) => carryDeleted(before[previous]!, change)),
    ...deletedEarlier,
  ];
  const placed = placeAll(entries, otherComments);
  carryOver.sortCommentsBy(placed);
  const { comments } = carryOver.previous;
  const found = matchComments(comments, placed);
  placeAnswers(comments, found, record);
  const unplaced = current.filter(({ sources }) => sources.some(hasToBePlaced));
  const toPlace = unplaced.map((one) => headingParts(one)[0]);
  const why = unplaced.some((one) => one.links?.atl.length) ? "The sourcing of these footnotes needs review" : "The BTL of these footnotes changed or may mean another source now";
  const newComments = record.comments ? findNewComments(found) : found.placed.length === 0 ? [] : undefined;
  const warnings = [
    ...(!subDoc.isRecordLost && before.some((one) => !one.links)
      ? ["The earlier sub doc didn't record link destinations. The tool couldn't compare them. Check links against the earlier draft. This round records them for next time."]
      : []),
    ...wrongFileWarnings(compared.map(({ change }) => change), deleted.length, record.round, restored.size),
    ...(toPlace.length > 0 ? [`${why}, so someone has to move their earlier sourcing to the right source: ${toPlace.join(", ")}.`] : []),
    ...(newComments ? [] : [`The tool can't tell which article comments are new, because the round ${record.round} sub doc doesn't say which ones it had. Look at all of them.`]),
  ];
  return { entries, deletedEarlier: new Set(deletedEarlier), round, warnings, previousWarnings: carryOver.warnings(), previous: carryOver.previous, newComments };
}

/**
 * What each row of a split citation has of its new text, when only the words of one row changed. Otherwise nothing shows where to cut it,
 * and every row shows all of it. If only some rows did, the next round would take the others for lines that someone shortened.
 */
function divideAgain(parts: PartOfBtl[], before: string, now: string): Map<PartOfBtl, PartOfBtl> {
  const shorter = Math.min(before.length, now.length);
  let [first, last] = [0, 0];
  while (first < shorter && before[first] === now[first]) first++;
  while (last < shorter - first && before.at(-1 - last) === now.at(-1 - last)) last++;
  const added = now.length - before.length;
  const endOf = ({ start, words }: PartOfBtl) => start + words.length;
  // What stands between two parts, or behind the last one, isn't in any row.
  const startAfter = (part: PartOfBtl) => Math.min(before.length, ...parts.filter(({ start }) => start > part.start).map(({ start }) => start));
  const changed = parts.find((part) => part.start <= first && before.length - last <= Math.max(endOf(part), startAfter(part)));
  if (!changed) return before === now ? new Map(parts.map((part) => [part, part])) : new Map();
  // Words that came in behind the part, such as in "at 8, 9", have to be in some row. A comma or a space doesn't.
  const [end, next] = [endOf(changed), startAfter(changed)];
  const wordsBehind = (text: string, to: number) => wordsIn(text.slice(end, to)).map(({ word }) => word).join(" ");
  const isBehind = first >= end;
  const words = !isBehind
    ? now.slice(changed.start, Math.max(end, before.length - last) + added).trimEnd()
    : wordsBehind(before, next) === wordsBehind(now, next + added)
      ? changed.words
      : now.slice(changed.start, next + added).trimEnd();
  return new Map(parts.map((part) => [part, part === changed ? { ...part, words } : { ...part, start: part.start + (part.start > changed.start ? added : 0) }]));
}

/** Moves marks on a whole BTL to one of its parts. */
function marksInPart(marks: Mark[], parts: string[], i: number): Mark[] {
  const from = parts.slice(0, i).join("").length;
  const source = parts[i]!;
  const textStarts = from + source.length - source.trimStart().length;
  const textEnds = from + source.trimEnd().length;
  return marks.flatMap((mark) => {
    const { start, words, before, after, format } = mark;
    const [first, last] = [
      Math.max(start, mark.runContext ? textStarts : from),
      Math.min(start + words.length, mark.runContext ? textEnds : from + source.length),
    ];
    if (first >= last) return [];
    const text = words.slice(first - start, last - start);
    const context = clipRunContext(mark, textStarts, textEnds, first, last);
    const own = context?.after.trim() ? text : text.trimEnd();
    if (!own) return [];
    const runContext = clipRunContext(mark, textStarts, textEnds, first, first + own.length);
    return [{ field: "BTL part" as const, start: first - from, words: own, before: first === start ? before : "", after: last === start + words.length ? after : "", ...(runContext && { runContext }), format }];
  });
}

/** A source of the previous round, with what people put in its row. */
type OldSource = Required<Pick<EntrySource, "signOffs" | "content" | "added">> & { source: RecordedSource; rowContent: RowContent; groupId?: number; fromNumber?: number; localIndex?: number; localCount?: number };

const hasToBePlaced = (source: EntrySource) => source.oldPart !== undefined && !source.isRemoved && hasSourcing(source);
/** Whether nobody has checked the proof since its citation changed. Someone who has can also delete the line that asks for it. */
const stillToCheck = (content: RowContent, signOffs: SignOff[]) => content.mustCheckProof === true && !JOBS.every((job) => lastAsked(signOffs, job).some(isDone));

/** Makes IDs that no footnote or source has had in any round. The record keeps the deleted ones, so none is used again. */
function idsAfter({ footnotes }: SubDocRecord): { footnote: () => string; source: () => string } {
  const last = (ids: string[]) => ids.reduce((highest, id) => Math.max(highest, Number(id.slice(1))), 0);
  let lastFootnote = last(footnotes.map(({ id }) => id));
  let lastSource = last(footnotes.flatMap(({ sources }) => sources.map(({ id }) => id)));
  return { footnote: () => footnoteId(++lastFootnote), source: () => sourceId(++lastSource) };
}

function wrongFileWarnings(changes: Change[], deletedCount: number, previousRound: number, restored: number): string[] {
  if (restored === changes.length) return [];
  if (changes.some(({ label }) => label === "Unsure") && changes.every(({ label }) => label === "New" || label === "Unsure")) {
    if (restored) return [`No footnote in this draft could be matched with certainty to an active footnote in round ${previousRound}. Check that both files are for the same article.`];
    return ["No footnote in this draft could be matched with certainty. Check that both files are for the same article."];
  }
  if (changes.every(({ label }) => label === "New") && deletedCount > 0) {
    if (restored) return [`No footnote in this draft matches an active footnote in round ${previousRound}. Check that both files are for the same article.`];
    return [`No footnote in this draft matches one in the round ${previousRound} sub doc. Check that both files are for the same article.`];
  }
  if (changes.every(({ label }) => label === "Unchanged") && deletedCount === 0) {
    return [`Every footnote in this draft is the same as in round ${previousRound}. Check that you selected the new draft.`];
  }
  return [];
}
