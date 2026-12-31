import { Assignments, type AssignmentInput } from "./assignments";
import { applyBatchAssignments, listSignOffsToAssign, type BatchAssignment, type SignOffItem } from "./batch-assignments";
import type { Previous } from "./carry-over";
import type { OtherThread } from "./comment-places";
import type { UnsureChoices } from "./comparer";
import { readCustomFields } from "./custom-fields";
import { readDraft, type Footnote } from "./draft-reader";
import type { Entry } from "./entry";
import type { Label } from "./labels";
import { LeadError } from "./lead-error";
import { footnoteId, sourceId } from "./markers";
import { nextRound } from "./next-round";
import type { NewComment } from "./sub-doc-comments";
import { readSubDoc } from "./sub-doc-reader";
import { writeSubDoc, type SubDocSettings } from "./sub-doc-writer";

export interface CreateSubDocInput extends SubDocSettings {
  /** The bytes of the Word draft. They are never changed. */
  draft: Uint8Array;
  /**
   * The bytes of the current sub doc, to make the next round from it. They are never changed. The people and settings below
   * are only for round 1, because a later round takes them from the current sub doc.
   */
  previousSubDoc?: Uint8Array;
  /** For just the pairs returned by checkSettings for these files. Omit to leave all Unsure. */
  choices?: UnsureChoices;
  /** Who does the cite check. */
  cc?: AssignmentInput[];
  /** Who does the quote check. */
  qc?: AssignmentInput[];
  /** Batch assignments for unfinished or new sign-offs in a later round. */
  batchAssignments?: BatchAssignment[];
}

export interface UnsurePair {
  position: number;
  old: Pick<Footnote, "number" | "atl" | "btl">;
  current: Pick<Footnote, "number" | "atl" | "btl">;
}

export interface SettingsCheck {
  /** Only when there is previous text to compare. A lost record doesn't give the lead a choice. */
  unsure?: UnsurePair[];
  /** What the lead has to fix before a sub doc can be made. */
  problems: string[];
  /**
   * Footnotes with nobody or more than one person for CC or QC, and assignments that look like mistakes. It is always empty
   * after round 1.
   */
  assignmentWarnings: string[];
  /**
   * What is damaged or needs a look in the current sub doc. The lead decides whether to go on, and none of it stops
   * createSubDoc. It is always empty in round 1.
   */
  previousWarnings: string[];
  /** Round number that would be created. */
  round?: number;
  /** Sources and added rows with unfinished sign-offs in a later round. Undefined in round 1. */
  signOffsToAssign?: SignOffItem[];
  /** People who appear in sign-offs of the current sub doc, deduplicated and sorted. Undefined in round 1. */
  knownPeople?: string[];
}

export interface CreateSubDocResult {
  /** The bytes of the new Word sub doc. */
  subDoc: Uint8Array;
  round: number;
  /** With the footnotes deleted in this round and earlier ones. */
  entryCount: number;
  /** How many entries are of footnotes that were deleted in an earlier round. */
  deletedEarlier: number;
  /** How many of the other footnotes have each label. It is empty in round 1. */
  labels: Partial<Record<Label, number>>;
  /** How many article comments and replies the index lists, which are or may be new or edited. */
  newComments: number;
  /** Plain-language messages for the lead, with the {@link SettingsCheck.previousWarnings}. */
  warnings: string[];
  /** See {@link SettingsCheck}. */
  assignmentWarnings: string[];
}

/**
 * The one operation that makes a sub doc. It knows nothing about the page. Anything that can stop it, or that the lead
 * should see first, belongs in prepare, so that checkSettings shows it too.
 */
export function createSubDoc(input: CreateSubDocInput): CreateSubDocResult {
  const { entries, otherComments, deletedEarlier, round, settings, warnings, problems, assignmentWarnings, previousWarnings, previous, newComments } = prepare(input);
  if (problems.length > 0) throw new LeadError(problems.join("\n"));
  const labels: CreateSubDocResult["labels"] = {};
  for (const entry of entries) {
    if (!entry.change || deletedEarlier.has(entry)) continue;
    const { label } = entry.change;
    labels[label] = (labels[label] ?? 0) + 1;
  }
  const subDoc = writeSubDoc(entries, settings, round, { previous, otherComments, newComments });
  return { subDoc, round, entryCount: entries.length, deletedEarlier: deletedEarlier.size, labels, newComments: newComments?.length ?? 0, warnings: [...previousWarnings, ...warnings], assignmentWarnings };
}

/** Does the first half of createSubDoc, to show the lead what it would find while they fill in the settings. */
export function checkSettings(input: CreateSubDocInput): SettingsCheck {
  const { problems, assignmentWarnings, previousWarnings, entries, round, signOffsToAssign, knownPeople } = prepare(input);
  const unsure = entries.flatMap(({ change, number, atl, btl }, position) => {
    if (change?.label !== "Unsure" || change.previousNumber === undefined || !change.previousAtl || !change.previousBtl) return [];
    const old = { number: change.previousNumber, atl: change.previousAtl.text, btl: change.previousBtl.text };
    return [{ position, old, current: { number, atl, btl } }];
  });
  return { problems, assignmentWarnings, previousWarnings, ...(unsure.length && { unsure }), ...(round > 1 && { round, signOffsToAssign, knownPeople }) };
}

interface Prepared extends SettingsCheck {
  entries: Entry[];
  otherComments: OtherThread[];
  deletedEarlier: Set<Entry>;
  round: number;
  settings: SubDocSettings;
  warnings: string[];
  previous?: Previous;
  newComments?: NewComment[];
}

function prepare({ draft, previousSubDoc, choices, batchAssignments = [], ...settings }: CreateSubDocInput): Prepared {
  // The sub doc is read first, so that a mix-up of the two files is explained by its own message.
  const previous = previousSubDoc && readSubDoc(previousSubDoc);
  const read = readDraft(draft);
  const { footnotes, otherComments, warnings } = read;
  if (!previous) return { ...firstRound(footnotes, settings), otherComments, warnings, previousWarnings: [] };
  const next = nextRound(read, previous, choices);
  const { items: signOffsToAssign, people: knownPeople } = listSignOffsToAssign(next.entries, next.round);
  const entries = applyBatchAssignments(next.entries, next.round, batchAssignments);
  return {
    ...next,
    entries,
    otherComments,
    settings: previous.record.settings,
    warnings: [...next.warnings, ...warnings],
    problems: [],
    assignmentWarnings: [],
    signOffsToAssign,
    knownPeople,
  };
}

function firstRound(footnotes: Footnote[], { cc = [], qc = [], customFields = [], showFullSentence }: Omit<CreateSubDocInput, "draft">): Omit<Prepared, "warnings" | "otherComments" | "previousWarnings"> {
  const ccAssignments = new Assignments("CC", cc);
  const qcAssignments = new Assignments("QC", qc);
  const custom = readCustomFields(customFields);
  const numbers = footnotes.map((note) => note.number);
  let sourceCount = 0;
  return {
    entries: footnotes.map((note, i) => ({
      ...note,
      id: footnoteId(i + 1),
      sources: note.sources.map((source) => ({ ...source, id: sourceId(++sourceCount) })),
      cc: ccAssignments.peopleFor(note.number),
      qc: qcAssignments.peopleFor(note.number),
    })),
    deletedEarlier: new Set(),
    round: 1,
    settings: { showFullSentence, customFields: custom.names },
    problems: [...ccAssignments.problems, ...qcAssignments.problems, ...custom.problems],
    assignmentWarnings: [...ccAssignments.warningsFor(numbers), ...qcAssignments.warningsFor(numbers)],
  };
}
