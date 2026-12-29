import { Assignments, type AssignmentInput } from "./assignments";
import { readCustomFields } from "./custom-fields";
import { readDraft } from "./draft-reader";
import { LeadError } from "./lead-error";
import { footnoteId, sourceId } from "./markers";
import { writeSubDoc, type SubDocSettings } from "./sub-doc-writer";

export interface CreateSubDocInput extends SubDocSettings {
  /** The bytes of the Word draft. They are never changed. */
  draft: Uint8Array;
  /** Who does the cite check. */
  cc?: AssignmentInput[];
  /** Who does the quote check. */
  qc?: AssignmentInput[];
}

export interface SettingsCheck {
  /** What the lead has to fix before a sub doc can be made. */
  problems: string[];
  /** Footnotes with nobody or more than one person for CC or QC, and assignments that look like mistakes. */
  assignmentWarnings: string[];
}

export interface CreateSubDocResult {
  /** The bytes of the new Word sub doc. */
  subDoc: Uint8Array;
  entryCount: number;
  /** Plain-language messages for the lead. */
  warnings: string[];
  /** See {@link SettingsCheck}. */
  assignmentWarnings: string[];
}

/**
 * The one operation that makes a sub doc. It knows nothing about the page. Anything that can stop it, or that the lead
 * should see first, belongs in prepare, so that checkSettings shows it too.
 */
export function createSubDoc(input: CreateSubDocInput): CreateSubDocResult {
  const { entries, customFields, warnings, problems, assignmentWarnings } = prepare(input);
  if (problems.length > 0) throw new LeadError(problems.join("\n"));
  return {
    subDoc: writeSubDoc(entries, { showFullSentence: input.showFullSentence, customFields }),
    entryCount: entries.length,
    warnings,
    assignmentWarnings,
  };
}

/** Does the first half of createSubDoc, to show the lead what it would find while they fill in the settings. */
export function checkSettings(input: CreateSubDocInput): SettingsCheck {
  const { problems, assignmentWarnings } = prepare(input);
  return { problems, assignmentWarnings };
}

function prepare({ draft, cc = [], qc = [], customFields = [] }: CreateSubDocInput) {
  const { footnotes, warnings } = readDraft(draft);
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
    customFields: custom.names,
    warnings,
    problems: [...ccAssignments.problems, ...qcAssignments.problems, ...custom.problems],
    assignmentWarnings: [...ccAssignments.warningsFor(numbers), ...qcAssignments.warningsFor(numbers)],
  };
}
