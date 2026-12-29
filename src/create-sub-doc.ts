import { Assignments, type AssignmentInput } from "./assignments";
import { readCustomFields } from "./custom-fields";
import { readDraft } from "./draft-reader";
import { writeSubDoc, type SubDocSettings } from "./sub-doc-writer";

export interface CreateSubDocInput extends SubDocSettings {
  /** The bytes of the Word draft. They are never changed. */
  draft: Uint8Array;
  /** Who does the cite check. */
  cc?: AssignmentInput[];
  /** Who does the quote check. */
  qc?: AssignmentInput[];
}

export interface CreateSubDocResult {
  /** The bytes of the new Word sub doc. */
  subDoc: Uint8Array;
  entryCount: number;
  /** Plain-language messages for the lead. */
  warnings: string[];
  /** Footnotes with nobody or more than one person for CC or QC, and assigned numbers the draft doesn't have. */
  assignmentWarnings: string[];
}

/** The one operation that all processing goes through. It knows nothing about the page. */
export function createSubDoc({ draft, cc = [], qc = [], customFields = [] }: CreateSubDocInput): CreateSubDocResult {
  const { footnotes, warnings } = readDraft(draft);
  const ccPeople = new Assignments("CC", cc);
  const qcPeople = new Assignments("QC", qc);
  const entries = footnotes.map((note) => ({ ...note, cc: ccPeople.for(note.number), qc: qcPeople.for(note.number) }));
  const numbers = footnotes.map((note) => note.number);
  return {
    subDoc: writeSubDoc(entries, { customFields: readCustomFields(customFields) }),
    entryCount: entries.length,
    warnings,
    assignmentWarnings: [...ccPeople.check(numbers), ...qcPeople.check(numbers)],
  };
}
