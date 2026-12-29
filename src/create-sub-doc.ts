import { Assignments, type AssignmentInput } from "./assignments";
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
}

/** The one operation that all processing goes through. It knows nothing about the page. */
export function createSubDoc({ draft, cc = [], qc = [], ...settings }: CreateSubDocInput): CreateSubDocResult {
  const { footnotes, warnings } = readDraft(draft);
  const people = { cc: new Assignments(cc), qc: new Assignments(qc) };
  const entries = footnotes.map((note) => ({
    ...note,
    cc: people.cc.for(note.number),
    qc: people.qc.for(note.number),
  }));
  return { subDoc: writeSubDoc(entries, settings), entryCount: entries.length, warnings };
}
