import { readDraft } from "./draft-reader";
import { writeSubDoc } from "./sub-doc-writer";

export interface CreateSubDocInput {
  /** The bytes of the Word draft. They are never changed. */
  draft: Uint8Array;
}

export interface CreateSubDocResult {
  /** The bytes of the new Word sub doc. */
  subDoc: Uint8Array;
  entryCount: number;
  /** Plain-language messages for the lead. */
  warnings: string[];
}

/** The one operation that all processing goes through. It knows nothing about the page. */
export function createSubDoc({ draft }: CreateSubDocInput): CreateSubDocResult {
  const { footnotes, warnings } = readDraft(draft);
  return { subDoc: writeSubDoc(footnotes), entryCount: footnotes.length, warnings };
}
