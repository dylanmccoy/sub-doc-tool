import type { Footnote } from "./draft-reader";
import type { FormattedText } from "./formatted-text";
import type { RecordedFootnote, RecordedSource } from "./record";
import type { Screenshot } from "./screenshots";
import { toSignOff, type SignOff } from "./sign-offs";

export interface Entry extends Omit<Footnote, "sources">, Pick<RecordedFootnote, "id" | "change"> {
  sources: EntrySource[];
  /** The people assigned to the cite check. */
  cc: string[];
  /** The people assigned to the quote check. */
  qc: string[];
}

export interface EntrySource extends FormattedText, Pick<RecordedSource, "id" | "signOffs"> {
  /** What people typed in the custom fields, in the order of the lead's settings. */
  customFields?: string[];
  /** Goes on the right side of its row, in this order. */
  screenshots?: Screenshot[];
}

/** The sign-offs in a source's row: its own, or a blank one for each person assigned to the entry. */
export const signOffsOf = ({ cc, qc }: Pick<Entry, "cc" | "qc">, { signOffs }: Pick<EntrySource, "signOffs">, round: number): SignOff[] =>
  signOffs ?? [...toSignOff(round, "CC", cc), ...toSignOff(round, "QC", qc)];

export function atlOrWhyNot({ atl, fullSentence, formats }: Pick<Entry, "atl" | "fullSentence" | "formats">): FormattedText {
  if (atl) return { text: atl, formats: formats.atl };
  const why = fullSentence
    ? "(This footnote comes before all the text in its paragraph.)"
    : "(This footnote's paragraph has no visible text.)";
  return { text: why, formats: [] };
}
