import type { Job } from "./assignments";
import type { Footnote } from "./draft-reader";
import type { FormattedText } from "./formatted-text";
import type { RecordedFootnote, RecordedSource } from "./record";
import type { Screenshot } from "./screenshots";

export interface Entry extends Omit<Footnote, "sources">, Pick<RecordedFootnote, "id" | "change"> {
  sources: EntrySource[];
  /** The people assigned to the cite check. */
  cc: string[];
  /** The people assigned to the quote check. */
  qc: string[];
}

export interface EntrySource extends FormattedText, Pick<RecordedSource, "id"> {
  /** Goes on the right side of its row, in this order. */
  screenshots?: Screenshot[];
}

/** The sign-offs that each source asks for. A job with nobody assigned has one without a name. */
export function signOffsOf({ cc, qc }: Pick<Entry, "cc" | "qc">): { job: Job; person: string }[] {
  // Someone who is assigned with others signs off alone, so that it's clear who did the work.
  const signOffs = (job: Job, people: string[]) => (people.length > 0 ? people : [""]).map((person) => ({ job, person }));
  return [...signOffs("CC", cc), ...signOffs("QC", qc)];
}

export function atlOrWhyNot({ atl, fullSentence, formats }: Pick<Entry, "atl" | "fullSentence" | "formats">): FormattedText {
  if (atl) return { text: atl, formats: formats.atl };
  const why = fullSentence
    ? "(This footnote comes before all the text in its paragraph.)"
    : "(This footnote's paragraph has no visible text.)";
  return { text: why, formats: [] };
}
