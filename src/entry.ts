import type { Job } from "./assignments";
import type { Footnote } from "./draft-reader";
import type { FormattedText } from "./formatted-text";
import type { Label } from "./labels";

export interface Entry extends Footnote {
  /** The people assigned to the cite check. */
  cc: string[];
  /** The people assigned to the quote check. */
  qc: string[];
  /** How it differs from the previous round. Round 1 has none. */
  change?: Change;
}

export interface Change {
  label: Label;
  /** Its number in the previous round. */
  previousNumber?: number;
  /** What changed, in a few words. */
  reason?: string;
}

/** The sign-offs that each source asks for. A job with nobody assigned has one without a name. */
export function signOffsOf({ cc, qc }: Entry): { job: Job; person: string }[] {
  // Someone who is assigned with others signs off alone, so that it's clear who did the work.
  const signOffs = (job: Job, people: string[]) => (people.length > 0 ? people : [""]).map((person) => ({ job, person }));
  return [...signOffs("CC", cc), ...signOffs("QC", qc)];
}

export function atlOrWhyNot({ atl, fullSentence, formats }: Entry): FormattedText {
  if (atl) return { text: atl, formats: formats.atl };
  const why = fullSentence
    ? "(This footnote comes before all the text in its paragraph.)"
    : "(This footnote's paragraph has no visible text.)";
  return { text: why, formats: [] };
}
