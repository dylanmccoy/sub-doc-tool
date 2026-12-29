import type { Job } from "./assignments";

/** One line of a source's sign-offs, as people see it. A name or date that nobody filled in is empty. */
export interface SignOff {
  round: string;
  job: Job;
  name: string;
  date: string;
  /** The date Word has stored for it, such as "2026-10-06". Word doesn't always store one, and it can differ. */
  storedDate?: string;
}

export const JOBS: Job[] = ["CC", "QC"];

/** A job for people to sign off. Someone who is assigned with others signs off alone, so that it's clear who did the work. */
export const toSignOff = (round: number, job: Job, people: string[]): SignOff[] =>
  (people.length > 0 ? people : [""]).map((name) => ({ round: String(round), job, name, date: "" }));

/** A date without a number, such as "soon", doesn't say when it was done. */
export const hasDate = ({ date }: SignOff) => /\d/.test(date);
export const isDone = (signOff: SignOff) => signOff.name !== "" && hasDate(signOff);

/** The names in the sign-offs for a job, once each. Someone has to fill in an empty one. */
export const namesIn = (signOffs: SignOff[], job: Job) => [...new Set(signOffs.filter((one) => one.job === job).map(({ name }) => name))];
