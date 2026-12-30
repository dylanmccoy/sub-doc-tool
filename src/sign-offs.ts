import type { Job } from "./assignments";

/** One line of a source's sign-offs, as people see it. A name or date that nobody filled in is empty. */
export interface SignOff {
  round: string;
  job: Job;
  name: string;
  date: string;
  /** The date Word has stored for it, such as "2026-10-06". Word doesn't always store one, and it can differ. */
  storedDate?: string;
  /** The background that people gave some of its cells, by position. */
  backgrounds?: Record<string, string>;
}

/** The background of a sign-off shows whether someone still has to do it. */
export const NOT_DONE = "FFF8E5";
export const DONE = "FFFFFF";

export const JOBS: Job[] = ["CC", "QC"];

/** A job for people to sign off. Someone who is assigned with others signs off alone, so that it's clear who did the work. */
export const toSignOff = (round: number, job: Job, people: string[]): SignOff[] =>
  (people.length > 0 ? people : [""]).map((name) => ({ round: String(round), job, name, date: "" }));

const YEAR = "(?:\\d{4}|['’]?\\d{2})";
const MONTH = "(?:0?[1-9]|1[0-2])";
const DAY = "(?:0?[1-9]|[12]\\d|3[01])";
const NAMED_MONTH = "(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\\.?";
const NAMED_DAY = "(?:(?:mon|tue|tues|wed|wednes|thu|thur|thurs|fri|sat|satur|sun)(?:day)?\\.?,?\\s+)?";
const DATES = [
  // "Oct 6, 2026", "Tuesday, October 6th" or "6 Oct. 2026"
  `${NAMED_DAY}${NAMED_MONTH}\\s*${DAY}(?:st|nd|rd|th)?(?:(?:,\\s*|\\s+)${YEAR})?`,
  `${NAMED_DAY}${DAY}(?:st|nd|rd|th|\\.)?[\\s-]*${NAMED_MONTH}(?:[\\s,-]+${YEAR})?`,
  // "10/6", "10/6/26", "6.10.2026" or "2026-10-06"
  `${NAMED_DAY}(?:${MONTH}/${DAY}|${DAY}/${MONTH})`,
  `${NAMED_DAY}${MONTH}([-/.])${DAY}\\1${YEAR}`,
  `${NAMED_DAY}${DAY}([-/.])${MONTH}\\1${YEAR}`,
  `\\d{4}([-/.])${MONTH}\\1${DAY}`,
].map((form) => new RegExp(`^${form}$`, "iu"));

/** Finished work has a name and a date. Anything more than a date can mean that it isn't done, such as "by Oct 15". */
export const isDone = ({ name, date }: SignOff) => name !== "" && DATES.some((form) => form.test(date));

/** The sign-offs of a job from the last time that it was asked for. */
export function lastAsked(signOffs: SignOff[], job: Job): SignOff[] {
  const own = signOffs.filter((one) => one.job === job);
  const last = Math.max(...own.map(({ round }) => Number(round) || 0));
  return own.filter(({ round }) => (Number(round) || 0) === last);
}

/** Whether anyone has worked on a job since it was last asked for, by what they put in as its date. */
export const isWorkedOn = (signOffs: SignOff[], job: Job): boolean => lastAsked(signOffs, job).some(({ date }) => date !== "");

/** The names in the sign-offs for a job, once each. Someone has to fill in an empty one. */
export const namesIn = (signOffs: SignOff[], job: Job) => [...new Set(signOffs.filter((one) => one.job === job).map(({ name }) => name))];
