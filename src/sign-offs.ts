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

/** The sign-offs that the tool wrote in a source's row: its own, or a blank one for each person assigned. */
export const writtenSignOffs = ({ cc, qc, signOffs }: { cc: string[]; qc: string[]; signOffs?: SignOff[] }, round: number): SignOff[] => signOffs ?? [...toSignOff(round, "CC", cc), ...toSignOff(round, "QC", qc)];

const YEAR = "(?<year>\\d{4}|['’]?\\d{2})";
const MONTH = "(?<month>0?[1-9]|1[0-2])";
const DAY = "(?<day>0?[1-9]|[12]\\d|3[01])";
const NAMED_MONTH = "(?<month>jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\\.?";
const NAMED_DAY = "(?:(?:mon|tue|tues|wed|wednes|thu|thur|thurs|fri|sat|satur|sun)(?:day)?\\.?,?\\s+)?";
const SEPARATOR = "(?<separator>[-/.])";
const DATES = [
  // "Oct 6, 2026", "Tuesday, October 6th" or "6 Oct. 2026"
  `${NAMED_DAY}${NAMED_MONTH}\\s*${DAY}(?:st|nd|rd|th)?(?:(?:,\\s*|\\s+)${YEAR})?`,
  `${NAMED_DAY}${DAY}(?:st|nd|rd|th|\\.)?[\\s-]*${NAMED_MONTH}(?:[\\s,-]+${YEAR})?`,
  // "10/6", "10/6/26", "6.10.2026" or "2026-10-06"
  `${NAMED_DAY}${MONTH}/${DAY}`,
  `${NAMED_DAY}${DAY}/${MONTH}`,
  `${NAMED_DAY}${MONTH}${SEPARATOR}${DAY}\\k<separator>${YEAR}`,
  `${NAMED_DAY}${DAY}${SEPARATOR}${MONTH}\\k<separator>${YEAR}`,
  `(?<year>\\d{4})${SEPARATOR}${MONTH}\\k<separator>${DAY}`,
].map((form) => new RegExp(`^${form}$`, "iu"));

const MONTH_NAMES = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
const MONTH_LENGTHS = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

function isCalendarDate(date: string): boolean {
  return DATES.some((form) => {
    const fields = form.exec(date)?.groups;
    if (!fields) return false;
    const month = Number(fields.month) || MONTH_NAMES.indexOf(fields.month!.slice(0, 3).toLowerCase()) + 1;
    const yearText = fields.year?.replace(/^['’]/, "");
    const year = Number(yearText);
    if (yearText === "0000") return false;
    // A yearless February 29 can be a date. With two year digits, an unknown century can be a leap century.
    const leap = yearText === undefined || (year % 4 === 0 && (yearText.length === 2 || year % 100 !== 0 || year % 400 === 0));
    const days = month === 2 && leap ? 29 : MONTH_LENGTHS[month - 1]!;
    return Number(fields.day) <= days;
  });
}

/** Finished work has a name and a date. Anything more than a date can mean that it isn't done, such as "by Oct 15". */
export const isDone = ({ name, date }: SignOff) => name !== "" && isCalendarDate(date);

/** What the tool adds to a date that it can't trust, so that it never counts as done in a later round either. */
export const UPDATED = "(from a date that Word kept updating)";
export const STRUCK_OUT = "(struck out)";

/** Starts the line above a table of sign-offs that someone pasted in a row. The next round knows the table by it. */
export const NOT_COUNTED = "These sign-offs don't count";
/** What the tool writes above such a table, with a round or a pattern for one. */
export const notCountedIn = (round: number | string) => `${NOT_COUNTED}, because in round ${round} they were in a table that isn't this row's own:`;

/** Why a sign-off with a date isn't finished, in words for the lead. */
export function whyNotDone(signOff: SignOff): string | undefined {
  const { date } = signOff;
  if (!date || isDone(signOff)) return undefined;
  if (date.endsWith(UPDATED)) return "the date updates itself";
  if (date.endsWith(STRUCK_OUT)) return "the date is crossed out";
  return isDone({ ...signOff, name: "Anyone" }) ? "there is no name" : `“${date}” isn't a date the tool can read`;
}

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
