import { tidyName, tidyNumbers } from "./typed-text";

/** One line of the lead's CC or QC list, as typed. */
export interface AssignmentInput {
  person: string;
  /** Footnote numbers and ranges, such as "1-40, 75". */
  footnotes: string;
}

/** What people type when they mean that nobody is assigned. */
const NOBODY = /^(unassigned|not assigned|nobody|no[ -]one|none|tbd|tba|n\/a|[^\p{L}\p{N}]+)$/iu;

/** Whether a typed name means nobody is assigned, such as "Unassigned" or "TBD". */
export const isNobody = (name: string) => NOBODY.test(name);

export type Job = "CC" | "QC";

interface Range {
  /** As the lead typed it. */
  text: string;
  first: number;
  last: number;
}

/** Who does one job. */
export class Assignments {
  /** What the lead has to fix, such as a range the tool can't read. */
  readonly problems: string[] = [];
  /** By name without capitals, so that "ana" and "Ana" are one person. */
  private readonly people = new Map<string, { person: string; ranges: Range[] }>();

  constructor(private readonly job: Job, inputs: AssignmentInput[]) {
    for (const input of inputs) {
      const person = tidyName(input.person);
      const footnotes = tidyNumbers(input.footnotes).replace(/^[,; ]+$/, "");
      if (!person && !footnotes) continue;
      if (!footnotes) {
        this.problems.push(`${person} has no footnotes under ${job}. Enter some, such as 1-40, 75, or clear the name.`);
      } else if (!person) {
        this.problems.push(`Footnotes ${footnotes} have no name under ${job}. Enter a name, or clear the footnotes.`);
      } else {
        const ranges = this.readRanges(footnotes, person);
        if (NOBODY.test(person)) continue;
        const key = person.toLowerCase();
        const known = this.people.get(key) ?? { person, ranges: [] };
        known.ranges.push(...ranges);
        this.people.set(key, known);
      }
    }
  }

  private readRanges(footnotes: string, person: string): Range[] {
    const parts = footnotes.split(/[,;]/).map((part) => part.trim());
    return parts.filter(Boolean).flatMap((part) => {
      const match = /^([1-9][0-9]*)(?: ?[-\u2010-\u2015\u2212] ?([1-9][0-9]*))?$/.exec(part);
      const first = Number(match?.[1]);
      const last = Number(match?.[2] ?? first);
      // "110-12" can mean 110 to 112, so a range that goes down is never guessed at.
      if (match && first <= last) return [{ text: part, first, last }];
      this.problems.push(
        `“${part}”, entered for ${person} under ${this.job}, isn't a footnote number or range. Use numbers such as ` +
          "1-40, 75, with the lower number first.",
      );
      return [];
    });
  }

  /** The people assigned to a footnote, in the order the lead entered them. */
  peopleFor(footnote: number): string[] {
    return [...this.people.values()]
      .filter(({ ranges }) => ranges.some(({ first, last }) => first <= footnote && footnote <= last))
      .map(({ person }) => person);
  }

  /** Lists footnotes with nobody or more than one person, and entries in the lead's list that look like mistakes. */
  warningsFor(footnotes: number[]): string[] {
    const byPeople = new Map<string, number[]>();
    for (const footnote of footnotes) {
      const people = this.peopleFor(footnote);
      if (people.length === 1) continue;
      const key = people.join("; ");
      byPeople.set(key, [...(byPeople.get(key) ?? []), footnote]);
    }
    const uneven = [...byPeople].map(([people, numbers]) =>
      people
        ? `${this.job}: more than one person for ${listNumbers(numbers)}: ${people}.`
        : `${this.job}: nobody for ${listNumbers(numbers)}.`,
    );
    const notInDraft = [...this.people.values()].flatMap(({ person, ranges }) =>
      ranges
        .filter(({ first, last }) => !footnotes.includes(first) || !footnotes.includes(last))
        .map(({ text }) => `${this.job}: ${person} has ${text}, but this draft's footnotes are ${listNumbers(footnotes)}.`),
    );
    const severalInOne = [...this.people.values()]
      .filter(({ person }) => /[,;&/+]| and /i.test(person))
      .map(
        ({ person }) =>
          `${this.job}: “${person}” counts as one person. If it's more than one, give each a separate line.`,
      );
    return [...uneven, ...notInDraft, ...severalInOne];
  }
}

/** Writes numbers the way the lead types them, such as "1-3, 7". */
function listNumbers(numbers: number[]): string {
  const runs: [first: number, last: number][] = [];
  for (const number of numbers) {
    const run = runs.at(-1);
    if (run && number === run[1] + 1) run[1] = number;
    else runs.push([number, number]);
  }
  return runs.map(([first, last]) => (first === last ? first : `${first}-${last}`)).join(", ");
}
