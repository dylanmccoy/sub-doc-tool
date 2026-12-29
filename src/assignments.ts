import { LeadError } from "./lead-error";
import { tidy } from "./typed-text";

/** One line of the lead's CC or QC list, as typed. */
export interface AssignmentInput {
  person: string;
  /** Footnote numbers and ranges, such as "1-40, 75". */
  footnotes: string;
}

export type Job = "CC" | "QC";

interface Range {
  /** As the lead typed it. */
  text: string;
  first: number;
  last: number;
}

/** Who does one job. */
export class Assignments {
  private readonly people = new Map<string, Range[]>();

  constructor(private readonly job: Job, inputs: AssignmentInput[]) {
    for (const input of inputs) {
      const person = tidy(input.person);
      const footnotes = tidy(input.footnotes).replace(/^[,; ]+$/, "");
      if (!person && !footnotes) continue;
      if (!footnotes) {
        throw new LeadError(`${person} has no footnotes under ${job}. Enter some, such as 1-40, 75, or clear the name.`);
      }
      if (!person) {
        throw new LeadError(`Footnotes ${footnotes} have no name under ${job}. Enter a name, or clear the footnotes.`);
      }
      const ranges = readRanges(footnotes, `entered for ${person} under ${job}`);
      this.people.set(person, [...(this.people.get(person) ?? []), ...ranges]);
    }
  }

  /** The people assigned to a footnote, in the order the lead entered them. */
  for(footnote: number): string[] {
    return [...this.people]
      .filter(([, ranges]) => ranges.some(({ first, last }) => first <= footnote && footnote <= last))
      .map(([person]) => person);
  }

  /** Lists footnotes with nobody or more than one person, and numbers the draft doesn't have. */
  check(footnotes: number[]): string[] {
    const byPeople = new Map<string, number[]>();
    for (const footnote of footnotes) {
      const people = this.for(footnote);
      if (people.length === 1) continue;
      const key = people.join("; ");
      byPeople.set(key, [...(byPeople.get(key) ?? []), footnote]);
    }
    const uneven = [...byPeople].map(([people, numbers]) =>
      people
        ? `${this.job}: more than one person for ${listNumbers(numbers)}: ${people}.`
        : `${this.job}: nobody for ${listNumbers(numbers)}.`,
    );
    const notInDraft = [...this.people].flatMap(([person, ranges]) =>
      ranges
        .filter(({ first, last }) => !footnotes.includes(first) || !footnotes.includes(last))
        .map(({ text }) => `${this.job}: ${person} has ${text}, but this draft's footnotes are ${listNumbers(footnotes)}.`),
    );
    return [...uneven, ...notInDraft];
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

function readRanges(footnotes: string, where: string): Range[] {
  const parts = footnotes.split(/[,;]/).map((part) => part.trim());
  return parts.filter(Boolean).map((part) => {
    const match = /^([1-9][0-9]*)(?: ?[-\u2010-\u2015\u2212] ?([1-9][0-9]*))?$/.exec(part);
    const first = Number(match?.[1]);
    const last = Number(match?.[2] ?? first);
    // "110-12" can mean 110 to 112, so a range that goes down is never guessed at.
    if (!match || last < first) {
      throw new LeadError(
        `“${part}”, ${where}, isn't a footnote number or range. Use numbers such as 1-40, 75, with the lower number first.`,
      );
    }
    return { text: part, first, last };
  });
}
