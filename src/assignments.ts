/** One line of the lead's CC or QC list, as typed. */
export interface AssignmentInput {
  person: string;
  /** Footnote numbers and ranges, such as "1-40, 75". */
  footnotes: string;
}

interface Range {
  first: number;
  last: number;
}

/** Who does one job, CC or QC. */
export class Assignments {
  private readonly people = new Map<string, Range[]>();

  constructor(inputs: AssignmentInput[]) {
    for (const { person, footnotes } of inputs) {
      this.people.set(person, [...(this.people.get(person) ?? []), ...readRanges(footnotes)]);
    }
  }

  /** The people assigned to a footnote, in the order the lead entered them. */
  for(footnote: number): string[] {
    return [...this.people]
      .filter(([, ranges]) => ranges.some(({ first, last }) => first <= footnote && footnote <= last))
      .map(([person]) => person);
  }
}

function readRanges(text: string): Range[] {
  return text.split(",").map((part) => {
    const [first, last = first] = part.split("-").map(Number);
    return { first: first!, last: last! };
  });
}
