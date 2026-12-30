import { tidyName } from "./typed-text";

/** Names of the fields that the tool puts in entries, in this version or a planned one. */
const TAKEN = /^(?:previous [ab]tl|(?:fn \d+ )?atl|(?:old )?btl(?: part \d+ of \d+(?:, round \d+)?)?|full sentence|was|citation|cc|qc|notes|sourcing)$/;

/** Reads the names of the custom fields, leaving out blank ones, and lists problems the lead has to fix. */
export function readCustomFields(typed: string[]): { names: string[]; problems: string[] } {
  const problems: string[] = [];
  const names = typed.map(tidyName).filter(Boolean);
  const seen = new Set<string>();
  for (const name of names) {
    const key = name.toLowerCase();
    if (TAKEN.test(key)) {
      problems.push(`The tool reserves the name “${name}”. Give the custom field a different name.`);
    }
    if (seen.has(key)) {
      problems.push(`The custom field “${name}” is listed more than once. Give each custom field a different name.`);
    }
    seen.add(key);
  }
  return { names, problems };
}
