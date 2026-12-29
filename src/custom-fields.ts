import { LeadError } from "./lead-error";
import { tidy } from "./typed-text";

/** Names already used in entries, in this version or a planned one. */
const TAKEN = ["atl", "btl", "full sentence", "cc", "qc", "sourcing"];

/** The names of the custom fields, without blank ones. */
export function readCustomFields(typed: string[]): string[] {
  const names = typed.map(tidy).filter(Boolean);
  const seen = new Set<string>();
  for (const name of names) {
    const key = name.toLowerCase();
    if (TAKEN.includes(key)) {
      throw new LeadError(`Entries already have a field named “${name}”. Give the custom field a different name.`);
    }
    if (seen.has(key)) {
      throw new LeadError(`The custom field “${name}” is listed more than once. Give each custom field a different name.`);
    }
    seen.add(key);
  }
  return names;
}
