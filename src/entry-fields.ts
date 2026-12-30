import { atlOrWhyNot } from "./entry";
import { lines, trim, type FormattedText } from "./formatted-text";
import { isDeleted } from "./labels";
import type { RecordedFootnote } from "./record";

/** What the tool writes in a source's row. The reader uses the same words to tell them from what people add. */

/** The style of the fields' names, which people's own text doesn't have. */
export const NAME_STYLE = "FieldLabel";
/** The gap between a field's name and its text. */
export const GAP = "  ";
export const NOTES = "Notes";
export const NO_PROOF = "No proof yet. Paste the screenshot over this line.";
/** In place of NO_PROOF, since an earlier sub doc may have some. The second is for a footnote that nobody works on now. */
export const EARLIER_PROOF = "Screenshots and notes from earlier rounds aren't in this file. Look in the earlier sub docs first. If there is no proof there, paste the screenshot over this line.";
export const DELETED_PROOF = "Screenshots and notes from earlier rounds aren't in this file. If there were any, they are in the earlier sub docs.";
export const SIGN_OFF_HEADER = ["Round", "Job", "Who", "Date done"];
/** What a blank name or date shows until someone types. */
export const PROMPTS = { name: "Unassigned: type a name", date: "pick a date" };

/** The gap between the parts of a heading. */
export const HEADING_GAP = "   ";
/** What comes before the entries of deleted footnotes. */
export const DELETED_TITLE = "Deleted footnotes";
export const DELETED_ABOUT =
  "The tool found no match for these footnotes in a later draft. Each one has the number it had before. A footnote that was " +
  "edited is here too, because this version of the tool can't recognize it yet. Its new version has an entry of its own.";

/** The link at the end of every heading. */
export const BACK_TO_INDEX = "Back to index";

/** A footnote's name in its entry. A deleted one can have the same number as another footnote has now. */
const nameOf = (footnote: Pick<RecordedFootnote, "number" | "change">) => `${isDeleted(footnote) ? "Old FN" : "FN"} ${footnote.number}`;

/** An entry's heading: its number, then what happened to it and why, if this isn't round 1. */
export function headingParts(footnote: Pick<RecordedFootnote, "number" | "change">): [title: string, label?: string, reason?: string] {
  const { number, change } = footnote;
  if (!change) return [nameOf(footnote)];
  const { previousNumber = number, label, reason } = change;
  return [`${nameOf(footnote)}${previousNumber === number ? "" : ` (was ${previousNumber})`}`, label, reason];
}

export interface ToolField {
  /** What kind of field it is, in every round and row. */
  key: "ATL" | "BTL" | "Full sentence" | "BTL part";
  name: string;
  content: FormattedText;
  /** The style of its paragraphs, if it isn't the normal one. */
  style?: string;
}

/** The fields above the sign-offs, which come from the draft. The last one is the part of the BTL that cites the source. */
export function toolFields(footnote: Omit<RecordedFootnote, "id" | "sources">, sources: FormattedText[], index: number, showFullSentence: boolean): ToolField[] {
  const { atl, fullSentence, btl, formats } = footnote;
  const orWhyNot = (content: FormattedText) => (content.text ? content : { text: "(This footnote has no visible text.)", formats: [] });
  return [
    // The number is on every row, because a tall screenshot can push a row to a page without the heading.
    { key: "ATL", name: `${nameOf(footnote)} ATL`, content: atlOrWhyNot(footnote), style: "ATL" },
    ...(index === 0 ? [{ key: "BTL" as const, name: "BTL", content: orWhyNot({ text: btl, formats: formats.btl }) }] : []),
    ...(showFullSentence && fullSentence !== atl
      ? [{ key: "Full sentence" as const, name: "Full sentence", content: { text: fullSentence, formats: formats.fullSentence } }]
      : []),
    // A part can hold several sources, when it isn't certain where one ends, or none. So its name doesn't count sources.
    { key: "BTL part", name: `BTL part ${index + 1} of ${sources.length}`, content: orWhyNot(trim(sources[index]!)), style: "BTLPart" },
  ];
}

/** The lines a field takes up, as plain text. */
export const plainLines = ({ name, content }: ToolField) =>
  lines(content).map(({ text }, i) => (i === 0 ? name + GAP + text : text));
