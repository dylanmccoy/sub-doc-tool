import { lines, trim, type FormattedText } from "./formatted-text";
import type { RecordedFootnote } from "./record";

/** What the tool writes in a source's row. The reader uses the same words to tell them from what people add. */

/** The style of the fields' names, which people's own text doesn't have. */
export const NAME_STYLE = "FieldLabel";
/** The gap between a field's name and its text. */
export const GAP = "  ";
export const NOTES = "Notes";
export const NO_PROOF = "No proof yet. Paste the screenshot over this line.";
export const SIGN_OFF_HEADER = ["Round", "Job", "Who", "Date done"];
/** What a blank name or date shows until someone types. */
export const PROMPTS = { name: "Unassigned: type a name", date: "pick a date" };

/** The gap between the parts of a heading. */
export const HEADING_GAP = "   ";

/** An entry's heading: its number, then what happened to it and why, if this isn't round 1. */
export function headingParts({ number, change }: Pick<RecordedFootnote, "number" | "change">): [title: string, label?: string, reason?: string] {
  if (!change) return [`FN ${number}`];
  const { previousNumber = number, label, reason } = change;
  return [`FN ${number}${previousNumber === number ? "" : ` (was ${previousNumber})`}`, label, reason];
}

export interface ToolField {
  name: string;
  content: FormattedText;
  /** The style of its paragraphs, if it isn't the normal one. */
  style?: string;
}

/** The fields above the sign-offs, which come from the draft. The last one is the part of the BTL that cites the source. */
export function toolFields(footnote: Omit<RecordedFootnote, "id" | "sources">, sources: FormattedText[], index: number, showFullSentence: boolean): ToolField[] {
  const { number, atl, fullSentence, btl, formats } = footnote;
  const orWhyNot = (content: FormattedText, why: string) => (content.text ? content : { text: why, formats: [] });
  const noBtl = "(This footnote has no visible text.)";
  const whyNoAtl = fullSentence
    ? "(This footnote comes before all the text in its paragraph.)"
    : "(This footnote's paragraph has no visible text.)";
  return [
    // The number is on every row, because a tall screenshot can push a row to a page without the heading.
    { name: `FN ${number} ATL`, content: orWhyNot({ text: atl, formats: formats.atl }, whyNoAtl), style: "ATL" },
    ...(index === 0 ? [{ name: "BTL", content: orWhyNot({ text: btl, formats: formats.btl }, noBtl) }] : []),
    ...(showFullSentence && fullSentence !== atl
      ? [{ name: "Full sentence", content: { text: fullSentence, formats: formats.fullSentence } }]
      : []),
    // A part can hold several sources, when it isn't certain where one ends, or none. So its name doesn't count sources.
    { name: `BTL part ${index + 1} of ${sources.length}`, content: orWhyNot(trim(sources[index]!), noBtl), style: "BTLPart" },
  ];
}

/** The lines a field takes up, as plain text. */
export const plainLines = ({ name, content }: ToolField) =>
  lines(content).map(({ text }, i) => (i === 0 ? name + GAP + text : text));
