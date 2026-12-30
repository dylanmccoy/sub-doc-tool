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
/** In place of NO_PROOF after round 1, because an edited footnote's old version is a deleted footnote. */
export const NEW_PROOF = "No proof yet. If this footnote was edited, look for its proof under “Deleted footnotes” at the end. If there is none, paste the screenshot over this line.";
export const DELETED_PROOF = "This row had no screenshot when the footnote was deleted.";
/** For a source whose row was deleted, or merged with another. */
export const MISSING_PROOF =
  "The tool couldn't find this source's own row in the earlier sub doc. Look for its proof there, in the other rows of this sub doc, and under “Unplaced” if that is at the end. If there is none, paste the screenshot over this line.";
/** Version 0.10.0 wrote this. */
const EARLIER_MISSING_PROOF =
  "The tool couldn't find this source's own row in the earlier sub doc. Look for its proof there, and in the other rows here. If there is none, paste the screenshot over this line.";
/** For a footnote of a round whose sub doc had lost what the tool stored in it. */
export const LOST_PROOF =
  "The tool couldn't tell which sourcing belongs here. Look for it under “Unplaced” at the end. If there is none, paste the screenshot over this line.";
/** Version 0.9.0 wrote these where it left out sourcing, and they stay true. */
const EARLIER_PROOF = "Screenshots and notes from earlier rounds aren't in this file. Look in the earlier sub docs first. If there is no proof there, paste the screenshot over this line.";
const EARLIER_DELETED_PROOF = "Screenshots and notes from earlier rounds aren't in this file. If there were any, they are in the earlier sub docs.";
/** What a source's row says until someone pastes a screenshot. */
export const PROOF_PROMPTS = [NO_PROOF, NEW_PROOF, MISSING_PROOF, EARLIER_MISSING_PROOF, LOST_PROOF, DELETED_PROOF, EARLIER_PROOF, EARLIER_DELETED_PROOF];
/** What a row says once its footnote is deleted, because nobody has to paste anything there now. A screenshot can be beside its notes. */
export function deletedPrompt(prompt: string, hasObjectOnLeft = false): string | undefined {
  if ([MISSING_PROOF, EARLIER_MISSING_PROOF, LOST_PROOF].includes(prompt)) return prompt;
  if (hasObjectOnLeft) return undefined;
  return [EARLIER_PROOF, EARLIER_DELETED_PROOF].includes(prompt) ? EARLIER_DELETED_PROOF : DELETED_PROOF;
}
export const SIGN_OFF_HEADER = ["Round", "Job", "Who", "Date done"];
/** What a blank name or date shows until someone types. */
export const PROMPTS = { name: "Unassigned: type a name", date: "pick a date" };

/** The gap between the parts of a heading. */
export const HEADING_GAP = "   ";
/** The parts of a sub doc after the entries, and what each one says first. */
export const DELETED = {
  title: "Deleted footnotes",
  about:
    "The tool found no match for these footnotes in a later draft. Each one has the number it had before, and its sourcing. A footnote " +
    "that was edited is here too, because this version of the tool can't recognize it yet. Its new version has an entry of its own, " +
    "without the sourcing.",
};
export const UNPLACED = {
  title: "Unplaced",
  about:
    "The tool can't tell which footnote these belong to. People put them outside the entries of an earlier sub doc, or part of that " +
    "sub doc was damaged. Move each one to its entry, or delete it.",
};
export const SECTIONS = [DELETED, UNPLACED];
/** What earlier versions wrote outside the entries in other words. Nobody typed it. */
export const EARLIER_WORDS = [
  "Don't use this sub doc for real work yet. This version of the tool doesn't carry over screenshots, notes or sub doc comments from " +
    "earlier rounds, so keep the earlier sub docs. It also can't recognize a footnote that was edited: its old version is " +
    "labeled Deleted and its new version is labeled New.",
  "The tool found no match for these footnotes in a later draft. Each one has the number it had before. A footnote that was " +
    "edited is here too, because this version of the tool can't recognize it yet. Its new version has an entry of its own.",
  "People put these outside the entries of an earlier sub doc, such as in its index, so the tool can't tell which footnote they belong " +
    "to. Move each one to its entry, or delete it.",
];

/** The link at the end of every heading. */
export const BACK_TO_INDEX = "Back to index";

/** A footnote's name in its entry. A deleted one can have the same number as another footnote has now. */
const nameOf = (footnote: Pick<RecordedFootnote, "number" | "change">) => `${isDeleted(footnote) ? "Old FN" : "FN"} ${footnote.number}`;

/** The name of the ATL in each of its rows. */
export const atlName = (footnote: Pick<RecordedFootnote, "number" | "change">) => `${nameOf(footnote)} ATL`;

/** An entry's heading: its number, then what happened to it and why, if this isn't round 1. */
export function headingParts(footnote: Pick<RecordedFootnote, "number" | "change">): [title: string, label?: string, reason?: string] {
  const { number, change } = footnote;
  if (!change) return [nameOf(footnote)];
  const { previousNumber = number, label, reason } = change;
  return [`${nameOf(footnote)}${previousNumber === number ? "" : ` (was ${previousNumber})`}`, label, reason];
}

/** What the lead knows a source by, such as "FN 4 (BTL part 1 of 2)". */
export function sourceName(footnote: Pick<RecordedFootnote, "change" | "number" | "sources">, at: number): string {
  const [name] = headingParts(footnote);
  const { length } = footnote.sources;
  return length > 1 ? `${name} (BTL part ${at + 1} of ${length})` : name;
}

/** The name of the entry in a heading, such as "FN 4 (was 3)", also when someone changed its spaces. */
export const nameInHeading = (heading: string) => /^(?:Old )?FN \d+(?: \(was \d+\))?(?=\s|$)/.exec(heading)?.[0] ?? heading.split(HEADING_GAP)[0]!;

export interface ToolField {
  /** What kind of field it is, in every round and row. */
  key: "ATL" | "BTL" | "Full sentence" | "BTL part";
  name: string;
  content: FormattedText;
  /** The style of its paragraphs, if it isn't the normal one. */
  style?: string;
}

/** The fields above the sign-offs, which come from the draft. The last one is the part of the BTL that cites the source. */
export function toolFields(footnote: Omit<RecordedFootnote, "id" | "sources" | "added">, sources: FormattedText[], index: number, showFullSentence: boolean): ToolField[] {
  const { atl, fullSentence, btl, formats } = footnote;
  const orWhyNot = (content: FormattedText) => (content.text ? content : { text: "(This footnote has no visible text.)", formats: [] });
  return [
    // The number is on every row, because a tall screenshot can push a row to a page without the heading.
    { key: "ATL", name: atlName(footnote), content: atlOrWhyNot(footnote), style: "ATL" },
    ...(index === 0 ? [{ key: "BTL" as const, name: "BTL", content: orWhyNot({ text: btl, formats: formats.btl }) }] : []),
    ...(showFullSentence && fullSentence !== atl
      ? [{ key: "Full sentence" as const, name: "Full sentence", content: { text: fullSentence, formats: formats.fullSentence } }]
      : []),
    // A part can hold several sources, when it isn't certain where one ends, or none. So its name doesn't count sources.
    { key: "BTL part", name: `BTL part ${index + 1} of ${sources.length}`, content: orWhyNot(trim(sources[index]!)), style: "BTLPart" },
  ];
}

/** The lines a field takes up, as plain text. */
export const plainLines = ({ name, content }: Pick<ToolField, "name" | "content">) =>
  lines(content).map(({ text }, i) => (i === 0 ? name + GAP + text : text));
