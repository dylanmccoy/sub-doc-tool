import { atlOrWhyNot } from "./entry";
import { lines, trim, type FormattedText } from "./formatted-text";
import { DELETED_TITLE, isDeleted } from "./labels";
import { currentSources, type RecordedFootnote, type RecordedSource, type SubDocRecord } from "./record";

/** What the tool writes in a source's row. The reader uses the same words to tell them from what people add. */

/** Who the tool's own comments are from. */
export const TOOL_AUTHOR = "sub-doc-tool";
/** The style of the fields' names, which people's own text doesn't have. */
export const NAME_STYLE = "FieldLabel";
/** The gap between a field's name and its text. */
export const GAP = "  ";
export const NOTES = "Notes";
export const NO_PROOF = "No proof yet. Paste the screenshot over this line.";
/** In place of NO_PROOF after round 1, because the tool isn't always certain that a footnote was edited. Its old version is then a deleted footnote. */
export const NEW_PROOF = "No proof yet. If this footnote was edited, look for its proof under “Deleted footnotes” at the end. If there is none, paste the screenshot over this line.";
/** In the new rows of a footnote whose BTL changed or may mean another source now, when its entry has sourcing that someone has to place. */
export const EDITED_PROOF = "No proof yet. The BTL changed or may mean another source now, so look first in the rows below that someone has to place, then in the earlier sub docs. If there is none, paste the screenshot over this line.";
/** In a row with the sourcing for an old part of the BTL. */
export const TO_PLACE =
  "Someone has to place this. It was added for what this footnote cited in an earlier round. Move what still fits to the row of the right source. " +
  "Leave the rest here, or delete this row if nobody needs the rest.";
/** Versions 0.13.0 to 0.15.0 wrote this. */
const EARLIER_TO_PLACE =
  "Someone has to place this. It was added for what this footnote cited in an earlier round. Move what still fits to the row of the right source, and leave the rest here.";
/** In such a row when it only shows who had the old part, or what a copy of the row is about. */
export const NOTHING_TO_PLACE = "This row is for what this footnote cited in an earlier round. It has nothing that someone has to place.";
/** In such a row when the footnote certainly doesn't cite its source any more. */
export const NOT_CITED = "This source is no longer cited in this footnote. Its sourcing from an earlier round stays here, and nobody has to place it.";
/** What an old part's row says first. */
export const OLD_PROMPTS = [TO_PLACE, EARLIER_TO_PLACE, NOTHING_TO_PLACE, NOT_CITED];
/** Beside the proof of a source whose citation changed, such as its page. */
export const CHECK_PROOF = "This part of the BTL changed after this proof was added. Check that the proof still fits, and then delete this line.";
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
export const EARLIER_PROOF = "Screenshots and notes from earlier rounds aren't in this file. Look in the earlier sub docs first. If there is no proof there, paste the screenshot over this line.";
const EARLIER_DELETED_PROOF = "Screenshots and notes from earlier rounds aren't in this file. If there were any, they are in the earlier sub docs.";
/** What a source's row says until someone pastes a screenshot. */
export const PROOF_PROMPTS = [NO_PROOF, NEW_PROOF, EDITED_PROOF, MISSING_PROOF, EARLIER_MISSING_PROOF, LOST_PROOF, DELETED_PROOF, EARLIER_PROOF, EARLIER_DELETED_PROOF];
/** What a row says once its footnote is deleted, because nobody has to paste anything there now. A screenshot can be beside its notes. */
export function deletedPrompt(prompt: string, hasObjectOnLeft = false): string | undefined {
  if ([MISSING_PROOF, EARLIER_MISSING_PROOF, LOST_PROOF].includes(prompt)) return prompt;
  if (hasObjectOnLeft) return undefined;
  return [EARLIER_PROOF, EARLIER_DELETED_PROOF].includes(prompt) ? EARLIER_DELETED_PROOF : DELETED_PROOF;
}
/** A returning entry once again has work to do. Keep warnings about missing proof. */
export function restoredPrompt(prompt: string): string {
  if (prompt === DELETED_PROOF) return NO_PROOF;
  return prompt === EARLIER_DELETED_PROOF ? EARLIER_PROOF : prompt;
}

export const SIGN_OFF_HEADER = ["Round", "Job", "Who", "Date done"];
/** What a blank name or date shows until someone types. */
export const PROMPTS = { name: "Unassigned: type a name", date: "pick a date" };

/** The gap between the parts of a heading. */
export const HEADING_GAP = "   ";
/** The parts of a sub doc after the entries, and what each one says first. */
export const DELETED = {
  title: DELETED_TITLE,
  about:
    "The tool found no match for these footnotes in a later draft. Each one has the number it had before, and its sourcing. A footnote " +
    "that was edited can be here too, if the tool wasn't certain which one it is now. Its new version then has an entry of its own, " +
    "without the sourcing.",
};
export const UNPLACED = {
  title: "Unplaced",
  about:
    "The tool can't tell which footnote these belong to. People put them outside the entries of an earlier sub doc, or part of that " +
    "sub doc was damaged. Move each one to its entry, or delete it.",
};
/** The article comments that aren't in any entry. */
export const OTHER_COMMENTS = {
  title: "Other article comments",
  about:
    "The tool found no entry for these article comments. Each has a line that says what it was on in the article, as far as the tool can tell. " +
    "The next round makes this section again from its draft, so don't add anything here.",
};
export const SECTIONS = [DELETED, OTHER_COMMENTS, UNPLACED];
/** What earlier versions wrote outside the entries in other words. Nobody typed it. */
export const EARLIER_WORDS = [
  "Don't use this sub doc for real work yet, and keep the earlier sub docs. When this version of the tool isn't certain that a " +
    "footnote was edited, its old version is labeled Deleted and has the sourcing, and its new version is labeled New. When it " +
    "isn't certain which source some sourcing belongs to, someone has to move it to the right one.",
  "Don't use this sub doc for real work yet, and keep the earlier sub docs. When this version of the tool isn't certain that a " +
    "footnote was edited, its old version is labeled Deleted and has the sourcing, and its new version is labeled New. When it " +
    "isn't certain which source some sourcing belongs to, someone has to move it to the right one. The tool also doesn't carry over sub doc comments.",
  "Don't use this sub doc for real work yet, and keep the earlier sub docs. When this version of the tool isn't certain that a " +
    "footnote was edited, its old version is labeled Deleted and has the sourcing, and its new version is labeled New. When a BTL changed " +
    "or may mean another source now, someone has to move the sourcing to the right source. The tool also doesn't carry over sub doc comments.",
  "Don't use this sub doc for real work yet. This version of the tool doesn't carry over screenshots, notes or sub doc comments from " +
    "earlier rounds, so keep the earlier sub docs. It also can't recognize a footnote that was edited: its old version is " +
    "labeled Deleted and its new version is labeled New.",
  "The tool found no match for these footnotes in a later draft. Each one has the number it had before. A footnote that was " +
    "edited is here too, because this version of the tool can't recognize it yet. Its new version has an entry of its own.",
  "People put these outside the entries of an earlier sub doc, such as in its index, so the tool can't tell which footnote they belong " +
    "to. Move each one to its entry, or delete it.",
  "Don't use this sub doc for real work yet, and keep the earlier sub docs. This version of the tool can't recognize a footnote that " +
    "was edited: its old version is labeled Deleted and has the sourcing, and its new version is labeled New. It also doesn't carry over " +
    "sub doc comments.",
  "The tool found no match for these footnotes in a later draft. Each one has the number it had before, and its sourcing. A footnote " +
    "that was edited is here too, because this version of the tool can't recognize it yet. Its new version has an entry of its own, " +
    "without the sourcing.",
];

/** The link at the end of every heading. */
export const BACK_TO_INDEX = "Back to index";

/** A footnote's name in its entry. A deleted one can have the same number as another footnote has now. */
const nameOf = (footnote: Pick<RecordedFootnote, "number" | "change">) => `${isDeleted(footnote) ? "Old FN" : "FN"} ${footnote.number}`;

/** The name of a part of a BTL that changed after a round. */
export const oldPartName = (part: number, partCount: number, round: number, fromNumber?: number) =>
  `${OLD_PART} ${part} of ${partCount}, round ${round}${fromNumber !== undefined ? ` (from old FN ${fromNumber})` : ""}`;
export const OLD_PART = "Old BTL part";
/** The name of the field with the full citation that an "Id." in an old part meant. */
export const MEANT = "It cited";
/** The name of the field showing which old footnote a combined source came from. */
export const FROM_OLD_FN = "From old footnote";

/** The name of the ATL in each of its rows. */
export const atlName = (footnote: Pick<RecordedFootnote, "number" | "change">) => `${nameOf(footnote)} ATL`;

/** An entry's heading: its number, then what happened to it and why, if this isn't round 1. */
export function headingParts(footnote: Pick<RecordedFootnote, "number" | "change">): [title: string, label?: string, reason?: string] {
  const { number, change } = footnote;
  if (!change) return [nameOf(footnote)];
  const { previousNumber = number, previousNumbers, label, reason } = change;
  // For an Unsure pair the reason already names the possible old footnote(s).
  const was =
    label === "Unsure"
      ? ""
      : previousNumbers && previousNumbers.length > 1
        ? ` (was ${previousNumbers.join(", ")})`
        : previousNumber !== number
          ? ` (was ${previousNumber})`
          : "";
  return [nameOf(footnote) + was, label, reason];
}

/** What the lead knows a source by, such as "FN 4 (BTL part 1 of 2)" or "FN 4 (Old BTL part 1 of 2, round 1)". */
export function sourceName(footnote: Pick<RecordedFootnote, "change" | "number" | "sources">, at: number): string {
  const [name] = headingParts(footnote);
  const { oldPart } = footnote.sources[at]!;
  if (oldPart) return `${name} (${oldPart})`;
  const { length } = currentSources(footnote.sources);
  return length > 1 ? `${name} (BTL part ${at + 1} of ${length})` : name;
}

/** The name of the entry in a heading, such as "FN 4 (was 3)" or "FN 21 (was 20, 21)", also when someone changed its spaces. */
export const nameInHeading = (heading: string) => /^(?:Old )?FN \d+(?: \(was \d+(?:, \d+)*\))?(?=\s|$)/.exec(heading)?.[0] ?? heading.split(HEADING_GAP)[0]!;

export interface ToolField {
  /** What kind of field it is, in every round and row. */
  key: "ATL" | "BTL" | "Previous ATL" | "Previous BTL" | "Full sentence" | "Meant" | "From" | "BTL part";
  name: string;
  content: FormattedText;
  /** The style of its paragraphs, if it isn't the normal one. */
  style?: string;
}

/** The fields above the sign-offs, which come from the draft. The last one is the part of the BTL that cites the source, or did. */
export function toolFields(footnote: Omit<RecordedFootnote, "id" | "sources" | "added">, sources: (FormattedText & Pick<RecordedSource, "oldPart" | "meant" | "fromNote">)[], index: number, { showFullSentence, customFields }: SubDocRecord["settings"]): ToolField[] {
  const { atl, fullSentence, btl, formats } = footnote;
  const { previousAtl, previousBtl } = footnote.change ?? {};
  // A custom field from an older file can already have this name.
  const previous = (key: "Previous ATL" | "Previous BTL", content: FormattedText, style?: string): ToolField => {
    let name: string = key;
    while (customFields.some((custom) => custom.toLowerCase() === name.toLowerCase())) name += " (draft)";
    return { key, name, content, style };
  };
  const { oldPart, meant, fromNote } = sources[index]!;
  const partCount = currentSources(sources).length;
  const orWhyNot = (content: FormattedText) => (content.text ? content : { text: "(This footnote has no visible text.)", formats: [] });
  return [
    // The number is on every row, because a tall screenshot can push a row to a page without the heading.
    { key: "ATL", name: atlName(footnote), content: atlOrWhyNot(footnote), style: "ATL" },
    ...(index === 0 && previousAtl ? [previous("Previous ATL", previousAtl.text ? previousAtl : { text: "(No visible ATL.)", formats: [] }, "ATL")] : []),
    ...(index === 0 ? [{ key: "BTL" as const, name: "BTL", content: orWhyNot({ text: btl, formats: formats.btl }) }] : []),
    ...(index === 0 && previousBtl ? [previous("Previous BTL", orWhyNot(previousBtl))] : []),
    ...(showFullSentence && fullSentence !== atl
      ? [{ key: "Full sentence" as const, name: "Full sentence", content: { text: fullSentence, formats: formats.fullSentence } }]
      : []),
    ...(oldPart && meant ? [{ key: "Meant" as const, name: MEANT, content: { text: meant, formats: [] } }] : []),
    ...(fromNote !== undefined && !oldPart ? [{ key: "From" as const, name: FROM_OLD_FN, content: { text: `Old FN ${fromNote}`, formats: [] } }] : []),
    // A part can hold several sources, when it isn't certain where one ends, or none. So its name doesn't count sources.
    { key: "BTL part", name: oldPart ?? `BTL part ${index + 1} of ${partCount}`, content: orWhyNot(trim(sources[index]!)), style: "BTLPart" },
  ];
}

/** The lines a field takes up, as plain text. */
export const plainLines = ({ name, content }: Pick<ToolField, "name" | "content">) =>
  lines(content).map(({ text }, i) => (i === 0 ? name + GAP + text : text));
