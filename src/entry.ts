import type { Element } from "@xmldom/xmldom";
import type { Footnote } from "./draft-reader";
import { isBlank, wordsOf } from "./edit-paragraph";
import { EARLIER_PROOF, EDITED_PROOF, LOST_PROOF, NEW_PROOF, NO_PROOF, type ToolField } from "./entry-fields";
import type { FormattedText } from "./formatted-text";
import type { Mark } from "./marks";
import type { RecordedFootnote, RecordedSource } from "./record";
import type { Screenshot } from "./screenshots";
import { writtenSignOffs, type SignOff } from "./sign-offs";
import { elements, isW } from "./word-file";

export interface Entry extends Omit<Footnote, "sources">, Pick<RecordedFootnote, "id" | "change"> {
  sources: EntrySource[];
  /** The people assigned to the cite check. */
  cc: string[];
  /** The people assigned to the quote check. */
  qc: string[];
  /** Rows that people put above the first source. */
  added?: AddedRow[];
  /** What people put between the heading and the rows, and below the rows. */
  above?: Element[];
  below?: Element[];
  /** The fingerprints of the screenshots in those two. */
  screenshotsAround?: string[];
}

export interface EntrySource extends FormattedText, Pick<RecordedSource, "id" | "signOffs" | "oldPart" | "isRemoved" | "meant" | "fromNote"> {
  /** What people put in its row in an earlier round. */
  content?: RowContent;
  /** Rows that people added or split off below it. */
  added?: AddedRow[];
  /** Goes on the right side of its row, in this order. */
  screenshots?: Screenshot[];
}

/** What people put in a row, as Word stored it. None of it is from the draft, and none of it is a sign-off. */
export interface RowContent {
  /** Between the fields from the draft and the sign-offs. */
  aboveSignOffs: Element[];
  /** Lines in the table of sign-offs that aren't sign-offs. */
  oddLines: Element[];
  belowSignOffs: Element[];
  /** The custom fields and the notes, by name. The first element is the line with the name, without the name. */
  fields: Map<string, Element[]>;
  rightSide: Element[];
  /** What the right side says where there is no screenshot. */
  prompt?: string;
  /** The background that people gave the left and right side. */
  backgrounds: (Element | undefined)[];
  /** The fingerprints of its screenshots, in order. */
  screenshots: string[];
  /** The widths of its left and right side, if it has two cells. */
  widths?: [left: number, right: number];
  /** What people marked in the fields from the draft. */
  marks: Mark[];
  /** What it says of each part of the BTL that people left only some of. */
  parts: PartOfBtl[];
  /** The comments that people started on something in the row. */
  comments: CommentPlace[];
  /** The sign-offs of each table in it that doesn't count. */
  notCounted?: SignOff[][];
  /** Whether a screenshot or something like it is on the left side, such as in the notes. */
  hasObjectOnLeft?: boolean;
  /** Whether the citation changed after the proof was added, and someone has to check that the proof still fits. */
  mustCheckProof?: boolean;
}

/** Where a sub doc comment was in a row. */
export interface CommentPlace {
  /** Why the old BTL passage cannot be shown on the new draft. */
  explanation?: string;
  /** What the previous sub doc calls it. */
  id: string;
  /** The field from the draft that it was in, if people hadn't changed that line, and the words there that it was on. */
  on?: { sourceId: string; field: ToolField["key"]; start: number; words: string; /** It was also on something else. */ isPart: boolean; /** It started or ended inside a word. */ isInWord: boolean };
}

/** People split a row by leaving some of its part of the BTL in each new row. */
export interface PartOfBtl {
  sourceId: string;
  /** The words they left, as they are in the draft, and where those start in the part. */
  start: number;
  words: string;
  /** What someone typed in place of the first letter, and after the last one. */
  first?: string;
  after?: string;
  /** The whole lines as people left them. */
  lines: Element[];
}

export const NO_CONTENT: RowContent = { aboveSignOffs: [], oddLines: [], belowSignOffs: [], fields: new Map(), rightSide: [], backgrounds: [], screenshots: [], marks: [], parts: [], comments: [] };

/** Whether people put anything in a source's row or below it, or it says where to look for that. Sign-offs alone don't count. */
export function hasSourcing({ added = [], content }: Pick<EntrySource, "added" | "content">): boolean {
  if (!content) return added.length > 0;
  const { aboveSignOffs, oddLines, belowSignOffs, fields, rightSide, backgrounds, marks, parts, prompt } = content;
  const saysNothing = [undefined, NO_PROOF, EDITED_PROOF, NEW_PROOF, EARLIER_PROOF, LOST_PROOF].includes(prompt);
  const blocks = [...aboveSignOffs, ...belowSignOffs, ...[...fields.values()].flat(), ...rightSide];
  return !saysNothing || !blocks.every(isBlank) || added.length + oddLines.length + backgrounds.filter(Boolean).length + marks.length + parts.length > 0;
}

/** The lines that people wrote in a row, each once, without what the tool says about where they were. */
export function notesOf({ aboveSignOffs, oddLines, belowSignOffs, fields, rightSide }: RowContent): string[] {
  const blocks = [...aboveSignOffs, ...oddLines, ...belowSignOffs, ...[...fields.values()].flat(), ...rightSide];
  const lines = blocks.flatMap((block) => (isW(block, "p") ? [block] : elements(block, "p"))).map((p) => oneSpace(wordsOf(p)).replace(/^Someone [^:]* in round \d+: /, ""));
  return [...new Set(lines.filter(Boolean))];
}
export const oneSpace = (words: string) => words.replace(/\s+/g, " ").trim();

/** What a row had in the previous sub doc. Unless it is a source's own, people added, copied or split it off. */
export interface AddedRow {
  content: RowContent;
  /** Empty if it has none. */
  signOffs: SignOff[];
  /** The fields from the draft that it shows, because it was copied from the row of this source. */
  shown: { sourceId: string; fields: ToolField["key"][] }[];
}

export const addedRowsOf = ({ added = [], sources }: Pick<Entry, "added" | "sources">) => [...added, ...sources.flatMap((source) => source.added ?? [])];

/** The sign-offs in a source's row: its own, or a blank one for each person assigned to the entry. */
export const signOffsOf = ({ cc, qc }: Pick<Entry, "cc" | "qc">, { signOffs }: Pick<EntrySource, "signOffs">, round: number): SignOff[] =>
  writtenSignOffs({ cc, qc, signOffs }, round);

export function atlOrWhyNot({ atl, fullSentence, formats }: Pick<Entry, "atl" | "fullSentence" | "formats">): FormattedText {
  if (atl) return { text: atl, formats: formats.atl };
  const why = fullSentence
    ? "(This footnote comes before all the text in its paragraph.)"
    : "(This footnote's paragraph has no visible text.)";
  return { text: why, formats: [] };
}
