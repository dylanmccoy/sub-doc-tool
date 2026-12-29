import { version } from "../package.json";
import type { Footnote } from "./draft-reader";
import type { FormattedText } from "./formatted-text";

/** The namespace that tells the record apart from other data in a Word file. It must never change. */
export const RECORD = "urn:sub-doc-tool:record";
/** Raise this when an older version of the tool would misread the record. */
const FORMAT = 1;

/** What a sub doc remembers for later rounds. People don't see it, and nothing they do in Word changes it. */
export interface SubDocRecord {
  format: typeof FORMAT;
  /** The version of the tool that made the sub doc. */
  toolVersion: string;
  round: number;
  settings: { showFullSentence: boolean; customFields: string[] };
  /** The skeleton, in the order of the entries. */
  footnotes: RecordedFootnote[];
}

export interface RecordedFootnote extends Omit<Footnote, "sources"> {
  /** Stays the same in every round, whatever the footnote's number is. */
  id: string;
  sources: RecordedSource[];
}

export interface RecordedSource extends FormattedText {
  /** Stays the same in every round, and no other source in the sub doc has it, even in another footnote. */
  id: string;
  /** The people assigned when the round was created. The visible sign-offs say who really did the work. */
  cc: string[];
  qc: string[];
  /** The fingerprint of each screenshot the tool put in the source's row, in order. */
  screenshots: string[];
}

export const newRecord = (content: Omit<SubDocRecord, "format" | "toolVersion">): SubDocRecord => ({
  format: FORMAT,
  toolVersion: version,
  ...content,
});

/** Only plain characters are left as they are, so that nothing Word does to text or XML can change the rest. */
export const recordToXml = (record: SubDocRecord) => {
  const json = JSON.stringify(record).replace(/[^ -~]|[<>&]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`);
  return `<record xmlns="${RECORD}">${json}</record>`;
};
