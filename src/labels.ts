import type { FormattedText } from "./formatted-text";

/** What happened to a footnote since the previous round. An entry gets the first of these that applies. */
export type Label = "New" | "Unsure" | "Changed" | "Minor" | "Renumbered" | "Deleted" | "Unchanged";

/** How a footnote differs from the previous round. */
export interface Change {
  label: Label;
  /** Its number in the previous round. */
  previousNumber?: number;
  /** All old numbers when footnotes were combined into this one. */
  previousNumbers?: number[];
  /** What changed, in a few words. */
  reason?: string;
  /** Only the fields that differ from the previous draft. Never includes an earlier comparison. */
  previousAtl?: FormattedText;
  previousBtl?: FormattedText;
}

/** The entry of a deleted footnote keeps its old number, and nobody has work to do in it. */
export const isDeleted = ({ change }: { change?: Change }) => change?.label === "Deleted";

/** The heading of the section at the end with their entries. */
export const DELETED_TITLE = "Deleted footnotes";

/** The colors of each label. They only help to find one: a label is always written out too. */
export const LABEL_COLORS: Record<Label, { text: string; background: string }> = {
  New: { text: "1E6B34", background: "E2F2E6" },
  Unsure: { text: "7B2C83", background: "F3E5F5" },
  Changed: { text: "9A4A00", background: "FDEBD8" },
  Minor: { text: "5B5B00", background: "F7F5D7" },
  Renumbered: { text: "2F5597", background: "E3EBF7" },
  Deleted: { text: "A61C1C", background: "FBE4E4" },
  Unchanged: { text: "595959", background: "F2F2F2" },
};
