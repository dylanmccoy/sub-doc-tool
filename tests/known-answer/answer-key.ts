/** What a correct comparison of two drafts must find. */
export interface AnswerKey {
  round1: { footnotes: Footnote[]; comments: ArticleComment[] };
  round2: { footnotes: AnsweredFootnote[]; comments: ArticleComment[] };
  /** Round 1 footnotes with no match in round 2. A combined footnote isn't here: its match lists both numbers. */
  deleted: { number: number; change: string }[];
}

export type Label = "New" | "Unsure" | "Changed" | "Minor" | "Renumbered" | "Unchanged";

/** A footnote as it reads with every tracked change accepted. */
export interface Footnote {
  number: number;
  /** Left out of a key made from a real article, where only the tool can work them out. */
  sentence?: string;
  atl?: string;
  /**
   * Each source, with the ";" or "." that ends it. Joined with spaces, they give the whole BTL. The tool may keep
   * neighbors together in one row, but must never divide one of these.
   */
  sources: string[];
  /** The key can't say where this footnote's sources end, so it lists its whole text as one. */
  sourcesUncertain?: true;
}

export interface AnsweredFootnote extends Omit<Footnote, "sources"> {
  sources: AnsweredSource[];
  /** The round 1 footnotes it matches: none if it is new, two if they were combined. */
  previous: number[];
  /** For a new footnote that was split off another: that footnote's round 1 number. */
  splitFrom?: number;
  label: Label;
  /**
   * Set when Unsure is acceptable too, with the round 1 footnotes it may then be matched to. Without this, Unsure is
   * wrong. An Unsure footnote needs new sign-offs on every source.
   */
  orUnsure?: { because: string; previous: number[] };
  /** What was done to it. */
  change: string;
}

/**
 * A round 1 source that no round 2 source names as its previous one was removed. Its sourcing stays in the entry of the
 * footnote it was in.
 */
export interface AnsweredSource {
  text: string;
  /** The same source in round 1, counting from 1 within its footnote. */
  previous?: { footnote: number; source: number };
  needsNewSignOffs: boolean;
}

export interface ArticleComment {
  /** The ID Word keeps for a comment between drafts. */
  durableId: string;
  author: string;
  date: string;
  text: string;
  /** The durable ID of the comment this replies to. */
  replyTo?: string;
  resolved: boolean;
  /** The words it is attached to. Empty if it is attached to only a footnote mark. */
  words: string;
  /** The footnotes whose entries should show it. */
  footnotes: number[];
}

export interface KnownAnswerPair {
  round1: Uint8Array;
  round2: Uint8Array;
  key: AnswerKey;
}
