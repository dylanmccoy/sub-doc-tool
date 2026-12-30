import { findCrossReferences } from "./cross-references";
import type { Entry } from "./entry";
import { lines, slice, type FormattedText } from "./formatted-text";
import { isDeleted } from "./labels";
import { bookmark, formattedRuns, link } from "./markup";

/** The start or end of something that covers part of a text, as an offset into it. */
export interface Anchor {
  at: number;
  isEnd: boolean;
  xml: string;
}

/** The runs of part of a text, with the anchors in it at their places. */
export function runsWithAnchors(content: FormattedText, start: number, end: number, anchors: Anchor[], style?: string): string {
  const inside = anchors.filter((one) => (one.isEnd ? start < one.at && one.at <= end : start <= one.at && one.at < end)).sort((a, b) => a.at - b.at || Number(b.isEnd) - Number(a.isEnd));
  let at = start;
  const before = inside.map((one) => formattedRuns(slice(content, at, (at = one.at)), style) + one.xml).join("");
  return before + formattedRuns(slice(content, at, end), style);
}

/** The name of the bookmark on the index's heading. */
export const INDEX = "Index";
/** The name of the bookmark on an entry's heading, with the entry's position in the sub doc. */
export const ENTRY_BOOKMARK = /^Entry_(\d+)$/;

/**
 * Makes every bookmark in a sub doc, since each needs its own ID. Links go to the ones on the index and on the heading of
 * each entry. The others are hidden markers.
 */
export class Bookmarks {
  /** The index has 0. */
  private readonly ids = new Map<Entry, number>();
  private lastId: number;

  constructor(private readonly entries: Entry[]) {
    // By position, because a draft can give two footnotes the same number, and Word drops a second bookmark with the same name.
    entries.forEach((entry, i) => this.ids.set(entry, i + 1));
    this.lastId = entries.length;
  }

  markIndex = (runs: string) => bookmark(0, INDEX, runs);
  linkToIndex = (runs: string) => link(INDEX, runs);
  markEntry = (entry: Entry, runs: string) => bookmark(this.ids.get(entry)!, this.nameOf(entry), runs);
  /** Marks a place that no link goes to. */
  mark = (name: string, runs: string) => bookmark(++this.lastId, name, runs);
  linkToEntry = (entry: Entry, runs: string) => link(this.nameOf(entry), runs);
  /** The bookmark on the heading of a footnote's entry. */
  nameFor = (footnoteId: string) => {
    const entry = this.entries.find(({ id }) => id === footnoteId);
    return entry && this.nameOf(entry);
  };
  /** Gives a bookmark that people made its own ID. */
  newId = () => ++this.lastId;
  private nameOf = (entry: Entry) => `Entry_${this.ids.get(entry)}`;

  /**
   * The runs of each line of a text in an entry, with links where it refers to a footnote that has an entry. The text of a
   * deleted footnote and an old part of a BTL have none, because their numbers are the ones of an earlier round. Anchors go in at
   * their places.
   */
  linkedLines(content: FormattedText, isOld: boolean, anchors: Anchor[] = []): string[] {
    const references = (isOld ? [] : findCrossReferences(content.text)).flatMap(({ start, end, footnote }) => {
      const [entry, another] = this.entries.filter((one) => one.number === footnote && !isDeleted(one));
      return entry && !another ? [{ start, end, entry }] : [];
    });
    const runsOf = (start: number, end: number, style?: string) => runsWithAnchors(content, start, end, anchors, style);
    let lineStart = 0;
    return lines(content).map((line) => {
      const lineEnd = lineStart + line.text.length;
      let at = lineStart;
      let runs = "";
      for (const { start, end, entry } of references) {
        const [from, to] = [Math.max(start, lineStart), Math.min(end, lineEnd)];
        if (from >= to) continue;
        runs += runsOf(at, from) + this.linkToEntry(entry, runsOf(from, to, "CrossReference"));
        at = to;
      }
      runs += runsOf(at, lineEnd);
      lineStart = lineEnd + 1;
      return runs;
    });
  }
}
