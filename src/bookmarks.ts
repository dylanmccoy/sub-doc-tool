import { findCrossReferences } from "./cross-references";
import type { Entry } from "./entry";
import { lines, slice, type FormattedText } from "./formatted-text";
import { bookmark, formattedRuns, link } from "./markup";

const INDEX = "Index";

/** The places in a sub doc that links go to: the index and the heading of each entry. */
export class Bookmarks {
  private readonly names = new Map<Entry, string>();

  constructor(private readonly entries: Entry[]) {
    // Named by position, because a draft can give two footnotes the same number, and Word drops a second bookmark with the same name.
    entries.forEach((entry, i) => this.names.set(entry, `Entry_${i + 1}`));
  }

  markIndex = (runs: string) => bookmark(0, INDEX, runs);
  linkToIndex = (runs: string) => link(INDEX, runs);
  markEntry = (entry: Entry, runs: string) => bookmark(this.entries.indexOf(entry) + 1, this.names.get(entry)!, runs);
  linkToEntry = (entry: Entry, runs: string) => link(this.names.get(entry)!, runs);

  /** The runs of each line of a text, with links where it refers to a footnote that has an entry. */
  linkedLines(content: FormattedText): string[] {
    const references = findCrossReferences(content.text).flatMap(({ start, end, footnote }) => {
      const [entry, another] = this.entries.filter(({ number }) => number === footnote);
      return entry && !another ? [{ start, end, entry }] : [];
    });
    let lineStart = 0;
    return lines(content).map((line) => {
      const lineEnd = lineStart + line.text.length;
      let at = lineStart;
      let runs = "";
      for (const { start, end, entry } of references) {
        const [from, to] = [Math.max(start, lineStart), Math.min(end, lineEnd)];
        if (from >= to) continue;
        runs += formattedRuns(slice(content, at, from)) + this.linkToEntry(entry, formattedRuns(slice(content, from, to), "CrossReference"));
        at = to;
      }
      runs += formattedRuns(slice(content, at, lineEnd));
      lineStart = lineEnd + 1;
      return runs;
    });
  }
}
