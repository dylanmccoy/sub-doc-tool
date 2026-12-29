import type { Entry } from "./entry";
import { bookmark, link } from "./markup";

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
}
