import type { Job } from "./assignments";
import type { Bookmarks } from "./bookmarks";
import { addedRowsOf, atlOrWhyNot, signOffsOf, type Entry } from "./entry";
import { NAME_STYLE, OTHER_COMMENTS } from "./entry-fields";
import { isDeleted, LABEL_COLORS } from "./labels";
import { cell, formattedRuns, inches, labelRun, paragraph, run, styledRun, table } from "./markup";
import { currentSources } from "./record";
import { isDone, namesIn } from "./sign-offs";
import { shorten, type NewComment } from "./sub-doc-comments";

const about = (round: number) =>
  "Click a footnote number to go to its entry. If a click doesn't work, hold Ctrl, or Command on a Mac, while you click. " +
  `This index is a snapshot. It shows round ${round} as it was when the round was created. It doesn't update as people work, so ` +
  "a sign-off listed here may already be done.";
/** Finds the round in the words above. */
export const ROUND_SHOWN = /It shows round (\d+) as it was/;
const NOT_READY =
  "Don't use this sub doc for real work yet, and keep the earlier sub docs. Check Unsure entries for earlier sourcing. " +
  "If the tool missed an edit, look under Deleted footnotes too. Move any misplaced sourcing to the right source.";
/** Shown where there is nothing to say, so that a cell never looks forgotten. */
export const NONE = "–";

/**
 * The front of a sub doc: who has work to do in this round, which article comments are new, then every footnote with what changed. Without the
 * comments, it leaves that part out. Null means that the tool can't tell which ones are new.
 */
export const writeIndex = (entries: Entry[], bookmarks: Bookmarks, round: number, newComments?: NewComment[] | null) =>
  paragraph(bookmarks.markIndex(run("Index", {})), "Heading2") +
  paragraph(run(about(round), {})) +
  (round > 1 ? paragraph(run(NOT_READY, {}), "NoProof") : "") +
  paragraph(run("Needs attention this round", {}), "Heading3") +
  needsAttention(entries, bookmarks, round) +
  (newComments === undefined ? "" : paragraph(run("New article comments", {}), "Heading3") + listComments(newComments, entries, bookmarks, round)) +
  paragraph(run("All footnotes", {}), "Heading3") +
  allFootnotes(entries, bookmarks, round);

const line = (runs: string) => paragraph(runs, "IndexLine");
const text = (words: string) => line(run(words, {}));

/** A table whose column names are repeated at the top of every page it runs on to. */
function indexTable(columns: { name: string; width: number }[], rows: { content: string; background?: string }[][]): string {
  const widths = columns.map(({ width }) => inches(width));
  const header = columns.map(({ name }, i) => cell(widths[i]!, line(styledRun(name, NAME_STYLE)), "F2F2F2"));
  return table(widths, [
    `<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>${header.join("")}</w:tr>`,
    ...rows.map(
      (cells) =>
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cells.map(({ content, background }, i) => cell(widths[i]!, content, background)).join("")}</w:tr>`,
    ),
  ]);
}

const linkedNumber = (entry: Entry, bookmarks: Bookmarks) => bookmarks.linkToEntry(entry, styledRun(String(entry.number), "Hyperlink"));

/** Without the ones for old parts of the BTL. The new rows ask for that work again, so nobody has to do it there. */
const allSignOffs = (entry: Entry, round: number) => {
  const sources = currentSources(entry.sources);
  return [...sources.flatMap((source) => signOffsOf(entry, source, round)), ...addedRowsOf({ added: entry.added, sources }).flatMap(({ signOffs }) => signOffs)];
};

function needsAttention(entries: Entry[], bookmarks: Bookmarks, round: number): string {
  const groups = new Map<string, { person: string; job: Job; entries: Set<Entry> }>();
  for (const entry of entries.filter((one) => !isDeleted(one))) {
    for (const { name: person, job } of allSignOffs(entry, round).filter((one) => !isDone(one))) {
      const key = `${job} ${person}`;
      const group = groups.get(key) ?? { person, job, entries: new Set() };
      group.entries.add(entry);
      groups.set(key, group);
    }
  }
  if (groups.size === 0) return text("Nothing. Every sign-off had a name and a date when this round was created, except any on deleted footnotes.");
  // Without a name, work comes first, because "" sorts before any name.
  const sorted = [...groups.values()].sort((a, b) => a.person.localeCompare(b.person, "en") || a.job.localeCompare(b.job, "en"));
  return indexTable(
    [
      { name: "Who", width: 2.4 },
      { name: "Job", width: 0.6 },
      { name: "Footnotes", width: 10 },
    ],
    sorted.map((group) => [
      { content: line(run(group.person || "Unassigned", { bold: true })) },
      { content: text(group.job) },
      { content: line([...group.entries].map((entry) => linkedNumber(entry, bookmarks)).join(run(", ", {}))) },
    ]),
  );
}

/** They are apart from the labels, because a comment changes nothing in the article. */
function listComments(newComments: NewComment[] | null, entries: Entry[], bookmarks: Bookmarks, round: number): string {
  if (!newComments) return text(`The tool can't tell which ones are new, because the round ${round - 1} sub doc doesn't say which ones it had. Look at all of them.`);
  if (newComments.length === 0) return text(`None. The tool found no article comment or reply that is new, or that has other words than in round ${round - 1}.`);
  const linkTo = (id: string) => entries.flatMap((entry) => (entry.id === id ? [linkedNumber(entry, bookmarks)] : []));
  return indexTable(
    [
      { name: "FN", width: 1.6 },
      { name: "What", width: 1.4 },
      { name: "Who", width: 2 },
      { name: "Comment", width: 8 },
    ],
    newComments.map(({ what, author, text: words, footnoteIds }) => [
      { content: footnoteIds.length > 0 ? line(footnoteIds.flatMap(linkTo).join(run(", ", {}))) : text(`None. See “${OTHER_COMMENTS.title}”`) },
      { content: text(what) },
      { content: text(author || NONE) },
      { content: text(shorten(words.replace(/\s+/g, " ").trim()) || NONE) },
    ]),
  );
}

function allFootnotes(entries: Entry[], bookmarks: Bookmarks, round: number): string {
  return indexTable(
    [
      { name: "FN", width: 0.6 },
      { name: "Old number", width: 0.95 },
      { name: "Label", width: 1.15 },
      { name: "ATL", width: 4.7 },
      { name: "What changed", width: 2.6 },
      { name: "CC", width: 1.5 },
      { name: "QC", width: 1.5 },
    ],
    entries.map((entry) => {
      const { change } = entry;
      const signOffs = allSignOffs(entry, round);
      const people = (job: Job) => ({ content: namesIn(signOffs, job).map((name) => text(name || "Unassigned")).join("") });
      const number = line(linkedNumber(entry, bookmarks));
      const old = change?.previousNumber;
      const oldNumber =
        change?.previousNumbers && change.previousNumbers.length > 1
          ? change.label === "Unsure"
            ? `Maybe ${change.previousNumbers.join(", ")}`
            : change.previousNumbers.join(", ")
          : old === undefined
            ? NONE
            : change?.label === "Unsure"
              ? `Maybe ${old}`
              : String(old);
      return [
        // A deleted footnote has only an old number, so that one is the link to its entry.
        { content: isDeleted(entry) ? text(NONE) : number },
        { content: isDeleted(entry) ? number : text(oldNumber) },
        {
          content: line(change ? labelRun(change.label) : run(NONE, {})),
          background: change && LABEL_COLORS[change.label].background,
        },
        { content: line(formattedRuns(atlOrWhyNot(entry))) },
        { content: text(change?.reason ?? NONE) },
        people("CC"),
        people("QC"),
      ];
    }),
  );
}
