import type { Job } from "./assignments";
import type { Bookmarks } from "./bookmarks";
import { atlOrWhyNot, signOffsOf, type Entry } from "./entry";
import { LABEL_COLORS } from "./labels";
import { cell, formattedRuns, inches, paragraph, run, styledRun, table } from "./markup";

const ABOUT =
  "Click a footnote number to go to its entry. If a click doesn't work, hold Ctrl, or Command on a Mac, while you click. " +
  "This index is a snapshot. It shows round 1 as it was when the round was created. It doesn't update as people work, so " +
  "a sign-off listed here may already be done.";
/** Shown where there is nothing to say, so that a cell never looks forgotten. */
const NONE = "–";

/** The front of a sub doc: who has work to do in this round, then every footnote with what changed. */
export const writeIndex = (entries: Entry[], bookmarks: Bookmarks) =>
  paragraph(bookmarks.markIndex(run("Index", {})), "Heading2") +
  paragraph(run(ABOUT, {})) +
  paragraph(run("Needs attention this round", {}), "Heading3") +
  needsAttention(entries, bookmarks) +
  paragraph(run("All footnotes", {}), "Heading3") +
  allFootnotes(entries, bookmarks);

const line = (runs: string) => paragraph(runs, "IndexLine");
const text = (words: string) => line(run(words, {}));

/** A table whose column names are repeated at the top of every page it runs on to. */
function indexTable(columns: { name: string; width: number }[], rows: { content: string; background?: string }[][]): string {
  const widths = columns.map(({ width }) => inches(width));
  const header = columns.map(({ name }, i) => cell(widths[i]!, line(styledRun(name, "FieldLabel")), "F2F2F2"));
  return table(widths, [
    `<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>${header.join("")}</w:tr>`,
    ...rows.map(
      (cells) =>
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cells.map(({ content, background }, i) => cell(widths[i]!, content, background)).join("")}</w:tr>`,
    ),
  ]);
}

const linkedNumber = (entry: Entry, bookmarks: Bookmarks) => bookmarks.linkToEntry(entry, styledRun(String(entry.number), "Hyperlink"));

function needsAttention(entries: Entry[], bookmarks: Bookmarks): string {
  const groups = new Map<string, { person: string; job: Job; entries: Entry[] }>();
  for (const entry of entries) {
    for (const { person, job } of signOffsOf(entry)) {
      const key = `${job} ${person}`;
      const group = groups.get(key) ?? { person, job, entries: [] };
      group.entries.push(entry);
      groups.set(key, group);
    }
  }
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
      { content: line(group.entries.map((entry) => linkedNumber(entry, bookmarks)).join(run(", ", {}))) },
    ]),
  );
}

function allFootnotes(entries: Entry[], bookmarks: Bookmarks): string {
  const people = (names: string[]) => ({ content: (names.length > 0 ? names : ["Unassigned"]).map(text).join("") });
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
      const { cc, qc, change } = entry;
      const color = change && LABEL_COLORS[change.label];
      return [
        { content: line(linkedNumber(entry, bookmarks)) },
        { content: text(String(change?.previousNumber ?? NONE)) },
        {
          content: line(change ? `<w:r><w:rPr><w:b/><w:color w:val="${color!.text}"/></w:rPr><w:t>${change.label}</w:t></w:r>` : run(NONE, {})),
          background: color?.background,
        },
        { content: line(formattedRuns(atlOrWhyNot(entry))) },
        { content: text(change?.reason ?? NONE) },
        people(cc),
        people(qc),
      ];
    }),
  );
}
