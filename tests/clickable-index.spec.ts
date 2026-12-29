import { expect, test } from "@playwright/test";
import type { Entry } from "../src/entry";
import { writeSubDoc } from "../src/sub-doc-writer";
import { readBack, readIndex, readIndexTable } from "./support/read-back";

const entry = (number: number, more: Partial<Entry> = {}): Entry => {
  const { atl = `Lamp ${number} glows.`, btl = "Doe, Lamps 4 (1802)." } = more;
  return {
    number,
    atl,
    fullSentence: atl,
    btl,
    formats: { atl: [], fullSentence: [], btl: [] },
    sources: [{ text: btl, formats: [] }],
    cc: [],
    qc: [],
    ...more,
  };
};
const footnotes = (entries: Entry[]) => readIndexTable(writeSubDoc(entries), "All footnotes");

test("every footnote is listed in order with its ATL and its CC and QC people, and its number links to its entry", () => {
  const entries = [entry(5, { cc: ["Ana Lark"], qc: ["Ben Moss, Jr.", "Cy <Fenn>"] }), entry(6), entry(11, { qc: ["Ana Lark"] })];
  const [, columns] = readIndex(writeSubDoc(entries)).filter(Array.isArray);
  expect(columns![0]).toEqual([["FN"], ["Old number"], ["Label"], ["ATL"], ["What changed"], ["CC"], ["QC"]]);
  expect(footnotes(entries)).toEqual([
    [["[5 → FN 5]"], ["–"], ["–"], ["Lamp 5 glows."], ["–"], ["Ana Lark"], ["Ben Moss, Jr.", "Cy <Fenn>"]],
    [["[6 → FN 6]"], ["–"], ["–"], ["Lamp 6 glows."], ["–"], ["Unassigned"], ["Unassigned"]],
    [["[11 → FN 11]"], ["–"], ["–"], ["Lamp 11 glows."], ["–"], ["Unassigned"], ["Ana Lark"]],
  ]);
});

test("a footnote that changed shows its old number, label, and what changed", () => {
  const rows = footnotes([
    entry(1, { change: { label: "Changed", previousNumber: 2, reason: "ATL: “several” is now “most”" } }),
    entry(2, { change: { label: "New" } }),
  ]);
  expect(rows.map((row) => [row[1], row[2], row[4]])).toEqual([
    [["2"], ["Changed"], ["ATL: “several” is now “most”"]],
    [["–"], ["New"], ["–"]],
  ]);
});

test("every entry links back to the index", () => {
  const seen = readBack(writeSubDoc([entry(1), entry(2, { change: { label: "New", reason: "Added" } })]));
  expect(seen.map(({ heading, headingLink }) => [heading, headingLink])).toEqual([
    ["FN 1", "[Back to index → Index]"],
    ["FN 2   New   Added", "[Back to index → Index]"],
  ]);
});

test("an ATL that is missing is explained", () => {
  const rows = footnotes([entry(1, { atl: "" }), entry(2, { atl: "", fullSentence: "Lamps glow." })]);
  expect(rows.map((row) => row[3])).toEqual([
    ["(This footnote's paragraph has no visible text.)"],
    ["(This footnote comes before all the text in its paragraph.)"],
  ]);
});

test("“Needs attention this round” groups unfinished sign-offs by person and job, with unassigned work first", () => {
  const subDoc = writeSubDoc([
    entry(1, { cc: ["Cy Fenn"], qc: ["Ana Lark"] }),
    entry(2, { cc: ["Ana Lark"] }),
    entry(3, { qc: ["Ana Lark"] }),
    entry(4, { cc: ["Ana Lark", "ben Moss"], qc: ["Cy Fenn"] }),
  ]);
  const [names] = readIndex(subDoc).filter(Array.isArray)[0]!;
  expect(names).toEqual([["Who"], ["Job"], ["Footnotes"]]);
  expect(readIndexTable(subDoc, "Needs attention this round")).toEqual([
    [["Unassigned"], ["CC"], ["[3 → FN 3]"]],
    [["Unassigned"], ["QC"], ["[2 → FN 2]"]],
    [["Ana Lark"], ["CC"], ["[2 → FN 2], [4 → FN 4]"]],
    [["Ana Lark"], ["QC"], ["[1 → FN 1], [3 → FN 3]"]],
    [["ben Moss"], ["CC"], ["[4 → FN 4]"]],
    [["Cy Fenn"], ["CC"], ["[1 → FN 1]"]],
    [["Cy Fenn"], ["QC"], ["[4 → FN 4]"]],
  ]);
});

test("the sub doc opens with the index, which says that it reflects when the round was created", () => {
  const [title, about, ...rest] = readIndex(writeSubDoc([entry(1)])).filter((block) => typeof block === "string");
  expect(title).toBe("Index");
  expect(about).toContain("It shows round 1 as it was when the round was created. It doesn't update as people work");
  expect(rest).toEqual(["Needs attention this round", "All footnotes"]);
});
