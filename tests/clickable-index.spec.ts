import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import type { Entry } from "../src/entry";
import { writeSubDoc } from "../src/sub-doc-writer";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { readBack, readIndex, readIndexTable, readTables } from "./support/read-back";

const entry = (number: number, more: Partial<Entry> = {}): Entry => {
  const { atl = `Lamp ${number} glows.`, btl = "Doe, Lamps 4 (1802)." } = more;
  return {
    id: `f${number}`,
    number,
    atl,
    fullSentence: atl,
    btl,
    formats: { atl: [], fullSentence: [], btl: [] },
    sources: [{ id: `s${number}`, text: btl, formats: [] }],
    cc: [],
    qc: [],
    ...more,
  };
};
const footnotesIn = (subDoc: Uint8Array) => readIndexTable(subDoc, "All footnotes").map((row) => row[0]![0]);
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

test.describe("cross-references link to the entry they name", () => {
  /** Each text has links as they must be seen, in a sub doc with footnotes 1-20 and 110-120. */
  const shapes: [why: string, texts: string[]][] = [
    [
      "supra and infra",
      [
        "Lamp, supra [note 1 → FN 1], at 7.",
        "See infra [note 12 → FN 12].",
        "Supra [note 3 → FN 3]; Infra [Note 4 → FN 4].",
        "SUPRA [note 3 → FN 3].",
        "See supra [note 3 → FN 3] and infra [note 5 → FN 5].",
        "Lamp, supra\u00a0[note\u00a03 → FN 3].",
        "Lamp, supra [n. 3 → FN 3], at 7; Wick, supra [n.4 → FN 4]; Oil, infra [footnote 5 → FN 5].",
        "See supra text accompanying [note 5 → FN 5]; infra text at [note 6 → FN 6].",
        "See supra text following [note 5 → FN 5]; infra text preceding [note 6 → FN 6].",
      ],
    ],
    [
      "lists and ranges, which link each number that is written out",
      [
        "See supra [notes 1 → FN 1], [13 → FN 13]–[15 → FN 15] and accompanying text.",
        "See supra [notes 1 → FN 1] & [2 → FN 2]; infra [notes 3 → FN 3], [4 → FN 4], and [5 → FN 5].",
        "See supra text accompanying [notes 3 → FN 3]-[4 → FN 4].",
        "See supra text and accompanying [notes 3 → FN 3]–[5 → FN 5].",
        "The rules in supra [notes 3 → FN 3] and [5 → FN 5] differ; those in supra [notes 3 → FN 3]–[5 → FN 5] agree.",
        "See supra [notes 3 → FN 3], [5 → FN 5], and [7 → FN 7] for more; supra [notes 3 → FN 3], [5 → FN 5] (listing lamps).",
        "See supra [nn. 3 → FN 3] and [4 → FN 4].",
        "Those in supra [notes 3 → FN 3], [5 → FN 5] and [7 → FN 7] glow.",
        "See supra [notes 3 → FN 3]–[5 → FN 5] and [7 → FN 7], [9 → FN 9]–[11 → FN 11] & [13 → FN 13].",
        "See supra [notes 3 → FN 3] to [5 → FN 5].",
        // The end of a range can leave out the digits that both numbers share.
        "See supra [notes 112 → FN 112]–[15 → FN 115].",
        "See supra [notes 112 → FN 112]–[5 → FN 115].",
      ],
    ],
    ["the style that puts the note in brackets", ["Lamp ([n 3 → FN 3]) 4; Wick ([nn 4 → FN 4] and [5 → FN 5]) [6]."]],
    [
      "other numbers aren't links",
      [
        "Id. at 5. Lamp v. Oil, 12 Inv. Rep. 3, 5 n.3 (1804).",
        "Lamp, supra [note 3 → FN 3], at 5 n.7.",
        "Lamp, supra [note 3 → FN 3], 5, 7.",
        "Lamp, supra, at 5 & n.7. Wick, supra, note 7.",
        "See supra [notes 3 → FN 3], [5 → FN 5], 12 Lamp Code § 7.",
        "See supra [notes 3 → FN 3], [5 → FN 5], at 7, 9.",
        "The cases in supra [notes 12 → FN 12]–[14 → FN 14]—3 of which were reversed—agree.",
        "The cases in supra [notes 8 → FN 8] and [9 → FN 9], 2 of which were reversed, agree.",
        "As discussed supra [notes 3 → FN 3]–[4 → FN 4], 12 lamps agree.",
        "See supra [notes 3 → FN 3] and [4 → FN 4], and 12 other lamps.",
        "Under supra [notes 3 → FN 3]–[4 → FN 4], 12% of lamps and 1,200 oils agree; supra [notes 3 → FN 3]–[4 → FN 4], 1,200 did.",
        // Once a list is finished, a number after "and" can count something else.
        "Lamp, infra [notes 2 → FN 2]–[3 → FN 3] and 3 others.",
        "Those in supra [notes 3 → FN 3] and [4 → FN 4] and 12 other lamps glow.",
        "Those in supra [notes 3 → FN 3], [5 → FN 5], and [7 → FN 7], or 12 lamps, glow. See supra [notes 3 → FN 3] to [5 → FN 5] or 12 lamps.",
        "See supra [notes 3 → FN 3] and 1,200 lamps.",
        "See supra [notes 118 → FN 118]–02; supra [notes 12 → FN 12] to 5.",
        "See supra Part 3; infra Section 4; supra § 5.",
        "Lamp Act note 5. Footnote 7 glows. The text accompanying note 5.",
        "See supra note 3a; supra note 4.5.",
      ],
    ],
    ["a footnote that isn't in the sub doc has no link", ["See supra note 21; infra notes 40–45; supra note 0; supra [notes 20 → FN 20]–21."]],
    [
      "a quotation refers to the notes of what it quotes",
      ["Lamp, supra [note 3 → FN 3] (“See supra note 4.”).", 'Doe, "Wax, supra note 5," 3 Inv. L.J. 4; Lamp, supra [note 6 → FN 6].', "Doe, “Lamps,” supra [note 3 → FN 3]."],
    ],
  ];
  const others = [...Array.from({ length: 19 }, (_, i) => entry(i + 2)), ...Array.from({ length: 11 }, (_, i) => entry(i + 110))];
  for (const [why, texts] of shapes) {
    test(why, () => {
      for (const seen of texts) {
        const btl = seen.replace(/\[([^\]]*) → FN \d+\]/g, "$1");
        const [first] = readBack(writeSubDoc([entry(1, { btl }), ...others]), { showLinks: true });
        expect(first!.fields.BTL).toEqual([seen]);
        expect(first!.fields["BTL part 1 of 1"]).toEqual([seen]);
      }
    });
  }

  test("in the ATL and the full sentence too, with their formatting and lines", () => {
    const italic = { italic: true as const };
    const one = entry(1, {
      atl: "Lamps glow, infra note 2",
      fullSentence: "Lamps glow, infra note 2, and dim.",
      btl: "First.\nLamp, supra note 2.\nLast.",
      formats: {
        atl: [{ start: 12, end: 17, format: italic }],
        fullSentence: [],
        btl: [{ start: 13, end: 23, format: italic }],
      },
    });
    const [{ fields }] = readBack(writeSubDoc([one, entry(2)]), { showLinks: true, showFormatting: true }) as [ReturnType<typeof readBack>[number]];
    expect(fields.ATL).toEqual(["Lamps glow, {i:infra} [note 2 → FN 2]"]);
    expect(fields["Full sentence"]).toEqual(["Lamps glow, infra [note 2 → FN 2], and dim."]);
    expect(fields.BTL).toEqual(["First.", "Lamp, {i:supra }[{i:note} 2 → FN 2].", "Last."]);
  });
});

test("when a draft gives two footnotes the same number, each has its own link and a cross-reference to it has none", () => {
  const subDoc = writeSubDoc([entry(5, { btl: "One, supra note 6." }), entry(6, { atl: "First six." }), entry(6, { id: "f7", atl: "Second six." })]);
  const xml = strFromU8(unzipSync(subDoc)["word/document.xml"]!);
  const bookmarks = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"/g)];
  expect(new Set(bookmarks.map(([, id]) => id)).size).toBe(bookmarks.length);
  expect(new Set(bookmarks.map(([, , name]) => name)).size).toBe(bookmarks.length);
  // The rest are hidden markers, and no link goes to them.
  expect(bookmarks.filter(([, , name]) => !name!.startsWith("_"))).toHaveLength(4);
  expect(readIndexTable(subDoc, "All footnotes").map((row) => row[0])).toEqual([["[5 → FN 5]"], ["[6 → FN 6]"], ["[6 → FN 6]"]]);
  expect(readBack(subDoc, { showLinks: true })[0]!.fields.BTL).toEqual(["One, supra note 6."]);
});

test("with more than 200 footnotes, each is listed once for each job, and the column names are on every page", () => {
  const numbers = Array.from({ length: 240 }, (_, i) => i + 1);
  const subDoc = writeSubDoc(numbers.map((number) => entry(number, { cc: [number <= 120 ? "Ana Lark" : "Ben Moss"] })));
  expect(footnotesIn(subDoc)).toEqual(numbers.map((number) => `[${number} → FN ${number}]`));
  const listed = (numbers: number[]) => numbers.map((number) => `[${number} → FN ${number}]`).join(", ");
  expect(readIndexTable(subDoc, "Needs attention this round")).toEqual([
    [["Unassigned"], ["QC"], [listed(numbers)]],
    [["Ana Lark"], ["CC"], [listed(numbers.slice(0, 120))]],
    [["Ben Moss"], ["CC"], [listed(numbers.slice(120))]],
  ]);
  for (const table of readTables(subDoc).tables.slice(0, 2)) {
    expect(table.repeatedRows).toEqual([0]);
    expect(table.canSplitRows).toBe(false); // No row is divided between two pages.
  }
});

test("a draft's cross-references and assignments reach the index and the entries", () => {
  const body = p(t("Lamps glow."), fn(1), t(" Oils burn."), fn(2));
  const draft = buildDraft({ body, footnotes: { 1: "See Doe, Lamps 4 (1802); Lamp Act, infra note 2.", 2: "Lamp Act § 5; Doe, supra note 1, at 6." } });
  const { subDoc } = createSubDoc({ draft, cc: [{ person: "Ana Lark", footnotes: "1" }], qc: [{ person: "Ana Lark", footnotes: "1-2" }] });
  expect(readIndexTable(subDoc, "Needs attention this round")).toEqual([
    [["Unassigned"], ["CC"], ["[2 → FN 2]"]],
    [["Ana Lark"], ["CC"], ["[1 → FN 1]"]],
    [["Ana Lark"], ["QC"], ["[1 → FN 1], [2 → FN 2]"]],
  ]);
  const seen = readBack(subDoc, { showLinks: true });
  expect(seen.map(({ sources }) => sources.map(({ fields }, i) => fields[`BTL part ${i + 1} of 2`]))).toEqual([
    [["See Doe, Lamps 4 (1802);"], ["Lamp Act, infra [note 2 → FN 2]."]],
    [["Lamp Act § 5;"], ["Doe, supra [note 1 → FN 1], at 6."]],
  ]);
});
