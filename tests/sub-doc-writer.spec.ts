import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { LABEL_COLORS, type Label } from "../src/labels";
import { writeSubDoc } from "../src/sub-doc-writer";
import { NOBODY, readBack, readTables, whoDoes } from "./support/read-back";

const entry = (number: number, atl = "Lamps glow.", btl = "Id.", fullSentence = atl) => ({
  id: `f${number}`,
  number,
  atl,
  fullSentence,
  btl,
  formats: { atl: [], fullSentence: [], btl: [] },
  sources: [{ id: `s${number}`, text: btl, formats: [] }],
  cc: [] as string[],
  qc: [] as string[],
});
const three = { ...entry(4, "Lamps glow", "Lamp 4; Wick 5; Oil 6.", "Lamps glow and dim."), sources: ["Lamp 4; ", "Wick 5; ", "Oil 6."].map((text, i) => ({ id: `s4${i}`, text, formats: [] })) };

const NOT_DONE = "[pick a date]";
const NO_PROOF = "No proof yet. Paste the screenshot over this line.";
const INCH = 1440;

test("each footnote gets an entry on its own page, in the order given, with its own number", () => {
  const seen = readBack(writeSubDoc([entry(5), entry(6), entry(11)]));
  expect(seen.map((e) => [e.heading, e.startsNewPage, e.inNavigation])).toEqual([
    ["FN 5", true, true],
    ["FN 6", true, true],
    ["FN 11", true, true],
  ]);
});

test("a source has its text, sign-offs and room for notes on the left, and room for its screenshot on the right", () => {
  const [seen] = readBack(writeSubDoc([entry(1, "Lamps glow.", "First.\nSecond.")]));
  expect(seen!.sources.map(({ fields, ...rest }) => ({ fields: Object.entries(fields), ...rest }))).toEqual([
    {
      footnote: "FN 1",
      fields: [
        ["ATL", ["Lamps glow."]],
        ["BTL", ["First.", "Second."]],
        ["BTL part 1 of 1", ["First.", "Second."]],
        ["Notes", [""]],
      ],
      signOffs: [
        { round: "1", job: "CC", who: NOBODY, date: NOT_DONE },
        { round: "1", job: "QC", who: NOBODY, date: NOT_DONE },
      ],
      proof: [NO_PROOF],
    },
  ]);
});

test("every source repeats the ATL and the full sentence, and only the first has the BTL", () => {
  const [seen] = readBack(writeSubDoc([three], { customFields: ["Topic", "A & B"] }));
  expect(seen!.sources.map(({ fields }) => Object.entries(fields))).toEqual([
    [
      ["ATL", ["Lamps glow"]],
      ["BTL", ["Lamp 4; Wick 5; Oil 6."]],
      ["Full sentence", ["Lamps glow and dim."]],
      ["BTL part 1 of 3", ["Lamp 4;"]],
      ["Topic", [""]],
      ["A & B", [""]],
      ["Notes", [""]],
    ],
    [
      ["ATL", ["Lamps glow"]],
      ["Full sentence", ["Lamps glow and dim."]],
      ["BTL part 2 of 3", ["Wick 5;"]],
      ["Topic", [""]],
      ["A & B", [""]],
      ["Notes", [""]],
    ],
    [
      ["ATL", ["Lamps glow"]],
      ["Full sentence", ["Lamps glow and dim."]],
      ["BTL part 3 of 3", ["Oil 6."]],
      ["Topic", [""]],
      ["A & B", [""]],
      ["Notes", [""]],
    ],
  ]);
  expect(seen!.sources.map(({ footnote }) => footnote)).toEqual(["FN 4", "FN 4", "FN 4"]);
  expect(seen!.sources.map(({ proof }) => proof)).toEqual([[NO_PROOF], [NO_PROOF], [NO_PROOF]]);
});

test("a source keeps its formatting and its lines", () => {
  const sources = [
    { id: "s1", text: "See Lamp 4;\n", formats: [{ start: 0, end: 3, format: { italic: true as const } }] },
    { id: "s2", text: "Wick 5.\nSame.", formats: [] },
  ];
  const [seen] = readBack(writeSubDoc([{ ...entry(1), sources }]), { showFormatting: true });
  expect(seen!.sources.map(({ fields }, i) => fields[`BTL part ${i + 1} of 2`])).toEqual([["{i:See} Lamp 4;"], ["Wick 5.", "Same."]]);
});

test("every source has a CC and a QC sign-off for each person assigned, with no date yet", () => {
  const [seen] = readBack(writeSubDoc([{ ...three, cc: ["Ana Lark", "Ben Moss, Jr."], qc: ["Cy <Fenn>"] }]));
  for (const { signOffs } of seen!.sources) {
    expect(signOffs).toEqual([
      { round: "1", job: "CC", who: "Ana Lark", date: NOT_DONE },
      { round: "1", job: "CC", who: "Ben Moss, Jr.", date: NOT_DONE },
      { round: "1", job: "QC", who: "Cy <Fenn>", date: NOT_DONE },
    ]);
  }
  expect(whoDoes("CC", seen!)).toHaveLength(3);
});

test("names and dates are controls that can be edited, and dates show the year", () => {
  const xml = strFromU8(unzipSync(writeSubDoc([{ ...three, cc: ["Ana"] }, entry(5)]))["word/document.xml"]!);
  const controls = xml.match(/<w:sdt>.*?<\/w:sdt>/g)!;
  expect(controls).toHaveLength(4 * 4 + 4); // Four sign-offs' names and dates, and a marker in each row
  expect(controls.filter((control) => control.includes('<w:dateFormat w:val="MMM d, yyyy"/>'))).toHaveLength(8);
  expect(controls.filter((control) => control.includes("<w:text/>") && !control.includes("<w:tag"))).toHaveLength(8);
  expect(xml).not.toContain("<w:lock"); // With a lock, Word doesn't let people split a row.
  const ids = [...xml.matchAll(/<w:id w:val="(\d+)"\/>/g)].map(([, id]) => id);
  expect(new Set(ids).size).toBe(controls.length);
});

test("every row has two hidden markers with its footnote's and source's IDs, which people can delete and copy", () => {
  const xml = strFromU8(unzipSync(writeSubDoc([three, entry(5)]))["word/document.xml"]!);
  // The index comes first, and its rows have no markers.
  const [index, ...entries] = xml.split('<w:pStyle w:val="Heading2"/>').slice(1);
  expect(index).not.toMatch(/_sd_|<w:tag/);
  const rows = entries.join("").split("<w:cantSplit/>").slice(1);
  expect(rows).toHaveLength(4);
  const markers = rows.map((row) => [...row.matchAll(/<w:tag w:val="([^"]*)"\/>|<w:bookmarkStart [^>]*w:name="(_sd_[^"]*_[^"]*)"\/>/g)].map(([, tag, bookmark]) => tag ?? bookmark));
  expect(markers).toEqual([["f4", "s40"], ["f4", "s41"], ["f4", "s42"], ["f5", "s5"]].map(([footnote, source]) => [`_sd_${footnote}_${source}`, `sd:${footnote}.${source}`]));
  // A heading has one too, around the words that name its footnote.
  const headings = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="(_sd_[^"]*)"\/><w:r><w:t [^>]*>([^<]*)<\/w:t><\/w:r><w:bookmarkEnd w:id="\1"\/>/g)];
  expect(headings.map(([, , name, text]) => [name, text])).toEqual([["_sd_f4", "FN 4"], ["_sd_f5", "FN 5"]]);
  const ids = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)"/g)].map(([, id]) => id);
  expect(new Set(ids).size).toBe(ids.length);
  for (const row of rows) {
    const [, line] = /<w:p>(?:(?!<w:p>).)*?(<w:bookmarkStart.*?<\/w:p>)/.exec(row)!;
    expect(line).toMatch(/^<w:bookmarkStart [^>]*\/><w:sdt>.*BTL part \d of \d<.*<\/w:sdt>.*<w:bookmarkEnd w:id="\d+"\/><\/w:p>$/);
    expect(line).toContain('<w15:appearance w15:val="hidden"/>');
  }
  expect(xml).toMatch(/^[^\n]*\n<w:document [^>]*mc:Ignorable="w15"/); // Older versions of Word skip what they don't know.
});

test("no entry has the full sentence when the lead turns it off", () => {
  const seen = readBack(writeSubDoc([three, entry(5)], { showFullSentence: false }));
  for (const { sources } of seen) for (const { fields } of sources) expect(fields).not.toHaveProperty("Full sentence");
  expect(seen[0]!.fields.ATL).toEqual(["Lamps glow"]);
});

test("characters that mean something in XML, and outer spaces, are written as text", () => {
  const [seen] = readBack(writeSubDoc([entry(1, "A < B & C > D “x” 'y' ]]>", " two  spaces ")]));
  expect(seen!.fields.ATL).toEqual(["A < B & C > D “x” 'y' ]]>"]);
  expect(seen!.fields.BTL).toEqual([" two  spaces "]);
});

test("missing text is explained, not left blank", () => {
  const seen = readBack(writeSubDoc([entry(1, "", ""), entry(2, "", "Id.", "Lamps glow.")]));
  expect(seen[0]!.fields.ATL).toEqual(["(This footnote's paragraph has no visible text.)"]);
  expect(seen[0]!.fields.BTL).toEqual(["(This footnote has no visible text.)"]);
  expect(seen[0]!.fields["BTL part 1 of 1"]).toEqual(["(This footnote has no visible text.)"]);
  expect(seen[0]!.fields).not.toHaveProperty("Full sentence");
  expect(seen[1]!.fields.ATL).toEqual(["(This footnote comes before all the text in its paragraph.)"]);
  expect(seen[1]!.fields["Full sentence"]).toEqual(["Lamps glow."]);
});

test.describe("the heading", () => {
  const headingOf = (change?: { label: Label; previousNumber?: number; reason?: string }) => {
    const [{ heading, headingColor }] = readBack(writeSubDoc([{ ...entry(5), cc: ["Ana"], qc: ["Ben"], change }])) as [ReturnType<typeof readBack>[number]];
    return [heading, headingColor];
  };

  test("has no label in round 1, and never a person", () => {
    expect(headingOf()).toEqual(["FN 5", null]);
  });

  test("shows the old number if it is different, the label, and what changed", () => {
    const color = LABEL_COLORS.Changed.background;
    expect(headingOf({ label: "Changed", previousNumber: 4, reason: "ATL: “several” is now “most”" })).toEqual([
      "FN 5 (was 4)   Changed   ATL: “several” is now “most”",
      color,
    ]);
    expect(headingOf({ label: "Changed", previousNumber: 5, reason: "BTL & ATL" })).toEqual(["FN 5   Changed   BTL & ATL", color]);
  });

  test("what changed isn't bold", () => {
    const xml = strFromU8(unzipSync(writeSubDoc([{ ...entry(5), change: { label: "Changed", reason: "BTL" } }]))["word/document.xml"]!);
    // Turning bold off in a character style doesn't cancel the heading's bold, so the words themselves have to.
    expect(xml).toMatch(/<w:rPr><w:rStyle w:val="WhatChanged"\/><w:b w:val="0"\/><\/w:rPr><w:t xml:space="preserve"> {3}BTL</);
  });

  test("every label is written out on its own color", () => {
    const labels = Object.keys(LABEL_COLORS) as Label[];
    expect(labels).toEqual(["New", "Unsure", "Changed", "Minor", "Renumbered", "Deleted", "Unchanged"]);
    const seen = labels.map((label) => headingOf({ label }));
    expect(seen.map(([heading]) => heading)).toEqual(labels.map((label) => `${label === "Deleted" ? "Old FN" : "FN"} 5   ${label}`));
    expect(new Set(seen.map(([, color]) => color)).size).toBe(labels.length);
  });
});

test("pages are 14 x 10 inches, and every table fits where it is, with a column grid that matches its cells", () => {
  const { page, tables } = readTables(writeSubDoc([three, entry(5)], { customFields: ["Topic"] }));
  expect(page).toEqual({ width: 14 * INCH, height: 10 * INCH });
  expect(tables).toHaveLength(2 + 2 + 4); // Two in the index, one for each entry, and one for each source's sign-offs
  for (const { grid, rows, width, isFixed, room } of tables) {
    expect(isFixed).toBe(true); // Otherwise a large screenshot would squeeze the left side.
    expect(grid.every(Number.isInteger)).toBe(true); // Word can't read a fraction here.
    for (const row of rows) expect(row).toEqual(grid);
    expect(width).toBe(grid.reduce((sum, column) => sum + column, 0));
    expect(width).toBeLessThanOrEqual(room);
  }
  expect(tables[2]!.grid[1]).toBeGreaterThan(8 * INCH);
});
