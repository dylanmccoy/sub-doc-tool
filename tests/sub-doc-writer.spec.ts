import { expect, test } from "@playwright/test";
import { writeSubDoc } from "../src/sub-doc-writer";
import { readBack } from "./support/read-back";

const entry = (number: number, atl = "Lamps glow.", btl = "Id.", fullSentence = atl) => ({
  number,
  atl,
  fullSentence,
  btl,
  formats: { atl: [], fullSentence: [], btl: [] },
  sources: [{ text: btl, formats: [] }],
  cc: [],
  qc: [],
});

test("each footnote gets an entry on its own page, in the order given, with its own number", () => {
  const seen = readBack(writeSubDoc([entry(5), entry(6), entry(11)]));
  expect(seen.map((e) => [e.heading, e.startsNewPage, e.inNavigation])).toEqual([
    ["FN 5", true, true],
    ["FN 6", true, true],
    ["FN 11", true, true],
  ]);
});

test("each entry has the ATL, the BTL, its people and room for sourcing, in that order", () => {
  const [seen] = readBack(writeSubDoc([entry(1, "Lamps glow.", "First.\nSecond.")]));
  expect(Object.entries(seen!.fields)).toEqual([
    ["ATL", ["Lamps glow."]],
    ["BTL", ["First.", "Second."]],
    ["CC", ["Unassigned"]],
    ["QC", ["Unassigned"]],
    ["Sourcing", ["", "", ""]],
  ]);
});

test("an ATL that is only part of its sentence is followed by the BTL and the full sentence", () => {
  const [seen] = readBack(writeSubDoc([entry(1, "Lamps glow", "Id.", "Lamps glow and dim.")]));
  expect(Object.entries(seen!.fields)).toEqual([
    ["ATL", ["Lamps glow"]],
    ["BTL", ["Id."]],
    ["Full sentence", ["Lamps glow and dim."]],
    ["CC", ["Unassigned"]],
    ["QC", ["Unassigned"]],
    ["Sourcing", ["", "", ""]],
  ]);
});

test("no entry has the full sentence when the lead turns it off", () => {
  const notes = [entry(1, "Lamps glow", "Id.", "Lamps glow and dim."), entry(2)];
  const seen = readBack(writeSubDoc(notes, { showFullSentence: false }));
  expect(seen.map((e) => Object.keys(e.fields))).toEqual([
    ["ATL", "BTL", "CC", "QC", "Sourcing"],
    ["ATL", "BTL", "CC", "QC", "Sourcing"],
  ]);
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
  expect(seen[0]!.fields).not.toHaveProperty("Full sentence");
  expect(seen[1]!.fields.ATL).toEqual(["(This footnote comes before all the text in its paragraph.)"]);
  expect(seen[1]!.fields["Full sentence"]).toEqual(["Lamps glow."]);
});

test("each person is on a line of their own, and custom fields come before the sourcing, in the order given", () => {
  const one = { ...entry(1), cc: ["Ana Lark", "Ben Moss, Jr."], qc: ["Cy Fenn"] };
  const [seen] = readBack(writeSubDoc([one], { customFields: ["Topic", "A & B"] }));
  expect(Object.entries(seen!.fields).slice(2)).toEqual([
    ["CC", ["Ana Lark", "Ben Moss, Jr."]],
    ["QC", ["Cy Fenn"]],
    ["Topic", [""]],
    ["A & B", [""]],
    ["Sourcing", ["", "", ""]],
  ]);
});

test("each source has its own text and its own room for sourcing when a footnote cites more than one", () => {
  const sources = [
    { text: "See Lamp 4;\n", formats: [{ start: 0, end: 3, format: { italic: true as const } }] },
    { text: "Wick 5.\nSame.", formats: [] },
  ];
  const [seen] = readBack(writeSubDoc([{ ...entry(1, "Lamps glow.", "See Lamp 4;\nWick 5.\nSame."), sources }], { customFields: ["Topic"] }), { showFormatting: true });
  expect(Object.entries(seen!.fields).slice(1)).toEqual([
    ["BTL", ["See Lamp 4;", "Wick 5.", "Same."]],
    ["CC", ["Unassigned"]],
    ["QC", ["Unassigned"]],
    ["Topic", [""]],
    ["BTL, part 1 of 2", ["{i:See} Lamp 4;"]],
    ["Sourcing for part 1", ["", "", ""]],
    ["BTL, part 2 of 2", ["Wick 5.", "Same."]],
    ["Sourcing for part 2", ["", "", ""]],
  ]);
});
