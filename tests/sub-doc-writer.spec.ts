import { expect, test } from "@playwright/test";
import { writeSubDoc } from "../src/sub-doc-writer";
import { readBack } from "./support/read-back";

const entry = (number: number, fullSentence = "Lamps glow.", btl = "Id.") => ({ number, fullSentence, btl, cc: [], qc: [] });

test("each footnote gets an entry on its own page, in the order given, with its own number", () => {
  const seen = readBack(writeSubDoc([entry(5), entry(6), entry(11)]));
  expect(seen.map((e) => [e.heading, e.startsNewPage, e.inNavigation])).toEqual([
    ["FN 5", true, true],
    ["FN 6", true, true],
    ["FN 11", true, true],
  ]);
});

test("each entry has the full sentence, the BTL, its people and room for sourcing, in that order", () => {
  const [seen] = readBack(writeSubDoc([entry(1, "Lamps glow.", "First.\nSecond.")]));
  expect(Object.entries(seen!.fields)).toEqual([
    ["Full sentence", ["Lamps glow."]],
    ["BTL", ["First.", "Second."]],
    ["CC", ["Unassigned"]],
    ["QC", ["Unassigned"]],
    ["Sourcing", ["", "", ""]],
  ]);
});

test("characters that mean something in XML, and outer spaces, are written as text", () => {
  const [seen] = readBack(writeSubDoc([entry(1, "A < B & C > D “x” 'y' ]]>", " two  spaces ")]));
  expect(seen!.fields["Full sentence"]).toEqual(["A < B & C > D “x” 'y' ]]>"]);
  expect(seen!.fields.BTL).toEqual([" two  spaces "]);
});

test("a missing sentence or footnote text is explained, not left blank", () => {
  const [seen] = readBack(writeSubDoc([entry(1, "", "")]));
  expect(seen!.fields["Full sentence"]).toEqual(["(This footnote's paragraph has no visible text.)"]);
  expect(seen!.fields.BTL).toEqual(["(This footnote has no visible text.)"]);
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
