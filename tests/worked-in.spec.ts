import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { fingerprint } from "../src/screenshots";
import { readSubDoc } from "../src/sub-doc-reader";
import { stripes, subDoc } from "./worked-in/sub-doc";

/** Desktop Word edited and saved this file. See tests/worked-in/edit-in-word.ps1 for what was done, and to make it again. */
const saved = readSubDoc(readFileSync("tests/fixtures/worked-in.docx"));

test("the record is exactly the same after people edited the sub doc in desktop Word", () => {
  // The version that made it didn't record that there were no comments.
  const { toolVersion, comments: _, ...before } = readSubDoc(subDoc()).record;
  expect(saved.record).toEqual({ ...before, toolVersion: expect.any(String) });
});

test("each row's sourcing and sign-offs are still tied to its source and footnote, and a copied row is told apart", () => {
  const seen = saved.rows.map(({ heading, markers }) => [heading, ...markers.map((m) => `${m.footnoteId}.${m.sourceId}${m.isCopy ? " copy" : ""}`)]);
  expect(seen).toEqual([
    ["FN 1", "f1.s1"],
    ["FN 1", "f1.s2"],
    ["FN 2", "f2.s3"],
    ["FN 3", "f3.s4"],
    ["FN 3"], // Someone added this row.
    ["FN 3", "f3.s5"],
    ["FN 3", "f1.s1 copy"],
    ["FN 4", "f4.s7"],
    ["FN 5"], // Someone cleared its left side.
    ["FN 6", "f6.s9"], // This row and the next were cleared with Track Changes on.
    ["FN 6", "f6.s10"],
  ]);
});

test("names and dates are read as people left them", () => {
  const signOffs = saved.rows.map((row) => row.signOffs.map(({ job, name, date, storedDate }) => [job, name, date, storedDate]));
  const firstRow = [
    ["CC", "Di Reed", "Oct 6, 2026", "2026-10-06"],
    ["QC", "Ben Moss", "Oct 9, 2026", "2026-10-09"], // Typed as 10/9/2026
  ];
  expect(signOffs).toEqual([
    firstRow,
    [["CC", "Ana Lark", "", undefined], ["QC", "Ben Moss", "", undefined]],
    [["CC", "Eli Voss", "Oct 9, 2026", "2026-10-09"], ["QC", "", "", undefined]],
    [["CC", "", "", undefined], ["QC", "Cy Fenn", "", undefined]], // The name and the date were cleared.
    [],
    [["CC", "Ana Lark", "", undefined], ["QC", "Cy Fenn", "", undefined]],
    firstRow,
    [["CC", "Flo Hart", "", undefined], ["QC", "Cy Fenn", "", undefined]],
    [],
    [],
    [],
  ]);
});

test("notes and custom fields are read, and other words only where a person wrote some", () => {
  const seen = saved.rows.map(({ customFields: [topic], notes, otherText }) => [topic!.text, notes, otherText]);
  const firstRow = ["Taxes", "See p. 4.\nSecond line.", []];
  expect(seen).toEqual([
    firstRow,
    ["", "One space.", []],
    ["", "", []],
    ["", "", ["FN 3 ATL  Wicks smoke (edited)"]],
    ["", "", ["Second half of the first source"]],
    ["", "", []],
    firstRow,
    ["", "Tracked note.", []],
    ["", "", ["Cleared"]],
    ["", "", []],
    ["", "", []],
  ]);
  const outside = saved.outsideRows.map(({ heading, otherText, screenshots }) => [heading, otherText, screenshots.map((shot) => shot.fingerprint)]);
  expect(outside).toEqual([
    ["", ["\u2013 Ask Cy."], []], // In the index
    ["FN 3", ["Unlike FN 1,"], []],
    ["FN 4", ["see FN 1"], []],
    ["FN 5", [], [fingerprint(stripes(13).bytes)]],
  ]);
});

test("screenshots keep their fingerprints, and one that a person added has its own", () => {
  const [one, two, three, added, cleared] = [3, 5, 7, 13, 17].map((seed) => fingerprint(stripes(seed).bytes));
  expect(saved.rows.map(({ screenshots }) => screenshots.map((shot) => shot.fingerprint))).toEqual([[one], [], [added], [two, three], [], [], [one], [], [cleared], [], [added]]);
});

test("a screenshot that is gone is noticed", () => {
  const { sources } = saved.record.footnotes[2]!;
  const present = new Set(saved.rows.flatMap(({ screenshots }) => screenshots.map((shot) => shot.fingerprint)));
  expect(sources.map(({ id, screenshots }) => [id, screenshots.map((one) => present.has(one))])).toEqual([["s4", [true, true]], ["s5", []], ["s6", [false]]]);
});
