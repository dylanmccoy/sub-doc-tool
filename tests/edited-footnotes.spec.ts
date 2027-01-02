import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { CommentedFile } from "./support/comment-in-word";
import { readShownComments } from "./support/read-comments";
import { linkedDraft } from "./fixtures/linked-draft";
import { editEntries, editPart } from "./support/edit-word";
import { NOBODY, readBack, readIndexTable, type SeenSource } from "./support/read-back";
import { findDamage, readPictures, readWords } from "./support/sourcing";

/** A draft with one paragraph and footnote for each "sentence | BTL". */
const draftOf = (...footnotes: string[]) => {
  const parts = footnotes.map((one) => one.split(" | ") as [string, string]);
  return buildDraft({ body: parts.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(parts.map(([, btl], i) => [i + 1, btl])) });
};
const LAMPS = "Lamps glow. | See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).";
/** Other titles, so that it isn't certain that these are the same sources. */
const EDITED = "Lamps glow. | See Doe, Old Oils 5 (1803); Roe, New Wicks 6 (1804).";
const AGAIN = "Lamps glow. | See Doe, Older Oils 5 (1803); Roe, Newer Wicks 6 (1804).";
const OILS = "Oils burn. | Moss, Tar 7 (1805).";
const LAMPS_AT_5 = "Lamps glow. | Jane Doe, Lamps, 5 Inv. L. Rev. 4, 5 (1801).";
const ICE = "Ice cracks. | Hale, Ice 9 (1807).";

/** Rows 0 and 1 are the sources of FN 1. Row 2 is FN 2. */
const round1 = (...footnotes: string[]) =>
  createSubDoc({
    draft: draftOf(...(footnotes.length > 0 ? footnotes : [LAMPS, OILS])),
    cc: [{ person: "Ana Lark", footnotes: "1" }],
    qc: [{ person: "Ben Moss", footnotes: "1" }],
    customFields: ["Topic"],
  }).subDoc;
const next = (previousSubDoc: Uint8Array, ...footnotes: string[]) => createSubDoc({ draft: draftOf(...footnotes), previousSubDoc });

const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
/** Changes one row of the entries. */
const editRow = (subDoc: Uint8Array, nth: number, edit: (row: string) => string) =>
  editEntries(subDoc, (xml) => {
    let at = -1;
    return xml.replace(ROW, (row) => (++at === nth ? edit(row) : row));
  });
/** Types right after the name of a field. */
const type = (field: string, words: string) => (row: string) =>
  row.replace(new RegExp(`(>${field}</w:t></w:r><w:r><w:t xml:space="preserve"> {2}</w:t></w:r>)</w:p>`), (_, start: string) => `${start}${t(words)}</w:p>`);
/** Fills in every name and date of a row. */
const sign = (name: string, date: string) => (row: string) =>
  row.replace(/<w:sdt><w:sdtPr><w:id w:val="\d+"\/>(?:<w:showingPlcHdr\/>)?(<w:text\/>|<w:date>).*?<\/w:sdt>/gs, (_, kind: string) => t(kind === "<w:text/>" ? name : date));
/** Puts words in the place of the line that asks for a screenshot. */
const prove = (words: string) => (row: string) => row.replace(/<w:p><w:pPr><w:pStyle w:val="NoProof"\/><\/w:pPr>.*?<\/w:p>/s, () => p(t(words)));
const both = (...edits: ((row: string) => string)[]) => (row: string) => edits.reduce((left, edit) => edit(left), row);

const sourcesOf = (subDoc: Uint8Array, heading: string, show = {}) => readBack(subDoc, { hasSourcing: true, ...show }).find((entry) => entry.heading.startsWith(heading))!.sources;
/** Its part of the BTL, its sign-offs, its notes and what the right side says. */
const seen = ({ fields, signOffs, proof }: SeenSource) => {
  const part = Object.keys(fields).find((name) => /BTL part/.test(name)) ?? "";
  return [
    `${part}: ${fields[part]?.join(" / ")}`,
    signOffs.map(({ round, job, who, date }) => `${round} ${job} ${who === NOBODY ? "-" : who}${date === "[pick a date]" ? "" : `: ${date}`}`).join(", "),
    fields.Notes!.join(" / "),
    proof.map((line) => line.replace(/\. .*/, "")).join(" / "),
  ];
};
const DONE = "1 CC Ana Lark: Oct 6, 2026, 1 QC Ana Lark: Oct 6, 2026";
const WARNING = (...where: string[]) => `The BTL of these footnotes changed or may mean another source now, so someone has to move their earlier sourcing to the right source: ${where.join(", ")}.`;

test("an Unsure reference to a different footnote keeps proof on the old source", () => {
  const before = editRow(round1(LAMPS_AT_5, ICE, "Most oils burn in shops. | See supra note 1, at 7."), 2, prove("Proof only for lamps"));
  const { subDoc } = next(before, LAMPS_AT_5, ICE, "Many oils burn in stores. | See supra note 2, at 7.");
  const sources = sourcesOf(subDoc, "FN 3   Unsure");
  expect(sources).toHaveLength(2);
  expect(sources[0]!.proof).not.toContain("Proof only for lamps");
  expect(seen(sources[1]!)[0]).toContain("Old BTL part 1 of 1, round 1: See supra note 1, at 7.");
  expect(sources[1]!.proof).toEqual([expect.stringContaining("Someone has to place this"), "Proof only for lamps"]);
});

test("when the BTL changed, its sources have new rows, and the earlier sourcing stays in the entry, marked for someone to place", () => {
  const before = editRow(round1(), 0, both(sign("Ana Lark", "Oct 6, 2026"), type("Notes", "Ask Ana"), prove("Page 5 says so")));
  const { subDoc, warnings } = next(before, ICE, EDITED, OILS);
  expect(warnings).toEqual([WARNING("FN 2 (was 1)")]);
  expect(readBack(subDoc)[1]!.heading).toBe("FN 2 (was 1)   Changed   The BTL changed");
  const sources = sourcesOf(subDoc, "FN 2 (was 1)");
  expect(sources.map(seen)).toEqual([
    ["BTL part 1 of 2: See Doe, Old Oils 5 (1803);", "2 CC -, 2 QC -", "", "No proof yet"],
    ["BTL part 2 of 2: Roe, New Wicks 6 (1804).", "2 CC -, 2 QC -", "", "No proof yet"],
    ["Old BTL part 1 of 2, round 1: See Doe, Oils 5 (1803);", DONE, "Ask Ana", "Someone has to place this / Page 5 says so"],
    // Nobody did anything for this one, but it still shows who has it.
    ["Old BTL part 2 of 2, round 1: Roe, Wicks 6 (1804).", "1 CC Ana Lark, 1 QC Ben Moss", "", "This row is for what this footnote cited in an earlier round"],
  ]);
  expect(sources[0]!.proof[0]).toContain("look first in the rows below that someone has to place");
  expect(sources.map(({ footnote }) => footnote)).toEqual(["FN 2", "FN 2", "FN 2", "FN 2"]);
  expect(findDamage(subDoc)).toEqual([]);
  // Nothing in it is taken for something that people typed.
  const { rows, outsideRows } = readSubDoc(subDoc);
  expect([outsideRows, rows.flatMap(({ otherText }) => otherText)]).toEqual([[], ["Page 5 says so"]]);
});

test("the people of a footnote that nobody has started keep it when its BTL is rewritten, and no empty row is left", () => {
  const { subDoc, warnings } = next(round1(), "Lamps glow. | Reed, Wax 8 (1806).", OILS);
  expect(warnings).toEqual([]);
  expect(sourcesOf(subDoc, "FN 1").map(seen)).toEqual([["BTL part 1 of 1: Reed, Wax 8 (1806).", "1 CC Ana Lark, 1 QC Ben Moss", "", "No proof yet"]]);
  expect(sourcesOf(subDoc, "FN 1")[0]!.proof).toEqual(["No proof yet. Paste the screenshot over this line."]);
  expect(readIndexTable(subDoc, "Needs attention this round").map((cells) => cells.slice(0, 2).join())).toEqual(["Unassigned,CC", "Unassigned,QC", "Ana Lark,CC", "Ben Moss,QC"]);
});

test("a job that different people have for each source stays with the old sources", () => {
  const before = editRow(round1(), 1, (row) => row.replace("Ana Lark", "Di Reed"));
  expect(sourcesOf(next(before, EDITED, OILS).subDoc, "FN 1").map((source) => seen(source).slice(0, 2))).toEqual([
    ["BTL part 1 of 2: See Doe, Old Oils 5 (1803);", "2 CC -, 1 QC Ben Moss"],
    ["BTL part 2 of 2: Roe, New Wicks 6 (1804).", "2 CC -, 1 QC Ben Moss"],
    ["Old BTL part 1 of 2, round 1: See Doe, Oils 5 (1803);", "1 CC Ana Lark"],
    ["Old BTL part 2 of 2, round 1: Roe, Wicks 6 (1804).", "1 CC Di Reed"],
  ]);
});

test.describe("in later rounds", () => {
  const second = () => next(editRow(round1(), 0, both(sign("Ana Lark", "Oct 6, 2026"), type("Notes", "Ask Ana"))), EDITED, OILS).subDoc;
  const old = ["Old BTL part 1 of 2, round 1: See Doe, Oils 5 (1803);", DONE, "Ask Ana", "Someone has to place this"];

  test("the earlier sourcing stays until someone places it, and is never asked for again", () => {
    const third = next(second(), ICE, EDITED, OILS);
    expect(third.warnings).toEqual([WARNING("FN 2 (was 1)")]);
    expect(sourcesOf(third.subDoc, "FN 2 (was 1)").map(seen)[2]).toEqual(old);
    // The sentence changed.
    const fourth = next(third.subDoc, ICE, EDITED.replace("Lamps", "Most lamps"), OILS).subDoc;
    expect(sourcesOf(fourth, "FN 2   Changed").map(seen)[2]).toEqual(old);
    expect(findDamage(fourth)).toEqual([]);
  });

  test("a BTL that changes again adds its own rows", () => {
    const signed = editRow(second(), 1, both(sign("Di Reed", "Oct 7, 2026"), prove("Page 6 says so")));
    const { subDoc } = next(signed, AGAIN, OILS);
    expect(sourcesOf(subDoc, "FN 1").map(seen)).toEqual([
      ["BTL part 1 of 2: See Doe, Older Oils 5 (1803);", "3 CC -, 3 QC -", "", "No proof yet"],
      ["BTL part 2 of 2: Roe, Newer Wicks 6 (1804).", "3 CC -, 3 QC -", "", "No proof yet"],
      ["Old BTL part 2 of 2, round 2: Roe, New Wicks 6 (1804).", "2 CC Di Reed: Oct 7, 2026, 2 QC Di Reed: Oct 7, 2026", "", "Someone has to place this / Page 6 says so"],
      old,
      ["Old BTL part 2 of 2, round 1: Roe, Wicks 6 (1804).", "1 CC Ana Lark, 1 QC Ben Moss", "", "This row is for what this footnote cited in an earlier round"],
    ]);
    expect(findDamage(subDoc)).toEqual([]);
    const ids = readSubDoc(subDoc).record.footnotes.flatMap(({ sources }) => sources.map(({ id }) => id));
    expect(new Set(ids).size).toBe(ids.length);
  });

  test("a row that someone deleted doesn't come back, and the lead is told what is gone with it", () => {
    const placed = editRow(editRow(second(), 3, () => ""), 2, () => "");
    const { subDoc, warnings } = next(placed, EDITED, OILS, ICE);
    // The second one had nothing that someone had to place, and only names.
    expect(warnings).toEqual([expect.stringMatching(/^Rows for old parts of a BTL were deleted, .* FN 1 \(Old BTL part 1 of 2, round 1\): notes, CC of round 1 by Ana Lark and QC of round 1 by Ana Lark\. The new/)]);
    expect(sourcesOf(subDoc, "FN 1").map(seen)).toEqual([
      ["BTL part 1 of 2: See Doe, Old Oils 5 (1803);", "2 CC -, 2 QC -", "", "No proof yet"],
      ["BTL part 2 of 2: Roe, New Wicks 6 (1804).", "2 CC -, 2 QC -", "", "No proof yet"],
    ]);
    expect(sourcesOf(subDoc, "FN 1")[0]!.proof).toEqual(["No proof yet. Paste the screenshot over this line."]);
  });

  test("a deleted footnote keeps it, and nobody is asked to place it", () => {
    const { subDoc, warnings } = next(second(), OILS);
    expect(warnings).toEqual([]);
    expect(sourcesOf(subDoc, "Old FN 1").map(seen)[2]).toEqual([...old.slice(0, 3), "This row had no screenshot when the footnote was deleted."]);
    expect(findDamage(next(subDoc, OILS, ICE).subDoc)).toEqual([]);
  });
});

test("rows that people added or split off stay below the old part they follow, and a copy in another entry still shows it", () => {
  const added = `<w:tr><w:tc>${p(t("And Oils 7"))}</w:tc><w:tc>${p(t("on loan"))}</w:tc></w:tr>`;
  const withoutBookmarks = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  let first = "";
  let before = editRow(round1(), 0, (row) => (first = row) + added);
  before = editRow(before, 2, (row) => row + withoutBookmarks(first));
  for (const drafts of [[EDITED, OILS], [EDITED, OILS, ICE]]) {
    before = next(before, ...drafts).subDoc;
    const parts = sourcesOf(before, "FN 1").map(({ fields }) => Object.entries(fields).find(([name]) => /BTL part|^$/.test(name))!.flat().join(": "));
    expect(parts).toEqual([
      "BTL part 1 of 2: See Doe, Old Oils 5 (1803);",
      "BTL part 2 of 2: Roe, New Wicks 6 (1804).",
      "Old BTL part 1 of 2, round 1: See Doe, Oils 5 (1803);",
      ": And Oils 7",
    ]);
    const copy = sourcesOf(before, "FN 2").at(-1)!;
    expect(copy).toMatchObject({ footnote: "FN 1", fields: { "Old BTL part 1 of 2, round 1": ["See Doe, Oils 5 (1803);"] } });
    expect(findDamage(before)).toEqual([]);
  }
});

test("a row that people split stays split when its BTL changes, and highlights stay on the old words", () => {
  const HARBOR = "Lamps glow. | Compare the harbor oil records with the guild wick ledger.";
  const half = (words: string) => (row: string) => row.replace(/(BTL part 1 of 1.*?)Compare the harbor oil records with the guild wick ledger\./s, `$1${words}`);
  const marked = (row: string) => row.replace(t("Compare the harbor oil records"), () => `<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Compare the harbor oil records</w:t></w:r>`);
  const before = editRow(round1(HARBOR, OILS), 0, (row) => marked(half("Compare the harbor oil records")(row)) + half("with the guild wick ledger.")(row).replace(/<w:bookmark(?:Start|End)[^>]*>/g, ""));
  const { subDoc } = next(before, HARBOR.replace("guild", "town"), OILS);
  const parts = sourcesOf(subDoc, "FN 1", { showFormatting: true }).map(({ fields }) => Object.entries(fields).find(([name]) => /BTL part/.test(name))!.flat().join(": "));
  expect(parts).toEqual([
    "BTL part 1 of 1: Compare the harbor oil records with the town wick ledger.",
    "Old BTL part 1 of 1, round 1: {highlight=yellow:Compare the harbor oil records}",
    "Old BTL part 1 of 1, round 1: with the guild wick ledger.",
  ]);
});

test("the numbers in an old part of the BTL are from an earlier round, so they have no links", () => {
  const before = round1(OILS, "Lamps glow. | See supra note 1.");
  const signed = editRow(before, 1, sign("Ana Lark", "Oct 6, 2026"));
  const [now, old] = sourcesOf(next(signed, ICE, OILS, "Lamps glow. | See supra note 2 and Reed, Wax 8 (1806).").subDoc, "FN 3 (was 2)", { showLinks: true });
  expect(now!.fields["BTL part 1 of 1"]![0]).toContain("[note 2 → FN 2");
  expect(old!.fields["Old BTL part 1 of 1, round 1"]).toEqual(["See supra note 1."]);
});

test("Unsure keeps previous text, sourcing and finished sign-offs in the entry", () => {
  const before = editRow(round1("Most lamps in town glow at night. | Doe, Lamps 5 (1801).", OILS), 0,
    both(type("Notes", "Ask Ana"), prove("Page five"), sign("Ana Lark", "Oct 6, 2026")));
  const { subDoc } = next(before, "Many lamps in town glow at night. | Hale, Ice 88 (1807).", OILS);
  const entries = readBack(subDoc, { hasSourcing: true });
  expect(entries.map(({ heading }) => heading)).toEqual([expect.stringContaining("FN 1   Unsure"), "FN 2   Unchanged   Nothing changed"]);
  expect(entries[0]!.fields).toMatchObject({ "Previous ATL": ["Most lamps in town glow at night."], "Previous BTL": ["Doe, Lamps 5 (1801)."] });
  expect(entries[0]!.sources.map(seen)).toContainEqual([expect.stringContaining("Doe, Lamps"), DONE, "Ask Ana", expect.stringContaining("Page five")]);
  expect(entries[0]!.heading).toContain("Keep any old sourcing that still applies and delete the rest. Round 1 still has it");
  expect(readSubDoc(subDoc).outsideRows).toEqual([]);
});

test("an Unsure entry keeps the screenshot from the worked-in Word file with the earlier source", () => {
  const first = readFileSync("tests/fixtures/worked-in.docx");
  const old = readSubDoc(first).rows[0]!.screenshots;
  expect(old).toHaveLength(1);
  const changed = "Most lamps glow. | Hale, Ice 18 (1808); Reed, Ash 6 (1803).";
  const second = next(first, changed).subDoc;
  expect(readBack(second, { hasSourcing: true })[0]!.heading).toContain("Unsure");
  for (const doc of [second, next(second, changed).subDoc]) {
    const rows = readSubDoc(doc).rows.filter(({ heading }) => heading.startsWith("FN 1 "));
    expect(rows.flatMap(({ screenshots }) => screenshots)).toEqual(old);
    expect(rows[0]!.screenshots).toEqual([]);
    expect(readPictures(doc)).toEqual(readPictures(first));
  }
});

test("the next round keeps only the sourcing left in an Unsure entry, without a decision", () => {
  const first = editRow(round1(LAMPS_AT_5, OILS), 0, both(type("Notes", "Old note"), prove("Old proof"), sign("Ana Lark", "Oct 6, 2026")));
  const moved = LAMPS_AT_5.replace("Lamps glow.", "A new ferry arrived.");
  const second = next(first, OILS, moved).subDoc;
  const entry = readBack(second, { hasSourcing: true })[1]!;
  expect(entry.heading).toContain("FN 2   Unsure   This may be old FN 1 rewritten");
  expect(readIndexTable(second, "All footnotes")[1]![1]).toEqual(["Maybe 1"]);
  expect(entry.fields["Previous BTL"]).toEqual(entry.fields.BTL);
  expect(entry.sources.map(seen)[0]!.slice(1)).toEqual([DONE + ", 2 CC -, 2 QC -", "Old note", "Old proof"]);
  for (const [note, proof] of [["Keep this", "Old proof"], ["", ""]] as const) {
    const edited = editRow(second, 1, (row) => row.replace("Old note", note).replace("Old proof", proof));
    const third = next(edited, OILS, moved);
    expect(third.labels).toEqual({ Unchanged: 2 });
    const now = readBack(third.subDoc, { hasSourcing: true })[1]!;
    expect(now.fields["Previous BTL"]).toBeUndefined();
    expect(now.fields.Notes!.join()).toBe(note);
    const words = readWords(third.subDoc).join("\n");
    expect(words).not.toMatch(/Old note|Keep any old sourcing/);
    expect(words.includes("Old proof")).toBe(!!proof);
    expect(findDamage(third.subDoc)).toEqual([]);
  }
});

test("the words that version 0.10.0 wrote aren't taken for something people typed", () => {
  const before = readFileSync("tests/fixtures/round-2-from-0.10.0.docx");
  const { rows, outsideRows } = readSubDoc(before);
  expect([outsideRows, rows.flatMap(({ otherText }) => otherText)]).toEqual([[], []]);
  expect(next(before, LAMPS, OILS, ICE).warnings).toEqual([expect.stringContaining("didn't record link destinations")]);
});

test("nobody is asked to check a part of the BTL that is gone", () => {
  let subDoc = editRow(round1(), 0, sign("Di Reed", "Oct 6, 2026"));
  for (let round = 2; round < 4; round++) {
    subDoc = next(subDoc, EDITED).subDoc;
    expect(readIndexTable(subDoc, "Needs attention this round").map((cells) => cells.slice(0, 2).join())).toEqual(["Unassigned,CC", "Unassigned,QC"]);
    expect(readIndexTable(subDoc, "All footnotes")[0]!.slice(5)).toEqual([["Unassigned"], ["Unassigned"]]);
    expect(sourcesOf(subDoc, "FN 1").map(seen)[3]!.slice(1, 2)).toEqual(["1 CC Ana Lark, 1 QC Ben Moss"]);
    expect(readSubDoc(subDoc).outsideRows).toEqual([]);
  }
});

test("a copied entry keeps its rows when an old part above it was placed and deleted", () => {
  const second = next(editRow(round1(), 0, type("Notes", "Ask Ana")), EDITED, OILS).subDoc;
  const copied = editEntries(editRow(second, 2, () => ""), (xml) => {
    const end = xml.indexOf('<w:p><w:pPr><w:pStyle w:val="Heading2"/>', 10);
    const copy = xml.slice(0, end).replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
    return xml.slice(0, end) + type("Notes", "Ask Bo")(copy) + xml.slice(end);
  });
  const { subDoc } = next(copied, EDITED, OILS, ICE);
  expect(sourcesOf(subDoc, "FN 1").map(({ fields }) => fields.Notes!.join())).toContain("Ask Bo");
  expect(findDamage(subDoc)).toEqual([]);
});

test("a copy in another entry says what it is about, even if nothing was in the row it was copied from", () => {
  const withoutBookmarks = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  let subDoc = editEntries(round1(), (xml) => {
    const [first, , oils] = [...xml.matchAll(ROW)].map(([row]) => row) as [string, string, string];
    return xml.replace(oils, () => oils + prove("Page 5 says so")(withoutBookmarks(first)));
  });
  for (const drafts of [[EDITED, OILS], [EDITED, OILS, ICE]]) {
    subDoc = next(subDoc, ...drafts).subDoc;
    expect(sourcesOf(subDoc, "FN 2").at(-1)).toMatchObject({ footnote: "FN 1", fields: { "Old BTL part 1 of 2, round 1": ["See Doe, Oils 5 (1803);"] }, proof: ["Page 5 says so"] });
    expect(sourcesOf(subDoc, "FN 1").at(-1)!.proof).toEqual(["This row is for what this footnote cited in an earlier round. It has nothing that someone has to place."]);
  }
});

test("a highlight on the whole BTL stays with the old part when the source match is uncertain", () => {
  const marked = (words: string) => (row: string) => row.replace(/(>BTL<.*?)<w:r><w:t xml:space="preserve">(See Doe[^<]*)<\/w:t><\/w:r>/s, (_, start: string, all: string) => {
    const [before, after] = all.split(words) as [string, string];
    return `${start}${t(before)}<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">${words}</w:t></w:r>${t(after)}`;
  });
  const partsWith = (words: string) =>
    sourcesOf(next(editRow(round1(), 0, marked(words)), EDITED, OILS).subDoc, "FN 1", { showFormatting: true }).flatMap(({ fields }) => Object.entries(fields).flatMap(([name, lines]) => lines.filter((line) => line.includes("{highlight")).map((line) => `${name}: ${line}`)));
  expect(partsWith("5 (1803)")).toEqual(["Old BTL part 1 of 2, round 1: See Doe, Oils {highlight=yellow:5 (1803)};"]);
  expect(partsWith("(1803); Roe, Wicks 6 (1804)")).toEqual([
    "Old BTL part 1 of 2, round 1: See Doe, Oils 5 {highlight=yellow:(1803);}",
    "Old BTL part 2 of 2, round 1: {highlight=yellow:Roe, Wicks 6 (1804)}.",
  ]);
});

test("the new rows of a footnote that was new point to the rows below that someone has to place", () => {
  const second = next(round1(OILS), LAMPS, OILS).subDoc;
  const third = next(editRow(second, 0, prove("Page 5 says so")), EDITED, OILS).subDoc;
  expect(sourcesOf(third, "FN 1").map(({ proof }) => proof[0]!.slice(0, 40))).toEqual([
    "No proof yet. The BTL changed or may mea",
    "No proof yet. The BTL changed or may mea",
    "Someone has to place this. It was added ",
  ]);
});

test("once the previous text drops out, only the features still in use require a newer reader", () => {
  const again = (first: Uint8Array, ...notes: string[]) => readSubDoc(next(next(first, ...notes).subDoc, ...notes).subDoc).record.format;
  expect(again(round1(), EDITED, OILS)).toBe(1);
  expect(again(editRow(round1(), 0, type("Notes", "Ask Ana")), EDITED, OILS)).toBe(2);
  // So would a source that is no longer cited, or what an old "Id." cited.
  const noted = (btl: string, row: number) => editRow(round1(`Lamps glow. | ${btl}`, OILS), row, type("Notes", "Ask Ana"));
  const withRemoved = again(noted("See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).", 1), "Lamps glow. | See Doe, Oils 5 (1803).", OILS);
  const withMeant = again(noted("See Doe, Oils 5 (1803); id. at 6.", 1), "Lamps glow. | See Roe, Wax 7 (1804); id. at 6.", OILS);
  expect([withRemoved, withMeant]).toEqual([3, 3]);
  // One with proof to check, which older versions would take for something typed.
  expect(again(editRow(round1(LAMPS_AT_5, OILS), 0, prove("Page 5")), LAMPS_AT_5.replace("4, 5", "4, 6"), OILS)).toBe(3);
});

test("every image and note of the sub doc that was edited in Word is still there when every BTL changes twice", () => {
  let before: Uint8Array = readFileSync("tests/fixtures/worked-in.docx");
  for (const word of ["zorb", "quib"]) {
    const live = readSubDoc(before).record.footnotes.filter(({ change }) => change?.label !== "Deleted");
    const { subDoc, labels } = next(before, ...live.map(({ fullSentence, btl }) => `${fullSentence} | ${btl.replaceAll("\n", " ")} See ${word}.`));
    expect(labels).toEqual({ Changed: live.length });
    const sorted = (one: Uint8Array) => readPictures(one).map((picture) => JSON.stringify(picture)).sort();
    expect(sorted(subDoc)).toEqual(sorted(before));
    const words = readWords(subDoc).join("\n");
    const reasons = new Set(readSubDoc(before).record.footnotes.flatMap(({ change }) => [change?.label, change?.reason]));
    const TOOLS_OWN = /^(?:FN \d+(?: .*)?|Previous [AB]TL .*|.*Back to index.*|BTL(?: part \d+ of \d+)? {2}.*|BTL part .*|Full sentence .*|No proof yet\..*|pick a date|Unassigned: type a name)$/;
    const missing = readWords(before).map((line) => line.replace(/^– |^pick a date /, "")).filter((line) => !TOOLS_OWN.test(line) && !reasons.has(line as never) && !words.includes(line));
    expect(missing).toEqual([]);
    expect(findDamage(subDoc)).toEqual([]);
    before = subDoc;
  }
});

test("the sourcing of an Id. never gets to an unrelated sentence behind another source, in that round or a later one", () => {
  const [doe, roe, wax] = ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Lamps glow. | Ruth Roe, Glass 88 (1850).", "Wax melts. | Moss, Wax 7 (1805)."];
  const treaty = "The senate rejected a treaty. | Id. at 7.";
  const worked = both(sign("Di Reed", "Oct 6, 2026"), type("Notes", "Ask Ana"), prove("Page 7 says so"));
  const second = next(editRow(round1(doe, "Oils burn in shops. | Id. at 7.", wax), 1, worked), roe, treaty, wax).subDoc;
  const third = next(second, ICE, roe, treaty, wax).subDoc;
  for (const [subDoc, live] of [[second, "FN 2"], [third, "FN 3"]] as const) {
    expect(sourcesOf(subDoc, live).map(seen).join()).not.toMatch(/Di Reed|Ask Ana|Page 7/);
    expect(sourcesOf(subDoc, "Old FN 2").map(seen).join()).toMatch(/Di Reed.*Ask Ana.*Page 7 says so/);
  }
});

test("the sourcing of a full citation doesn't follow it to a new footnote", () => {
  const glass = "Ruth Roe, Glass and Its Many Uses in the Harbor, 5 Inv. L. Rev. 4, 9 (1801).";
  const worked = both(sign("Di Reed", "Oct 6, 2026"), type("Notes", "Ask Ana"), prove("Page 9 says so"));
  const { subDoc } = next(
    editRow(round1(ICE, OILS, `Most courts reject this rule because it burdens small shops. | ${glass}`), 2, worked),
    ICE, `The senate rejected a treaty. | ${glass}`, OILS, "Many courts now reject the rule since it burdens every shop. | Roe, supra note 2, at 12.",
  );
  expect(sourcesOf(subDoc, "FN 2").map(seen).join()).not.toMatch(/Di Reed|Ask Ana|Page 9/);
  expect(sourcesOf(subDoc, "FN 4   Unsure").map(seen).join()).toMatch(/Di Reed.*Ask Ana.*Page 9 says so/);
  expect(readBack(subDoc, { hasSourcing: true })[3]!.heading).toContain("Unsure");
});

test.describe("a BTL with the same words that may mean another source", () => {
  const [DOE, ROE, WAX] = ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Lamps glow. | Ruth Roe, Glass 88 (1850).", "Wax melts. | Moss, Wax 7 (1805)."];
  const worked = both(sign("Di Reed", "Oct 6, 2026"), type("Notes", "Ask Ana"), prove("Page 7 says so"));
  const OLD = (btl: string) => [`Old BTL part 1 of 1, round 1: ${btl}`, "1 CC Di Reed: Oct 6, 2026, 1 QC Di Reed: Oct 6, 2026", "Ask Ana", "Someone has to place this / Page 7 says so"];
  const CASES: [name: string, before: string[], now: string[], btl: string, at: number][] = [
    ["Id.", [DOE, "Oils burn in shops. | Id. at 7.", WAX], [ROE, "Most oils burn in shops. | Id. at 7.", WAX], "Id. at 7.", 2],
    ["Id. on the same sentence", [DOE, "Oils burn in shops. | Id. at 7.", WAX], [ROE, "Oils burn in shops. | Id. at 7.", WAX], "Id. at 7.", 2],
    ["Id. behind an added footnote", [DOE, "Oils burn in shops. | Id. at 7.", WAX], [DOE, ICE, "Oils burn in shops. | Id. at 7.", WAX], "Id. at 7.", 3],
    ["Id. behind an added source", [DOE, "Oils burn in shops. | Id. at 7.", WAX], ["Lamps glow. | Jane Doe, Lamps 5 (1801); Ruth Roe, Glass 88 (1850).", "Oils burn in shops. | Id. at 7.", WAX], "Id. at 7.", 2],
    ["Id. on a short sentence that moved", [DOE, "The court agreed. | Id. at 7.", WAX, OILS], [DOE, WAX, "The court agreed. | Id. at 7.", OILS], "Id. at 7.", 3],
    ["a note number", [DOE, "Oils burn in shops. | See supra note 1.", WAX], [ROE, "Oils burn in shops. | See supra note 1.", WAX], "See supra note 1.", 2],
    ["a note number that nobody updated", [DOE, "Oils burn in shops. | See supra note 1.", WAX], [ICE, DOE, "Oils burn in shops. | See supra note 1.", WAX], "See supra note 1.", 3],
    ["the preceding note", [DOE, "Oils burn in shops. | See the preceding note.", WAX], [ROE, "Oils burn in shops. | See the preceding note.", WAX], "See the preceding note.", 2],
    ["a name in a note that has another source with that name now", ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn in shops. | Doe, supra note 1, at 9.", WAX], ["Lamps glow. | Jane Doe, Lamps 5 (1801); Carl Doe, Oils 6 (1802).", "Oils burn in shops. | Doe, supra note 1, at 9.", WAX], "Doe, supra note 1, at 9.", 2],
  ];
  for (const [name, before, now, btl, at] of CASES) {
    test(`${name}: the earlier sourcing is marked for someone to place, in every later round`, () => {
      let { subDoc, warnings } = next(editRow(round1(...before), 1, worked), ...now);
      for (let round = 2; round < (/note 1/.test(btl) ? 4 : 5); round++) {
        const heading = `FN ${at + (round === 4 ? 1 : 0)}`;
        const [live, ...old] = sourcesOf(subDoc, heading).map(seen);
        expect(live!.slice(0, 3)).toEqual([`BTL part 1 of 1: ${btl}`, "2 CC -, 2 QC -", ""]);
        expect(live![3]).toContain("No proof yet");
        expect(old).toEqual([OLD(btl)]);
        expect(warnings.join()).toContain(`so someone has to move their earlier sourcing to the right source: ${heading}`);
        expect(findDamage(subDoc)).toEqual([]);
        // The last round only adds a footnote at the start.
        ({ subDoc, warnings } = next(subDoc, ...(round === 3 ? ["Tar sticks. | Ash, Tar 3 (1809).", ...now] : now)));
      }
    });
  }

  const SAME: [name: string, before: string[], now: string[], at: number, row?: number][] = [
    ["a footnote was added far before an Id.", [DOE, "Oils burn in shops. | Id. at 7.", WAX], [ICE, DOE, "Oils burn in shops. | Id. at 7.", WAX], 3],
    ["only the sentence of the source changed", [DOE, "Oils burn in shops. | Id. at 7.", WAX], ["Most lamps glow. | Jane Doe, Lamps 5 (1801).", "Oils burn in shops. | Id. at 7.", WAX], 2],
    ["only the page of the source changed", ["Lamps glow. | Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801).", "Oils burn in shops. | Id. at 7.", WAX], ["Lamps glow. | Doe, Lamps, 5 Inv. L. Rev. 4, 10 (1801).", "Oils burn in shops. | Id. at 7.", WAX], 2],
    ["a footnote was added after the note it refers to", [DOE, "Oils burn in shops. | See supra note 1.", WAX], [DOE, ICE, "Oils burn in shops. | See supra note 1.", WAX], 3],
    ["another source of the note it names was deleted", ["Lamps glow. | Smith v. Jones, 12 F.3d 45 (2d Cir. 1999); Hale, Ice 9 (1807).", "Oils burn in shops. | Hale, supra note 1, at 9.", WAX], ["Lamps glow. | Hale, Ice 9 (1807).", "Oils burn in shops. | Hale, supra note 1, at 9.", WAX], 2, 2],
    ["it refers to nothing", [DOE, "Oils burn in shops. | Emphasis added.", WAX], [ROE, "Oils burn in shops. | Emphasis added.", WAX], 2],
  ];
  for (const [name, before, now, at, row = 1] of SAME) {
    test(`the sourcing stays in its row when ${name}`, () => {
      const { subDoc, warnings } = next(editRow(round1(...before), row, worked), ...now);
      expect(sourcesOf(subDoc, `FN ${at}`).map((one) => seen(one).slice(2))).toEqual([["Ask Ana", "Page 7 says so"]]);
      expect(warnings).toEqual([]);
    });
  }
});

test("the sourcing of a full citation doesn't follow it to a new sentence of the same form", () => {
  const smith = "Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999).";
  const [doe, wax, ice] = ["Lamps glow. | Jane Doe, Lamps 5 (1801).", "Wax melts. | Moss, Wax 7 (1805).", "Ice cracks. | Hale, Ice 9 (1807)."];
  const first = editRow(round1(doe, wax, ice, `The court held that the search of the car was lawful. | ${smith}`), 3, both(sign("Di Reed", "Oct 6, 2026"), prove("Page 47 says so")));
  const { subDoc } = next(first, doe, `The court held that the sale of the farm was void. | ${smith}`, wax, ice, "The court held that a search of the car was lawful. | Smith, supra note 2, at 47.");
  const has = (heading: string) => JSON.stringify(sourcesOf(subDoc, heading).map(seen));
  expect(has("FN 2")).not.toMatch(/Di Reed|Page 47/);
  expect(has("FN 5   Unsure")).toMatch(/Di Reed.*Page 47 says so/);
  expect(readBack(subDoc, { hasSourcing: true })[4]!.heading).toContain("Unsure");
  expect(findDamage(subDoc)).toEqual([]);
});

test.describe("BTL annotations", () => {
  const original = "Lamp Act § 5; Wick Act § 5.";
  const draft = (btl: string) => "Lights glow. | " + btl;
  const annotated = (prefix = "Lamp Act § ", suffix = "; Wick Act § 5.", selected = "5", input?: Uint8Array) => {
    const original = prefix + selected + suffix;
    const file = editRow(editRow(input ?? round1(draft(original)), 0, type("Notes", "Lamp only")), 1, type("Notes", "Wick only"));
    const marked = editEntries(file, (xml) => xml.replace(t(original),
      t(prefix) + t(selected).replace("<w:r>", '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr>') + t(suffix)));
    const open = new CommentedFile(marked);
    const run = Array.from(open.find("p", original, "FN 1 ATL").getElementsByTagNameNS("*", "r")).find((r) => r.getElementsByTagNameNS("*", "highlight").length)!;
    return open.sayOn(run, { text: "Check Lamp" }).save();
  };
  const rows = (file: Uint8Array) => sourcesOf(file, "FN 1", { showFormatting: true }).map(({ fields }) => fields);

  for (const [kind, btl, expected, notes] of [
    ["unchanged", original, "Lamp Act § {highlight=yellow:5}; Wick Act § 5.", ["Lamp only", "Wick only"]],
    ["reordered", "Wick Act § 5; Lamp Act § 5.", "Wick Act § 5; Lamp Act § {highlight=yellow:5}.", ["Wick only", "Lamp only"]],
  ] as const) test(kind + " sources keep the right 5 in the whole BTL", () => {
    const { subDoc } = next(annotated(), draft(btl));
    const fields = rows(subDoc);
    expect(fields.map((one) => one.Notes![0])).toEqual(notes);
    expect(fields[0]!.BTL).toEqual([expected]);
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: "5", text: ["Check Lamp"] }]);
    const paragraph = new CommentedFile(subDoc).find("p", "Lamp Act", "FN 1 ATL");
    expect(paragraph.toString().split("<w:commentRangeStart")[0]!.replace(/<[^>]+>/g, "")).toMatch(/Lamp Act § $/);
  });

  test("a removed source keeps both annotations on the old part with an explanation", () => {
    const { subDoc } = next(annotated(), draft("Wick Act § 5."));
    const [wick, lamp] = rows(subDoc);
    expect(wick!.BTL).toEqual(["Wick Act § 5."]);
    expect(wick!.Notes).toEqual(["Wick only"]);
    expect(lamp!.Notes).toEqual(["Lamp only"]);
    const old = "Old BTL part 1 of 2, round 1";
    expect(lamp![old]![0]).toBe("Lamp Act § {highlight=yellow:5};");
    expect(readShownComments(subDoc)).toMatchObject([
      { field: old, on: "5", text: ["Check Lamp"] },
      { replyTo: "Check Lamp", text: [expect.stringContaining("couldn't match")] },
    ]);
    expect(readWords(subDoc).join(" ")).toContain("couldn't match");
  });

  test("an ambiguous passage keeps the old context without marking either occurrence", () => {
    const { subDoc } = next(annotated("Jane Doe, Lamps, ", " Inv. L. Rev. 4, 6 (1801); Wick Act § 5."), draft("Jane Doe, Lamps, 5 Inv. L. Rev. 4, 5 (1801); Wick Act § 5."));
    const fields = rows(subDoc);
    expect(fields.map((one) => one.Notes![0])).toEqual(["Lamp only", "Wick only"]);
    expect(fields[0]!.BTL).toEqual(["Jane Doe, Lamps, 5 Inv. L. Rev. 4, 5 (1801); Wick Act § 5."]);
    expect(fields[0]!["BTL part 1 of 2"]![0]).toBe("Jane Doe, Lamps, 5 Inv. L. Rev. 4, 5 (1801);");
    expect(readShownComments(subDoc)).toMatchObject([
      { field: "ATL", text: ["Check Lamp"] },
      { replyTo: "Check Lamp", text: [expect.stringContaining("Jane Doe, Lamps, 5 Inv. L. Rev. 4, 6 (1801);")] },
    ]);
    expect(fields[0]!["BTL part 1 of 2"]![1]).toContain("couldn't locate");
    expect(fields[0]!["BTL part 1 of 2"]![1]).toContain("Jane Doe, Lamps, {highlight=yellow:5} Inv. L. Rev. 4, 6 (1801);");
  });

  test("deleting one of two identical numbers cannot move its annotations to the survivor", () => {
    const first = annotated("Jane Doe, Lamps, 23 Inv. L. Rev. 5, ", " (1801); Wick Act § 5.");
    const btl = "Jane Doe, Lamps, 23 Inv. L. Rev. 5 (1801); Wick Act § 5.";
    const second = next(first, draft(btl)).subDoc;
    for (const file of [second, next(second, draft(btl)).subDoc]) {
      expect(rows(file)[0]!.BTL).toEqual([btl]);
      expect(readShownComments(file)).toMatchObject([
        { field: "ATL", text: ["Check Lamp"] },
        { replyTo: "Check Lamp", text: [expect.stringContaining("couldn't locate")] },
      ]);
      expect(rows(file)[0]!["BTL part 1 of 2"]![1]).toContain("Lamps, 23 Inv. L. Rev. 5, {highlight=yellow:5} (1801);");
    }
  });

  test("a partial word follows the intact source when the separator changes", () => {
    const first = round1(draft(original));
    const marked = editEntries(first, (xml) => xml.replace(t(original),
      t("Lamp Act § 5; W") + t("ic").replace("<w:r>", '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr>') + t("k Act § 5.")));
    const previous = new CommentedFile(marked).say({ text: "Check spelling", on: "ic", after: "FN 1 ATL" }).save();
    const { subDoc } = next(previous, draft("Wick Act § 5; Lamp Act § 5."));
    expect(rows(subDoc)[0]!.BTL).toEqual(["W{highlight=yellow:ic}k Act § 5; Lamp Act § 5."]);
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: "ic", text: ["Check spelling"] }]);
  });

  test("a comment crossing two removed sources explains the original range once", () => {
    const first = new CommentedFile(round1(draft(original))).say({ text: "Check both", on: "5; Wick", after: "FN 1 ATL" }).save();
    const { subDoc } = next(first, draft("Wax Act § 7."));
    expect(readShownComments(subDoc)).toMatchObject([
      { field: "ATL", text: ["Check both"] },
      { replyTo: "Check both", text: [expect.stringContaining("Lamp Act § 5; Wick Act § 5.")] },
    ]);
  });

  test("a unique page number cannot become a note number in the same source", () => {
    const file = annotated("Jane Doe, Lamps, 23 Inv. L. Rev. 4, ", " (1801); Wick Act § 5.");
    const btl = "Jane Doe, Lamps, 23 Inv. L. Rev. 4, 6 n. 5 (1801); Wick Act § 5.";
    const { subDoc } = next(file, draft(btl));
    expect(rows(subDoc)[0]!.BTL).toEqual([btl]);
    expect(rows(subDoc)[0]!["BTL part 1 of 2"]![1]).toContain("4, {highlight=yellow:5} (1801);");
    expect(readShownComments(subDoc)).toMatchObject([{ field: "ATL" }, { replyTo: "Check Lamp", text: [expect.stringContaining("couldn't locate")] }]);
  });

  test("a period replaced when combining footnotes keeps the original highlight", () => {
    const first = round1(draft("Lamp Act § 5."), draft("Wick Act § 6."));
    const marked = editEntries(first, (xml) => xml.replace(t("Lamp Act § 5."),
      t("Lamp Act § 5") + t(".").replace("<w:r>", '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr>')));
    const { subDoc } = next(marked, draft("Lamp Act § 5; Wick Act § 6."));
    const fields = rows(subDoc);
    expect(fields).toHaveLength(2);
    expect(fields[0]!["BTL part 1 of 2"]![1]).toContain("Lamp Act § 5{highlight=yellow:.}");
    expect(fields[0]!["BTL part 1 of 2"]![1]).toContain("couldn't locate");
  });

  test("a page repeated in an unrelated explanation stays with the old pinpoint", () => {
    const first = annotated("Jane Doe, Lamps, 23 Inv. L. Rev. 4, ", " (1801); Wick Act § 5.");
    const btl = "Jane Doe, Lamps, 23 Inv. L. Rev. 4, 6 (1801) (discussing pages 4, 5 of a ledger); Wick Act § 5.";
    const { subDoc } = next(first, draft(btl));
    expect(rows(subDoc)[0]!.BTL).toEqual([btl]);
    expect(rows(subDoc)[0]!["BTL part 1 of 2"]![1]).toContain("4, {highlight=yellow:5} (1801);");
    expect(readShownComments(subDoc)).toMatchObject([{ field: "ATL" }, { replyTo: "Check Lamp", text: [expect.stringContaining("couldn't locate")] }]);
  });

  for (const [kind, prefix, selected, suffix, before, after] of [
    ["repeated number", "Jane Doe, Lamps, 23 Inv. L. Rev. 5," + " ".repeat(22), "5", " (1801); Wick Act § 5.", "Jane Doe, Lamps, 23 Inv. L. Rev. 5, ", " (1801); Wick Act § 5."],
    ["repeated word", "Jane Doe, Lamps and ", "Lamps", ", 23 Inv. L. Rev. 4, 5 (1801); Wick Act § 5.", "Jane Doe, Lamps and  ", ", 23 Inv. L. Rev. 4, 5 (1801); Wick Act § 5."],
    ["partial word", "Jane Doe, L", "am", "ps, 23 Inv. L. Rev. 4, 5 (1801); Wick Act § 5.", "Jane Doe, L", "ps, 23 Inv. L. Rev. 4, 6 (1801); Wick Act § 5."],
    ["selected trailing space", "Lamp ", "Act ", "§ 5; Wick Act § 5.", "Wick Act § 5; Lamp ", "§ 5."],
    ["leading separator space", "Lamp Act § 5;", " Wick", " Act § 5.", "", " Act § 5; Lamp Act § 5."],
  ] as const) test(kind + " follows the original passage", () => {
    const first = annotated(prefix, suffix, selected);
    const { subDoc } = next(first, draft(before + selected.trimStart() + after));
    // The comment ends before a selected trailing space, so Word has two highlighted runs.
    const marked = selected.endsWith(" ") ? "{highlight=yellow:Act}{highlight=yellow: }" : "{highlight=yellow:" + selected.trim() + "}";
    expect(rows(subDoc)[0]!.BTL).toEqual([before + marked + after]);
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: selected.trim(), text: ["Check Lamp"] }]);
    const paragraph = new CommentedFile(subDoc).find("p", before + selected.trimStart() + after, "FN 1 ATL");
    expect(paragraph.toString().split("<w:commentRangeStart")[0]!.replace(/<[^>]+>/g, "")).toBe("BTL  " + before);
  });

  test("separating old proof after an ATL link edit keeps the unchanged BTL annotations", () => {
    const linked = (url: string) => editPart(linkedDraft(url, ["", ""]), "word/footnotes.xml", (xml) => xml.replace(/Lamp Act(?![^]*Lamp Act)/, "Wick Act"));
    const first = annotated(undefined, undefined, undefined, createSubDoc({ draft: linked("https://example.org/A") }).subDoc);
    const { subDoc } = createSubDoc({ draft: linked("https://example.org/B"), previousSubDoc: first });
    expect(rows(subDoc)[0]!.BTL).toEqual(["Lamp Act § {highlight=yellow:5}; Wick Act § 5."]);
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: "5", text: ["Check Lamp"] }]);
    expect(readWords(subDoc).join(" ")).not.toContain("couldn't match");
  });

  test("a leading signal stays first as the marked source moves to second", () => {
    const first = annotated("See Lamp Act § ");
    const { subDoc } = next(first, draft("See Wick Act § 5; Lamp Act § 5."));
    expect(rows(subDoc).map((row) => row.Notes![0])).toEqual(["Wick only", "Lamp only"]);
    expect(rows(subDoc)[0]!.BTL).toEqual(["See Wick Act § 5; Lamp Act § {highlight=yellow:5}."]);
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: "5" }]);
    const line = new CommentedFile(subDoc).find("p", "See Wick", "FN 1 ATL");
    expect(line.toString().split("<w:commentRangeStart")[0]!.replace(/<[^>]+>/g, "")).toMatch(/Lamp Act § $/);
  });

  test("a selection spans a collapsed space in a matched source", () => {
    const suffix = ", 23 Inv. L. Rev. 4, 5 (1801); Wick Act § 5.";
    const first = annotated("Jane Doe, ", suffix, "Lamps and  Lamps");
    const { subDoc } = next(first, draft("Jane Doe, Lamps and Lamps" + suffix));
    // The comparison can divide a single highlight at the changed space.
    expect(rows(subDoc)[0]!.BTL![0]!.replaceAll("}{highlight=yellow:", "")).toBe("Jane Doe, {highlight=yellow:Lamps and Lamps}" + suffix);
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: "Lamps and Lamps" }]);
  });

  test("a combined source keeps its mark on the new text when ATL proof stays behind", () => {
    const base = linkedDraft("https://example.org/A", [""]);
    const body = editPart(base, "word/document.xml", (xml) => xml.replace(fn(1), fn(1) + fn(2)));
    const two = editPart(body, "word/footnotes.xml", (xml) => xml.replace("Lamp Act § 5", "Lamp Act §  5")
      .replace("</w:footnotes>", '<w:footnote w:id="2">' + p(t("Wick Act § 6.")) + "</w:footnote></w:footnotes>"));
    const one = editPart(linkedDraft("https://example.org/B", [""]), "word/footnotes.xml", (xml) => xml.replace(t("."), t("; Wick Act § 6.")));
    const first = annotated("Lamp Act §  ", ".", "5", createSubDoc({ draft: two }).subDoc);
    const { subDoc } = createSubDoc({ draft: one, previousSubDoc: first });
    const fields = rows(subDoc);
    expect(fields[0]!["BTL part 1 of 2"]).toEqual(["Lamp Act § {highlight=yellow:5};"]);
    expect(fields.slice(2).map((row) => row.Notes![0])).toContain("Lamp only");
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: "5" }]);
  });

  for (const [kind, prefix, words, newPrefix, newWords, tail] of [
    ["moving signal", "See Jane Doe, ", "Lamps", "See Wick Act § 5; Jane Doe, ", "Lamps", "."],
    ["shrinking gap", "Jane Doe, ", "Lamps and  Lamps", "Jane Doe, ", "Lamps and Lamps", "; Wick Act § 5."],
  ] as const) test(kind + " and a later pinpoint edit preserve a unique title", () => {
    const first = annotated(prefix, ", 23 Inv. L. Rev. 4, 5 (1801); Wick Act § 5.", words);
    const suffix = ", 23 Inv. L. Rev. 4, 6 (1801)" + tail;
    const { subDoc } = next(first, draft(newPrefix + newWords + suffix));
    expect(rows(subDoc)[0]!.BTL![0]!.replaceAll("}{highlight=yellow:", "")).toBe(newPrefix + "{highlight=yellow:" + newWords + "}" + suffix);
    expect(readShownComments(subDoc)).toMatchObject([{ field: "BTL", on: newWords }]);
  });
});
