import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editEntries } from "./support/edit-word";
import { NOBODY, readBack, readIndexTable, type SeenSource } from "./support/read-back";
import { findDamage, readPictures, readWords } from "./support/sourcing";

/** A draft with one paragraph and footnote for each "sentence | BTL". */
const draftOf = (...footnotes: string[]) => {
  const parts = footnotes.map((one) => one.split(" | ") as [string, string]);
  return buildDraft({ body: parts.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(parts.map(([, btl], i) => [i + 1, btl])) });
};
const LAMPS = "Lamps glow. | See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).";
const EDITED = "Lamps glow. | See Doe, Oils 5 (1803); Roe, Wicks 66 (1804).";
const AGAIN = "Lamps glow. | See Doe, Oils 55 (1803); Roe, Wicks 66 (1804).";
const OILS = "Oils burn. | Moss, Tar 7 (1805).";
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
const WARNING = (...where: string[]) => `The BTL of these footnotes changed, so someone has to move their earlier sourcing to the right source: ${where.join(", ")}.`;

test("when the BTL changed, its sources have new rows, and the earlier sourcing stays in the entry, marked for someone to place", () => {
  const before = editRow(round1(), 0, both(sign("Ana Lark", "Oct 6, 2026"), type("Notes", "Ask Ana"), prove("Page 5 says so")));
  const { subDoc, warnings } = next(before, ICE, EDITED, OILS);
  expect(warnings).toEqual([WARNING("FN 2 (was 1)")]);
  expect(readBack(subDoc)[1]!.heading).toBe("FN 2 (was 1)   Changed   The BTL changed");
  const sources = sourcesOf(subDoc, "FN 2 (was 1)");
  expect(sources.map(seen)).toEqual([
    ["BTL part 1 of 2: See Doe, Oils 5 (1803);", "2 CC -, 2 QC -", "", "No proof yet"],
    ["BTL part 2 of 2: Roe, Wicks 66 (1804).", "2 CC -, 2 QC -", "", "No proof yet"],
    ["Old BTL part 1 of 2, round 1: See Doe, Oils 5 (1803);", DONE, "Ask Ana", "Someone has to place this / Page 5 says so"],
    // Nobody did anything for this one, but it still shows who has it.
    ["Old BTL part 2 of 2, round 1: Roe, Wicks 6 (1804).", "1 CC Ana Lark, 1 QC Ben Moss", "", "This row is for an earlier BTL of this footnote"],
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
    ["BTL part 1 of 2: See Doe, Oils 5 (1803);", "2 CC -, 1 QC Ben Moss"],
    ["BTL part 2 of 2: Roe, Wicks 66 (1804).", "2 CC -, 1 QC Ben Moss"],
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
    const signed = editRow(second(), 1, both(sign("Di Reed", "Oct 7, 2026"), prove("Page 66 says so")));
    const { subDoc } = next(signed, AGAIN, OILS);
    expect(sourcesOf(subDoc, "FN 1").map(seen)).toEqual([
      ["BTL part 1 of 2: See Doe, Oils 55 (1803);", "3 CC -, 3 QC -", "", "No proof yet"],
      ["BTL part 2 of 2: Roe, Wicks 66 (1804).", "3 CC -, 3 QC -", "", "No proof yet"],
      ["Old BTL part 2 of 2, round 2: Roe, Wicks 66 (1804).", "2 CC Di Reed: Oct 7, 2026, 2 QC Di Reed: Oct 7, 2026", "", "Someone has to place this / Page 66 says so"],
      old,
      ["Old BTL part 2 of 2, round 1: Roe, Wicks 6 (1804).", "1 CC Ana Lark, 1 QC Ben Moss", "", "This row is for an earlier BTL of this footnote"],
    ]);
    expect(findDamage(subDoc)).toEqual([]);
    const ids = readSubDoc(subDoc).record.footnotes.flatMap(({ sources }) => sources.map(({ id }) => id));
    expect(new Set(ids).size).toBe(ids.length);
  });

  test("a row that someone deleted after placing it doesn't come back", () => {
    const placed = editRow(editRow(second(), 3, () => ""), 2, () => "");
    const { subDoc, warnings } = next(placed, EDITED, OILS, ICE);
    expect(warnings).toEqual([]);
    expect(sourcesOf(subDoc, "FN 1").map(seen)).toEqual([
      ["BTL part 1 of 2: See Doe, Oils 5 (1803);", "2 CC -, 2 QC -", "", "No proof yet"],
      ["BTL part 2 of 2: Roe, Wicks 66 (1804).", "2 CC -, 2 QC -", "", "No proof yet"],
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
      "BTL part 1 of 2: See Doe, Oils 5 (1803);",
      "BTL part 2 of 2: Roe, Wicks 66 (1804).",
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
  const before = round1(OILS, "Lamps glow. | Moss, supra note 1, at 9.");
  const signed = editRow(before, 1, sign("Ana Lark", "Oct 6, 2026"));
  const [now, old] = sourcesOf(next(signed, ICE, OILS, "Lamps glow. | Moss, supra note 2, at 9.").subDoc, "FN 3 (was 2)", { showLinks: true });
  expect(now!.fields["BTL part 1 of 1"]![0]).toContain("[note 2 → FN 2");
  expect(old!.fields["Old BTL part 1 of 1, round 1"]).toEqual(["Moss, supra note 1, at 9."]);
});

test("an uncertain match keeps the old sourcing under the deleted footnotes, and both entries name the other", () => {
  const before = editRow(round1("Most lamps in town glow at night. | Doe, Lamps 5 (1801).", OILS), 0, type("Notes", "Ask Ana"));
  const { subDoc } = next(before, "Many lamps in town glow at night. | Hale, Ice 88 (1807).", OILS);
  const entries = readBack(subDoc);
  expect(entries.map(({ heading }) => heading)).toEqual([
    "FN 1   New   Added, moved or edited in round 2. It may be old footnote 1, under “Deleted footnotes”",
    "FN 2   Unchanged   Nothing changed",
    "Old FN 1   Deleted   Deleted, moved or edited in round 2. It may be footnote 1 of that round",
  ]);
  expect(entries[0]!.sources[0]!.proof[0]).toContain("look for its proof under “Deleted footnotes”");
  expect(entries[2]!.fields.Notes).toEqual(["Ask Ana"]);
  expect(readSubDoc(subDoc).outsideRows).toEqual([]);
});

test("the words that version 0.10.0 wrote aren't taken for something people typed", () => {
  const before = readFileSync("tests/fixtures/round-2-from-0.10.0.docx");
  const { rows, outsideRows } = readSubDoc(before);
  expect([outsideRows, rows.flatMap(({ otherText }) => otherText)]).toEqual([[], []]);
  expect(next(before, LAMPS, OILS, ICE).warnings).toEqual([]);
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
    expect(sourcesOf(subDoc, "FN 1").at(-1)!.proof).toEqual(["This row is for an earlier BTL of this footnote. It has nothing that someone has to place."]);
  }
});

test("a highlight on the whole BTL stays on words that it still has, or goes with the old part", () => {
  const marked = (words: string) => (row: string) => row.replace(/(>BTL<.*?)<w:r><w:t xml:space="preserve">(See Doe[^<]*)<\/w:t><\/w:r>/s, (_, start: string, all: string) => {
    const [before, after] = all.split(words) as [string, string];
    return `${start}${t(before)}<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">${words}</w:t></w:r>${t(after)}`;
  });
  const partsWith = (words: string) =>
    sourcesOf(next(editRow(round1(), 0, marked(words)), EDITED, OILS).subDoc, "FN 1", { showFormatting: true }).flatMap(({ fields }) => Object.entries(fields).filter(([, lines]) => lines.join().includes("{highlight")).map(([name, lines]) => `${name}: ${lines}`));
  expect(partsWith("Doe, Oils")).toEqual(["BTL: See {highlight=yellow:Doe, Oils} 5 (1803); Roe, Wicks 66 (1804)."]);
  expect(partsWith("(1803); Roe, Wicks 6 (1804)")).toEqual([
    "Old BTL part 1 of 2, round 1: See Doe, Oils 5 {highlight=yellow:(1803);}",
    "Old BTL part 2 of 2, round 1: {highlight=yellow:Roe, Wicks 6 (1804)}.",
  ]);
});

test("the new rows of a footnote that was new point to the rows below that someone has to place", () => {
  const second = next(round1(OILS), LAMPS, OILS).subDoc;
  const third = next(editRow(second, 0, prove("Page 5 says so")), EDITED, OILS).subDoc;
  expect(sourcesOf(third, "FN 1").map(({ proof }) => proof[0]!.slice(0, 40))).toEqual([
    "No proof yet. The BTL changed, so look f",
    "No proof yet. The BTL changed, so look f",
    "Someone has to place this. It was added ",
  ]);
});

test("a sub doc without old parts can still be read by the version that doesn't know them", () => {
  expect(readSubDoc(next(round1(), EDITED, OILS).subDoc).record.format).toBe(1);
  expect(readSubDoc(next(editRow(round1(), 0, type("Notes", "Ask Ana")), EDITED, OILS).subDoc).record.format).toBe(2);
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
    const TOOLS_OWN = /^(?:FN \d+(?: .*)?|.*Back to index.*|BTL(?: part \d+ of \d+)? {2}.*|BTL part .*|Full sentence .*|No proof yet\..*|pick a date|Unassigned: type a name)$/;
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
  expect(sourcesOf(subDoc, "Old FN 3").map(seen).join()).toMatch(/Di Reed.*Ask Ana.*Page 9 says so/);
  expect(readWords(subDoc).join("\n")).toContain("It may be old footnote 3");
});
