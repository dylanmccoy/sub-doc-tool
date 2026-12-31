import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { LeadError } from "../src/lead-error";
import { readSubDoc } from "../src/sub-doc-reader";
import type { AnswerKey } from "./known-answer/answer-key";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editBody, editEntries } from "./support/edit-word";
import { NOBODY, readBack, readIndex, readIndexTable } from "./support/read-back";

/** A draft with one paragraph and footnote for each "sentence | BTL". */
const draftOf = (...footnotes: string[]) => {
  const parts = footnotes.map((one) => one.split(" | ") as [string, string]);
  return buildDraft({ body: parts.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(parts.map(([, btl], i) => [i + 1, btl])) });
};

const LAMPS = "Lamps glow. | See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).";
const OILS = "Oils burn. | Moss, Tar 7 (1805).";
const WAX = "Wax melts. | Reed, Wax 8 (1806).";
const ICE = "Ice cracks. | Hale, Ice 9 (1807).";

const round1 = (draft = draftOf(LAMPS, OILS, WAX)) =>
  createSubDoc({
    draft,
    cc: [{ person: "Ana Lark", footnotes: "1-2" }],
    qc: [{ person: "Ben Moss", footnotes: "1" }, { person: "Cy Fenn", footnotes: "2-3" }],
    customFields: ["Topic"],
  }).subDoc;
const next = (previousSubDoc: Uint8Array, ...footnotes: string[]) => createSubDoc({ draft: draftOf(...footnotes), previousSubDoc });

/** Each row's sign-offs, such as "1 CC Ana Lark: Oct 6, 2026". */
const signOffs = (subDoc: Uint8Array) =>
  readBack(subDoc).map(({ heading, sources }) => [heading.split("   ")[0], ...sources.map((source) => source.signOffs.map(({ round, job, who, date }) => `${round} ${job} ${who === NOBODY ? "-" : who}${date === "[pick a date]" ? "" : `: ${date}`}`))]);

/** Who has what job to do, without the footnotes. */
const needsAttention = (subDoc: Uint8Array) => readIndexTable(subDoc, "Needs attention this round").map((cells) => cells.slice(0, 2).flat());

/** Acts out Word on the nth sign-off below the index: someone types a name and picks a date. */
const sign = (subDoc: Uint8Array, nth: number, name: string, date?: string) =>
  editEntries(subDoc, (xml) => {
    const lines = xml.split(/(?=<w:tr><w:tc><w:tcPr><w:tcW w:w="1008")/);
    const own = lines.filter((line) => /<w:t xml:space="preserve">(?:CC|QC)<\/w:t>/.test(line.slice(0, 900)));
    const line = own[nth]!;
    const [before, nameControl, ...rest] = line.split(/(?=<w:sdt>)/);
    const fill = (control: string, words: string) =>
      control.replace("<w:showingPlcHdr/>", "").replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t(words)}</w:sdtContent>`);
    let [dateControl, ...others] = rest;
    if (date) dateControl = fill(dateControl!, date).replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">');
    lines[lines.indexOf(line)] = [before, fill(nameControl!, name), dateControl, ...others].join("");
    return lines.join("");
  });

test("a new draft and the current sub doc become the next round, with a label and the old number on every entry", () => {
  const result = next(round1(), LAMPS, ICE, WAX);
  expect(result).toMatchObject({ round: 2, entryCount: 4, labels: { Unchanged: 2, New: 1, Deleted: 1 }, assignmentWarnings: [] });
  expect(readSubDoc(result.subDoc).record.round).toBe(2);
});

test("the headings say what happened to each footnote, and deleted ones are in a section at the end", () => {
  const { subDoc } = next(round1(), ICE, LAMPS, WAX);
  expect(readBack(subDoc).map(({ heading, section }) => [heading, section])).toEqual([
    ["FN 1   New   Added or edited in round 2. No footnote in round 1 has the same text", undefined],
    ["FN 2 (was 1)   Renumbered   Only the number changed", undefined],
    ["FN 3   Unchanged   Nothing changed", undefined],
    ["Old FN 2   Deleted   Deleted or edited in round 2, where no footnote has the same text", "Deleted footnotes"],
  ]);
  const deleted = readBack(subDoc).at(-1)!;
  expect(deleted.sources[0]!.footnote).toBe("Old FN 2");
  expect(deleted.fields).toMatchObject({ ATL: ["Oils burn."], BTL: ["Moss, Tar 7 (1805)."] });
});

test("the index lists every footnote with its old and new number, label, reason, and CC and QC people", () => {
  const { subDoc } = next(round1(), ICE, LAMPS, WAX);
  const [NEW, OLD] = ["Added or edited in round 2. No footnote in round 1 has the same text", "Deleted or edited in round 2, where no footnote has the same text"];
  expect(readIndexTable(subDoc, "All footnotes")).toEqual([
    [[`[1 → FN 1   New   ${NEW}]`], ["–"], ["New"], ["Ice cracks."], [NEW], ["Unassigned"], ["Unassigned"]],
    [["[2 → FN 2 (was 1)   Renumbered   Only the number changed]"], ["1"], ["Renumbered"], ["Lamps glow."], ["Only the number changed"], ["Ana Lark"], ["Ben Moss"]],
    [["[3 → FN 3   Unchanged   Nothing changed]"], ["3"], ["Unchanged"], ["Wax melts."], ["Nothing changed"], ["Unassigned"], ["Cy Fenn"]],
    [["–"], [`[2 → Old FN 2   Deleted   ${OLD}]`], ["Deleted"], ["Oils burn."], [OLD], ["Ana Lark"], ["Cy Fenn"]],
  ]);
});

test("the comparison uses what the previous sub doc stored, not the text that people can see and change", () => {
  const edited = editEntries(round1(), (xml) => xml.replaceAll("Lamps glow.", "Edited by mistake.").replaceAll("Moss, Tar 7", "Moss, Tar 77").replaceAll(">FN 3<", ">FN 30<"));
  const labels = readBack(next(edited, LAMPS, OILS, WAX).subDoc, { hasSourcing: true }).map(({ heading, fields }) => [heading, fields.ATL, fields.BTL]);
  expect(labels).toEqual([
    ["FN 1   Unchanged   Nothing changed", ["Lamps glow."], ["See Doe, Oils 5 (1803); Roe, Wicks 6 (1804)."]],
    ["FN 2   Unchanged   Nothing changed", ["Oils burn."], ["Moss, Tar 7 (1805)."]],
    ["FN 3   Unchanged   Nothing changed", ["Wax melts."], ["Reed, Wax 8 (1806)."]],
  ]);
});

test("assignments follow the footnote, and a new footnote has blank sign-offs in the new round", () => {
  expect(signOffs(next(round1(), ICE, WAX, LAMPS).subDoc)).toEqual([
    ["FN 1", ["2 CC -", "2 QC -"]],
    ["FN 2 (was 3)", ["1 CC -", "1 QC Cy Fenn"]],
    ["FN 3 (was 1)", ["1 CC Ana Lark", "1 QC Ben Moss"], ["1 CC Ana Lark", "1 QC Ben Moss"]],
    ["Old FN 2", ["1 CC Ana Lark", "1 QC Cy Fenn"]],
  ]);
});

test("names and dates that people filled in follow each source, and finished work needs no attention", () => {
  // Sign-offs 0 to 3 are the two sources of FN 1. Number 4 is the CC of FN 2, and 6 the CC of FN 3.
  let worked = sign(round1(), 0, "Di Reed", "Oct 6, 2026");
  worked = sign(worked, 3, "Eli Voss");
  worked = sign(worked, 4, "Ana Lark", "Oct 6, 2026");
  worked = sign(worked, 6, "Flo Hart", "soon");
  const { subDoc, warnings } = next(worked, WAX, LAMPS, OILS);
  expect(warnings).toEqual(["These sign-offs have a date but count as unfinished: FN 3 (CC: “soon” isn't a date the tool can read). They are kept as they are."]);
  expect(signOffs(subDoc)).toEqual([
    ["FN 1 (was 3)", ["1 CC Flo Hart: soon", "1 QC Cy Fenn"]],
    ["FN 2 (was 1)", ["1 CC Di Reed: Oct 6, 2026", "1 QC Ben Moss"], ["1 CC Ana Lark", "1 QC Eli Voss"]],
    ["FN 3 (was 2)", ["1 CC Ana Lark: Oct 6, 2026", "1 QC Cy Fenn"]],
  ]);
  const plain = (cells: string[][]) => cells.map((cell) => cell.join().replace(/\[(\d+) → [^\]]*\]/g, "$1"));
  expect(readIndexTable(subDoc, "Needs attention this round").map(plain)).toEqual([
    ["Ana Lark", "CC", "2"],
    ["Ben Moss", "QC", "2"],
    ["Cy Fenn", "QC", "1, 3"],
    ["Eli Voss", "QC", "2"],
    ["Flo Hart", "CC", "1"],
  ]);
  expect(readSubDoc(subDoc).rows[1]!.signOffs[0]).toEqual({ round: "1", job: "CC", name: "Di Reed", date: "Oct 6, 2026", storedDate: "2026-10-06" });
});

test("a deleted footnote's unfinished sign-offs need no attention", () => {
  const seen = readIndexTable(next(round1(), WAX).subDoc, "Needs attention this round").map((row) => row.map((cell) => cell.join()));
  expect(seen).toEqual([["Unassigned", "CC", expect.stringMatching(/^\[1 → FN 1 [^\]]*\]$/)], ["Cy Fenn", "QC", expect.stringMatching(/^\[1 → FN 1 [^\]]*\]$/)]]);
});

test("when nothing needs attention, the index says so", () => {
  const worked = [0, 1].reduce((subDoc, nth) => sign(subDoc, nth, "Ana Lark", "Oct 6, 2026"), round1(draftOf(OILS)));
  expect(readIndex(next(worked, OILS).subDoc)).toContain("Nothing. Every sign-off had a name and a date when this round was created, except any on deleted footnotes.");
});

test("only a name with nothing but a date counts as done", () => {
  const isListed = (name: string, date: string) => {
    const worked = sign(sign(round1(draftOf(OILS)), 0, name, date), 1, "Cy Fenn", "Oct 6, 2026");
    return !readIndex(next(worked, OILS).subDoc).some((block) => typeof block === "string" && block.startsWith("Nothing."));
  };
  const done = ["Oct 6, 2026", "October 6", "Tue, Oct. 6th, 2026", "6 Oct 2026", "6. Oct. 26", "10/6", "10/6/26", "31/12/2026", "6.10.2026", "2026-10-06"];
  const notDone = ["by Oct 15", "asked 10/12", "week 2", "half done, 3 of 5", "3-5", "Oct 2026", "soon", "10/45", "45/10/2026", "10/0626", "Oct 6, 2026?", "20261006"];
  expect(done.filter((date) => isListed("Ana Lark", date))).toEqual([]);
  expect(notDone.filter((date) => !isListed("Ana Lark", date))).toEqual([]);
});

test("a date without a name still needs attention", () => {
  const worked = editEntries(sign(createSubDoc({ draft: draftOf(OILS) }).subDoc, 1, "Cy Fenn", "Oct 6, 2026"), (xml) => xml.replace("<w:showingPlcHdr/><w:date>", "<w:date>").replace(">pick a date<", ">Oct 6, 2026<"));
  const { subDoc } = next(worked, OILS);
  expect(signOffs(subDoc)).toEqual([["FN 1", ["1 CC -: Oct 6, 2026", "1 QC Cy Fenn: Oct 6, 2026"]]]);
  expect(needsAttention(subDoc)).toEqual([["Unassigned", "CC"]]);
});

for (const [kind, field] of [
  ["a simple field", '<w:fldSimple w:instr=" DATE \\@ &quot;M/d/yyyy&quot; "><w:r><w:t>10/6/2026</w:t></w:r></w:fldSimple>'],
  ["a field in parts", '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DA</w:instrText></w:r><w:r><w:instrText>TE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>10/6/2026</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'],
] as const) {
  test(`a date that Word updates by itself never counts as done, even in later rounds: ${kind}`, () => {
    const worked = [0, 1].reduce((subDoc, nth) => sign(subDoc, nth, "Ana Lark", "Oct 6, 2026"), round1(draftOf(OILS)));
    const second = next(editEntries(worked, (xml) => xml.replace(t("Oct 6, 2026"), () => field)), OILS).subDoc;
    const third = next(second, OILS).subDoc;
    for (const subDoc of [second, third]) {
      expect(signOffs(subDoc)).toEqual([["FN 1", ["1 CC Ana Lark: 10/6/2026 (from a date that Word kept updating)", "1 QC Ana Lark: Oct 6, 2026"]]]);
      expect(needsAttention(subDoc)).toEqual([["Ana Lark", "CC"]]);
    }
  });
}

test("when one of two people did a job and the sentence changed, it is asked for again, but only once", () => {
  const first = createSubDoc({ draft: draftOf(OILS), cc: [{ person: "Ana Lark", footnotes: "1" }, { person: "Bo Finch", footnotes: "1" }], qc: [{ person: "Cy Fenn", footnotes: "1" }] }).subDoc;
  const second = next(sign(first, 0, "Ana Lark", "Oct 6, 2026"), "Most oils burn. | Moss, Tar 7 (1805).").subDoc;
  expect(signOffs(second)).toEqual([["FN 1", ["1 CC Ana Lark: Oct 6, 2026", "1 CC Bo Finch", "1 QC Cy Fenn", "2 CC -"]]]);
  const third = next(second, "Many oils burn. | Moss, Tar 7 (1805).").subDoc;
  expect(signOffs(third)).toEqual([["FN 1", ["1 CC Ana Lark: Oct 6, 2026", "1 CC Bo Finch", "1 QC Cy Fenn", "2 CC -"]]]);
});

for (const job of ["", "CC/QC", "CC (2nd)", "Cite check"]) {
  test(`the lead is told about a sign-off on a line whose job is "${job}"`, () => {
    const worked = editEntries(createSubDoc({ draft: draftOf(OILS, WAX) }).subDoc, (xml) =>
      xml.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, (line) => line + `<w:tr>${["1", job, "Dana Reed", "Oct 7, 2026"].map((words) => `<w:tc>${p(t(words))}</w:tc>`).join("")}</w:tr>`),
    );
    expect(next(worked, OILS, WAX, ICE).warnings).toEqual([expect.stringMatching(/some may be missing or out of date: FN 1\.$/)]);
  });
}

test("words between the entries and an arrow on a screenshot are kept, so the lead needs no warning", () => {
  const first = createSubDoc({ draft: draftOf(OILS, WAX) }).subDoc;
  const beside = (xml: string, more: string) => xml.replace(/(<w:p>(?:(?!<w:p>).)*NoProof.*?)<\/w:p>/s, (_, line: string) => `${line}${more}</w:p>`);
  expect(next(editEntries(first, (xml) => beside(xml, "<w:r><w:pict/></w:r>")), OILS, WAX, ICE).warnings).toEqual([]);
  const between = editEntries(first, (xml) => xml.replace(/(<w:pStyle w:val="Heading2"\/>.*?<\/w:p>)/s, (all) => all + p(t("CC Dana Reed, Oct 7, 2026"))));
  const { subDoc, warnings } = next(between, OILS, WAX, ICE);
  expect(warnings).toEqual([]);
  expect(readBack(subDoc, { hasSourcing: true })[0]!.above).toEqual(["CC Dana Reed, Oct 7, 2026"]);
});

test("a finished sign-off is asked for again when the sentence changed, and an unfinished one isn't doubled", () => {
  const worked = sign(round1(draftOf(OILS)), 0, "Ana Lark", "Oct 6, 2026");
  const { subDoc } = next(worked, "Most oils burn. | Moss, Tar 7 (1805).");
  expect(readBack(subDoc)[0]!.heading).toBe("FN 1   Changed   The sentence changed");
  expect(signOffs(subDoc)).toEqual([["FN 1", ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss", "2 CC -"]]]);
  expect(readIndexTable(subDoc, "All footnotes")[0]!.slice(5)).toEqual([["Ana Lark", "Unassigned"], ["Ben Moss"]]);
});

test("custom fields and settings follow, with what people typed for each source", () => {
  const draft = buildDraft({ body: p(t("Lamps glow"), fn(1), t(" and dim.")), footnotes: { 1: "See Doe, Oils 5 (1803); Roe, Wicks 6 (1804)." } });
  const { subDoc } = createSubDoc({ draft, customFields: ["Topic", "Rule"], showFullSentence: false });
  const typed = editEntries(subDoc, (xml) => {
    let nth = 0;
    return xml.replace(/>Topic<\/w:t><\/w:r><w:r><w:t xml:space="preserve"> {2}<\/w:t><\/w:r>/g, (all) => all + (++nth === 2 ? `${t("Taxes & <tar>")}</w:p><w:p>${t("in 1802")}` : ""));
  });
  const after = createSubDoc({ draft, previousSubDoc: typed, customFields: ["Ignored"], showFullSentence: true });
  const [{ sources }] = readBack(after.subDoc) as [ReturnType<typeof readBack>[number]];
  expect(sources.map(({ fields }) => [fields.Topic, fields.Rule, fields["Full sentence"]])).toEqual([[[""], [""], undefined], [["Taxes & <tar>", "in 1802"], [""], undefined]]);
  expect(readSubDoc(after.subDoc).rows.map(({ customFields }) => customFields.map(({ text }) => text))).toEqual([["", ""], ["Taxes & <tar>\nin 1802", ""]]);
});

test("repeated footnotes such as Id. are matched by their position and sentence", () => {
  const before = [OILS, "Lamps glow. | Id.", "Ice cracks. | Id.", WAX, "Tar sticks. | Id."];
  const names = createSubDoc({ draft: draftOf(...before), cc: ["Ana", "Ben", "Cy", "Di", "Eli"].map((person, i) => ({ person, footnotes: `${i + 1}` })) }).subDoc;
  const { subDoc } = next(names, "Air cools. | Hale, Air 3 (1809).", OILS, "Lamps glow. | Id.", WAX, "Most tar sticks. | Id.");
  const cc = readBack(subDoc).map(({ heading, sources }) => `${heading.split(/ {3}/).slice(0, 2).join(" ")}: ${sources[0]!.signOffs[0]!.who}`);
  expect(cc).toEqual([`FN 1 New: ${NOBODY}`, "FN 2 (was 1) Renumbered: Ana", "FN 3 (was 2) Renumbered: Ben", "FN 4 Renumbered: Di", "FN 5 Changed: Eli", "Old FN 3 Deleted: Cy"].map((one) => one.replace("FN 4 Renumbered", "FN 4 Unchanged")));
});

test("links go to the footnote that has the number now, and a deleted footnote's text has none", () => {
  const before = [LAMPS, "Oils burn. | Doe, supra note 1, at 4.", "Tar sticks. | See supra note 2."];
  const { subDoc } = next(round1(draftOf(...before)), LAMPS, WAX, "Oils burn. | Doe, supra note 1, at 4.");
  const seen = readBack(subDoc, { showLinks: true }).map(({ heading, fields }) => [heading.split("   ")[0], fields.BTL![0]]);
  expect(seen.slice(2)).toEqual([
    ["FN 3 (was 2)", "Doe, supra [note 1 → FN 1   Unchanged   Nothing changed], at 4."],
    ["Old FN 3", "See supra note 2."],
  ]);
});

test("a third round restores the returning IDs and gives new work fresh IDs", () => {
  const second = next(round1(), LAMPS, ICE, WAX);
  const third = next(second.subDoc, ICE, OILS, WAX, "Rain falls. | Pine, Clouds 10 (1808).");
  expect(third.round).toBe(3);
  expect(third.warnings).toEqual([]);
  expect(readBack(third.subDoc).map(({ heading }) => heading.split("   ").slice(0, 2).join(" "))).toEqual(["FN 1 (was 2) Renumbered", "FN 2 New", "FN 3 Unchanged", "FN 4 New", "Old FN 1 Deleted"]);
  expect(readBack(third.subDoc)[1]!.heading).toContain("Returned");
  expect(signOffs(third.subDoc).slice(0, 2)).toEqual([["FN 1 (was 2)", ["2 CC -", "2 QC -"]], ["FN 2", ["1 CC Ana Lark", "1 QC Cy Fenn"]]]);
  const { footnotes } = readSubDoc(third.subDoc).record;
  expect(footnotes.map(({ id, sources }) => [id, ...sources.map((source) => source.id)])).toEqual([["f4", "s5"], ["f2", "s3"], ["f3", "s4"], ["f5", "s6"], ["f1", "s1", "s2"]]);
});

test("nothing the tool wrote in a later round is taken for something people added", () => {
  const { subDoc } = next(round1(), ICE, LAMPS, WAX);
  const { rows, outsideRows } = readSubDoc(subDoc);
  expect(outsideRows).toEqual([]);
  expect(rows.map(({ otherText, notes }) => [otherText, notes])).toEqual(rows.map(() => [[], ""]));
  const typed = editBody(subDoc, (xml) => xml.replace(/(has an entry of its own, without the sourcing\.<\/w:t><\/w:r><\/w:p>)/, (all) => all + p(t("Ask Ana about these."))));
  expect(readSubDoc(typed).outsideRows).toEqual([{ heading: "", otherText: ["Ask Ana about these."], screenshots: [], linkedPictures: [] }]);
});

test("the sub doc says what isn't supported yet, and where the proof of an edited footnote is", () => {
  const { subDoc } = next(round1(), ICE, LAMPS);
  const words = readIndex(subDoc).filter((block) => typeof block === "string").join("\n");
  expect(words).toContain("It shows round 2 as it was when the round was created.");
  expect(words).toContain("Don't use this sub doc for real work yet, and keep the earlier sub docs.");
  expect(words).toContain("Check Unsure entries for earlier sourcing");
  expect(words).not.toContain("sub doc comments");
  expect(words).not.toMatch(/can\'t recognize|screenshots|\bnotes/);
  const proof = readBack(subDoc).map(({ sources }) => sources[0]!.proof[0]);
  expect(proof).toEqual([
    expect.stringMatching(/^No proof yet\. If this footnote was edited, look for its proof under “Deleted footnotes” at the end\./),
    "No proof yet. Paste the screenshot over this line.",
    "This row had no screenshot when the footnote was deleted.",
    "This row had no screenshot when the footnote was deleted.",
  ]);
  expect(readIndex(round1()).join()).not.toContain("real work");
});

test.describe("when it isn't certain which source a sign-off belongs to, the lead is told where to look", () => {
  const rowsOf = (xml: string) => [...xml.matchAll(/<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?NoProof.*?<\/w:tr>/gs)].map(([row]) => row);
  const signed = () => sign(round1(), 0, "Di Reed", "Oct 6, 2026");

  test("a row was deleted", () => {
    const { subDoc, warnings } = next(editEntries(signed(), (xml) => xml.replace(rowsOf(xml)[0]!, "")), LAMPS, OILS, WAX, ICE);
    expect(warnings).toEqual([expect.stringMatching(/^The rows of these sources are gone: FN 1 \(BTL part 1 of 2\)\. /)]);
    expect(signOffs(subDoc)[0]).toEqual(["FN 1", ["1 CC Ana Lark", "1 QC Ben Moss"], ["1 CC Ana Lark", "1 QC Ben Moss"]]);
  });

  test("a row was copied without its bookmark, so the original is still certain and the copy stays below it", () => {
    const copy = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
    const { subDoc, warnings } = next(editEntries(signed(), (xml) => xml.replace(rowsOf(xml)[0]!, (row) => row + copy(row))), LAMPS, OILS, WAX, ICE);
    expect(warnings).toEqual([]);
    const [di, ana] = [["1 CC Di Reed: Oct 6, 2026", "1 QC Ben Moss"], ["1 CC Ana Lark", "1 QC Ben Moss"]];
    expect(signOffs(subDoc)[0]).toEqual(["FN 1", di, di, ana]);
  });

  test("the line of one job was deleted", () => {
    const { subDoc, warnings } = next(editEntries(round1(), (xml) => xml.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, "")), LAMPS, OILS, WAX, ICE);
    expect(warnings).toEqual([expect.stringMatching(/^These .* no longer in their sources' rows\. FN 1 \(BTL part 1 of 2\): QC of round 1 by Ben Moss\. The new/)]);
    expect(signOffs(subDoc)[0]![1]).toEqual(["1 CC Ana Lark", "1 QC Ben Moss"]);
  });
});

test("a line that someone copied from another row doesn't take away what is in this one", () => {
  const worked = sign(round1(draftOf(OILS, WAX)), 2, "Ana Lark", "Oct 6, 2026");
  const copied = editEntries(worked, (xml) => {
    const [first, second] = [...xml.matchAll(/<w:p>(?:(?!<w:p>).)*BTL part 1 of 1.*?<\/w:p>/gs)].map(([line]) => line);
    return xml.replace(second!, () => first!.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "") + second);
  });
  const { subDoc, warnings } = next(copied, OILS, WAX, ICE);
  expect(signOffs(subDoc)[1]).toEqual(["FN 2", ["1 CC Ana Lark: Oct 6, 2026", "1 QC Cy Fenn"]]);
  expect(warnings).toEqual([]);
});

test.describe("custom field text is carried over, or the lead is told where to look", () => {
  const TOPIC = /<w:p>(?:(?!<w:p>).)*>Topic<.*?<\/w:p>/s;
  const typed = (more = "") => editEntries(round1(draftOf(OILS)), (xml) => xml.replace(TOPIC, (line) => line.replace("</w:p>", () => `${t("Oil prices")}</w:p>${more}`)));
  const topic = (subDoc: Uint8Array) => readBack(subDoc)[0]!.fields.Topic;

  test("its name was typed over", () => {
    const { warnings } = next(editEntries(round1(draftOf(OILS)), (xml) => xml.replace(TOPIC, p(t("Oil prices, see file 3")))), OILS, ICE);
    expect(warnings).toEqual([expect.stringMatching(/some may be missing or out of date: FN 1\.$/)]);
  });

  test("the name of the next field was typed over", () => {
    const { warnings } = next(editEntries(typed(p(t("Second line")) + p(t("Third line"))), (xml) => xml.replace(">Notes<", ">Memo<")), OILS, ICE);
    expect(warnings).toEqual([expect.stringMatching(/some may be missing or out of date: FN 1\.$/)]);
  });

  test("its row lost its marker in a later round", () => {
    const second = next(typed(), OILS, ICE).subDoc;
    expect(topic(second)).toEqual(["Oil prices"]);
    const { warnings } = next(editEntries(second, (xml) => xml.replace(/_sd_f1_s1/, "gone").replace(/<w:tag w:val="sd:f1\.s1"\/>/, "")), OILS, ICE, WAX);
    expect(warnings).toEqual([expect.stringMatching(/^The tool can't tell which row .*: FN 1\. /)]);
  });
});

test("a date without a name was for the old text, so a changed footnote asks for the job again", () => {
  const worked = editEntries(createSubDoc({ draft: draftOf(OILS) }).subDoc, (xml) => xml.replace("<w:showingPlcHdr/><w:date>", "<w:date>").replace(">pick a date<", ">Oct 6, 2026<"));
  expect(signOffs(next(worked, "Most oils burn. | Moss, Tar 7 (1805).").subDoc)).toEqual([["FN 1", ["1 CC -: Oct 6, 2026", "1 QC -", "2 CC -"]]]);
});

test("a footnote deleted in an earlier round isn't counted as deleted in this one", () => {
  const second = next(round1(), LAMPS, OILS);
  expect(second).toMatchObject({ entryCount: 3, labels: { Unchanged: 2, Deleted: 1 }, deletedEarlier: 0 });
  const third = next(second.subDoc, LAMPS, ICE);
  expect(third).toMatchObject({ entryCount: 4, labels: { Unchanged: 1, New: 1, Deleted: 1 }, deletedEarlier: 1 });
});

test("a symbol that changed is never called unchanged", () => {
  const withSymbol = (character: string) =>
    buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: p(t("Lamps of "), `<w:r><w:sym w:font="Symbol" w:char="${character}"/></w:r>`, t(" 5 oils. Lamp Act § 4.")) } });
  const { subDoc, warnings } = createSubDoc({ draft: withSymbol("F0B3"), previousSubDoc: createSubDoc({ draft: withSymbol("F0A3") }).subDoc });
  expect(readBack(subDoc)[0]!.heading).toBe("FN 1   Changed   It has a symbol, equation, picture or other content that the tool can't compare");
  expect(warnings).toEqual([]);
});

test.describe("files that are probably the wrong ones", () => {
  const messageOf = (make: () => unknown) => {
    try {
      make();
    } catch (error) {
      expect(error).toBeInstanceOf(LeadError);
      return (error as Error).message;
    }
    return undefined;
  };

  test("the same draft again, or another article", () => {
    expect(next(round1(), LAMPS, OILS, WAX).warnings).toEqual(["Every footnote in this draft is the same as in round 1. Check that you selected the new draft."]);
    expect(next(round1(), ICE).warnings).toEqual(["No footnote in this draft matches one in the round 1 sub doc. Check that both files are for the same article."]);
  });

  test("only guesses still warn about the wrong article even when every old entry has a candidate", () => {
    const previous = round1(draftOf("Most lamps in town glow at night. | Doe, Lamps 5 (1801)."));
    const maybe = "Many lamps in town glow at night. | Hale, Ice 88 (1807).";
    for (const draft of [[maybe], [ICE, maybe]]) {
      const { labels, warnings } = next(previous, ...draft);
      expect(labels.Unsure).toBe(1);
      expect(warnings).toContain("No footnote in this draft could be matched with certainty. Check that both files are for the same article.");
    }
  });

  test("a draft in place of the sub doc, and a sub doc in place of the draft", () => {
    expect(messageOf(() => createSubDoc({ draft: draftOf(LAMPS), previousSubDoc: draftOf(LAMPS) }))).toContain("doesn't have the information this tool stores in a sub doc");
    expect(messageOf(() => createSubDoc({ draft: round1(), previousSubDoc: round1() }))).toBe("The file selected as the article draft is a sub doc that this tool made. Select the article draft.");
  });
});

test("the files are never changed", () => {
  const [draft, previousSubDoc] = [draftOf(ICE, LAMPS), round1()];
  const copies = [draft.slice(), previousSubDoc.slice()];
  createSubDoc({ draft, previousSubDoc });
  expect([draft, previousSubDoc]).toEqual(copies);
});

test("the invented pair: each footnote's names follow it, and only footnotes the key allows are matched", () => {
  const file = (name: string) => readFileSync(`tests/fixtures/known-answer/${name}`);
  const key = JSON.parse(file("answer-key.json").toString()) as AnswerKey;
  const cc = key.round1.footnotes.map(({ number }) => ({ person: `Person ${number}`, footnotes: String(number) }));
  const first = createSubDoc({ draft: file("round-1.docx"), cc }).subDoc;
  const { subDoc, labels, entryCount } = createSubDoc({ draft: file("round-2.docx"), previousSubDoc: first });
  const { rows, outsideRows, record } = readSubDoc(subDoc);
  expect(outsideRows).toEqual([]);
  expect(rows.flatMap(({ otherText }) => otherText)).toEqual([]);

  const live = record.footnotes.filter(({ change }) => change!.label !== "Deleted");
  expect(live.map(({ number }) => number)).toEqual(key.round2.footnotes.map(({ number }) => number));
  live.forEach(({ change, sources }, i) => {
    const oldNumbers = change!.previousNumbers ?? (change!.previousNumber !== undefined ? [change!.previousNumber] : []);
    if (oldNumbers.length > 0) expect(oldNumbers).toEqual(expect.arrayContaining(oldNumbers.filter((old) => key.round2.footnotes[i]!.previous.includes(old))));
    if (change!.previousNumbers) expect(oldNumbers).toEqual(key.round2.footnotes[i]!.previous);
    else if (change!.previousNumber !== undefined) expect(key.round2.footnotes[i]!.previous).toContain(change!.previousNumber);
    for (const source of sources) {
      const owner = source.fromNote ?? change!.previousNumber;
      expect(source.cc).toEqual(owner === undefined ? [] : [`Person ${owner}`]);
    }
  });
  // Every round 1 footnote is in the new sub doc once.
  const kept = record.footnotes.flatMap(({ change }) => change!.previousNumbers ?? change!.previousNumber ?? []);
  expect(kept.sort((a, b) => a - b)).toEqual(key.round1.footnotes.map(({ number }) => number));
  expect(entryCount).toBe(record.footnotes.length);
  expect(Object.values(labels).reduce((sum, count) => sum + count, 0)).toBe(entryCount);
});

test("a sub doc that people edited in desktop Word can start a new round", () => {
  const previousSubDoc = readFileSync("tests/fixtures/worked-in.docx");
  const { footnotes } = readSubDoc(previousSubDoc).record;
  const { subDoc, warnings } = next(previousSubDoc, ...footnotes.map(({ atl, btl }) => `${atl} (all of it). | ${btl}`).reverse());
  // "Supra note 1" and "Id." have the same words, but the footnotes they refer to changed places.
  expect(warnings).toEqual([
    expect.stringMatching(/^The tool can't tell which row .*: FN 3 \(BTL part 3 of 3\), FN 5\. /),
    expect.stringMatching(/^Screenshots .* missing or were replaced: FN 3 \(BTL part 3 of 3\)\. /),
    expect.stringMatching(/^Someone changed the ATL, BTL .*: FN 3, FN 6\. /),
    expect.stringMatching(/^These .* no longer in their sources' rows\. FN 6 \(BTL part 1 of 2\): CC of .* and QC of .*, FN 6 \(BTL part 2 of 2\): CC of .* and QC of /),
    "The BTL of these footnotes changed or may mean another source now, so someone has to move their earlier sourcing to the right source: FN 3 (was 4), FN 5 (was 2).",
  ]);
  const [first] = readBack(subDoc, { hasSourcing: true }).find(({ heading }) => heading.startsWith("FN 6 (was 1)"))!.sources;
  // Its ATL changed.
  expect(first!.signOffs.map(({ round, job, who, date }) => [round, job, who, date].join(" "))).toEqual([
    "1 CC Di Reed Oct 6, 2026",
    "1 QC Ben Moss Oct 9, 2026",
    `2 CC ${NOBODY} [pick a date]`,
    `2 QC ${NOBODY} [pick a date]`,
  ]);
});

test("a sole return is recognized even when all active entries disappear", () => {
  const back = next(next(round1(), OILS).subDoc, LAMPS);
  expect(back.warnings).toEqual([]);
  expect(back.deletedEarlier).toBe(1);
  expect(back.labels).toEqual({ New: 1, Deleted: 1 });
});

test("identical rivals and uncertain references leave earlier work under Deleted footnotes", () => {
  for (const [original, later] of [
    [[LAMPS, LAMPS], [LAMPS]],
    [[LAMPS], [LAMPS, LAMPS]],
    ...["Id.", "See supra note 1.", "[image]", "Smith at 47.", "Doe, Lamps, at 9.", "Smith, 12 F.3d at 47.", "Hale, Ice 9 (1807); Smith at 47."].map((btl) => [[`It glows. | ${btl}`], [`It glows. | ${btl}`]]),
  ] as [string[], string[]][]) {
    const absent = next(round1(draftOf(ICE, ...original, OILS)), OILS);
    const back = next(absent.subDoc, OILS, ...later);
    expect(back.deletedEarlier).toBe(original.length + 1);
    expect(readBack(back.subDoc)[1]!.heading).not.toContain("Returned");
  }
});

test("a return alone cannot vouch for other unrelated additions when every active footnote disappears", () => {
  const back = next(next(round1(), OILS).subDoc, LAMPS, ICE, "Rain falls. | Pine, Clouds 10 (1808).", "Sand shifts. | Dune Act § 5.");
  expect(back.warnings.join()).toContain("Check that both files are for the same article");
  expect(back.warnings.join()).toContain("active");
});

test("one return cannot vouch for guesses about the active footnotes", () => {
  const ships = "Ships cross the harbor. | Moss, Sail 8.";
  const lamps = "Most lanterns in town glow at night. | Slate, Fuel 5.";
  const doors = "Doors keep out the rain. | Tern, Materials 9.";
  const guess = "Many lanterns in town glow at night. | Rook, Roads 88.";
  const fresh = "Only steam engines need grease. | Ash, Machines 19.";
  for (const active of [[lamps], [lamps, doors]]) {
    const second = next(round1(draftOf(ships, ...active)), ...active).subDoc;
    const back = next(second, ships, guess, fresh);
    expect(back.labels.Unsure).toBe(1);
    expect(readBack(back.subDoc)[0]!.heading).toContain("Returned");
    expect(back.warnings.join()).toContain("matched with certainty to an active footnote in round 2");
    expect(next(second, ships, guess).warnings.join()).toContain("matched with certainty to an active footnote in round 2");
    expect(next(second, ships, lamps).warnings).toEqual([]);
  }
});
