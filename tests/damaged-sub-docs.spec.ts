import { readFileSync } from "node:fs";
import { DOMParser, type Element } from "@xmldom/xmldom";
import { expect, test } from "@playwright/test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { version } from "../package.json";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { gone, tracked } from "./fixtures/tracked-shapes";
import { addComments, commentEnd, commentStart } from "./known-answer/comments";
import { CommentedFile, tidyComments } from "./support/comment-in-word";
import { both, editRow, picture, prove, ROW, screenshots, sign, type } from "./support/edit-rows";
import { editBody, editEntries, editPart } from "./support/edit-word";
import { readShownComments } from "./support/read-comments";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";
import { LINE_KINDS, pasteAtRandom, PASTES, PLACING, readFinished, readOwnRows } from "./support/damage-at-random";
import { findDamage, readPictures, readWords } from "./support/sourcing";

const draftOf = (...footnotes: string[]) => {
  const parts = footnotes.map((one) => one.split(" | ") as [string, string]);
  return buildDraft({ body: parts.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(parts.map(([, btl], i) => [i + 1, btl])) });
};
const LAMPS = "Lamps glow. | See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).";
const OILS = "Oils burn. | Moss, Tar 7 (1805).";
const WAX = "Wax melts. | Reed, Wax 8 (1806).";
const ICE = "Ice cracks. | Hale, Ice 9 (1807).";
const TAR = "Tar sticks. | Finch, Tar 3 (1808).";
const next = (previousSubDoc: Uint8Array, ...footnotes: string[]) => createSubDoc({ draft: draftOf(...footnotes), previousSubDoc });

const WHO = ["Ana Lark", "Ben Moss", "Cy Fenn", "Di Reed", "Eli Voss", "Flo Hart"];
/**
 * Round 2, with a screenshot, a note and finished sign-offs in every row. The rows are FN 1 (0 and 1), FN 2 (2), FN 3 (3), FN 4 (4)
 * and the deleted Old FN 4 (5).
 */
const WORKED = (() => {
  const first = screenshots(createSubDoc({ draft: draftOf(LAMPS, OILS, WAX, ICE), customFields: ["Topic"] }).subDoc, 1, 2, 3, 4, 5, 6, 7, 8);
  const filled = [0, 1, 2, 3, 4].reduce((subDoc, i) => editRow(subDoc, i, both(prove(p(picture(`rIdShot${i + 1}`, 914400, 457200))), type("Notes", t(`note ${i + 1}`)), sign(WHO[i]!, `Oct ${i + 1}, 2026`))), first);
  const second = next(filled, LAMPS, OILS, WAX, TAR).subDoc;
  return editRow(screenshots(second, 6, 7), 4, both(prove(p(picture("rIdShot6", 914400, 457200))), type("Notes", t("note 6")), sign(WHO[5]!, "Oct 6, 2026")));
})();
const PLUMS = "Lamps glow. | See Doe, Oils 55 (1803); Pym, Plums 9 (1809).";
const MOSS = "Oils burn. | Moss, Tar 77 (1805).";
/**
 * Round 3, after the BTLs of FN 1 and FN 2 changed. The rows are FN 1's new ones (0 and 1) and old parts (2 and 3), FN 2's new one (4)
 * and old part (5), FN 3 (6), FN 4 (7) and the deleted Old FN 4 (8). The new rows are finished too.
 */
const WITH_OLD_PARTS = [["Gus Pine", 0], ["Hal Rowe", 1], ["Ida Swan", 4]].reduce(
  (subDoc, [who, row], i) => editRow(subDoc, row as number, both(prove(p(t(`note ${i + 7} is the proof`))), type("Notes", t(`note ${i + 7}`)), sign(who as string, `Oct ${i + 7}, 2026`))),
  next(WORKED, PLUMS, MOSS, WAX, TAR).subDoc,
);
/** The second one changes FN 1's BTL again. */
const AFTER_OLD_PARTS = [[PLUMS, MOSS, WAX, TAR, "Air cools. | Hale, Air 3 (1809)."], [MOSS, PLUMS.replace("9 (", "99 ("), TAR]];
/**
 * Another round 3, where some sources keep their rows. The rows are FN 1's source that is still cited (0) and the one that is no longer
 * cited (1), FN 2's new one (2) and old part (3), FN 3, where someone has to check the proof (4), FN 4 (5) and the deleted Old FN 4 (6).
 */
const KEPT = ["Lamps glow. | See Doe, Oils 5 (1803).", MOSS, "Wax melts. | See Reed, Wax 8 (1806).", TAR];
const WITH_KEPT_ROWS = editRow(next(WORKED, ...KEPT).subDoc, 2, both(prove(p(t("note 7 is the proof"))), type("Notes", t("note 7")), sign("Ida Swan", "Oct 7, 2026")));
/** The second one changes FN 1 and FN 2 again, and the third has the source that wasn't cited any more. */
const AFTER_KEPT_ROWS = [
  [...KEPT, "Air cools. | Hale, Air 3 (1809)."],
  [MOSS.replace("Moss", "See Moss"), "Lamps glow. | Pym, Plums 9 (1809); Doe, Oils 5 (1803).", "Wax melts. | See Reed, Wax 8 (1806).", TAR],
  [MOSS, "Lamps glow. | See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).", "Wax melts. | See Reed, Wax 8 (1806).", TAR],
];
const DRAFTS = [[LAMPS, OILS, WAX, TAR, "Air cools. | Hale, Air 3 (1809)."], [OILS, LAMPS, TAR]];

/** The same sub doc if Ana Lark had signed everything on one day. */
const byOnePerson = (subDoc: Uint8Array) => {
  const byAna = (xml: string) => WHO.concat("Gus Pine", "Hal Rowe", "Ida Swan").reduce((left, who) => left.replaceAll(who, "Ana Lark"), xml).replace(/Oct \d+, 2026/g, "Oct 1, 2026");
  return editPart(editEntries(subDoc, byAna), "customXml/item1.xml", byAna);
};

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const closestCell = (el: Element): Element => (el.localName === "tc" ? el : closestCell(el.parentNode as Element));
/** Every line of four cells with a name and a date, such as "Ana Lark, Oct 1, 2026". */
function finished(subDoc: Uint8Array): string[] {
  const document = new DOMParser().parseFromString(strFromU8(unzipSync(subDoc)["word/document.xml"]!), "text/xml");
  const cells = (row: Element) => Array.from(row.childNodes as Iterable<Element>).filter((el) => el.localName === "tc").map((cell) => Array.from(cell.getElementsByTagNameNS(W, "t")).filter((el) => closestCell(el) === cell).map((el) => el.textContent).join(""));
  return Array.from(document.getElementsByTagNameNS(W, "tr"), cells).flatMap((row) => (WHO.includes(row.at(-2)!) && /2026/.test(row.at(-1)!) ? [row.slice(-2).join(", ")] : []));
}
const counted = (some: string[]) => some.reduce((counts, one) => counts.set(one, (counts.get(one) ?? 0) + 1), new Map<string, number>());
/** What is in one list and not, or not as often, in the other. */
const missing = (before: string[], after: string[]) => {
  const left = counted(after);
  return [...counted(before)].filter(([one, count]) => (left.get(one) ?? 0) < count).map(([one]) => one);
};
const notesIn = (subDoc: Uint8Array) => readWords(subDoc).flatMap((line) => line.match(/note \d+/g) ?? []);
const seen = (subDoc: Uint8Array) => [...readPictures(subDoc).map((one) => JSON.stringify(one)), ...notesIn(subDoc), ...finished(subDoc)];

const HEADING = /<w:p><w:pPr><w:pStyle w:val="Heading2"\/>(?:(?!<\/w:p>).)*<\/w:p>/gs;
const headingOf = (xml: string, name: string) => [...xml.matchAll(HEADING)].map(([one]) => one).find((one) => one.includes(`>${name}<`))!;
const entryOf = (xml: string, name: string) => {
  const start = xml.indexOf(headingOf(xml, name));
  return xml.slice(start, xml.indexOf('<w:p><w:pPr><w:pStyle w:val="Heading2"/>', start + 1));
};
/** Word joins two tables when nothing is left between them. */
const joinTables = (xml: string) => xml.replace(/<\/w:tbl><w:tbl><w:tblPr>.*?<\/w:tblGrid>/gs, "");
const withoutBookmarks = (xml: string) => xml.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
const without = (name: string) => (xml: string) => joinTables(xml.replace(headingOf(xml, name), ""));
/** Empties the left side of a row and types something there. */
const clear = (words = "") => (row: string) => row.replace(/^(<w:tr>.*?<\/w:tcPr>).*(?=<\/w:tc><w:tc><w:tcPr>(?:(?!<w:tcPr>).)*$)/s, (_, start: string) => start + p(t(words)));
const entryXml = (subDoc: Uint8Array) => {
  let entries = "";
  try {
    editEntries(subDoc, (xml) => (entries = xml));
  } catch {
    // It is only read.
  }
  return entries;
};
const rowsOf = (xml: string) => [...xml.matchAll(ROW)].map(([row]) => row);
const editRows = (edit: (rows: string[]) => string[]) => (xml: string) => {
  const rows = edit(rowsOf(xml));
  let i = 0;
  return xml.replace(ROW, () => rows[i++]!);
};
const nth = (at: number, edit: (row: string) => string) => editRows((rows) => rows.map((row, i) => (i === at ? edit(row) : row)));
const SIGN_OFFS = /<w:tbl>(?:(?!<w:tbl>).)*?>Round<.*?<\/w:tbl>/s;
const steps = (...edits: ((xml: string) => string)[]) => (xml: string) => edits.reduce((left, edit) => edit(left), xml);

const rowsUnder = (subDoc: Uint8Array, heading: string) => readBack(subDoc, { hasSourcing: true }).find((entry) => entry.heading.startsWith(heading))!.sources;
const unplaced = (subDoc: Uint8Array) => {
  const words = readWords(subDoc);
  return words.lastIndexOf("Unplaced") < 0 ? [] : words.slice(words.lastIndexOf("Unplaced") + 2);
};


const WARNINGS = {
  toPlace: /^The BTL of these footnotes changed or may mean another source now, .*: (.*)\.$/,
  entries: /^These entries are gone: (.*?)\. The new/,
  headings: /^These entries have lost their headings: (.*?)\. The new/,
  missing: /^The rows of these sources are gone: (.*?)\. The new/,
  unclear: /^The tool can't tell which row belongs to these sources, .*?: (.*?)\. Everything/,
  unmatched: /^Some rows can't be matched to an entry: (.*)\.$/,
  moved: /^Rows of these footnotes were outside their own entries: (.*?)\. In the/,
  copied: /^Someone copied these entries: (.*?)\. The rows/,
  screenshots: /^Screenshots .* are missing or were replaced: (.*?)\. Look/,
  text: /^Someone changed the ATL, BTL or other text from the draft in these entries: (.*?)\. That/,
  dates: /^These sign-offs have a date but count as unfinished: (.*)\. They are kept as they are\.$/,
  lostOldParts: /^Rows for old parts of a BTL were deleted, .*? the sub doc\. (.*?)\. The new/,
  signOffTables: /^Rows in these entries have a table of sign-offs that isn't their own, .*?: (.*?)\. It is/,
  nested: /^Rows in these entries were inside another row: (.*?)\. In the new/,
  uncertain: /^The tool wasn't certain about every sign-off .*: (.*)\.$/,
  pastedSignOffs: /^These finished sign-offs were added to a source's row, and are or were in another row too\. (.*)\. Check/,
  restored: /^These sign-offs are no longer in their sources' rows\. (.*)\. The new/,
  restoredMaybeMoved: /^These sign-offs are no longer in their sources' rows, but may have been moved\. (.*)\. The new/,
  lostCopies: /^Rows that someone added are gone, or no longer have these sign-offs\. (.*)\. Another row in the same entry/,
  unsureSignOffs: /and were changed, moved or deleted\. (.*)\. Compare/,
  lostSignOffs: /^These sign-offs were in rows that someone added, and are gone\. (.*)\. They won't/,
  signOffs: /^The tool wasn't certain about every sign-off .* out of date: (.*)\.$/,
  unplaced: /^The tool can't tell where some things belong\. (They)/,
  lostComments: /^(The tool can't tell) which comments in the round \d+ sub doc came from the article\./,
  lost: /^The information that this tool stores in a sub doc is (missing or damaged)/,
  newer: /^This sub doc was made with a newer version of the tool \((.*?)\)/,
};
/** What the lead is told, such as { headings: "FN 2" }. */
const told = (warnings: string[]) =>
  Object.fromEntries(
    warnings.map((warning) => {
      const [kind, form] = Object.entries(WARNINGS).find(([, one]) => one.test(warning)) ?? [warning, /()/];
      return [kind, form.exec(warning)![1]];
    }),
  );

const beforeEnd = (more: (xml: string) => string) => (xml: string) => xml.replace(/(?=<w:sectPr)/, () => more(xml));
const EMPTY_ROW = (words: string) => `<w:tr><w:tc>${p(t(words))}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
/** The words that show where things are: each entry's notes, then what is unplaced. */
const notesOf = (subDoc: Uint8Array, heading: string) => rowsUnder(subDoc, heading).map(({ fields }) => Object.values(fields).flat().join(" ").match(/note \d+|Extra/g)?.join() ?? "");

interface Case {
  edit: (xml: string) => string;
  told: Record<string, string>;
  /** What each row of an entry has afterwards. */
  entries?: Record<string, string[]>;
  unplaced?: unknown;
}
const UNPLACED = { unplaced: "They" };
const CASES: Record<string, Case> = {
  "a heading was deleted": { edit: without("FN 2"), told: { headings: "FN 2" }, entries: { "FN 1": ["note 1", "note 2"], "FN 2": ["note 3"] } },
  "a heading was deleted, and a row was added below its row": {
    edit: steps(nth(2, (row) => row + EMPTY_ROW("Extra")), without("FN 2")),
    told: { headings: "FN 2" },
    entries: { "FN 1": ["note 1", "note 2"], "FN 2": ["note 3", "Extra"] },
  },
  "a heading was deleted, and the row below it emptied": {
    edit: steps(nth(2, clear("Extra")), without("FN 2")),
    told: { headings: "FN 2", unclear: "FN 2", unmatched: "FN 1 or FN 2", ...UNPLACED },
    entries: { "FN 1": ["note 1", "note 2"], "FN 2": [""], "FN 3": ["note 4"] },
    unplaced: ["This can be from FN 1 or FN 2, because a heading was missing or a row was moved in round 2:", "Extra"],
  },
  "a heading was deleted, with words above it": {
    edit: (xml) => xml.replace(headingOf(xml, "FN 2"), p(t("Extra"))),
    told: { headings: "FN 2", ...UNPLACED },
    unplaced: ["This can be from FN 1 or FN 2, because a heading was missing or a row was moved in round 2:", "Extra"],
  },
  "a heading was deleted with Track Changes on": {
    edit: (xml) =>
      xml.replace(headingOf(xml, "FN 2"), (one) => one.replace(/<w:pStyle w:val="Heading2"\/>(<w:shd [^>]*>)?/, '$&<w:rPr><w:del w:id="9001" w:author="Ana"/></w:rPr>').replace(/<w:r>.*?<\/w:r>/gs, (run) => `<w:del w:id="9002" w:author="Ana">${run.replaceAll("w:t>", "w:delText>").replaceAll("<w:t ", "<w:delText ")}</w:del>`)),
    told: { headings: "FN 2" },
    entries: { "FN 2": ["note 3"] },
  },
  "a heading was cut in two, and the second line names another footnote": {
    edit: (xml) => xml.replace(headingOf(xml, "FN 2"), (one) => one.replace(/(<w:r>(?:(?!<w:r>).)*?Unchanged)/s, `</w:p><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>${t("see FN 1 ")}$1`)),
    told: {},
    entries: { "FN 1": ["note 1", "note 2"], "FN 2": ["note 3"] },
  },
  "the first heading was deleted, and a row was added in its entry": {
    edit: steps(nth(0, (row) => row + EMPTY_ROW("Extra")), without("FN 1")),
    told: { headings: "FN 1" },
    entries: { "FN 1": ["note 1", "Extra", "note 2"] },
  },
  "the first heading was deleted, and a row of its entry emptied": {
    edit: steps(nth(1, clear("Extra")), without("FN 1")),
    told: { headings: "FN 1", unclear: "FN 1 (BTL part 2 of 2)" },
    entries: { "FN 1": ["note 1", "Extra", ""] },
  },
  "the first heading was deleted, and all of its rows emptied": {
    edit: steps(nth(0, clear("Extra")), nth(1, clear("Extra")), (xml) => xml.replace(headingOf(xml, "FN 1"), p())),
    told: { headings: "FN 1", unclear: "FN 1 (BTL part 1 of 2), FN 1 (BTL part 2 of 2)", ...UNPLACED },
    unplaced: ["Extra", "Extra"],
  },
  "two headings were deleted, and the rows below them emptied": {
    edit: steps(nth(2, clear("Extra")), nth(3, clear("Extra")), without("FN 2"), without("FN 3")),
    told: { headings: "FN 2, FN 3", unclear: "FN 2, FN 3", unmatched: "FN 1 or FN 2 or FN 3", ...UNPLACED },
    entries: { "FN 1": ["note 1", "note 2"] },
    unplaced: expect.arrayContaining(["This can be from FN 1 or FN 2 or FN 3, because a heading was missing or a row was moved in round 2:"]),
  },
  "two headings were deleted": { edit: steps(without("FN 2"), without("FN 3")), told: { headings: "FN 2, FN 3" }, entries: { "FN 2": ["note 3"], "FN 3": ["note 4"] } },
  "every heading was deleted": { edit: (xml) => joinTables(xml.replace(HEADING, "")), told: { headings: "FN 1, FN 2, FN 3, FN 4, Old FN 4" }, entries: { "FN 1": ["note 1", "note 2"], "Old FN 4": ["note 5"] } },
  "a heading was typed over": {
    edit: (xml) => xml.replace(headingOf(xml, "FN 2"), (one) => withoutBookmarks(one).replace(/>FN 2</, ">FN 22<")),
    told: { headings: "FN 2" },
    entries: { "FN 2": ["note 3"] },
  },
  "a heading only lost its hidden bookmark": { edit: (xml) => xml.replace(headingOf(xml, "FN 2"), withoutBookmarks), told: {}, entries: { "FN 2": ["note 3"] } },
  "a heading was moved to the end": {
    edit: (xml) => joinTables(beforeEnd(() => headingOf(xml, "FN 2"))(xml.replace(headingOf(xml, "FN 2"), ""))),
    told: { moved: "FN 2" },
    entries: { "FN 1": ["note 1", "note 2"], "FN 2": ["note 3"] },
  },
  "an entry nobody can recognize": {
    edit: beforeEnd((xml) => withoutBookmarks(headingOf(xml, "FN 2")).replace(">FN 2<", ">FN 77<") + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>${EMPTY_ROW("Extra")}</w:tbl>`),
    told: { unmatched: "FN 77", ...UNPLACED },
    unplaced: ["Someone changed this heading in round 2: FN 77 Unchanged Nothing changed", "Extra"],
  },
  "an entry of another article's sub doc was added": {
    edit: beforeEnd((xml) => withoutBookmarks(entryOf(xml, "FN 2")).replace(">FN 2<", ">FN 300<").replace(/sd:f\d+\.s\d+/g, "sd:f900.s900").replace(/>FN 2 ATL</g, ">FN 300 ATL<").replaceAll("Oils burn.", "Rope frays.").replaceAll("Moss, Tar 7 (1805).", "Extra")),
    told: { unmatched: "FN 300", ...UNPLACED },
    unplaced: expect.arrayContaining(["FN 300 ATL Rope frays.", "BTL Extra"]),
  },
  "an entry of another article's sub doc with the same IDs was added": {
    edit: beforeEnd((xml) => withoutBookmarks(entryOf(xml, "FN 2")).replace(">FN 2<", ">FN 300<").replace(/>FN 2 ATL</g, ">FN 300 ATL<").replaceAll("Oils burn.", "Rope frays.").replaceAll("Moss, Tar 7 (1805).", "Extra")),
    told: { unmatched: "FN 300", ...UNPLACED },
    entries: { "FN 2": ["note 3"] },
    unplaced: expect.arrayContaining(["FN 300 ATL Rope frays.", "BTL Extra"]),
  },
  "an entry was copied": { edit: beforeEnd((xml) => withoutBookmarks(entryOf(xml, "FN 2"))), told: { copied: "FN 2" }, entries: { "FN 2": ["note 3", "note 3"] } },
  "an entry was moved": { edit: (xml) => beforeEnd(() => entryOf(xml, "FN 2"))(xml.replace(entryOf(xml, "FN 2"), "")), told: {}, entries: { "FN 2": ["note 3"], "Old FN 4": ["note 5"] } },
  "an entry was moved, and lost its bookmarks": { edit: (xml) => beforeEnd(() => withoutBookmarks(entryOf(xml, "FN 2")))(xml.replace(entryOf(xml, "FN 2"), "")), told: {}, entries: { "FN 2": ["note 3"] } },
  "an entry was deleted": { edit: (xml) => xml.replace(entryOf(xml, "FN 2"), ""), told: { entries: "FN 2", screenshots: "FN 2" }, entries: { "FN 1": ["note 1", "note 2"], "FN 2": [""] } },
  "two entries were merged into one table row": {
    edit: steps(editRows(([a, b, c, ...rest]) => [a!, b!.replace(/<\/w:tc><\/w:tr>$/, () => `${[...c!.matchAll(/<w:tc><w:tcPr>.*?<\/w:tcPr>(.*?)<\/w:tc>(?=<w:tc><w:tcPr><w:tcW w:w="11952"|<\/w:tr>$)/gs)].map(([, blocks]) => blocks).join("")}</w:tc></w:tr>`), "", ...rest]), without("FN 2")),
    told: { headings: "FN 2", signOffTables: "FN 1", unclear: "FN 1 (BTL part 2 of 2), FN 2 (now in FN 1)" },
  },
  "a row was deleted": { edit: nth(1, () => ""), told: { missing: "FN 1 (BTL part 2 of 2)", screenshots: "FN 1 (BTL part 2 of 2)" }, entries: { "FN 1": ["note 1", ""] } },
  "the left side of a row was emptied": { edit: nth(3, clear("Extra")), told: { unclear: "FN 3" }, entries: { "FN 3": ["Extra", ""] } },
  "a row lost both markers": { edit: nth(3, (row) => withoutBookmarks(row).replace(/<w:tag [^>]*>/, "")), told: { unclear: "FN 3" }, entries: { "FN 3": ["note 4", ""] } },
  "a row lost one marker": { edit: nth(3, withoutBookmarks), told: {}, entries: { "FN 3": ["note 4"] } },
  "a row was copied, and something was added to both": {
    edit: nth(3, (row) => type("Topic", t("Extra"))(row) + type("Topic", t("Extra"))(withoutBookmarks(row)).replace("note 4", "note 40")),
    told: {},
    entries: { "FN 3": ["Extra,note 4", "Extra,note 40"] },
  },
  "a row was copied to another entry, and the original deleted": {
    edit: editRows(([a, b, c, ...rest]) => ["", b!, c! + withoutBookmarks(a!), ...rest]),
    told: { unclear: "FN 1 (BTL part 1 of 2) (now in FN 2)" },
    entries: { "FN 1": ["", "note 2"], "FN 2": ["note 3", "note 1"] },
  },
  "a row was moved to another entry": { edit: editRows(([a, b, c, ...rest]) => [b! + c!, "", a!, ...rest]), told: { moved: "FN 2, FN 1" }, entries: { "FN 1": ["note 1", "note 2"], "FN 2": ["note 3"] } },
  "a row was added below one that was moved in": {
    edit: editRows(([a, b, c, d, ...rest]) => [a!, "", c!, d! + b! + EMPTY_ROW("Extra"), ...rest]),
    told: { moved: "FN 1", unmatched: "FN 1 or FN 3", ...UNPLACED },
    entries: { "FN 1": ["note 1", "note 2"], "FN 3": ["note 4"] },
    unplaced: ["This can be from FN 1 or FN 3, because a heading was missing or a row was moved in round 2:", "Extra"],
  },
  "the right side of a row was deleted": { edit: nth(2, (row) => row.replace(/<w:tc><w:tcPr>(?:(?!<w:tcPr>).)*<\/w:tc><\/w:tr>$/s, "</w:tr>")), told: { screenshots: "FN 2" }, entries: { "FN 2": ["note 3"] } },
  "both sides of a row were joined": { edit: nth(2, (row) => row.replace(/<\/w:tc><w:tc><w:tcPr>(?:(?!<w:tcPr>).)*?<\/w:tcPr>(?=(?:(?!<w:tcPr>).)*$)/s, "")), told: {}, entries: { "FN 2": ["note 3"] } },
  "a table of sign-offs was deleted": { edit: nth(2, (row) => row.replace(SIGN_OFFS, "")), told: { restored: "FN 2: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn" } },
  "a finished sign-off was deleted": { edit: nth(2, (row) => row.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, "")), told: { restored: "FN 2: QC of round 1 by Cy Fenn" } },
  "the names of the sign-offs' columns were deleted": { edit: nth(2, (row) => row.replace(/<w:tr>(?:(?!<w:tr>).)*?>Round<.*?<\/w:tr>/s, "")), told: {} },
  "a column of the sign-offs was deleted": { edit: nth(2, (row) => row.replace(SIGN_OFFS, (table) => table.replace(/<w:tr><w:tc>.*?<\/w:tc>/gs, "<w:tr>"))), told: { restored: "FN 2: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn" } },
  "the sign-offs were copied in their row": { edit: nth(2, (row) => row.replace(SIGN_OFFS, (table) => table + p() + table)), told: { signOffTables: "FN 2" } },
  "the sign-offs were copied to another row": {
    edit: editRows((rows) => rows.map((row, i) => (i === 3 ? row.replace(SIGN_OFFS, (table) => table + p() + SIGN_OFFS.exec(rows[2]!)![0]) : row))),
    told: { signOffTables: "FN 3" },
  },
  "the sign-offs were moved out of the row": {
    edit: (xml) => {
      const row = rowsOf(xml)[2]!;
      const table = SIGN_OFFS.exec(row)![0];
      return xml.replace(row, () => row.replace(table, "")).replace(headingOf(xml, "FN 3"), (one) => p() + table + one);
    },
    told: { restoredMaybeMoved: "FN 2: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn" },
  },
  "the title above the deleted footnotes is gone": { edit: (xml) => xml.replace(headingOf(xml, "Deleted footnotes"), ""), told: {}, entries: { "FN 4": ["note 6"], "Old FN 4": ["note 5"] } },
};

test.describe("no image, note or finished sign-off is lost, and the lead is told what is damaged", () => {
  for (const [name, { edit, told: expected, entries = {}, unplaced: kept }] of Object.entries(CASES)) {
    test(name, () => {
      const damaged = editEntries(WORKED, edit);
      const third = next(damaged, ...DRAFTS[0]!);
      expect(told(third.warnings)).toEqual(expected);
      expect(checkSettings({ draft: draftOf(...DRAFTS[0]!), previousSubDoc: damaged }).previousWarnings).toEqual(third.warnings);
      for (const [heading, notes] of Object.entries(entries)) expect([heading, notesOf(third.subDoc, heading)]).toEqual([heading, notes]);
      expect(unplaced(third.subDoc)).toEqual(kept ?? []);
      // The finished sign-offs of round 1 are in the record too.
      expect(missing(WHO.slice(0, 5).map((who, i) => `${who}, Oct ${i + 1}, 2026`), finished(third.subDoc))).toEqual([]);
      const fourth = next(third.subDoc, ...DRAFTS[1]!);
      for (const { subDoc } of [third, fourth]) {
        expect(missing(seen(damaged), seen(subDoc))).toEqual([]);
        expect(findDamage(subDoc)).toEqual([]);
      }
      // The new sub doc isn't damaged. Only what nobody placed is still waiting.
      expect(told(fourth.warnings)).toEqual(kept ? UNPLACED : {});
      expect(unplaced(fourth.subDoc)).toEqual(kept ?? []);
    });
  }

  test("nothing is said about a sub doc without damage", () => {
    expect(next(WORKED, ...DRAFTS[0]!).warnings).toEqual([]);
    expect(checkSettings({ draft: draftOf(LAMPS) })).toEqual({ problems: [], assignmentWarnings: expect.any(Array), previousWarnings: [] });
  });
});

/** A table that people made, with one row. */
const inTable = (row: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>${row}</w:tbl>${p()}`;
const inCells = (...cells: string[]) => inTable(`<w:tr>${cells.map((one) => `<w:tc>${one}</w:tc>`).join("")}</w:tr>`);
const intoLeft = (more: string) => (row: string) => row.replace(/(?=<\/w:tc><w:tc><w:tcPr>(?:(?!<w:tcPr>).)*$)/s, () => more);
const intoRight = (more: string) => (row: string) => row.replace(/(?=<\/w:tc><\/w:tr>$)/, () => more);
const LEFT = /^(<w:tr><w:trPr>.*?<\/w:trPr><w:tc><w:tcPr>.*?<\/w:tcPr>)(.*)(?=<\/w:tc><w:tc><w:tcPr>(?:(?!<w:tcPr>).)*$)/s;
const leftOf = (row: string) => LEFT.exec(row)![2]!;
const withoutTag = (row: string) => withoutBookmarks(row).replace(/<w:tag [^>]*>/g, "");
/** Someone used the copy for something else. */
const typedOver = (row: string) => type("Topic", t("note 31"))(row).replace("note 3<", "note 30<").replaceAll("Cy Fenn", "Flo Hart");

test.describe("what someone pasted from one row inside another stays, and counts for no other source", () => {
  /** FN 2's row or a part of it, put in FN 3's. */
  const putIn = (edit: (to: string, from: string) => string, isCut = false) => editRows((rows) => rows.map((row, i) => (i === 3 ? edit(row, rows[2]!) : i === 2 && isCut ? "" : row)));
  /** Puts more in the name (2) or the date (3) of a row's QC. */
  const inQc = (cell: 2 | 3, more: string) => (row: string) =>
    row.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, (line) => {
      let at = -1;
      return line.replace(/<\/w:tc>/g, (end) => (++at === cell ? more + end : end));
    });
  interface Pasted {
    edit: (xml: string) => string;
    told: Record<string, unknown>;
    /** What each row of FN 3 has: its notes, and the names that count. */
    rows: [notes: string, names: string][];
  }
  const DI = "Di Reed,Di Reed";
  const [CY, FLO] = ["Cy Fenn,Cy Fenn", "Flo Hart,Flo Hart"];
  const cases: Record<string, Pasted> = {
    "a copy of a row, in the right side": { edit: putIn((to, from) => intoRight(inTable(typedOver(withoutBookmarks(from))))(to)), told: { nested: "FN 3" }, rows: [["note 4", DI], ["note 31,note 30", FLO]] },
    "a copy of a row, in the left side": { edit: putIn((to, from) => intoLeft(inTable(typedOver(withoutBookmarks(from))))(to)), told: { nested: "FN 3" }, rows: [["note 4", DI], ["note 31,note 30", FLO]] },
    "a copy of a row that has no marker": { edit: putIn((to, from) => intoRight(inTable(typedOver(withoutTag(from))))(to)), told: { nested: "FN 3" }, rows: [["note 4", DI], ["note 31,note 30", FLO]] },
    "a row that was cut": { edit: putIn((to, from) => intoRight(inTable(from))(to), true), told: { nested: "FN 2", moved: "FN 2" }, rows: [["note 4", DI]] },
    "a row that was cut, in a table inside a table": { edit: putIn((to, from) => intoLeft(inCells(inTable(from), p(t("note 32"))))(to), true), told: { nested: "FN 2", moved: "FN 2" }, rows: [["note 4,note 32", DI]] },
    "a copy of a row, in the name of a sign-off": { edit: putIn((to, from) => inQc(2, inTable(withoutBookmarks(from)))(to)), told: { nested: "FN 3" }, rows: [["note 4", DI], ["note 3", CY]] },
    "everything on the left side of a row, below the row's own": { edit: putIn((to, from) => intoLeft(withoutBookmarks(leftOf(from)))(to)), told: { signOffTables: "FN 3" }, rows: [["note 4,note 3", DI]] },
    "everything on the left side of a row, above the row's own": { edit: putIn((to, from) => to.replace(LEFT, (_, start: string, own: string) => start + withoutBookmarks(leftOf(from)) + own)), told: { signOffTables: "FN 3" }, rows: [["note 3,note 4", DI]] },
    "everything on the left side of a row, in the right side": { edit: putIn((to, from) => intoRight(withoutBookmarks(leftOf(from)))(to)), told: { signOffTables: "FN 3" }, rows: [["note 4,note 3", DI]] },
    "the same, typed over": { edit: putIn((to, from) => intoRight(leftOf(typedOver(withoutBookmarks(from))))(to)), told: { signOffTables: "FN 3" }, rows: [["note 4,note 31,note 30", DI]] },
    "the same, without a marker": { edit: putIn((to, from) => intoRight(leftOf(typedOver(withoutTag(from))))(to)), told: { signOffTables: "FN 3" }, rows: [["note 31,note 30,note 4", DI]] },
    "everything on the left side of a row, where the row's own sign-offs were deleted": {
      edit: putIn((to, from) => intoLeft(withoutBookmarks(leftOf(from)))(to.replace(SIGN_OFFS, ""))),
      told: { signOffTables: "FN 3", restored: "FN 3: CC of round 1 by Di Reed and QC of round 1 by Di Reed" },
      rows: [["note 4,note 3", DI]],
    },
    "a table of sign-offs, in the right side": { edit: putIn((to, from) => intoRight(SIGN_OFFS.exec(from)![0] + p())(to)), told: { signOffTables: "FN 3" }, rows: [["note 4", DI]] },
    "a table of sign-offs, right above the row's own": { edit: putIn((to, from) => to.replace(SIGN_OFFS, (own) => SIGN_OFFS.exec(from)![0] + p() + own)), told: { signOffTables: "FN 3" }, rows: [["note 4", DI]] },
    "a table of sign-offs, in the name of a finished one": { edit: putIn((to, from) => inQc(2, SIGN_OFFS.exec(from)![0] + p())(to)), told: { signOffTables: "FN 3" }, rows: [["note 4", DI]] },
    "a table of sign-offs, in the date of a finished one": { edit: putIn((to, from) => inQc(3, SIGN_OFFS.exec(from)![0] + p())(to)), told: { signOffTables: "FN 3" }, rows: [["note 4", DI]] },
    "a copied entry whose row was joined with the next one": {
      edit: editRows((rows) => rows.map((row, i) => (i === 3 ? row.replace(LEFT, (_, start: string, own: string) => start + leftOf(typedOver(withoutBookmarks(rows[2]!))) + own) : row))),
      told: { signOffTables: "FN 3" },
      rows: [["note 31,note 30,note 4", DI]],
    },
    "a table of sign-offs, over the row's own": {
      edit: putIn((to, from) => to.replace(SIGN_OFFS, () => SIGN_OFFS.exec(from)![0])),
      told: { signOffTables: "FN 3", restored: "FN 3: CC of round 1 by Di Reed and QC of round 1 by Di Reed" },
      rows: [["note 4", DI]],
    },
    "a table that someone put around the sign-offs": {
      edit: nth(3, (row) => row.replace(SIGN_OFFS, (table) => inCells(p(t("note 32")), table + p(t("note 33"))))),
      told: { uncertain: "FN 3" },
      rows: [["note 32,note 33,note 4", DI]],
    },
  };
  /** What counts for each row of an entry, as the next round reads it. */
  const countedIn = (subDoc: Uint8Array, name: string) =>
    readSubDoc(subDoc).rows.filter(({ heading }) => heading.startsWith(`${name} `)).map(({ notes, otherText, customFields, signOffs }) => [
      [...otherText, ...customFields.map(({ text }) => text), notes].join().match(/note \d+/g)?.join() ?? "",
      signOffs.map(({ name: who }) => who).filter(Boolean).join(),
    ]);
  for (const [name, { edit, told: expected, rows }] of Object.entries(cases)) {
    test(name, () => {
      const damaged = editEntries(WORKED, edit);
      const third = next(damaged, ...DRAFTS[0]!);
      expect(told(third.warnings)).toEqual(expected);
      expect(countedIn(third.subDoc, "FN 3")).toEqual(rows);
      expect(countedIn(third.subDoc, "FN 2")).toEqual([["note 3", CY]]);
      const fourth = next(third.subDoc, ...DRAFTS[1]!);
      for (const { subDoc } of [third, fourth]) {
        expect(missing(seen(damaged), seen(subDoc))).toEqual([]);
        expect(findDamage(subDoc)).toEqual([]);
        // Extra sign-offs say that they don't count, once.
        expect(readWords(subDoc).filter((line) => line.startsWith("These sign-offs don't count"))).toHaveLength(+("signOffTables" in expected));
      }
      expect(told(fourth.warnings)).toEqual({});
    });
  }

  test("whatever people paste, everything is kept and counts for the right source", () => {
    test.setTimeout(240_000);
    const ONE_PERSON = [WITH_OLD_PARTS, WITH_KEPT_ROWS].map(byOnePerson);
    expect([...readOwnRows(WORKED).values()].map(({ people }) => people[0])).toEqual(WHO.slice(0, 4).concat("Flo Hart", "Eli Voss"));
    const everything = (subDoc: Uint8Array) => [...readPictures(subDoc).map((one) => JSON.stringify(one)), ...notesIn(subDoc), ...readFinished(subDoc)];
    const wrong: string[] = [];
    // The last ones once went wrong.
    const seeds = [...Array.from({ length: 60 }, (_, i) => i + 1), 6149, 6164, 8054, 9035, 9181, 197, 2039, 22037];
    // Every other one has rows for old parts of a BTL.
    const runs = seeds.map((seed) => (seed % 2 === 0 ? ([seed, WORKED, DRAFTS] as const) : ([seed, WITH_OLD_PARTS, AFTER_OLD_PARTS] as const)));
    // In these, some sources keep their rows while the BTL changes, in half of them in the round that the damage is in too.
    runs.push(...Array.from({ length: 40 }, (_, i) => [i + 1, WITH_KEPT_ROWS, AFTER_KEPT_ROWS.slice(i % 2)] as const));
    // One person can have signed everything on one day.
    runs.push(...Array.from({ length: 20 }, (_, i) => [i + 1, ONE_PERSON[i % 2]!, [AFTER_OLD_PARTS, AFTER_KEPT_ROWS][i % 2]!] as const));
    for (const [seed, subDoc, drafts] of runs) {
      const before = readOwnRows(subDoc);
      const { footnotes } = readSubDoc(subDoc).record;
      const oldParts = new Map<string, string>(footnotes.flatMap(({ id, number, sources }) => sources.flatMap((source) => (source.oldPart ? [[`sd:${id}.${source.id}`, `FN ${number} (${source.oldPart})`] as const] : []))));
      const peopleOf = (tags: string[]) => tags.flatMap((tag) => before.get(tag)?.people ?? []);
      const inFootnote = (tag: string) => [...before.keys()].filter((one) => one !== tag && one.split(".")[0] === tag.split(".")[0]);
      // When a table is pasted over work that was finished in the same round, nothing shows that. The same person can do both on one day.
      const known = new Set(footnotes.flatMap(({ id, sources }) => sources.flatMap((source) => (source.signOffs?.some(({ date }) => date) ? [`sd:${id}.${source.id}`] : []))));
      const { damaged, done, deleted } = pasteAtRandom(subDoc, seed, 1 + (seed % 3));
      const third = next(damaged, ...drafts[0]!);
      const fourth = next(third.subDoc, ...drafts[1]!);
      const say = (some: unknown[], words: string) => some.length > 0 && wrong.push(`${done}: ${words} ${some.join()}`);
      say(missing(everything(damaged), everything(third.subDoc)), "lost");
      say(missing(everything(third.subDoc), everything(fourth.subDoc)), "lost in the round after");
      say([...findDamage(third.subDoc), ...findDamage(fourth.subDoc)], "not a good file");
      say(Object.keys(told(fourth.warnings)).filter((kind) => kind !== "unplaced" && kind !== "toPlace"), "told in the round after");
      const damage = told(third.warnings.filter((one) => !WARNINGS.toPlace.test(one)));
      if (/^\d+: place an old part's sign-offs(, then place an old part's sign-offs)*$/.test(done)) say(Object.keys(damage), "placing was called damage:");
      for (const [tag, name] of ONE_PERSON.includes(subDoc) ? [] : oldParts) {
        const { notes, people } = before.get(tag)!;
        // When a copy of the row is left, that is the row now, or the row comes back.
        const isGone = deleted.includes(tag) && !readOwnRows(third.subDoc).has(tag) && [...notes.filter((note) => !notesIn(damaged).includes(note)), ...people.filter((who) => !readFinished(damaged).some((one) => one.startsWith(who)))].length > 0;
        if (isGone !== Boolean(damage.lostOldParts?.includes(name)) && !(!isGone && deleted.includes(tag))) say([name], isGone ? "nobody told about" : "told for nothing about");
      }
      for (const subDoc of [third.subDoc, fourth.subDoc]) {
        const after = readOwnRows(subDoc);
        for (const [tag, { notes, people }] of before) {
          const own = after.get(tag);
          if (!own) continue; // The last draft doesn't have every source.
          if (deleted.includes(tag)) continue;
          // What was in a row that the tool can't tell apart is kept in that row, and the lead is told.
          const isUnclear = oldParts.has(tag) && damage.unclear?.includes(oldParts.get(tag)!);
          if (!isUnclear) say(notes.filter((note) => !own.notes.includes(note)), `${tag} has lost`);
          if (!known.has(tag) && done.includes("over others")) continue;
          // What an old part had can be with the sources that the BTL has now.
          const [older, current] = [inFootnote(tag).filter((one) => oldParts.has(one)), inFootnote(tag).filter((one) => !oldParts.has(one))];
          say(own.people.filter((who) => !people.includes(who) && (oldParts.has(tag) || !peopleOf(older).includes(who))), `${tag} has the sign-offs of`);
          const placed = oldParts.has(tag) && done.includes("place an old") ? current.flatMap((one) => after.get(one)?.people ?? []) : [];
          say(missing(people, [...own.people, ...placed]), `${tag} has lost the sign-offs of`);
        }
      }
    }
    expect(wrong).toEqual([]);
  });

  test("one person who signed everything on one day gets the same as many people when old rows are placed and deleted", () => {
    test.setTimeout(240_000);
    for (const [subDoc, drafts] of [[WITH_OLD_PARTS, AFTER_OLD_PARTS[0]!], [WITH_KEPT_ROWS, AFTER_KEPT_ROWS[0]!]] as const) {
      const outcomes = [subDoc, byOnePerson(subDoc)].map((one) =>
        Array.from({ length: 30 }, (_, i) => {
          const { damaged, done } = pasteAtRandom(one, i + 1, 1 + (i % 4), PLACING);
          const { subDoc: later, warnings } = next(damaged, ...drafts);
          const names = /(?:Ana Lark|Ben Moss|Cy Fenn|Di Reed|Eli Voss|Flo Hart|Gus Pine|Hal Rowe|Ida Swan)/g;
          return [done, ...[...readOwnRows(later)].map(([tag, { people }]) => `${tag}: ${people.length}`), ...warnings.map((words) => words.replace(names, "someone"))];
        }),
      );
      expect(outcomes[1]).toEqual(outcomes[0]);
    }
  });

  test.describe("sign-offs that were pasted without the names of the columns don't count, and the entry is named", () => {
    const header = (table: string) => /<w:tr>(?:(?!<w:tr>).)*?>Round<.*?<\/w:tr>/s.exec(table)![0];
    const bare = (row: string) => SIGN_OFFS.exec(row)![0].replace(header(row), "") + p();
    const places: Record<string, (more: string) => (row: string) => string> = {
      "below the row's own": (more) => (row) => row.replace(SIGN_OFFS, (own) => own + p() + more),
      "above the row's own": (more) => (row) => row.replace(SIGN_OFFS, (own) => more + own),
      "in the right cell": intoRight,
      "in a cell of the first line": (more) => (row) => row.replace(/(>Round<.*?)(?=<\/w:tc>)/s, (own) => own + more),
    };
    for (const [place, put] of Object.entries(places)) {
      for (const isCut of [false, true]) {
        test(`${place}${isCut ? ", after they were cut" : ""}`, () => {
          // FN 1's go in the row of FN 3, which had sign-offs before, and of FN 4, which is new.
          for (const [to, tag, name] of [[3, "sd:f3.s4", "FN 3"], [4, "sd:f5.s6", "FN 4"]] as const) {
            const damaged = editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === to ? put(bare(rows[0]!))(row) : i === 0 && isCut ? withoutLine(withoutLine(row, "CC"), "QC") : row))));
            const { subDoc, warnings } = next(damaged, ...DRAFTS[0]!);
            expect(told(warnings)).toMatchObject({ signOffTables: name });
            const after = next(subDoc, ...DRAFTS[1]!);
            expect(told(after.warnings)).toEqual({});
            for (const one of [subDoc, after.subDoc]) {
              expect(missing(readFinished(damaged), readFinished(one))).toEqual([]);
              expect(readWords(one).filter((line) => line.startsWith("These sign-offs don't count"))).toHaveLength(1);
              if (readOwnRows(one).has(tag)) expect(readOwnRows(one).get(tag)!.people).toEqual(readOwnRows(WORKED).get(tag)!.people);
            }
          }
        });
      }
    }

    test("work that was finished this round and cut from its row", () => {
      const damaged = editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === 2 ? places["below the row's own"]!(bare(rows[4]!))(row) : i === 4 ? withoutLine(withoutLine(row, "CC"), "QC") : row))));
      expect(told(next(damaged, ...DRAFTS[0]!).warnings).signOffTables).toBe("FN 2");
    });

    test("a table of someone's own with CC in it stays as it is", () => {
      const own = `<w:tbl><w:tblPr/><w:tblGrid/><w:tr>${["Ask", "CC", "about note 90", "later"].map((words) => `<w:tc>${p(t(words))}</w:tc>`).join("")}</w:tr></w:tbl>${p()}`;
      const { subDoc, warnings } = next(editEntries(WORKED, nth(3, places["below the row's own"]!(own))), ...DRAFTS[0]!);
      expect(told(warnings)).toEqual({});
      expect(notesIn(subDoc)).toContain("note 90");
      expect(readWords(subDoc).join()).not.toContain("These sign-offs don't count");
    });

    test("the row's own sign-offs still count when they lost the names of the columns and someone pasted others", () => {
      for (const isAbove of [false, true]) {
        const both = (own: string, other: string) => (isAbove ? other + p() + own : own + p() + other);
        const damaged = editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === 3 ? row.replace(SIGN_OFFS, () => both(bare(row), SIGN_OFFS.exec(rows[0]!)![0])) : row))));
        const { subDoc, warnings } = next(damaged, ...DRAFTS[0]!);
        expect(told(warnings)).toEqual({ signOffTables: "FN 3" });
        expect(readOwnRows(subDoc).get("sd:f3.s4")!.people).toEqual(["Di Reed", "Di Reed"]);
      }
    });
  });

  test("a finished sign-off that someone copied to another source's table is named", () => {
    const line = (row: string) => /<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s.exec(row)![0];
    const { warnings } = next(editEntries(WORKED, putIn((to, from) => to.replace(line(to), (own) => own + line(from)))), ...DRAFTS[0]!);
    expect(told(warnings)).toEqual({ pastedSignOffs: "FN 3: QC of round 1 by Cy Fenn" });
  });

  test("a finished sign-off that someone cut from another source's table is named in both", () => {
    const damaged = editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === 3 ? withLines(row, lineOf(rows[2]!, "QC")) : i === 2 ? withoutLine(row, "QC") : row))));
    expect(told(next(damaged, ...DRAFTS[0]!).warnings)).toEqual({ pastedSignOffs: "FN 3: QC of round 1 by Cy Fenn", restoredMaybeMoved: "FN 2: QC of round 1 by Cy Fenn" });
  });

  test("another source's table over one that nobody had finished is named", () => {
    const first = editRow(createSubDoc({ draft: draftOf(LAMPS, OILS, WAX) }).subDoc, 2, sign("Cy Fenn", "Oct 3, 2026"));
    const second = next(first, LAMPS, OILS, WAX).subDoc;
    const { warnings } = next(editEntries(second, putIn((to, from) => to.replace(SIGN_OFFS, () => SIGN_OFFS.exec(from)![0]))), LAMPS, OILS, WAX, TAR);
    expect(told(warnings)).toEqual({ pastedSignOffs: "FN 3: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn" });
  });

  test("another source's table that was pasted next to the sign-offs, in a table that someone put around them, doesn't count in any round", () => {
    const damaged = editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === 2 ? row.replace(SIGN_OFFS, (own) => inTable(`<w:tr><w:tc>${own}${p(t("note 99"))}${SIGN_OFFS.exec(rows[0]!)![0]}${p()}</w:tc></w:tr>`)) : row))));
    const { subDoc, warnings } = next(damaged, ...DRAFTS[0]!);
    expect(told(warnings)).toEqual({ signOffTables: "FN 2", uncertain: "FN 2" });
    const later = next(subDoc, ...DRAFTS[1]!);
    expect(told(later.warnings)).toEqual({});
    for (const one of [subDoc, later.subDoc]) {
      expect(findDamage(one)).toEqual([]);
      expect(readOwnRows(one).get("sd:f2.s3")!.people).toEqual(["Cy Fenn", "Cy Fenn"]);
      expect(missing(readFinished(damaged), readFinished(one))).toEqual([]);
      expect(notesIn(one)).toContain("note 99");
    }
  });

  test("sign-offs from a round that a source wasn't asked in don't count there, even when they are nowhere else any more", () => {
    // FN 4's table goes over FN 2's, and FN 3's over FN 4's.
    const table = (row: string) => SIGN_OFFS.exec(row)![0];
    const damaged = editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === 2 ? row.replace(SIGN_OFFS, () => table(rows[4]!)) : i === 4 ? row.replace(SIGN_OFFS, () => table(rows[3]!)) : row))));
    const { subDoc, warnings } = next(damaged, ...DRAFTS[0]!);
    expect(told(warnings).signOffTables).toContain("FN 2");
    expect(told(warnings).restored).toContain("FN 2: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn");
    expect(readOwnRows(subDoc).get("sd:f2.s3")!.people).toEqual(["Cy Fenn", "Cy Fenn"]);
    expect(missing(readFinished(damaged), readFinished(subDoc))).toEqual([]);
  });

  test("a row whose finished sign-offs were corrected still counts them when someone copied it", () => {
    const corrected = (row: string) => row.replaceAll("Cy Fenn", "Gus Pine").replaceAll("Oct 3, 2026", "Oct 9, 2026");
    const { subDoc } = next(editEntries(WORKED, nth(2, (row) => corrected(row) + withoutBookmarks(corrected(row)))), ...DRAFTS[0]!);
    expect(countedIn(subDoc, "FN 2")[0]![1]).toContain("Gus Pine,Gus Pine");
  });

  test("a row's own sign-offs that were all corrected still count next to a table that someone pasted", () => {
    const corrected = (row: string) => row.replaceAll("Di Reed", "Gus Pine").replaceAll("Oct 4, 2026", "Oct 9, 2026");
    const damaged = editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === 3 ? corrected(row).replace(SIGN_OFFS, (own) => own + p() + SIGN_OFFS.exec(rows[0]!)![0]) : row))));
    const { subDoc, warnings } = next(damaged, ...DRAFTS[0]!);
    expect(told(warnings)).toMatchObject({ signOffTables: "FN 3" });
    expect(readOwnRows(subDoc).get("sd:f3.s4")!.people).toEqual(["Di Reed", "Di Reed", "Gus Pine", "Gus Pine"]);
  });

  test("another source's table over the one of a new footnote doesn't count there", () => {
    const { subDoc, warnings } = next(editEntries(WORKED, editRows((rows) => rows.map((row, i) => (i === 4 ? row.replace(SIGN_OFFS, () => SIGN_OFFS.exec(rows[3]!)![0]) : row)))), ...DRAFTS[0]!);
    expect(told(warnings)).toEqual({ signOffTables: "FN 4", restored: "FN 4: CC of round 2 by nobody yet and QC of round 2 by nobody yet" });
    expect(countedIn(subDoc, "FN 4")).toEqual([["note 6", ""]]);
  });

  test("an entry inside a table that someone made", () => {
    const row = rowsOf(entryXml(WORKED))[2]!;
    const damaged = editEntries(WORKED, (xml) => xml.replace(row, () => `<w:tr><w:tc>${inTable(row)}</w:tc></w:tr>`));
    const third = next(damaged, ...DRAFTS[0]!);
    expect(told(third.warnings)).toEqual({ nested: "FN 2" });
    expect(countedIn(third.subDoc, "FN 2")).toEqual([["note 3", CY]]);
    expect(missing(seen(damaged), seen(third.subDoc))).toEqual([]);
  });
});

test.describe("rows for old parts of a BTL aren't taken for damage, and lose nothing when they are damaged", () => {
  const TO_PLACE = { toPlace: "FN 1, FN 2" };
  const [OLD_1, OLD_2, OLD_3] = ["FN 1 (Old BTL part 1 of 2, round 2)", "FN 1 (Old BTL part 2 of 2, round 2)", "FN 2 (Old BTL part 1 of 1, round 2)"];
  const everything = (subDoc: Uint8Array) => [...readPictures(subDoc).map((one) => JSON.stringify(one)), ...notesIn(subDoc), ...readFinished(subDoc)];
  /** The rows of the old parts are 2, 3 and 5. The ones of the sources that the BTLs have now are 0, 1 and 4. */
  const merge = (upper: number, lower: number) =>
    editRows((rows) => rows.map((row, i) => (i === upper ? row.replace(LEFT, (all) => all + leftOf(rows[lower]!)) : i === lower ? "" : row)));
  const swap = (from: number, to: number) => editRows((rows) => rows.map((row, i) => (i === to ? row.replace(SIGN_OFFS, () => SIGN_OFFS.exec(rows[from]!)![0]) : row)));
  const cases: Record<string, { edit: (xml: string) => string; told: Record<string, unknown>; isKept?: boolean }> = {
    "a note was added": { edit: nth(2, (row) => row.replace("note 1<", "note 1, checked<")), told: {} },
    "a heading was deleted": { edit: without("FN 2"), told: { headings: "FN 2" } },
    "it was moved to another entry": { edit: editRows((rows) => rows.map((row, i) => (i === 2 ? "" : i === 6 ? row + rows[2]! : row))), told: { moved: "FN 1" } },
    "it was copied": { edit: nth(2, (row) => row + withoutBookmarks(row)), told: {} },
    "it was copied to another entry": { edit: editRows((rows) => rows.map((row, i) => (i === 6 ? row + withoutBookmarks(rows[2]!) : row))), told: {} },
    "it lost both markers": { edit: nth(2, withoutTag), told: { unclear: OLD_1 } },
    "its left side was emptied": { edit: nth(5, clear("note 40")), told: { unclear: OLD_3 } },
    "it was joined with a source's row": { edit: merge(4, 5), told: { unclear: `FN 2, ${OLD_3}`, signOffTables: "FN 2", screenshots: OLD_3 }, isKept: false },
    "it was cut, and pasted inside a source's row": { edit: editRows((rows) => rows.map((row, i) => (i === 5 ? "" : i === 4 ? intoRight(inTable(rows[5]!))(row) : row))), told: { nested: "FN 2" } },
    "a copy of it was pasted inside a source's row": { edit: editRows((rows) => rows.map((row, i) => (i === 4 ? intoLeft(inTable(withoutBookmarks(rows[5]!)))(row) : row))), told: { nested: "FN 2" } },
    "its sign-offs were pasted over a source's": { edit: swap(5, 4), told: { signOffTables: "FN 2", restored: "FN 2: CC of round 3 by nobody yet and QC of round 3 by nobody yet" }, isKept: false },
    "its sign-offs were deleted": { edit: nth(5, (row) => row.replace(SIGN_OFFS, "")), told: { restored: `${OLD_3}: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn` } },
    "one of its sign-offs was deleted": { edit: nth(3, (row) => row.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, "")), told: { restored: `${OLD_2}: QC of round 1 by Ben Moss` } },
    "its screenshot was deleted": { edit: nth(5, (row) => row.replace(/<w:drawing>.*?<\/w:drawing>/s, "")), told: { screenshots: OLD_3 } },
    "the source's row above it was deleted": { edit: nth(4, () => ""), told: { missing: "FN 2" }, isKept: false },
    "its whole entry was deleted": {
      edit: (xml) => xml.replace(entryOf(xml, "FN 2"), ""),
      told: { entries: "FN 2", screenshots: OLD_3 },
      isKept: false,
    },
    "every row of its entry was deleted": { edit: steps(nth(5, () => ""), nth(4, () => "")), told: { missing: `FN 2, ${OLD_3}`, screenshots: OLD_3 }, isKept: false },
  };
  for (const [name, { edit, told: expected, isKept = true }] of Object.entries(cases)) {
    test(name, () => {
      const before = readOwnRows(WITH_OLD_PARTS);
      const damaged = editEntries(WITH_OLD_PARTS, edit);
      const { subDoc, warnings } = next(damaged, ...AFTER_OLD_PARTS[0]!);
      expect(told(warnings)).toEqual({ ...expected, ...TO_PLACE });
      const later = next(subDoc, ...AFTER_OLD_PARTS[1]!);
      expect(Object.keys(told(later.warnings))).toEqual(["toPlace"]);
      expect(missing(everything(damaged), everything(subDoc))).toEqual([]);
      expect(missing(everything(subDoc), everything(later.subDoc))).toEqual([]);
      for (const one of [subDoc, later.subDoc]) {
        expect(findDamage(one)).toEqual([]);
        const after = readOwnRows(one);
        for (const [tag, { people }] of before) {
          const own = after.get(tag)?.people ?? [];
          expect([tag, own.filter((who) => !people.includes(who))]).toEqual([tag, []]);
          // What was finished before this round is in the record. An edit can delete what someone did in it.
          if (isKept || ["sd:f1.s1", "sd:f1.s2", "sd:f2.s3"].includes(tag)) expect([tag, missing(people, own)]).toEqual([tag, []]);
        }
      }
    });
  }

  test("nothing is said in any round when nobody damaged anything", () => {
    let subDoc = WITH_OLD_PARTS;
    for (const drafts of [AFTER_OLD_PARTS[0]!, AFTER_OLD_PARTS[1]!, [MOSS], [MOSS, TAR]]) {
      expect(checkSettings({ draft: draftOf(...drafts), previousSubDoc: subDoc }).previousWarnings).toEqual([]);
      const after = next(subDoc, ...drafts).subDoc;
      expect(missing(everything(subDoc), everything(after))).toEqual([]);
      subDoc = after;
    }
  });

  test("nobody has to finish a sign-off of an old part, so a date there that can't be read isn't listed", () => {
    const later = (row: string) => row.replace(/Oct \d+, 2026/g, "by Friday");
    const listed = (at: number) => told(next(editEntries(WITH_OLD_PARTS, nth(at, later)), ...AFTER_OLD_PARTS[0]!).warnings).dates;
    expect(listed(4)).toContain("FN 2");
    expect(listed(5)).toBeUndefined();
  });

  test("the row of an old part that someone deleted doesn't come back, even next to a row that people added", () => {
    const damaged = editEntries(WITH_OLD_PARTS, steps(nth(5, () => EMPTY_ROW("note 41")), nth(2, () => "")));
    const { subDoc, warnings } = next(damaged, ...AFTER_OLD_PARTS[0]!);
    expect(told(warnings)).toEqual({ toPlace: "FN 1", lostOldParts: expect.stringMatching(/^FN 1 \(Old BTL part 1 of 2, round 2\): .*, FN 2 \(Old/) });
    expect([...readOwnRows(subDoc).keys()].filter((tag) => /s[13]$/.test(tag))).toEqual([]);
  });
});

const lineOf = (row: string, job: "CC" | "QC") => new RegExp(`<w:tr>(?:(?!<w:tr>).)*?>${job}<.*?</w:tr>`, "s").exec(row)![0];
const withoutLine = (row: string, job: "CC" | "QC") => row.replace(lineOf(row, job), "");
/** Puts lines above the first one of a row's sign-offs, or below the last one. */
const withLines = (row: string, lines: string, isAtEnd = false) => row.replace(SIGN_OFFS, (table) => (isAtEnd ? table.replace("</w:tbl>", () => `${lines}</w:tbl>`) : table.replace(lineOf(table, "CC"), (first) => lines + first)));

test.describe("placing what an old part's row has, as the row asks, is no damage", () => {
  // FN 1 has its new rows at 0 and 1 and its old ones at 2 and 3. FN 2 has them at 4 and 5.
  const move = (from: number, to: number, jobs: ("CC" | "QC")[], { isCopy = false, isAtEnd = false } = {}) =>
    editRows((rows) => {
      const lines = jobs.map((job) => lineOf(rows[from]!, job)).join("");
      return rows.map((row, i) => (i === to ? withLines(row, lines, isAtEnd) : i === from && !isCopy ? jobs.reduce(withoutLine, row) : row));
    });
  const place = (subDoc: Uint8Array, edit: (xml: string) => string, after: Record<string, string[]>) => {
    const { subDoc: placed, warnings } = next(editEntries(subDoc, edit), ...AFTER_OLD_PARTS[0]!);
    expect(told(warnings.filter((one) => !WARNINGS.toPlace.test(one) && !one.startsWith("Every footnote in this draft")))).toEqual({});
    for (const one of [placed, next(placed, ...AFTER_OLD_PARTS[0]!, "Tin bends. | Nye, Tin 4 (1810).").subDoc]) {
      const own = readOwnRows(one);
      for (const [tag, people] of Object.entries(after)) expect([tag, own.get(tag)?.people]).toEqual([tag, people]);
      expect(readWords(one).filter((line) => line.startsWith("These sign-offs don't count"))).toEqual([]);
    }
  };
  const [CY, IDA] = ["Cy Fenn", "Ida Swan"];
  const [NEW, OLD] = ["sd:f2.s9", "sd:f2.s3"];

  test("a finished line that someone moved, copied or put at the end", () => {
    place(WITH_OLD_PARTS, move(5, 4, ["CC"]), { [NEW]: [CY, IDA, IDA], [OLD]: [CY] });
    place(WITH_OLD_PARTS, move(5, 4, ["QC"]), { [NEW]: [CY, IDA, IDA], [OLD]: [CY] });
    place(WITH_OLD_PARTS, move(5, 4, ["QC"], { isAtEnd: true }), { [NEW]: [IDA, IDA, CY], [OLD]: [CY] });
    place(WITH_OLD_PARTS, move(5, 4, ["CC", "QC"]), { [NEW]: [CY, CY, IDA, IDA] });
    place(WITH_OLD_PARTS, move(5, 4, ["CC"], { isCopy: true }), { [NEW]: [CY, IDA, IDA], [OLD]: [CY, CY] });
    place(WITH_OLD_PARTS, move(5, 4, ["CC", "QC"], { isCopy: true }), { [NEW]: [CY, CY, IDA, IDA], [OLD]: [CY, CY] });
  });

  test("a line that someone typed again, with a shorter date", () => {
    const typed = (row: string) => row.replaceAll("Oct 3, 2026", "10/3/2026");
    place(WITH_OLD_PARTS, editRows((rows) => rows.map((row, i) => (i === 4 ? withLines(row, typed(lineOf(rows[5]!, "CC"))) : row))), { [OLD]: [CY, CY] });
  });

  test("lines from two old parts to one source, and to the other one", () => {
    place(WITH_OLD_PARTS, steps(move(2, 0, ["CC"]), move(3, 0, ["CC"])), { "sd:f1.s7": ["Ben Moss", "Ana Lark", "Gus Pine", "Gus Pine"], "sd:f1.s8": ["Hal Rowe", "Hal Rowe"] });
    place(WITH_OLD_PARTS, steps(move(2, 1, ["CC", "QC"]), move(3, 0, ["QC"])), { "sd:f1.s7": ["Ben Moss", "Gus Pine", "Gus Pine"], "sd:f1.s8": ["Ana Lark", "Ana Lark", "Hal Rowe", "Hal Rowe"] });
  });

  test("when nobody, or only the CC, has done the new row yet", () => {
    const open = next(WORKED, PLUMS, MOSS, WAX, TAR).subDoc;
    const blank = /<w:tr>(?:(?!<w:tr>).)*?>QC<(?:(?!<w:tr>).)*?>pick a date<.*?<\/w:tr>/s.exec(entryOf(strFromU8(unzipSync(open)["word/document.xml"]!), "FN 2"))![0];
    place(open, move(5, 4, ["CC", "QC"]), { [NEW]: [CY, CY] });
    place(open, move(5, 4, ["CC"]), { [NEW]: [CY], [OLD]: [CY] });
    const half = editEntries(WITH_OLD_PARTS, nth(4, (row) => row.replace(lineOf(row, "QC"), () => blank)));
    place(half, move(5, 4, ["CC"]), { [NEW]: [CY, IDA], [OLD]: [CY] });
  });

  test("when one person has signed everything on one day", () => {
    const later = byOnePerson(WITH_OLD_PARTS);
    const ana = (count: number) => Array<string>(count).fill("Ana Lark");
    for (const job of ["CC", "QC"] as const) place(later, move(5, 4, [job]), { [NEW]: ana(3), [OLD]: ana(1) });
    place(later, move(5, 4, ["CC", "QC"]), { [NEW]: ana(4) });
  });

  test("everything was moved to the new row, and the old one deleted", () => {
    const all = editRows((rows) =>
      rows.map((row, i) => (i === 4 ? intoRight(/<w:tr>.*<w:tc><w:tcPr>.*?<\/w:tcPr>(.*)<\/w:tc><\/w:tr>$/s.exec(rows[5]!)![1]! + p(t("note 3")) + p(t("note 40")))(withLines(row, lineOf(rows[5]!, "CC") + lineOf(rows[5]!, "QC"))) : i === 5 ? "" : row)),
    );
    const damaged = editEntries(WITH_OLD_PARTS, all);
    const { subDoc, warnings } = next(damaged, ...AFTER_OLD_PARTS[0]!);
    expect(told(warnings)).toEqual({ toPlace: "FN 1" });
    expect(readOwnRows(subDoc).get(NEW)!.people).toEqual([CY, CY, IDA, IDA]);
  });
});

test.describe("rows of sources that stay while others change, and of ones that are no longer cited, aren't taken for damage and lose nothing", () => {
  const [GONE, OLD] = ["FN 1 (Old BTL part 2 of 2, round 2)", "FN 2 (Old BTL part 1 of 1, round 2)"];
  const everything = (subDoc: Uint8Array) => [...readPictures(subDoc).map((one) => JSON.stringify(one)), ...notesIn(subDoc), ...readFinished(subDoc)];
  const at = (edits: Record<number, (row: string, rows: string[]) => string>) => editRows((rows) => rows.map((row, i) => edits[i]?.(row, rows) ?? row));
  const withoutSignOffs = (row: string) => row.replace(SIGN_OFFS, "");
  const withoutPicture = (row: string) => row.replace(/<w:drawing>.*?<\/w:drawing>/s, "");
  const linesIn = (row: string) => lineOf(row, "CC") + lineOf(row, "QC");
  const pictureIn = (row: string) => p(/<w:r>(?:(?!<w:r>).)*<w:drawing>.*?<\/w:r>/s.exec(row)![0]);
  /** Everything in a row goes to another one of its entry. */
  const placeAll = (from: number, to: number, isDeleted: boolean) =>
    at({
      [to]: (row, rows) => intoRight(pictureIn(rows[from]!) + p(t(`note ${from + 1 === 2 ? 2 : 3}`)))(withLines(row, linesIn(rows[from]!))),
      [from]: (row) => (isDeleted ? "" : withoutPicture(withoutLine(withoutLine(row, "CC"), "QC")).replace(/note [23]</, "<")),
    });
  /** Whose finished sign-offs each source has afterwards, if that isn't what it was. */
  const cases: Record<string, { edit?: (xml: string) => string; told: Record<string, unknown>; after?: Record<string, string[]> }> = {
    "nobody damaged anything": { told: {} },
    "a note was added to each": { edit: editRows((rows) => rows.map((row) => row.replace(/(>note \d)</, "$1, checked<"))), told: {} },
    "a heading was deleted": { edit: without("FN 2"), told: { headings: "FN 2" } },
    "the line that asks to check the proof was deleted": { edit: nth(4, (row) => row.replace(/<w:p>(?:(?!<\/w:p>).)*This part of the BTL changed.*?<\/w:p>/s, "")), told: {} },
    "someone typed behind the line that asks to check the proof": { edit: nth(4, (row) => row.replace("and then delete this line.", "and then delete this line. note 50")), told: {} },
    "a source's row that stayed was copied": { edit: nth(0, (row) => row + withoutBookmarks(row)), told: {} },
    "the row of one that is no longer cited was copied": { edit: nth(1, (row) => row + withoutBookmarks(row)), told: {} },
    "a source's row that stayed was moved": { edit: at({ 0: () => "", 5: (row, rows) => row + rows[0]! }), told: { moved: "FN 1" } },
    "the row of one that is no longer cited was moved": { edit: at({ 1: () => "", 5: (row, rows) => row + rows[1]! }), told: { moved: "FN 1" } },
    "the row of one that is no longer cited lost both markers": { edit: nth(1, withoutTag), told: { unclear: GONE } },
    "a source's row that stayed lost its sign-offs": { edit: nth(0, withoutSignOffs), told: { restored: expect.stringMatching(/^FN 1: CC of round 1 by Ana Lark/) } },
    "a source's row that stayed lost a finished line": { edit: nth(4, (row) => withoutLine(row, "QC")), told: { restored: "FN 3: QC of round 1 by Di Reed" } },
    "the row of one that is no longer cited lost its sign-offs": { edit: nth(1, withoutSignOffs), told: { restored: `${GONE}: CC of round 1 by Ben Moss and QC of round 1 by Ben Moss` } },
    "an old row lost a line that is nowhere else": { edit: nth(3, (row) => withoutLine(row, "CC")), told: { restored: `${OLD}: CC of round 1 by Cy Fenn` } },
    "a source's row that stayed lost its screenshot": { edit: nth(0, withoutPicture), told: { screenshots: "FN 1" } },
    "the row of one that is no longer cited lost its screenshot": { edit: nth(1, withoutPicture), told: { screenshots: GONE } },
    "a source's row that stayed was deleted": { edit: nth(0, () => ""), told: { missing: "FN 1", screenshots: "FN 1" } },
    "the row of one that is no longer cited was deleted": {
      edit: nth(1, () => ""),
      told: { lostOldParts: `${GONE}: a screenshot, notes, CC of round 1 by Ben Moss and QC of round 1 by Ben Moss` },
      after: { "sd:f1.s2": [] },
    },
    "everything of one that is no longer cited went to a source's row that stayed, and its own was deleted": {
      edit: placeAll(1, 0, true),
      told: {},
      after: { "sd:f1.s1": ["Ben Moss", "Ben Moss", "Ana Lark", "Ana Lark"], "sd:f1.s2": [] },
    },
    "the same, and its own row is still there": { edit: placeAll(1, 0, false), told: {}, after: { "sd:f1.s1": ["Ben Moss", "Ben Moss", "Ana Lark", "Ana Lark"], "sd:f1.s2": [] } },
    "everything of an old row was placed, so that the tool leaves the row out": { edit: placeAll(3, 2, false), told: {}, after: { "sd:f2.s7": ["Cy Fenn", "Cy Fenn", "Ida Swan", "Ida Swan"], "sd:f2.s3": [] } },
  };
  for (const [name, { edit, told: expected, after = {} }] of Object.entries(cases)) {
    test(name, () => {
      const before = readOwnRows(WITH_KEPT_ROWS);
      const damaged = edit ? editEntries(WITH_KEPT_ROWS, edit) : WITH_KEPT_ROWS;
      // In the second one, the BTLs change in the same round.
      for (const drafts of [AFTER_KEPT_ROWS, AFTER_KEPT_ROWS.slice(1)]) {
        const known = (warnings: string[]) => told(warnings.filter((one) => !WARNINGS.toPlace.test(one)));
        let subDoc = damaged;
        for (const [i, draft] of drafts.entries()) {
          const { subDoc: later, warnings } = next(subDoc, ...draft);
          expect(known(warnings)).toEqual(i === 0 ? expected : {});
          expect(missing(everything(subDoc), everything(later))).toEqual([]);
          expect(findDamage(later)).toEqual([]);
          const own = readOwnRows(later);
          for (const [tag, { people }] of before) expect([tag, own.get(tag)?.people ?? []]).toEqual([tag, after[tag] ?? people]);
          // Nobody signed for a source that is new.
          for (const [tag, { people }] of own) if (!before.has(tag)) expect([tag, people]).toEqual([tag, []]);
          subDoc = later;
        }
      }
    });
  }
});

test.describe("the lead is told what is gone with the row of an old part that someone deleted", () => {
  const OLD_ROW = "FN 2 (Old BTL part 1 of 1, round 2)";
  const removed = (edit: (rows: string[]) => string[] = (rows) => rows) => editEntries(WITH_OLD_PARTS, editRows((rows) => edit(rows).map((row, i) => (i === 5 ? "" : row))));
  const lost = (subDoc: Uint8Array) => told(next(subDoc, ...AFTER_OLD_PARTS[0]!).warnings).lostOldParts;

  test("a screenshot, notes and finished sign-offs that are nowhere else, before the new sub doc is made", () => {
    const damaged = removed();
    expect(lost(damaged)).toBe(`${OLD_ROW}: a screenshot, notes, CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn`);
    expect(checkSettings({ draft: draftOf(...AFTER_OLD_PARTS[0]!), previousSubDoc: damaged }).previousWarnings.join()).toContain(OLD_ROW);
    const { subDoc } = next(damaged, ...AFTER_OLD_PARTS[0]!);
    expect(readOwnRows(subDoc).has("sd:f2.s3")).toBe(false);
    expect(told(next(subDoc, ...AFTER_OLD_PARTS[1]!).warnings).lostOldParts).toBeUndefined();
  });

  test("only what wasn't moved", () => {
    const into = (more: (old: string) => string) => (rows: string[]) => rows.map((row, i) => (i === 4 ? intoRight(more(rows[5]!))(row) : row));
    const proof = (old: string) => p(/<w:r>(?:(?!<w:r>).)*<w:drawing>.*?<\/w:r>/s.exec(old)![0]);
    expect(lost(removed(into(proof)))).toBe(`${OLD_ROW}: notes, CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn`);
    expect(lost(removed(into((old) => proof(old) + p(t("I kept note 3 and note 40, both fine"))))))
      .toBe(`${OLD_ROW}: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn`);
    expect(lost(removed((rows) => rows.map((row, i) => (i === 4 ? withLines(row, lineOf(rows[5]!, "CC")) : row))))).toBe(`${OLD_ROW}: a screenshot, notes and QC of round 1 by Cy Fenn`);
  });

  test("the row of an earlier version, with other words on what to do, isn't damage", () => {
    const said = "Move what still fits to the row of the right source. Leave the rest here, or delete this row if nobody needs the rest.";
    const earlier = editEntries(WITH_OLD_PARTS, (xml) => xml.replaceAll(said, "Move what still fits to the row of the right source, and leave the rest here."));
    const { subDoc, warnings } = next(earlier, ...AFTER_OLD_PARTS[0]!);
    expect(told(warnings)).toEqual({ toPlace: "FN 1, FN 2" });
    expect(readWords(subDoc).filter((line) => line.includes("Someone has to place this"))).toEqual(Array(3).fill(expect.stringContaining(said)));
  });

  test("notes in a sub doc from a version that didn't store them", () => {
    const earlier = editPart(removed(), "customXml/item1.xml", (xml) => xml.replace(/,"notes":\[[^\]]*\]/g, ""));
    expect(lost(earlier)).toBe(`${OLD_ROW}: a screenshot, CC of round 1 by Cy Fenn, QC of round 1 by Cy Fenn and notes, if there were any`);
  });
});

const RECORD = "customXml/item1.xml";
const PAGES = "word/document.xml";
const withoutPart = (file: Uint8Array) => {
  const { [RECORD]: _, "customXml/itemProps1.xml": __, "customXml/_rels/item1.xml.rels": ___, ...parts } = unzipSync(file);
  parts["word/_rels/document.xml.rels"] = strToU8(strFromU8(parts["word/_rels/document.xml.rels"]!).replace(/<Relationship [^>]*customXml[^>]*>/, ""));
  return zipSync(parts);
};
test.describe("finished sign-offs don't go, and don't count for another source, without a word", () => {
  const SNOW = "Lamps glow. | Vane, Snow 2 (1802).";
  const [CC, QC] = ["CC of round 1 by Cy Fenn", "QC of round 1 by Cy Fenn"];
  const BOTH = `${CC} and ${QC}`;
  const law = (words: string, volume: number) => `Oils burn. | Jane ${words}, ${volume} Inv. L. Rev. 4, 7 (1805).`;
  const LINE = /<w:tr>(?:(?!<w:tr>).)*?<\/w:tr>/gs;
  const linesOf = (row: string) => (SIGN_OFFS.exec(row)![0].match(LINE) ?? []).filter((line) => />(?:CC|QC)</.test(line));
  const withoutTable = (row: string) => row.replace(SIGN_OFFS, "");
  const withoutLine = (at: number) => (row: string) => row.replace(linesOf(row)[at]!, "");
  /** Everything but that sourcing is left to place, and that the drafts are the same. */
  const said = (warnings: string[]) => told(warnings.filter((one) => !WARNINGS.toPlace.test(one) && !one.startsWith("Every footnote in this draft")));
  const DAY = "Oct 6, 2026";

  test.describe("in a row that someone added below the row of an old part", () => {
    const changes = { "that someone has to place": [OILS, "Oils burn. | Moss, Big Tar 7 (1805)."], "that is no longer cited": [law("Moss, Tar", 7), law("Pym, Clay", 12)] };
    /** The rows are FN 1's (0), and FN 2's new one (1), its old part (2) and the copy below that (3). */
    const copied = ([before, after]: string[], who = ["Ida Swan", "Cy Fenn"]) =>
      next(editRow(createSubDoc({ draft: draftOf(SNOW, before!) }).subDoc, 1, (row) => sign(who[0]!, DAY)(row) + sign(who[1]!, DAY)(withoutBookmarks(row))), SNOW, after!).subDoc;
    for (const [name, change] of Object.entries(changes)) {
      for (const [what, edit, gone] of [["the row", () => "", BOTH], ["its sign-offs", withoutTable, BOTH], ["one of them", withoutLine(0), CC]] as const) {
        test(`${name}: ${what} was deleted`, () => {
          const { subDoc, warnings } = next(editRow(copied(change), 3, edit), SNOW, change[1]!);
          expect(said(warnings)).toEqual({ lostSignOffs: `FN 2: ${gone}` });
          expect(said(next(subDoc, SNOW, change[1]!).warnings)).toEqual({});
        });
      }
      for (const who of [["Ida Swan", "Cy Fenn"], ["Ana Lark", "Ana Lark"]]) {
        test(`${name}: nothing is said when they stay, or when someone placed them, by ${who[0]}`, () => {
          const [before, after] = [copied(change, who), change[1]!];
          expect(said(next(before, SNOW, after).warnings)).toEqual({});
          for (const isRowLeft of [true, false]) {
            const moved = editEntries(before, editRows((rows) => {
              const lines = linesOf(rows[3]!).slice(0, 2).map(withoutBookmarks);
              const left = lines.reduce((row, line) => row.replace(line, ""), rows[3]!);
              return [rows[0]!, rows[1]!.replace(SIGN_OFFS, (table) => table.replace("</w:tbl>", `${lines.join("")}</w:tbl>`)), rows[2]!, isRowLeft ? left : ""];
            }));
            const { subDoc, warnings } = next(moved, SNOW, after);
            expect(said(warnings)).toEqual({});
            expect(readOwnRows(subDoc).get("sd:f2.s3")!.people).toEqual([who[1], who[1]]);
            expect(said(next(subDoc, SNOW, after).warnings)).toEqual({});
          }
        });
      }
    }

    test("a copy of the row that the source has now, at the end of the entry", () => {
      const after = "Oils burn. | Moss, Big Tar 7 (1805).";
      const second = next(editRow(createSubDoc({ draft: draftOf(SNOW, OILS) }).subDoc, 1, sign("Ida Swan", DAY)), SNOW, after).subDoc;
      const third = next(editEntries(second, editRows(([a, b, c]) => [a!, sign("Hal Rowe", "Oct 7, 2026")(b!), c! + sign("Cy Fenn", "Oct 7, 2026")(withoutBookmarks(b!))])), SNOW, after);
      expect(said(third.warnings)).toEqual({});
      for (const edit of [() => "", withoutTable]) {
        expect(said(next(editRow(third.subDoc, 3, edit), SNOW, after).warnings)).toEqual({ lostSignOffs: "FN 2: CC of round 2 by Cy Fenn and QC of round 2 by Cy Fenn" });
      }
    });
  });

  test.describe("in a row below an old part, when the source's own row has the same round", () => {
    const TWO = "Lamps glow. | Doe, Oils 5 (1803); Roe, Wicks 6 (1804).";
    const ONE = "Lamps glow. | Doe, Oils 5 (1803).";
    const makeBase = (own: (row: string) => string, below: string) => {
      const second = next(editEntries(createSubDoc({ draft: draftOf(TWO) }).subDoc, editRows((rows) => rows.map(sign("Ana Lark", "Oct 1, 2026")))), ONE).subDoc;
      return next(editEntries(second, editRows(([a, b]) => [own(a!), b! + sign(below, DAY)(withoutBookmarks(a!))])), ONE).subDoc;
    };

    for (const at of ["old part's", "current"] as const) {
      test(`a line in a table that doesn't count, in the ${at} row, doesn't hide that the row of the same person is gone`, () => {
        const drafts = [SNOW, MOSS, WAX];
        const second = next(editEntries(createSubDoc({ draft: draftOf(SNOW, OILS, WAX) }).subDoc, editRows(([a, b, c]) => [a!, sign("Ana Lark", "Oct 3, 2026")(b!) + sign("Ana Lark", "Oct 4, 2026")(withoutBookmarks(b!)), sign("Ana Lark", DAY)(c!)])), ...drafts).subDoc;
        // The rows are FN 1's, FN 2's new one, its old one and the one below it, and FN 3's.
        const to = at === "current" ? 1 : 2;
        const third = next(editEntries(second, editRows((rows) => rows.map((row, i) => (i === to ? row.replace(SIGN_OFFS, (own) => (at === "current" ? `${own}<w:p/>${SIGN_OFFS.exec(rows[4]!)![0]}` : `${SIGN_OFFS.exec(rows[4]!)![0]}<w:p/>${own}`)) : row)))), ...drafts);
        expect(third.warnings.join()).toContain("isn't their own");
        const { warnings } = next(editEntries(third.subDoc, nth(3, () => "")), ...drafts);
        expect(Object.values(said(warnings)).join()).toContain("CC of round 1 by Ana Lark and QC of round 1 by Ana Lark");
      });
    }

    test("a date that someone corrected in the source's own row isn't taken for a line of the deleted row", () => {
      const third = makeBase(sign("Ana Lark", DAY), "Ana Lark");
      const { subDoc, warnings } = next(editEntries(third, editRows(([a, b]) => [a!.replace(DAY, "Oct 7, 2026"), b!, ""])), ONE);
      expect(said(warnings).restored).toBeUndefined();
      expect(said(warnings)).toEqual({ lostSignOffs: "FN 1: CC of round 2 by Ana Lark", lostCopies: "FN 1: QC of round 2 by Ana Lark" });
      expect(readFinished(subDoc).filter((line) => line.includes("Oct 7, 2026"))).toHaveLength(1);
      expect(readFinished(subDoc).filter((line) => line.includes(DAY))).toHaveLength(1);
    });

    test("nothing is said when they are placed over the blank lines of the source's own row", () => {
      const third = makeBase((row) => row, "Cy Fenn");
      const { subDoc, warnings } = next(editEntries(third, editRows(([a, b, c]) => [a!.replace(SIGN_OFFS, () => SIGN_OFFS.exec(c!)![0]), b!, ""])), ONE);
      expect(said(warnings)).toEqual({});
      expect(readFinished(subDoc).filter((line) => line.startsWith("Cy Fenn"))).toHaveLength(2);
    });
  });

  for (const [place, btl] of [["below an old part", MOSS], ["below a current row", OILS]] as const) for (const [what, isBlankOne] of [["finished", false], ["blank", true]] as const) {
    test(`a row that someone added ${place} keeps its own table when someone pastes a ${what} one above it`, () => {
      const drafts = [SNOW, btl, WAX];
      const second = next(editEntries(createSubDoc({ draft: draftOf(SNOW, OILS, WAX) }).subDoc, editRows(([a, b, c]) => [sign("Gus Pine", DAY)(a!), sign("Ida Swan", DAY)(b!) + sign("Cy Fenn", "Oct 7, 2026")(withoutBookmarks(b!)), isBlankOne ? c! : sign("Flo Hart", DAY)(c!)])), ...drafts).subDoc;
      const at = rowsOf(entryXml(second)).findIndex((row) => row.includes("Cy Fenn"));
      const pasted = next(editEntries(second, editRows((rows) => rows.map((row, i) => (i === at ? row.replace(SIGN_OFFS, (own) => `${SIGN_OFFS.exec(rows.at(-1)!)![0]}<w:p/>${own}`) : row)))), ...drafts);
      expect(pasted.warnings.join()).toContain("isn't their own");
      const third = rowsOf(entryXml(pasted.subDoc)).findIndex((row) => row.includes("Cy Fenn"));
      const { warnings } = next(editEntries(pasted.subDoc, nth(third, () => "")), ...drafts);
      expect(said(warnings).lostSignOffs).toContain("CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn");
    });
  }

  test.describe("in random sub docs with rows that someone added", () => {
    const drafts = [PLUMS, MOSS, WAX, ICE];
    const added = (who: string, note: string) => (row: string) => sign(who, "Oct 1, 2026")(type("Notes", t(note))(withoutBookmarks(row).replace(/<w:tag [^>]*>/, "")));
    /**
     * Round 2. FN 1's first old part and FN 2's have a finished row below them, and so does FN 3. FN 4 has one that nobody has filled in.
     * The new rows of FN 1 and FN 2 are blank.
     */
    const makeBase = (nameOf: (nth: number) => string) => {
      const filled = editEntries(createSubDoc({ draft: draftOf(LAMPS, OILS, WAX, ICE) }).subDoc, editRows((rows) => rows.map((row, i) => {
        if (i === 4) return row + added("", "note 24")(row).replaceAll("Oct 1, 2026", "");
        const own = sign(nameOf(i), "Oct 1, 2026")(type("Notes", t(`note ${i + 1}`))(row));
        return i === 1 ? own : own + added(nameOf(5 + i), `note ${i + 20}`)(row);
      })));
      return next(filled, ...drafts).subDoc;
    };
    const manyNames = (nth: number) => `Signer N${nth}`;
    const [many, one] = [makeBase(manyNames), makeBase(() => "Ana Lark")];
    const AFTER = [...drafts, "Air cools. | Hale, Air 3 (1809)."];
    const LOSSES = ["lostSignOffs", "lostCopies", "unsureSignOffs"];
    const namesOf = (subDoc: Uint8Array) => readFinished(subDoc).map((line) => line.split(", ")[0]!);

    test("nobody's finished sign-off goes, or counts for another source, without a word", () => {
      test.setTimeout(240_000);
      expect(new Set(namesOf(many)).size).toBe(7);
      expect(said(next(many, ...AFTER).warnings)).toEqual({});
      const wrong: string[] = [];
      for (let seed = 1; seed <= 80; seed++) {
        const { damaged, done } = pasteAtRandom(many, seed, 1 + (seed % 3), [...LINE_KINDS, ...LINE_KINDS, ...PLACING, ...(seed % 4 === 0 ? Object.keys(PASTES) : [])]);
        const third = next(damaged, ...AFTER);
        const fourth = next(third.subDoc, ...AFTER);
        const words = third.warnings.join("\n");
        const say = (some: string[], what: string) => some.length > 0 && wrong.push(`${done}: ${what} ${some.join()}`);
        const isNamed = (who: string) => new RegExp(`${who}\\b`).test(words);
        say(missing(namesOf(damaged), namesOf(third.subDoc)), "lost");
        say([...new Set(namesOf(many))].filter((who) => !namesOf(third.subDoc).includes(who) && !isNamed(who)), "nobody is told about");
        if (/^\d+: fill in a row(, then (fill in a row|place an old part's sign-offs))*$/.test(done)) say(Object.keys(said(third.warnings)), "told for nothing:");
        say(Object.keys(told(fourth.warnings)).filter((kind) => kind !== "unplaced" && kind !== "toPlace" && !/^Every/.test(kind)), "told in the round after:");
        say([...findDamage(third.subDoc), ...findDamage(fourth.subDoc)], "not a good file");
        const [before, now, after] = [many, damaged, third.subDoc].map(readOwnRows) as [ReturnType<typeof readOwnRows>, ReturnType<typeof readOwnRows>, ReturnType<typeof readOwnRows>];
        for (const [tag, { people }] of after) {
          // What was finished for an old part, or below one, can be placed with the sources that the BTL has now.
          const placeable = tag.startsWith("sd:f1.") ? ["Signer N0", "Signer N1", "Signer N5"] : tag.startsWith("sd:f2.") ? ["Signer N2", "Signer N7"] : [];
          const allowed = [...(before.get(tag)?.people ?? []), ...placeable];
          say(people.filter((who) => /^Signer/.test(who) && !allowed.includes(who) && !isNamed(who)), `${tag} has, without a word, the sign-offs of`);
          // A row inside another one counts for both here, and gets its own place in the new sub doc.
          if (!now.get(tag)?.hasRowInside) say((now.get(tag)?.people ?? []).filter((who) => /^Filler/.test(who) && !people.includes(who) && !isNamed(who) && !words.includes("isn't their own")), `${tag} has lost`);
        }
      }
      expect(wrong).toEqual([]);
    });

    test("nor when one person signed everything on one day", () => {
      test.setTimeout(240_000);
      const wrong: string[] = [];
      for (let seed = 1; seed <= 60; seed++) {
        const kinds = ["fill in a row", ...PLACING, "delete an added row or its sign-offs"];
        const [a, b] = [many, one].map((subDoc, i) => {
          const { damaged, done } = pasteAtRandom(subDoc, seed, 1 + (seed % 3), kinds, i === 0 ? undefined : () => "Ana Lark");
          const third = next(damaged, ...AFTER);
          const outcome = said(third.warnings);
          return { done, damage: outcome, isLossTold: LOSSES.some((kind) => kind in outcome), counts: [...readOwnRows(third.subDoc)].map(([tag, { people }]) => `${tag}: ${people.length}`), other: Object.keys(outcome).filter((kind) => !LOSSES.includes(kind)) };
        });
        for (const key of ["isLossTold", "counts", "other"] as const) if (JSON.stringify(a![key]) !== JSON.stringify(b![key])) wrong.push(`${a!.done}: ${key} ${JSON.stringify(a![key])} and ${JSON.stringify(b![key])}, ${JSON.stringify(b!.damage)}`);
      }
      expect(wrong).toEqual([]);
    });
  });

  test.describe("lines of another source that someone copied into a table", () => {
    const first = createSubDoc({ draft: draftOf(SNOW, OILS) }).subDoc;
    for (const isLater of [false, true]) {
      for (const where of ["above", "between", "below"]) {
        for (const own of ["Ida Swan", "Gus Pine", ""]) {
          test(`${where} ${own ? `the ones of ${own}` : "blank ones"}, ${isLater ? "in the next round" : "in the same round"}`, () => {
            const signed = editEntries(first, editRows(([a, b]) => [sign("Gus Pine", DAY)(a!), own ? sign(own, DAY)(b!) : b!]));
            const before = isLater ? next(signed, SNOW, OILS).subDoc : signed;
            const pasted = editEntries(before, editRows(([a, b]) => {
              const lines = linesOf(a!).join("");
              const [cc, qc] = linesOf(b!) as [string, string];
              return [a!, where === "above" ? b!.replace(cc, lines + cc) : where === "between" ? b!.replace(cc, cc + lines) : b!.replace(qc, qc + lines)];
            }));
            expect(said(next(pasted, SNOW, OILS).warnings)).toEqual({ pastedSignOffs: "FN 2: CC of round 1 by Gus Pine and QC of round 1 by Gus Pine" });
          });
        }
      }
    }

    test("one person who did two sources on one day copied nothing", () => {
      const signed = editEntries(first, editRows((rows) => rows.map(sign("Gus Pine", DAY))));
      expect(said(next(signed, SNOW, OILS).warnings)).toEqual({});
    });
  });

  test.describe("nothing is said when someone fills in the blank sign-offs of a row that people split off", () => {
    const split = next(editRow(createSubDoc({ draft: draftOf(LAMPS, OILS, WAX) }).subDoc, 2, (row) => row + withoutBookmarks(type("Notes", t("note 9"))(row))), LAMPS, OILS, WAX).subDoc;
    for (const [name, who] of Object.entries({
      "one person did both rows": ["", "", "Ana Lark", "Ana Lark", ""],
      "the same person did another footnote": ["", "", "", "Ana Lark", "Ana Lark"],
      "one person did everything": Array(5).fill("Ana Lark"),
      "each row has its own person": ["Ana Lark", "Ben Moss", "Cy Fenn", "Di Reed", "Eli Voss"],
    } as Record<string, string[]>)) {
      test(name, () => {
        const { subDoc, warnings } = next(editEntries(split, editRows((rows) => rows.map((row, i) => (who[i] ? sign(who[i]!, DAY)(row) : row)))), LAMPS, OILS, WAX);
        expect(said(warnings)).toEqual({});
        expect(said(next(subDoc, LAMPS, OILS, WAX).warnings)).toEqual({});
      });
    }

    test("but the lead is told when someone pastes a row's finished ones of an earlier round over them", () => {
      const second = next(editRow(split, 2, sign("Ana Lark", DAY)), LAMPS, OILS, WAX).subDoc;
      const pasted = editEntries(second, editRows((rows) => rows.map((row, i) => (i === 3 ? row.replace(SIGN_OFFS, () => SIGN_OFFS.exec(rows[2]!)![0]) : row))));
      expect(said(next(pasted, LAMPS, OILS, WAX).warnings)).toEqual({ unsureSignOffs: "FN 2: CC of round 1 by nobody yet and QC of round 1 by nobody yet" });
    });
  });

  test.describe("someone deleted a table that doesn't count, and left the line above it", () => {
    const first = createSubDoc({ draft: draftOf(SNOW, OILS) }).subDoc;
    const isLabeled = (subDoc: Uint8Array) => readWords(subDoc).some((line) => line.startsWith("These sign-offs don't count"));
    /** Round 3. FN 2 has FN 1's sign-offs under that line, above its own. */
    const labeled = (() => {
      const second = next(editEntries(first, editRows(([a, b]) => [sign("Gus Pine", DAY)(a!), sign("Ida Swan", DAY)(b!)])), SNOW, OILS).subDoc;
      return next(editEntries(second, editRows(([a, b]) => [a!, b!.replace(SIGN_OFFS, () => SIGN_OFFS.exec(a!)![0])])), SNOW, OILS).subDoc;
    })();
    const peopleIn = (subDoc: Uint8Array) => readOwnRows(subDoc).get("sd:f2.s2")!.people;
    for (const [what, more] of [["the table", ""], ["the table and the line below it", "<w:p/>"]] as const) {
      test(`${what}, and the row's own sign-offs count in every later round`, () => {
        expect(isLabeled(labeled)).toBe(true);
        let subDoc = editEntries(labeled, nth(1, (row) => {
          const table = SIGN_OFFS.exec(row)![0];
          expect(row).toContain(`${table}<w:p/>`);
          return row.replace(table + more, "");
        }));
        for (let i = 0; i < 3; i++) {
          const later = next(subDoc, SNOW, OILS);
          expect(said(later.warnings)).toEqual({});
          expect(isLabeled(later.subDoc)).toBe(false);
          expect(peopleIn(later.subDoc)).toEqual(["Ida Swan", "Ida Swan"]);
          expect(findDamage(later.subDoc)).toEqual([]);
          subDoc = later.subDoc;
        }
      });
    }

    for (const [who, day, more] of [["Cy Fenn", "Oct 7, 2026", ""], ["Cy Fenn", "Oct 7, 2026", "<w:p/>"], ["Gus Pine", DAY, ""]] as const) {
      test(`in a row that someone added and ${who} signed, ${more ? "with" : "without"} the line below the table, and the lead is told when that row is deleted later`, () => {
        const second = next(editEntries(first, editRows(([a, b]) => [sign("Gus Pine", DAY)(a!), sign("Ida Swan", DAY)(b!) + sign(who, day)(withoutBookmarks(b!))])), SNOW, OILS).subDoc;
        const third = next(editEntries(second, editRows(([a, b, c]) => [a!, b!, c!.replace(SIGN_OFFS, (own) => `${SIGN_OFFS.exec(a!)![0]}<w:p/>${own}`)])), SNOW, OILS).subDoc;
        expect(isLabeled(third)).toBe(true);
        const fourth = next(editEntries(third, nth(2, (row) => row.replace(SIGN_OFFS.exec(row)![0] + more, ""))), SNOW, OILS);
        expect(said(fourth.warnings)).toEqual({});
        expect(isLabeled(fourth.subDoc)).toBe(false);
        const fifth = next(editEntries(fourth.subDoc, nth(2, () => "")), SNOW, OILS);
        expect(Object.values(said(fifth.warnings)).join()).toContain(`QC of round 1 by ${who}`);
      });
    }

    test("the row's own sign-offs also count when someone corrected one of them", () => {
      const damaged = editEntries(labeled, nth(1, (row) => row.replace(`${SIGN_OFFS.exec(row)![0]}<w:p/>`, "").replace(DAY, "Oct 5, 2026")));
      const { subDoc, warnings } = next(damaged, SNOW, OILS);
      expect(said(warnings)).toEqual({});
      expect(isLabeled(subDoc)).toBe(false);
      expect(peopleIn(subDoc)).toEqual(["Ida Swan", "Ida Swan"]);
      expect(readFinished(subDoc).filter((line) => line.includes("Oct 5, 2026"))).toHaveLength(1);
    });

    for (const isSigned of [true, false]) {
      test(`the row's own sign-offs count when they were blank, and someone ${isSigned ? "filled them in" : "fills them in later"}`, () => {
        const withoutQc = (table: string) => table.replace(/<w:tr>(?:(?!<w:tr>).)*?>QC<.*?<\/w:tr>/s, "");
        const pasted = editEntries(first, editRows(([a, b]) => {
          const signed = sign("Gus Pine", DAY)(a!);
          return [signed, b!.replace(SIGN_OFFS, (own) => `${withoutQc(SIGN_OFFS.exec(signed)![0])}<w:p/>${own}`)];
        }));
        const second = next(pasted, SNOW, OILS).subDoc;
        expect(isLabeled(second)).toBe(true);
        const cut = (row: string) => row.replace(`${SIGN_OFFS.exec(row)![0]}<w:p/>`, "");
        const { subDoc, warnings } = next(editEntries(second, nth(1, (row) => (isSigned ? sign("Ida Swan", "Oct 8, 2026") : (one: string) => one)(cut(row)))), SNOW, OILS);
        expect(said(warnings)).toEqual({});
        expect(isLabeled(subDoc)).toBe(false);
        expect(peopleIn(subDoc)).toEqual(isSigned ? ["Ida Swan", "Ida Swan"] : []);
        // When the row's own table is what someone deleted, the other one still doesn't count.
        const other = next(editEntries(second, nth(1, (row) => { const [table] = SIGN_OFFS.exec(row)!; const at = row.indexOf(table) + table.length; return row.slice(0, at) + row.slice(at).replace(SIGN_OFFS, ""); })), SNOW, OILS);
        expect(isLabeled(other.subDoc)).toBe(true);
        expect(peopleIn(other.subDoc)).toEqual([]);
      });
    }

    test("a table that doesn't count still doesn't when the row's own is what someone deleted", () => {
      const own = (row: string) => row.slice(row.indexOf(SIGN_OFFS.exec(row)![0]) + SIGN_OFFS.exec(row)![0].length);
      const { subDoc, warnings } = next(editEntries(labeled, nth(1, (row) => row.replace(SIGN_OFFS.exec(own(row))![0], ""))), SNOW, OILS);
      expect(said(warnings)).toEqual({ restored: "FN 2: CC of round 1 by Ida Swan and QC of round 1 by Ida Swan" });
      expect(isLabeled(subDoc)).toBe(true);
      expect(peopleIn(subDoc)).toEqual(["Ida Swan", "Ida Swan"]);
    });
  });
});

test.describe("a sub doc whose hidden record is missing or damaged can still start a new round", () => {
  const editJson = (change: (record: Record<string, any>) => void) =>
    editPart(WORKED, RECORD, (xml) =>
      xml.replace(/>(\{.*\})</s, (_, json: string) => {
        const record = JSON.parse(json) as Record<string, any>;
        change(record);
        return `>${JSON.stringify(record).replace(/[^ -~]|[<>&]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`)}<`;
      }),
    );
  const files: Record<string, () => Uint8Array> = {
    "it is gone": () => withoutPart(WORKED),
    "it is gone with every marker, as when someone copied it all to another program": () => editPart(withoutPart(WORKED), PAGES, (xml) => withoutBookmarks(xml).replace(/<w:tag [^>]*>/g, "").replace(/<w:hyperlink [^>]*>|<\/w:hyperlink>/g, "")),
    "it was cut short": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"footnotes".*(?=<)/, "")),
    "it isn't a record": () => editPart(WORKED, RECORD, (xml) => xml.replace(/\{.*\}/, "[]")),
    "a part of it is missing": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"sources":/, '"gone":')),
    "a source has lost its ID": () => editPart(WORKED, RECORD, (xml) => xml.replace(/("sources":\[\{(?:(?!\}).)*?)"id":"s1",?/, "$1")),
    "a source has lost its text": () => editPart(WORKED, RECORD, (xml) => xml.replace(/("sources":\[\{(?:(?!\}).)*?)"text":/, '$1"gone":')),
    "the full sentence of a footnote is missing": () => editPart(WORKED, RECORD, (xml) => xml.replace(/,"fullSentence":"[^"]*"/, "")),
    "the ATL format spans are missing": () => editPart(WORKED, RECORD, (xml) => xml.replace(/("formats":\{)"atl":\[[^\]]*\],/, "$1")),
    "the number of a footnote is missing": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"number":\d+,/, "")),
    "a saved source sign-off is null": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"signOffs":\[[^\]]*\]/, '"signOffs":[null]')),
    "a saved custom field name is null": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"customFields":\[[^\]]*\]/, '"customFields":[null]')),
    "the unplaced screenshot list is an object": () => editPart(WORKED, RECORD, (xml) => xml.replace(/>\{/, '>{"unplacedScreenshots":{},')),
    "an extra row's saved sign-off is null": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"footnotes":\[\{/, '"footnotes":[{"added":{"signOffs":[null],"screenshots":[]},')),
    "an extra row's screenshot list is an object": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"footnotes":\[\{/, '"footnotes":[{"added":{"signOffs":[],"screenshots":{}},')),
    "a source's old part label is an object": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"sources":\[\{/, '"sources":[{"oldPart":{},')),
    "a footnote number is fractional": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"number":\d+,/, '"number":1.5,')),
    "a source ID is an object": () => editPart(WORKED, RECORD, (xml) => xml.replace('"id":"s1"', '"id":{}')),
    "a saved new comment is null": () => editPart(WORKED, RECORD, (xml) => xml.replace(/"newComments":(?:null|\[\])/, '"newComments":[null]')),
    "an article comment line is null": () => editPart(WORKED, RECORD, (xml) => xml.replace(/>?\{(?="format":)/, (start) => start + '"otherCommentLines":[null],')),
    "a footnote change label is an object": () => editPart(WORKED, RECORD, (xml) => xml.replace('"label":"Unchanged"', '"label":{}')),
    "a footnote change previous number is fractional": () => editJson((r) => { r.footnotes[0].change.previousNumber = 1.5; }),
    "a footnote ID is an object": () => editJson((r) => { r.footnotes[0].id = {}; }),
    "a source's notes list has null": () => editJson((r) => { r.footnotes[0].sources[0].notes = [null]; }),
    "a source's not-counted table is an object": () => editJson((r) => { r.footnotes[0].sources[0].notCounted = [{}]; }),
    "an extra row's not-counted list has null": () => editJson((r) => { r.footnotes[0].added = { signOffs: [], screenshots: [], notCounted: [null] }; }),
    "the full-sentence setting is missing": () => editJson((r) => { delete r.settings.showFullSentence; }),
    "the saved round is fractional": () => editJson((r) => { r.round = 1.5; }),
    "the saved format is fractional": () => editJson((r) => { r.format = 1.5; }),
    "the saved format is fractional above the latest": () => editJson((r) => { r.format = 5.5; }),
    "the saved format is newer without a tool version": () => editJson((r) => { r.format = 99; delete r.toolVersion; }),
    "the saved format is newer with an empty tool version": () => editJson((r) => { r.format = 99; r.toolVersion = ""; }),
    "the saved tool version is missing": () => editJson((r) => { delete r.toolVersion; }),
    "a recorded article comment has no origin": () => editJson((r) => { r.comments = [{ id: "1" }]; }),
    "the footnote list is empty": () => editJson((r) => { r.footnotes = []; }),
    "every saved footnote is deleted": () => editJson((r) => { r.footnotes = r.footnotes.map((f: Record<string, any>) => ({ ...f, change: { label: "Deleted", previousNumber: f.number } })); }),
    "two active footnotes share the same number": () => editJson((r) => { r.footnotes[1].number = r.footnotes[0].number; }),
    "a saved comment has a non-string about reference": () => editJson((r) => { r.comments = [{ id: "1", from: "tool", about: {} }]; }),
    "a saved comment has a null about reference": () => editJson((r) => { r.comments = [{ id: "1", from: "tool", about: null }]; }),
    "a footnote has no sources": () => editJson((r) => { r.footnotes[0].sources = []; }),
    "a footnote only has old part sources": () => editJson((r) => { r.footnotes[0].sources = [Object.assign({}, r.footnotes[0].sources[0], { oldPart: "Old BTL part 1 of 1, round 1" })]; }),
    "a footnote ID is not in f-number form": () => editJson((r) => { r.footnotes[0].id = "bad"; }),
    "a source ID is not in s-number form": () => editJson((r) => { r.footnotes[0].sources[0].id = "bad"; }),
    "two footnotes share the same ID": () => editJson((r) => { r.footnotes[1].id = r.footnotes[0].id; }),
    "two sources share the same ID": () => editJson((r) => { r.footnotes[1].sources[0].id = r.footnotes[0].sources[0].id; }),
    "a source's text doesn't match the footnote's BTL": () => editJson((r) => { r.footnotes[0].sources[0].text = ""; r.footnotes[0].sources[0].formats = []; }),
    "a format span has malformed marks XML": () => editJson((r) => { r.footnotes[0].formats.atl = [{ start: 0, end: 1, format: { marks: "<w:bad" } }]; }),
    "a sign-off background is malformed XML": () => editJson((r) => { r.footnotes[0].sources[0].signOffs[0].backgrounds = { "0": "<w:bad" }; }),
    "a format span has a non-string color": () => editJson((r) => { r.footnotes[0].formats.atl = [{ start: 0, end: 1, format: { color: 123 } }]; }),
    "a format span goes backward": () => editJson((r) => { r.footnotes[0].formats.atl = [{ start: 2, end: 1, format: { italic: true } }]; }),
    "format spans overlap": () => editJson((r) => { r.footnotes[0].formats.atl = [{ start: 0, end: 4, format: { italic: true } }, { start: 2, end: 6, format: { bold: true } }]; }),
    "format spans are out of order": () => editJson((r) => { r.footnotes[0].formats.atl = [{ start: 3, end: 5, format: { italic: true } }, { start: 0, end: 2, format: { bold: true } }]; }),
    "format spans have zero length": () => editJson((r) => { r.footnotes[0].formats.atl = [{ start: 1, end: 1, format: { italic: true } }]; }),
    "format spans go past the end of the text": () => editJson((r) => { r.footnotes[0].formats.atl = [{ start: 0, end: 999, format: { italic: true } }]; }),
    "a saved comment's symbol spans are out of order": () => editJson((r) => { r.comments = [{ id: "1", from: "article", text: "abcdef", symbols: [{ start: 3, end: 5 }, { start: 0, end: 2 }] }]; }),
    "it can't be read as XML": () => editPart(WORKED, RECORD, (xml) => xml.replace("</record>", "")),
  };
  for (const [name, make] of Object.entries(files)) {
    test(name, () => {
      const damaged = make();
      expect(told(checkSettings({ draft: draftOf(...DRAFTS[1]!), previousSubDoc: damaged }).previousWarnings)).toEqual({ lost: "missing or damaged", ...UNPLACED });
      const third = next(damaged, ...DRAFTS[1]!);
      expect(third).toMatchObject({ round: 3, entryCount: 3, labels: { Unsure: 3 } });
      expect(told(third.warnings)).toEqual({ lost: "missing or damaged", ...UNPLACED });
      const fourth = next(third.subDoc, ...DRAFTS[0]!);
      expect(told(fourth.warnings)).toEqual(UNPLACED);
      for (const { subDoc } of [third, fourth]) {
        expect(missing(seen(damaged), seen(subDoc))).toEqual([]);
        expect(readPictures(subDoc)).toHaveLength(readPictures(damaged).length);
        expect(findDamage(subDoc)).toEqual([]);
        expect(unplaced(subDoc)).toEqual(expect.arrayContaining(["Heading in round 2: FN 1 Unchanged Nothing changed", "FN 2 ATL Oils burn."]));
      }
      const [entry] = readBack(third.subDoc);
      expect(entry!.heading).toBe("FN 1   Unsure   The tool couldn't read what round 2 had, so it can't tell if this is new or changed");
      expect(entry!.sources[0]!.proof).toEqual([expect.stringMatching(/^The tool couldn't tell which sourcing belongs here\. Look for it under “Unplaced”/)]);
      expect(entry!.sources[0]!.signOffs.map(({ round, who }) => [round, who])).toEqual([["3", NOBODY], ["3", NOBODY]]);
      expect(Object.keys(entry!.fields)).toContain("Topic");
      expect(readBack(fourth.subDoc).map(({ heading }) => heading.split("   ").slice(0, 2).join())).toEqual(["FN 1 (was 2),Renumbered", "FN 2 (was 1),Renumbered", "FN 3,New", "FN 4 (was 3),Renumbered", "FN 5,New"]);
    });
  }
});

test("what is unplaced stays there when someone deleted its title, or the line below it", () => {
  const damaged = next(editEntries(WORKED, CASES["a heading was deleted, and the row below it emptied"]!.edit), ...DRAFTS[0]!).subDoc;
  const about = /<w:p><w:r><w:t xml:space="preserve">The tool can't tell which footnote these belong to\..*?<\/w:p>/s;
  for (const edit of [(xml: string) => xml.replace(headingOf(xml, "Unplaced"), ""), (xml: string) => xml.replace(about, "")]) {
    const { subDoc, warnings } = next(editEntries(damaged, edit), ...DRAFTS[1]!);
    expect(told(warnings)).toEqual(UNPLACED);
    expect(unplaced(subDoc)).toEqual(unplaced(damaged));
    expect(missing(seen(damaged), seen(subDoc))).toEqual([]);
  }
});

test("the lead is told when a screenshot the tool put in is missing or was replaced, wherever it was", () => {
  const second = readPictures(WORKED).length;
  expect(second).toBe(6);
  const noted = editRow(editEntries(WORKED, nth(2, (row) => row + EMPTY_ROW("Extra"))), 2, (row) => row.replace(t("Extra"), t("Extra") + picture("rIdShot7", 914400, 457200)));
  const third = next(noted, ...DRAFTS[0]!).subDoc;
  const pictureOf = (row: string) => /<w:drawing>.*?<\/w:drawing>/s.exec(row)![0];
  const drop = (row: string) => row.replace(pictureOf(row), "");
  const cases: [string, (xml: string) => string, Record<string, string>][] = [
    ["deleted", nth(0, drop), { screenshots: "FN 1 (BTL part 1 of 2)" }],
    ["deleted from a row that someone added", nth(3, drop), { screenshots: "FN 2" }],
    ["replaced", nth(1, (row) => row.replace(/r:embed="[^"]*"/, 'r:embed="rIdNew"')), { screenshots: "FN 1 (BTL part 2 of 2)" }],
    ["moved to another row", (xml) => nth(4, (row) => row.replace(/<\/w:p><\/w:tc><\/w:tr>$/, () => `<w:r>${pictureOf(rowsOf(xml)[0]!)}</w:r></w:p></w:tc></w:tr>`))(nth(0, drop)(xml)), {}],
    ["one of two that are the same", (xml) => nth(0, (row) => row.replace(pictureOf(row), () => pictureOf(rowsOf(xml)[1]!)))(xml), { screenshots: "FN 1 (BTL part 1 of 2)" }],
  ];
  for (const [name, edit, expected] of cases) {
    const edited = editEntries(screenshotsNamed(third), edit);
    const { warnings, subDoc } = next(edited, ...DRAFTS[1]!);
    expect([name, told(warnings)]).toEqual([name, expected]);
    expect(missing(seen(edited), seen(subDoc))).toEqual([]);
  }
});

/** A sub doc with one more screenshot in the file, for someone to paste. */
function screenshotsNamed(subDoc: Uint8Array): Uint8Array {
  const more = screenshots(subDoc, 8);
  return editPart(more, "word/_rels/document.xml.rels", (xml) => xml.replace("rIdShot8", "rIdNew"));
}

test("changes to the visible ATL or BTL don't affect the comparison, and the lead is told about them", () => {
  const edits: [string, (xml: string) => string, string][] = [
    ["the ATL", nth(2, (row) => row.replace("Oils burn.", "Oils never burn.")), "FN 2"],
    ["words after the ATL", nth(2, (row) => row.replace(t("Oils burn."), t("Oils burn. (check)"))), "FN 2"],
    ["the BTL", nth(0, (row) => row.replace("Wicks 6", "Wicks 66")), "FN 1"],
    ["a part of the BTL", nth(1, (row) => row.replace("Wicks 6", "Wicks 66")), "FN 1"],
    ["the whole line of the ATL", nth(3, (row) => row.replace(/<w:p>(?:(?!<w:p>).)*?FN 3 ATL.*?<\/w:p>/s, "")), "FN 3"],
    ["two entries", steps(nth(2, (row) => row.replace("Oils burn.", "Oils.")), nth(3, (row) => row.replace("Wax melts.", "Wax."))), "FN 2, FN 3"],
  ];
  for (const [name, edit, names] of edits) {
    const { warnings, subDoc, labels } = next(editEntries(WORKED, edit), ...DRAFTS[0]!);
    expect([name, told(warnings), labels]).toEqual([name, { text: names }, { Unchanged: 4, New: 1 }]);
    expect(readBack(subDoc, { hasSourcing: true }).slice(0, 3).map(({ fields }) => [fields.ATL![0], fields.BTL![0]])).toEqual([LAMPS, OILS, WAX].map((one) => one.split(" | ")));
  }
  // Highlighting isn't a change.
  const marked = editEntries(WORKED, nth(2, (row) => row.replace(t("Oils burn."), t("Oils burn.").replace("<w:r>", '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr>'))));
  expect(next(marked, ...DRAFTS[0]!).warnings).toEqual([]);
});

test("sign-off dates that have no name, can't be read or update themselves are kept as unfinished, and the lead is told", () => {
  const first = createSubDoc({ draft: draftOf(OILS, WAX, ICE, TAR) }).subDoc;
  const signed = [["", "Oct 6, 2026"], ["Ana Lark", "by Friday"], ["Ben Moss", "DATE"], ["Cy Fenn", "Oct 6, 2026"]].reduce((subDoc, [name, date], i) => editRow(subDoc, i, sign(name!, date!)), first);
  const field = '<w:fldSimple w:instr=" DATE \\@ &quot;M/d/yyyy&quot; "><w:r><w:t>10/6/2026</w:t></w:r></w:fldSimple>';
  const worked = editBody(signed, (xml) => xml.replaceAll(t("DATE"), field));
  const { subDoc, warnings } = next(worked, OILS, WAX, ICE, TAR, LAMPS);
  const each = (name: string, why: string) => ["CC", "QC"].map((job) => `${name} (${job}: ${why})`);
  expect(told(warnings)).toEqual({ dates: [...each("FN 1", "there is no name"), ...each("FN 2", "“by Friday” isn't a date the tool can read"), ...each("FN 3", "the date updates itself")].join(", ") });
  expect(readBack(subDoc).slice(0, 4).map(({ sources }) => [sources[0]!.signOffs[0]!.who, sources[0]!.signOffs[0]!.date])).toEqual([
    [NOBODY, "Oct 6, 2026"],
    ["Ana Lark", "by Friday"],
    ["Ben Moss", "10/6/2026 (from a date that Word kept updating)"],
    ["Cy Fenn", "Oct 6, 2026"],
  ]);
  expect(readIndexTable(subDoc, "Needs attention this round").map(([who, job]) => `${who} ${job}`)).toEqual(["Unassigned CC", "Unassigned QC", "Ana Lark CC", "Ana Lark QC", "Ben Moss CC", "Ben Moss QC"]);
});

test("a date to check has the name of its own entry when a heading is missing", () => {
  for (const [row, name] of [[0, "FN 1"], [2, "FN 2"]] as const) {
    const edit = nth(row, (one) => one.replace(/Oct \d, 2026/, "by Friday"));
    const expected = `${name} (CC: “by Friday” isn't a date the tool can read)`;
    expect(told(next(editEntries(WORKED, edit), ...DRAFTS[0]!).warnings)).toEqual({ dates: expected });
    expect(told(next(editEntries(WORKED, steps(edit, without(name))), ...DRAFTS[0]!).warnings)).toEqual({ headings: name, dates: expected });
  }
});

test("words in the index are kept when its last table was joined to the first entry's", () => {
  const joined = editBody(WORKED, (xml) => {
    const [heading] = [headingOf(xml, "FN 1")];
    const at = xml.lastIndexOf("</w:p>", xml.indexOf(heading));
    return joinTables((xml.slice(0, at) + t(" Ask Cy") + xml.slice(at)).replace(heading, ""));
  });
  const { subDoc } = next(joined, ...DRAFTS[0]!);
  expect(readWords(subDoc).join()).toContain("Ask Cy");
  expect(missing(seen(joined), seen(subDoc))).toEqual([]);
  expect(notesOf(subDoc, "FN 1")).toEqual(["note 1", "note 2"]);
});

test("a line that is gone from the sign-offs comes back as it was, and the lead is told which", () => {
  const LINE = (round: number, job: string, more = "") => new RegExp(`<w:tr>(?:(?!<w:tr>).)*?>${round}<(?:(?!<w:tr>).)*?>${job}<(?:(?!<w:tr>).)*?${more}(?:(?!<w:tr>).)*?</w:tr>`, "s");
  const drop = (...lines: RegExp[]) => nth(2, (row) => lines.reduce((left, line) => { expect(left).toMatch(line); return left.replace(line, ""); }, row));
  const signOffsOf = (subDoc: Uint8Array) => readBack(subDoc).find(({ heading }) => heading.startsWith("FN 2"))!.sources[0]!.signOffs.map(({ round, job, who, date }) => [round, job, who, date].join());
  const BEN = "Cy Fenn,Oct 3, 2026";
  const DONE_1 = [`1,CC,${BEN}`, `1,QC,${BEN}`];
  const BLANK = `${NOBODY},[pick a date]`;

  // The sentence changed, so round 3 asks for both again.
  const { subDoc: third } = createSubDoc({ draft: draftOf(LAMPS, "Oils burn! | Moss, Tar 7 (1805).", WAX, TAR), previousSubDoc: WORKED });
  const changed = readBack(third).find(({ heading }) => heading.startsWith("FN 2"))!;
  expect(changed.heading).toContain("Changed");
  expect(signOffsOf(third)).toEqual([...DONE_1, `3,CC,${BLANK}`, `3,QC,${BLANK}`]);
  const same = [LAMPS, "Oils burn! | Moss, Tar 7 (1805).", WAX, TAR];
  const signed = editEntries(third, nth(2, (row) => row.replace(LINE(3, "CC"), (line) => sign("Di Reed", "Oct 9, 2026")(line))));
  for (const [from, lines, expected, names] of [
    [third, [LINE(3, "CC")], [...DONE_1, `3,QC,${BLANK}`, `3,CC,${BLANK}`], "CC of round 3 by nobody yet"],
    [third, [LINE(3, "CC"), LINE(3, "QC")], [...DONE_1, `3,CC,${BLANK}`, `3,QC,${BLANK}`], "CC of round 3 by nobody yet and QC of round 3 by nobody yet"],
    [signed, [LINE(3, "CC")], [...DONE_1, `3,QC,${BLANK}`, `3,CC,${BLANK}`], "CC of round 3 by nobody yet"],
    [third, [LINE(1, "QC")], [`1,QC,${BEN}`, `1,CC,${BEN}`, `3,CC,${BLANK}`, `3,QC,${BLANK}`], "QC of round 1 by Cy Fenn"],
  ] as const) {
    const { subDoc, warnings } = next(editEntries(from, drop(...lines)), ...same);
    expect(told(warnings)).toMatchObject({ restored: `FN 2: ${names}` });
    expect(signOffsOf(subDoc)).toEqual(expected);
    expect(readIndexTable(subDoc, "Needs attention this round").flatMap(([who]) => who)).toContain("Unassigned");
  }
});

test("one of two people's lines that is gone comes back, and someone who takes over a line replaces its name", () => {
  const first = createSubDoc({ draft: draftOf(OILS, WAX), cc: [{ person: "Ana Lark", footnotes: "1-2" }, { person: "Ben Moss", footnotes: "1-2" }] }).subDoc;
  const names = (subDoc: Uint8Array) => readBack(subDoc)[0]!.sources[0]!.signOffs.map(({ job, who }) => `${job} ${who}`);
  expect(names(first)).toEqual(["CC Ana Lark", "CC Ben Moss", `QC ${NOBODY}`]);
  const gone = next(editEntries(first, nth(0, (row) => row.replace(/<w:tr>(?:(?!<w:tr>).)*?>Ben Moss<.*?<\/w:tr>/s, ""))), OILS, WAX, ICE);
  expect(told(gone.warnings)).toEqual({ restored: "FN 1: CC of round 1 by Ben Moss" });
  expect(names(gone.subDoc).sort()).toEqual(["CC Ana Lark", "CC Ben Moss", `QC ${NOBODY}`]);
  const taken = next(editEntries(first, nth(0, (row) => row.replace(">Ben Moss<", ">Cy Fenn<"))), OILS, WAX, ICE);
  expect(taken.warnings).toEqual([]);
  expect(names(taken.subDoc)).toEqual(["CC Ana Lark", "CC Cy Fenn", `QC ${NOBODY}`]);
});

test("the lead is told which sign-offs are gone with a row that someone added", () => {
  const added = (row: string) => row + withoutBookmarks(row).replace(/<w:tag [^>]*>/, "").replaceAll("Di Reed", "Flo Hart");
  const copied = (row: string) => row + withoutBookmarks(row);
  const drop = (xml: string) => xml.replace(rowsOf(xml)[4]!, "");
  const withAdded = next(editEntries(WORKED, nth(3, added)), ...DRAFTS[0]!).subDoc;
  expect(told(next(editEntries(withAdded, drop), ...DRAFTS[1]!).warnings)).toMatchObject({ lostSignOffs: "FN 3: CC of round 1 by Flo Hart and QC of round 1 by Flo Hart" });
  // The original of a copy still has them.
  const withCopy = next(editEntries(WORKED, nth(3, copied)), ...DRAFTS[0]!).subDoc;
  expect(told(next(editEntries(withCopy, drop), ...DRAFTS[1]!).warnings)).toEqual({ screenshots: "FN 3", lostCopies: "FN 3: CC of round 1 by Di Reed and QC of round 1 by Di Reed" });
});

test("a sub doc from a newer version of the tool gives a clear warning", () => {
  const from = (made: string) => editPart(WORKED, RECORD, (xml) => xml.replace(`"toolVersion":"${version}"`, `"toolVersion":"${made}" `));
  const [major, minor, patch] = version.split(".").map(Number) as [number, number, number];
  for (const newer of [`${major + 1}.0.0`, `${major}.${minor + 1}.0`, `${major}.${minor}.${patch + 1}`]) expect(told(next(from(newer), ...DRAFTS[0]!).warnings)).toEqual({ newer });
  for (const older of [version, "0.8.0", "0.9.12"]) expect(next(from(older), ...DRAFTS[0]!).warnings).toEqual([]);
});

test("a sub doc that desktop Word saved has no damage that nobody made", () => {
  const saved = readFileSync("tests/fixtures/round-2-from-0.9.0.docx");
  const { footnotes } = readSubDoc(saved).record;
  expect(footnotes.length).toBeGreaterThan(0);
  expect(told(next(saved, ...DRAFTS[0]!).warnings)).not.toHaveProperty("text");
});

test.describe("what the lead is told about sign-offs that are gone is true of the new sub doc", () => {
  const ADDED = (row: string) => withoutBookmarks(row).replace(/<w:tag [^>]*>/, "");
  const typedOnly = (row: string) => clear("Typed")(row).replace(/<w:tc><w:tcPr>(?:(?!<w:tcPr>).)*?>Typed<.*?<\/w:tc>/s, (cell) => cell.replace(/<\/w:tc>$/, () => `${SIGN_OFFS.exec(row)![0]}${p()}</w:tc>`));
  const SIGN_OFF_NAME = /(>(?:CC|QC)<(?:(?!<w:tr>).)*?>)(?:Ana Lark|Ben Moss|Cy Fenn|Di Reed|Eli Voss|Flo Hart)</gs;
  const letters = (i: number) => `Person ${String.fromCharCode(65 + Math.floor(i / 26), 65 + (i % 26))}`;
  /** Every sign-off has a name of its own, and every third one isn't finished. FN 1 and FN 3 have a row that someone added below the first (rows 1 and 5). */
  const NAMED = (() => {
    let i = 0;
    const unique = (xml: string) => xml.replace(SIGN_OFF_NAME, (_, before: string) => `${before}${letters(i++)}<`);
    const withRows = steps(nth(3, (row) => row + typedOnly(row)), nth(0, (row) => row + typedOnly(row)));
    const undated = (xml: string) => xml.replace(/<w:tr>(?:(?!<w:tr>).)*?>Person [A-Z][CFILORUX]<.*?<\/w:tr>/gs, (line) => line.replace(/Oct \d, 2026/, "soon"));
    const named = next(editEntries(WORKED, steps(withRows, unique)), ...DRAFTS[0]!).subDoc;
    return next(editEntries(named, undated), ...DRAFTS[0]!).subDoc;
  })();
  const namesIn = (text: string): string[] => text.match(/Person [A-Z]{2}/g) ?? [];
  /** What is below the index, because the index has the names too. */
  const namesBelow = (subDoc: Uint8Array) => {
    const words = readWords(subDoc);
    return new Set(namesIn(words.slice(words.findIndex((line) => /^FN 1 .*Back to index/.test(line))).join("\n")));
  };
  const swapTable = (from: number, to: number) => editRows((rows) => rows.map((row, i) => (i === to ? row.replace(SIGN_OFFS, () => SIGN_OFFS.exec(rows[from]!)![0]) : row)));
  const moveTable = (from: number, to: number) =>
    editRows((rows) => {
      const table = SIGN_OFFS.exec(rows[from]!)?.[0] ?? "";
      return rows.map((row, i) => (i === from ? row.replace(table, "") : i === to ? row.replace(/<\/w:tc><\/w:tr>$/, () => `${table}${p()}</w:tc></w:tr>`) : row));
    });
  const moveRow = (from: number, to: number) => editRows((rows) => rows.map((row, i) => (i === from ? "" : i === to ? row + rows[from]! : row)));
  const dropLine = (row: number, job: string) => nth(row, (one) => one.replace(new RegExp(`<w:tr>(?:(?!<w:tr>).)*?>${job}<.*?</w:tr>`, "s"), ""));
  const EDITS: Record<string, (xml: string) => string> = {
    "move an added row to the next entry": moveRow(1, 3),
    "move an added row to the last entry": moveRow(1, 6),
    "delete an added row": nth(1, () => ""),
    "delete the other added row": nth(5, () => ""),
    "delete a source's row": nth(0, () => ""),
    "copy a source's row": nth(4, (row) => row + withoutBookmarks(row)),
    "copy a source's row to another entry": editRows((rows) => rows.map((row, i) => (i === 3 ? row + withoutBookmarks(rows[0]!) : row))),
    "take the markers from a source's row": nth(0, ADDED),
    "empty the left side of a row": nth(4, clear("Typed")),
    "paste a table over another": swapTable(0, 3),
    "paste a table over an added row's": swapTable(3, 1),
    "move a table to another row": moveTable(3, 4),
    "move an added row's table to a source's row": moveTable(1, 0),
    "move a table out of its row": (xml) => {
      const row = rowsOf(xml)[4]!;
      const table = SIGN_OFFS.exec(row)?.[0] ?? "";
      return xml.replace(row, () => row.replace(table, "")).replace(/(?=<w:sectPr)/, () => p() + table + p());
    },
    "delete a line": dropLine(3, "QC"),
    "delete an added row's line": dropLine(1, "CC"),
    "delete a heading": (xml) => (headingOf(xml, "FN 2") ? without("FN 2")(xml) : xml),
    "delete the heading below an added row": (xml) => (headingOf(xml, "FN 4") ? without("FN 4")(xml) : xml),
  };

  /** What is wrong with the warnings, or nothing. */
  const problems = (edit: (xml: string) => string, isPaste: boolean): string[] => {
    const { subDoc, warnings } = next(editEntries(NAMED, edit), ...DRAFTS[1]!);
    const [before, after] = [namesBelow(NAMED), namesBelow(subDoc)];
    const all = new Set(namesIn(warnings.join("\n")));
    const said = told(warnings);
    const words = readWords(subDoc);
    const headings = words.flatMap((line, i) => (/^(?:Old )?FN .*Back to index/.test(line) || line === "Deleted footnotes" || line === "Unplaced" ? [i] : []));
    const namesUnder = (at: number) => namesIn(words.slice(at, headings.find((next) => next > at)).join("\n"));
    const back = [said.restored, said.restoredMaybeMoved].flatMap((one) => (one ?? "").split(/, (?=(?:Old )?FN)/)).filter(Boolean);
    const isOf = (line: string, name: string) => {
      const number = name.replace(/\D/g, "");
      return new RegExp(name.startsWith("Old") ? `^Old FN ${number} ` : `^(?:FN \\d+ \\(was ${number}\\)|(?:Old )?FN ${number} (?!\\(was))`).test(line);
    };
    // Someone who takes over an unfinished line replaces its name, and pasting a table over it looks the same.
    const canBeTakenOver = (name: string) => isPaste && /[CFILORUX]$/.test(name);
    return [
      ...[...before].filter((name) => !after.has(name) && !all.has(name) && !canBeTakenOver(name) && !/rows of these sources are gone|entries are gone/.test(warnings.join())).map((name) => `${name} is lost, and nobody is told`),
      ...namesIn(said.lostSignOffs ?? "").filter((name) => after.has(name)).map((name) => `${name} isn't lost`),
      ...(said.lostCopies ?? "").split(/, (?=(?:Old )?FN)/).filter(Boolean).flatMap((one) => {
        const rows = headings.filter((at) => isOf(words[at]!, /^(?:Old )?FN \d+/.exec(one)![0])).flatMap(namesUnder);
        return namesIn(one).filter((name) => !rows.includes(name)).map((name) => `${name} has no copy in its entry`);
      }),
      ...back.flatMap((one) => {
        const name = /^(?:Old )?FN \d+/.exec(one)![0];
        const rows = headings.filter((at) => isOf(words[at]!, name)).flatMap(namesUnder);
        return namesIn(one).filter((name) => !rows.includes(name)).map((name) => `${name} isn't back in its entry`);
      }),
    ];
  };

  test("for every edit, and for every two edits together", () => {
    test.setTimeout(240_000);
    expect(namesBelow(NAMED).size).toBe(16);
    expect(next(NAMED, ...DRAFTS[1]!).warnings.filter((one) => /sign-offs/.test(one) && !/count as unfinished/.test(one))).toEqual([]);
    const names = Object.keys(EDITS);
    const wrong: string[] = [];
    let count = 0;
    for (const [i, first] of names.entries()) {
      for (const second of [undefined, ...names.slice(i + 1)]) {
        let found: string[];
        try {
          found = problems(steps(EDITS[first]!, second ? EDITS[second]! : (xml) => xml), `${first} ${second}`.includes("paste"));
        } catch (error) {
          if (!/changed nothing/.test(String(error))) found = [String(error)];
          else continue;
        }
        count++;
        wrong.push(...found.map((one) => `${first}${second ? `, then ${second}` : ""}: ${one}`));
      }
    }
    expect(wrong).toEqual([]);
    expect(count).toBeGreaterThan(150);
  });

  const ADDED_1 = "FN 1: CC of round 1 by Person AC and QC of round 1 by Person AD";
  const CASES_OF: Record<string, [(xml: string) => string, Record<string, unknown>]> = {
    "an added row was moved to another entry": [EDITS["move an added row to the next entry"]!, {}],
    "an added row was deleted": [EDITS["delete an added row"]!, { lostSignOffs: ADDED_1 }],
    "a table was pasted over another": [EDITS["paste a table over another"]!, { restored: expect.stringMatching(/^FN 2: CC of round 1 by Person A[A-Z] and QC of round 1 by Person A[A-Z]$/), signOffTables: "FN 2" }],
    "an added row was deleted while the source's row has a copy": [steps(nth(0, (row) => row + withoutBookmarks(row)), nth(2, () => "")), { unsureSignOffs: ADDED_1 }],
    "an added row was deleted while the source's row lost its markers": [steps(nth(0, ADDED), nth(1, () => "")), { lostSignOffs: ADDED_1 }],
    "an added row's table was moved to a source's row": [EDITS["move an added row's table to a source's row"]!, { signOffTables: "FN 1" }],
    "a table was moved to another row": [EDITS["move a table to another row"]!, { restoredMaybeMoved: expect.stringMatching(/^FN 2: CC .* and QC /), signOffTables: "FN 3" }],
  };
  for (const [name, [edit, expected]] of Object.entries(CASES_OF)) {
    test(name, () => {
      const said = told(next(editEntries(NAMED, edit), ...DRAFTS[1]!).warnings);
      const kinds = ["lostSignOffs", "lostCopies", "unsureSignOffs", "restored", "restoredMaybeMoved", "signOffTables"];
      expect(Object.fromEntries(Object.entries(said).filter(([kind]) => kinds.includes(kind)))).toEqual(expected);
    });
  }

  test("a table that was pasted over another isn't a correction, even with the same person or date", () => {
    // FN 3 has the same person as FN 2, or the same date.
    for (const [name, date, kind] of [["Cy Fenn", "Oct 9, 2026", "restoredMaybeMoved"], ["Gus Pine", "Oct 3, 2026", "restored"]] as const) {
      const other = (row: string) => row.replaceAll("Di Reed", name).replaceAll("Oct 4, 2026", date);
      const second = next(editEntries(WORKED, nth(3, other)), LAMPS, OILS, WAX, TAR).subDoc;
      const again = next(editEntries(second, swapTable(3, 2)), ...DRAFTS[1]!);
      expect(told(again.warnings)[kind]).toBe("FN 2: CC of round 1 by Cy Fenn and QC of round 1 by Cy Fenn");
    }
  });

  /** Fills in the lines that nobody has. */
  const signOpen = (name: string, date: string) => (row: string) =>
    row.replace(/<w:sdt><w:sdtPr><w:id w:val="\d+"\/><w:showingPlcHdr\/>(<w:text\/>|<w:date>).*?<\/w:sdt>/gs, (one, kind: string) => (/Unassigned|pick a date/.test(one) ? t(kind === "<w:text/>" ? name : date) : one));

  test.describe("a row with requests that nobody has filled in isn't called gone when someone moved it", () => {
    const again = [LAMPS, OILS, "Wax melts! | Reed, Wax 8 (1806).", TAR];
    const split = () => next(editEntries(WORKED, nth(3, (row) => row + ADDED(row))), ...again).subDoc;
    const OPEN = (line: string) => line.replace(/<w:tr>(?:(?!<w:tr>).)*?>1<(?:(?!<w:tr>).)*?<\/w:tr>/gs, "");
    const only = () => next(editEntries(createSubDoc({ draft: draftOf(LAMPS, OILS, WAX, TAR) }).subDoc, nth(3, (row) => row + typedOnly(row))), LAMPS, OILS, WAX, TAR).subDoc;
    const moves: Record<string, [() => Uint8Array, (xml: string) => string]> = {
      "to another entry": [split, moveRow(4, 1)],
      "to another entry, after they were signed": [split, steps(nth(4, signOpen("Gus Pine", "Oct 9, 2026")), moveRow(4, 1))],
      "to another entry, without the finished ones": [split, steps(nth(4, OPEN), moveRow(4, 1))],
      "to another entry, when it only has those": [only, moveRow(4, 1)],
      "under Unplaced, when it only has those": [only, without("FN 4")],
    };
    for (const [name, [make, edit]] of Object.entries(moves)) {
      test(name, () => {
        const said = told(next(editEntries(make(), edit), ...again).warnings);
        expect(said.lostCopies ?? "").not.toContain("nobody yet");
        expect(said.lostSignOffs ?? "").not.toContain("nobody yet");
      });
    }
    test("and one that moved as it was gives no message", () => {
      const said = told(next(editEntries(split(), moveRow(4, 1)), ...again).warnings);
      expect(Object.keys(said).filter((kind) => /SignOffs|Copies|restored/.test(kind))).toEqual([]);
    });
  });

  test("the same person and date in another entry isn't called a copy", () => {
    const ana = (row: string) => row.replaceAll("Di Reed", "Ana Lark").replaceAll("Oct 4, 2026", "Oct 1, 2026");
    const second = next(editEntries(WORKED, nth(3, (row) => row + ana(ADDED(row)))), ...DRAFTS[0]!).subDoc;
    for (const edit of [nth(4, () => ""), dropLine(4, "QC")]) {
      const said = told(next(editEntries(second, edit), ...DRAFTS[1]!).warnings);
      expect(said).not.toHaveProperty("lostCopies");
      expect(said.unsureSignOffs).toMatch(/^FN 3: .*QC of round 1 by Ana Lark$/);
    }
  });

  test.describe("a split row that is still there isn't called gone when the source's own row is", () => {
    const again = [LAMPS, OILS, "Wax melts! | Reed, Wax 8 (1806).", TAR];
    const splitBy = (name: string) => next(editEntries(WORKED, nth(3, (row) => row + ADDED(row).replaceAll("Di Reed", name))), ...again).subDoc;
    for (const name of ["Di Reed", "Gus Pine"]) {
      for (const [how, edit] of [
        ["deleted", nth(3, () => "")],
        ["deleted, and the requests in the split row are signed", steps(nth(4, signOpen("Hal Rowe", "Oct 9, 2026")), nth(3, () => ""))],
        ["there without its markers", nth(3, ADDED)],
      ] as const) {
        test(`the own row is ${how}, and the split row is signed by ${name}`, () => {
          const damaged = editEntries(splitBy(name), edit);
          const { subDoc, warnings } = next(damaged, ...again);
          expect(Object.keys(told(warnings)).filter((kind) => /^(?:lost|unsure)/.test(kind))).toEqual([]);
          expect(missing(seen(damaged), seen(subDoc))).toEqual([]);
        });
      }
    }

    test("and its requests are named when it is the one that is gone", () => {
      const edit = steps(nth(3, signOpen("Hal Rowe", "Oct 9, 2026")), nth(3, ADDED), nth(4, () => ""));
      const { warnings } = next(editEntries(splitBy("Gus Pine"), edit), ...again);
      expect(warnings.join()).toMatch(/FN 3: .*by Gus Pine.* and CC of round 3 by nobody yet and QC of round 3 by nobody yet/);
    });
  });

  test("a request to check again that is gone with a split row is named", () => {
    const again = [LAMPS, "Oils burn! | Moss, Tar 7 (1805).", WAX, TAR];
    const split = next(editEntries(WORKED, nth(2, (row) => row + withoutBookmarks(row))), ...again).subDoc;
    const { warnings } = next(editEntries(split, nth(3, () => "")), ...again);
    expect(told(warnings).lostCopies).toContain("CC of round 3 by nobody yet and QC of round 3 by nobody yet");
  });

  test("a row with two tables that goes under Unplaced isn't said to have one", () => {
    const twice = (row: string) => row.replace(SIGN_OFFS, (table) => table + p() + table);
    const { subDoc, warnings } = next(editEntries(WORKED, steps(nth(2, (row) => twice(typedOnly(row))), without("FN 2"))), ...DRAFTS[0]!);
    expect(told(warnings)).not.toHaveProperty("signOffTables");
    expect(told(warnings)).toHaveProperty("unplaced");
    expect(unplaced(subDoc).filter((line) => line === "Date done")).toHaveLength(2);
  });

  test("a row that goes under Unplaced isn't said to be in an entry", () => {
    const edit = steps(editRows(([a, b, c, d, ...rest]) => [a! + withoutBookmarks(d!), b!, c!, "", ...rest]), nth(3, clear("Typed")), without("FN 2"));
    const { warnings, subDoc } = next(editEntries(WORKED, edit), ...DRAFTS[0]!);
    const where = /FN 3 \(now in ([^)]*)\)/.exec(told(warnings).unclear ?? "")?.[1];
    expect(where).toBeDefined();
    const note = notesIn(subDoc).includes("note 4");
    expect(note).toBe(true);
    expect(unplaced(subDoc).join().includes("note 4")).toBe(where!.includes("Unplaced"));
  });
});

test.describe("the comments that the tool writes aren't damage", () => {
  const on = (id: number, content: string) => commentStart(id) + content + commentEnd(id);
  const NOTE = "<w:r><w:footnoteRef/></w:r>";
  const written = (id: number) => ({ id, durableId: `1000000${id}`, author: "Editor A", date: "2026-01-05T10:00:00Z", text: `Comment ${id}`, resolved: false });
  /** The comment on FN 2 is on a tracked change, so the tool adds a note of its own. */
  const draft = addComments(
    buildDraft({
      body: p(on(1, t("Lamps")), t(" glow."), fn(1)) + p(on(2, tracked("del", gone("Dim ")) + t("oils")), t(" burn."), fn(2)) + p(t("Wax melts."), fn(3)) + p(on(5, t("Tin")), t(" bends.")),
      footnotes: { 1: p(NOTE, t(" See Doe, Oils 5 (1803); "), on(3, t("Roe, Wicks 6 (1804)")), t(".")), 2: "Moss, Tar 7 (1805).", 3: p(NOTE, t(" Reed, "), on(4, t("Wax 8")), t(" (1806).")) },
    }),
    [1, 2, 3, 4, 5].map(written),
  );
  const again = (previousSubDoc: Uint8Array) => createSubDoc({ draft, previousSubDoc });
  const paragraphWith = (words: string) => new RegExp(`<w:p>(?:(?!</w:p>).)*${words}.*?</w:p>`, "s");
  const worked = (() => {
    const first = screenshots(createSubDoc({ draft }).subDoc, 1, 2, 3, 4);
    const filled = [0, 1, 2, 3].reduce((subDoc, i) => editRow(subDoc, i, both(prove(p(picture(`rIdShot${i + 1}`, 914400, 457200))), type("Notes", t(`note ${i + 1}`)), sign(WHO[i]!, `Oct ${i + 1}, 2026`))), first);
    return again(filled).subDoc;
  })();
  const shown = readShownComments(worked);
  /** Each comment has one mark, so none came along with what was carried over. */
  const expectWhole = (subDoc: Uint8Array) => {
    expect(findDamage(subDoc)).toEqual(["It still has commentReference"]);
    expect(strFromU8(unzipSync(subDoc)[PAGES]!).match(/<w:commentReference /g)).toHaveLength(shown.length);
  };
  /** Without the warnings about the draft. */
  const damageOf = (previousSubDoc: Uint8Array) => told(checkSettings({ draft, previousSubDoc }).previousWarnings);

  const cases: Record<string, [(xml: string) => string, Record<string, string>]> = {
    "nothing was damaged": [(xml) => xml.replace("note 1", "note 1, checked"), {}],
    "a heading was deleted": [without("FN 2"), { headings: "FN 2" }],
    "the title of the other comments was deleted": [(xml) => xml.replace(paragraphWith("Other article comments"), ""), {}],
    "the title and the first line of the other comments were deleted": [(xml) => xml.replace(paragraphWith("Other article comments"), "").replace(paragraphWith("The tool found no entry for these"), ""), {}],
    "the other comments were deleted": [(xml) => xml.replace(/<w:p><w:pPr><w:pStyle w:val="Heading2"\/>(?:(?!<w:p>).)*Other article comments.*?(?=<w:sectPr)/s, ""), {}],
    "someone wrote below the other comments": [(xml) => xml.replace("<w:sectPr", `${p(t("note 50"))}<w:sectPr`), { unplaced: "They" }],
    "a row was moved": [editRows(([a, b, c, d]) => [a!, "", c!, d! + b!]), { moved: "FN 1" }],
    "a row lost its markers": [nth(2, (row) => withoutBookmarks(row).replace(/<w:tag [^>]*>/, "")), { unclear: "FN 2" }],
    "the left side of a row was emptied, below a heading that is gone": [steps(nth(2, clear("Extra")), without("FN 2")), { headings: "FN 2", unclear: "FN 2", unmatched: "FN 1 or FN 2", unplaced: "They" }],
  };
  for (const [name, [edit, expected]] of Object.entries(cases)) {
    test(name, () => {
      expect(shown.map(({ author }) => author)).toContain("sub-doc-tool");
      const damaged = editEntries(worked, edit);
      const { subDoc } = again(damaged);
      expect(damageOf(damaged)).toEqual(expected);
      expect(missing(seen(damaged), seen(subDoc))).toEqual([]);
      expect(readShownComments(subDoc)).toEqual(shown);
      expect(unplaced(subDoc).join()).not.toMatch(/Comment \d|Deleted/);
      expectWhole(subDoc);
    });
  }

  /** Answers to every article comment and note, and a comment of their own on every note that people typed. */
  const answered = (() => {
    const file = new CommentedFile(worked);
    const marks = Array.from(file.document.getElementsByTagNameNS(W, "commentReference"));
    marks.forEach((mark, i) => file.answer(mark, { text: `Answer ${i}` }));
    for (const i of [1, 2, 3, 4]) file.sayOn(file.find("r", `note ${i}`), { text: `Mine ${i}` });
    return file.save();
  })();
  const mineIn = (subDoc: Uint8Array) => readShownComments(subDoc).flatMap(({ entry, author, text, replyTo }) => (author === "Ana Lark" ? [[text.join(), replyTo ?? "", entry].join(" | ")] : []));

  for (const [name, [edit]] of Object.entries(cases)) {
    if (name.includes("other comments") && !name.includes("wrote")) continue; // Deleting those deletes the answers too.
    test(`what people wrote in comments is kept once when ${name}`, () => {
      const before = mineIn(answered);
      const damaged = tidyComments(editEntries(answered, edit));
      // A row that was emptied has none of its comments any more.
      const left = readTexts(damaged);
      const third = again(damaged).subDoc;
      const fourth = again(third).subDoc;
      const fifth = again(fourth).subDoc;
      for (const subDoc of [third, fourth, fifth]) {
        expect(readTexts(subDoc)).toEqual(left);
        expect(mineIn(subDoc).filter((one) => !before.includes(one))).toEqual([]);
        expect(readShownComments(subDoc).filter(({ author }) => author.startsWith("Editor"))).toHaveLength(shown.filter(({ author }) => author.startsWith("Editor")).length);
      }
    });
  }

  test("the information that the tool stores is missing", () => {
    const broken = (from: string, to: string) => editPart(worked, RECORD, (xml) => xml.replace(from, to));
    for (const lost of [
      withoutPart(worked),
      broken('"comments":[', '"comments":[7,'),
      broken('"comments":[', '"carriedComments":[7],"comments":[',),
      broken('"comments":[{', '"comments":[{"id":"1","from":"article","symbols":[7]},{'),
      broken('"comments":[{', '"comments":[{"id":"1","from":"article","symbols":"bad"},{'),
      broken('"comments":[{', '"comments":[{"id":"1","from":"article","text":7},{'),
      broken('"comments":[{', '"comments":[{"id":"1","from":"article","articleIds":[7]},{'),
      broken('"comments":[{', '"comments":[{"id":"1","from":"article","place":7},{'),
      broken('"comments":[{', '"comments":[{"id":"1","from":"article","author":7},{'),
      broken('"comments":[{', '"comments":[{"id":"1","from":"article","number":"1"},{'),
    ]) {
      const { subDoc } = again(lost);
      expect(damageOf(lost)).toEqual({ lost: "missing or damaged", unplaced: "They" });
      expect(missing(seen(lost), seen(subDoc))).toEqual([]);
      // The new draft has them, and what is unplaced has none.
      expect(readShownComments(subDoc)).toEqual(shown);
      expectWhole(subDoc);
    }
  });

  test("what people wrote in comments is kept once when the information that the tool stores is missing", () => {
    const lost = withoutPart(answered);
    expect(damageOf(lost)).toEqual({ lost: "missing or damaged", unplaced: "They", lostComments: "The tool can't tell" });
    const third = again(lost).subDoc;
    const isEditors = ({ author }: { author: string }) => author.startsWith("Editor");
    for (const subDoc of [third, again(third).subDoc]) {
      expect(readTexts(subDoc)).toEqual(readTexts(answered));
      // Each article comment is there once, with its own answer.
      const all = readShownComments(subDoc);
      expect(all.filter(isEditors)).toHaveLength(shown.filter(isEditors).length);
      const answersIn = (some: ReturnType<typeof readShownComments>) => some.flatMap(({ text, replyTo }) => (replyTo?.startsWith("Comment") ? [`${replyTo}: ${text.join()}`] : [])).sort();
      expect(answersIn(all)).toEqual(answersIn(readShownComments(answered)));
      expect(all.filter(({ text }) => /^Mine/.test(text.join())).map(({ entry }) => entry)).toEqual(["Unplaced", "Unplaced", "Unplaced", "Unplaced"]);
    }
    // The article has other words for one now, so the old ones are kept too.
    const edited = createSubDoc({ draft: editPart(draft, "word/comments.xml", (xml) => xml.replace("Comment 3", "Comment 3, edited")), previousSubDoc: lost }).subDoc;
    expect(readShownComments(edited).filter(({ text }) => text.join().startsWith("Comment 3")).map(({ entry, text }) => [entry, text.join()])).toEqual([["FN 1", "Comment 3, edited"], ["Unplaced", "Comment 3"]]);
    expect(readTexts(edited)).toEqual(readTexts(answered));
  });
});

/** What people wrote in the comments of a file, in the order of the alphabet. */
function readTexts(subDoc: Uint8Array): string[] {
  const document = new DOMParser().parseFromString(strFromU8(unzipSync(subDoc)["word/comments.xml"]!), "text/xml");
  return Array.from(document.getElementsByTagNameNS(W, "comment")).flatMap((one) => (one.getAttributeNS(W, "author") === "Ana Lark" ? [Array.from(one.getElementsByTagNameNS(W, "t"), (el) => el.textContent).join("")] : [])).sort();
}

test.describe("no comment that people made is lost or there twice", () => {
  /** On the ATL, the note, a name in the sign-offs and the picture of every row, with a reply. */
  const commented = (subDoc: Uint8Array) => {
    const file = new CommentedFile(subDoc);
    let row = 0;
    for (const tr of Array.from(file.document.getElementsByTagNameNS(W, "tr"))) {
      const runs = Array.from(tr.getElementsByTagNameNS(W, "r"));
      const isOuter = runs.length > 0 && Array.from(tr.getElementsByTagNameNS(W, "tag")).some((el) => /^sd:/.test(el.getAttributeNS(W, "val")!));
      if (!isOuter) continue;
      const wordsIn = (el: Element) => Array.from(el.getElementsByTagNameNS(W, "t"), (one) => one.textContent).join("");
      const on = { ATL: runs[1], note: runs.find((one) => /^note \d+$/.test(wordsIn(one))), name: runs.find((one) => WHO.includes(wordsIn(one))), picture: runs.find((one) => one.getElementsByTagNameNS("*", "drawing").length > 0) };
      for (const [what, run] of Object.entries(on)) if (run) file.sayOn(run, { text: `${what} of row ${row}` });
      row += 1;
    }
    for (let i = 0; i < row; i++) file.say({ text: `Reply in row ${i}`, replyTo: `ATL of row ${i}` });
    return file.save();
  };
  const [WORKED_COMMENTED, OLD_PARTS_COMMENTED] = [commented(WORKED), commented(WITH_OLD_PARTS)];
  const expectKept = (damaged: Uint8Array, drafts: string[][], name = "") => {
    const before = readTexts(damaged);
    let subDoc = damaged;
    for (const draft of [...drafts, drafts.at(-1)!]) {
      subDoc = next(subDoc, ...draft).subDoc;
      expect([name, readTexts(subDoc)]).toEqual([name, before]);
      // This also checks that each has one place.
      readShownComments(subDoc);
    }
  };

  for (const [name, { edit }] of Object.entries(CASES)) {
    test(name, () => {
      const damaged = tidyComments(editEntries(WORKED_COMMENTED, edit));
      expect(readTexts(damaged).length).toBeGreaterThan(5);
      expectKept(damaged, DRAFTS);
      const places = new Map(readShownComments(next(damaged, ...DRAFTS[0]!).subDoc).map(({ text, entry }) => [text.join(), entry]));
      // Where nothing was copied or lost its markers, each is still in its entry.
      if (name === "a heading was deleted" || name === "an entry was moved") {
        expect(["note of row 1", "note of row 2", "ATL of row 2", "name of row 2", "Reply in row 2", "ATL of row 3"].map((one) => places.get(one))).toEqual(["FN 1", "FN 2", "FN 2", "FN 2", "FN 2", "FN 3"]);
      }
    });
  }

  test("whatever people paste", () => {
    for (let seed = 1; seed <= 60; seed++) {
      const isOld = seed % 2 === 0;
      const { damaged, done } = pasteAtRandom(isOld ? OLD_PARTS_COMMENTED : WORKED_COMMENTED, seed, 1 + (seed % 3));
      expectKept(tidyComments(damaged), isOld ? AFTER_OLD_PARTS : DRAFTS, done);
    }
  });
});
