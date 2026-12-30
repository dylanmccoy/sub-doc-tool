import { expect, test } from "@playwright/test";
import { DOMParser, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { compare } from "../src/comparer";
import { createSubDoc } from "../src/create-sub-doc";
import { unlinkedMentionedFootnotes } from "../src/cross-references";
import type { Footnote } from "../src/draft-reader";
import { CHECK_PROOF, EDITED_PROOF, NOT_CITED, OLD_PART } from "../src/entry-fields";
import { splitSources } from "../src/sources";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editRow, picture, prove, screenshots } from "./support/edit-rows";
import { editEntries } from "./support/edit-word";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";
import { readPictures } from "./support/sourcing";

const DOE = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
const ROE = "Ruth Roe, Glass and Oil 88 (1850)";
const MOSS = "Carl Moss, Wax 7 (1805)";
const HALE = "Dan Hale, Harbor Tar 12 (1810)";
const REED = "Eve Reed, Brass Wicks 15 (1815)";
const COLE = "Sam Cole, Dark Lanterns 22 (1820)";
const FINN = "Nora Finn, Iron Posts 31 (1825)";

function footnotes(...all: string[]): Footnote[] {
  return all.map((one, i) => {
    const parts = one.split(" | ");
    const [atl, btl] = [parts[0]!.trim(), parts.at(-1)!];
    const fullSentence = parts.length === 3 ? parts[1]! : atl;
    return {
      number: i + 1,
      atl,
      fullSentence,
      btl,
      formats: { atl: [], fullSentence: [], btl: [] },
      sources: splitSources({ text: btl, formats: [] }),
    };
  });
}

function seen(before: Footnote[], now: Footnote[]) {
  const { footnotes: compared } = compare(before, now, 1);
  return compared.map(({ previous, change, needsNewSignOffs }, i) => ({
    pair: `${previous === undefined ? "-" : before[previous]!.number} > ${now[i]!.number}`,
    label: change.label,
    reason: change.reason,
    needsNewSignOffs,
  }));
}

const draftOf = (...items: string[]) =>
  buildDraft({
    body: items.map((one, i) => p(t(one.split(" | ")[0]!), fn(i + 1))).join(""),
    footnotes: Object.fromEntries(items.map((one, i) => [i + 1, one.split(" | ")[1]!])),
  });

const signAll = (subDoc: Uint8Array, date = "Oct 6, 2026") =>
  editEntries(subDoc, (xml) => {
    const lines = xml.split(/(?=<w:tr><w:tc><w:tcPr><w:tcW w:w="1008")/);
    return lines
      .map((line) => {
        if (!/<w:t xml:space="preserve">(?:CC|QC)<\/w:t>/.test(line.slice(0, 900))) return line;
        const [before, nameControl, dateControl, ...others] = line.split(/(?=<w:sdt>)/);
        const filledName = nameControl!.includes("<w:showingPlcHdr/>")
          ? nameControl!.replace("<w:showingPlcHdr/>", "").replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t("Ana Lark")}</w:sdtContent>`)
          : nameControl!;
        const filledDate = dateControl!
          .replace("<w:showingPlcHdr/>", "")
          .replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">')
          .replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t(date)}</w:sdtContent>`);
        return [before, filledName, filledDate, ...others].join("");
      })
      .join("");
  });

const signOffSummary = (subDoc: Uint8Array, headingPrefix: string) =>
  readBack(subDoc, { hasSourcing: true })
    .find(({ heading }) => heading.startsWith(headingPrefix))!
    .sources.map((source) =>
      source.signOffs.map(({ round, job, who, date }) => `${round} ${job} ${who === NOBODY ? "-" : who}${date === "[pick a date]" ? "" : `: ${date}`}`),
    );

/** Character-style shading/border map for verifying PreviousText / ChangedReference. */
function styledDiffs(doc: Uint8Array) {
  const files = unzipSync(doc);
  const xml = (name: string) => new DOMParser().parseFromString(strFromU8(files[`word/${name}.xml`]!), "text/xml");
  const first = (el: Element, name: string) => el.getElementsByTagNameNS("*", name)[0];
  return Array.from(xml("document").getElementsByTagNameNS("*", "p")).flatMap((paragraph) => {
    const runs = Array.from(paragraph.getElementsByTagNameNS("*", "r"));
    const label = runs[0] && first(runs[0], "rStyle")?.getAttribute("w:val") === "FieldLabel" ? runs.shift() : undefined;
    const marked = runs.flatMap((run) => {
      const style = first(run, "rStyle")?.getAttribute("w:val");
      return style === "PreviousText" || style === "CurrentText" || style === "ChangedReference" ? [`${style}:${run.textContent}`] : [];
    });
    return marked.length ? [[label?.textContent ?? "", ...marked]] : [];
  });
}

const noterefField = (bookmark: string, shown: string) =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
  `<w:r><w:instrText xml:space="preserve"> NOTEREF ${bookmark} \\h </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
  t(shown) +
  `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

const bookmark = (id: number, name: string, inner: string) =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;

test.describe("renumbered cross-references: supra, infra, ranges, and lists", () => {
  const base = [
    `Lamps glow. | ${DOE}.`,
    `Oils burn. | ${ROE}.`,
    `Wax melts. | ${MOSS}.`,
    `Tar drips. | ${HALE}.`,
    `Brass shines. | ${REED}.`,
    `Iron rusts. | ${COLE}.`,
    `Posts lean. | ${FINN}.`,
  ];
  const added = `New point. | Added Source 1 (1800).`;

  const cases: [name: string, beforeRef: string, afterRef: string, expectLabel: "Minor" | "Changed"][] = [
    ["supra note renumbered", "Doe, supra note 1, at 4.", "Doe, supra note 2, at 4.", "Minor"],
    ["infra note renumbered", "See infra note 6.", "See infra note 7.", "Minor"],
    ["supra range renumbered", "See supra notes 1–3.", "See supra notes 2–4.", "Minor"],
    ["infra range renumbered", "See infra notes 5–7.", "See infra notes 6–8.", "Minor"],
    ["supra range with 'to' renumbered", "See supra notes 1 to 3.", "See supra notes 2 to 4.", "Minor"],
    ["supra range with 'through' renumbered", "See supra notes 1 through 3.", "See supra notes 2 through 4.", "Minor"],
    ["supra list renumbered", "See supra notes 1, 3, and 5.", "See supra notes 2, 4, and 6.", "Minor"],
    ["supra list with range renumbered", "See supra notes 1, 3–5, and 7.", "See supra notes 2, 4–6, and 8.", "Minor"],
    ["parenthetical (n 1) renumbered", "Doe (n 1) 4.", "Doe (n 2) 4.", "Minor"],
    ["parenthetical (nn 1–3) renumbered", "See (nn 1–3).", "See (nn 2–4).", "Minor"],
    ["supra note kept at old number after shift", "Doe, supra note 1, at 4.", "Doe, supra note 1, at 4.", "Changed"],
    ["supra note updated to wrong number", "Doe, supra note 1, at 4.", "Doe, supra note 3, at 4.", "Changed"],
    ["infra note kept at old number after shift", "See infra note 6.", "See infra note 6.", "Changed"],
    ["supra range expanded by one", "See supra notes 1–3.", "See supra notes 1–4.", "Changed"],
    ["supra list with one wrong entry", "See supra notes 1, 3, and 5.", "See supra notes 2, 3, and 6.", "Changed"],
    ["swapped references", "See supra note 1; supra note 2.", "See supra note 2; supra note 1.", "Changed"],
    ["dangling ref number changed", "See supra note 99.", "See supra note 100.", "Changed"],
    ["renumbered ref plus page edit", "Doe, supra note 1, at 4.", "Doe, supra note 2, at 5.", "Changed"],
    ["renumbered ref plus signal edit", "See supra note 1.", "Cf. supra note 2.", "Changed"],
    ["renumbered ref changed supra to infra", "See supra note 1.", "See infra note 2.", "Changed"],
    ["unrecognized form fn. changed", "See fn. 1.", "See fn. 2.", "Changed"],
  ];

  for (const [name, beforeRef, afterRef, expectLabel] of cases) {
    test(name, () => {
      const before = footnotes(`Ref line. | ${beforeRef}`, ...base);
      const now = footnotes(`Ref line. | ${afterRef}`, added, ...base);
      // Adjust infra target expectations only for the leading added footnote at #2:
      // In `before`, base[0..6] are FN 2..8. In `now`, base[0..6] are FN 3..9.
      // So adjust cases written against base 1..7 by placing `added` before `base` and `Ref line.` at the end.
      const beforeEnd = footnotes(...base, `Ref line. | ${beforeRef}`);
      const nowEnd = footnotes(added, ...base, `Ref line. | ${afterRef}`);
      const isInfra = name.includes("infra");
      const result = isInfra ? compare(before, now, 1) : compare(beforeEnd, nowEnd, 1);
      const entry = isInfra ? result.footnotes[0]! : result.footnotes.at(-1)!;
      expect(entry.change.label, `${name}: ${entry.change.reason}`).toBe(expectLabel);
      if (expectLabel === "Minor") {
        expect(entry.needsNewSignOffs.every((needed) => !needed), name).toBe(true);
      } else {
        expect(entry.needsNewSignOffs.some(Boolean), name).toBe(true);
      }
    });
  }

  test("shorthand range (112–15 -> 113–16) renumbered is Minor", () => {
    const many = Array.from({ length: 115 }, (_, i) => `Claim ${i + 1}. | Source ${i + 1} (1900).`);
    const before = footnotes(...many, "Summary. | See supra notes 112–15.");
    const now = footnotes(added, ...many, "Summary. | See supra notes 113–16.");
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Minor");
    expect(last.needsNewSignOffs).toEqual([false]);
  });

  test("a range where a middle footnote was replaced is Changed", () => {
    const before = footnotes(...base.slice(0, 3), "Summary. | See supra notes 1–3.");
    const now = footnotes(base[0]!, added, base[2]!, "Summary. | See supra notes 1–3.");
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Changed");
    expect(last.needsNewSignOffs).toEqual([true]);
  });
});

test.describe("Id. and other edits alongside renumbered references", () => {
  test("Id. after a footnote with only a renumbered cross-reference stays Renumbered", () => {
    const before = footnotes(`A. | ${DOE}.`, "B. | Doe, supra note 1, at 4.", "C. | Id. at 6.");
    const now = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, "B. | Doe, supra note 2, at 4.", "C. | Id. at 6.");
    expect(seen(before, now)).toMatchObject([
      { pair: "- > 1", label: "New", needsNewSignOffs: [true] },
      { pair: "1 > 2", label: "Renumbered", needsNewSignOffs: [false] },
      { pair: "2 > 3", label: "Minor", needsNewSignOffs: [false] },
      { pair: "3 > 4", label: "Renumbered", needsNewSignOffs: [false] },
    ]);
  });

  test("Id. after a footnote whose cross-reference points to a different footnote is Changed", () => {
    const before = footnotes(`A. | ${DOE}.`, "B. | Doe, supra note 1, at 4.", "C. | Id. at 6.");
    const now = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, "B. | Doe, supra note 1, at 4.", "C. | Id. at 6.");
    expect(seen(before, now)).toMatchObject([
      { pair: "- > 1", label: "New", needsNewSignOffs: [true] },
      { pair: "1 > 2", label: "Renumbered", needsNewSignOffs: [false] },
      { pair: "2 > 3", label: "Changed", needsNewSignOffs: [true] },
      { pair: "3 > 4", label: "Changed", needsNewSignOffs: [true] },
    ]);
  });

  test("Id. in the same footnote after a renumbered reference stays Minor with no new sign-offs", () => {
    const before = footnotes(`A. | ${DOE}.`, "B. | Doe, supra note 1, at 4; id. at 6.");
    const now = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, "B. | Doe, supra note 2, at 4; id. at 6.");
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Minor");
    expect(last.needsNewSignOffs).toEqual([false, false]);
  });

  test("an ATL wording edit plus a renumbered reference is still Changed", () => {
    const before = footnotes(`A. | ${DOE}.`, "Several lamps glow. | Doe, supra note 1, at 4.");
    const now = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, "Most lamps glow. | Doe, supra note 2, at 4.");
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Changed");
    expect(last.needsNewSignOffs).toEqual([true]);
  });

  test("a renumbered reference that also grows from 1 digit to 2 digits does not falsely report formatting changed", () => {
    const filler = Array.from({ length: 8 }, (_, i) => `Filler ${i + 1}. | Fill ${i + 1} (1900).`);
    const before = footnotes(...filler, `Target. | ${DOE}.`, "Ref. | Example, supra note 9, at 4.");
    const now = footnotes("New. | Added 1 (1800).", ...filler, `Target. | ${DOE}.`, "Ref. | Example, supra note 10, at 4.");
    // Italicize "supra" and "at" in both drafts; "at" shifts offset by +1 in round 2.
    before[9]!.formats.btl = [{ start: 14, end: 19, format: { italic: true } }, { start: 27, end: 29, format: { italic: true } }];
    now[10]!.formats.btl = [{ start: 14, end: 19, format: { italic: true } }, { start: 28, end: 30, format: { italic: true } }];
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Minor");
    expect(last.change.reason).not.toMatch(/formatting/i);
  });

  test("a target whose source was removed behind a renumbered ref is Changed", () => {
    const before = footnotes(`A. | See ${DOE}; ${ROE}.`, "B. | Doe, supra note 1, at 4.");
    const now = footnotes("New. | Added 1 (1800).", `A. | See ${DOE}.`, "B. | Doe, supra note 2, at 4.");
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Changed");
    expect(last.needsNewSignOffs).toEqual([true]);
  });
});

test.describe("per-source sign-offs and proof carry-over", () => {
  test("a valid renumbered source stays unsigned-free while a sibling pointing to a different footnote asks for sign-offs", () => {
    const before = footnotes(`A. | ${DOE}.`, `B. | ${ROE}.`, `C. | ${MOSS}.`, "D. | See supra note 1; supra note 3.");
    // Source 0 validly renumbered 1->2; source 1 stayed at 3 (now ROE instead of MOSS).
    const sameNum = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, `B. | ${ROE}.`, `C. | ${MOSS}.`, "D. | See supra note 2; supra note 3.");
    expect(compare(before, sameNum, 1).footnotes.at(-1)!).toMatchObject({ change: { label: "Changed" }, needsNewSignOffs: [false, true] });
    // Source 0 validly renumbered 1->2; source 1 wrongly updated to 2 (duplicates source 0's target, so ambiguous -> cautious [true, true]).
    const dupTarget = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, `B. | ${ROE}.`, `C. | ${MOSS}.`, "D. | See supra note 2; supra note 2.");
    expect(compare(before, dupTarget, 1).footnotes.at(-1)!).toMatchObject({ change: { label: "Changed" }, needsNewSignOffs: [true, true] });
  });

  test("a valid renumbered source stays unsigned-free even when its sibling source was replaced with text sharing the old number", () => {
    const before = footnotes(`A. | ${DOE}.`, `B. | ${ROE}.`, "C. | See supra note 1; supra note 2.");
    const now = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, `B. | ${ROE}.`, `C. | See supra note 2; ${MOSS}.`);
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Changed");
    expect(last.needsNewSignOffs).toEqual([false, true]);
  });

  test("a renumbered cross-reference keeps proof and sign-offs in place, shows Previous BTL diff, and clears on round 3", () => {
    const draft1 = draftOf(`A. | ${DOE}.`, "B. | Doe, supra note 1, at 4.");
    const draft2 = draftOf("New. | Added 1 (1800).", `A. | ${DOE}.`, "B. | Doe, supra note 2, at 4.");
    const r1 = editRow(screenshots(signAll(createSubDoc({ draft: draft1 }).subDoc), 1), 1, prove(p(picture("rIdShot1", 1000, 1000))));
    const { subDoc: r2, warnings } = createSubDoc({ draft: draft2, previousSubDoc: r1 });
    expect(warnings).toEqual([]);
    const entry = readBack(r2, { hasSourcing: true }).find(({ heading }) => heading.startsWith("FN 3"))!;
    expect(entry.heading).toContain("Minor");
    expect(entry.fields["Previous BTL"]).toEqual(["Doe, supra note 1, at 4."]);
    expect(entry.sources).toHaveLength(1);
    expect(readPictures(r2)).toHaveLength(1);
    expect(entry.sources[0]!.proof.join(" ")).not.toContain(CHECK_PROOF);
    expect(entry.sources[0]!.proof.join(" ")).not.toContain(EDITED_PROOF);
    expect(entry.sources[0]!.fields).not.toHaveProperty(OLD_PART);
    expect(signOffSummary(r2, "FN 3")).toEqual([["1 CC Ana Lark: Oct 6, 2026", "1 QC Ana Lark: Oct 6, 2026"]]);
    expect(styledDiffs(r2)).toEqual([
      ["BTL", "ChangedReference:2"],
      ["Previous BTL", "PreviousText:1"],
    ]);
    // Round 3 with draft2 unchanged: becomes Unchanged with no Previous BTL.
    const { subDoc: r3 } = createSubDoc({ draft: draft2, previousSubDoc: r2 });
    const entry3 = readBack(r3, { hasSourcing: true }).find(({ heading }) => heading.startsWith("FN 3"))!;
    expect(entry3.heading).toContain("Unchanged");
    expect(entry3.fields["Previous BTL"]).toBeUndefined();
    expect(readPictures(r3)).toHaveLength(1);
  });

  test("a multi-source footnote with a POINTS_BACK phrase and a renumbered ref keeps its proof in place", () => {
    const draft1 = draftOf(`A. | ${DOE}.`, "B. | Doe, above, at 5; Roe, supra note 1, at 4.");
    const draft2 = draftOf("New. | Added 1 (1800).", `A. | ${DOE}.`, "B. | Doe, above, at 5; Roe, supra note 2, at 4.");
    const r1 = editRow(screenshots(signAll(createSubDoc({ draft: draft1 }).subDoc), 2), 1, prove(p(picture("rIdShot2", 1000, 1000))));
    const { subDoc: r2, warnings } = createSubDoc({ draft: draft2, previousSubDoc: r1 });
    expect(warnings).toEqual([]);
    const entry = readBack(r2, { hasSourcing: true }).find(({ heading }) => heading.startsWith("FN 3"))!;
    expect(entry.heading).toContain("Minor");
    expect(entry.sources.filter(({ fields }) => Object.keys(fields).some((k) => k.includes(OLD_PART)))).toEqual([]);
    expect(readPictures(r2)).toHaveLength(1);
    expect(signOffSummary(r2, "FN 3")).toEqual([["1 CC Ana Lark: Oct 6, 2026", "1 QC Ana Lark: Oct 6, 2026"]]);
  });

  test("a multi-source footnote where only one cross-reference points elsewhere asks for new sign-offs on that source only", () => {
    const draft1 = draftOf(`A. | ${DOE}.`, `B. | ${ROE}.`, `C. | ${MOSS}.`, "D. | See supra note 1; supra note 3.");
    const draft2 = draftOf("New. | Added 1 (1800).", `A. | ${DOE}.`, `B. | ${ROE}.`, `C. | ${MOSS}.`, "D. | See supra note 2; supra note 3.");
    const r1 = signAll(createSubDoc({ draft: draft1 }).subDoc);
    const { subDoc: r2 } = createSubDoc({ draft: draft2, previousSubDoc: r1 });
    expect(signOffSummary(r2, "FN 5")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ana Lark: Oct 6, 2026"],
      ["2 CC -", "2 QC -"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ana Lark: Oct 6, 2026"],
    ]);
    const rows = readBack(r2, { hasSourcing: true }).find(({ heading }) => heading.startsWith("FN 5"))!.sources;
    expect(Object.keys(rows[0]!.fields).some((k) => k.includes(OLD_PART))).toBe(false);
    expect(Object.keys(rows[2]!.fields).some((k) => k.includes(OLD_PART))).toBe(true);
    expect(readIndexTable(r2, "Needs attention this round").map(([who, job]) => `${who} ${job}`)).toEqual([
      "Unassigned CC",
      "Unassigned QC",
    ]);
  });

  test("Word automatic cross-references (NOTEREF and fldSimple) are Minor when updated and Changed when stale", () => {
    const draft1 = buildDraft({
      body: p(t("Target."), fn(1)) + p(t("Ref."), fn(2)),
      footnotes: {
        1: bookmark(10, "_RefTarget", `${DOE}.`),
        2: p(t("Doe, supra note "), noterefField("_RefTarget", "1"), t(", at 4.")),
      },
    });
    const makeDraft2 = (shown: string, simple = false) =>
      buildDraft({
        body: p(t("New."), fn(1)) + p(t("Target."), fn(2)) + p(t("Ref."), fn(3)),
        footnotes: {
          1: "Added 1 (1800).",
          2: bookmark(10, "_RefTarget", `${DOE}.`),
          3: p(
            t("Doe, supra note "),
            simple ? `<w:fldSimple w:instr=" NOTEREF _RefTarget \\h ">${t(shown)}</w:fldSimple>` : noterefField("_RefTarget", shown),
            t(", at 4."),
          ),
        },
      });
    const r1 = signAll(createSubDoc({ draft: draft1 }).subDoc);
    for (const simple of [false, true]) {
      const updated = createSubDoc({ draft: makeDraft2("2", simple), previousSubDoc: r1 }).subDoc;
      expect(readBack(updated).find(({ heading }) => heading.startsWith("FN 3"))!.heading, `simple=${simple}`).toContain("Minor");
      expect(signOffSummary(updated, "FN 3")).toEqual([["1 CC Ana Lark: Oct 6, 2026", "1 QC Ana Lark: Oct 6, 2026"]]);
      expect(readSubDoc(updated).record.footnotes.find(({ number }) => number === 3)!.change?.label).toBe("Minor");
    }
    // Stale cached display result ("1" instead of updated "2") is treated cautiously as Changed.
    const stale = createSubDoc({ draft: makeDraft2("1"), previousSubDoc: r1 }).subDoc;
    expect(readBack(stale).find(({ heading }) => heading.startsWith("FN 3"))!.heading).toContain("Changed");
    expect(signOffSummary(stale, "FN 3")).toEqual([["1 CC Ana Lark: Oct 6, 2026", "1 QC Ana Lark: Oct 6, 2026", "2 CC -", "2 QC -"]]);
  });
});

test.describe("attacker scenarios: cross-reference edge cases", () => {
  test("round 3 does not resurrect a removed oldPart row or warn on a Minor renumbered cross-reference", () => {
    const draft1 = draftOf(`A. | ${DOE}.`, "B. | Doe, supra note 1, at 4; Carl Moss, Wax 2 (1805).");
    const draft2 = draftOf(`A. | ${DOE}.`, "B. | Doe, supra note 1, at 4.");
    const draft3 = draftOf("New. | Added 1 (1800).", `A. | ${DOE}.`, "B. | Doe, supra note 2, at 4.");
    const r1 = editRow(screenshots(signAll(createSubDoc({ draft: draft1 }).subDoc), 3), 2, prove(p(picture("rIdShot3", 1000, 1000))));
    const r2 = createSubDoc({ draft: draft2, previousSubDoc: r1 });
    expect(r2.warnings).toEqual([]);
    const r3 = createSubDoc({ draft: draft3, previousSubDoc: r2.subDoc });
    expect(r3.warnings).toEqual([]);
    const entry = readBack(r3.subDoc, { hasSourcing: true }).find(({ heading }) => heading.startsWith("FN 3"))!;
    expect(entry.heading).toContain("Minor");
    const oldRow = entry.sources.find(({ fields }) => Object.keys(fields).some((k) => k.includes(OLD_PART)))!;
    expect(oldRow.proof.join(" ")).toContain(NOT_CITED);
  });

  test("deleting a sibling source while renumbering onto its old number keeps the surviving source unsigned-free", () => {
    const before = footnotes(`A. | ${DOE}.`, `B. | ${ROE}.`, "C. | Doe, supra note 1, at 4; Roe, supra note 2, at 5.");
    const now = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, `B. | ${ROE}.`, "C. | Doe, supra note 2, at 4.");
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Changed");
    expect(last.change.reason).not.toMatch(/Note 2/);
    expect(last.needsNewSignOffs).toEqual([false]);

    const before3 = footnotes(`A. | ${DOE}.`, `B. | ${ROE}.`, `C. | ${MOSS}.`, "D. | See supra note 1; supra note 2; supra note 3.");
    const now3 = footnotes("New. | Added 1 (1800).", `A. | ${DOE}.`, `B. | ${ROE}.`, `C. | ${MOSS}.`, "D. | See supra note 2; supra note 4.");
    const last3 = compare(before3, now3, 1).footnotes.at(-1)!;
    expect(last3.change.label).toBe("Changed");
    expect(last3.change.reason).not.toMatch(/Note 2/);
    expect(last3.needsNewSignOffs).toEqual([false, false]);
  });

  const moreShapes: [name: string, beforeRef: string, afterRef: string, isInfra?: boolean][] = [
    ["comma list followed by passim", "See supra notes 1, 2, and 3 passim.", "See supra notes 2, 3, and 4 passim."],
    ["comma list followed by in particular", "See supra notes 1, 2, and 3 in particular.", "See supra notes 2, 3, and 4 in particular."],
    ["comma list followed by on lamps", "See supra notes 1, 2, and 3 on lamps.", "See supra notes 2, 3, and 4 on lamps."],
    ["comma list followed by spaced em-dash", "See supra notes 1, 2, and 3 — all lamps.", "See supra notes 2, 3, and 4 — all lamps."],
    ["range with spaces around en-dash", "See supra notes 1 – 3.", "See supra notes 2 – 4."],
    ["singular note with range", "See supra note 1–3.", "See supra note 2–4."],
    ["all-caps SUPRA NOTE", "SUPRA NOTE 1.", "SUPRA NOTE 2."],
    ["all-caps SUPRA NOTES range", "SUPRA NOTES 1–3.", "SUPRA NOTES 2–4."],
    ["all-caps INFRA NOTE", "INFRA NOTE 6.", "INFRA NOTE 7.", true],
  ];
  const base = [
    `Lamps glow. | ${DOE}.`,
    `Oils burn. | ${ROE}.`,
    `Wax melts. | ${MOSS}.`,
    `Tar drips. | ${HALE}.`,
    `Brass shines. | ${REED}.`,
    `Iron rusts. | ${COLE}.`,
    `Posts lean. | ${FINN}.`,
  ];
  const added = "New point. | Added Source 1 (1800).";
  for (const [name, beforeRef, afterRef, isInfra] of moreShapes) {
    test(name, () => {
      const before = isInfra ? footnotes(`Ref line. | ${beforeRef}`, ...base) : footnotes(...base, `Ref line. | ${beforeRef}`);
      const now = isInfra ? footnotes(`Ref line. | ${afterRef}`, added, ...base) : footnotes(added, ...base, `Ref line. | ${afterRef}`);
      const entry = isInfra ? compare(before, now, 1).footnotes[0]! : compare(before, now, 1).footnotes.at(-1)!;
      expect(entry.change.label, `${name}: ${entry.change.reason}`).toBe("Minor");
      expect(entry.needsNewSignOffs).toEqual([false]);
    });
  }

  test("a trailing list item that findCrossReferences did not parse is still caught when it points to a different footnote (STD-1)", () => {
    const before = footnotes(
      `A. | ${DOE}.`,
      `B. | ${ROE}.`,
      `C. | ${MOSS}.`,
      `D. | ${HALE}.`,
      "Ref. | See supra notes 1, 2, and 4 discussing lamps.",
    );
    // Insert a new FN 1 AND a duplicate-text FN 4 (shifting old FN 4 to FN 6), so meanSame alone wouldn't catch the shifted trailing 4.
    const now = footnotes(
      "New. | Added 1 (1800).",
      `A. | ${DOE}.`,
      `B. | ${ROE}.`,
      `New dup. | ${HALE}.`,
      `C. | ${MOSS}.`,
      `D. | ${HALE}.`,
      "Ref. | See supra notes 2, 3, and 4 discussing lamps.",
    );
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Changed");
    expect(last.change.reason).toContain("Note 4");
    expect(last.needsNewSignOffs).toEqual([true]);

    // Same bug when a sibling source (split into its own row) validly renumbers onto the same number 4.
    const beforeSib = footnotes(
      `A. | ${DOE}.`,
      `B. | ${ROE}.`,
      `C. | ${MOSS}.`,
      `D. | ${HALE}.`,
      "Ref. | See supra notes 1, 2, and 4 discussing lamps; supra note 3.",
    );
    const nowSib = footnotes(
      "New. | Added 1 (1800).",
      `A. | ${DOE}.`,
      `B. | ${ROE}.`,
      `New dup. | ${HALE}.`,
      `C. | ${MOSS}.`,
      `D. | ${HALE}.`,
      "Ref. | See supra notes 2, 3, and 4 discussing lamps; supra note 5.",
    );
    beforeSib[4]!.sources = [
      { text: "See supra notes 1, 2, and 4 discussing lamps; ", formats: [] },
      { text: "supra note 3.", formats: [] },
    ];
    nowSib[6]!.sources = [
      { text: "See supra notes 2, 3, and 4 discussing lamps; ", formats: [] },
      { text: "supra note 5.", formats: [] },
    ];
    const lastSib = compare(beforeSib, nowSib, 1).footnotes.at(-1)!;
    expect(lastSib.change.label).toBe("Changed");
    expect(lastSib.change.reason).toContain("Note 4");
    expect(lastSib.needsNewSignOffs).toEqual([true, false]);
  });

  test("unlinkedMentionedFootnotes preserves interior numbers of unlinked and partially covered ranges (STD-2)", () => {
    const table: [text: string, expected: number[]][] = [
      ["See supra notes 1, 2—4–6.", [2, 3, 4, 5, 6]],
      ["See supra notes 1, 2, 3—5, 6–8.", [3, 4, 5, 6, 7, 8]],
      ["See supra notes 1, 2, 4—6.", [4, 5, 6]],
      ["See supra notes 1, 2, 4\u20156.", [4, 5, 6]],
      ["See supra notes 1, 2, 4–6a.", [4, 5, 6]],
      ["See supra notes 1, 2, 4–6.5.", [4, 5, 6]],
      ["See supra notes 1, 2, 4to6.", [4, 5, 6]],
      ["See supra notes 1, 2, 4through6.", [4, 5, 6]],
      ["See supra notes 1, 2, 112—15.", [112, 113, 114, 115]],
      ["See supra notes 1, 2, 3–5—7.", [5, 6, 7]],
      ["See supra notes 1, 2–3—5–7.", [3, 4, 5, 6, 7]],
      ["See supra notes 1, 2, and 4—6 discussing lamps.", [4, 5, 6]],
      ["See supra notes 1, 2, 4—6; supra note 5.", [4, 5, 6]],
      ["See supra note 1—3.", [1, 2, 3]],
      ["See supra note 1—1005.", []],
      ["See supra notes 12–14—3 of which were reversed.", [13]],
      ["See (nn 1, 2, 4—6).", [4, 5, 6]],
      ["See (nn 1, 2—4–6).", [2, 3, 4, 5, 6]],
      // Regression guards:
      ["See supra notes 1, 2, and 4–6 discussing lamps.", []],
      ["See supra note 2; fn. 1–3.", [1, 2, 3]],
      ["See supra notes 1, 2, and 4 discussing lamps.", [4]],
    ];
    for (const [text, expected] of table) {
      expect(unlinkedMentionedFootnotes(text), text).toEqual(expected);
    }

    const before = footnotes(
      `A. | ${DOE}.`,
      `B. | ${ROE}.`,
      `C. | ${MOSS}.`,
      `D. | ${HALE}.`,
      `E. | ${REED}.`,
      `F. | ${COLE}.`,
      "Summary of lamps and oils. | See supra notes 1, 2, 4—6.",
    );
    const now = footnotes(
      "New. | Added 1 (1800).",
      `A. | ${DOE}.`,
      `B. | ${ROE}.`,
      `D. | ${HALE}.`,
      `New dup. | ${REED}.`,
      `F. | ${COLE}.`,
      `E. | ${REED}.`,
      "Summary of lamps and oils. | See supra notes 2, 3, 4—6.",
    );
    const last = compare(before, now, 1).footnotes.at(-1)!;
    expect(last.change.label).toBe("Changed");
    expect(last.change.reason).toContain("Note 5");
    expect(last.needsNewSignOffs).toEqual([true]);
  });
});
