import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { compare } from "../src/comparer";
import { readDraft, type Footnote } from "../src/draft-reader";
import { createSubDoc } from "../src/create-sub-doc";
import { splitSources } from "../src/sources";
import { readSubDoc } from "../src/sub-doc-reader";
import type { AnswerKey } from "./known-answer/answer-key";
import { findLocalArticle, makeFullLengthPair } from "./known-answer/full-length";
import { linkedDraft } from "./fixtures/linked-draft";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editEntries, editPart } from "./support/edit-word";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";

const DOE = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
const SMITH = "Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999)";
const ROE = "Ruth Roe, Glass and Oil 88 (1850)";
const MOSS = "Carl Moss, Wax 7 (1805)";

/** A footnote as "sentence | BTL", or "ATL | full sentence | BTL". */
function footnotes(...all: string[]): Footnote[] {
  return all.map((one, i) => {
    const parts = one.split(" | ");
    const [atl, btl] = [parts[0]!.trim(), parts.at(-1)!];
    const fullSentence = parts.length === 3 ? parts[1]! : atl;
    return { number: i + 1, atl, fullSentence, btl, formats: { atl: [], fullSentence: [], btl: [] }, sources: splitSources({ text: btl, formats: [] }) };
  });
}

const draftOf = (...items: string[]) => {
  const parts = items.map((one) => one.split(" | "));
  const body = parts
    .map((part, i) => {
      const sentence = part.length === 3 ? part[1]! : part[0]!;
      if (part.length === 3 && i > 0 && parts[i - 1]!.length === 3 && parts[i - 1]![1] === sentence) return "";
      const followers = part.length === 3 ? parts.slice(i).filter((other, k) => k === 0 || (other.length === 3 && other[1] === sentence)) : [part];
      if (part.length === 3 && followers.length > 1) {
        return p(...followers.flatMap((one, k) => [t(one[0]!), fn(i + k + 1)]));
      }
      return p(t(part[0]!), fn(i + 1));
    })
    .join("");
  return buildDraft({ body, footnotes: Object.fromEntries(parts.map((part, i) => [i + 1, part.at(-1)!])) });
};

const round1 = (items: string[], cc = [{ person: "Ana Lark", footnotes: "1-20" }], qc = [{ person: "Ben Moss", footnotes: "1-20" }]) =>
  createSubDoc({ draft: draftOf(...items), cc, qc }).subDoc;

const next = (previousSubDoc: Uint8Array, ...items: string[]) => createSubDoc({ draft: draftOf(...items), previousSubDoc });

/** Signs every blank name/date placeholder, or only the selected sign-off row indices (0-based). */
const sign = (subDoc: Uint8Array, name: string, date: string, which?: Set<number>) =>
  editEntries(subDoc, (xml) => {
    let nth = -1;
    const lines = xml.split(/(?=<w:tr><w:tc><w:tcPr><w:tcW w:w="1008")/);
    return lines
      .map((line) => {
        if (!/<w:t xml:space="preserve">(?:CC|QC)<\/w:t>/.test(line.slice(0, 900))) return line;
        nth++;
        if (which && !which.has(nth)) return line;
        const [before, nameControl, ...rest] = line.split(/(?=<w:sdt>)/);
        const fill = (control: string, words: string) =>
          control.replace("<w:showingPlcHdr/>", "").replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t(words)}</w:sdtContent>`);
        let [dateControl, ...others] = rest;
        if (date) dateControl = fill(dateControl!, date).replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">');
        return [before, name ? fill(nameControl!, name) : nameControl, dateControl, ...others].join("");
      })
      .join("");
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

const signOffSummary = (subDoc: Uint8Array, headingPrefix: string, hasSourcing = false) =>
  readBack(subDoc, { hasSourcing })
    .find(({ heading }) => heading.startsWith(headingPrefix))!
    .sources.map((source) =>
      source.signOffs.map(({ round, job, who, date }) => `${round} ${job} ${who === NOBODY ? "-" : who}${date === "[pick a date]" ? "" : `: ${date}`}`),
    );

test.describe("draft hyperlinks", () => {
  const a = "https://example.org/A?x=1&y=2";
  const b = "https://example.org/B";
  const signed = (draft: Uint8Array) => signAll(createSubDoc({ draft }).subDoc);
  const history = ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ana Lark: Oct 6, 2026"];
  const again = [...history, "2 CC -", "2 QC -"];
  const proof = (draft: Uint8Array) => {
    let i = 0;
    return editEntries(signed(draft), (xml) => xml.replaceAll("No proof yet. Paste the screenshot over this line.", () => `PROOF-${++i}`));
  };
  const rows = (subDoc: Uint8Array) => readBack(subDoc, { hasSourcing: true })[0]!.sources.map((row) => row.proof.join(" "));
  test("BTL replacement keeps prior proof and history separately, with fresh checks only where needed", () => {
    const previousSubDoc = proof(linkedDraft("", [a, b]));
    const url = "https://example.org/C";
    const { subDoc } = createSubDoc({ previousSubDoc, draft: linkedDraft("", [url, b]) });
    const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
    expect(heading).toContain("Changed");
    expect(heading).toContain(a);
    expect(heading).toContain(url);
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), "PROOF-2", expect.stringMatching(/Someone has to place this.*PROOF-1/)]);
    expect(signOffSummary(subDoc, "FN 1", true)).toEqual([["2 CC -", "2 QC -"], history, history]);
  });
  test("proof follows identical sources when URLs swap, even with different relationship IDs", () => {
    const previousSubDoc = proof(linkedDraft("", [a, b]));
    const { subDoc } = createSubDoc({ previousSubDoc, draft: linkedDraft("", [b, a], "other") });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).toContain("Changed");
    expect(rows(subDoc)).toEqual(["PROOF-2", "PROOF-1"]);
    expect(signOffSummary(subDoc, "FN 1", true)).toEqual([history, history]);
  });
  test("an older sub doc warns once and records the baseline without rechecking", () => {
    const draft = linkedDraft(a, [b]);
    const previousSubDoc = editPart(proof(draft), "customXml/item1.xml", (xml) => xml.replace(/"links":\{.*?\]\},/, ""));
    const upgraded = createSubDoc({ draft, previousSubDoc });
    expect(upgraded.warnings.filter((warning) => warning.includes("link destinations"))).toHaveLength(1);
    expect(readBack(upgraded.subDoc, { hasSourcing: true })[0]!.heading).toContain("Unchanged");
    expect(rows(upgraded.subDoc)).toEqual(["PROOF-1"]);
    expect(signOffSummary(upgraded.subDoc, "FN 1", true)).toEqual([history]);
    const next = createSubDoc({ draft: linkedDraft(a, [a]), previousSubDoc: upgraded.subDoc });
    expect(next.warnings.join(" ")).not.toContain("link destinations");
    expect(readBack(next.subDoc, { hasSourcing: true })[0]!.heading).toContain("Changed");
    expect(signOffSummary(next.subDoc, "FN 1", true)).toEqual([["3 CC -", "3 QC -"], history]);
  });
  for (const [what, before, now] of [["added", "", a], ["removed", a, ""], ["stable", a, a]] as const) {
    for (const field of ["ATL", "BTL"]) {
      test(`${field} link ${what} with new relationship IDs`, () => {
        const draft = (url: string, prefix: string) => field === "ATL" ? linkedDraft(url, [b], prefix) : linkedDraft(b, [url], prefix);
        const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(before, "first")), draft: draft(now, "next") });
        const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
        if (what === "stable") {
          expect(heading).toContain("Unchanged");
          expect(rows(subDoc)).toEqual(["PROOF-1"]);
          expect(signOffSummary(subDoc, "FN 1", true)).toEqual([history]);
        } else {
          expect(heading).toContain("Changed");
          expect(heading).toContain(`link ${what}: ${a}`);
          expect(signOffSummary(subDoc, "FN 1", true)).toEqual(field === "ATL" ? [again] : [["2 CC -", "2 QC -"], history]);
        }
      });
    }
  }
  test("replacing an ATL link separates old proof for every supporting source", () => {
    const { subDoc } = createSubDoc({ previousSubDoc: proof(linkedDraft(a, ["", ""])), draft: linkedDraft(b, ["", ""]) });
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1"), expect.stringContaining("PROOF-2")]);
  });
  test("Id. and supra referring to a changed URL need fresh checks", () => {
    const draft = (url: string) => {
      const body = editPart(linkedDraft("", [url]), "word/document.xml", (xml) => xml.replace("</w:body>", p(t("Wicks burn."), fn(2)) + p(t("Wax melts."), fn(3)) + "</w:body>"));
      return editPart(body, "word/footnotes.xml", (xml) => xml.replace("</w:footnotes>", '<w:footnote w:id="2">' + p(t("Id.")) + '</w:footnote><w:footnote w:id="3">' + p(t("See supra note 1.")) + "</w:footnote></w:footnotes>"));
    };
    const { subDoc } = createSubDoc({ previousSubDoc: signed(draft(a)), draft: draft(b) });
    expect(signOffSummary(subDoc, "FN 2", true)).toEqual([again]);
    expect(signOffSummary(subDoc, "FN 3", true)).toEqual([again]);
  });
  test("combining footnotes still separates proof when a destination changes", () => {
    const draft = (url: string, combined: boolean) => {
      const base = linkedDraft("", [url]);
      const body = combined ? base : editPart(base, "word/document.xml", (xml) => xml.replace(fn(1), fn(1) + fn(2)));
      return editPart(body, "word/footnotes.xml", (xml) => combined
        ? xml.replace(t("."), t("; Wick Act § 6."))
        : xml.replace("</w:footnotes>", '<w:footnote w:id="2">' + p(t("Wick Act § 6.")) + "</w:footnote></w:footnotes>"));
    };
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(a, false)), draft: draft(b, true) });
    const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
    expect(heading).toContain("Combined from");
    expect(heading).toContain(a);
    expect(heading).toContain(b);
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), "PROOF-2", expect.stringContaining("PROOF-1")]);
  });
  for (const complex of [true, false]) {
    test(`Word HYPERLINK fields with stable visible results, complex=${complex}`, () => {
      const draft = (url: string) => {
        const field = complex
          ? '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> HYPER</w:instrText></w:r>' +
            `<w:r><w:instrText>LINK "${url}" </w:instrText><w:fldChar w:fldCharType="separate"/></w:r>` +
            t("Lamp Register") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
          : `<w:fldSimple w:instr=' HYPERLINK "${url}" '>${t("Lamp Register")}</w:fldSimple>`;
        return buildDraft({ body: p(t("Lights glow."), fn(1)), footnotes: { 1: p(t("See "), field, t(".")) } });
      };
      const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(b)), draft: draft(b + "#part") });
      expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).toContain(`link changed from ${b} to ${b}#part`);
      expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1")]);
    });
  }
  test("adding the first of two links identifies only the new destination", () => {
    const draft = (linked: boolean) => {
      const see = linked ? `<w:fldSimple w:instr=' HYPERLINK "${b}" '>${t("See")}</w:fldSimple>` : t("See");
      return editPart(linkedDraft("", [a]), "word/footnotes.xml", (xml) => xml.replace("<w:hyperlink", see + t(" ") + "<w:hyperlink"));
    };
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(false)), draft: draft(true) });
    const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
    expect(heading).toContain(`link added: ${b}`);
    expect(heading).not.toContain(a);
  });
  test("adding and removing a linked source reports its URL and leaves the other proof in place", () => {
    const draft = editPart(linkedDraft("", [a, b]), "word/footnotes.xml", (xml) => xml.replaceAll("Lamp Act § 5", (word, at: number) => at > xml.indexOf(word) ? "Candle Act § 12" : word));
    const single = linkedDraft("", [a]);
    const added = createSubDoc({ previousSubDoc: proof(single), draft });
    const removed = createSubDoc({ previousSubDoc: proof(draft), draft: single });
    for (const [result, action] of [[added, "added"], [removed, "removed"]] as const) {
      expect(readBack(result.subDoc, { hasSourcing: true })[0]!.heading).toContain(`link ${action}: ${b}`);
      expect(rows(result.subDoc)[0]).toBe("PROOF-1");
      expect(signOffSummary(result.subDoc, "FN 1", true)[0]).toEqual(history);
    }
  });
  test("moving the same link to different words removes it from the original passage", () => {
    const draft = (first: boolean) => editPart(linkedDraft("", [a]), "word/footnotes.xml", (xml) => xml.replace(/<w:hyperlink.*?<\/w:hyperlink>/, (link) => {
      const words = link.replace("Lamp Act § 5", first ? "Statute" : "Regulations");
      return first ? words + t(" and Regulations") : t("Statute and ") + words;
    }));
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(true)), draft: draft(false) });
    const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
    expect(heading).toContain("Changed");
    expect(heading).toContain(a);
    expect(signOffSummary(subDoc, "FN 1", true)).toEqual([["2 CC -", "2 QC -"], history]);
  });
  test("returning footnote with a different URL leaves the archived proof separate", () => {
    const draft = (url: string) => {
      const body = editPart(linkedDraft("", [url]), "word/document.xml", (xml) => xml.replace("</w:body>", p(t("Wax melts."), fn(2)) + "</w:body>"));
      return editPart(body, "word/footnotes.xml", (xml) => xml.replace("</w:footnotes>", '<w:footnote w:id="2">' + p(t("Wax Act § 12.")) + "</w:footnote></w:footnotes>"));
    };
    const deleted = next(proof(draft(a)), "Wax melts. | Wax Act § 12.");
    const { subDoc } = createSubDoc({ previousSubDoc: deleted.subDoc, draft: draft(b) });
    const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
    expect(heading).toContain("Returned");
    expect(heading).toContain(a);
    expect(heading).toContain(b);
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1")]);
  });
  test("combining notes with a replacement ATL URL keeps both proofs separate", () => {
    const draft = (url: string, combined: boolean) => {
      const base = linkedDraft(url, [""]);
      const body = combined ? base : editPart(base, "word/document.xml", (xml) => xml.replace(fn(1), fn(1) + fn(2)));
      return editPart(body, "word/footnotes.xml", (xml) => combined
        ? xml.replace(t("."), t("; Wick Act § 6."))
        : xml.replace("</w:footnotes>", '<w:footnote w:id="2">' + p(t("Wick Act § 6.")) + "</w:footnote></w:footnotes>"));
    };
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(a, false)), draft: draft(b, true) });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).toContain("Combined from");
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1"), expect.stringContaining("PROOF-2")]);
  });
  test("adding a second ATL link requests checks without displacing prior proof", () => {
    const draft = (add: boolean) => editPart(linkedDraft(a, [""]), "word/document.xml", (xml) => xml.replace(t("."), (add
      ? `<w:fldSimple w:instr=' HYPERLINK "${b}" '>${t(" brightly")}</w:fldSimple>` : t(" brightly")) + t(".")));
    const { subDoc, warnings } = createSubDoc({ previousSubDoc: proof(draft(false)), draft: draft(true) });
    expect(rows(subDoc)).toEqual(["PROOF-1"]);
    expect(signOffSummary(subDoc, "FN 1", true)).toEqual([again]);
    expect(warnings).toEqual([]);
  });
  test("new links on either side leave the original destinations alone", () => {
    const draft = (all: boolean) => {
      const parts = ["X", "A", "B", "C", "Y"].flatMap((name, i) => [
        all || (i > 0 && i < 4) ? `<w:fldSimple w:instr=' HYPERLINK "https://example.org/${name}" '>${t(name)}</w:fldSimple>` : t(name), t(" "),
      ]);
      return buildDraft({ body: p(t("Lights glow."), fn(1)), footnotes: { 1: p(...parts, t("Act.")) } });
    };
    const { subDoc } = createSubDoc({ previousSubDoc: signed(draft(false)), draft: draft(true) });
    const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
    expect(heading).toContain("link added: https://example.org/X");
    expect(heading).toContain("link added: https://example.org/Y");
    expect(heading).not.toMatch(/example\.org\/[ABC]/);
  });
  test("swapping linked duplicates while adding another keeps the matching proof", () => {
    const { subDoc } = createSubDoc({ previousSubDoc: proof(linkedDraft("", [a, b])), draft: linkedDraft("", [b, a, "https://example.org/C"]) });
    expect(rows(subDoc)).toEqual(["PROOF-2", "PROOF-1", expect.not.stringContaining("PROOF-")]);
    expect(signOffSummary(subDoc, "FN 1", true)).toEqual([history, history, ["2 CC -", "2 QC -"]]);
  });
  test("Id. within a footnote depends on the preceding source's destination", () => {
    const draft = (url: string) => editPart(linkedDraft("", [url]), "word/footnotes.xml", (xml) => xml.replace(t("."), t("; Id. § 6; Wick Act § 4.")));
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(a)), draft: draft(b) });
    expect(signOffSummary(subDoc, "FN 1", true)).toEqual([["2 CC -", "2 QC -"], ["2 CC -", "2 QC -"], history, history, history]);
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.not.stringContaining("PROOF-"), "PROOF-3", expect.stringContaining("PROOF-1"), expect.stringContaining("PROOF-2")]);
  });
  test("a named supra requests checks only for the source whose URL changed", () => {
    const draft = (url: string) => {
      const body = editPart(linkedDraft("", [url]), "word/document.xml", (xml) => xml.replace("</w:body>", p(t("Wax melts."), fn(2)) + p(t("Wicks burn."), fn(3)) + "</w:body>"));
      return editPart(body, "word/footnotes.xml", (xml) => xml.replace("Lamp Act § 5", "Brook, Lamps 5 (1802)").replace(t("."), t("; Birch, Wick 7 (1803)."))
        .replace("</w:footnotes>", '<w:footnote w:id="2">' + p(t("Birch, supra note 1.")) + '</w:footnote><w:footnote w:id="3">' + p(t("Brook, supra note 1.")) + "</w:footnote></w:footnotes>"));
    };
    const { subDoc } = createSubDoc({ previousSubDoc: signed(draft(a)), draft: draft(b) });
    expect(signOffSummary(subDoc, "FN 2", true)).toEqual([history]);
    expect(signOffSummary(subDoc, "FN 3", true)).toEqual([again]);
  });
  test("proof follows URLs when two otherwise identical footnotes trade places", () => {
    const draft = (first: string, second: string) => {
      const body = editPart(linkedDraft("", [first, second]), "word/document.xml", (xml) => xml.replace("</w:body>", p(t("Lights glow."), fn(2)) + "</w:body>"));
      return editPart(body, "word/footnotes.xml", (xml) => xml.replace(t("; "), t(".") + '</w:p></w:footnote><w:footnote w:id="2"><w:p>'));
    };
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(a, b)), draft: draft(b, a) });
    const entries = readBack(subDoc, { hasSourcing: true });
    expect(entries.map((one) => one.sources.map((row) => row.proof.join(" ")))).toEqual([["PROOF-2"], ["PROOF-1"]]);
    expect(entries.map((one) => one.heading.split("   ")[1])).toEqual(["Renumbered", "Renumbered"]);
  });
  test("Word bookmark hyperlinks in ordinary links and fields are compared by target", () => {
    const draft = (name: string, field: boolean) => buildDraft({
      body: p(t("Lights glow."), fn(1)),
      footnotes: { 1: p(field ? `<w:fldSimple w:instr=' HYPERLINK \\l "${name}" '>${t("Appendix")}</w:fldSimple>` : `<w:hyperlink w:anchor="${name}">${t("Appendix")}</w:hyperlink>`, t(".")) },
    });
    for (const field of [false, true]) {
      const { subDoc } = createSubDoc({ previousSubDoc: proof(draft("A", field)), draft: draft("B", field) });
      expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).toContain("link changed from #A to #B");
      expect(signOffSummary(subDoc, "FN 1", true)).toEqual([["2 CC -", "2 QC -"], history]);
    }
  });
  for (const [name, urls, expected, separate] of [
    ["swap", ["", "B", "A"], ["changed from A to B", "changed from B to A"], true],
    ["swap plus addition", ["X", "B", "A"], ["added: X", "changed from A to B", "changed from B to A"], true],
    ["add and remove on different words", ["X", "A", ""], ["added: X", "removed: B"], false],
    ["replacement and an added copy", ["A", "B", "B"], ["added: A", "changed from A to B"], true],
  ] as const) {
    for (const first of ["Tiny", "Small"]) test(`ATL starts with ${first}, ${name}`, () => {
      const url = (part: string) => "https://example.org/" + part;
      const draft = (links: readonly string[], opening = "Tiny") => {
        const body = [opening, "lamps", "glow"].flatMap((word, i) => [
          links[i] ? `<w:fldSimple w:instr=' HYPERLINK "${url(links[i]!)}" '>${t(word)}</w:fldSimple>` : t(word), t(i === 2 ? "." : " "),
        ]);
        return buildDraft({ body: p(...body, fn(1)), footnotes: { 1: "Lamp Act § 5." } });
      };
      const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(["", "A", "B"])), draft: draft(urls, first) });
      const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
      const reported = heading.replaceAll(url(""), "").split("ATL link ").slice(1).map((part) => part.split(". ")[0]);
      expect(reported.sort()).toEqual([...expected].sort());
      expect(signOffSummary(subDoc, "FN 1", true)).toEqual(separate ? [["2 CC -", "2 QC -"], history] : [again]);
      expect(rows(subDoc).at(-1)).toContain("PROOF-1");
    });
  }
  const referringDraft = (first: string, second: string, changed: boolean, cited: number) => {
    const link = (text: string, url: string) => `<w:fldSimple w:instr=' HYPERLINK "https://example.org/${url}" '>${t(text)}</w:fldSimple>`;
    const note = (name: string) => p(link("Brook, Lamps 5 (1802)", name), t("; "), link("Birch, Wick 7 (1803)", name === "B" && changed ? "E" : "D"), t("."));
    return buildDraft({
      body: p(t(first + " lamps glow."), fn(1)) + p(t(second + " lamps glow."), fn(2)) + p(t("Wax melts."), fn(3)),
      footnotes: { 1: note(first), 2: note(second), 3: `Brook, supra note ${cited}.` },
    });
  };
  for (const [name, current, unchanged] of [
    ["reference retargeted", referringDraft("A", "B", true, 2), false],
    ["target renumbered away", referringDraft("B", "A", true, 1), false],
    ["reference follows renumbering", referringDraft("B", "A", true, 2), true],
  ] as const) {
    test(`named supra with same citation words but different destinations, ${name}`, () => {
      const { subDoc } = createSubDoc({ previousSubDoc: signed(referringDraft("A", "B", false, 1)), draft: current });
      expect(signOffSummary(subDoc, "FN 3", true)).toEqual([unchanged ? history : again]);
    });
  }
  test("named supra ignores another linked citation added to the target", () => {
    const draft = (add: boolean) => buildDraft({
      body: p(t("Lamps glow."), fn(1)) + p(t("Wax melts."), fn(2)),
      footnotes: {
        1: p(t("Brook, Lamps 5 (1802)"), add ? t("; ") + `<w:fldSimple w:instr=' HYPERLINK "${b}" '>${t("Birch, Wick 7 (1803)")}</w:fldSimple>` : "", t(".")),
        2: "Brook, supra note 1.",
      },
    });
    const { subDoc } = createSubDoc({ previousSubDoc: signed(draft(false)), draft: draft(true) });
    expect(signOffSummary(subDoc, "FN 2", true)).toEqual([history]);
  });
  test("moving a URL off the named citation prompts checks on its supra", () => {
    const draft = (moved: boolean) => {
      const link = (text: string) => `<w:fldSimple w:instr=' HYPERLINK "${b}" '>${t(text)}</w:fldSimple>`;
      return buildDraft({
        body: p(t("Lamps glow."), fn(1)) + p(t("Wax melts."), fn(2)),
        footnotes: {
          1: p((moved ? t : link)("Brook, Lamps 5 (1802)"), t("; "), (moved ? link : t)("Birch, Wick 7 (1803)"), t(".")),
          2: "Brook, supra note 1.",
        },
      });
    };
    const { subDoc } = createSubDoc({ previousSubDoc: signed(draft(false)), draft: draft(true) });
    expect(signOffSummary(subDoc, "FN 2", true)).toEqual([again]);
  });
  test("moving an existing URL onto a newly added source affects the originally named source", () => {
    const draft = (moved: boolean) => {
      const link = (text: string) => `<w:fldSimple w:instr=' HYPERLINK "${b}" '>${t(text)}</w:fldSimple>`;
      return buildDraft({
        body: p(t("Lamps glow."), fn(1)) + p(t("Wax melts."), fn(2)),
        footnotes: {
          1: p((moved ? t : link)("Brook, Lamps 5 (1802)"), moved ? t("; ") + link("Birch, Wick 7 (1803)") : "", t(".")),
          2: "Brook, supra note 1.",
        },
      });
    };
    const { subDoc } = createSubDoc({ previousSubDoc: signed(draft(false)), draft: draft(true) });
    expect(signOffSummary(subDoc, "FN 2", true)).toEqual([again]);
  });
  test("editing an unlinked word leaves links on repeated words alone", () => {
    const draft = (word: string) => buildDraft({
      body: p(t(word + " "), '<w:fldSimple w:instr=\' HYPERLINK "https://example.org/A" \'>' + t("lamps") + "</w:fldSimple>",
        t(" glow near big "), '<w:fldSimple w:instr=\' HYPERLINK "https://example.org/B" \'>' + t("lamps") + "</w:fldSimple>", t("."), fn(1)),
      footnotes: { 1: "Lamp Act § 5." },
    });
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft("Tiny")), draft: draft("Small") });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).not.toContain("link");
    expect(rows(subDoc)).toEqual(["PROOF-1"]);
  });
  test("a replacement on the whole ATL separates proof even when the words change", () => {
    const draft = (word: string, url: string) => buildDraft({
      body: p(`<w:fldSimple w:instr=' HYPERLINK "${url}" '>${t(word + " lamps glow.")}</w:fldSimple>`, fn(1)),
      footnotes: { 1: "Lamp Act § 5." },
    });
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft("Tiny", b)), draft: draft("Small", b + "#proof") });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).toContain(`link changed from ${b} to ${b}#proof`);
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1")]);
  });
  test("a link on the whole ATL stays the same passage when wording is appended", () => {
    const draft = (text: string, url: string) => buildDraft({
      body: p(`<w:fldSimple w:instr=' HYPERLINK "${url}" '>${t(text)}</w:fldSimple>`, fn(1)),
      footnotes: { 1: "Lamp Act § 5." },
    });
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft("Tiny lamps glow", b)), draft: draft("Tiny lamps glow now.", b + "#proof") });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).toContain(`link changed from ${b} to ${b}#proof`);
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1")]);
  });
  test("two unrelated edits around repeated linked words preserve their URLs", () => {
    const draft = (first: string, last: string) => buildDraft({
      body: p(t(first + " "), '<w:fldSimple w:instr=\' HYPERLINK "https://example.org/A" \'>' + t("lamps") + "</w:fldSimple>",
        t(" glow near big "), '<w:fldSimple w:instr=\' HYPERLINK "https://example.org/B" \'>' + t("lamps") + "</w:fldSimple>", t(" " + last + "."), fn(1)),
      footnotes: { 1: "Lamp Act § 5." },
    });
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft("Tiny", "today")), draft: draft("Small", "tomorrow") });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).not.toContain("link");
    expect(rows(subDoc)).toEqual(["PROOF-1"]);
  });
  test("a replacement with an edited link label and a second wording edit still separates proof", () => {
    const draft = (name: string, url: string, tail: string) => buildDraft({
      body: p(`<w:fldSimple w:instr=' HYPERLINK "${url}" '>${t(name)}</w:fldSimple>`, t(tail), fn(1)),
      footnotes: { 1: "Lamp Act § 5." },
    });
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft("Tiny lamps", b, " glow.")), draft: draft("Small lamps", b + "#proof", " glow brightly.") });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).toContain(`link changed from ${b} to ${b}#proof`);
    expect(rows(subDoc)).toEqual([expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1")]);
  });
  test("unlinked repetitions inserted between two links do not disturb their destinations", () => {
    const draft = (edited: boolean) => buildDraft({
      body: p(t(edited ? "Small " : "Tiny "), '<w:fldSimple w:instr=\' HYPERLINK "https://example.org/A" \'>' + t("lamps") + "</w:fldSimple>",
        t(edited ? " glow near lamps and big " : " glow near big "), '<w:fldSimple w:instr=\' HYPERLINK "https://example.org/B" \'>' + t("lamps") + "</w:fldSimple>", t(edited ? " today." : "."), fn(1)),
      footnotes: { 1: "Lamp Act § 5." },
    });
    const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(false)), draft: draft(true) });
    expect(readBack(subDoc, { hasSourcing: true })[0]!.heading).not.toContain("link");
    expect(rows(subDoc)).toEqual(["PROOF-1"]);
  });
  for (const change of [false, true]) {
    test(`moving an intact linked phrase across a sentence, destination changed = ${change}`, () => {
      const draft = (moved: boolean) => {
        const url = moved && change ? b + "#proof" : b;
        const lamps = `<w:fldSimple w:instr=' HYPERLINK "${url}" '>${t("lamps")}</w:fldSimple>`;
        const body = moved ? p(t("Despite wind from the hills, tiny "), lamps, t(" glow."), fn(1)) : p(t("Tiny "), lamps, t(", despite wind from the hills, glow."), fn(1));
        return buildDraft({ body, footnotes: { 1: "Lamp Act § 5." } });
      };
      const { subDoc } = createSubDoc({ previousSubDoc: proof(draft(false)), draft: draft(true) });
      const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
      if (change) expect(heading).toContain(`link changed from ${b} to ${b}#proof`);
      else expect(heading).not.toContain("link");
      expect(rows(subDoc)).toEqual(change ? [expect.not.stringContaining("PROOF-"), expect.stringContaining("PROOF-1")] : ["PROOF-1"]);
    });
  }
  test("ATL destination changes require checks on all sources", () => {
    const previousSubDoc = signed(linkedDraft(a, ["", ""]));
    const { subDoc } = createSubDoc({ previousSubDoc, draft: linkedDraft(b, ["", ""]) });
    const { heading } = readBack(subDoc, { hasSourcing: true })[0]!;
    expect(heading).toContain("Changed");
    expect(heading).toContain(a);
    expect(heading).toContain(b);
    expect(signOffSummary(subDoc, "FN 1", true)).toEqual([again, again]);
  });
});

test.describe("editing the time before a footnote", () => {
  for (const [text, separateSentence] of [
    ["We met at 4 p.m. Congress acted.", "Congress acted."],
    ["We met at 4 in D.C. Congress acted.", "Congress acted."],
    ["We met at 4 o'clock. Congress acted.", "Congress acted."],
    ["They left at 4 a.m. Congress voted.", "Congress voted."],
    ["  We met at 4 p.m. Congress acted.", "Congress acted."],
    ["It ended. We met at 4 in D.C. Congress acted.", "Congress acted."],
    ["After lunch, we met at 4 p.m. Congress acted.", "Congress acted."],
    ["The board met at 4 p.m. Congress acted.", "Congress acted."],
    ["We met at 4 p.m. Congress approved the bill.", "Congress approved the bill."],
    ["We met at 4 p.m. Judge Wick ruled.", "Judge Wick ruled."],
    ["We met at 4 p.m. Congress voted—unanimously.", "Congress voted—unanimously."],
    ["We met at 4 in D.C. Congress voted—unanimously.", "Congress voted—unanimously."],
    ["We met yesterday at 4 p.m. Congress acted.", "Congress acted."],
    ["We met at 4 in D.C. Congress acted", "Congress acted"],
    ["We met at 4 p.m. Congress did not act.", "Congress did not act."],
    ["When we met at 4 p.m. Congress acted.", null],
    ["At 4 p.m. Congress acted.", null],
    ["At 4 in D.C. Congress acted.", null],
    ["We met at 4 p.m. (Congress acted earlier) to vote.", null],
    ["We met at 4 p.m. Eastern time.", null],
    ["We met at 4 in D.C. Circuit chambers.", null],
    ["We met at 4 in D.C. Code training.", null],
    ["We met at 4 in D.C. App. chambers.", null],
    ["We met at 4 in D.C. Congress Hall.", null],
  ] as const) {
    test(text, () => {
      const item = (words: string) => `${words} | Lamp Act § 5.`;
      const expected = separateSentence ?? text;
      expect.soft(readDraft(draftOf(item(text))).footnotes[0]).toMatchObject({ atl: expected, fullSentence: expected });

      const first = signAll(round1([item(text)]));
      const { subDoc } = next(first, item(text.replace("4", "5")));
      const entry = readBack(subDoc, { hasSourcing: true })[0]!;
      expect.soft(entry.heading).toMatch(separateSentence ? /\bUnchanged\b/ : /\bChanged\b/);
      const history = ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"];
      expect(signOffSummary(subDoc, "FN 1", true)).toEqual([separateSentence ? history : [...history, "2 CC -", "2 QC -"]]);
    });
  }
});

test.describe("the comparer decides which sources need new sign-offs", () => {
  test("new footnotes need new sign-offs on every source", () => {
    const now = footnotes(`Lamps glow. | See ${DOE}; ${SMITH}.`);
    const result = compare([], now, 1);
    expect(result.footnotes[0]!.change.label).toBe("New");
    expect(result.footnotes[0]!.needsNewSignOffs).toEqual([true, true]);
  });

  test("a change to the ATL or another part of the full sentence needs them on every source", () => {
    const before = footnotes(
      `Lamps glow, | Lamps glow, and oils burn. | See ${DOE}; ${SMITH}.`,
      `and oils burn. | Lamps glow, and oils burn. | See ${MOSS}; ${ROE}.`,
    );
    const atlChanged = footnotes(
      `Lamps glow, and | Lamps glow, and oils burn. | See ${DOE}; ${SMITH}.`,
      `oils burn. | Lamps glow, and oils burn. | See ${MOSS}; ${ROE}.`,
    );
    expect(compare(before, atlChanged, 1).footnotes.map((f) => f.needsNewSignOffs)).toEqual([
      [true, true],
      [true, true],
    ]);

    const sentenceChanged = footnotes(
      `Lamps glow, | Lamps glow, and most oils burn. | See ${DOE}; ${SMITH}.`,
      `and most oils burn. | Lamps glow, and most oils burn. | See ${MOSS}; ${ROE}.`,
    );
    expect(compare(before, sentenceChanged, 1).footnotes.map((f) => f.needsNewSignOffs)).toEqual([
      [true, true],
      [true, true],
    ]);
  });

  test("a source that was added, changed, or whose cross-reference points elsewhere needs them on that source only", () => {
    const before = footnotes(
      `Oils burn. | ${ROE}.`,
      `Lamps glow. | See ${DOE}; ${SMITH}.`,
      `Wax melts. | See ${MOSS}; Doe, supra note 1, at 4.`,
    );
    // Page changed on source 2 only in FN 2; signal changed on source 1 only in FN 3? No, FN 1 replaced so note 1 points elsewhere in FN 3.
    const now = footnotes(
      `Oils burn. | ${ROE.replace("88", "91")}.`,
      `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`,
      `Wax melts. | See ${MOSS}; Doe, supra note 1, at 4.`,
    );
    expect(compare(before, now, 1).footnotes.map((f) => f.needsNewSignOffs)).toEqual([
      [true],
      [false, true],
      [false, true],
    ]);

    const added = footnotes(
      `Oils burn. | ${ROE}.`,
      `Lamps glow. | See ${DOE}; ${MOSS}; ${SMITH}.`,
      `Wax melts. | See ${MOSS}; Doe, supra note 1, at 4.`,
    );
    expect(compare(before, added, 1).footnotes[1]!.needsNewSignOffs).toEqual([false, true, false]);
  });

  test("a footnote with a placeholder in one source only asks for new sign-offs on that source", () => {
    const before = footnotes(`Lamps glow. | See ${DOE}; ${SMITH} [symbol].`);
    expect(before[0]!.sources).toHaveLength(2);
    expect(compare(before, structuredClone(before), 1).footnotes[0]!.needsNewSignOffs).toEqual([false, true]);
  });

  test("an Id. after a source with a placeholder in the same footnote asks for new sign-offs too", () => {
    const before = footnotes(`Lamps glow. | See ${DOE} [symbol]; Id. at 10.`);
    expect(before[0]!.sources).toHaveLength(2);
    expect(compare(before, structuredClone(before), 1).footnotes[0]!.needsNewSignOffs).toEqual([true, true]);
    const reset = footnotes(`Lamps glow. | See ${DOE} [symbol]; ${SMITH}; Id. at 10.`);
    expect(compare(reset, structuredClone(reset), 1).footnotes[0]!.needsNewSignOffs).toEqual([true, false, false]);
  });

  test("a cross-reference in the full sentence asks for new sign-offs on every source", () => {
    const before = footnotes(`Oils burn. | ${ROE}.`, `Lamps glow, as note 1 explains. | See ${DOE}; ${SMITH}.`);
    const now = footnotes(`Oils burn. | ${MOSS}.`, `Lamps glow, as note 1 explains. | See ${DOE}; ${SMITH}.`);
    expect(compare(before, now, 1).footnotes[1]!.needsNewSignOffs).toEqual([true, true]);
  });

  test("Minor, Renumbered, and Unchanged footnotes ask for none", () => {
    const before = footnotes(`Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`);
    const now = footnotes(`Wax melts. | ${MOSS}.`, `Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`);
    now[1]!.formats.btl = [{ start: 4, end: 12, format: { italic: true } }];
    expect(compare(before, now, 1).footnotes.map((f) => [f.change.label, f.needsNewSignOffs])).toEqual([
      ["New", [true]],
      ["Minor", [false, false]],
      ["Renumbered", [false]],
    ]);
    expect(compare(now, structuredClone(now), 2).footnotes.map((f) => [f.change.label, f.needsNewSignOffs])).toEqual([
      ["Unchanged", [false]],
      ["Unchanged", [false, false]],
      ["Unchanged", [false]],
    ]);
  });
});

test.describe("sign-offs across rounds in the sub doc", () => {
  test("when only one source changed, only that source gets new blank CC and QC sign-offs", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]));
    const { subDoc } = next(first, `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`);
    expect(signOffSummary(subDoc, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"],
    ]);
    expect(readIndexTable(subDoc, "Needs attention this round").map(([who, job]) => `${who} ${job}`)).toEqual([
      "Unassigned CC",
      "Unassigned QC",
    ]);
  });

  test("when a source's signal changed, only that source gets new sign-offs", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]));
    const { subDoc } = next(first, `Lamps glow. | But see ${DOE}; ${SMITH}.`);
    expect(signOffSummary(subDoc, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
    ]);
  });

  test("when a source is added between two others, only the new source gets new sign-offs", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]));
    const { subDoc } = next(first, `Lamps glow. | See ${DOE}; ${MOSS}; ${SMITH}.`);
    expect(signOffSummary(subDoc, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["2 CC -", "2 QC -"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
    ]);
  });

  test("when a cross-reference on one source points elsewhere, only that source gets new sign-offs", () => {
    const first = signAll(round1([`Oils burn. | ${ROE}.`, `Lamps glow. | See ${DOE}; Doe, supra note 1, at 4.`]));
    const { subDoc } = next(first, `Oils burn. | ${MOSS}.`, `Lamps glow. | See ${DOE}; Doe, supra note 1, at 4.`);
    expect(signOffSummary(subDoc, "FN 2")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["2 CC -", "2 QC -"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
    ]);
  });

  test("when the ATL or another part of the full sentence changes, every source gets new sign-offs", () => {
    const first = signAll(
      round1([
        `Lamps glow, | Lamps glow, and oils burn. | See ${DOE}; ${SMITH}.`,
        `and oils burn. | Lamps glow, and oils burn. | See ${MOSS}; ${ROE}.`,
      ]),
    );
    const { subDoc } = next(
      first,
      `Lamps glow, | Lamps glow, and most oils burn. | See ${DOE}; ${SMITH}.`,
      `and most oils burn. | Lamps glow, and most oils burn. | See ${MOSS}; ${ROE}.`,
    );
    for (const prefix of ["FN 1", "FN 2"]) {
      expect(signOffSummary(subDoc, prefix)).toEqual([
        ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"],
        ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"],
      ]);
    }
  });

  test("Minor, Renumbered, and Unchanged footnotes get no new sign-offs", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`]));
    const draft2 = buildDraft({
      body: p(t("Wax melts."), fn(1)) + p(t("Lamps glow."), fn(2)) + p(t("Oils burn."), fn(3)),
      footnotes: {
        1: `${MOSS}.`,
        2: p(t("See "), `<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Jane Doe</w:t></w:r>`, t(`, Lamps, 5 Inv. L. Rev. 4, 9 (1801); ${SMITH}.`)),
        3: `${ROE}.`,
      },
    });
    const second = createSubDoc({ draft: draft2, previousSubDoc: first }).subDoc;
    expect(signOffSummary(second, "FN 1")).toEqual([["2 CC -", "2 QC -"]]);
    expect(signOffSummary(second, "FN 2")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
    ]);
    expect(signOffSummary(second, "FN 3")).toEqual([["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"]]);
    const third = createSubDoc({ draft: draft2, previousSubDoc: second }).subDoc;
    expect(signOffSummary(third, "FN 2")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
    ]);
  });

  test("an Unsure footnote whose record was lost asks for new sign-offs on every source", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]));
    const lost = editPart(first, "customXml/item1.xml", () => "<broken/>");
    const { subDoc } = next(lost, `Lamps glow. | See ${DOE}; ${SMITH}.`);
    expect(readBack(subDoc)[0]!.heading).toContain("Unsure");
    expect(signOffSummary(subDoc, "FN 1")).toEqual([
      ["2 CC -", "2 QC -"],
      ["2 CC -", "2 QC -"],
    ]);
  });

  test("earlier sign-offs stay as history untouched, and unfinished ones stay on Needs attention across three rounds", () => {
    // Source 0 CC finished in round 1; source 0 QC left blank; source 1 CC unreadable date; source 1 QC finished in round 1.
    const r1 = sign(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]), "Ana Lark", "Oct 6, 2026", new Set([0]));
    const r1b = sign(r1, "Cy Fenn", "soon", new Set([2]));
    const r1c = sign(r1b, "Ben Moss", "Oct 7, 2026", new Set([3]));
    const r2 = next(r1c, `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`).subDoc;
    // Only source 1 gets round 2 sign-offs (both had dates: "soon" counts as worked on, Oct 7 is finished).
    expect(signOffSummary(r2, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss"],
      ["1 CC Cy Fenn: soon", "1 QC Ben Moss: Oct 7, 2026", "2 CC -", "2 QC -"],
    ]);
    // In round 3, source 0's sentence changes, so source 0 CC gets round 3 CC (QC is still unworked).
    const r3 = next(r2, `Most lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`).subDoc;
    expect(signOffSummary(r3, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss", "3 CC -"],
      ["1 CC Cy Fenn: soon", "1 QC Ben Moss: Oct 7, 2026", "2 CC -", "2 QC -"],
    ]);
    expect(readIndexTable(r3, "Needs attention this round").map(([who, job]) => `${who} ${job}`)).toEqual([
      "Unassigned CC",
      "Unassigned QC",
      "Ben Moss QC",
      "Cy Fenn CC",
    ]);
    expect(readSubDoc(r3).rows[0]!.signOffs[0]).toEqual({ round: "1", job: "CC", name: "Ana Lark", date: "Oct 6, 2026", storedDate: "2026-10-06" });
  });

  test("a copied row showing an unchanged source isn't asked again when another source in that footnote changed", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`]));
    const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
    let copy = "";
    const withCopy = editEntries(first, (xml) => {
      const rows = [...xml.matchAll(ROW)].map(([row]) => row);
      copy = rows[0]!.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
      return xml.replace(rows[2]!, () => rows[2]! + copy);
    });
    const { subDoc } = next(withCopy, `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`, `Oils burn. | ${ROE}.`);
    expect(signOffSummary(subDoc, "FN 2").at(-1)).toEqual(["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"]);
  });

  test("a copied row showing a changed source IS asked again when only that source changed", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`]));
    const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
    let copy = "";
    const withCopy = editEntries(first, (xml) => {
      const rows = [...xml.matchAll(ROW)].map(([row]) => row);
      copy = rows[1]!.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
      return xml.replace(rows[2]!, () => rows[2]! + copy);
    });
    const { subDoc } = next(withCopy, `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`, `Oils burn. | ${ROE}.`);
    expect(signOffSummary(subDoc, "FN 2").at(-1)).toEqual(["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"]);
  });

  test("a copied row showing an unmatched source with a placeholder or changed sentence is asked again", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`]));
    const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
    const withCopy = editEntries(first, (xml) => {
      const rows = [...xml.matchAll(ROW)].map(([row]) => row);
      const copy = rows[1]!.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
      return xml.replace(rows[2]!, () => rows[2]! + copy);
    });
    for (const fn1 of [`Lamps glow brightly. | See ${DOE}; ${SMITH} [symbol].`, `Lamps glow. | See ${DOE}; ${SMITH} [symbol].`]) {
      const { subDoc } = next(withCopy, fn1, `Oils burn. | ${ROE}.`);
      expect(signOffSummary(subDoc, "FN 2").at(-1), fn1).toEqual(["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"]);
    }
  });

  test("an unmarked row added above source 0 gets new sign-offs when any source in its footnote changes", () => {
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]));
    const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
    const customRow = (xml: string) => {
      const table = /<w:tbl>.*?<\/w:tbl>/s.exec(xml.match(ROW)![0])![0].replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
      return `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc>${p(t("Extra check"))}${table}${p()}</w:tc><w:tc>${p()}</w:tc></w:tr>`;
    };
    const withAbove = editEntries(first, (xml) => xml.replace(ROW, (row) => customRow(xml) + row));
    const { subDoc } = next(withAbove, `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`);
    expect(signOffSummary(subDoc, "FN 1", true)[0]).toEqual(["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"]);
  });

  test("a split source row with a placeholder keeps sign-offs aligned to the right row", () => {
    const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
    const withoutBookmarks = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
    const only = (words: string) => (row: string) => row.replace(/(BTL part 1 of 2.*?)Compare [^<]*/s, `$1${words}`);
    const splitBtl = (btl: string) => {
      const first = signAll(round1([`Lamps glow. | ${btl}`]));
      const split = editEntries(first, (xml) => {
        const rows = [...xml.matchAll(ROW)].map(([row]) => row);
        const firstHalf = only(`Compare ${DOE};`)(rows[0]!);
        const secondHalf = withoutBookmarks(only(btl.includes("[symbol]. See") ? `${SMITH} [symbol].` : `${SMITH}.`)(rows[0]!));
        return xml.replace(rows[0]!, () => firstHalf + secondHalf);
      });
      return next(split, `Lamps glow. | ${btl}`).subDoc;
    };
    const r2a = splitBtl(`Compare ${DOE}; ${SMITH}. See ${MOSS} [symbol].`);
    expect(signOffSummary(r2a, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"],
    ]);
    const r2b = splitBtl(`Compare ${DOE}; ${SMITH} [symbol]. See ${MOSS}.`);
    expect(signOffSummary(r2b, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
    ]);
  });

  test("a deleted source row whose finished sign-offs were restored still gets new sign-offs when the sentence changes", () => {
    const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
    const first = signAll(round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]));
    const second = next(first, `Lamps glow. | See ${DOE}; ${SMITH}.`).subDoc;
    const deleted = editEntries(second, (xml) => xml.replace(ROW, ""));
    const third = next(deleted, `Most lamps glow. | See ${DOE}; ${SMITH}.`).subDoc;
    expect(signOffSummary(third, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "3 CC -", "3 QC -"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "3 CC -", "3 QC -"],
    ]);
    expect(readIndexTable(third, "Needs attention this round").map(([who, job]) => `${who} ${job}`)).toEqual([
      "Unassigned CC",
      "Unassigned QC",
    ]);
  });
});

/** Checks round 2 sign-off requests against an answer key after signing every round 1 sign-off. */
function checkAnswerKey(round1Draft: Uint8Array, round2Draft: Uint8Array, key: AnswerKey, exactFootnotes: number[] = []) {
  const before = readDraft(round1Draft).footnotes;
  const now = readDraft(round2Draft).footnotes;
  const cmp = compare(before, now, 1);
  const first = signAll(createSubDoc({ draft: round1Draft, cc: [{ person: "Ana Lark", footnotes: `1-${before.length}` }], qc: [{ person: "Ben Moss", footnotes: `1-${before.length}` }] }).subDoc);
  const second = createSubDoc({ draft: round2Draft, previousSubDoc: first }).subDoc;
  const { record } = readSubDoc(second);
  const live = record.footnotes.filter(({ change }) => change?.label !== "Deleted");
  expect(live).toHaveLength(key.round2.footnotes.length);

  key.round2.footnotes.forEach((answer, i) => {
    const entry = live[i]!;
    const currentSources = entry.sources.filter(({ oldPart }) => !oldPart);
    const actualAsked = currentSources.map(({ signOffs }) => signOffs === undefined || signOffs.some((one) => one.round === "2"));
    expect(cmp.footnotes[i]!.needsNewSignOffs, `FN ${answer.number} comparer vs sub doc`).toEqual(actualAsked);

    // Map each tool source row to the answer-key sources it covers.
    const keyEnds: number[] = [];
    let acc = 0;
    for (const ks of answer.sources) {
      acc += ks.text.length + (keyEnds.length > 0 ? 1 : 0);
      keyEnds.push(acc);
    }
    let start = 0;
    const expectedAsked = currentSources.map((source) => {
      const end = start + source.text.length;
      const covered = answer.sources.filter((_, ki) => {
        const ksStart = ki === 0 ? 0 : keyEnds[ki - 1]! + 1;
        return ksStart < end && start < keyEnds[ki]!;
      });
      start = end;
      return covered.some((one) => one.needsNewSignOffs);
    });

    // Guiding rule: never miss a required new sign-off.
    expectedAsked.forEach((needed, si) => {
      if (needed) expect(actualAsked[si], `FN ${answer.number} source ${si + 1}: ${answer.change}`).toBe(true);
    });
    if (exactFootnotes.includes(answer.number)) {
      expect(actualAsked, `FN ${answer.number}: ${answer.change}`).toEqual(expectedAsked);
    }
  });
  // Every round 1 finished sign-off stays as history and is never altered.
  for (const fn of record.footnotes) {
    for (const source of fn.sources) {
      const round1Lines = (source.signOffs ?? []).filter((one) => one.round === "1");
      for (const line of round1Lines) {
        expect(line.date).toBe("Oct 6, 2026");
        expect(line.name).toBe(line.job === "CC" ? "Ana Lark" : "Ben Moss");
      }
    }
  }
}

test("the invented pair matches the answer key for new sign-offs", () => {
  const file = (name: string) => readFileSync(`tests/fixtures/known-answer/${name}`);
  const key = JSON.parse(file("answer-key.json").toString()) as AnswerKey;
  checkAnswerKey(file("round-1.docx"), file("round-2.docx"), key, [1, 2, 3, 4, 5, 6, 7, 9, 10, 15, 23, 24, 25, 26, 27, 28, 29, 30, 31, 35, 38, 40, 41, 42, 43, 44, 45]);
});

test.describe("the full-length pair, made from the local article", () => {
  const article = findLocalArticle();
  test.skip(!article, "The article isn't on this computer.");
  test("never misses a required new sign-off and matches on mixed sources", () => {
    const { round1: r1, round2: r2, key } = makeFullLengthPair(article!);
    checkAnswerKey(r1, r2, key, [126]);
  });
});

for (const [direction, reference, step] of [["preceding", 6, -1], ["next", 0, 1]] as const) {
  const cases = [
    ["2", 1, "Changed"],
    ["2", 2, "Changed"],
    ["two", 1, "Changed"],
    ["two", 2, "Changed"],
    ["two", 3, "Unchanged"],
    ["six", 6, "Changed"],
    ["twenty‑one", 6, "Changed"],
    ["one hundred", 6, "Changed"],
    ["9".repeat(320), 6, "Changed"],
    ["1,000", 6, "Changed"],
    ["2", 1, "Unchanged", "external"],
    ["two", 1, "Changed", "local"],
    ["two", 1, "Changed", "nested"],
    ["two", 6, "Unchanged", "nested"],
    ["two", 1, "Changed", "nested local"],
  ] as const;
  for (const [count, distance, label, quoted] of cases) {
    test(`${quoted ? `${quoted} quote, ` : ""}the ${direction} ${count} footnotes, with a replacement ${distance} away, are ${label}`, () => {
      const citations = ["Lamp Act § 5.", "Wax Code § 7.", "Wick Act § 9.", "Glass Act § 3.", "Ink Act § 2.", "Clay Act § 4.", "Ash Act § 6."];
      const words = `${direction} ${count} footnotes`;
      citations[reference] =
        quoted === "external" ? `The statute omits “the ${words}” from the reproduction.`
        : quoted === "local" ? `See this Article’s “${words}” for the authorities.`
        : quoted === "nested" ? `See this Article’s „the ${words} discuss the statute’s ‘${direction} six footnotes’.“`
        : quoted === "nested local" ? `See this Article’s “see this Article’s ‘${words}’ for examples.”`
        : `See the ${words}.`;
      const draft = () => citations.map((btl, index) => `Rule ${index + 1} applies. | ${btl}`);
      const first = signAll(round1(draft()));
      citations[reference + step * distance] = "Water Code § 14.";
      const { subDoc } = next(first, ...draft());

      const entry = readBack(subDoc, { hasSourcing: true })[reference]!;
      expect.soft(entry.heading).toMatch(new RegExp(`\\b${label}\\b`));
      const signOffs = entry.sources.flatMap((source) => source.signOffs);
      expect(signOffs.filter((line) => line.round === "1").map(({ job, date }) => [job, date])).toEqual([
        ["CC", "Oct 6, 2026"],
        ["QC", "Oct 6, 2026"],
      ]);
      expect(signOffs.filter((line) => line.round === "2").map(({ job, date }) => [job, date])).toEqual(
        label === "Changed" ? [["CC", "[pick a date]"], ["QC", "[pick a date]"]] : [],
      );
    });
  }
}
