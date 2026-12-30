import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { CHECK_PROOF, NOT_CITED, TO_PLACE } from "../src/entry-fields";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editEntries } from "./support/edit-word";
import { countPlaced, worksIn } from "./support/placed-sources";
import { makeRandomPair, type RandomPair } from "./support/random-drafts";
import { readBack, type SeenSource } from "./support/read-back";
import { findDamage, readWords } from "./support/sourcing";

/** A draft with one paragraph and footnote for each "sentence | BTL". */
const draftOf = (...footnotes: string[]) => {
  const parts = footnotes.map((one) => one.split(" | ") as [string, string]);
  return buildDraft({ body: parts.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(parts.map(([, btl], i) => [i + 1, btl])) });
};
const DOE = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
const SMITH = "Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999)";
const ROE = "Ruth Roe, Glass and Oil 88 (1850)";
const MOSS = "Carl Moss, Wax 7 (1805)";
const ICE = "Ice cracks. | Nina Hale, Ice 9 (1807).";
const lamps = (btl: string) => `Lamps glow. | ${btl}`;

const round1 = (...footnotes: string[]) => createSubDoc({ draft: draftOf(...footnotes), cc: [{ person: "Ana Lark", footnotes: "1" }] }).subDoc;
const next = (previousSubDoc: Uint8Array, ...footnotes: string[]) => createSubDoc({ draft: draftOf(...footnotes), previousSubDoc });

const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr)/gs;
/** Changes the rows of the entries. */
const editRows = (subDoc: Uint8Array, edit: (row: string, nth: number) => string) =>
  editEntries(subDoc, (xml) => {
    let at = 0;
    return xml.replace(ROW, (row) => edit(row, at++));
  });
const editRow = (subDoc: Uint8Array, nth: number, edit: (row: string) => string) => editRows(subDoc, (row, at) => (at === nth ? edit(row) : row));
/** Puts words in the place of the line that asks for a screenshot. */
const prove = (words: string) => (row: string) => row.replace(/<w:p><w:pPr><w:pStyle w:val="NoProof"\/><\/w:pPr>.*?<\/w:p>/s, () => p(t(words)));
/** Fills in every name and date of a row. */
const sign = (name: string, date: string) => (row: string) =>
  row.replace(/<w:sdt><w:sdtPr><w:id w:val="\d+"\/>(?:<w:showingPlcHdr\/>)?(<w:text\/>|<w:date>).*?<\/w:sdt>/gs, (_, kind: string) => t(kind === "<w:text/>" ? name : date));
const paragraphWith = (words: string) => new RegExp(`<w:p>(?:(?!</w:p>).)*?${words}.*?</w:p>`, "s");

const sourcesOf = (subDoc: Uint8Array, heading = "FN 1") => readBack(subDoc, { hasSourcing: true }).find((entry) => entry.heading.startsWith(heading))!.sources;
const NAMES = new Map([[TO_PLACE, "TO PLACE"], [NOT_CITED, "NOT CITED"], [CHECK_PROOF, "CHECK"]]);
const partOf = ({ fields }: SeenSource) => Object.entries(fields).find(([name]) => /BTL part/.test(name))!;
/** Its part of the BTL, and what the right side says, without the line that asks for a screenshot. */
const seen = (source: SeenSource) => {
  const [name, words] = partOf(source);
  return [`${name.startsWith("Old") ? "Old: " : ""}${words.join(" / ")}`, ...source.proof.filter((line) => !line.startsWith("No proof yet")).map((line) => NAMES.get(line) ?? line)].join(" | ");
};
const rowsOf = (subDoc: Uint8Array, heading?: string) => sourcesOf(subDoc, heading).map(seen);
/** Nothing that the tool wrote is taken for something that people typed. */
const typed = (subDoc: Uint8Array) => {
  const { rows, outsideRows } = readSubDoc(subDoc);
  return [...outsideRows, ...rows.flatMap(({ otherText }) => otherText)];
};

test("in every round, a screenshot stays with its source while others are added, removed and reordered", () => {
  let subDoc = editRows(round1(lamps(`See ${DOE}; ${SMITH}; ${MOSS}.`)), (row, i) => sign(["Ana", "Ben", "Di"][i]!, "Oct 6, 2026")(prove(["DOE", "SMITH", "MOSS"][i]!)(row)));
  const rounds: [btl: string, rows: string[]][] = [
    [`See ${MOSS}; ${ROE}; ${DOE.replace("9 (", "12 (")}; ${SMITH}.`, [`See ${MOSS}; | CHECK | MOSS`, `${ROE};`, `${DOE.replace("9 (", "12 (")}; | CHECK | DOE`, `${SMITH}. | SMITH`]],
    // The one without a screenshot leaves nothing behind.
    [`See ${SMITH}; ${MOSS}.`, [`See ${SMITH}; | CHECK | SMITH`, `${MOSS}. | CHECK | MOSS`, `Old: ${DOE.replace("9 (", "12 (")}; | NOT CITED | DOE`]],
    [`See ${SMITH}; ${MOSS}.`, [`See ${SMITH}; | CHECK | SMITH`, `${MOSS}. | CHECK | MOSS`, `Old: ${DOE.replace("9 (", "12 (")}; | NOT CITED | DOE`]],
  ];
  for (const [btl, rows] of rounds) {
    const round = next(subDoc, ICE, lamps(btl));
    subDoc = round.subDoc;
    expect(round.warnings.filter((one) => !one.startsWith("Every footnote"))).toEqual([]);
    expect(rowsOf(subDoc, "FN 2")).toEqual(rows);
    for (const { proof, signOffs } of sourcesOf(subDoc, "FN 2")) {
      const who = { DOE: "Ana", SMITH: "Ben", MOSS: "Di" }[proof.at(-1)!];
      if (who) expect(signOffs.filter(({ date }) => date === "Oct 6, 2026").map((one) => one.who)).toEqual([who, who]);
      else expect(signOffs.some(({ date }) => date === "Oct 6, 2026")).toBe(false);
    }
    expect(findDamage(subDoc)).toEqual([]);
    expect(typed(subDoc).sort()).toEqual(["DOE", "MOSS", "SMITH"]);
  }
});

test("the line that asks to check the proof goes when someone deletes it, and comes back only when the citation changes again", () => {
  const changed = next(editRow(round1(lamps(`${DOE}.`)), 0, prove("DOE")), lamps(`${DOE.replace("9 (", "12 (")}.`)).subDoc;
  expect(rowsOf(changed)).toEqual([`${DOE.replace("9 (", "12 (")}. | CHECK | DOE`]);
  const checked = editRow(changed, 0, (row) => row.replace(paragraphWith("This part of the BTL changed after"), ""));
  const third = next(checked, ICE, lamps(`${DOE.replace("9 (", "12 (")}.`)).subDoc;
  expect(rowsOf(third, "FN 2")).toEqual([`${DOE.replace("9 (", "12 (")}. | DOE`]);
  expect(rowsOf(next(third, ICE, lamps(`${DOE.replace("9 (", "14 (")}.`)).subDoc, "FN 2")).toEqual([`${DOE.replace("9 (", "14 (")}. | CHECK | DOE`]);
});

test("finished sign-offs never go to a source that nobody signed for", () => {
  const first = editRow(round1(lamps(`See ${DOE}.`)), 0, (row) => sign("Ana", "Oct 6, 2026")(prove("DOE")(row)));
  const second = next(first, lamps(`See ${DOE.replace("9 (", "12 (")}.`)).subDoc;
  const datesOf = (subDoc: Uint8Array) => sourcesOf(subDoc).map(({ signOffs }) => signOffs.map(({ round, job, date }) => `${round} ${job}${date.startsWith("[") ? "" : ` ${date}`}`).join(", "));
  expect(datesOf(second)).toEqual(["1 CC Oct 6, 2026, 1 QC Oct 6, 2026, 2 CC, 2 QC"]);
  const added = next(second, lamps(`See ${DOE.replace("9 (", "12 (")}; ${SMITH}.`)).subDoc;
  expect(datesOf(added)).toEqual([datesOf(second)[0], "2 CC, 2 QC"]);
  const replaced = next(second, lamps(`See ${SMITH}.`)).subDoc;
  expect(rowsOf(replaced)[1]).toMatch(/^Old: .* DOE$/);
  expect(datesOf(replaced)).toEqual(["2 CC, 2 QC", "1 CC Oct 6, 2026, 1 QC Oct 6, 2026"]);
});

test.describe("finished sign-offs of an earlier round don't go to another source when nobody has started on the last round's", () => {
  /** Of each row: its part of the BTL, if it has another one, and its sign-offs, such as "1 CC Ana". */
  const linesOf = (subDoc: Uint8Array) =>
    sourcesOf(subDoc).map((source) => [Object.keys(source.fields).some((name) => name.startsWith("Old")) ? "old" : "now", source.signOffs.map(({ round, job, who }) => `${round} ${job}${who === "Ana" ? " Ana" : ""}`).join(", ")].join(": "));
  const DONE = "1 CC Ana, 1 QC Ana";
  const NAMED = [["Reed, Wax 8 (1806)", "Reed, Wax 800 (1806)", "Reed, Wax 90 (1806)"], ["Hale, Ice 9 (1807)", "Hale, Ice 900 (1807)", "Hale, Ice 90 (1807)"]];
  /** One source, or two that the same person finished on the same day. */
  for (const some of [NAMED.slice(0, 1), NAMED]) {
    const btl = (i: number) => `See ${some.map((one) => one[i]).join("; ")}.`;
    const all = (line: string) => some.map(() => line);
    const signed = (subDoc: Uint8Array) => editRows(subDoc, sign("Ana", "Oct 6, 2026"));

    test(`the sentence changed, and then the BTL, with ${some.length} in it`, () => {
      const second = next(signed(round1(`Wax melts. | ${btl(0)}`)), `Wax melts fast. | ${btl(0)}`).subDoc;
      expect(linesOf(second)).toEqual(all(`now: ${DONE}, 2 CC, 2 QC`));
      const third = next(second, `Wax melts fast. | ${btl(1)}`);
      expect(linesOf(third.subDoc)).toEqual([...all("now: 2 CC, 2 QC"), ...all(`old: ${DONE}`)]);
      expect(linesOf(next(third.subDoc, `Wax melts fast. | ${btl(2)}`).subDoc)).toEqual([...all("now: 2 CC, 2 QC"), ...all(`old: ${DONE}`)]);
    });

    test(`someone placed them, and then the BTL changed again, with ${some.length} in it`, () => {
      const second = next(signed(round1(`Wax melts. | ${btl(0)}`)), `Wax melts. | ${btl(1)}`).subDoc;
      expect(linesOf(second)).toEqual([...all("now: 2 CC, 2 QC"), ...all(`old: ${DONE}`)]);
      const LINE = /<w:tr>(?:(?!<w:tr>).)*?Ana(?:(?!<w:tr>).)*?<\/w:tr>/gs;
      const lines: string[] = [];
      const cut = editRows(second, (row) => row.replace(LINE, (line) => (lines.push(line.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "")), "")));
      const placed = editRows(cut, (row, i) => (i < some.length ? row.replace(/(?=<\/w:tbl>)/, () => lines.slice(i * 2, i * 2 + 2).join("")) : row));
      const third = next(placed, `Wax melts. | ${btl(2)}`);
      expect(linesOf(third.subDoc)).toEqual([...all("now: 2 CC, 2 QC"), ...all(`old: ${DONE}`)]);
      expect(third.warnings).toEqual([]);
    });
  }
});

test("sourcing that someone moved to the right row stays there in every later round", () => {
  const TITLE = "Carl Moss, Wax and Tar 7 (1805)";
  const second = next(editRow(round1(lamps(`See ${DOE}; ${MOSS}.`)), 1, prove("MOSS")), lamps(`See ${DOE}; ${TITLE}.`)).subDoc;
  expect(rowsOf(second)).toEqual([`See ${DOE};`, `${TITLE}.`, `Old: ${MOSS}. | TO PLACE | MOSS`]);
  let subDoc = editRow(editRow(second, 2, (row) => row.replace(p(t("MOSS")), p())), 1, prove("MOSS"));
  for (const [btl, rows] of [
    [`See ${ROE}; ${DOE}; ${TITLE}.`, [`See ${ROE};`, `${DOE};`, `${TITLE}. | MOSS`]],
    [`See ${TITLE}; ${ROE}.`, [`See ${TITLE}; | CHECK | MOSS`, `${ROE}.`]],
    [`See ${ROE}; ${DOE}.`, [`See ${ROE};`, `${DOE}.`, `Old: See ${TITLE}; | TO PLACE | MOSS`]],
  ] as const) {
    subDoc = next(subDoc, lamps(btl)).subDoc;
    expect(rowsOf(subDoc)).toEqual(rows);
    expect(findDamage(subDoc)).toEqual([]);
  }
});

test("sign-offs that someone moved from an old row to the row of the right source stay there in every later round", () => {
  const TITLE = "Carl Moss, Wax and Tar 7 (1805)";
  const first = editRow(round1(lamps(`See ${DOE}; ${MOSS}.`)), 1, (row) => sign("Ana", "Oct 6, 2026")(prove("MOSS")(row)));
  const second = next(first, lamps(`See ${DOE}; ${TITLE}.`)).subDoc;
  expect(rowsOf(second)[2]).toBe(`Old: ${MOSS}. | TO PLACE | MOSS`);
  // The lines and the proof go to the row of the source, and the old row is deleted.
  const LINE = /<w:tr>(?:(?!<w:tr>).)*?Ana(?:(?!<w:tr>).)*?<\/w:tr>/gs;
  let lines = "";
  const withoutOld = editRow(second, 2, (row) => {
    lines = row.match(LINE)!.join("").replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
    return "";
  });
  let subDoc = editRow(withoutOld, 1, (row) => prove("MOSS")(row).replace(/(?=<\/w:tbl>)/, () => lines));
  const moved = ["1 CC Ana Oct 6, 2026", "1 QC Ana Oct 6, 2026"];
  const doneIn = (source: SeenSource) => source.signOffs.filter(({ who }) => who === "Ana").map(({ round, job, who, date }) => `${round} ${job} ${who} ${date}`);
  expect(doneIn(sourcesOf(subDoc)[1]!)).toEqual(moved);
  for (const btl of [`See ${DOE}; ${TITLE}.`, `See ${SMITH}; ${DOE}; ${TITLE}.`, `See ${TITLE}; ${SMITH}.`]) {
    subDoc = next(subDoc, lamps(btl)).subDoc;
    // No other source gets them.
    for (const source of sourcesOf(subDoc)) expect(doneIn(source)).toEqual(source.proof.includes("MOSS") ? moved : []);
    expect(sourcesOf(subDoc).filter(({ proof }) => proof.includes("MOSS")).map((source) => partOf(source)[1][0])).toEqual([expect.stringContaining(TITLE)]);
    expect(findDamage(subDoc)).toEqual([]);
  }
});

for (const isOnlyOne of [false, true]) {
  test(`sign-offs that someone cut from an old row stay away from it, also when the empty row is left there${isOnlyOne ? ", and only one was moved" : ""}`, () => {
    const TITLE = MOSS.replace("7", "9");
    const first = editRows(round1(lamps(`See ${SMITH}; ${MOSS}.`)), (row, i) => sign("Ana", "Oct 6, 2026")(prove(["SMITH", "MOSS"][i]!)(row)));
    const second = next(first, lamps(`See ${SMITH}; ${TITLE}.`)).subDoc;
    const LINE = /<w:tr>(?:(?!<w:tr>).)*?Ana(?:(?!<w:tr>).)*?<\/w:tr>/gs;
    let lines: string[] = [];
    const cut = editRow(second, 2, (row) => {
      lines = row.match(LINE)!.slice(0, isOnlyOne ? 1 : 2);
      return lines.reduce((left, line) => left.replace(line, ""), row).replace(p(t("MOSS")), p());
    });
    let subDoc = editRow(cut, 1, (row) => prove("MOSS")(row).replace(/(?=<\/w:tbl>)/, () => lines.join("").replace(/<w:bookmark(?:Start|End)[^>]*>/g, "")));
    const doneIn = (source: SeenSource) => source.signOffs.filter(({ who }) => who === "Ana").map(({ job }) => job).join();
    for (const btl of [`See ${SMITH}; ${TITLE}.`, `See ${TITLE}; ${SMITH}.`, `See ${SMITH}; ${TITLE}; ${ROE}.`]) {
      subDoc = next(subDoc, lamps(btl)).subDoc;
      const byProof = Object.fromEntries(sourcesOf(subDoc).map((source) => [seen(source).split(" | ").at(-1), doneIn(source)]));
      expect([byProof.SMITH, byProof.MOSS]).toEqual(["CC,QC", isOnlyOne ? "CC" : "CC,QC"]);
      // The other line stays where it is.
      const old = sourcesOf(subDoc).filter((source) => seen(source).startsWith("Old"));
      expect(old.map(doneIn)).toEqual(isOnlyOne ? ["QC"] : []);
      expect(findDamage(subDoc)).toEqual([]);
    }
  });
}

test.describe("one person signed several rows on one day, and only some of the old ones were placed", () => {
  const LINE = /<w:tr>(?:(?!<w:tr>).)*?Ana(?:(?!<w:tr>).)*?<\/w:tr>/gs;
  const linesIn = (row: string) => row.match(LINE)!.join("").replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  const without = (row: string, proof: string) => row.replace(LINE, "").replace(p(t(proof)), p());
  const signed = (subDoc: Uint8Array) => editRows(subDoc, (row, i) => sign("Ana", "Oct 6, 2026")(prove(`P${i + 1}`)(row)));
  const sign2 = (proof: string) => (row: string) => sign("Ana", "Oct 6, 2026")(prove(proof)(row));
  const entryXmlOf = (subDoc: Uint8Array) => {
    let entries = "";
    editEntries(subDoc, (xml) => `${(entries = xml)} `);
    return entries;
  };
  /** Each row with sign-offs of Ana's or proof, such as "Old: Carl Moss, Wax 7 (1805). Ana 2 P1". */
  const kept = (subDoc: Uint8Array, headings: string[]) =>
    headings.flatMap((heading) =>
      sourcesOf(subDoc, heading).flatMap((source) => {
        const [name, words] = Object.entries(source.fields).find(([one]) => /BTL part/.test(one))!;
        const count = source.signOffs.filter(({ who }) => who === "Ana").length;
        const proof = source.proof.filter((one) => /^P\d$/.test(one));
        return count + proof.length > 0 ? [[name.startsWith("Old") ? "Old:" : "Now:", words[0], `Ana ${count}`, ...proof].join(" ")] : [];
      }),
    );
  const lostOnes = (draft: string[], previousSubDoc: Uint8Array) => checkSettings({ draft: draftOf(...draft), previousSubDoc }).previousWarnings;
  const WAX = (page: number) => `Wax melts. | Carl Moss, Wax ${page} (1805).`;
  const ICES = (page: number) => `Ice cracks. | Nina Hale, Ice ${page} (1807).`;
  const LOST = "CC of round 1 by Ana and QC of round 1 by Ana";

  for (const isSwapped of [false, true]) {
    for (const how of ["the emptied row is still there", "the emptied row was deleted too"]) {
      test(`in two footnotes, ${isSwapped ? "the first" : "the second"} was placed, and ${how}`, () => {
        const drafts = [[WAX(7), ICES(9)], [WAX(9), ICES(12)]];
        const second = next(signed(round1(...drafts[0]!)), ...drafts[1]!).subDoc;
        // The rows are FN 1's new one and old one, and then FN 2's.
        const [placed, deleted] = isSwapped ? [1, 3] : [3, 1];
        let lines = "";
        const cut = editRows(second, (row, i) => {
          if (i !== placed) return i === deleted ? "" : row;
          lines = linesIn(row);
          return how.includes("deleted") ? "" : without(row, isSwapped ? "P1" : "P2");
        });
        const to = isSwapped ? "Carl Moss, Wax 9 (1805). Ana 2 P1" : "Nina Hale, Ice 12 (1807). Ana 2 P2";
        let subDoc = editEntries(cut, (xml) => {
          let at = xml.indexOf(isSwapped ? "Wax melts." : "Ice cracks.");
          const start = xml.lastIndexOf("<w:tr><w:trPr><w:cantSplit/>", at);
          const row = ROW.exec(xml.slice(start))![0];
          ROW.lastIndex = 0;
          at = start + row.length;
          return xml.slice(0, start) + prove(isSwapped ? "P1" : "P2")(row).replace(/(?=<\/w:tbl>)/, () => lines) + xml.slice(at);
        });
        expect(lostOnes(drafts[1]!, subDoc)).toEqual([expect.stringContaining(`${isSwapped ? "FN 2" : "FN 1"} (Old BTL part 1 of 1, round 1): notes, ${LOST}. The new`)]);
        for (let i = 0; i < 2; i++) {
          subDoc = next(subDoc, ...drafts[1]!).subDoc;
          expect(kept(subDoc, ["FN 1", "FN 2"])).toEqual([`Now: ${to}`]);
        }
        expect(lostOnes(drafts[1]!, subDoc)).toEqual([]);
      });
    }
  }

  test("a signed row that someone had added to another footnote was deleted", () => {
    const drafts = [[ICE, WAX(7)], [ICE, WAX(9)]];
    const first = editRow(signed(round1(...drafts[0]!)), 0, (row) => row + row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "").replace("P1", "P3"));
    const second = next(first, ...drafts[1]!).subDoc;
    // The rows are FN 1's and the one below it, and FN 2's new one and old one.
    let lines = "";
    const cut = editRow(editRow(second, 3, (row) => ((lines = linesIn(row)), without(row, "P2"))), 1, () => "");
    const subDoc = editRow(cut, 1, (row) => prove("P2")(row).replace(/(?=<\/w:tbl>)/, () => lines));
    expect(lostOnes(drafts[1]!, subDoc)).toEqual([expect.stringContaining(`FN 1: ${LOST}`)]);
    expect(kept(next(subDoc, ...drafts[1]!).subDoc, ["FN 1", "FN 2"])).toEqual(["Now: Nina Hale, Ice 9 (1807). Ana 2 P1", "Now: Carl Moss, Wax 9 (1805). Ana 2 P2"]);
  });

  /** FN 1's old row was deleted, and only FN 2's sign-offs were placed, so its proof is still in its old row. */
  const LEFT = "Old: Nina Hale, Ice 9 (1807). Ana 0 P2";
  for (const [name, note, proofs, typedThere] of [
    ["the new row has the same note", "Checked", ["P1", "P2"], "Checked"],
    ["the new row has a word with the note in it", "ok", ["P1", "P2"], "Looks right"],
    ["the new row has the same proof", "", ["P1", "P2"], "P1"],
  ] as const) {
    test(`a deleted row doesn't take the lines that were placed in another footnote: ${name}`, () => {
      const drafts = [[WAX(7), ICES(9)], [WAX(9), ICES(12)]];
      const first = editRows(round1(...drafts[0]!), (row, i) => sign("Ana", "Oct 6, 2026")(prove(proofs[i]!)(i === 0 ? row.replace(/(>Notes<.*?)<\/w:p>/s, `$1${t(note)}</w:p>`) : row)));
      const second = next(first, ...drafts[1]!).subDoc;
      const lines = linesIn([...entryXmlOf(second).matchAll(ROW)][3]![0]);
      const placed = editRows(second, (row, i) => (i === 1 ? "" : i === 2 ? prove(typedThere)(row).replace(/(?=<\/w:tbl>)/, () => lines) : i === 3 ? row.replace(LINE, "") : row));
      expect(lostOnes(drafts[1]!, placed)).toEqual([expect.stringMatching(/FN 1 \(Old BTL part 1 of 1, round 1\): (?:notes, )?CC of round 1 by Ana and QC of round 1 by Ana\. The new/)]);
      const { subDoc } = next(placed, ...drafts[1]!);
      expect(kept(subDoc, ["FN 1", "FN 2"])).toEqual([`Now: Nina Hale, Ice 12 (1807). Ana 2${typedThere === "P1" ? " P1" : ""}`, LEFT]);
      expect(lostOnes(drafts[1]!, subDoc)).toEqual([]);
    });
  }

  for (const typed of ["P1", "P1.", "New edition. P1"]) test(`the lines of a deleted row can be placed with their proof, typed as "${typed}", in another footnote, and the lead is told about that footnote's own`, () => {
    const drafts = [[WAX(7), ICES(9)], [WAX(9), ICES(12)]];
    const second = next(editRows(round1(...drafts[0]!), (row, i) => sign("Ana", "Oct 6, 2026")(prove(`P${i + 1}`)(row))), ...drafts[1]!).subDoc;
    const lines = linesIn([...entryXmlOf(second).matchAll(ROW)][1]![0]);
    const placed = editRows(second, (row, i) => (i === 1 || i === 3 ? "" : i === 2 ? prove(typed)(row).replace(/(?=<\/w:tbl>)/, () => lines) : row));
    const [told, ...more] = lostOnes(drafts[1]!, placed);
    expect(told).toContain(`FN 2 (Old BTL part 1 of 1, round 1): `);
    expect(told).toContain("CC of round 1 by Ana and QC of round 1 by Ana");
    expect(told).not.toMatch(/FN 1 \([^)]*\): (?:notes, )?CC/);
    expect(more).toEqual([]);
  });

  test("the right row is named when two footnotes have the same proof, and one was placed whole", () => {
    const drafts = [[WAX(7), ICES(9)], [WAX(9), ICES(12)]];
    const second = next(editRows(round1(...drafts[0]!), sign2("PP")), ...drafts[1]!).subDoc;
    const lines = linesIn([...entryXmlOf(second).matchAll(ROW)][3]![0]);
    const placed = editRows(second, (row, i) => (i === 1 || i === 3 ? "" : i === 2 ? prove("PP")(row).replace(/(?=<\/w:tbl>)/, () => lines) : row));
    expect(lostOnes(drafts[1]!, placed)).toEqual([expect.stringContaining(`FN 1 (Old BTL part 1 of 1, round 1): ${LOST}. The new`)]);
  });

  for (const [placed, deleted] of [[0, 1], [1, 0]] as const) {
    for (const isRowThere of [true, false]) {
      test(`in one footnote, part ${placed + 1} was placed with its proof${isRowThere ? "" : " and its row deleted"}, and the row of the other one was deleted`, () => {
        const btl = (wax: number, ice: number) => `Wax melts. | See Carl Moss, Wax ${wax} (1805); Nina Hale, Ice ${ice} (1807).`;
        const second = next(signed(round1(btl(7, 9))), btl(9, 12)).subDoc;
        // The rows are the two new ones and the two old ones.
        const proof = `P${placed + 1}`;
        let lines = "";
        editRow(second, 2 + placed, (row) => ((lines = linesIn(row)), `${row} `));
        const subDoc = editRows(second, (row, i) =>
          i === placed ? prove(proof)(row).replace(/(?=<\/w:tbl>)/, () => lines) : i === 2 + deleted || (i === 2 + placed && !isRowThere) ? "" : i === 2 + placed ? without(row, proof) : row,
        );
        expect(lostOnes([btl(9, 12)], subDoc)).toEqual([expect.stringContaining(`. FN 1 (Old BTL part ${deleted + 1} of 2, round 1): notes, ${LOST}. The new`)]);
        expect(kept(next(subDoc, btl(9, 12)).subDoc, ["FN 1"])).toEqual([expect.stringMatching(new RegExp(`^Now: .* Ana 2 ${proof}$`))]);
      });
    }
  }
});

test("a sign-off that is gone from an old row, and that is in no other one, comes back", () => {
  const first = editRows(round1(lamps(`See ${SMITH}; ${MOSS}.`)), (row, i) => sign("Ana", "Oct 6, 2026")(prove(["SMITH", "MOSS"][i]!)(row)));
  const second = next(first, lamps(`See ${SMITH}; ${MOSS.replace("7", "9")}.`)).subDoc;
  // SMITH has the same two lines, but they were always there.
  const cut = editRow(second, 2, (row) => row.replace(/<w:tr>(?:(?!<w:tr>).)*?Ana(?:(?!<w:tr>).)*?<\/w:tr>/gs, ""));
  const third = next(cut, lamps(`See ${SMITH}; ${MOSS.replace("7", "9")}.`)).subDoc;
  expect(sourcesOf(third).map(({ signOffs }) => signOffs.filter(({ who }) => who === "Ana").length)).toEqual([2, 0, 2]);
});

test("a source that is still quoted isn't called “no longer cited”, also when that comes later", () => {
  const BARGE = "Amber Barge v. Dock Fund, 500 U.S. 45, 47 (1991)";
  const QUOTING = `Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting ${BARGE})`;
  const first = editRows(round1(lamps(`See ${BARGE}; ${DOE}.`)), (row, i) => prove(["BARGE", "DOE"][i]!)(row));
  const inFull = next(first, lamps(`See ${QUOTING}; ${DOE}.`));
  expect(rowsOf(inFull.subDoc)).toEqual([`See ${QUOTING};`, `${DOE}. | DOE`, `Old: See ${BARGE}; | TO PLACE | BARGE`]);
  expect(inFull.warnings.join()).toContain("someone has to move their earlier sourcing to the right source: FN 1.");
  const gone = next(first, lamps(`See ${DOE}.`));
  expect([gone.warnings, rowsOf(gone.subDoc)[1]]).toEqual([[], `Old: See ${BARGE}; | NOT CITED | BARGE`]);
  const back = next(gone.subDoc, lamps(`See ${DOE}; ${QUOTING}.`));
  expect(rowsOf(back.subDoc)[2]).toBe(`Old: See ${BARGE}; | TO PLACE | BARGE`);
  expect(back.warnings.join()).toContain("someone has to move their earlier sourcing to the right source: FN 1.");
});

test("a case or a law that is still named in another source isn't called “no longer cited”", () => {
  const CASE = "Smith v. Jones, 500 U.S. 1, 5 (1991)";
  for (const [btl, now, old] of [
    [`See ${CASE}; Smith v. Jones, 500 U.S. 1, 9 (1991) (Roe, J., dissenting); ${DOE}.`, `See ${CASE}; ${DOE}.`, "B"],
    [`See 42 U.S.C. § 1983; ${CASE} (applying 42 U.S.C. § 1983).`, `See ${CASE} (applying 42 U.S.C. § 1983).`, "A"],
  ] as const) {
    const first = editRows(round1(lamps(btl)), (row, i) => prove("ABC"[i]!)(row));
    const second = next(first, lamps(now));
    expect(rowsOf(second.subDoc).filter((row) => row.startsWith("Old")).map((row) => row.split(" | ").slice(1))).toEqual([["TO PLACE", old]]);
    expect(second.warnings.join()).toContain("someone has to move their earlier sourcing to the right source: FN 1.");
  }
  // It comes back only in the brackets of another source.
  const gone = next(editRows(round1(lamps(`See ${DOE}; 42 U.S.C. § 1983.`)), (row, i) => prove("AB"[i]!)(row)), lamps(`See ${DOE}.`)).subDoc;
  expect(rowsOf(gone)[1]).toBe("Old: 42 U.S.C. § 1983. | NOT CITED | B");
  for (const now of [`See ${DOE}; ${CASE} (applying § 1983).`, `See ${DOE} (applying § 1983).`]) expect(rowsOf(next(gone, lamps(now)).subDoc).at(-1)).toBe("Old: 42 U.S.C. § 1983. | TO PLACE | B");
});

test("sourcing for a source that is no longer cited is marked for someone to place when a new source may be that one", () => {
  const second = next(editRow(round1(lamps(`See ${DOE}; ${MOSS}.`)), 1, prove("MOSS")), lamps(`See ${DOE}.`));
  expect([second.warnings, rowsOf(second.subDoc)]).toEqual([[], [`See ${DOE}.`, `Old: ${MOSS}. | NOT CITED | MOSS`]]);
  // Another source.
  const third = next(second.subDoc, lamps(`See ${DOE}; ${SMITH}.`));
  expect([third.warnings, rowsOf(third.subDoc)]).toEqual([[], [`See ${DOE};`, `${SMITH}.`, `Old: ${MOSS}. | NOT CITED | MOSS`]]);
  // The same one, back again.
  const fourth = next(third.subDoc, lamps(`See ${DOE}; ${SMITH}; ${MOSS}.`));
  expect(fourth.warnings.join()).toContain("someone has to move their earlier sourcing to the right source: FN 1.");
  expect(rowsOf(fourth.subDoc)).toEqual([`See ${DOE};`, `${SMITH};`, `${MOSS}.`, `Old: ${MOSS}. | TO PLACE | MOSS`]);
});

for (const now of [`See ${DOE}, and ${MOSS}.`, `See ${DOE} (quoting ${MOSS}).`]) {
  test(`the same when it is back inside another source: ${now}`, () => {
    const second = next(editRows(round1(lamps(`See ${DOE}; ${MOSS}.`)), (row, i) => prove(["DOE", "MOSS"][i]!)(row)), lamps(`See ${DOE}.`)).subDoc;
    expect(rowsOf(second)).toEqual([`See ${DOE}. | DOE`, `Old: ${MOSS}. | NOT CITED | MOSS`]);
    const third = next(second, lamps(now));
    expect(third.warnings.join()).toContain("someone has to move their earlier sourcing to the right source: FN 1.");
    expect(rowsOf(third.subDoc)).toContain(`Old: ${MOSS}. | TO PLACE | MOSS`);
  });
}

test("a highlight stays on the words of a source that are still there", () => {
  const highlight = (row: string) => row.replace(/(BTL part 1 of 1<.*?)<w:r>(<w:t[^>]*>)(See Jane Doe)/s, '$1<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr>$2$3');
  let subDoc = editRow(round1(lamps(`See ${DOE}.`)), 0, highlight);
  for (const page of ["12", "14"]) {
    subDoc = next(subDoc, lamps(`See ${DOE.replace("9 (", `${page} (`)}.`)).subDoc;
    const [part] = readBack(subDoc, { hasSourcing: true, showFormatting: true })[0]!.sources.map(({ fields }) => fields["BTL part 1 of 1"]?.[0] ?? fields.BTL![0]);
    expect(part).toBe(`{highlight=yellow:See Jane Doe, Lamps, 5 Inv. L. Rev. 4, }${page}{highlight=yellow: (1801).}`);
  }
});

test("a row for an old “Id.” says which source it cited", () => {
  const second = next(editRow(round1(lamps(`See ${DOE}; id. at 12; ${MOSS}.`)), 1, prove("DOE 12")), lamps(`See ${ROE}; id. at 12; ${MOSS}.`)).subDoc;
  const [, , , old] = sourcesOf(second);
  expect(seen(old!)).toBe("Old: id. at 12; | TO PLACE | DOE 12");
  expect(old!.fields["It cited"]).toEqual([DOE]);
  const third = next(second, ICE, lamps(`See ${ROE}; id. at 12; ${MOSS}.`)).subDoc;
  expect(sourcesOf(third, "FN 2")[3]!.fields).toEqual(old!.fields);
  for (const subDoc of [second, third]) expect([findDamage(subDoc), typed(subDoc)]).toEqual([[], ["DOE 12"]]);
});

test.describe("rows that people split", () => {
  /** The tool keeps a list without a signal in one row. */
  const LIST = lamps(`${ROE}; ${MOSS}.`);
  const withoutBookmarks = (row: string) => row.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  const only = (words: string) => (row: string) => row.replace(new RegExp(`(BTL part 1 of 1.*?)${ROE.replace(/[()]/g, "\\$&")}[^<]*`, "s"), `$1${words}`);
  const split = () => editRow(round1(LIST), 0, (row) => prove("ROE")(only(`${ROE};`)(row)) + prove("MOSS")(withoutBookmarks(only(`${MOSS}.`)(row))));

  test("each one follows its own source in every round", () => {
    let subDoc = split();
    for (const [btl, rows] of [
      [`${ROE}; ${MOSS}.`, [`${ROE}; | ROE`, `${MOSS}. | MOSS`]],
      [`See ${MOSS}; ${SMITH}; ${ROE}.`, [`See ${MOSS}; | CHECK | MOSS`, `${SMITH};`, `${ROE}. | ROE`]],
      [`See ${SMITH}; ${ROE}.`, [`See ${SMITH};`, `${ROE}. | ROE`, `Old: See ${MOSS}; | NOT CITED | MOSS`]],
      [`See ${SMITH}; ${ROE.replace("88", "90")}.`, [`See ${SMITH};`, `${ROE.replace("88", "90")}.`, `Old: ${ROE}. | TO PLACE | ROE`, `Old: See ${MOSS}; | TO PLACE | MOSS`]],
    ] as const) {
      subDoc = next(subDoc, ICE, lamps(btl)).subDoc;
      expect(rowsOf(subDoc, "FN 2")).toEqual(rows);
      expect(findDamage(subDoc)).toEqual([]);
      const ids = readSubDoc(subDoc).record.footnotes.flatMap(({ sources }) => sources.map(({ id }) => id));
      expect(new Set(ids).size).toBe(ids.length);
    }
  });

  test("a number of one of them changed that may not be a page", () => {
    const { subDoc, warnings } = next(split(), lamps(`${ROE}; ${MOSS.replace("7", "8")}.`));
    expect(warnings.join()).toContain("someone has to move their earlier sourcing to the right source: FN 1.");
    expect(rowsOf(subDoc)).toEqual([`${ROE}; | ROE`, `${MOSS.replace("7", "8")}.`, `Old: ${MOSS}. | TO PLACE | MOSS`]);
  });

  test("when people split a comparison, only the row whose words changed has proof to check", () => {
    const COMPARE = `Compare ${SMITH}, with ${DOE}.`;
    const only = (words: string) => (row: string) => row.replace(/(BTL part 1 of 1.*?)Compare [^<]*/s, `$1${words}`);
    const signed = sign("Ana", "Oct 6, 2026");
    let subDoc = editRow(round1(lamps(COMPARE)), 0, (row) => signed(prove("SMITH")(only(`Compare ${SMITH},`)(row))) + signed(prove("DOE")(withoutBookmarks(only(`with ${DOE}.`)(row)))));
    const [another, third] = [COMPARE.replace("9 (", "12 ("), COMPARE.replace("9 (", "14 (")];
    for (const btl of [another, another, third]) {
      subDoc = next(subDoc, lamps(btl)).subDoc;
      // The rows stay split, and nothing says that someone changed them.
      expect(rowsOf(subDoc)).toEqual([`Compare ${SMITH}, | SMITH`, `with ${btl.split(", with ")[1]!} | CHECK | DOE`]);
      expect(findDamage(subDoc)).toEqual([]);
    }
    // When both halves changed, nothing shows where to cut.
    const both = next(subDoc, lamps(third.replace("47 (", "49 (").replace("14 (", "15 ("))).subDoc;
    const whole = third.replace("47 (", "49 (").replace("14 (", "15 (");
    for (const file of [both, next(both, ICE, lamps(whole)).subDoc]) expect(rowsOf(file, file === both ? "FN 1" : "FN 2")).toEqual([`${whole} | CHECK | SMITH`, `${whole} | CHECK | DOE`]);
    const other = next(subDoc, lamps(`Compare ${SMITH}, with ${MOSS}.`));
    expect(other.warnings.join()).toContain("someone has to move their earlier sourcing to the right source: FN 1.");
    expect(sourcesOf(other.subDoc)[0]!.proof.filter((line) => /SMITH|DOE/.test(line))).toEqual([]);
    // Both halves of the old one say what to do, once each.
    for (const file of [other.subDoc, next(other.subDoc, ICE, lamps(`Compare ${SMITH}, with ${MOSS}.`)).subDoc]) {
      const old = rowsOf(file, file === other.subDoc ? "FN 1" : "FN 2").slice(1);
      expect(old.map((row) => row.split(" | ").slice(1))).toEqual([["TO PLACE", "SMITH"], ["TO PLACE", "DOE"]]);
      // The words that are left of a part count as typed until the next round reads them.
      expect(typed(file).filter((line) => !String(line).startsWith("Old BTL part")).sort()).toEqual(["DOE", "SMITH"]);
    }
  });

  test("a split citation stays split when only the source behind it is added, changed or removed", () => {
    const COMPARE = `Compare ${SMITH}, with ${DOE}.`;
    const [see, other] = [` See also ${MOSS}.`, " See also Nina Hale, Ice 9 (1807)."];
    const only = (words: string) => (row: string) => row.replace(/(BTL part 1 of \d.*?)Compare [^<]*/s, `$1${words}`);
    for (const drafts of [["", see, see, other, "", ""], [see, see, other, "", see, see]]) {
      let subDoc = editRow(round1(lamps(COMPARE + drafts[0]!)), 0, (row) => prove("SMITH")(only(`Compare ${SMITH},`)(row)) + prove("DOE")(withoutBookmarks(only(`with ${DOE}.`)(row))));
      for (const behind of drafts.slice(1)) {
        subDoc = next(subDoc, lamps(COMPARE + behind)).subDoc;
        expect(rowsOf(subDoc).slice(0, 2)).toEqual([`Compare ${SMITH}, | SMITH`, `with ${DOE}. | DOE`]);
        expect(findDamage(subDoc)).toEqual([]);
      }
      // The line about the proof is on the half that changed.
      const page = COMPARE.replace("9 (", "12 (");
      expect(rowsOf(next(subDoc, lamps(page + drafts.at(-1)!)).subDoc).slice(0, 2)).toEqual([`Compare ${SMITH}, | SMITH`, `with ${DOE.replace("9 (", "12 (")}. | CHECK | DOE`]);
    }
  });

  for (const [change, now, halves] of [
    ["one page to several", "at 8–9, with", ["Compare Roe, Glass, at 8–9,", "with Moss, Wax, at 5"]],
    ["a digit more", "at 88, with", ["Compare Roe, Glass, at 88,", "with Moss, Wax, at 5"]],
  ] as const) {
    test(`a page at the very end of a half that people cut without its comma: ${change}`, () => {
      const BTL = "Compare Roe, Glass, at 8, with Moss, Wax, at 5.";
      const only = (words: string) => (row: string) => row.replace(/(BTL part 1 of 1.*?)Compare [^<]*/s, `$1${words}`);
      let subDoc = editRow(round1(lamps(BTL)), 0, (row) => prove("ROE")(only("Compare Roe, Glass, at 8")(row)) + prove("MOSS")(withoutBookmarks(only("with Moss, Wax, at 5")(row))));
      for (let round = 2; round < 5; round++) {
        subDoc = next(subDoc, lamps(BTL.replace("at 8, with", now))).subDoc;
        expect(rowsOf(subDoc)).toEqual([`${halves[0]} | CHECK | ROE`, `${halves[1]} | MOSS`]);
      }
      const last = next(subDoc, lamps(BTL.replace("at 8, with", now).replace("at 5", "at 55"))).subDoc;
      expect(rowsOf(last)[1]).toBe("with Moss, Wax, at 55. | CHECK | MOSS");
    });
  }

  test("a citation cut in the middle stays whole, and nothing is lost", () => {
    const [first, rest] = [ROE.slice(0, 12), `${ROE.slice(12)}; ${MOSS}.`];
    const before = editRow(round1(LIST), 0, (row) => prove("ONE")(only(first)(row)) + prove("TWO")(withoutBookmarks(only(rest)(row))));
    const { subDoc } = next(before, lamps(`${ROE}; ${MOSS.replace("7", "8")}.`));
    expect(readWords(subDoc).join("\n")).toMatch(/ONE[^]*TWO/);
    expect(findDamage(subDoc)).toEqual([]);
  });
});

const pairs = function* (count: number): Iterable<[string, RandomPair]> {
  for (let seed = 1; seed <= count; seed++) yield [`${seed}`, makeRandomPair(seed, 40, true)];
};

test("in random drafts, no source gets the proof of another one", () => {
  test.setTimeout(120_000);
  const { wrong, counts } = countPlaced(pairs(150));
  expect(wrong).toEqual([]);
  const sum = (of: "all" | "matched") => Object.values(counts).reduce((total, one) => total + one[of], 0);
  // Without matched sources, all of these would be left for someone to place.
  expect(sum("all")).toBeGreaterThan(4000);
  expect(sum("matched") / sum("all")).toBeGreaterThan(0.5);
});

test("in random sub docs, every proof and finished sign-off is there once and beside its own source, also in a third round", () => {
  test.setTimeout(120_000);
  for (const [name, { before, now, cited }] of pairs(5)) {
    const files = [before, now].map((all) => draftOf(...all.map(({ atl, btl }) => `${atl} | ${btl}`)));
    let subDoc = createSubDoc({ draft: files[0]! }).subDoc;
    const works: Set<number>[] = [];
    readBack(subDoc).forEach(({ sources }, i) => works.push(...worksIn(sources.map((source) => ({ text: textOf(source, before[i]!.btl, sources.length) })), cited.before[i]!)));
    subDoc = editRows(subDoc, (row, i) => sign(`Signer ${i}`, "Oct 6, 2026")(prove(`Proof ${i}`)(row)));
    for (const [round, file] of [files[1]!, files[0]!].entries()) {
      subDoc = createSubDoc({ draft: file, previousSubDoc: subDoc }).subDoc;
      const [footnotes, truth] = round === 0 ? [now, cited.now] : [before, cited.before];
      const found: number[] = [];
      readBack(subDoc, { hasSourcing: true }).forEach(({ heading, section, sources }, i) => {
        const live = section ? [] : sources.filter((source) => sources.length === 1 || !partOf(source)[0].startsWith("Old"));
        const inRows = section ? [] : worksIn(live.map((source) => ({ text: textOf(source, footnotes[i]!.btl, live.length) })), truth[i]!);
        for (const source of sources) {
          const signers = source.signOffs.filter(({ job, date }) => job === "CC" && date === "Oct 6, 2026").map(({ who }) => who.replace("Signer", "Proof"));
          const proofs = source.proof.filter((one) => one.startsWith("Proof "));
          expect(signers, `${name}, round ${round + 2}, ${heading}`).toEqual(proofs);
          for (const line of proofs) {
            const nth = Number(line.slice(6));
            found.push(nth);
            const row = live.indexOf(source);
            if (row >= 0) expect([...works[nth]!].filter((work) => !inRows[row]!.has(work)), `${name}, round ${round + 2}, ${heading}, ${line}`).toEqual([]);
          }
        }
      });
      expect(found.sort((a, b) => a - b)).toEqual(works.map((_, i) => i));
      expect(findDamage(subDoc)).toEqual([]);
    }
  }
});

/** The part of a row, with the space after it that Word doesn't show. */
function textOf(source: SeenSource, btl: string, count: number): string {
  const words = Object.entries(source.fields).find(([name]) => /BTL part/.test(name))?.[1][0] ?? btl;
  return count > 1 && !btl.endsWith(words) ? `${words} ` : words;
}
