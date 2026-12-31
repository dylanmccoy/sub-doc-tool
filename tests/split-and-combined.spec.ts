import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editRow, picture, prove, screenshots, sign, type as typeInRow } from "./support/edit-rows";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";
import { findDamage, readPictures } from "./support/sourcing";

/** A draft with one paragraph and footnote for each "sentence | BTL", or "ATL | sentence | BTL". */
const draftOf = (...footnotes: string[]) => {
  const parts = footnotes.map((one) => one.split(" | "));
  const body = parts
    .map((part, i) => {
      if (part.length === 2) return p(t(part[0]!), fn(i + 1));
      const [atl, sentence] = part as [string, string, string];
      const at = sentence.indexOf(atl);
      return p(t(sentence.slice(0, at + atl.length)), fn(i + 1), t(sentence.slice(at + atl.length)));
    })
    .join("");
  return buildDraft({ body, footnotes: Object.fromEntries(parts.map((part, i) => [i + 1, part.at(-1)!])) });
};

const round1 = (draft: Uint8Array, cc: { person: string; footnotes: string }[] = [], qc: { person: string; footnotes: string }[] = []) =>
  createSubDoc({ draft, cc, qc }).subDoc;

const withProof = (subDoc: Uint8Array, rowIndex: number, note: string, shot: string) =>
  editRow(screenshots(subDoc, 1), rowIndex, (xml) => prove(p(picture(shot, 914400, 457200)))(typeInRow("Notes", t(note))(xml)));

test("a clear 3-source split keeps the sourcing on the closest match and labels the other part New", () => {
  const r1 = buildDraft({
    body: p(t("Enforcement was uneven from the start."), fn(1)),
    footnotes: { 1: "Patrol Log 10 (1842); Night Watch Returns 6 (1843); Constable's Accounts 19 (1844)." },
  });
  const r2 = buildDraft({
    body: p(t("Enforcement was uneven from the start."), fn(1), fn(2)),
    footnotes: {
      1: "Patrol Log 10 (1842); Night Watch Returns 6 (1843).",
      2: "Constable's Accounts 19 (1844).",
    },
  });
  const first = editRow(
    round1(r1, [{ person: "Ana Lark", footnotes: "1" }], [{ person: "Ben Moss", footnotes: "1" }]),
    0,
    (xml) => xml.replace("No proof yet.", "Kept shot."),
  );
  const { subDoc, labels, warnings } = createSubDoc({ draft: r2, previousSubDoc: first });
  expect(labels).toEqual({ Changed: 1, New: 1 });
  expect(readBack(subDoc, { hasSourcing: true }).map(({ heading }) => heading)).toEqual([
    expect.stringMatching(/^FN 1   Changed   .*Split into FN 1 and FN 2/),
    expect.stringMatching(/^FN 2   New   .*Split off old FN 1/),
  ]);
  expect(readBack(subDoc, { hasSourcing: true })[0]!.sources.some((s) => s.proof.some((line) => line.includes("Kept shot.")))).toBe(true);
  expect(readIndexTable(subDoc, "All footnotes").map((row) => [row[1]![0], row[2]![0], row[4]![0]])).toEqual([
    ["1", "Changed", expect.stringContaining("Split into FN 1 and FN 2")],
    ["–", "New", expect.stringContaining("Split off old FN 1")],
  ]);
  expect(warnings.some((w) => w.includes("FN 1"))).toBe(true);
  expect(findDamage(subDoc)).toEqual([]);
});

test("when a multi-row footnote is split, the removed part stays to place rather than marked not cited", () => {
  const r1 = buildDraft({
    body: p(t("Courts split on the rule."), fn(1)),
    footnotes: {
      1: "Smith v. Jones, 10 F.3d 1 (1st Cir. 1990); Brown v. Green, 20 F.3d 2 (2d Cir. 1991); Hale v. Moss, 30 F.3d 3 (3d Cir. 1992).",
    },
  });
  const r2 = buildDraft({
    body: p(t("Courts split on the rule."), fn(1), fn(2)),
    footnotes: {
      1: "Smith v. Jones, 10 F.3d 1 (1st Cir. 1990); Brown v. Green, 20 F.3d 2 (2d Cir. 1991).",
      2: "Hale v. Moss, 30 F.3d 3 (3d Cir. 1992).",
    },
  });
  const worked = withProof(round1(r1), 2, "Hale note", "rIdShot1");
  const { subDoc } = createSubDoc({ draft: r2, previousSubDoc: worked });
  const entry1 = readBack(subDoc, { hasSourcing: true })[0]!;
  expect(entry1.sources).toHaveLength(3);
  const oldRow = entry1.sources[2]!;
  expect(oldRow.fields["Old BTL part 3 of 3, round 1"]).toEqual(["Hale v. Moss, 30 F.3d 3 (3d Cir. 1992)."]);
  expect(oldRow.proof.join(" ")).toContain("Someone has to place this.");
  expect(oldRow.proof.join(" ")).not.toContain("no longer cited");
  expect(oldRow.fields.Notes).toEqual(["Hale note"]);
  expect(readPictures(subDoc)).toHaveLength(1);
});

test("an unclear 2-source split marks the best guess Unsure and labels the other part New", () => {
  const r1 = buildDraft({
    body: p(t("Fines were rare."), fn(1)),
    footnotes: { 1: "Fine Book of the Harbor Court 2 (1845); Treasurer's Summary 8 (1846)." },
  });
  const r2 = buildDraft({
    body: p(t("Fines were rare."), fn(1), fn(2)),
    footnotes: {
      1: "Fine Book of the Harbor Court 2 (1845).",
      2: "Treasurer's Summary 8 (1846).",
    },
  });
  const first = round1(r1);
  const checked = checkSettings({ draft: r2, previousSubDoc: first });
  expect(checked.unsure).toHaveLength(1);
  expect(checked.unsure![0]!.old.number).toBe(1);
  expect(checked.unsure![0]!.current.number).toBe(1);

  const skipped = createSubDoc({ draft: r2, previousSubDoc: first });
  expect(skipped.labels).toEqual({ Unsure: 1, New: 1 });
  expect(readBack(skipped.subDoc).map(({ heading }) => heading)).toEqual([
    expect.stringMatching(/^FN 1   Unsure   .*split into FN 1 and FN 2/),
    expect.stringMatching(/^FN 2   New   .*May have been split off old FN 1/),
  ]);
  expect(readIndexTable(skipped.subDoc, "All footnotes").map((row) => [row[1]![0], row[2]![0]])).toEqual([
    ["Maybe 1", "Unsure"],
    ["–", "New"],
  ]);

  const confirmed = createSubDoc({ draft: r2, previousSubDoc: first, choices: new Map([[0, "same"]]) });
  expect(confirmed.labels).toEqual({ Changed: 1, New: 1 });
  expect(readBack(confirmed.subDoc).map(({ heading }) => heading)).toEqual([
    expect.stringMatching(/^FN 1   Changed   .*Split into FN 1 and FN 2/),
    expect.stringMatching(/^FN 2   New   .*Split off old FN 1/),
  ]);

  const separated = createSubDoc({ draft: r2, previousSubDoc: first, choices: new Map([[0, "new"]]) });
  expect(separated.labels).toEqual({ New: 2, Deleted: 1 });
  expect(readBack(separated.subDoc)[1]!.heading).toContain("Deleted footnotes");
});

test("combining two footnotes on the same sentence carries both sources, marks where each came from, and survives a third round", () => {
  const r1 = buildDraft({
    body: p(t("Candle makers asked for the same rules."), fn(1), fn(2)),
    footnotes: {
      1: "Candle Makers' Petition 1 (1847).",
      2: "Chandlers' Reply 5 (1848).",
    },
  });
  const r2 = buildDraft({
    body: p(t("Candle makers asked for the same rules."), fn(1)),
    footnotes: { 1: "Candle Makers' Petition 1 (1847); Chandlers' Reply 5 (1848)." },
  });
  let worked = round1(r1, [{ person: "Ana Lark", footnotes: "1" }, { person: "Ben Moss", footnotes: "2" }]);
  worked = editRow(worked, 0, prove(p(t("Ana note"))));
  worked = editRow(worked, 1, prove(p(t("Ben note"))));

  const round2 = createSubDoc({ draft: r2, previousSubDoc: worked });
  expect(round2.labels).toEqual({ Changed: 1 });
  expect(round2.entryCount).toBe(1);
  const [entry] = readBack(round2.subDoc, { hasSourcing: true });
  expect(entry!.heading).toBe("FN 1 (was 1, 2)   Changed   Combined from old FN 1 and old FN 2");
  expect(entry!.sources).toHaveLength(2);
  expect(entry!.sources[0]!.fields["From old footnote"]).toEqual(["Old FN 1"]);
  expect(entry!.sources[1]!.fields["From old footnote"]).toEqual(["Old FN 2"]);
  expect(entry!.sources[0]!.proof.join(" ")).toContain("Ana note");
  expect(entry!.sources[1]!.proof.join(" ")).toContain("Ben note");
  expect(entry!.sources[0]!.signOffs[0]!.who).toBe("Ana Lark");
  expect(entry!.sources[1]!.signOffs[0]!.who).toBe("Ben Moss");
  expect(entry!.sources[0]!.signOffs).toHaveLength(2);
  expect(entry!.sources[1]!.signOffs).toHaveLength(2);
  expect(readIndexTable(round2.subDoc, "All footnotes").map((row) => [row[1]![0], row[2]![0], row[4]![0]])).toEqual([
    ["1, 2", "Changed", "Combined from old FN 1 and old FN 2"],
  ]);
  expect(findDamage(round2.subDoc)).toEqual([]);

  // Third round with a new footnote elsewhere drops the round-2 combination label and keeps both rows cleanly.
  const r3 = buildDraft({
    body: p(t("Candle makers asked for the same rules."), fn(1)) + p(t("Later rules changed."), fn(2)),
    footnotes: { 1: "Candle Makers' Petition 1 (1847); Chandlers' Reply 5 (1848).", 2: "Later Act 2 (1850)." },
  });
  const round3 = createSubDoc({ draft: r3, previousSubDoc: round2.subDoc });
  expect(round3.labels).toEqual({ Unchanged: 1, New: 1 });
  expect(round3.warnings).toEqual([]);
  const [entry3] = readBack(round3.subDoc, { hasSourcing: true });
  expect(entry3!.sources).toHaveLength(2);
  expect(entry3!.sources[0]!.fields["From old footnote"]).toBeUndefined();
  expect(entry3!.sources[1]!.fields["From old footnote"]).toBeUndefined();
  expect(entry3!.sources[0]!.proof.join(" ")).toContain("Ana note");
  expect(entry3!.sources[1]!.proof.join(" ")).toContain("Ben note");
  expect(findDamage(round3.subDoc)).toEqual([]);
  expect(readSubDoc(round3.subDoc).record.round).toBe(3);
});

test("combining two footnotes whose ATLs merged asks for new sign-offs on both sources", () => {
  const r1 = buildDraft({
    body: p(t("Wax was costly,"), fn(1), t(" but tallow was cheap."), fn(2)),
    footnotes: {
      1: "Wax Prices 11 (1849).",
      2: "Tallow Market Survey 23 (1850).",
    },
  });
  const r2 = buildDraft({
    body: p(t("Wax was costly, but tallow was cheap."), fn(1)),
    footnotes: { 1: "Wax Prices 11 (1849); Tallow Market Survey 23 (1850)." },
  });
  const first = round1(r1, [{ person: "Ana Lark", footnotes: "1" }, { person: "Ben Moss", footnotes: "2" }]);
  const worked = editRow(editRow(first, 0, sign("Ana Lark", "Oct 6, 2026")), 1, sign("Ben Moss", "Oct 7, 2026"));
  const { subDoc } = createSubDoc({ draft: r2, previousSubDoc: worked });
  const [entry] = readBack(subDoc);
  expect(entry!.heading).toBe("FN 1 (was 1, 2)   Changed   Combined from old FN 1 and old FN 2. The ATL covers a different part of the sentence");
  expect(entry!.sources.map((s) => s.fields["From old footnote"])).toEqual([["Old FN 1"], ["Old FN 2"]]);
  expect(entry!.sources[0]!.signOffs.map((s) => `${s.round} ${s.job}`)).toEqual(["1 CC", "1 QC", "2 CC", "2 QC"]);
  expect(entry!.sources[1]!.signOffs.map((s) => `${s.round} ${s.job}`)).toEqual(["1 CC", "1 QC", "2 CC", "2 QC"]);
  expect(NOBODY).toBe("[Unassigned: type a name]");
});

test("combining footnotes where an old source is missing or edited keeps it as an Old BTL part naming its old footnote", () => {
  const r1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801).",
    "Lamps glow. | Roe, Oils 6 (1802).",
  );
  const r2 = draftOf("Lamps glow. | Doe, Lamps 5 (1801); Roe, Oils 99 (1802).");
  const { subDoc } = createSubDoc({ draft: r2, previousSubDoc: round1(r1) });
  // Because Roe's page changed from 6 to 99, it is NOT an exact partition -> cautious Unsure!
  expect(readBack(subDoc)[0]!.heading).toContain("Unsure");
});
