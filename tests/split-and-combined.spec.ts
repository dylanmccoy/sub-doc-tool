import { expect, test } from "@playwright/test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editRow, picture, prove, ROW, screenshots, sign, type as typeInRow } from "./support/edit-rows";
import { readBack, readIndexTable } from "./support/read-back";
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
  expect(readBack(separated.subDoc)[0]!.heading).toContain("Deleted footnotes");
  expect(readBack(separated.subDoc)[1]!.heading).toContain("Deleted footnotes");
  expect(readBack(separated.subDoc)[2]!.heading).toContain("Deleted");
});

test("a clear 3-source split stays Changed when a cross-reference points to a footnote matched as edited", () => {
  const r1 = buildDraft({
    body:
      p(t("Oil became costly."), fn(1)) +
      p(t("Lanterns were taxed heavily in coastal towns."), fn(2)) +
      p(t("Harbor inspections happened every spring."), fn(3)),
    footnotes: {
      1: "Oil Report 4 (1800).",
      2: "Lamp Act 10 (1801), citing Oil Report (n 1).",
      3: "Patrol Log 10 (1842); Constable's Accounts, supra note 2, at 19; Night Watch Returns 6 (1843).",
    },
  });
  const r2 = buildDraft({
    body:
      p(t("A new tax began."), fn(1)) +
      p(t("Oil became costly."), fn(2)) +
      p(t("Lanterns were taxed heavily in coastal towns."), fn(3)) +
      p(t("Harbor inspections happened every spring."), fn(4), fn(5)),
    footnotes: {
      1: "Tax Notice 3 (1800).",
      2: "Oil Report 4 (1800).",
      3: "Lamp Act 10 (1801), citing Oil Report (n 2).",
      4: "Patrol Log 10 (1842); Constable's Accounts, supra note 3, at 19.",
      5: "Night Watch Returns 6 (1843).",
    },
  });
  const { labels } = createSubDoc({ draft: r2, previousSubDoc: round1(r1) });
  expect(labels.Unsure).toBeUndefined();
  expect(labels.Changed).toBe(1);
  expect(labels.Minor).toBe(1);
  expect(labels.Renumbered).toBe(1);
  expect(labels.New).toBe(2);
});

test("a 3-source split stays Unsure when a cross-reference points to a footnote whose source was replaced", () => {
  const r1 = buildDraft({
    body:
      p(t("Lanterns were taxed heavily in coastal towns."), fn(1)) +
      p(t("Harbor inspections happened every spring."), fn(2)),
    footnotes: {
      1: "Lamp Act 10 (1801).",
      2: "Patrol Log 10 (1842); Constable's Accounts, supra note 1, at 19; Night Watch Returns 6 (1843).",
    },
  });
  const r2 = buildDraft({
    body:
      p(t("A new tax began."), fn(1)) +
      p(t("Lanterns were taxed heavily in coastal towns."), fn(2)) +
      p(t("Harbor inspections happened every spring."), fn(3), fn(4)),
    footnotes: {
      1: "Tax Notice 3 (1800).",
      2: "Harbor Charter 5 (1802).",
      3: "Patrol Log 10 (1842); Constable's Accounts, supra note 2, at 19.",
      4: "Night Watch Returns 6 (1843).",
    },
  });
  const { labels } = createSubDoc({ draft: r2, previousSubDoc: round1(r1) });
  expect(labels.Unsure).toBe(1);
});

test("a 3-source split stays Unsure when a cross-reference number was left stale after renumbering", () => {
  const r1 = buildDraft({
    body:
      p(t("Lanterns were taxed heavily in coastal towns."), fn(1)) +
      p(t("Harbor inspections happened every spring."), fn(2)),
    footnotes: {
      1: "Lamp Act 10 (1801).",
      2: "Patrol Log 10 (1842); Constable's Accounts, supra note 1, at 19; Night Watch Returns 6 (1843).",
    },
  });
  const r2 = buildDraft({
    body:
      p(t("A new tax began."), fn(1)) +
      p(t("Lanterns were taxed heavily in coastal towns."), fn(2)) +
      p(t("Harbor inspections happened every spring."), fn(3), fn(4)),
    footnotes: {
      1: "Tax Notice 3 (1800).",
      2: "Lamp Act 10 (1801).",
      3: "Patrol Log 10 (1842); Constable's Accounts, supra note 1, at 19.",
      4: "Night Watch Returns 6 (1843).",
    },
  });
  const { labels } = createSubDoc({ draft: r2, previousSubDoc: round1(r1) });
  expect(labels.Unsure).toBe(1);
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
});

test("an edited citation on the same sentence is not combined and falls back to Unsure", () => {
  const r1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801).",
    "Lamps glow. | Roe, Oils 6 (1802).",
  );
  const r2 = draftOf("Lamps glow. | Doe, Lamps 5 (1801); Roe, Oils 99 (1802).");
  const { subDoc } = createSubDoc({ draft: r2, previousSubDoc: round1(r1) });
  expect(readBack(subDoc)[0]!.heading).toContain("Unsure");
});

test("when a combined footnote keeps an unmatched old source, its Old BTL part names its old footnote", () => {
  const r1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, supra note 3.",
    "Lamps glow. | Poe, Oils 7 (1803).",
    "Old note. | Old Source 1 (1799).",
  );
  const r2 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, supra note 3; Poe, Oils 7 (1803).",
    "Old note. | Replaced Source 8 (1860).",
  );
  const worked = withProof(round1(r1), 0, "Old note 1 proof", "rIdShot1");
  const { subDoc } = createSubDoc({ draft: r2, previousSubDoc: worked });
  const [entry] = readBack(subDoc, { hasSourcing: true });
  expect(entry!.heading).toContain("Combined from old FN 1 and old FN 2");
  const oldPartRow = entry!.sources.find((s) => Object.keys(s.fields).some((k) => k.startsWith("Old BTL part")));
  expect(oldPartRow).toBeDefined();
  expect(Object.keys(oldPartRow!.fields).find((k) => k.startsWith("Old BTL part"))).toBe("Old BTL part 1 of 1, round 1 (from old FN 1)");
  expect(oldPartRow!.fields.Notes).toEqual(["Old note 1 proof"]);
  expect(oldPartRow!.proof.join(" ")).toContain("Someone has to place this.");
  expect(readPictures(subDoc)).toHaveLength(1);
});

test("a combined footnote that matches a deleted footnote from an earlier round is Unsure and points to Deleted footnotes", () => {
  const r1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801).",
    "Lamps glow. | Roe, Oils 6 (1802).",
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, Oils 6 (1802).",
  );
  const r2 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801).",
    "Lamps glow. | Roe, Oils 6 (1802).",
  );
  const r3 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, Oils 6 (1802).",
  );
  const s1 = round1(r1);
  const s2 = createSubDoc({ draft: r2, previousSubDoc: s1 }).subDoc;
  const s3 = createSubDoc({ draft: r3, previousSubDoc: s2 });
  expect(s3.labels).toEqual({ Unsure: 1 });
  const [entry] = readBack(s3.subDoc);
  expect(entry!.heading).toContain("Unsure");
  expect(entry!.heading).not.toContain("(was 1, 2)");
  expect(entry!.heading).toContain("Deleted footnotes");
  expect(entry!.heading).toContain("old FN 1 and old FN 2");
  expect(readIndexTable(s3.subDoc, "All footnotes")[0]![1]).toEqual(["Maybe 1, 2"]);
});

test("a split-off footnote that matches a deleted footnote from an earlier round is Unsure and points to Deleted footnotes", () => {
  const r1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, Oils 6 (1802); Poe, Wicks 7 (1803).",
    "Lamps glow. | Poe, Wicks 7 (1803).",
  );
  const r2 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, Oils 6 (1802); Poe, Wicks 7 (1803).",
  );
  const r3 = buildDraft({
    body: p(t("Lamps glow."), fn(1), fn(2)),
    footnotes: {
      1: "Doe, Lamps 5 (1801); Roe, Oils 6 (1802).",
      2: "Poe, Wicks 7 (1803).",
    },
  });
  const s1 = round1(r1);
  const s2 = createSubDoc({ draft: r2, previousSubDoc: s1 }).subDoc;
  const s3 = createSubDoc({ draft: r3, previousSubDoc: s2 });
  const entries = readBack(s3.subDoc);
  expect(entries[1]!.heading).toContain("Unsure");
  expect(entries[1]!.heading).toContain("Deleted footnotes");
  expect(entries[1]!.heading).toContain("old FN 1");
});

test("a split or combination with a cross-reference rewritten to another footnote is flagged safely", () => {
  // Split where supra note 3 changed to supra note 6 (pointing to a different footnote).
  const splitR1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, supra note 3; Poe, Oils 7 (1803).",
    "Wax melts. | Wax Source 2 (1800).",
    "Old note. | Old Source 1 (1799).",
    "Other note. | Different Source 9 (1850).",
  );
  const splitR2 = buildDraft({
    body: p(t("Lamps glow."), fn(1), fn(2)) + p(t("Wax melts."), fn(3)) + p(t("Ice cracks."), fn(4)) + p(t("Old note."), fn(5)) + p(t("Other note."), fn(6)),
    footnotes: {
      1: "Doe, Lamps 5 (1801); Roe, supra note 6.",
      2: "Poe, Oils 7 (1803).",
      3: "Wax Source 2 (1800).",
      4: "Ice Source 3 (1801).",
      5: "Old Source 1 (1799).",
      6: "Different Source 9 (1850).",
    },
  });
  const splitRes = createSubDoc({ draft: splitR2, previousSubDoc: round1(splitR1) });
  expect(readBack(splitRes.subDoc)[0]!.heading).toContain("Unsure");

  // Combination where a cross-reference changed to point to a different footnote reports why sign-offs are requested.
  const comboR1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, supra note 3.",
    "Lamps glow. | Poe, Oils 7 (1803).",
    "Old note. | Old Source 1 (1799).",
    "Other note. | Different Source 9 (1850).",
  );
  const comboR2 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801); Roe, supra note 3; Poe, Oils 7 (1803).",
    "Old note. | Replaced Source 8 (1860).",
    "Other note. | Different Source 9 (1850).",
  );
  const comboFirst = editRow(round1(comboR1, [{ person: "Ana Lark", footnotes: "1" }]), 0, sign("Ana Lark", "Oct 6, 2026"));
  const comboRes = createSubDoc({ draft: comboR2, previousSubDoc: comboFirst });
  const [comboEntry] = readBack(comboRes.subDoc);
  expect(comboEntry!.heading).toContain("Combined from old FN 1 and old FN 2");
  expect(comboEntry!.heading).toContain("Note 3 may be a different footnote now");
  // The unmatched Roe, supra note 3 source gets a fresh round-2 sign-off row.
  expect(comboEntry!.sources[0]!.signOffs.map((s) => `${s.round} ${s.job}`)).toEqual(["2 CC", "2 QC"]);
});

test("a BTL highlight from the second combined footnote stays on that footnote's row and never jumps to the first", () => {
  const r1 = draftOf(
    "Lamps glow. | Smith, Lamps 5 (1801).",
    "Lamps glow. | Smith, Oils 6 (1802).",
  );
  const r2 = draftOf("Lamps glow. | Smith, Lamps 5 (1801); Smith, Oils 6 (1802).");
  const first = editRow(round1(r1), 1, (row) =>
    row.replace(
      "Smith, Oils 6 (1802).",
      'Smith</w:t></w:r><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">, Oils 6 (1802).',
    ),
  );
  const { subDoc } = createSubDoc({ draft: r2, previousSubDoc: first });
  const [entry] = readBack(subDoc, { hasSourcing: true, showFormatting: true });
  expect(entry!.sources).toHaveLength(2);
  const firstRow = JSON.stringify(entry!.sources[0]!.fields);
  const secondRow = JSON.stringify(entry!.sources[1]!.fields);
  expect(firstRow).not.toContain("highlight");
  expect(secondRow).toContain("highlight");
});

test("a sub doc comment on From old footnote stays with its Old BTL part row in round 3", () => {
  const r1 = draftOf(
    "Lamps glow. | Doe, Lamps 5 (1801).",
    "Lamps glow. | Roe, Oils 6 (1802).",
  );
  const r2 = draftOf("Lamps glow. | Doe, Lamps 5 (1801); Roe, Oils 6 (1802).");
  const r3 = draftOf("Lamps glow. | Doe, Lamps 5 (1801); Poe, Wicks 7 (1803).");
  const s2 = createSubDoc({ draft: r2, previousSubDoc: round1(r1) }).subDoc;
  // Add a sub doc comment anchored on the From old footnote value of row 1 (Old FN 2).
  const commented = editRow(s2, 1, (row) =>
    row.replace(
      "Old FN 2",
      '</w:t></w:r><w:commentRangeStart w:id="99"/><w:r><w:t xml:space="preserve">Old FN 2</w:t></w:r><w:commentRangeEnd w:id="99"/><w:r><w:commentReference w:id="99"/></w:r><w:r><w:t xml:space="preserve">',
    ),
  );
  const parts = unzipSync(commented);
  const commentsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="99" w:author="Ana" w:date="2026-10-08T00:00:00Z"><w:p><w:r><w:t>Check source</w:t></w:r></w:p></w:comment></w:comments>';
  const rels = strFromU8(parts["word/_rels/document.xml.rels"]!).replace(
    "</Relationships>",
    '<Relationship Id="rIdC99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>',
  );
  const types = strFromU8(parts["[Content_Types].xml"]!).replace(
    "</Types>",
    '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>',
  );
  const withComment = zipSync({ ...parts, "word/comments.xml": strToU8(commentsXml), "word/_rels/document.xml.rels": strToU8(rels), "[Content_Types].xml": strToU8(types) });
  const s3 = createSubDoc({ draft: r3, previousSubDoc: withComment }).subDoc;
  const docXml = strFromU8(unzipSync(s3)["word/document.xml"]!);
  const rows = docXml.slice(docXml.lastIndexOf("<w:tr><w:trPr><w:cantSplit/>", docXml.indexOf("FN 1 ATL"))).match(ROW) ?? [];
  const oldPartRow = rows.find((row) => row.includes("Old BTL part 2 of 2, round 2"));
  expect(oldPartRow).toBeDefined();
  expect(oldPartRow).toContain("commentReference");
  expect(rows.find((row) => row.includes("Doe, Lamps 5") && !row.includes("Old BTL part"))).not.toContain("commentReference");
});
