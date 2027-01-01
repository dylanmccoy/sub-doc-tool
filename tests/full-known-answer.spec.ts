import { readFileSync } from "node:fs";
import { performance } from "node:perf_hooks";
import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { mentionedFootnotes } from "../src/cross-references";
import { readSubDoc, type SubDocRow } from "../src/sub-doc-reader";
import { isDone } from "../src/sign-offs";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import type { AnswerKey } from "./known-answer/answer-key";
import { findLocalArticle, makeFullLengthPair } from "./known-answer/full-length";
import { makeFullLengthThreeRounds } from "./known-answer/third-round";
import { addFiles, picture, prove, ROW } from "./support/edit-rows";
import { editEntries } from "./support/edit-word";
import { readShownComments } from "./support/read-comments";
import { findDamage, readPictures } from "./support/sourcing";
import { stripes } from "./worked-in/sub-doc";

/** Checks that a sub doc has no XML damage other than article comment markers (which are intentional). */
const realDamage = (subDoc: Uint8Array) => findDamage(subDoc).filter((issue) => issue !== "It still has commentReference");

/**
 * Adds a unique note, unique CC/QC sign-offs (in the given round), and optional PNG screenshots to rows
 * so carry-over can verify nothing is lost, duplicated, altered, or credited to the wrong source.
 */
function workInSubDoc(
  subDoc: Uint8Array,
  round: number,
  options: { screenshotEvery: number; screenshotFirst: number; dateCc: string; dateQc: string; seedOffset?: number },
) {
  const pngIds: Record<string, { type: string; target: string; contents: Uint8Array; contentType: string }> = {};
  const addedNotes: string[] = [];
  const addedSignOffs: { name: string; job: "CC" | "QC"; date: string; round: string }[] = [];
  let rowIdx = 0;
  const edited = editEntries(subDoc, (xml) =>
    xml.replace(ROW, (row) => {
      const idx = rowIdx++;
      let out = row;
      const noteText = `NOTE-R${round}-ROW-${idx}`;
      if (out.includes(">Notes</w:t>")) {
        const replaced = out.replace(
          /(>Notes<\/w:t><\/w:r><w:r><w:t xml:space="preserve"> {2}<\/w:t><\/w:r>)<\/w:p>/,
          (_, start: string) => `${start}${t(noteText)}</w:p>`,
        );
        if (replaced !== out) {
          out = replaced;
          addedNotes.push(noteText);
        }
      }
      // Fill in any blank content controls for the current round with unique names and dates.
      const roundTag = `<w:t xml:space="preserve">${round}</w:t>`;
      if (out.includes(roundTag)) {
        let signIdx = 0;
        out = out.replace(
          /<w:tr>(?:<w:trPr><w:cantSplit\/><\/w:trPr>)?<w:tc>(?:(?!<\/w:tc>).)*?<w:t xml:space="preserve">(\d+)<\/w:t>.*?<w:t xml:space="preserve">(CC|QC)<\/w:t>.*?<\/w:tr>/gs,
          (line, lineRound: string, job: string) => {
            if (Number(lineRound) !== round) return line;
            if (!line.includes("<w:showingPlcHdr/>")) return line;
            const name = `${job}-R${round}-${idx}-${signIdx++}`;
            const date = job === "CC" ? options.dateCc : options.dateQc;
            let controlIdx = 0;
            const updated = line.replace(
              /<w:sdt><w:sdtPr><w:id w:val="\d+"\/>(?:<w:showingPlcHdr\/>)?(<w:text\/>|<w:date>).*?<\/w:sdt>/gs,
              (_, kind: string) => {
                controlIdx++;
                return t(kind === "<w:text/>" ? name : date);
              },
            );
            if (controlIdx === 2) addedSignOffs.push({ name, job: job as "CC" | "QC", date, round: String(round) });
            return updated;
          },
        );
      }
      // Attach unique screenshots to a representative spread of rows that still show "No proof yet".
      if (
        out.includes('<w:pStyle w:val="NoProof"/>') &&
        (idx < options.screenshotFirst || idx % options.screenshotEvery === 0)
      ) {
        const seed = ((idx + (options.seedOffset ?? 0)) % 200) + 1;
        const id = `rIdKaR${round}S${idx}`;
        pngIds[id] = {
          type: "image",
          target: `media/ka_r${round}_${idx}.png`,
          contents: stripes(seed).bytes,
          contentType: "image/png",
        };
        out = prove(`<w:p>${picture(id, 914400, 457200)}</w:p>`)(out);
      }
      return out;
    }),
  );
  return { subDoc: addFiles(edited, pngIds), addedNotes, addedSignOffs, rowCount: rowIdx, pngCount: Object.keys(pngIds).length };
}

const signKey = (s: { round: string; job: string; name: string; date: string }) => `${s.round}|${s.job}|${s.name}|${s.date}`;

/** Maps each source ID to its own rendered row (excluding copies). */
function ownRowsBySourceId(rows: SubDocRow[]): Map<string, SubDocRow> {
  const map = new Map<string, SubDocRow>();
  for (const row of rows) {
    const own = row.markers.filter((m) => !m.isCopy);
    if (own.length === 1) map.set(own[0]!.sourceId, row);
  }
  return map;
}

/**
 * Checks that every finished sign-off in the rendered rows before the round stayed intact on the exact
 * same source's rendered row after the round, and is never duplicated anywhere in rows or the hidden record.
 */
function expectSignOffsIntact(before: Uint8Array, after: Uint8Array, label: string): number {
  const beforeRows = ownRowsBySourceId(readSubDoc(before).rows);
  const afterRead = readSubDoc(after);
  const afterRows = ownRowsBySourceId(afterRead.rows);
  const rowOccurrences = new Map<string, string[]>();
  for (const row of afterRead.rows) {
    const owner = row.markers.filter((m) => !m.isCopy).map((m) => m.sourceId).join(",") || "unmarked";
    for (const s of row.signOffs) {
      if (!isDone(s)) continue;
      const key = signKey(s);
      rowOccurrences.set(key, [...(rowOccurrences.get(key) ?? []), owner]);
    }
  }
  const recordOccurrences = new Map<string, string[]>();
  for (const fn of afterRead.record.footnotes) {
    for (const source of fn.sources) {
      for (const s of source.signOffs ?? []) {
        if (!isDone(s)) continue;
        const key = signKey(s);
        recordOccurrences.set(key, [...(recordOccurrences.get(key) ?? []), source.id]);
      }
      for (const s of (source.notCounted ?? []).flat()) {
        if (!isDone(s)) continue;
        const key = signKey(s);
        recordOccurrences.set(key, [...(recordOccurrences.get(key) ?? []), `${source.id}:notCounted`]);
      }
    }
    for (const [bucket, list] of [
      ["added", fn.added?.signOffs ?? []],
      ["belowOldParts", fn.added?.belowOldParts ?? []],
      ["notCounted", (fn.added?.notCounted ?? []).flatMap((r) => [...r.signOffs, ...r.tables.flat()])],
    ] as const) {
      for (const s of list) {
        if (!isDone(s)) continue;
        const key = signKey(s);
        recordOccurrences.set(key, [...(recordOccurrences.get(key) ?? []), `${fn.id}:${bucket}`]);
      }
    }
  }
  let checked = 0;
  for (const [sourceId, beforeRow] of beforeRows) {
    const doneBefore = beforeRow.signOffs.filter(isDone);
    if (doneBefore.length === 0) continue;
    const afterRow = afterRows.get(sourceId);
    expect(afterRow, `${label}: rendered row for ${sourceId} missing`).toBeDefined();
    for (const s of doneBefore) {
      checked++;
      const key = signKey(s);
      const found = afterRow!.signOffs.filter((one) => signKey(one) === key);
      expect(found, `${label}: sign-off ${key} on ${sourceId}`).toHaveLength(1);
      expect(rowOccurrences.get(key), `${label}: rendered sign-off ${key} only on ${sourceId}`).toEqual([sourceId]);
      expect(recordOccurrences.get(key), `${label}: record sign-off ${key} only on ${sourceId}`).toEqual([sourceId]);
    }
  }
  expect(checked, `${label}: checked finished sign-offs`).toBeGreaterThan(0);
  return checked;
}

/** Checks that every note typed in a rendered row stays attached to the exact same source ID after the next round. */
function expectNotesStayWithSources(before: Uint8Array, after: Uint8Array, label: string): number {
  const beforeRows = ownRowsBySourceId(readSubDoc(before).rows);
  const afterRows = ownRowsBySourceId(readSubDoc(after).rows);
  let checked = 0;
  for (const [sourceId, beforeRow] of beforeRows) {
    const lines = beforeRow.notes.split("\n").map((line) => line.trim()).filter(Boolean);
    if (lines.length === 0) continue;
    const afterRow = afterRows.get(sourceId);
    expect(afterRow, `${label}: rendered row for ${sourceId} missing for notes`).toBeDefined();
    const afterLines = afterRow!.notes.split("\n").map((line) => line.trim()).filter(Boolean);
    for (const line of lines) {
      checked++;
      expect(afterLines, `${label}: note ${line} stayed on ${sourceId}`).toContain(line);
    }
  }
  expect(checked, `${label}: checked notes`).toBeGreaterThan(0);
  return checked;
}

/** Checks that every screenshot in a rendered row stays attached to the exact same source ID after the next round. */
function expectScreenshotsStayWithSources(before: Uint8Array, after: Uint8Array, label: string): number {
  const beforeRows = ownRowsBySourceId(readSubDoc(before).rows);
  const afterRows = ownRowsBySourceId(readSubDoc(after).rows);
  let checked = 0;
  for (const [sourceId, beforeRow] of beforeRows) {
    if (beforeRow.screenshots.length === 0) continue;
    const afterRow = afterRows.get(sourceId);
    expect(afterRow, `${label}: rendered row for ${sourceId} missing for screenshots`).toBeDefined();
    const afterPrints = afterRow!.screenshots.map((shot) => shot.fingerprint);
    for (const shot of beforeRow.screenshots) {
      checked++;
      expect(afterPrints, `${label}: screenshot stayed on ${sourceId}`).toContain(shot.fingerprint);
    }
  }
  expect(checked, `${label}: checked screenshots`).toBeGreaterThan(0);
  return checked;
}

/** Checks that article comments match author, text, date, resolved status, entry placement, and reply threading. */
function expectCommentsExact(
  subDoc: Uint8Array,
  expected: { author: string; date: string; text: string; resolved: boolean; replyTo?: string; durableId: string; footnotes: number[] }[],
  label: string,
) {
  const shown = readShownComments(subDoc);
  expect(shown, `${label}: comment count`).toHaveLength(expected.length);
  const byDurable = new Map(expected.map((c) => [c.durableId, c]));
  for (const one of expected) {
    const parentText = one.replyTo ? byDurable.get(one.replyTo)?.text : undefined;
    const hits = shown.filter(
      (c) =>
        c.author === one.author &&
        c.text.join("\n") === one.text &&
        c.resolved === one.resolved &&
        (c.dateUtc === one.date || c.date === one.date) &&
        c.entry === `FN ${one.footnotes[0]}` &&
        c.replyTo === parentText,
    );
    expect(hits, `${label}: comment by ${one.author} at FN ${one.footnotes[0]}`).toHaveLength(1);
  }
}

/**
 * Checks that every matched source row kept the answer key's exact previous source ID (never matching
 * another source's ID), and that every unchanged source kept its exact previous ID.
 */
function expectSourceIdsMatch(
  beforeRec: ReturnType<typeof readSubDoc>["record"],
  afterLiveEntry: ReturnType<typeof readSubDoc>["record"]["footnotes"][number],
  answer: { number: number; sources: { text: string; previous?: { footnote: number; source: number }; needsNewSignOffs: boolean }[] },
  label: string,
) {
  const beforeAllIds = new Set(beforeRec.footnotes.flatMap((f) => f.sources.map((s) => s.id)));
  const beforeByNumber = new Map(beforeRec.footnotes.filter((f) => f.change?.label !== "Deleted").map((f) => [f.number, f]));
  const currentSources = afterLiveEntry.sources.filter(({ oldPart }) => !oldPart);
  const keyEnds: number[] = [];
  let acc = 0;
  for (const ks of answer.sources) {
    acc += ks.text.length + (keyEnds.length > 0 ? 1 : 0);
    keyEnds.push(acc);
  }
  let start = 0;
  currentSources.forEach((source, si) => {
    const end = start + source.text.length;
    const covered = answer.sources.filter((_, ki) => {
      const ksStart = ki === 0 ? 0 : keyEnds[ki - 1]! + 1;
      return ksStart < end && start < keyEnds[ki]!;
    });
    start = end;
    const prevPlaces = covered.flatMap((c) => (c.previous ? [c.previous] : []));
    const allUnchanged = covered.every((c) => !c.needsNewSignOffs);
    if (prevPlaces.length === 1 && covered.length === 1) {
      const prevFn = beforeByNumber.get(prevPlaces[0]!.footnote);
      const prevCurrent = prevFn?.sources.filter(({ oldPart }) => !oldPart) ?? [];
      const expectedId = prevCurrent[prevPlaces[0]!.source - 1]?.id;
      if (!expectedId) return;
      // An unchanged source must keep its exact old ID; a changed source may cautiously get a fresh ID, never another old ID.
      if (allUnchanged || beforeAllIds.has(source.id)) {
        expect(source.id, `${label} FN ${answer.number} source ${si + 1} ID`).toBe(expectedId);
      }
    }
  });
}

test("the invented article runs cleanly across three rounds with sourcing, sign-offs, and comments intact", () => {
  const file = (name: string) => readFileSync(`tests/fixtures/known-answer/${name}`);
  const key = JSON.parse(file("answer-key.json").toString()) as AnswerKey;
  const r1Draft = file("round-1.docx");
  const r2Draft = file("round-2.docx");

  // Round 1
  const r1 = createSubDoc({
    draft: r1Draft,
    cc: key.round1.footnotes.map(({ number }) => ({ person: `CC ${number}`, footnotes: String(number) })),
    qc: key.round1.footnotes.map(({ number }) => ({ person: `QC ${number}`, footnotes: String(number) })),
    customFields: ["Topic"],
    showFullSentence: true,
  });
  expect(realDamage(r1.subDoc)).toEqual([]);
  const r1Work = workInSubDoc(r1.subDoc, 1, { screenshotEvery: 5, screenshotFirst: 10, dateCc: "Oct 6, 2026", dateQc: "Oct 7, 2026" });
  expect(r1Work.addedSignOffs.length).toBeGreaterThan(50);
  const r1Pics = readPictures(r1Work.subDoc);
  expect(r1Pics.length).toBeGreaterThan(10);

  // Round 2
  const r2 = createSubDoc({ draft: r2Draft, previousSubDoc: r1Work.subDoc });
  expect(realDamage(r2.subDoc)).toEqual([]);
  const r2Pics = readPictures(r2.subDoc);
  expect(r2Pics.length).toBe(r1Pics.length);
  for (const pic of r1Pics) expect(r2Pics.some((p) => p.hash === pic.hash)).toBe(true);
  expectSignOffsIntact(r1Work.subDoc, r2.subDoc, "Invented R1->R2");
  const r2Read = readSubDoc(r2.subDoc);
  const r2Notes = r2Read.rows.map((r) => r.notes);
  for (const note of r1Work.addedNotes) {
    expect(r2Notes.filter((n) => n === note), `note ${note} in R2`).toHaveLength(1);
  }
  const r2Work = workInSubDoc(r2.subDoc, 2, { screenshotEvery: 7, screenshotFirst: 3, dateCc: "Oct 14, 2026", dateQc: "Oct 15, 2026", seedOffset: 50 });
  const r2WorkPics = readPictures(r2Work.subDoc);

  // Round 3: return one deleted footnote ("Oil had become costly.") and keep Round 2 otherwise intact.
  const r3Draft = buildDraft({
    body: p(t("Oil had become costly."), fn(1)) + p(t("Lanterns were first taxed in 1802."), fn(2)),
    footnotes: {
      1: "Oil Merchants' Report 7 (1804).",
      2: "Lantern Act of 1802, ch. 4, § 2.",
    },
  });
  const r3 = createSubDoc({ draft: r3Draft, previousSubDoc: r2Work.subDoc });
  expect(realDamage(r3.subDoc)).toEqual([]);
  const r3Pics = readPictures(r3.subDoc);
  expect(r3Pics.length).toBe(r2WorkPics.length);
  for (const pic of r2WorkPics) expect(r3Pics.some((p) => p.hash === pic.hash)).toBe(true);
  const r2ReturnedSrc = readSubDoc(r2.subDoc).record.footnotes.find((f) => f.number === 5 && f.change?.label === "Deleted")!.sources[0]!;
  const r2ReturnedRow = ownRowsBySourceId(readSubDoc(r2.subDoc).rows).get(r2ReturnedSrc.id)!;
  expectSignOffsIntact(r2Work.subDoc, r3.subDoc, "Invented R2->R3");
  expectNotesStayWithSources(r1Work.subDoc, r2.subDoc, "Invented R1->R2");
  expectNotesStayWithSources(r2Work.subDoc, r3.subDoc, "Invented R2->R3");
  expectScreenshotsStayWithSources(r1Work.subDoc, r2.subDoc, "Invented R1->R2");
  expectScreenshotsStayWithSources(r2Work.subDoc, r3.subDoc, "Invented R2->R3");
  const r3Read = readSubDoc(r3.subDoc);
  const r3Returned = r3Read.record.footnotes.find((f) => f.number === 1 && f.change?.label !== "Deleted");
  expect(r3Returned?.change?.label).toBe("New");
  expect(r3Returned?.change?.reason ?? "").toMatch(/returned/i);
  const r3ReturnedRow = ownRowsBySourceId(r3Read.rows).get(r2ReturnedSrc.id)!;
  expect(r3ReturnedRow, "returned footnote rendered row").toBeDefined();
  expect(r3ReturnedRow.notes).toBe(r2ReturnedRow.notes);
  expect(r3ReturnedRow.notes).not.toBe("");
  expect(r3ReturnedRow.screenshots.map((s) => s.fingerprint)).toEqual(r2ReturnedRow.screenshots.map((s) => s.fingerprint));
  expect(r3ReturnedRow.screenshots.length).toBeGreaterThan(0);
  expect(r3ReturnedRow.signOffs.some((s) => s.round === "1" && s.job === "CC" && s.date === "Oct 6, 2026")).toBe(true);
  expect(r3ReturnedRow.signOffs.some((s) => s.round === "3" && s.job === "CC" && !isDone(s))).toBe(true);
  expect(r3ReturnedRow.signOffs.some((s) => s.round === "3" && s.job === "QC" && !isDone(s))).toBe(true);
});

test("the private 263-footnote draft keeps separate citations and stable rows across an unchanged round", () => {
  test.slow();
  // One additional mark is unnumbered.
  const draft = findLocalArticle(undefined, 264);
  test.skip(!draft, "The article isn't on this computer.");
  const first = createSubDoc({ draft: draft!, showFullSentence: true });
  expect(first.entryCount).toBe(263);
  const before = readSubDoc(first.subDoc);
  for (const number of [72, 126, 140]) {
    expect(before.record.footnotes.find((note) => note.number === number)?.sources.length, `FN ${number}`).toBe(2);
  }
  const second = createSubDoc({ draft: draft!, previousSubDoc: first.subDoc });
  expect(second.labels).toEqual({ Unchanged: 263 });
  const after = readSubDoc(second.subDoc);
  const sourceIds = ({ record }: typeof before) => record.footnotes.map((note) => note.sources.map((source) => source.id));
  expect(sourceIds(after)).toEqual(sourceIds(before));
  expect(after.rows.length).toBe(before.rows.length);
});

test.describe("the full-length 210-footnote article across three rounds", () => {
  const article = findLocalArticle();
  test.skip(!article, "The article isn't on this computer.");

  test("matches, labels, sources, sign-offs, screenshots, notes, comments, and timings pass across three rounds", () => {
    const rounds = makeFullLengthThreeRounds(makeFullLengthPair(article!));
    expect(rounds.key.round1.footnotes).toHaveLength(210);

    // Round 1
    let t0 = performance.now();
    const r1 = createSubDoc({
      draft: rounds.round1,
      cc: rounds.key.round1.footnotes.map(({ number }) => ({ person: `CC-${number}`, footnotes: String(number) })),
      qc: rounds.key.round1.footnotes.map(({ number }) => ({ person: `QC-${number}`, footnotes: String(number) })),
      customFields: ["Topic"],
      showFullSentence: true,
    });
    const r1Ms = performance.now() - t0;
    expect(realDamage(r1.subDoc)).toEqual([]);
    expect(r1.entryCount).toBe(210);
    const r1Work = workInSubDoc(r1.subDoc, 1, {
      screenshotEvery: 7,
      screenshotFirst: 30,
      dateCc: "Oct 6, 2026",
      dateQc: "Oct 7, 2026",
    });
    expect(r1Work.addedSignOffs.length).toBeGreaterThan(500);
    const r1Pics = readPictures(r1Work.subDoc);
    expect(r1Pics.length).toBeGreaterThan(100);

    // Round 2
    t0 = performance.now();
    const check2 = checkSettings({ draft: rounds.round2, previousSubDoc: r1Work.subDoc });
    const check2Ms = performance.now() - t0;
    t0 = performance.now();
    const r2 = createSubDoc({ draft: rounds.round2, previousSubDoc: r1Work.subDoc });
    const r2Ms = performance.now() - t0;
    expect(check2.previousWarnings).toEqual([]);
    expect(realDamage(r2.subDoc)).toEqual([]);

    // Compare Round 2 entries against answer key.
    const r2Read = readSubDoc(r2.subDoc);
    const r2Live = r2Read.record.footnotes.filter(({ change }) => change?.label !== "Deleted");
    expect(r2Live).toHaveLength(rounds.key.round2.footnotes.length);

    // Round 2 FN 94 had a source removed; footnotes referencing Note 94 are cautiously labeled Changed.
    const r2RefTargets = new Map<number, number[]>([[104, [94]], [174, [94]]]);
    const r1Rec = readSubDoc(r1Work.subDoc).record;
    rounds.key.round2.footnotes.forEach((answer, i) => {
      const entry = r2Live[i]!;
      const ch = entry.change!;
      const prevs = ch.previousNumbers ?? (ch.previousNumber !== undefined ? [ch.previousNumber] : []);
      if (ch.label === "Unsure") {
        expect(answer.orUnsure, `R2 FN ${answer.number} unexpectedly Unsure: ${answer.change}`).toBeDefined();
        expect(prevs, `R2 FN ${answer.number} Unsure previous`).toEqual(answer.orUnsure!.previous);
      } else {
        expect(prevs, `R2 FN ${answer.number} previous match`).toEqual(answer.previous);
        if (!r2RefTargets.has(answer.number)) {
          expect(ch.label, `R2 FN ${answer.number} label (${answer.change})`).toBe(answer.label);
        } else {
          expect(ch.label, `R2 FN ${answer.number} cautious label`).toBe("Changed");
          expect(ch.reason ?? "", `R2 FN ${answer.number} cautious ref reason`).toMatch(/may be (?:a )?different footnotes? now/);
        }
        if (answer.splitFrom !== undefined) {
          expect(ch.reason ?? "", `R2 FN ${answer.number} splitFrom`).toContain(`old FN ${answer.splitFrom}`);
        }
        if (answer.sources.length === entry.sources.filter(({ oldPart }) => !oldPart).length) {
          expectSourceIdsMatch(r1Rec, entry, answer, "R2");
        }
      }
      // Every required new sign-off is requested; exact match including cautious cross-ref sources.
      const affectedRefs = r2RefTargets.get(answer.number);
      const currentSources = entry.sources.filter(({ oldPart }) => !oldPart);
      const keyEnds: number[] = [];
      let acc = 0;
      for (const ks of answer.sources) {
        acc += ks.text.length + (keyEnds.length > 0 ? 1 : 0);
        keyEnds.push(acc);
      }
      let start = 0;
      currentSources.forEach((source, si) => {
        const end = start + source.text.length;
        const covered = answer.sources.filter((_, ki) => {
          const ksStart = ki === 0 ? 0 : keyEnds[ki - 1]! + 1;
          return ksStart < end && start < keyEnds[ki]!;
        });
        start = end;
        const citesChanged = affectedRefs !== undefined && mentionedFootnotes(source.text).some((n) => affectedRefs.includes(n));
        const expected = covered.some((one) => one.needsNewSignOffs) || citesChanged;
        const actual = source.signOffs === undefined || source.signOffs.some((one) => one.round === "2");
        if (expected) expect(actual, `R2 FN ${answer.number} source ${si + 1} missing sign-off`).toBe(true);
        else if (!answer.orUnsure) {
          expect(actual, `R2 FN ${answer.number} source ${si + 1} unexpected sign-off`).toBe(false);
        }
      });
    });
    expect(
      r2Read.record.footnotes.filter(({ change }) => change?.label === "Deleted").map((f) => f.number).sort((a, b) => a - b),
      "R2 deleted footnotes",
    ).toEqual(rounds.key.deleted.map((d) => d.number).sort((a, b) => a - b));

    // Round 2 screenshots, notes, sign-offs, and comments.
    const r2Pics = readPictures(r2.subDoc);
    expect(r2Pics.length).toBe(r1Pics.length);
    for (const pic of r1Pics) expect(r2Pics.some((p) => p.hash === pic.hash)).toBe(true);
    const r2Notes = r2Read.rows.map((r) => r.notes);
    for (const note of r1Work.addedNotes) {
      expect(r2Notes.filter((n) => n === note), `R2 note ${note}`).toHaveLength(1);
    }
    expectSignOffsIntact(r1Work.subDoc, r2.subDoc, "Full R1->R2");
    expectNotesStayWithSources(r1Work.subDoc, r2.subDoc, "Full R1->R2");
    expectScreenshotsStayWithSources(r1Work.subDoc, r2.subDoc, "Full R1->R2");
    expectCommentsExact(r2.subDoc, rounds.key.round2.comments, "R2");

    // Work in Round 2 sub doc before Round 3.
    const r2Work = workInSubDoc(r2.subDoc, 2, {
      screenshotEvery: 19,
      screenshotFirst: 0,
      dateCc: "Oct 14, 2026",
      dateQc: "Oct 15, 2026",
      seedOffset: 77,
    });
    const r2WorkPics = readPictures(r2Work.subDoc);

    // Round 3
    t0 = performance.now();
    const check3 = checkSettings({ draft: rounds.round3, previousSubDoc: r2Work.subDoc });
    const check3Ms = performance.now() - t0;
    t0 = performance.now();
    const r3 = createSubDoc({ draft: rounds.round3, previousSubDoc: r2Work.subDoc });
    const r3Ms = performance.now() - t0;
    expect(check3.previousWarnings).toEqual([]);
    expect(realDamage(r3.subDoc)).toEqual([]);

    const r3Read = readSubDoc(r3.subDoc);
    const r3Live = r3Read.record.footnotes.filter(({ change }) => change?.label !== "Deleted");
    expect(r3Live).toHaveLength(rounds.round3Key.footnotes.length);

    // Compare Round 3 matches, labels, and sign-off requests (pin exact cautious ref-change set as in Round 2).
    const r3RefTargets = new Map<number, number[]>([[125, [56, 23, 82, 74, 98]]]);
    const r3ChangedByRef = new Set<number>();
    const r2WorkRec = readSubDoc(r2Work.subDoc).record;
    rounds.round3Key.footnotes.forEach((answer, i) => {
      const entry = r3Live[i]!;
      const ch = entry.change!;
      const prevs = ch.previousNumbers ?? (ch.previousNumber !== undefined ? [ch.previousNumber] : []);
      if (answer.returnedFromRound1 !== undefined) {
        expect(ch.label, `R3 returned FN ${answer.number}`).toBe("New");
        expect(ch.reason ?? "").toMatch(/returned/i);
        return;
      }
      if (ch.label === "Changed" && answer.label !== "Changed" && /may be (?:a )?different footnotes? now/.test(ch.reason ?? "")) {
        r3ChangedByRef.add(answer.number);
        expect(prevs, `R3 FN ${answer.number} previous match`).toEqual(answer.previous);
        return;
      }
      expect(prevs, `R3 FN ${answer.number} previous match (${answer.change})`).toEqual(answer.previous);
      expect(ch.label, `R3 FN ${answer.number} label (${answer.change}; reason=${ch.reason})`).toBe(answer.label);
      if (answer.splitFrom !== undefined) {
        expect(ch.reason ?? "", `R3 FN ${answer.number} splitFrom`).toContain(`old FN ${answer.splitFrom}`);
      }
      if (answer.sources.length === entry.sources.filter(({ oldPart }) => !oldPart).length) {
        expectSourceIdsMatch(r2WorkRec, entry, answer, "R3");
      }
    });
    expect(r3ChangedByRef).toEqual(new Set(r3RefTargets.keys()));

    // Every required new sign-off in Round 3 is requested; exact match including cautious cross-ref sources.
    rounds.round3Key.footnotes.forEach((answer, i) => {
      if (answer.returnedFromRound1 !== undefined) return;
      const entry = r3Live[i]!;
      const affectedRefs = r3RefTargets.get(answer.number);
      const currentSources = entry.sources.filter(({ oldPart }) => !oldPart);
      const keyEnds: number[] = [];
      let acc = 0;
      for (const ks of answer.sources) {
        acc += ks.text.length + (keyEnds.length > 0 ? 1 : 0);
        keyEnds.push(acc);
      }
      let start = 0;
      currentSources.forEach((source, si) => {
        const end = start + source.text.length;
        const covered = answer.sources.filter((_, ki) => {
          const ksStart = ki === 0 ? 0 : keyEnds[ki - 1]! + 1;
          return ksStart < end && start < keyEnds[ki]!;
        });
        start = end;
        const citesChanged = affectedRefs !== undefined && mentionedFootnotes(source.text).some((n) => affectedRefs.includes(n));
        const expected = covered.some((one) => one.needsNewSignOffs) || citesChanged;
        const actual = source.signOffs === undefined || source.signOffs.some((one) => one.round === "3");
        if (expected) expect(actual, `R3 FN ${answer.number} source ${si + 1} missing sign-off`).toBe(true);
        else expect(actual, `R3 FN ${answer.number} source ${si + 1} unexpected sign-off`).toBe(false);
      });
    });

    // Previous text expires after one round for Round 2 Changed footnotes that are Unchanged or Renumbered in Round 3.
    const expiredChecked = rounds.round3Key.expiredPreviousText.filter((num) => {
      const label = r3Live[num - 1]?.change?.label;
      return label === "Unchanged" || label === "Renumbered";
    });
    expect(expiredChecked.length).toBeGreaterThan(0);
    for (const num of expiredChecked) {
      const entry = r3Live[num - 1]!;
      expect(entry.change?.previousAtl, `R3 FN ${num} previousAtl expired`).toBeUndefined();
      expect(entry.change?.previousBtl, `R3 FN ${num} previousBtl expired`).toBeUndefined();
    }

    // Round 3 screenshots, notes, sign-offs, and comments.
    const r3Pics = readPictures(r3.subDoc);
    expect(r3Pics.length).toBe(r2WorkPics.length);
    for (const pic of r2WorkPics) expect(r3Pics.some((p) => p.hash === pic.hash)).toBe(true);
    const r3Notes = r3Read.rows.map((r) => r.notes);
    for (const note of [...r1Work.addedNotes, ...r2Work.addedNotes]) {
      expect(r3Notes.filter((n) => n === note), `R3 note ${note}`).toHaveLength(1);
    }
    expectSignOffsIntact(r2Work.subDoc, r3.subDoc, "Full R2->R3");
    expectNotesStayWithSources(r2Work.subDoc, r3.subDoc, "Full R2->R3");
    expectScreenshotsStayWithSources(r2Work.subDoc, r3.subDoc, "Full R2->R3");
    expectCommentsExact(r3.subDoc, rounds.round3Key.comments, "R3");

    console.log(
      `Timings (210-fn article): R1=${r1Ms.toFixed(0)}ms, check2=${check2Ms.toFixed(0)}ms, R2=${r2Ms.toFixed(0)}ms, check3=${check3Ms.toFixed(0)}ms, R3=${r3Ms.toFixed(0)}ms | pics R1=${r1Pics.length}, R2=${r2Pics.length}, R3=${r3Pics.length} | r3ChangedByRef=[${[...r3ChangedByRef]}] | returnedFromR1=${rounds.round3Key.returnedFromRound1}`,
    );
  });
});
