import { readFileSync } from "node:fs";
import { performance } from "node:perf_hooks";
import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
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
  const record = readSubDoc(subDoc).record;
  const rowsToSign = new Set<string>();
  for (const fnEntry of record.footnotes) {
    if (fnEntry.change?.label === "Deleted") continue;
    for (const source of fnEntry.sources) {
      if (source.oldPart) continue;
      rowsToSign.add(source.id);
    }
  }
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

/** Checks that every round's finished sign-off stayed untouched, on the same source ID, and never duplicated to another source. */
function expectSignOffsIntact(
  before: Uint8Array,
  after: Uint8Array,
  label: string,
) {
  const beforeRec = readSubDoc(before).record;
  const afterRec = readSubDoc(after).record;
  const afterBySourceId = new Map(
    afterRec.footnotes.flatMap((fn) => fn.sources.map((s) => [s.id, s] as const)),
  );
  const doneOccurrences = new Map<string, string[]>();
  const signKey = (s: { round: string; job: string; name: string; date: string }) => `${s.round}|${s.job}|${s.name}|${s.date}`;
  for (const fn of afterRec.footnotes) {
    for (const source of fn.sources) {
      for (const s of source.signOffs ?? []) {
        if (!s.name || !s.date || !/^[A-Z][a-z]{2} \d+, \d{4}$/.test(s.date)) continue;
        const key = signKey(s);
        doneOccurrences.set(key, [...(doneOccurrences.get(key) ?? []), source.id]);
      }
    }
    for (const s of fn.added?.signOffs ?? []) {
      if (!s.name || !s.date || !/^[A-Z][a-z]{2} \d+, \d{4}$/.test(s.date)) continue;
      const key = signKey(s);
      doneOccurrences.set(key, [...(doneOccurrences.get(key) ?? []), `${fn.id}:added`]);
    }
  }
  for (const fn of beforeRec.footnotes) {
    for (const source of fn.sources) {
      if (source.oldPart) continue;
      const doneBefore = (source.signOffs ?? []).filter((s) => s.name && s.date && /^[A-Z][a-z]{2} \d+, \d{4}$/.test(s.date));
      if (doneBefore.length === 0) continue;
      const matched = afterBySourceId.get(source.id);
      expect(matched, `${label}: source ${source.id} missing after next round`).toBeDefined();
      for (const s of doneBefore) {
        const found = (matched!.signOffs ?? []).filter(
          (one) => one.round === s.round && one.job === s.job && one.name === s.name && one.date === s.date,
        );
        expect(found, `${label}: sign-off ${s.round} ${s.job} ${s.name} on ${source.id}`).toHaveLength(1);
        expect(doneOccurrences.get(signKey(s)), `${label}: sign-off ${signKey(s)} only on ${source.id}`).toEqual([source.id]);
      }
    }
  }
}

/** Checks that every note stays attached to its original source ID across rounds. */
function expectNotesStayWithSources(before: Uint8Array, after: Uint8Array, label: string) {
  const beforeRec = readSubDoc(before).record;
  const afterRec = readSubDoc(after).record;
  const afterSources = new Map(afterRec.footnotes.flatMap((fn) => fn.sources.map((s) => [s.id, s] as const)));
  for (const fn of beforeRec.footnotes) {
    for (const source of fn.sources) {
      const notes = source.notes ?? [];
      if (notes.length === 0) continue;
      const target = afterSources.get(source.id);
      expect(target, `${label}: source ${source.id} missing for notes`).toBeDefined();
      for (const note of notes) {
        expect(target!.notes ?? [], `${label}: note ${note} stayed on ${source.id}`).toContain(note);
      }
    }
  }
}

/** Checks that every screenshot fingerprint stays attached to its original source ID across rounds. */
function expectScreenshotsStayWithSources(before: Uint8Array, after: Uint8Array, label: string) {
  const beforeRec = readSubDoc(before).record;
  const afterRec = readSubDoc(after).record;
  const afterSources = new Map(afterRec.footnotes.flatMap((fn) => fn.sources.map((s) => [s.id, s] as const)));
  for (const fn of beforeRec.footnotes) {
    for (const source of fn.sources) {
      const shots = source.screenshots ?? [];
      if (shots.length === 0) continue;
      const target = afterSources.get(source.id);
      expect(target, `${label}: source ${source.id} missing for screenshots`).toBeDefined();
      for (const shot of shots) {
        expect(target!.screenshots ?? [], `${label}: screenshot stayed on ${source.id}`).toContain(shot);
      }
    }
  }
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
  expectSignOffsIntact(r2Work.subDoc, r3.subDoc, "Invented R2->R3");
  expectNotesStayWithSources(r1Work.subDoc, r2.subDoc, "Invented R1->R2");
  expectNotesStayWithSources(r2Work.subDoc, r3.subDoc, "Invented R2->R3");
  expectScreenshotsStayWithSources(r1Work.subDoc, r2.subDoc, "Invented R1->R2");
  expectScreenshotsStayWithSources(r2Work.subDoc, r3.subDoc, "Invented R2->R3");
  const r3Returned = readSubDoc(r3.subDoc).record.footnotes.find((f) => f.number === 1 && f.change?.label !== "Deleted");
  expect(r3Returned?.change?.label).toBe("New");
  expect(r3Returned?.change?.reason ?? "").toMatch(/returned/i);
  expect(r3Returned?.sources[0]?.id).toBe(r2ReturnedSrc.id);
  expect(r3Returned?.sources[0]?.notes).toEqual(r2ReturnedSrc.notes);
  expect(r3Returned?.sources[0]?.screenshots).toEqual(r2ReturnedSrc.screenshots);
  expect(r3Returned?.sources[0]?.signOffs?.some((s) => s.round === "1" && s.date === "Oct 6, 2026")).toBe(true);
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
    const r2ChangedRefFns = new Set([104, 174]);
    rounds.key.round2.footnotes.forEach((answer, i) => {
      const entry = r2Live[i]!;
      const ch = entry.change!;
      const prevs = ch.previousNumbers ?? (ch.previousNumber !== undefined ? [ch.previousNumber] : []);
      if (ch.label === "Unsure") {
        expect(answer.orUnsure, `R2 FN ${answer.number} unexpectedly Unsure: ${answer.change}`).toBeDefined();
      } else {
        expect(prevs, `R2 FN ${answer.number} previous match`).toEqual(answer.previous);
        if (!r2ChangedRefFns.has(answer.number)) {
          expect(ch.label, `R2 FN ${answer.number} label (${answer.change})`).toBe(answer.label);
        } else {
          expect(ch.label, `R2 FN ${answer.number} cautious label`).toBe("Changed");
        }
      }
      // Every required new sign-off is requested; exact match except the cautious cross-ref rows.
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
        const expected = covered.some((one) => one.needsNewSignOffs);
        const actual = source.signOffs === undefined || source.signOffs.some((one) => one.round === "2");
        if (expected) expect(actual, `R2 FN ${answer.number} source ${si + 1} missing sign-off`).toBe(true);
        else if (!r2ChangedRefFns.has(answer.number) && !answer.orUnsure) {
          expect(actual, `R2 FN ${answer.number} source ${si + 1} unexpected sign-off`).toBe(false);
        }
      });
    });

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
    const r2Comments = readShownComments(r2.subDoc);
    expect(r2Comments).toHaveLength(rounds.key.round2.comments.length);
    for (const expected of rounds.key.round2.comments) {
      const hits = r2Comments.filter(
        (c) => c.author === expected.author && c.text.join("\n") === expected.text && c.resolved === expected.resolved,
      );
      expect(hits, `R2 comment by ${expected.author}`).toHaveLength(1);
    }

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
    const r3ChangedRefFns = new Set([125]);
    const r3ChangedByRef = new Set<number>();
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
    });
    expect(r3ChangedByRef).toEqual(r3ChangedRefFns);

    // Every required new sign-off in Round 3 is requested; exact match except cautious cross-ref rows.
    rounds.round3Key.footnotes.forEach((answer, i) => {
      if (answer.returnedFromRound1 !== undefined) return;
      const entry = r3Live[i]!;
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
        const expected = covered.some((one) => one.needsNewSignOffs);
        const actual = source.signOffs === undefined || source.signOffs.some((one) => one.round === "3");
        if (expected) expect(actual, `R3 FN ${answer.number} source ${si + 1} missing sign-off`).toBe(true);
        else if (!r3ChangedByRef.has(answer.number)) {
          expect(actual, `R3 FN ${answer.number} source ${si + 1} unexpected sign-off`).toBe(false);
        }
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
    const r3Comments = readShownComments(r3.subDoc);
    expect(r3Comments).toHaveLength(rounds.round3Key.comments.length);
    for (const expected of rounds.round3Key.comments) {
      const hits = r3Comments.filter(
        (c) => c.author === expected.author && c.text.join("\n") === expected.text && c.resolved === expected.resolved,
      );
      expect(hits, `R3 comment by ${expected.author}`).toHaveLength(1);
    }

    console.log(
      `Timings (210-fn article): R1=${r1Ms.toFixed(0)}ms, check2=${check2Ms.toFixed(0)}ms, R2=${r2Ms.toFixed(0)}ms, check3=${check3Ms.toFixed(0)}ms, R3=${r3Ms.toFixed(0)}ms | pics R1=${r1Pics.length}, R2=${r2Pics.length}, R3=${r3Pics.length} | r3ChangedByRef=[${[...r3ChangedByRef]}] | returnedFromR1=${rounds.round3Key.returnedFromRound1}`,
    );
  });
});
