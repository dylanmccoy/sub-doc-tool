import { expect, test } from "@playwright/test";
import { applyBatchAssignments, listSignOffsToAssign } from "../src/batch-assignments";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { NO_CONTENT } from "../src/entry";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { ROW } from "./support/edit-rows";
import { editEntries } from "./support/edit-word";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";

const DOE = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
const SMITH = "Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999)";
const ROE = "Ruth Roe, Glass and Oil 88 (1850)";
const MOSS = "Carl Moss, Wax 7 (1805)";

const draftOf = (...items: string[]) => {
  const parts = items.map((one) => one.split(" | "));
  const body = parts.map((part, i) => p(t(part[0]!), fn(i + 1))).join("");
  return buildDraft({ body, footnotes: Object.fromEntries(parts.map((part, i) => [i + 1, part.at(-1)!])) });
};

const round1 = (
  items: string[],
  cc = [{ person: "Ana Lark", footnotes: "1-20" }],
  qc = [{ person: "Ben Moss", footnotes: "1-20" }],
) => createSubDoc({ draft: draftOf(...items), cc, qc }).subDoc;

const sign = (subDoc: Uint8Array, which: Map<number, { name?: string; date?: string }>) =>
  editEntries(subDoc, (xml) => {
    let nth = -1;
    const lines = xml.split(/(?=<w:tr><w:tc><w:tcPr><w:tcW w:w="1008")/);
    return lines
      .map((line) => {
        if (!/<w:t xml:space="preserve">(?:CC|QC)<\/w:t>/.test(line.slice(0, 900))) return line;
        nth++;
        const edit = which.get(nth);
        if (!edit) return line;
        const [before, nameControl, dateControl, ...others] = line.split(/(?=<w:sdt>)/);
        const fill = (control: string, words: string) =>
          control.replace("<w:showingPlcHdr/>", "").replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t(words)}</w:sdtContent>`);
        const newName = edit.name !== undefined ? fill(nameControl!, edit.name) : nameControl!;
        let newDate = dateControl!;
        if (edit.date !== undefined) {
          newDate = fill(dateControl!, edit.date).replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">');
        }
        return [before, newName, newDate, ...others].join("");
      })
      .join("");
  });

const signOffSummary = (subDoc: Uint8Array, headingPrefix: string) =>
  readBack(subDoc)
    .find(({ heading }) => heading.startsWith(headingPrefix))!
    .sources.map((source) =>
      source.signOffs.map(({ round, job, who, date }) => `${round} ${job} ${who === NOBODY ? "-" : who}${date === "[pick a date]" ? "" : `: ${date}`}`),
    );

test.describe("listing sources needing sign-offs for a later round", () => {
  test("splitting an earlier row cannot move a preview choice between repeated citations or their added rows", () => {
    const first = "For a comparison see supra note 2; ";
    const second = "For a comparison see supra note 2. ";
    const cite = "See Hale, Ice 88 (1807).";
    const added = { content: NO_CONTENT, shown: [], signOffs: [{ job: "CC" as const, name: "", date: "", round: "1" }] };
    const preview = (split: boolean) => {
      const parts = split ? [first, second] : [first + second];
      const sources = [
        ...parts.map((text, i) => ({ id: `s${i + 1}`, text, formats: [], added: split ? [added] : [] })),
        { id: "s3", text: cite + " ", formats: [], added: [added] },
        { id: "s4", text: cite, formats: [], added: [added] },
      ];
      const entry = {
        id: "f3", number: 3, atl: "Many oils burn in stores.", fullSentence: "Many oils burn in stores.",
        btl: sources.map(({ text }) => text).join(""), formats: { atl: [], fullSentence: [], btl: [] },
        cc: [], qc: [], sources,
      };
      return listSignOffsToAssign([entry], 2).items;
    };
    const before = preview(false);
    const after = preview(true);
    const keys = (items: typeof before, text: string) => items.filter(({ source }) => source === text).map(({ previewKey }) => previewKey);
    for (const text of [cite, "Added row"]) {
      const original = keys(before, text);
      expect(new Set(original).size).toBe(2);
      expect(keys(after, text).slice(-2)).toEqual(original);
    }
  });

  test("lists sources with footnote number, label, and citation, skipping done, deleted, and old-part sources", () => {
    // FN 1: 2 sources; source 1 done, source 2 changes in round 2 (source 2 stays done in r1, gets new r2 CC & QC).
    // FN 2: deleted in round 2.
    // FN 3: completely unchanged and finished in round 1.
    // New FN 3 reuses old FN 2's citation. The lead confirms it's new.
    const r1 = sign(
      round1([`Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`, `Wicks smoke. | ${MOSS}.`]),
      new Map([
        [0, { date: "Oct 6, 2026" }],
        [1, { date: "Oct 6, 2026" }],
        [2, { date: "Oct 6, 2026" }],
        [3, { date: "Oct 6, 2026" }],
        [4, { date: "Oct 6, 2026" }],
        [5, { date: "Oct 6, 2026" }],
        [6, { date: "Oct 6, 2026" }],
        [7, { date: "Oct 6, 2026" }],
      ]),
    );
    const draft2 = draftOf(
      `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`,
      `Wicks smoke. | ${MOSS}.`,
      `Glass breaks. | ${ROE}.`,
    );
    const input = { draft: draft2, previousSubDoc: r1 };
    expect(checkSettings(input).signOffsToAssign?.map(({ label }) => label)).toEqual(["Changed", "Unsure"]);
    const checked = checkSettings({ ...input, choices: new Map([[2, "new"]]) });
    expect(checked.round).toBe(2);
    expect(checked.knownPeople).toEqual(["Ana Lark", "Ben Moss"]);
    expect(
      checked.signOffsToAssign!.map(({ footnote, label, source, hasDate, cc, qc }) => ({
        footnote,
        label,
        source,
        hasDate,
        ccOpen: cc.open,
        qcOpen: qc.open,
      })),
    ).toEqual([
      {
        footnote: "FN 1",
        label: "Changed",
        source: `${SMITH.replace("47", "49")}.`,
        hasDate: false,
        ccOpen: true,
        qcOpen: true,
      },
      {
        footnote: "FN 3",
        label: "New",
        source: `${ROE}.`,
        hasDate: false,
        ccOpen: true,
        qcOpen: true,
      },
    ]);
  });

  test("lists unfinished sign-offs from earlier rounds and excludes finished jobs from editing", () => {
    // FN 1: CC done in r1 (Ana Lark), QC unfinished in r1 (Ben Moss, blank date).
    // FN 2: CC done in r1 (Ana Lark), QC done in r1 (Ben Moss) — unchanged, so not listed.
    const r1 = sign(
      round1([`Lamps glow. | ${DOE}.`, `Oils burn. | ${ROE}.`]),
      new Map([
        [0, { date: "Oct 6, 2026" }],
        [2, { date: "Oct 6, 2026" }],
        [3, { date: "Oct 6, 2026" }],
      ]),
    );
    const draft2 = draftOf(`Lamps glow. | ${DOE}.`, `Oils burn. | ${ROE}.`);
    const checked = checkSettings({ draft: draft2, previousSubDoc: r1 });
    expect(checked.signOffsToAssign).toHaveLength(1);
    const item = checked.signOffsToAssign![0]!;
    expect(item.footnote).toBe("FN 1");
    expect(item.label).toBe("Unchanged");
    expect(item.source).toBe(`${DOE}.`);
    expect(item.hasDate).toBe(false);
    expect(item.cc).toMatchObject({ open: false, done: true, name: "Ana Lark", round: "1" });
    expect(item.qc).toMatchObject({ open: true, done: false, name: "Ben Moss", round: "1" });
  });

  test("separates dated unfinished sign-offs from unworked rows and flags dates that would mark done", () => {
    // FN 1 source 0: CC has unreadable date "soon" (Ana Lark), QC has valid date with NO name ("Oct 6, 2026").
    // In round 2, FN 1 BTL changes on source 0, so round 2 also requests fresh CC and QC.
    const r1 = sign(
      round1([`Lamps glow. | ${DOE}.`]),
      new Map([
        [0, { date: "soon" }],
        [1, { name: "", date: "Oct 6, 2026" }],
      ]),
    );
    const draft2 = draftOf(`Most lamps glow. | ${DOE}.`);
    const checked = checkSettings({ draft: draft2, previousSubDoc: r1 });
    expect(checked.signOffsToAssign!.map(({ hasDate, cc, qc }) => ({ hasDate, ccOpen: cc.open, ccDate: cc.date, qcOpen: qc.open, qcDate: qc.date, qcWouldFinish: qc.wouldFinish }))).toEqual([
      { hasDate: false, ccOpen: true, ccDate: undefined, qcOpen: true, qcDate: undefined, qcWouldFinish: undefined },
      { hasDate: true, ccOpen: true, ccDate: "soon", qcOpen: false, qcDate: undefined, qcWouldFinish: undefined },
      { hasDate: true, ccOpen: false, ccDate: undefined, qcOpen: true, qcDate: "Oct 6, 2026", qcWouldFinish: true },
    ]);
  });

  test("does not return batch assignment data for round 1", () => {
    const checked = checkSettings({ draft: draftOf(`Lamps glow. | ${DOE}.`) });
    expect(checked.signOffsToAssign).toBeUndefined();
    expect(checked.knownPeople).toBeUndefined();
  });

  test("deduplicates known people case-insensitively and excludes placeholder names", () => {
    const r1 = round1(
      [`Lamps glow. | ${DOE}.`, `Oils burn. | ${ROE}.`],
      [
        { person: "ben moss", footnotes: "1" },
        { person: "Ana Lark", footnotes: "2" },
      ],
      [
        { person: "Ben Moss", footnotes: "1-2" },
        { person: "TBD", footnotes: "1" },
      ],
    );
    const checked = checkSettings({ draft: draftOf(`Lamps glow. | ${DOE}.`, `Oils burn. | ${ROE}.`), previousSubDoc: r1 });
    expect(checked.knownPeople).toEqual(["Ana Lark", "ben moss"]);
  });

  test("includes unfinished sign-offs in rows people added below a source", () => {
    const first = round1([`Lamps glow. | See ${DOE}; ${SMITH}.`]);
    const withAdded = editEntries(first, (xml) => {
      const rows = [...xml.matchAll(ROW)].map(([row]) => row);
      const copy = rows[0]!.replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
      return xml.replace(rows[0]!, () => rows[0]! + copy);
    });
    const draft2 = draftOf(`Lamps glow. | See ${DOE}; ${SMITH}.`);
    const checked = checkSettings({ draft: draft2, previousSubDoc: withAdded });
    const addedItem = checked.signOffsToAssign!.find(({ key }) => key.startsWith("added:"));
    expect(addedItem).toBeDefined();
    expect(addedItem!.footnote).toBe("FN 1");
    expect(addedItem!.source).toContain(DOE);
    expect(addedItem!.cc.open).toBe(true);
    expect(addedItem!.qc.open).toBe(true);

    const { subDoc } = createSubDoc({
      draft: draft2,
      previousSubDoc: withAdded,
      batchAssignments: [{ key: addedItem!.key, cc: "Cy Fenn", qc: "Di Reed" }],
    });
    expect(signOffSummary(subDoc, "FN 1")[1]).toEqual(["1 CC Cy Fenn", "1 QC Di Reed"]);
    expect(readIndexTable(subDoc, "Needs attention this round").map(([who, job]) => `${who} ${job}`)).toContain("Cy Fenn CC");
  });
});

test.describe("applying batch assignments in createSubDoc", () => {
  test("assigns CC, QC, or both to existing and new people and updates index and sign-off tables", () => {
    const r1 = sign(
      round1([`Lamps glow. | See ${DOE}; ${SMITH}.`, `Oils burn. | ${ROE}.`]),
      new Map([
        [0, { date: "Oct 6, 2026" }],
        [1, { date: "Oct 6, 2026" }],
        [2, { date: "Oct 6, 2026" }],
        [3, { date: "Oct 6, 2026" }],
        [4, { date: "Oct 6, 2026" }],
        [5, { date: "Oct 6, 2026" }],
      ]),
    );
    const draft2 = draftOf(
      `Lamps glow. | See ${DOE}; ${SMITH.replace("47", "49")}.`,
      `Oils burn. | ${ROE}.`,
      `Wax melts. | ${MOSS}.`,
    );
    const checked = checkSettings({ draft: draft2, previousSubDoc: r1 });
    const [changedSource, newFootnote] = checked.signOffsToAssign!;
    const { subDoc } = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [
        { key: changedSource!.key, cc: "  Cy   Fenn  ", qc: "Ana Lark" },
        { key: newFootnote!.key, cc: "Di Reed" },
      ],
    });

    // Entry sign-off tables show the new assignments and untouched history.
    expect(signOffSummary(subDoc, "FN 1")).toEqual([
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
      ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC Cy Fenn", "2 QC Ana Lark"],
    ]);
    expect(signOffSummary(subDoc, "FN 3")).toEqual([["2 CC Di Reed", "2 QC -"]]);

    // Index: Needs attention this round groups by person and job with Unassigned first.
    expect(readIndexTable(subDoc, "Needs attention this round").map(([who, job, fns]) => [who, job, fns])).toEqual([
      [["Unassigned"], ["QC"], ["[3 → FN 3   New   Added or edited in round 2. No footnote in round 1 has the same text]"]],
      [["Ana Lark"], ["QC"], ["[1 → FN 1   Changed   The BTL changed]"]],
      [["Cy Fenn"], ["CC"], ["[1 → FN 1   Changed   The BTL changed]"]],
      [["Di Reed"], ["CC"], ["[3 → FN 3   New   Added or edited in round 2. No footnote in round 1 has the same text]"]],
    ]);

    // Index: All footnotes lists the assigned people.
    const all = readIndexTable(subDoc, "All footnotes");
    expect(all.map(([fnCol, , label, , , cc, qc]) => [fnCol![0], label![0], cc, qc])).toEqual([
      ["[1 → FN 1   Changed   The BTL changed]", "Changed", ["Ana Lark", "Cy Fenn"], ["Ben Moss", "Ana Lark"]],
      ["[2 → FN 2   Unchanged   Nothing changed]", "Unchanged", ["Ana Lark"], ["Ben Moss"]],
      ["[3 → FN 3   New   Added or edited in round 2. No footnote in round 1 has the same text]", "New", ["Di Reed"], ["Unassigned"]],
    ]);

    // Saved record remembers the names for round 3.
    const { record } = readSubDoc(subDoc);
    expect(record.footnotes[0]!.sources[1]!.cc).toEqual(["Ana Lark", "Cy Fenn"]);
    expect(record.footnotes[2]!.sources[0]!.cc).toEqual(["Di Reed"]);
    expect(record.footnotes[2]!.sources[0]!.qc).toEqual([]);
  });

  test("leaving assignments blank matches default behavior with no extra steps", () => {
    const r1 = round1([`Lamps glow. | ${DOE}.`]);
    const draft2 = draftOf(`Most lamps glow. | ${DOE}.`);
    const without = createSubDoc({ draft: draft2, previousSubDoc: r1 });
    const withEmpty = createSubDoc({ draft: draft2, previousSubDoc: r1, batchAssignments: [] });
    expect(signOffSummary(withEmpty.subDoc, "FN 1")).toEqual(signOffSummary(without.subDoc, "FN 1"));
    expect(readIndexTable(withEmpty.subDoc, "Needs attention this round")).toEqual(readIndexTable(without.subDoc, "Needs attention this round"));
  });

  test("reassigns unfinished earlier sign-offs, collapses overlapping blanks, and never alters finished sign-offs", () => {
    // FN 1 has overlap on CC (Ana Lark and Ben Moss, both blank) and finished QC (Cy Fenn: Oct 6, 2026).
    const r1 = sign(
      round1(
        [`Lamps glow. | ${DOE}.`],
        [
          { person: "Ana Lark", footnotes: "1" },
          { person: "Ben Moss", footnotes: "1" },
        ],
        [{ person: "Cy Fenn", footnotes: "1" }],
      ),
      new Map([[2, { date: "Oct 6, 2026" }]]),
    );
    const draft2 = draftOf(`Lamps glow. | ${DOE}.`);
    const checked = checkSettings({ draft: draft2, previousSubDoc: r1 });
    const item = checked.signOffsToAssign![0]!;
    expect(item.cc).toMatchObject({ open: true, names: ["Ana Lark", "Ben Moss"] });
    expect(item.qc).toMatchObject({ open: false, done: true, name: "Cy Fenn" });

    // Try assigning BOTH cc and qc — qc is finished and must NOT change!
    const { subDoc } = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [{ key: item.key, cc: "Di Reed", qc: "Eve Park" }],
    });
    expect(signOffSummary(subDoc, "FN 1")).toEqual([["1 CC Di Reed", "1 QC Cy Fenn: Oct 6, 2026"]]);
  });

  test("treats Unassigned / TBD as blank and persists changes into round 3", () => {
    const r1 = round1([`Lamps glow. | ${DOE}.`]);
    const draft2 = draftOf(`Lamps glow. | ${DOE}.`);
    const item = checkSettings({ draft: draft2, previousSubDoc: r1 }).signOffsToAssign![0]!;
    const r2 = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [{ key: item.key, cc: "Unassigned", qc: "Di Reed" }],
    }).subDoc;
    expect(signOffSummary(r2, "FN 1")).toEqual([["1 CC -", "1 QC Di Reed"]]);

    const r3 = createSubDoc({ draft: draft2, previousSubDoc: r2 }).subDoc;
    expect(signOffSummary(r3, "FN 1")).toEqual([["1 CC -", "1 QC Di Reed"]]);
  });

  test("explicitly assigning a dated unfinished sign-off keeps its date and does not touch other rounds", () => {
    const r1 = sign(
      round1([`Lamps glow. | ${DOE}.`]),
      new Map([
        [0, { date: "soon" }],
        [1, { name: "", date: "Oct 6, 2026" }],
      ]),
    );
    const draft2 = draftOf(`Most lamps glow. | ${DOE}.`);
    const items = checkSettings({ draft: draft2, previousSubDoc: r1 }).signOffsToAssign!;
    const [unworked, datedCc, datedQc] = items;

    // Assigning only the unworked round-2 row leaves dated round-1 rows untouched.
    const r2a = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [{ key: unworked!.key, cc: "Cy Fenn", qc: "Di Reed" }],
    }).subDoc;
    expect(signOffSummary(r2a, "FN 1")).toEqual([
      ["1 CC Ana Lark: soon", "1 QC -: Oct 6, 2026", "2 CC Cy Fenn", "2 QC Di Reed"],
    ]);

    // Explicitly targeting dated rows changes only their name and keeps their date & storedDate.
    const r2b = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [
        { key: datedCc!.key, cc: "Eve Park" },
        { key: datedQc!.key, qc: "Ben Moss" },
      ],
    }).subDoc;
    expect(signOffSummary(r2b, "FN 1")).toEqual([
      ["1 CC Eve Park: soon", "1 QC Ben Moss: Oct 6, 2026", "2 CC -", "2 QC -"],
    ]);
    expect(readSubDoc(r2b).rows[0]!.signOffs[1]).toEqual({
      round: "1",
      job: "QC",
      name: "Ben Moss",
      date: "Oct 6, 2026",
      storedDate: "2026-10-06",
    });
  });

  test("ignores assignments for deleted footnotes, old parts, or unknown keys", () => {
    const r1 = round1([`Lamps glow. | ${DOE}.`]);
    const draft2 = draftOf(`Lamps glow. | ${DOE}.`);
    const { subDoc } = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [{ key: "missing", cc: "Nobody Here", qc: "Ghost" }],
    });
    expect(signOffSummary(subDoc, "FN 1")).toEqual([["1 CC Ana Lark", "1 QC Ben Moss"]]);
  });

  test("listSignOffsToAssign and applyBatchAssignments are pure (do not mutate input entries)", () => {
    const entry = {
      id: "f1",
      number: 1,
      atl: "Lamps glow.",
      fullSentence: "Lamps glow.",
      btl: `${DOE}.`,
      formats: { atl: [], fullSentence: [], btl: [] },
      change: { label: "New" as const },
      cc: [],
      qc: [],
      sources: [{ id: "s1", text: `${DOE}.`, formats: [] }],
    };
    const { items } = listSignOffsToAssign([entry], 2);
    const updated = applyBatchAssignments([entry], 2, [{ key: items[0]!.key, cc: "Cy Fenn" }]);
    expect(entry.sources[0]).not.toHaveProperty("signOffs");
    expect(updated[0]!.sources[0]!.signOffs).toEqual([
      { round: "2", job: "CC", name: "Cy Fenn", date: "" },
      { round: "2", job: "QC", name: "", date: "" },
    ]);
  });

  test("collapsing overlapping unworked sign-offs and updating a dated sign-off in the same batch never shifts indices", () => {
    const entry = {
      id: "f1",
      number: 1,
      atl: "Lamps glow.",
      fullSentence: "Lamps glow.",
      btl: `${DOE}.`,
      formats: { atl: [], fullSentence: [], btl: [] },
      change: { label: "Unchanged" as const },
      cc: [],
      qc: [],
      sources: [
        {
          id: "s1",
          text: `${DOE}.`,
          formats: [],
          signOffs: [
            { round: "1", job: "CC" as const, name: "Ana", date: "" },
            { round: "1", job: "CC" as const, name: "Ben", date: "" },
            { round: "1", job: "CC" as const, name: "Cy", date: "soon" },
            { round: "1", job: "QC" as const, name: "Ben", date: "" },
          ],
        },
      ],
    };
    const { items } = listSignOffsToAssign([entry], 2);
    const main = items.find((one) => one.key === "s1")!;
    const dated = items.find((one) => one.hasDate)!;
    const updated = applyBatchAssignments([entry], 2, [
      { key: main.key, cc: "Di" },
      { key: dated.key, cc: "Eve" },
    ]);
    expect(updated[0]!.sources[0]!.signOffs).toEqual([
      { round: "1", job: "CC", name: "Di", date: "" },
      { round: "1", job: "CC", name: "Eve", date: "soon" },
      { round: "1", job: "QC", name: "Ben", date: "" },
    ]);
  });

  test("end-to-end createSubDoc handles collapsing overlapping CC plus assigning a trailing dated blank-name QC", () => {
    const r1 = sign(
      round1(
        [`Lamps glow. | ${DOE}.`],
        [
          { person: "Ana Lark", footnotes: "1" },
          { person: "Ben Moss", footnotes: "1" },
        ],
        [{ person: "Cy Fenn", footnotes: "1" }],
      ),
      new Map([[2, { name: "", date: "Oct 6, 2026" }]]),
    );
    const draft2 = draftOf(`Lamps glow. | ${DOE}.`);
    const items = checkSettings({ draft: draft2, previousSubDoc: r1 }).signOffsToAssign!;
    const main = items.find((one) => !one.hasDate)!;
    const dated = items.find((one) => one.hasDate)!;
    const { subDoc } = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [
        { key: main.key, cc: "Di Reed" },
        { key: dated.key, qc: "Eve Park" },
      ],
    });
    expect(signOffSummary(subDoc, "FN 1")).toEqual([["1 CC Di Reed", "1 QC Eve Park: Oct 6, 2026"]]);
  });

  test("exposes an unworked earlier-round sign-off even when a later round added a new unworked sign-off for the same job", () => {
    const r1 = sign(
      round1(
        [`Lamps glow. | ${DOE}.`],
        [
          { person: "Ana Lark", footnotes: "1" },
          { person: "Ben Moss", footnotes: "1" },
        ],
        [{ person: "Cy Fenn", footnotes: "1" }],
      ),
      new Map([
        [1, { date: "Oct 6, 2026" }],
        [2, { date: "Oct 6, 2026" }],
      ]),
    );
    const draft2 = draftOf(`Lamps glow. | ${DOE.replace("9", "12")}.`);
    const items = checkSettings({ draft: draft2, previousSubDoc: r1 }).signOffsToAssign!;
    const earlier = items.find((one) => one.round === "1" && one.cc.open && one.cc.name === "Ana Lark");
    expect(earlier).toBeDefined();
    const main = items.find((one) => one.round === "2")!;
    const { subDoc } = createSubDoc({
      draft: draft2,
      previousSubDoc: r1,
      batchAssignments: [
        { key: main.key, cc: "Di Reed", qc: "Eve Park" },
        { key: earlier!.key, cc: "Fay Lin" },
      ],
    });
    expect(signOffSummary(subDoc, "FN 1")).toEqual([
      ["1 CC Fay Lin", "1 CC Ben Moss: Oct 6, 2026", "1 QC Cy Fenn: Oct 6, 2026", "2 CC Di Reed", "2 QC Eve Park"],
    ]);
  });

  test("keeps distinct non-numeric or blank round strings separate and preserves backgrounds when updating one row", () => {
    const entry = {
      id: "f1",
      number: 1,
      atl: "Lamps glow.",
      fullSentence: "Lamps glow.",
      btl: `${DOE}.`,
      formats: { atl: [], fullSentence: [], btl: [] },
      change: { label: "Unchanged" as const },
      cc: [],
      qc: [],
      sources: [
        {
          id: "s1",
          text: `${DOE}.`,
          formats: [],
          signOffs: [
            { round: "?", job: "CC" as const, name: "Ana", date: "", backgrounds: { "0": "FFFF00" } },
            { round: "", job: "CC" as const, name: "Ben", date: "" },
          ],
        },
      ],
    };
    const { items } = listSignOffsToAssign([entry], 2);
    expect(items.map((one) => [one.round, one.cc.name])).toEqual([
      ["?", "Ana"],
      ["", "Ben"],
    ]);
    const updated = applyBatchAssignments([entry], 2, [{ key: items[0]!.key, cc: "Di" }]);
    expect(updated[0]!.sources[0]!.signOffs).toEqual([
      { round: "?", job: "CC", name: "Di", date: "", backgrounds: { "0": "FFFF00" } },
      { round: "", job: "CC", name: "Ben", date: "" },
    ]);
  });

  test("shows a newer finished sign-off instead of hiding it behind an earlier unworked one", () => {
    const entry = {
      id: "f1",
      number: 1,
      atl: "Lamps glow.",
      fullSentence: "Lamps glow.",
      btl: `${DOE}.`,
      formats: { atl: [], fullSentence: [], btl: [] },
      change: { label: "Unchanged" as const },
      cc: [],
      qc: [],
      sources: [
        {
          id: "s1",
          text: `${DOE}.`,
          formats: [],
          signOffs: [
            { round: "1", job: "CC" as const, name: "Ana Lark", date: "" },
            { round: "2", job: "CC" as const, name: "Cy Fenn", date: "Oct 6, 2026" },
            { round: "2", job: "QC" as const, name: "Di Reed", date: "Oct 6, 2026" },
          ],
        },
      ],
    };
    const { items } = listSignOffsToAssign([entry], 3);
    expect(items).toHaveLength(1);
    expect(items[0]!.cc).toMatchObject({
      open: true,
      name: "Ana Lark",
      round: "1",
      newerDone: { name: "Cy Fenn", round: "2", date: "Oct 6, 2026" },
    });

    // When QC is also open in round 2, the main row shows CC as Done in round 2 and QC as open.
    entry.sources[0]!.signOffs[2]!.date = "";
    const withOpenQc = listSignOffsToAssign([entry], 3).items;
    expect(withOpenQc.find((one) => one.key === "s1")!.cc).toMatchObject({
      open: false,
      done: true,
      name: "Cy Fenn",
      round: "2",
      finishedDate: "Oct 6, 2026",
    });
    expect(withOpenQc.find((one) => one.key === "s1:earlier:CC:1")!.cc).toMatchObject({
      open: true,
      name: "Ana Lark",
      round: "1",
      newerDone: { name: "Cy Fenn", round: "2", date: "Oct 6, 2026" },
    });
  });

  test("merges duplicate programmatic assignment entries for the same key", () => {
    const entry = {
      id: "f1",
      number: 1,
      atl: "Lamps glow.",
      fullSentence: "Lamps glow.",
      btl: `${DOE}.`,
      formats: { atl: [], fullSentence: [], btl: [] },
      change: { label: "New" as const },
      cc: [],
      qc: [],
      sources: [{ id: "s1", text: `${DOE}.`, formats: [] }],
    };
    const updated = applyBatchAssignments([entry], 2, [
      { key: "s1", cc: "Ana Lark" },
      { key: "s1", qc: "Ben Moss" },
    ]);
    expect(updated[0]!.sources[0]!.signOffs).toEqual([
      { round: "2", job: "CC", name: "Ana Lark", date: "" },
      { round: "2", job: "QC", name: "Ben Moss", date: "" },
    ]);
  });
});
