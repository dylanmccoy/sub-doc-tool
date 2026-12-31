import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editRow } from "./support/edit-rows";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";

const draft = buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: "Lamp Act § 5." } });
const attention = (subDoc: Uint8Array) => readIndexTable(subDoc, "Needs attention this round").map(([who, job]) => `${who} ${job}`);

for (const prompt of ["Enter a name", "Cliquez ou appuyez ici pour entrer du texte."]) {
  test(`a displayed name prompt does not sign off CC (${prompt})`, () => {
    const first = createSubDoc({ draft }).subDoc;
    const previousSubDoc = editRow(first, 0, (row) =>
      row.replace(">Unassigned: type a name<", `>${prompt}<`).replace('<w:showingPlcHdr/><w:date>', '<w:date>').replace(/<w:r><w:rPr><w:rStyle w:val="PlaceholderText"\/><\/w:rPr><w:t xml:space="preserve">pick a date<\/w:t><\/w:r>/, t("Oct 6, 2026")),
    );

    const preview = checkSettings({ draft, previousSubDoc });
    expect(preview.knownPeople).toEqual([]);
    expect(preview.previousWarnings.join(" ")).toContain("there is no name");
    const next = createSubDoc({ draft, previousSubDoc }).subDoc;
    expect(readBack(next)[0]!.sources[0]!.signOffs[0]).toMatchObject({ job: "CC", who: NOBODY, date: "Oct 6, 2026" });
    expect(attention(next)).toContain("Unassigned CC");
  });
}

for (const prompt of ["Choisir une date", "Oct 6, 2026"]) {
  test(`a displayed date prompt keeps CC open for batch assignment (${prompt})`, () => {
    const first = createSubDoc({ draft, cc: [{ person: "A", footnotes: "1" }] }).subDoc;
    const previousSubDoc = editRow(first, 0, (row) => row.replace(">pick a date<", `>${prompt}<`));
    const preview = checkSettings({ draft, previousSubDoc });
    expect(preview.knownPeople).toEqual(["A"]);
    expect(preview.previousWarnings).toEqual([]);
    const open = preview.signOffsToAssign?.find(({ hasDate, cc }) => !hasDate && cc.open);
    expect(open?.cc).toMatchObject({ name: "A", done: false });
    const next = createSubDoc({ draft, previousSubDoc, batchAssignments: [{ key: open!.key, cc: "B" }] }).subDoc;
    expect(readBack(next)[0]!.sources[0]!.signOffs[0]).toMatchObject({ job: "CC", who: "B", date: "[pick a date]" });
    expect(attention(next)).toContain("B CC");
  });
}
