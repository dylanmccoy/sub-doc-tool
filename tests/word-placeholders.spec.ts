import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editRow } from "./support/edit-rows";
import { NOBODY, readBack, readIndexTable } from "./support/read-back";

const draft = buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: "Lamp Act § 5." } });
const attention = (subDoc: Uint8Array) => readIndexTable(subDoc, "Needs attention this round").map(([who, job]) => `${who} ${job}`);

const wrapCell = (kind: string) => (row: string) =>
  row.replace(
    new RegExp(
      `(<w:tc><w:tcPr>(?:(?!<\\/w:tcPr>).)*<\\/w:tcPr><w:p><w:pPr><w:pStyle w:val="SignOff"\\/><\\/w:pPr>)<w:sdt>(<w:sdtPr><w:id [^>]*\\/><w:showingPlcHdr\\/>${kind}.*?<\\/w:sdtPr>)<w:sdtContent>(.*?)<\\/w:sdtContent><\\/w:sdt><\\/w:p><\\/w:tc>`,
    ),
    (_, startCell: string, controlProperties: string, runs: string) =>
      `<w:sdt>${controlProperties}<w:sdtContent>${startCell}${runs}</w:p></w:tc></w:sdtContent></w:sdt>`,
  );

for (const { prompt, wrap } of [
  { prompt: "Enter a name", wrap: false },
  { prompt: "Cliquez ou appuyez ici pour entrer du texte.", wrap: false },
  { prompt: "Enter a name", wrap: true },
]) {
  test(`a displayed name prompt does not sign off CC (${prompt}, ${wrap ? "cell" : "run"} control)`, () => {
    const first = createSubDoc({ draft }).subDoc;
    const previousSubDoc = editRow(first, 0, (row) => {
      const changed = row
        .replace(">Unassigned: type a name<", `>${prompt}<`)
        .replace("<w:showingPlcHdr/><w:date>", "<w:date>")
        .replace(/<w:r><w:rPr><w:rStyle w:val="PlaceholderText"\/><\/w:rPr><w:t xml:space="preserve">pick a date<\/w:t><\/w:r>/, t("Oct 6, 2026"));
      if (!wrap) return changed;
      const wrapped = wrapCell("<w:text\\/>")(changed);
      if (wrapped === changed) throw new Error("The name control did not wrap its cell");
      return wrapped;
    });

    const preview = checkSettings({ draft, previousSubDoc });
    expect(preview.knownPeople).toEqual([]);
    expect(preview.previousWarnings.join(" ")).toContain("there is no name");
    const next = createSubDoc({ draft, previousSubDoc }).subDoc;
    expect(readBack(next)[0]!.sources[0]!.signOffs[0]).toMatchObject({ job: "CC", who: NOBODY, date: "Oct 6, 2026" });
    expect(attention(next)).toContain("Unassigned CC");
  });
}

for (const { prompt, wrap } of [
  { prompt: "Choisir une date", wrap: false },
  { prompt: "Oct 6, 2026", wrap: false },
  { prompt: "Oct 6, 2026", wrap: true },
]) {
  test(`a displayed date prompt keeps CC open for batch assignment (${prompt}, ${wrap ? "cell" : "run"} control)`, () => {
    const first = createSubDoc({ draft, cc: [{ person: "A", footnotes: "1" }] }).subDoc;
    const previousSubDoc = editRow(first, 0, (row) => {
      const changed = row.replace(">pick a date<", `>${prompt}<`);
      if (!wrap) return changed;
      const wrapped = wrapCell("<w:date>")(changed);
      if (wrapped === changed) throw new Error("The date control did not wrap its cell");
      return wrapped;
    });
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

test("a sign-off date with showingPlcHdr turned off still marks CC done", () => {
  const first = createSubDoc({ draft, cc: [{ person: "A", footnotes: "1" }] }).subDoc;
  const previousSubDoc = editRow(first, 0, (row) =>
    row.replace("<w:showingPlcHdr/><w:date>", '<w:showingPlcHdr w:val="false"/><w:date>').replace(">pick a date<", ">Oct 6, 2026<"),
  );
  const preview = checkSettings({ draft, previousSubDoc });
  expect(preview.previousWarnings).toEqual([]);
  const next = createSubDoc({ draft, previousSubDoc }).subDoc;
  expect(readBack(next)[0]!.sources[0]!.signOffs[0]).toMatchObject({ job: "CC", who: "A", date: "Oct 6, 2026" });
  expect(attention(next)).not.toContain("A CC");
});
