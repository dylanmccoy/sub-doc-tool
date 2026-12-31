import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editEntries } from "./support/edit-word";
import { readBack, readIndexTable } from "./support/read-back";

const person = "A";
const draft = buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: "Lamp Act § 5." } });

function withDate(runs: string) {
  const { subDoc } = createSubDoc({ draft, cc: [{ person, footnotes: "1" }] });
  return editEntries(subDoc, (xml) =>
    xml.replace(/<w:showingPlcHdr\/><w:date>.*?<\/w:date><\/w:sdtPr><w:sdtContent>.*?<\/w:sdtContent>/, (control) =>
      control.replace("<w:showingPlcHdr/>", "").replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${runs}</w:sdtContent>`),
    ),
  );
}

const ccNeedsAttention = (subDoc: Uint8Array) =>
  readIndexTable(subDoc, "Needs attention this round").some(([who, job]) => who?.[0] === person && job?.[0] === "CC");

for (const [date, valid] of [
  ["Feb 30, 2026", false],
  ["2025-02-29", false],
  ["04/31/26", false],
  ["Feb 29, 2024", true],
  ["by Oct 6", false],
] as const) {
  test(`typed date "${date}" ${valid ? "completes" : "leaves open"} the cite check`, () => {
    const input = { draft, previousSubDoc: withDate(t(date)) };
    const { previousWarnings } = checkSettings(input);
    if (valid) expect(previousWarnings).toEqual([]);
    else expect(previousWarnings).toContainEqual(expect.stringContaining(`“${date}” isn't a date the tool can read`));
    const { subDoc } = createSubDoc(input);
    const [signOff] = readBack(subDoc)[0]!.sources[0]!.signOffs;
    expect(signOff).toMatchObject({ round: "1", who: person, job: "CC", date });
    expect(ccNeedsAttention(subDoc)).toBe(!valid);
  });
}
