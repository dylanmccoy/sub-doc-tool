import { expect, test } from "@playwright/test";
import { version } from "../package.json";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { writeSubDoc } from "../src/sub-doc-writer";
import { buildDraft, fn, p, t } from "./fixtures/draft";

const italic = (text: string) => t(text).replace("<w:r>", "<w:r><w:rPr><w:i/></w:rPr>");
/** FN 1 cites two sources, and FN 2 cites one. */
const draft = buildDraft({
  body: p(t("Lamps glow"), fn(1), t(" and dim.")) + p(t("Oils burn."), fn(2)),
  footnotes: { 1: p(italic("See"), t(" Doe, Oils 5 (1803); Roe, Wicks 6 (1804).")), 2: "Id." },
});

test("a new sub doc gives back everything a later round needs", () => {
  const { subDoc } = createSubDoc({
    draft,
    cc: [{ person: "Ana Lark", footnotes: "1" }],
    qc: [
      { person: "Ben Moss", footnotes: "1-2" },
      { person: "Cy Fenn", footnotes: "2" },
    ],
    showFullSentence: false,
    customFields: ["Topic"],
  });

  const see = { start: 0, end: 3, format: { italic: true } };
  expect(readSubDoc(subDoc).record).toEqual({
    format: 1,
    toolVersion: version,
    round: 1,
    settings: { showFullSentence: false, customFields: ["Topic"] },
    footnotes: [
      {
        id: "f1",
        number: 1,
        atl: "Lamps glow",
        fullSentence: "Lamps glow and dim.",
        btl: "See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).",
        formats: { atl: [], fullSentence: [], btl: [see] },
        sources: [
          { id: "s1", text: "See Doe, Oils 5 (1803); ", formats: [see], cc: ["Ana Lark"], qc: ["Ben Moss"], screenshots: [] },
          { id: "s2", text: "Roe, Wicks 6 (1804).", formats: [], cc: ["Ana Lark"], qc: ["Ben Moss"], screenshots: [] },
        ],
      },
      {
        id: "f2",
        number: 2,
        atl: "Oils burn.",
        fullSentence: "Oils burn.",
        btl: "Id.",
        formats: { atl: [], fullSentence: [], btl: [] },
        sources: [{ id: "s3", text: "Id.", formats: [], cc: [], qc: ["Ben Moss", "Cy Fenn"], screenshots: [] }],
      },
    ],
  });
});

test("characters that Word or XML could change are stored exactly", () => {
  // A no-break space, a line separator, an invisible joiner, an emoji, a control character, and XML's own characters.
  const odd = "a\u00a0b\u2028c\u200dd\u{1f3ee}e\u0085f <&> ]]> \"q\" \\u0041 'z'";
  const formats = { atl: [], fullSentence: [], btl: [] };
  const sources = [{ id: "s1", text: odd, formats: [] }];
  const entry = { id: "f1", number: 1, atl: odd, fullSentence: odd, btl: odd, formats, sources, cc: [odd], qc: [] };
  const { record } = readSubDoc(writeSubDoc([entry], { customFields: [odd] }));
  const { atl, fullSentence, btl, sources: stored } = record.footnotes[0]!;
  expect([atl, fullSentence, btl, stored[0]!.text, stored[0]!.cc[0], record.settings.customFields[0]]).toEqual(Array(6).fill(odd));
});
