import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { readDraft } from "../src/draft-reader";
import { LeadError } from "../src/lead-error";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { gone, parMark, tracked, trackedShapes } from "./fixtures/tracked-shapes";
import { readBack } from "./support/read-back";

const footnotes = { 1: "One.", 2: "Two." };
const NOTICE = "This draft has tracked changes. The sub doc reads them as if they were all accepted.";
const change = 'w:id="1" w:author="Editor A" w:date="2026-01-01T00:00:00Z"';

test.describe("tracked changes are read as Word shows them once they are accepted", () => {
  for (const { name, parts, footnotes: expected } of trackedShapes) {
    test(name, () => {
      const draft = readDraft(buildDraft(parts));
      expect(draft.footnotes.map(({ number, fullSentence, btl }) => [number, fullSentence, btl])).toEqual(expected);
      expect(draft.warnings).toEqual([NOTICE]);
    });
  }
});

test("only accepted text and footnotes reach the sub doc", () => {
  const body =
    p(t("Lamps "), tracked("del", gone("never ")), tracked("ins", t("often ")), t("glow"), fn(1), tracked("del", fn(2)), t(" here."));
  const note = p(t("See "), tracked("del", gone("Wick")), tracked("ins", t("Lamp")), t(" 9."));
  const seen = readBack(createSubDoc({ draft: buildDraft({ body, footnotes: { 1: note, 2: "Two." } }) }).subDoc);
  expect(seen.map(({ heading, fields }) => [heading, fields.ATL, fields.BTL, fields["Full sentence"]])).toEqual([
    ["FN 1", ["Lamps often glow"], ["See Lamp 9."], ["Lamps often glow here."]],
  ]);
});

test("the ATL runs across two joined paragraphs", () => {
  const body = p(parMark("del"), t("Lamps glow,"), fn(1), t(" but they")) + p(t(" dim at dawn."), fn(2));
  expect(readDraft(buildDraft({ body, footnotes })).footnotes.map(({ atl }) => atl)).toEqual(["Lamps glow,", "but they dim at dawn."]);
});

test("a field whose middle was deleted hides nothing after it", () => {
  const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const body = p(field("begin"), tracked("del", field("separate"), gone("IV"), field("end")), t("Lamps glow."), fn(1));
  expect(readDraft(buildDraft({ body, footnotes })).footnotes[0]!.fullSentence).toBe("Lamps glow.");
});

test.describe("the lead is told that a draft has tracked changes", () => {
  const cases: [name: string, body: string, note?: string][] = [
    ["formatting", p(`<w:r><w:rPr><w:i/><w:rPrChange ${change}><w:rPr/></w:rPrChange></w:rPr><w:t>Lamps glow.</w:t></w:r>`, fn(1))],
    ["a paragraph's style", p(`<w:pPr><w:pPrChange ${change}><w:pPr/></w:pPrChange></w:pPr>`, t("Lamps glow."), fn(1))],
    ["only in a footnote", p(t("Lamps glow."), fn(1)), p(t("Id. "), tracked("ins", t("at 9.")))],
  ];
  for (const [name, body, note = "One."] of cases) {
    test(name, () => expect(readDraft(buildDraft({ body, footnotes: { 1: note } })).warnings).toEqual([NOTICE]));
  }

  test("and not when it has none", () => {
    expect(readDraft(buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes })).warnings).toEqual([]);
  });
});

test("a draft whose footnotes were all deleted says so", () => {
  const draft = buildDraft({ body: p(t("Lamps glow."), tracked("del", fn(1))), footnotes });
  expect(() => readDraft(draft)).toThrow(
    new LeadError(
      "Every footnote in this draft is deleted in a tracked change, so no sub doc was made. To keep them, reject those " +
        "changes in Word, save, then try again.",
    ),
  );
});

test("a footnote mark the tool can't read isn't called deleted when nothing was tracked", () => {
  const box = `<w:r><w:drawing><wp:anchor><w:txbxContent>${p(t("Lamps glow."), fn(1))}</w:txbxContent></wp:anchor></w:drawing></w:r>`;
  expect(() => readDraft(buildDraft({ body: p(box), footnotes }))).toThrow(/^This draft has no Word footnotes/);
});

test("a deleted endnote isn't reported", () => {
  const body = p(t("Lamps glow."), fn(1), tracked("del", '<w:r><w:endnoteReference w:id="1"/></w:r>'));
  expect(readDraft(buildDraft({ body, footnotes })).warnings).toEqual([NOTICE]);
});
