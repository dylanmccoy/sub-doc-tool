import { expect, test } from "@playwright/test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { version } from "../package.json";
import { createSubDoc } from "../src/create-sub-doc";
import { LeadError } from "../src/lead-error";
import { buildDraft, customFn, fn, p, t } from "./fixtures/draft";
import { NOBODY, readBack } from "./support/read-back";

/** What a source shows before anyone has worked on it. */
const UNTOUCHED = {
  signOffs: ["CC", "QC"].map((job) => ({ round: "1", job, who: NOBODY, date: "[pick a date]" })),
  proof: ["No proof yet. Paste the screenshot over this line."],
};

test("a draft becomes a sub doc with one entry per numbered footnote, in article order", () => {
  const draft = buildDraft({
    body:
      p(t("Lanterns were taxed by weight."), fn(7), t(" Few towns objected"), fn(2), t(" at first.")) +
      p(t("The tax ended in 1911."), fn(5)),
    footnotes: { 2: "Second & last <notice>.", 5: "Third note.", 7: "First note." },
  });

  const { subDoc, entryCount, warnings } = createSubDoc({ draft });

  expect(entryCount).toBe(3);
  expect(warnings).toEqual([]);
  const seen = readBack(subDoc);
  expect(seen.map(({ heading, inNavigation, startsNewPage }) => [heading, inNavigation, startsNewPage])).toEqual([
    ["FN 1", true, true],
    ["FN 2", true, true],
    ["FN 3", true, true],
  ]);
  expect(seen.map(({ sources }) => sources)).toEqual([
    [
      {
        footnote: "FN 1",
        fields: { ATL: ["Lanterns were taxed by weight."], BTL: ["First note."], "BTL part 1 of 1": ["First note."], Notes: [""] },
        ...UNTOUCHED,
      },
    ],
    [
      {
        footnote: "FN 2",
        fields: {
          ATL: ["Few towns objected"],
          BTL: ["Second & last <notice>."],
          "Full sentence": ["Few towns objected at first."],
          "BTL part 1 of 1": ["Second & last <notice>."],
          Notes: [""],
        },
        ...UNTOUCHED,
      },
    ],
    [
      {
        footnote: "FN 3",
        fields: { ATL: ["The tax ended in 1911."], BTL: ["Third note."], "BTL part 1 of 1": ["Third note."], Notes: [""] },
        ...UNTOUCHED,
      },
    ],
  ]);
});

test("the lead can turn the full sentence off", () => {
  const draft = buildDraft({ body: p(t("Lamps glow"), fn(1), t(" and dim.")), footnotes: { 1: "One." } });
  const fields = (showFullSentence?: boolean) => readBack(createSubDoc({ draft, showFullSentence }).subDoc)[0]!.fields;
  expect(fields()["Full sentence"]).toEqual(["Lamps glow and dim."]);
  expect(fields(true)).toEqual(fields());
  expect(fields(false)).toEqual({ ATL: ["Lamps glow"], BTL: ["One."], "BTL part 1 of 1": ["One."], Notes: [""] });
});

test("a footnote that cites several sources is divided into them, and one that isn't certain stays whole", () => {
  const footnotes = { 1: "See Lamp Act (n 3) § 4; Doe, Oils 5 (1803) (naming wax; tallow). But see Roe, Wicks 6 (1804).", 2: "Lamps glowed; oils burned." };
  const seen = readBack(createSubDoc({ draft: buildDraft({ body: p(t("Lamps glow."), fn(1), t(" Oils burn."), fn(2)), footnotes }) }).subDoc);
  const sources = seen.map((entry) => entry.sources.map(({ fields }) => Object.entries(fields).find(([name]) => name.startsWith("BTL part"))));
  expect(sources).toEqual([
    [
      ["BTL part 1 of 3", ["See Lamp Act (n 3) § 4;"]],
      ["BTL part 2 of 3", ["Doe, Oils 5 (1803) (naming wax; tallow)."]],
      ["BTL part 3 of 3", ["But see Roe, Wicks 6 (1804)."]],
    ],
    // It holds two sources or none, so its name can't say how many.
    [["BTL part 1 of 1", ["Lamps glowed; oils burned."]]],
  ]);
});

const body = p(t("Lanterns glow."), fn(1));
const footnotes = { 1: "One." };
const good = buildDraft({ body, footnotes });

const NOT_WORD = "This isn't a Word document. Select the article draft, saved as a Word Document (.docx).";
const DAMAGED =
  "This Word file looks damaged, so no sub doc was made. Open it in Word, save a new copy as a Word Document (.docx), " +
  "then select that copy.";
const NO_FOOTNOTES =
  "This draft has no Word footnotes, so no sub doc was made. If it shows note numbers, they may have been typed by " +
  "hand instead of added with Insert Footnote in Word.";

test.describe("a file that can't be used gets a clear message", () => {
  const zip = (files: Record<string, string>) =>
    zipSync(Object.fromEntries(Object.entries(files).map(([name, text]) => [name, strToU8(text)])));
  const relTo = (target: string) =>
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" ' +
    `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/></Relationships>`;

  const cases: [name: string, bytes: Uint8Array, message: string][] = [
    ["an empty file", new Uint8Array(), NOT_WORD],
    ["a PDF", strToU8("%PDF-1.7 made up"), NOT_WORD],
    ["a zip file", zip({ "notes.txt": "made up" }), NOT_WORD],
    [
      "an Excel workbook",
      zip({ "_rels/.rels": relTo("xl/workbook.xml"), "xl/workbook.xml": '<workbook xmlns="urn:x"/>' }),
      NOT_WORD,
    ],
    ["an Excel binary workbook", zip({ "_rels/.rels": relTo("xl/workbook.bin"), "xl/workbook.bin": "made up" }), NOT_WORD],
    [
      "an older .doc file or one with a password",
      new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]),
      "This file is in an older format (.doc) or has a password. Open it in Word, remove any password, save it as a " +
        "Word Document (.docx), then select that copy.",
    ],
    ["a cut-off download", good.slice(0, good.length - 40), DAMAGED],
    ["broken XML", buildDraft({ body: "<w:p>", footnotes }), DAMAGED],
    ["a footnote whose text is missing", buildDraft({ body, footnotes: { 2: "Two." } }), DAMAGED],
    ["a footnote mark but no footnotes at all", buildDraft({ body }), DAMAGED],
    ["no footnotes", buildDraft({ body: p(t("Lanterns glow.")) }), NO_FOOTNOTES],
    [
      "only notes marked *",
      buildDraft({ body: p(t("Lanterns glow."), customFn(1)), footnotes }),
      "The only footnotes in this draft have their own marks, such as *, instead of numbers, so no sub doc was made.",
    ],
    [
      "only endnotes",
      buildDraft({ body: p(t("Lanterns glow."), '<w:r><w:endnoteReference w:id="1"/></w:r>') }),
      "This draft has endnotes instead of footnotes, so no sub doc was made. Convert them to footnotes in Word, save, " +
        "then try again.",
    ],
  ];
  for (const [name, draft, message] of cases) {
    test(name, () => {
      let error: unknown;
      try {
        createSubDoc({ draft });
      } catch (caught) {
        error = caught;
      }
      expect(error).toBeInstanceOf(LeadError);
      expect((error as LeadError).message).toBe(message);
    });
  }
});

test("a draft saved in Word's strict format works too", () => {
  const strict = (xml: string) =>
    xml
      .replaceAll("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://purl.oclc.org/ooxml/wordprocessingml/main")
      .replaceAll("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships");
  const { subDoc } = createSubDoc({ draft: buildDraft({ body, footnotes, edit: strict }) });
  expect(readBack(subDoc).map((entry) => entry.fields.BTL)).toEqual([["One."]]);
});

test("the draft's bytes are never changed", () => {
  const draft = good.slice();
  createSubDoc({ draft });
  expect(draft).toEqual(good);
});

test("the sub doc records the version of the tool that made it", () => {
  const core = strFromU8(unzipSync(createSubDoc({ draft: good }).subDoc)["docProps/core.xml"]!);
  expect(core).toContain(`Made with sub-doc-tool ${version}<`);
});
