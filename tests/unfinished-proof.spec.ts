import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editRow, picture, prove, screenshots, sign } from "./support/edit-rows";
import { readPictures } from "./support/sourcing";

const draft = (page: number) =>
  buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: `Lamp v. Wick, 500 U.S. 1, ${page} (1991).` } });
const hasReminder = (doc: Uint8Array) => strFromU8(unzipSync(doc)["word/document.xml"]!).includes("Check that the proof still fits");

for (const [name, date, reminder] of [
  ["A", "by Friday", true],
  ["", "Oct 6, 2026", true],
  ["", "", true],
  ["A", "Oct 6, 2026", false],
] as const) test(`screenshot reminder with name "${name}" and date "${date}"`, () => {
  const first = createSubDoc({ draft: draft(5) }).subDoc;
  const withProof = editRow(screenshots(first, 1), 0, prove(p(picture("rIdShot1", 914400, 457200))));
  const second = createSubDoc({ draft: draft(7), previousSubDoc: withProof }).subDoc;
  expect(readPictures(second)).toHaveLength(1);
  expect(hasReminder(second)).toBe(true);
  const partial = editRow(second, 0, sign(name, date));
  const third = createSubDoc({ draft: draft(7), previousSubDoc: partial }).subDoc;
  expect(hasReminder(third)).toBe(reminder);
  expect(readPictures(third)).toEqual(readPictures(second));
});

test("one completed job keeps the reminder until the other is finished", () => {
  const first = createSubDoc({ draft: draft(5) }).subDoc;
  const withProof = editRow(screenshots(first, 1), 0, prove(p(picture("rIdShot1", 914400, 457200))));
  const second = createSubDoc({ draft: draft(7), previousSubDoc: withProof }).subDoc;
  expect(readPictures(second)).toHaveLength(1);
  const mixed = editRow(second, 0, (row) => sign("A", "Oct 6, 2026")(row).replace("Oct 6, 2026", "by Friday"));
  const third = createSubDoc({ draft: draft(7), previousSubDoc: mixed }).subDoc;
  expect(hasReminder(third)).toBe(true);
  const finished = editRow(third, 0, sign("A", "Oct 6, 2026"));
  const fourth = createSubDoc({ draft: draft(7), previousSubDoc: finished }).subDoc;
  expect(hasReminder(fourth)).toBe(false);
  expect(readPictures(fourth)).toEqual(readPictures(second));
});
