import { expect, test } from "@playwright/test";
import { createSubDoc, type CreateSubDocInput } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { readBack } from "./support/read-back";

/** A made-up draft with footnotes 1 to `count`. */
const draftWith = (count: number, settings?: string) => {
  const ids = Array.from({ length: count }, (_, i) => i + 1);
  return buildDraft({
    body: ids.map((id) => p(t(`Lantern ${id} glows.`), fn(id))).join(""),
    footnotes: Object.fromEntries(ids.map((id) => [id, `Note ${id}.`])),
    settings,
  });
};

const create = (count: number, input: Omit<CreateSubDocInput, "draft"> = {}) => {
  const result = createSubDoc({ draft: draftWith(count), ...input });
  return { ...result, entries: readBack(result.subDoc) };
};

test("each entry shows its CC and QC people, or Unassigned", () => {
  const { entries } = create(4, {
    cc: [
      { person: "Ana Lark", footnotes: "1-2" },
      { person: "Ben Moss", footnotes: "2, 4" },
    ],
    qc: [{ person: "Cy Fenn", footnotes: "1, 3-4" }],
  });
  expect(entries.map(({ heading, fields }) => [heading, fields.CC, fields.QC])).toEqual([
    ["FN 1", ["Ana Lark"], ["Cy Fenn"]],
    ["FN 2", ["Ana Lark", "Ben Moss"], ["Unassigned"]],
    ["FN 3", ["Unassigned"], ["Cy Fenn"]],
    ["FN 4", ["Ben Moss"], ["Cy Fenn"]],
  ]);
});

test("custom fields appear blank in every entry, in the order entered", () => {
  const { entries } = create(2, { customFields: ["Pages & notes", "Bluebook rule", "Another check"] });
  for (const { fields } of entries) {
    expect(Object.entries(fields).slice(-4)).toEqual([
      ["Pages & notes", [""]],
      ["Bluebook rule", [""]],
      ["Another check", [""]],
      ["Sourcing", ["", "", ""]],
    ]);
  }
});
