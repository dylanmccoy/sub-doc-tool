import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { readBack } from "./support/read-back";

const draft = (atl: string, btl: string) => buildDraft({ body: p(t(atl), fn(1)), footnotes: { 1: btl } });
const round = (article: Uint8Array, previousSubDoc?: Uint8Array) => createSubDoc({ draft: article, previousSubDoc }).subDoc;

test("the previous ATL or BTL follows only the field that changed, for one round", () => {
  const first = round(draft("Several lamps glow.", "Lamp Act § 4."));
  const second = round(draft("Most lamps glow.", "Lamp Act § 4."), first);
  const third = round(draft("Most lamps glow.", "Lamp Act § 5."), second);
  const fourth = round(draft("Most lamps glow.", "Lamp Act § 5."), third);
  const fields = [first, second, third, fourth].map((doc) => readBack(doc)[0]!.fields);
  expect(fields.map((one) => [one["Previous ATL"], one["Previous BTL"]])).toEqual([
    [undefined, undefined],
    [["Several lamps glow."], undefined],
    [undefined, ["Lamp Act § 4."]],
    [undefined, undefined],
  ]);
  expect(readBack(fourth)[0]!.heading).toContain("Unchanged");
});
