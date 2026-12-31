import { expect, test } from "@playwright/test";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editPart } from "./support/edit-word";
import { readBack } from "./support/read-back";

for (const [strict, usual] of [
  ["http://purl.oclc.org/ooxml/wordprocessingml/main", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"],
  ["http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"],
] as const) {
  test(`literal ${strict.split("/").at(-1)} URL stays in ATL and BTL and its edit changes the entry`, () => {
    const draft = (url: string) => buildDraft({
      body: p(t(`See ${strict}.`), fn(1)),
      footnotes: { 1: `See ${url}.` },
    });
    const { subDoc } = createSubDoc({ draft: draft(strict) });
    expect(readBack(subDoc)[0]!.fields).toMatchObject({ ATL: [`See ${strict}.`], BTL: [`See ${strict}.`] });
    const second = createSubDoc({ draft: draft(usual), previousSubDoc: subDoc });
    expect(second.labels).toEqual({ Changed: 1 });
    expect(readBack(second.subDoc)[0]!.fields.BTL).toEqual([`See ${usual}.`]);
  });
}

for (const part of ["_rels/.rels", "word/_rels/document.xml.rels"]) {
  test(`prefixed relationships in ${part} give the same entry as default namespaces`, () => {
    const draft = buildDraft({ body: p(t("Lanterns glow."), fn(1)), footnotes: { 1: "Lamp Act § 5." } });
    const prefixed = editPart(draft, part, (xml) => xml
      .replace('xmlns="', 'xmlns:pkg="')
      .replace(/<(\/?)(Relationships?)(?=[\s/>])/g, "<$1pkg:$2"));
    const ordinary = readBack(createSubDoc({ draft }).subDoc);
    expect(readBack(createSubDoc({ draft: prefixed }).subDoc)).toEqual(ordinary);
  });
}

test("a character reference in a Strict namespace gives the same entry as the literal namespace", () => {
  const uri = "http://purl.oclc.org/ooxml/wordprocessingml/main";
  const draft = (namespace: string) => buildDraft({
    body: p(t("Lanterns glow."), fn(1)),
    footnotes: { 1: "Lamp Act § 5." },
    edit: (xml) => xml.replaceAll("http://schemas.openxmlformats.org/wordprocessingml/2006/main", namespace),
  });
  const plain = readBack(createSubDoc({ draft: draft(uri) }).subDoc);
  for (const encoded of [
    uri.replace(/n$/, "&#110;"),
    uri.replace(/n$/, "&#x6e;"),
    uri.replace("ooxml/", "ooxml&#47;"),
  ]) {
    expect(readBack(createSubDoc({ draft: draft(encoded) }).subDoc)).toEqual(plain);
  }
});
