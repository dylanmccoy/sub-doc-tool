/** Builds small, invented Word drafts out of the XML that Word itself would write. */
import { strToU8, zipSync } from "fflate";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;");

/** A run of text. */
export const t = (text: string) => `<w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
/** A footnote mark that Word numbers. */
export const fn = (id: number) =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
/** A footnote mark typed by the author, such as the * of an author note. */
export const customFn = (id: number, mark = "*") =>
  `<w:r><w:footnoteReference w:customMarkFollows="1" w:id="${id}"/><w:t>${mark}</w:t></w:r>`;
/** The settings of a paragraph that uses a style. */
export const parStyle = (id: string) => `<w:pPr><w:pStyle w:val="${id}"/></w:pPr>`;
export const p = (...content: string[]) => `<w:p>${content.join("")}</w:p>`;

export interface DraftParts {
  /** The XML inside w:body. */
  body: string;
  /** Footnote text by id: plain text, or XML that starts with "<". */
  footnotes?: Record<number, string>;
  /** The XML inside w:settings. */
  settings?: string;
  /** The XML inside w:styles. */
  styles?: string;
  /** Changes any finished part, for example to use the strict namespaces. */
  edit?: (xml: string) => string;
}

export function buildDraft({ body, footnotes, settings, styles, edit = (x) => x }: DraftParts): Uint8Array {
  const mark = "<w:r><w:footnoteRef/></w:r>";
  const notes = Object.entries(footnotes ?? {}).map(
    ([id, text]) =>
      `<w:footnote w:id="${id}">${text.startsWith("<") ? text : p(mark, t(" " + text))}</w:footnote>`,
  );
  const parts: Record<string, string> = {
    "[Content_Types].xml":
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/>` +
      `<Override PartName="/word/settings.xml" ContentType="${CT}.settings+xml"/>` +
      (styles ? `<Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/>` : "") +
      (footnotes ? `<Override PartName="/word/footnotes.xml" ContentType="${CT}.footnotes+xml"/>` : "") +
      "</Types>",
    "_rels/.rels":
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
    "word/_rels/document.xml.rels":
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${REL}/settings" Target="settings.xml"/>` +
      (styles ? `<Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/>` : "") +
      (footnotes ? `<Relationship Id="rId2" Type="${REL}/footnotes" Target="footnotes.xml"/>` : "") +
      "</Relationships>",
    "word/document.xml": `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    "word/settings.xml": `<w:settings ${NS}>${settings ?? ""}</w:settings>`,
  };
  if (styles) parts["word/styles.xml"] = `<w:styles ${NS}>${styles}</w:styles>`;
  if (footnotes) {
    parts["word/footnotes.xml"] =
      `<w:footnotes ${NS}>` +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      `${notes.join("")}</w:footnotes>`;
  }
  return zipSync(
    Object.fromEntries(
      Object.entries(parts).map(([name, xml]) => [
        name,
        strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + edit(xml)),
      ]),
    ),
  );
}
