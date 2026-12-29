import { strToU8, zipSync } from "fflate";
import { version } from "../package.json";
import type { Footnote } from "./draft-reader";
import { lines, pieces, trim, type Format, type FormatSpan, type FormattedText } from "./formatted-text";
import { W } from "./word-file";

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const WORD_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const escape = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Word needs these in this order. */
const formatting = ({ bold, italic, allCaps, smallCaps, strikethrough, doubleStrikethrough, underline, position }: Format) =>
  (bold ? "<w:b/>" : "") +
  (italic ? "<w:i/>" : "") +
  (allCaps ? "<w:caps/>" : "") +
  (smallCaps ? "<w:smallCaps/>" : "") +
  (strikethrough ? "<w:strike/>" : "") +
  (doubleStrikethrough ? "<w:dstrike/>" : "") +
  (underline ? `<w:u w:val="${escape(underline)}"/>` : "") +
  (position ? `<w:vertAlign w:val="${position}"/>` : "");
const run = (text: string, format: Format) => {
  const properties = formatting(format);
  return `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;
};
const formattedParagraph = (content: FormattedText, style?: string) =>
  `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ""}${pieces(content).map(({ text, format }) => run(text, format)).join("")}</w:p>`;
const paragraph = (text: string, style?: string) => formattedParagraph({ text, formats: [] }, style);
const field = (name: string, text: string, formats: FormatSpan[] = []) =>
  paragraph(name, "FieldName") + lines({ text, formats }).map((line) => formattedParagraph(line)).join("");

export interface Entry extends Footnote {
  /** The people assigned to the cite check. */
  cc: string[];
  /** The people assigned to the quote check. */
  qc: string[];
}

export interface SubDocSettings {
  /** Show the full sentence in entries whose ATL is only part of it. On unless it is set to false. */
  showFullSentence?: boolean;
  /** Names of blank fields added to every entry, in this order. */
  customFields?: string[];
}

/** Blank lines to put sourcing on. */
const ROOM = "\n\n";
/** A part can hold more than one source, when it isn't certain where one ends. So its name doesn't count sources. */
const partFields = ({ text, formats }: FormattedText, number: number, count: number) =>
  field(`BTL, part ${number} of ${count}`, text, formats) + field(`Sourcing for part ${number}`, ROOM);

const entry = (
  { number, atl, fullSentence, btl, formats, sources, cc, qc }: Entry,
  { showFullSentence = true, customFields = [] }: SubDocSettings,
) => {
  const whyNoAtl = fullSentence
    ? "(This footnote comes before all the text in its paragraph.)"
    : "(This footnote's paragraph has no visible text.)";
  return (
    paragraph(`FN ${number}`, "Heading2") +
    field("ATL", atl || whyNoAtl, formats.atl) +
    field("BTL", btl || "(This footnote has no visible text.)", formats.btl) +
    (showFullSentence && fullSentence !== atl ? field("Full sentence", fullSentence, formats.fullSentence) : "") +
    field("CC", cc.join("\n") || "Unassigned") +
    field("QC", qc.join("\n") || "Unassigned") +
    customFields.map((name) => field(name, "")).join("") +
    (sources.length > 1 ? sources.map((source, i) => partFields(trim(source), i + 1, sources.length)).join("") : field("Sourcing", ROOM))
  );
};

const styles = `<w:styles xmlns:w="${W}">
<w:docDefaults>
<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="80"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:pageBreakBefore/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="FieldName"><w:name w:val="Field Name"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="20"/></w:pPr><w:rPr><w:b/><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
</w:styles>`;

/** Writes a Word sub doc with one entry per footnote, each on its own page. */
export function writeSubDoc(entries: Entry[], settings: SubDocSettings = {}): Uint8Array {
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="${PACKAGE}/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="${WORD_TYPE}.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="${WORD_TYPE}.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="${WORD_TYPE}.settings+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`,
    "_rels/.rels": `<Relationships xmlns="${PACKAGE}/relationships">
<Relationship Id="rId1" Type="${OFFICE}/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="${PACKAGE}/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`,
    "word/_rels/document.xml.rels": `<Relationships xmlns="${PACKAGE}/relationships">
<Relationship Id="rId1" Type="${OFFICE}/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="${OFFICE}/relationships/settings" Target="settings.xml"/>
</Relationships>`,
    "word/document.xml": `<w:document xmlns:w="${W}"><w:body>${entries.map((one) => entry(one, settings)).join("")}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1008" w:right="1152" w:bottom="1008" w:left="1152" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    "word/styles.xml": styles,
    // Without this setting, Word opens the file in Compatibility Mode.
    "word/settings.xml": `<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
    "docProps/core.xml": `<cp:coreProperties xmlns:cp="${PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:description>Made with sub-doc-tool ${version}</dc:description></cp:coreProperties>`,
  };
  const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  return zipSync(Object.fromEntries(Object.entries(parts).map(([name, xml]) => [name, strToU8(header + xml)])));
}
