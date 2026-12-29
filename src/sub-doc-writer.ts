import { strToU8, zipSync } from "fflate";
import { version } from "../package.json";
import type { Job } from "./assignments";
import type { Footnote } from "./draft-reader";
import { GAP, NO_PROOF, NOTES, PROMPTS, SIGN_OFF_HEADER, toolFields } from "./entry-fields";
import { lines, pieces, type Format, type FormattedText } from "./formatted-text";
import { LABEL_COLORS, type Label } from "./labels";
import { markerNames, type SourceIds } from "./markers";
import { newRecord, RECORD, recordToXml, type RecordedFootnote, type RecordedSource } from "./record";
import { fingerprint, type Screenshot } from "./screenshots";
import { W } from "./word-file";

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006";
const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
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
const formattedRuns = (content: FormattedText) => pieces(content).map(({ text, format }) => run(text, format)).join("");
const styledRun = (text: string, style: string, properties = "") =>
  `<w:r><w:rPr><w:rStyle w:val="${style}"/>${properties}</w:rPr><w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;
const paragraph = (runs: string, style?: string) => `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ""}${runs}</w:p>`;

/** A name, then its text on the same line. The gap between them is plain, so that what people type there is plain too. */
const field = (name: string, { text, formats }: FormattedText = { text: "", formats: [] }, style?: string, mark = (label: string, rest: string) => label + rest) =>
  lines({ text, formats })
    .map((line, i) => paragraph(i === 0 ? mark(styledRun(name, "FieldLabel"), run(GAP, {}) + formattedRuns(line)) : formattedRuns(line), style))
    .join("");

export interface Entry extends Omit<Footnote, "sources">, Pick<RecordedFootnote, "id"> {
  sources: EntrySource[];
  /** The people assigned to the cite check. */
  cc: string[];
  /** The people assigned to the quote check. */
  qc: string[];
  /** How it differs from the previous round. Round 1 has none. */
  change?: Change;
}

export interface EntrySource extends FormattedText, Pick<RecordedSource, "id"> {
  /** Goes on the right side of its row, in this order. */
  screenshots?: Screenshot[];
}

export interface Change {
  label: Label;
  /** Its number in the previous round. */
  previousNumber?: number;
  /** What changed, in a few words. */
  reason?: string;
}

export interface SubDocSettings {
  /** Show the full sentence in entries whose ATL is only part of it. On unless it is set to false. */
  showFullSentence?: boolean;
  /** Names of blank fields added to every entry, in this order. */
  customFields?: string[];
}

/** Word stores sizes as whole twentieths of a point. */
const inches = (count: number) => Math.round(count * 1440);
const PAGE = { width: inches(14), height: inches(10), margin: inches(0.5) };
const CELL_PADDING = 108;
/** The left and right side of a source's row. */
const SIDE_WIDTHS = [inches(4.7), inches(8.3)];
/** Round, job, who and date done. Together they fit the left side. */
const SIGN_OFF_COLUMNS = [0.7, 0.6, 1.95, 1.2].map(inches);
const CURRENT_ROUND = "FFF8E5";

const cell = (width: number, content: string, background?: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${background ? `<w:shd w:val="clear" w:color="auto" w:fill="${background}"/>` : ""}</w:tcPr>${content}</w:tc>`;
/**
 * The widths are fixed, so that a large screenshot can't squeeze the other column. Word on the desktop goes by the cells
 * and Word in a browser by the grid, so both come from the same numbers.
 */
const table = (widths: number[], rows: string[]) =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${sum(widths)}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
  `<w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join("")}</w:tblGrid>${rows.join("")}</w:tbl>`;
const sum = (numbers: number[]) => numbers.reduce((total, number) => total + number, 0);

/** Makes blanks that people fill in or replace, and the markers of rows. Each needs its own ID in the file. */
class Controls {
  private count = 0;
  private markerCount = 0;

  /** When there is no text, it shows the prompt, which goes away once someone types. */
  private control(kind: string, text: string, prompt: string): string {
    this.count += 1;
    const properties = `<w:id w:val="${this.count}"/>${text ? "" : "<w:showingPlcHdr/>"}${kind}`;
    return `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${text ? run(text, {}) : styledRun(prompt, "PlaceholderText")}</w:sdtContent></w:sdt>`;
  }

  name = (person: string) => this.control("<w:text/>", person, PROMPTS.name);
  /** It shows the year, because Word stores one even when someone types only a month and day. */
  date = () =>
    this.control(
      '<w:date><w:dateFormat w:val="MMM d, yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>',
      "",
      PROMPTS.date,
    );

  /**
   * Ties a source's row to its IDs, with two markers that nobody sees around the start of a line. When someone copies a
   * row, Word copies the content control but leaves the bookmark in the original. They aren't locked, because Word then
   * refuses to add or delete rows.
   */
  marker = (ids: SourceIds) => (label: string, rest: string) => {
    this.count += 1;
    this.markerCount += 1;
    const { tag, bookmark } = markerNames(ids);
    return (
      `<w:bookmarkStart w:id="${this.markerCount}" w:name="${bookmark}"/>` +
      `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:id w:val="${this.count}"/><w15:appearance w15:val="hidden"/><w:text/></w:sdtPr>` +
      `<w:sdtContent>${label}</w:sdtContent></w:sdt>${rest}<w:bookmarkEnd w:id="${this.markerCount}"/>`
    );
  };
}

/** Collects the files of the screenshots, and makes the XML that shows them. */
class Pictures {
  readonly files: { name: string; linkId: string; screenshot: Screenshot }[] = [];

  show(screenshot: Screenshot): string {
    const number = this.files.length + 1;
    const name = `screenshot${number}.${screenshot.type}`;
    const linkId = `rIdScreenshot${number}`;
    this.files.push({ name, linkId, screenshot });
    const size = `cx="${Math.round(screenshot.width)}" cy="${Math.round(screenshot.height)}"`;
    return (
      `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${size}/>` +
      `<wp:docPr id="${number}" name="Screenshot ${number}"/><a:graphic><a:graphicData uri="${DRAWING}/picture">` +
      `<pic:pic><pic:nvPicPr><pic:cNvPr id="${number}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${linkId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    );
  }
}

/** A sign-off is done once it has a date. */
function signOffTable({ cc, qc }: Entry, controls: Controls): string {
  const row = (cells: string[], background: string) =>
    `<w:tr>${cells.map((content, i) => cell(SIGN_OFF_COLUMNS[i]!, paragraph(content, "SignOff"), background)).join("")}</w:tr>`;
  const signOffs = (job: Job, people: string[]) =>
    // Someone who is assigned with others signs off alone, so that it's clear who did the work.
    (people.length > 0 ? people : [""]).map((person) =>
      row([run("1", {}), run(job, { bold: true }), controls.name(person), controls.date()], CURRENT_ROUND),
    );
  const header = row(SIGN_OFF_HEADER.map((name) => styledRun(name, "FieldLabel")), "F2F2F2");
  return table(SIGN_OFF_COLUMNS, [header, ...signOffs("CC", cc), ...signOffs("QC", qc)]);
}

function heading({ number, change }: Entry): string {
  const was = change?.previousNumber !== undefined && change.previousNumber !== number ? ` (was ${change.previousNumber})` : "";
  const title = run(`FN ${number}${was}`, {});
  if (!change) return paragraph(title, "Heading2");
  const { text, background } = LABEL_COLORS[change.label];
  return (
    `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:shd w:val="clear" w:color="auto" w:fill="${background}"/></w:pPr>${title}` +
    `<w:r><w:rPr><w:color w:val="${text}"/></w:rPr><w:t xml:space="preserve">   ${change.label}</w:t></w:r>` +
    `${change.reason ? styledRun(`   ${change.reason}`, "WhatChanged", '<w:b w:val="0"/>') : ""}</w:p>`
  );
}

function entry(one: Entry, { showFullSentence = true, customFields = [] }: SubDocSettings, controls: Controls, pictures: Pictures): string {
  const rows = one.sources.map((source, i) => {
    const fields = toolFields(one, one.sources, i, showFullSentence);
    const marker = controls.marker({ footnoteId: one.id, sourceId: source.id });
    const left =
      fields.map(({ name, content, style }, at) => field(name, content, style, at === fields.length - 1 ? marker : undefined)).join("") +
      signOffTable(one, controls) +
      [...customFields, NOTES].map((name) => field(name, undefined, "ToFillIn")).join("");
    const right =
      source.screenshots?.map((screenshot) => paragraph(pictures.show(screenshot))).join("") ||
      paragraph(run(NO_PROOF, {}), "NoProof");
    return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(SIDE_WIDTHS[0]!, left)}${cell(SIDE_WIDTHS[1]!, right)}</w:tr>`;
  });
  return heading(one) + table(SIDE_WIDTHS, rows);
}

const styles = `<w:styles xmlns:w="${W}">
<w:docDefaults>
<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="80"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:pageBreakBefore/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="ATL"><w:name w:val="ATL"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="60" w:after="60"/></w:pPr><w:rPr><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="BTLPart"><w:name w:val="BTL Part"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="200"/></w:pPr><w:rPr><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="SignOff"><w:name w:val="Sign-off"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="40" w:after="40"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="ToFillIn"><w:name w:val="To Fill In"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="120"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="NoProof"><w:name w:val="No Proof"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:color w:val="A61C1C"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="FieldLabel"><w:name w:val="Field Label"/><w:qFormat/><w:rPr><w:b/><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="WhatChanged"><w:name w:val="What Changed"/><w:qFormat/><w:rPr><w:color w:val="444444"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="666666"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="${CELL_PADDING}" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="${CELL_PADDING}" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>`).join("")}</w:tblBorders></w:tblPr></w:style>
</w:styles>`;

/** Leaves out what later rounds don't need, such as what changed in this one. */
const footnoteRecord = ({ id, number, atl, fullSentence, btl, formats, sources, cc, qc }: Entry): RecordedFootnote => ({
  id,
  number,
  atl,
  fullSentence,
  btl,
  formats,
  sources: sources.map(({ id, text, formats, screenshots = [] }) => ({ id, text, formats, cc, qc, screenshots: screenshots.map(({ bytes }) => fingerprint(bytes)) })),
});

/** Writes a Word sub doc with one entry per footnote, each on its own page, and in it one row per source. */
export function writeSubDoc(entries: Entry[], settings: SubDocSettings = {}): Uint8Array {
  const { showFullSentence = true, customFields = [] } = settings;
  const record = newRecord({ round: 1, settings: { showFullSentence, customFields }, footnotes: entries.map(footnoteRecord) });
  const controls = new Controls();
  const pictures = new Pictures();
  const body = entries.map((one) => entry(one, settings, controls, pictures)).join("");
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="${PACKAGE}/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
${[...new Set(pictures.files.map(({ screenshot }) => screenshot.type))].map((type) => `<Default Extension="${type}" ContentType="image/${type}"/>`).join("")}
<Override PartName="/word/document.xml" ContentType="${WORD_TYPE}.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="${WORD_TYPE}.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="${WORD_TYPE}.settings+xml"/>
<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`,
    "_rels/.rels": `<Relationships xmlns="${PACKAGE}/relationships">
<Relationship Id="rId1" Type="${OFFICE}/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="${PACKAGE}/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`,
    "word/_rels/document.xml.rels": `<Relationships xmlns="${PACKAGE}/relationships">
<Relationship Id="rId1" Type="${OFFICE}/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="${OFFICE}/relationships/settings" Target="settings.xml"/>
<Relationship Id="rId3" Type="${OFFICE}/relationships/customXml" Target="../customXml/item1.xml"/>
${pictures.files.map(({ name, linkId }) => `<Relationship Id="${linkId}" Type="${OFFICE}/relationships/image" Target="media/${name}"/>`).join("")}
</Relationships>`,
    "customXml/item1.xml": recordToXml(record),
    "customXml/itemProps1.xml": `<ds:datastoreItem ds:itemID="{6F1B7C52-3D0A-4E5B-9C55-0A4D5E1F2B34}" xmlns:ds="${OFFICE}/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${RECORD}"/></ds:schemaRefs></ds:datastoreItem>`,
    "customXml/_rels/item1.xml.rels": `<Relationships xmlns="${PACKAGE}/relationships">
<Relationship Id="rId1" Type="${OFFICE}/relationships/customXmlProps" Target="itemProps1.xml"/>
</Relationships>`,
    "word/document.xml": `<w:document xmlns:w="${W}" xmlns:w15="${W15}" xmlns:mc="${MC}" xmlns:r="${OFFICE}/relationships" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:pic="${DRAWING}/picture" mc:Ignorable="w15"><w:body>${body}<w:sectPr><w:pgSz w:w="${PAGE.width}" w:h="${PAGE.height}" w:orient="landscape"/><w:pgMar w:top="${PAGE.margin}" w:right="${PAGE.margin}" w:bottom="${PAGE.margin}" w:left="${PAGE.margin}" w:header="${PAGE.margin}" w:footer="${PAGE.margin}" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    "word/styles.xml": styles,
    // Without the first setting, Word opens the file in Compatibility Mode. The second is Word's
    // option “Do not compress images in file”: a compressed screenshot would no longer match its fingerprint.
    "word/settings.xml": `<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:doNotAutoCompressPictures/></w:settings>`,
    "docProps/core.xml": `<cp:coreProperties xmlns:cp="${PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:description>Made with sub-doc-tool ${version}</dc:description></cp:coreProperties>`,
  };
  const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  return zipSync({
    ...Object.fromEntries(Object.entries(parts).map(([name, xml]) => [name, strToU8(header + xml)])),
    ...Object.fromEntries(pictures.files.map(({ name, screenshot }) => [`word/media/${name}`, screenshot.bytes])),
  });
}
