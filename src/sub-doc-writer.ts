import { strToU8, zipSync } from "fflate";
import { version } from "../package.json";
import { Bookmarks } from "./bookmarks";
import { Comments } from "./comment-writer";
import { signOffsOf, type Entry, type EntrySource } from "./entry";
import { BACK_TO_INDEX, DELETED_ABOUT, DELETED_PROOF, DELETED_TITLE, EARLIER_PROOF, GAP, HEADING_GAP, headingParts, NAME_STYLE, NO_PROOF, NOTES, PROMPTS, SIGN_OFF_HEADER, toolFields } from "./entry-fields";
import { writeIndex } from "./index-page";
import { isDeleted, LABEL_COLORS } from "./labels";
import { headingBookmark, markerNames, type SourceIds } from "./markers";
import { cell, escape, inches, labelRun, paragraph, run, styledRun, table } from "./markup";
import { newRecord, RECORD_NAMESPACE, recordToXml, type RecordedFootnote, type RecordedSource } from "./record";
import { fingerprint, type Screenshot } from "./screenshots";
import { isDone, namesIn, type SignOff } from "./sign-offs";
import { W } from "./word-file";

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006";
const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const WORD_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/** A name, then its text on the same line. The gap between them is plain, so that what people type there is plain too. */
const field = (name: string, lines = [""], style?: string, mark = (label: string, rest: string) => label + rest) =>
  lines.map((runs, i) => paragraph(i === 0 ? mark(styledRun(name, NAME_STYLE), run(GAP, {}) + runs) : runs, style)).join("");

export interface SubDocSettings {
  /** Show the full sentence in entries whose ATL is only part of it. On unless it is set to false. */
  showFullSentence?: boolean;
  /** Names of blank fields added to every entry, in this order. */
  customFields?: string[];
}

const PAGE = { width: inches(14), height: inches(10), margin: inches(0.5) };
const CELL_PADDING = 108;
/** The left and right side of a source's row. */
const SIDE_WIDTHS = [inches(4.7), inches(8.3)];
/** Round, job, who and date done. Together they fit the left side. */
const SIGN_OFF_COLUMNS = [0.7, 0.6, 1.95, 1.2].map(inches);
const NOT_DONE = "FFF8E5";
const DONE = "FFFFFF";

/** Makes blanks that people fill in or replace, and the markers of rows. Each needs its own ID in the file. */
class Controls {
  private count = 0;

  constructor(private readonly bookmarks: Bookmarks) {}

  /** When there is no text, it shows the prompt, which goes away once someone types. */
  private control(kind: string, text: string, prompt: string): string {
    this.count += 1;
    const properties = `<w:id w:val="${this.count}"/>${text ? "" : "<w:showingPlcHdr/>"}${kind}`;
    return `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${text ? run(text, {}) : styledRun(prompt, "PlaceholderText")}</w:sdtContent></w:sdt>`;
  }

  name = (person: string) => this.control("<w:text/>", person, PROMPTS.name);
  /** It shows the year, because Word stores one even when someone types only a month and day. */
  date = ({ date, storedDate }: SignOff) =>
    this.control(
      `<w:date${storedDate ? ` w:fullDate="${escape(storedDate)}T00:00:00Z"` : ""}>` +
        '<w:dateFormat w:val="MMM d, yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>',
      date,
      PROMPTS.date,
    );

  /**
   * Ties a source's row to its IDs, with two markers that nobody sees around the start of a line. When someone copies a
   * row, Word copies the content control but leaves the bookmark in the original. They aren't locked, because Word then
   * refuses to add or delete rows.
   */
  marker = (ids: SourceIds) => (label: string, rest: string) => {
    this.count += 1;
    const { tag, bookmark } = markerNames(ids);
    return this.bookmarks.mark(
      bookmark,
      `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:id w:val="${this.count}"/><w15:appearance w15:val="hidden"/><w:text/></w:sdtPr>` +
      `<w:sdtContent>${label}</w:sdtContent></w:sdt>${rest}`,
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

function signOffTable(all: SignOff[], controls: Controls): string {
  const row = (cells: string[], background: string) =>
    `<w:tr>${cells.map((content, i) => cell(SIGN_OFF_COLUMNS[i]!, paragraph(content, "SignOff"), background)).join("")}</w:tr>`;
  const header = row(SIGN_OFF_HEADER.map((name) => styledRun(name, NAME_STYLE)), "F2F2F2");
  const signOffs = all.map((one) =>
    row([run(one.round, {}), run(one.job, { bold: true }), controls.name(one.name), controls.date(one)], isDone(one) ? DONE : NOT_DONE),
  );
  return table(SIGN_OFF_COLUMNS, [header, ...signOffs]);
}

function heading(entry: Entry, bookmarks: Bookmarks): string {
  const { change } = entry;
  const [number, , reason] = headingParts(entry);
  // The hidden bookmark shows the reader whose heading it is, whatever people type beside it.
  const title = bookmarks.markEntry(entry, bookmarks.mark(headingBookmark(entry.id), run(number, {})));
  const back = run("      ", {}) + bookmarks.linkToIndex(styledRun(BACK_TO_INDEX, "Hyperlink", '<w:b w:val="0"/><w:sz w:val="20"/><w:szCs w:val="20"/>'));
  if (!change) return paragraph(title + back, "Heading2");
  const { background } = LABEL_COLORS[change.label];
  return (
    `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:shd w:val="clear" w:color="auto" w:fill="${background}"/></w:pPr>${title}` +
    run(HEADING_GAP, {}) +
    labelRun(change.label) +
    `${reason ? styledRun(HEADING_GAP + reason, "WhatChanged", '<w:b w:val="0"/>') : ""}${back}</w:p>`
  );
}

interface Makers {
  controls: Controls;
  pictures: Pictures;
  bookmarks: Bookmarks;
  comments: Comments;
}

/** What a source's row says until someone pastes a screenshot. */
const noProof = (one: Entry) => (isDeleted(one) ? DELETED_PROOF : one.change?.previousNumber === undefined ? NO_PROOF : EARLIER_PROOF);

function entry(one: Entry, round: number, { showFullSentence = true, customFields = [] }: SubDocSettings, { controls, pictures, bookmarks, comments }: Makers): string {
  const rows = one.sources.map((source, i) => {
    const fields = toolFields(one, one.sources, i, showFullSentence);
    const marker = controls.marker({ footnoteId: one.id, sourceId: source.id });
    const left =
      fields
        // The ATL is in every row, but one copy of a comment is enough.
        .map(({ key, name, content, style }, at) => field(name, bookmarks.linkedLines(content, one, i === 0 ? comments.anchorsIn(one, key, content.text.length) : []), style, at === fields.length - 1 ? marker : undefined))
        .join("") +
      signOffTable(signOffsOf(one, source, round), controls) +
      customFields.map((name, at) => field(name, source.customFields?.[at]?.split("\n").map((line) => run(line, {})), "ToFillIn")).join("") +
      field(NOTES, undefined, "ToFillIn");
    const right =
      source.screenshots?.map((screenshot) => paragraph(pictures.show(screenshot))).join("") ||
      paragraph(run(noProof(one), {}), "NoProof");
    return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(SIDE_WIDTHS[0]!, left)}${cell(SIDE_WIDTHS[1]!, right)}</w:tr>`;
  });
  return heading(one, bookmarks) + table(SIDE_WIDTHS, rows);
}

const styles = `<w:styles xmlns:w="${W}">
<w:docDefaults>
<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="80"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:pageBreakBefore/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="IndexLine"><w:name w:val="Index Line"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="40" w:after="40"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="ATL"><w:name w:val="ATL"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="60" w:after="60"/></w:pPr><w:rPr><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="BTLPart"><w:name w:val="BTL Part"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="200"/></w:pPr><w:rPr><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="SignOff"><w:name w:val="Sign-off"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="40" w:after="40"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="ToFillIn"><w:name w:val="To Fill In"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="120"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="NoProof"><w:name w:val="No Proof"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:color w:val="A61C1C"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="${NAME_STYLE}"><w:name w:val="Field Label"/><w:qFormat/><w:rPr><w:b/><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="WhatChanged"><w:name w:val="What Changed"/><w:qFormat/><w:rPr><w:color w:val="444444"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="CrossReference"><w:name w:val="Cross-Reference"/><w:qFormat/><w:rPr><w:color w:val="0563C1"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="666666"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="${CELL_PADDING}" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="${CELL_PADDING}" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>`).join("")}</w:tblBorders></w:tblPr></w:style>
</w:styles>`;

const sourceRecord = ({ cc, qc }: Entry, { id, text, formats, signOffs, screenshots = [] }: EntrySource): RecordedSource => ({
  id,
  text,
  formats,
  cc: signOffs ? namesIn(signOffs, "CC").filter(Boolean) : cc,
  qc: signOffs ? namesIn(signOffs, "QC").filter(Boolean) : qc,
  ...(signOffs && { signOffs }),
  screenshots: screenshots.map(({ bytes }) => fingerprint(bytes)),
});

const footnoteRecord = (entry: Entry): RecordedFootnote => {
  const { id, number, atl, fullSentence, btl, formats, change, sources } = entry;
  return {
    id,
    number,
    atl,
    fullSentence,
    btl,
    formats,
    ...(change && { change }),
    sources: sources.map((source) => sourceRecord(entry, source)),
  };
};

/**
 * Writes a Word sub doc with one entry per footnote, each on its own page, and in it one row per source. Deleted footnotes
 * go in a section at the end, so they must come last.
 */
export function writeSubDoc(entries: Entry[], settings: SubDocSettings = {}, round = 1): Uint8Array {
  const { showFullSentence = true, customFields = [] } = settings;
  const bookmarks = new Bookmarks(entries);
  const controls = new Controls(bookmarks);
  const pictures = new Pictures();
  const comments = new Comments(entries);
  const write = (some: Entry[]) => some.map((one) => entry(one, round, settings, { controls, pictures, bookmarks, comments })).join("");
  const deleted = entries.filter(isDeleted);
  const body =
    writeIndex(entries, bookmarks, round) +
    write(entries.filter((one) => !isDeleted(one))) +
    (deleted.length > 0 ? paragraph(run(DELETED_TITLE, {}), "Heading2") + paragraph(run(DELETED_ABOUT, {})) + write(deleted) : "");
  const record = newRecord({
    round,
    settings: { showFullSentence, customFields },
    footnotes: entries.map(footnoteRecord),
    ...(comments.record.length > 0 && { comments: comments.record }),
  });
  const commentParts = comments.parts();
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="${PACKAGE}/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
${[...new Set(pictures.files.map(({ screenshot }) => screenshot.type))].map((type) => `<Default Extension="${type}" ContentType="image/${type}"/>`).join("")}
<Override PartName="/word/document.xml" ContentType="${WORD_TYPE}.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="${WORD_TYPE}.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="${WORD_TYPE}.settings+xml"/>
${commentParts.map(({ name, type }) => `<Override PartName="/word/${name}.xml" ContentType="${WORD_TYPE}.${type}+xml"/>`).join("")}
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
${commentParts.map(({ name, relationship }) => `<Relationship Id="rId_${name}" Type="${relationship}" Target="${name}.xml"/>`).join("")}
</Relationships>`,
    "customXml/item1.xml": recordToXml(record),
    "customXml/itemProps1.xml": `<ds:datastoreItem ds:itemID="{6F1B7C52-3D0A-4E5B-9C55-0A4D5E1F2B34}" xmlns:ds="${OFFICE}/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${RECORD_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`,
    "customXml/_rels/item1.xml.rels": `<Relationships xmlns="${PACKAGE}/relationships">
<Relationship Id="rId1" Type="${OFFICE}/relationships/customXmlProps" Target="itemProps1.xml"/>
</Relationships>`,
    "word/document.xml": `<w:document xmlns:w="${W}" xmlns:w15="${W15}" xmlns:mc="${MC}" xmlns:r="${OFFICE}/relationships" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:pic="${DRAWING}/picture" mc:Ignorable="w15"><w:body>${body}<w:sectPr><w:pgSz w:w="${PAGE.width}" w:h="${PAGE.height}" w:orient="landscape"/><w:pgMar w:top="${PAGE.margin}" w:right="${PAGE.margin}" w:bottom="${PAGE.margin}" w:left="${PAGE.margin}" w:header="${PAGE.margin}" w:footer="${PAGE.margin}" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    ...Object.fromEntries(commentParts.map(({ name, xml }) => [`word/${name}.xml`, xml])),
    ...(comments.links.length > 0 && {
      "word/_rels/comments.xml.rels": `<Relationships xmlns="${PACKAGE}/relationships">${comments.links.map(({ id, address }) => `<Relationship Id="${id}" Type="${OFFICE}/relationships/hyperlink" Target="${escape(address)}" TargetMode="External"/>`).join("")}</Relationships>`,
    }),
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
