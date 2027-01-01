import type { Element } from "@xmldom/xmldom";
import { strToU8, zipSync } from "fflate";
import { version } from "../package.json";
import { Bookmarks, runsWithAnchors, type Anchor } from "./bookmarks";
import { CarriedFile } from "./carried-file";
import type { Previous } from "./carry-over";
import type { OtherThread } from "./comment-places";
import { WrittenComments } from "./comment-writer";
import { differences } from "./differences";
import { addedRowsOf, hasSourcing, NO_CONTENT, notesOf, signOffsOf, type AddedRow, type CommentPlace, type Entry, type EntrySource, type PartOfBtl, type RowContent } from "./entry";
import { BACK_TO_INDEX, CHECK_PROOF, DELETED, deletedPrompt, restoredPrompt, GAP, HEADING_GAP, headingParts, MISSING_PROOF, NAME_STYLE, NEW_PROOF, NO_PROOF, NOT_CITED, NOTES, NOTHING_TO_PLACE, OTHER_COMMENTS, PROMPTS, SIGN_OFF_HEADER, TO_PLACE, toolFields, UNPLACED, type ToolField } from "./entry-fields";
import { slice, type FormattedText } from "./formatted-text";
import { writeIndex } from "./index-page";
import { isDeleted, LABEL_COLORS } from "./labels";
import { addMarks } from "./marks";
import { headingBookmark, markerNames, type SourceIds } from "./markers";
import { cell, escape, inches, labelRun, paragraph, run, styledRun, table } from "./markup";
import { currentSources, newRecord, RECORD_NAMESPACE, recordToXml, type RecordedFootnote, type RecordedSource } from "./record";
import { fingerprint, type Screenshot } from "./screenshots";
import { placeInLine, type NewComment } from "./sub-doc-comments";
import { DONE, isDone, NOT_DONE, namesIn, type SignOff } from "./sign-offs";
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

/** Makes blanks that people fill in or replace, and the markers of rows. Each needs its own ID in the file. */
class Controls {
  private count = 0;

  constructor(private readonly bookmarks: Bookmarks) {}

  /** Gives a control that people made its own ID. */
  newId = () => ++this.count;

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

/** The table keeps the lines that people added to it and that aren't sign-offs. */
function signOffTable(all: SignOff[], controls: Controls, oddLines: string): string {
  const row = (cells: string[], background: string, own: SignOff["backgrounds"] = {}) =>
    `<w:tr>${cells.map((content, i) => cell(SIGN_OFF_COLUMNS[i]!, paragraph(content, "SignOff"), own[i] ?? background)).join("")}</w:tr>`;
  const header = row(SIGN_OFF_HEADER.map((name) => styledRun(name, NAME_STYLE)), "F2F2F2");
  const signOffs = all.map((one) =>
    row([run(one.round, {}), run(one.job, { bold: true }), controls.name(one.name), controls.date(one)], isDone(one) ? DONE : NOT_DONE, one.backgrounds),
  );
  return table(SIGN_OFF_COLUMNS, [header, ...signOffs, oddLines]);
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
  comments: WrittenComments;
  /** There is nothing to carry over in round 1. */
  carried?: CarriedFile;
  entries: Entry[];
}

/** Every row of an entry, with what people put in it and around it. */
function entry(one: Entry, round: number, { showFullSentence = true, customFields = [] }: SubDocSettings, { controls, pictures, bookmarks, comments, carried, entries }: Makers): string {
  const copy = (elements: Element[] = []) => (elements.length > 0 ? carried!.blocks(elements) : "");
  const toolFieldsOf = (from: Entry, i: number, { marks, parts }: RowContent, places: CommentPlace[], marker?: Marker, only?: string[]) => {
    const part = parts.find(({ sourceId }) => sourceId === from.sources[i]!.id);
    const fields = toolFields(from, from.sources, i, { showFullSentence, customFields }).filter(({ key }) => !only || only.includes(key));
    for (const key of ["ATL", "BTL"] as const) {
      const before = key === "ATL" ? from.change?.previousAtl : from.change?.previousBtl;
      if (!before) continue;
      const text = key === "ATL" ? "atl" : "btl";
      const current = fields.find((field) => field.key === key);
      const previous = fields.find((field) => field.key === `Previous ${key}`);
      if (current && previous) {
        const marked = differences(before, { text: from[text], formats: from.formats[text] }, carried?.hasColorHistory ?? true);
        // An empty field shows an explanation, which isn't part of either draft.
        if (before.text) previous.content = marked.previous;
        if (from[text]) current.content = marked.current;
      }
    }
    const showsSentence = fields.some(({ key }) => key === "Full sentence");
    // A comment on something that the row doesn't show goes on its first field.
    const placesIn = (key: string) => places.filter(({ on }) => {
      // Each comparison replaces the previous draft, even if some of its words are identical.
      const target = on && on.field !== "Previous ATL" && on.field !== "Previous BTL" && on.sourceId === from.sources[i]!.id
        ? fields.find((one) => one.key === on.field) : undefined;
      return (target ?? fields[0])?.key === key;
    });
    // The ATL is in every row, and people can copy a row, but one copy of a comment is enough.
    const anchorsIn = (key: ToolField["key"], { text }: FormattedText) => (marker && i === 0 ? comments.anchorsIn(from, key, text.length, showsSentence) : []);
    const shorten = (key: string, content: FormattedText) =>
      key === "BTL part" && part && content.text.startsWith(part.words, part.start) ? shortened(content, part) : content;
    return fields.map(({ key, name, content, style }, at) => {
      const shown = shorten(key, addMarks(content, marks.filter((mark) => mark.field === key)));
      const isOld = isDeleted(from) || key === "Previous ATL" || key === "Previous BTL" || key === "From" || ((key === "BTL part" || key === "Meant") && from.sources[i]!.oldPart !== undefined);
      const slot = marker && i === 0 && at === 0 ? comments.slot(from.id, shown.text.length) : [];
      const anchors = [...anchorsIn(key, content), ...comments.startedIn(placesIn(key), key, shown.text), ...slot];
      return field(name, bookmarks.linkedLines(shown, isOld, anchors), style, at === fields.length - 1 ? marker : undefined);
    }).join("");
  };
  /** Rows that people added only have the fields they had before. */
  const peoplesField = (name: string, { fields }: RowContent, isAdded: boolean) => {
    const [first, ...rest] = fields.get(name) ?? [];
    if (first) return carried!.paragraphAfter(styledRun(name, NAME_STYLE) + run(GAP, {}), first) + copy(rest);
    return isAdded && !fields.has(name) ? "" : field(name, undefined, "ToFillIn");
  };
  const widths = sideWidths(one);
  const row = (toolPart: (left: CommentPlace[]) => string, signOffs: SignOff[], content: RowContent, { isAdded = false, oldPrompt = "", screenshots = "" }) => {
    const oddLines = content.oddLines.length > 0 ? carried!.rows(content.oddLines) : "";
    const people =
      copy(content.aboveSignOffs) +
      (signOffs.length > 0 || oddLines ? signOffTable(signOffs, controls, oddLines) : "") +
      copy(content.belowSignOffs) +
      [...customFields, NOTES].map((name) => peoplesField(name, content, isAdded)).join("");
    const prompt = content.prompt && (isDeleted(one) ? deletedPrompt(content.prompt, content.hasObjectOnLeft) : restoredPrompt(content.prompt));
    // Nobody has to paste a screenshot in a row for an old part, but its own row can be missing.
    const prompts = oldPrompt ? [oldPrompt, prompt === MISSING_PROOF && prompt] : [content.mustCheckProof && !isDeleted(one) && CHECK_PROOF, prompt];
    const right = prompts.map((words) => (words ? paragraph(run(words, {}), "NoProof") : "")).join("") + screenshots + copy(content.rightSide);
    // What people put in the row takes its comments along. The tool's fields have the others.
    const left = toolPart(content.comments.filter(({ id }) => comments.isWaiting(id))) + people;
    const cells = [left, right].map((side, i) => cell(widths[i]!, endWithParagraph(side), carried?.background(content.backgrounds[i])));
    return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cells.join("")}</w:tr>`;
  };
  const addedRow = ({ content, signOffs, shown }: AddedRow, oldPrompt = "") => {
    const toolPart = (left: CommentPlace[]) =>
      shown.map(({ sourceId, fields }, at) => {
        const places = left.filter(({ on }) => Math.max(shown.findIndex((one) => one.sourceId === on?.sourceId), 0) === at);
        for (const from of entries) {
          const i = from.sources.findIndex(({ id }) => id === sourceId);
          if (i >= 0) return toolFieldsOf(from, i, content, places, undefined, fields);
        }
        return "";
      }).join("");
    return row(toolPart, signOffs, content, { isAdded: true, oldPrompt });
  };
  const rows = one.sources.flatMap((source, i) => {
    const marker = controls.marker({ footnoteId: one.id, sourceId: source.id });
    const screenshots = source.screenshots?.map((screenshot) => paragraph(pictures.show(screenshot))).join("");
    const nothing = { ...NO_CONTENT, prompt: screenshots ? undefined : one.change?.label === "New" ? NEW_PROOF : NO_PROOF };
    const oldPrompt = source.oldPart === undefined || isDeleted(one) ? "" : !hasSourcing(source) ? NOTHING_TO_PLACE : source.isRemoved ? NOT_CITED : TO_PLACE;
    const own = row((left) => toolFieldsOf(one, i, source.content ?? NO_CONTENT, left, marker), signOffsOf(one, source, round), source.content ?? nothing, { screenshots, oldPrompt });
    return [own, ...(source.added ?? []).map((other) => addedRow(other, other.shown.some(({ sourceId }) => sourceId === source.id) ? oldPrompt : ""))];
  });
  const below = copy(one.below);
  // Without a line between them, Word would join two tables.
  const gap = below.startsWith("<w:tbl") ? paragraph("") : "";
  const above = copy(one.above);
  return heading(one, bookmarks) + above + table(widths, [...(one.added ?? []).map((other) => addedRow(other)), ...rows]) + gap + below;
}

/** A part of the BTL with only the words that people left in the row, and the marks they typed around those. */
function shortened(content: FormattedText, { start, words, first, after = "" }: PartOfBtl): FormattedText {
  const { text, formats } = slice(content, start, start + words.length);
  return { text: (first ?? text.slice(0, 1)) + text.slice(1) + after, formats };
}

/** People can make a side wider, such as for a big screenshot, which Word would cut off in a narrow one. The page has no more room. */
function sideWidths({ sources }: Entry): number[] {
  const total = SIDE_WIDTHS[0]! + SIDE_WIDTHS[1]!;
  const changed = sources.map(({ content }) => content?.widths).find((widths) => widths && Math.abs(widths[0] - SIDE_WIDTHS[0]!) > 100);
  if (!changed) return SIDE_WIDTHS;
  const left = Math.round((changed[0] * total) / (changed[0] + changed[1]));
  return [left, total - left];
}

type Marker = (label: string, rest: string) => string;

/** Word can't open a cell that ends with a table, or that is empty. */
const endWithParagraph = (content: string) => (content.endsWith("</w:p>") || content.endsWith("<w:p/>") ? content : content + paragraph(""));

/** The start of the document, without its last character. */
const ROOT = `<w:document xmlns:w="${W}" xmlns:w15="${W15}" xmlns:mc="${MC}" xmlns:r="${OFFICE}/relationships" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:pic="${DRAWING}/picture" mc:Ignorable="w15"`;

/** The same with the names that carried things use. */
const rootWith = (carried: CarriedFile | undefined) =>
  ROOT.replace(/ mc:Ignorable="([^"]*)"$/, (_, own) => `${carried?.declarations ?? ""} mc:Ignorable="${[own, ...(carried?.ignorable ?? [])].join(" ")}"`);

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
<w:style w:type="character" w:customStyle="1" w:styleId="PreviousText"><w:name w:val="Previous Text"/><w:rPr><w:bdr w:val="dashed" w:sz="6" w:color="90342A"/><w:shd w:val="clear" w:fill="FCE0DC"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="CurrentText"><w:name w:val="Current Text"/><w:rPr><w:bdr w:val="single" w:sz="6" w:color="19623D"/><w:shd w:val="clear" w:fill="D9F2E3"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="ChangedReference"><w:name w:val="Changed Reference"/><w:basedOn w:val="CrossReference"/><w:rPr><w:bdr w:val="single" w:sz="6" w:color="19623D"/><w:shd w:val="clear" w:fill="D9F2E3"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="666666"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="${CELL_PADDING}" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="${CELL_PADDING}" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>`).join("")}</w:tblBorders></w:tblPr></w:style>
</w:styles>`;

const sourceRecord = ({ cc, qc }: Entry, { id, oldPart, isRemoved, meant, fromNote, text, formats, signOffs, content, screenshots = [] }: EntrySource): RecordedSource => ({
  id,
  ...(oldPart && { oldPart, ...(isRemoved && { isRemoved }), ...(meant && { meant }) }),
  ...(fromNote !== undefined && !oldPart && { fromNote }),
  text,
  formats,
  cc: signOffs ? namesIn(signOffs, "CC").filter(Boolean) : cc,
  qc: signOffs ? namesIn(signOffs, "QC").filter(Boolean) : qc,
  ...(signOffs && { signOffs }),
  ...(oldPart && { notes: content ? notesOf(content) : [] }),
  ...(content?.notCounted?.length && { notCounted: content.notCounted }),
  screenshots: [...screenshots.map(({ bytes }) => fingerprint(bytes)), ...(content?.screenshots ?? [])],
});

const footnoteRecord = (entry: Entry): RecordedFootnote => {
  const { id, number, atl, fullSentence, btl, formats, change, sources, screenshotsAround = [] } = entry;
  const rows = addedRowsOf(entry);
  const currentRows = addedRowsOf({ added: entry.added, sources: currentSources(sources) });
  const belowOldParts = addedRowsOf({ sources: sources.filter(({ oldPart }) => oldPart) }).flatMap(({ signOffs }) => signOffs.filter(isDone));
  const notCounted = rows.flatMap(({ signOffs, content }) => (content.notCounted?.length ? [{ signOffs, tables: content.notCounted }] : []));
  const added = { signOffs: currentRows.flatMap(({ signOffs }) => signOffs), ...(belowOldParts.length > 0 && { belowOldParts }), ...(notCounted.length > 0 && { notCounted }), screenshots: [...rows.flatMap(({ content }) => content.screenshots), ...screenshotsAround] };
  return {
    id,
    number,
    atl,
    fullSentence,
    links: entry.links,
    btl,
    formats,
    ...(change && { change }),
    sources: sources.map((source) => sourceRecord(entry, source)),
    ...(added.signOffs.length + belowOldParts.length + notCounted.length + added.screenshots.length > 0 && { added }),
  };
};

interface MoreToWrite {
  previous?: Previous;
  otherComments?: OtherThread[];
  /** For the index of a later round. Nothing if the previous sub doc doesn't say which article comments it had. */
  newComments?: NewComment[];
}

/**
 * Writes a Word sub doc with one entry per footnote, each on its own page, and in it one row per source. Deleted footnotes
 * go in a section at the end, so they must come last. What people put in the previous sub doc is copied from there. The article
 * comments that aren't in any entry have a section of their own.
 */
export function writeSubDoc(entries: Entry[], settings: SubDocSettings = {}, round = 1, { previous, otherComments = [], newComments }: MoreToWrite = {}): Uint8Array {
  const { showFullSentence = true, customFields = [] } = settings;
  const bookmarks = new Bookmarks(entries);
  const controls = new Controls(bookmarks);
  const pictures = new Pictures();
  const comments = new WrittenComments(entries, otherComments, previous?.comments, round - 1);
  const carried = previous && new CarriedFile(previous, bookmarks, controls.newId, styles, ROOT, comments);
  const write = (some: Entry[]) => some.map((one) => entry(one, round, settings, { controls, pictures, bookmarks, comments, carried, entries })).join("");
  const section = ({ title, about }: { title: string; about: string }) => paragraph(run(title, {}), "Heading2") + paragraph(run(about, {}));
  const deleted = entries.filter(isDeleted);
  const commentedLine = (line: string, anchors: Anchor[]) => paragraph(runsWithAnchors({ text: line, formats: [] }, 0, line.length, anchors));
  // Null says that the tool can't tell.
  const listed = round > 1 ? (newComments ?? null) : undefined;
  const written =
    writeIndex(entries, bookmarks, round, listed) +
    write(entries.filter((one) => !isDeleted(one))) +
    (deleted.length > 0 ? section(DELETED) + write(deleted) : "") +
    (otherComments.length > 0 ? section(OTHER_COMMENTS) + otherComments.map((one) => commentedLine(one.line, comments.anchors(one, placeInLine(one), one.on, one.line.length))).join("") : "");
  const copied = previous?.unplaced.length ? carried!.blocks(previous.unplaced) : "";
  // Only now is it certain which comments have no other place.
  const inEntries = comments.fillSlots(written);
  const unplaced = copied + comments.unplaced().map(({ line, anchors }) => commentedLine(line, anchors)).join("");
  const body = inEntries + (unplaced ? section(UNPLACED) + unplaced : "");
  // The links come first, because they are what copies the files.
  const carriedLinks = carried?.relationships ?? "";
  const { defaults, overrides } = contentTypes(carried);
  const record = newRecord({
    round,
    settings: { showFullSentence, customFields },
    footnotes: entries.map(footnoteRecord),
    ...(previous?.unplacedScreenshots.length && { unplacedScreenshots: previous.unplacedScreenshots }),
    comments: comments.record,
    ...(comments.carried.length > 0 && { carriedComments: comments.carried }),
    ...(listed !== undefined && { newComments: listed }),
    ...(otherComments.length > 0 && { otherCommentLines: otherComments.map(({ line }) => line) }),
  }, entries.some((one) => [...one.sources, ...addedRowsOf(one)].some(({ content }) => content?.mustCheckProof)));
  const commentParts = comments.parts();
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="${PACKAGE}/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
${[...new Set(pictures.files.map(({ screenshot }) => screenshot.type))].filter((type) => !defaults.has(type)).map((type) => `<Default Extension="${type}" ContentType="image/${type}"/>`).join("")}
${[...defaults].map(([extension, type]) => `<Default Extension="${extension}" ContentType="${escape(type)}"/>`).join("")}
${overrides}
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
${carriedLinks}
</Relationships>`,
    "customXml/item1.xml": recordToXml(record),
    "customXml/itemProps1.xml": `<ds:datastoreItem ds:itemID="{6F1B7C52-3D0A-4E5B-9C55-0A4D5E1F2B34}" xmlns:ds="${OFFICE}/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${RECORD_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`,
    "customXml/_rels/item1.xml.rels": `<Relationships xmlns="${PACKAGE}/relationships">
<Relationship Id="rId1" Type="${OFFICE}/relationships/customXmlProps" Target="itemProps1.xml"/>
</Relationships>`,
    "word/document.xml": `${rootWith(carried)}><w:body>${carried?.withLinks(body) ?? body}<w:sectPr><w:pgSz w:w="${PAGE.width}" w:h="${PAGE.height}" w:orient="landscape"/><w:pgMar w:top="${PAGE.margin}" w:right="${PAGE.margin}" w:bottom="${PAGE.margin}" w:left="${PAGE.margin}" w:header="${PAGE.margin}" w:footer="${PAGE.margin}" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    ...Object.fromEntries(commentParts.map(({ name, xml }) => [`word/${name}.xml`, xml])),
    ...(comments.links.length > 0 && {
      "word/_rels/comments.xml.rels": `<Relationships xmlns="${PACKAGE}/relationships">${comments.links.map(({ id, address }) => `<Relationship Id="${id}" Type="${OFFICE}/relationships/hyperlink" Target="${escape(address)}" TargetMode="External"/>`).join("")}</Relationships>`,
    }),
    "word/styles.xml": styles.replace("</w:styles>", () => `${carried?.styles ?? ""}</w:styles>`).replace(/^<w:styles xmlns:w="[^"]*"/, () => rootWith(carried).replace("<w:document", "<w:styles")),
    // Without the first setting, Word opens the file in Compatibility Mode. The second is Word's
    // option “Do not compress images in file”: a compressed screenshot would no longer match its fingerprint.
    "word/settings.xml": `<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:doNotAutoCompressPictures/></w:settings>`,
    "docProps/core.xml": `<cp:coreProperties xmlns:cp="${PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:description>Made with sub-doc-tool ${version}</dc:description></cp:coreProperties>`,
  };
  const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  return zipSync({
    ...Object.fromEntries(Object.entries(parts).map(([name, xml]) => [name, strToU8(header + xml)])),
    ...Object.fromEntries(pictures.files.map(({ name, screenshot }) => [`word/media/${name}`, screenshot.bytes])),
    ...carried?.files,
  });
}

/** The type of each file that was copied. One type can stand for every file with the same ending. */
function contentTypes(carried: CarriedFile | undefined): { defaults: Map<string, string>; overrides: string } {
  const defaults = new Map<string, string>();
  const overrides = (carried?.types ?? []).flatMap(({ path, type }) => {
    const extension = /\.(\w+)$/.exec(path)?.[1]?.toLowerCase();
    if (!type || (extension && defaults.get(extension) === type)) return [];
    if (extension && extension !== "xml" && extension !== "rels" && !defaults.has(extension)) {
      defaults.set(extension, type);
      return [];
    }
    return [`<Override PartName="/${escape(path)}" ContentType="${escape(type)}"/>`];
  });
  return { defaults, overrides: overrides.join("") };
}
