import { DOMParser, type Element } from "@xmldom/xmldom";
import { acceptChanges } from "./accept-changes";
import type { Job } from "./assignments";
import { readThreads } from "./article-comments";
import { Bookmarks, INDEX } from "./bookmarks";
import { isBlank, offsetOf, wordsOf } from "./edit-paragraph";
import { NO_CONTENT, type CommentPlace, type Entry } from "./entry";
import { atlName, BACK_TO_INDEX, CHECK_PROOF, EARLIER_WORDS, HEADING_GAP, headingParts, NAME_STYLE, NOTES, OLD_PROMPTS, plainLines, PROMPTS, PROOF_PROMPTS, SECTIONS, SIGN_OFF_HEADER, toolFields, UNPLACED, type ToolField } from "./entry-fields";
import type { FormattedText } from "./formatted-text";
import { ROUND_SHOWN, writeIndex } from "./index-page";
import { LeadError } from "./lead-error";
import { readHeadingBookmark, readMarkerName, type SourceIds } from "./markers";
import { closest, takeOutNestedRows } from "./nested-rows";
import { isGone, readParagraphs, type Paragraph } from "./paragraphs";
import { addedSignOffs, newRecord, readRecord, RECORD_NAMESPACE, type RecordedFootnote, type SubDocRecord } from "./record";
import { fingerprint } from "./screenshots";
import { DONE, isDone, NOT_COUNTED, NOT_DONE, STRUCK_OUT, UPDATED, writtenSignOffs, type SignOff } from "./sign-offs";
import { isOn, Styles } from "./styles";
import type { NewDraft } from "./older-comments";
import { commentMarks, readCommentedWords, sortByDraft, sortComments, type Commented, type SubDocComments } from "./sub-doc-comments";
import { attr, childElements, damaged, elements, findW, isW, valOf, W, WordFile } from "./word-file";
import { cutsWord, findWords } from "./words";

export interface SubDoc {
  /** What the tool stored when it made the sub doc. */
  record: SubDocRecord;
  /** What the tool stored is gone or damaged. The record has no footnotes, and only what can be worked out from the pages. */
  isRecordLost: boolean;
  /** Every row of the entries, in order, with what people put in it. */
  rows: SubDocRow[];
  /** What people put between the entries or in the index, in order. */
  outsideRows: Content[];
  /** Where all of that is stored, for copying it as it is. */
  stored: Stored;
}

export interface Stored {
  file: WordFile;
  body: Element;
  /** Every row in the order of the sub doc, by its element. */
  rows: Map<Element, StoredRow>;
  /** Where each part of the sub doc starts, with the footnote whose entry it is. Other parts have a title. A heading can have lost its words. */
  starts: Map<Element, { heading?: string; footnoteId?: string; title?: string; isEmptied?: boolean }>;
  /** The paragraphs outside the rows that people added or changed, with what they put there. */
  added: Map<Element, Content>;
  /** What people wrote in comments. */
  comments: SubDocComments;
  /** The same, when only the article comments of the new draft can show what an older version didn't record, or what is lost. */
  commentsByDraft: (now: NewDraft) => SubDocComments;
  /** The rows that were inside another row. They are below it now. */
  nestedRows: Element[];
  /** The sign-offs in tables that people moved out of the rows. */
  looseSignOffs: SignOff[];
  /** The lines that people put at the top or bottom of every page. */
  pageWords: string[];
}

export interface StoredRow {
  row: SubDocRow;
  /** What a paragraph is, if people didn't write it: a line of the tool's, or the one where a field starts. */
  roles: Map<Element, { field?: string; toolLine?: ToolLine }>;
  signOffTable?: Element;
  /** Tables of sign-offs that came with something pasted in the row. They don't count. The new ones have no words above them that say so. */
  extraTables: { table: Element; signOffs: SignOff[]; isNew: boolean }[];
  /** The lines of its table that aren't sign-offs, though people put something in them. */
  oddLines: Element[];
  /** The fields from the draft that are in the row, by source. In a copied row they can be another source's. */
  shown: (SourceIds & { fields: ToolField["key"][] })[];
  /** The lines that are still as the tool wrote them, and the paragraph that each is in. */
  foundLines: Map<ToolLine, Element>;
  /** The other lines that the tool wrote in the row. People deleted or changed them. */
  missingLines: ToolLine[];
  /** The comments that people started in the row. */
  comments: CommentPlace[];
}

export interface Content {
  /** The entry's heading above it, as it is now. It is empty if there is none. */
  heading: string;
  /** Words that the tool didn't write there, line by line, and that aren't in a field for people to fill in. */
  otherText: string[];
  screenshots: FoundScreenshot[];
  /** Addresses of pictures that Word shows from somewhere else. Their contents aren't in the sub doc. */
  linkedPictures: string[];
}

export interface SubDocRow extends Content {
  /**
   * Which source the row holds. It is empty for a row that someone added or split off, or whose left side was cleared.
   * There are several if rows were merged.
   */
  markers: Marker[];
  signOffs: SignOff[];
  /** In the order of the lead's settings. */
  customFields: { name: string; text: string }[];
  notes: string;
}

export interface Marker extends SourceIds {
  /** Someone copied this from another row. When nothing shows which row is the original, they are all copies. */
  isCopy: boolean;
}

export interface FoundScreenshot {
  fingerprint: string;
  bytes: Uint8Array;
}

/** Reads a sub doc that the tool made, after people have worked in it. Tracked changes are read as if accepted. */
export function readSubDoc(bytes: Uint8Array): SubDoc {
  const file = WordFile.open(bytes, { wanted: "current sub doc", withPictures: true });
  const stored = readStored(file);
  const body = findW(file.document.documentElement!, "body");
  if (!body) throw damaged();
  const commented = acceptWithComments(body);
  if (!stored && !looksLikeSubDoc(body)) {
    throw new LeadError(
      "This Word document doesn't have the information this tool stores in a sub doc, and it doesn't look like one. Select the current sub doc.",
    );
  }
  const record = stored ?? guessRecord(body);
  return { record, isRecordLost: !stored, ...new BodyReader(file, record, !stored, commented).read(body) };
}

/** Accepts every tracked change. A comment on words that someone deleted still says something, so its mark stays where they were. */
function acceptWithComments(body: Element): Commented {
  const before = readCommentedWords(body, true);
  const onDeleted = new Set<string>();
  const moved = new Set<string>();
  const entryOf = new Map<string, string>();
  const paragraphs = new Map(commentMarks(body).map(({ el, id }) => [id, closest(el, "p")]));
  for (const { el, id } of commentMarks(body)) {
    let isInParagraph = true;
    let deletion: Element | undefined;
    for (let above = el.parentNode as Element; above !== body; above = above.parentNode as Element) {
      if (isW(above, "p")) isInParagraph = false;
      if (isMoved(above)) moved.add(id);
      if (!isGone(above)) continue;
      onDeleted.add(id);
      if (isInParagraph) deletion = above;
    }
    if (!deletion) {
      const owner = onDeleted.has(id) ? entryAround(el, body) : undefined;
      if (owner) entryOf.set(id, owner);
      continue;
    }
    const mark = body.ownerDocument!.createElementNS(W, "w:r");
    mark.appendChild(el);
    deletion.parentNode!.insertBefore(mark, deletion);
  }
  acceptChanges(body);
  const after = readCommentedWords(body);
  return { wordsOf: (id) => after.get(id) || before.get(id) || "", paragraphs, onDeleted, moved, entryOf };
}

const MOVES = ["ins", "moveFrom", "moveTo"];
/** Whether a tracked change moved or pasted something. Word notes that for a row or the end of a paragraph in its settings. */
const isMoved = (el: Element) =>
  MOVES.some((name) => isW(el, name) || [findW(el, "trPr"), findW(findW(el, "pPr"), "rPr")].some((settings) => findW(settings, name)));

/** The footnote whose entry something is in, by the marker of its row, or by the last heading above it. */
function entryAround(el: Element, body: Element): string | undefined {
  for (let above = el.parentNode as Element; above !== body; above = above.parentNode as Element) {
    if (!isW(above, "tr")) continue;
    const [marker] = elements(above, "bookmarkStart").flatMap((one) => readMarkerName(attr(one, "name")) ?? []);
    if (marker) return marker.footnoteId;
  }
  let found: string | undefined;
  for (const one of elements(body, "*")) {
    if (one === el) return found;
    if (isW(one, "bookmarkStart")) found = readHeadingBookmark(attr(one, "name")) ?? found;
    else if (isW(one, "p") && SECTIONS.some(({ title }) => title === oneLine(one.textContent ?? ""))) found = undefined;
  }
  return undefined;
}

function readStored(file: WordFile): SubDocRecord | undefined {
  let json: string;
  try {
    json = file.relatedWith("customXml", RECORD_NAMESPACE)?.documentElement?.textContent ?? "";
  } catch {
    return undefined; // Only this part is damaged, because the document could be read.
  }
  return readRecord(json);
}

/** A sub doc still has its markers or its fields when its record is gone, such as after someone copied it all to a new file. */
function looksLikeSubDoc(body: Element): boolean {
  const names = [...elements(body, "tag").map((el) => attr(el, "val")), ...elements(body, "bookmarkStart").map((el) => attr(el, "name"))];
  if (names.some((name) => readMarkerName(name) || readHeadingBookmark(name))) return true;
  const lines = elements(body, "p").map((p) => p.textContent ?? "");
  return lines.some((line) => /^\s*(?:Old )?FN \d+ ATL/.test(line)) && lines.some((line) => /^\s*BTL part \d+ of \d+/.test(line));
}

/** The round and the custom fields, as far as the pages still show them. */
function guessRecord(body: Element): SubDocRecord {
  const paragraphs = elements(body, "p");
  const shown = paragraphs.map((p) => ROUND_SHOWN.exec(p.textContent ?? "")?.[1]).find(Boolean);
  const inSignOffs = elements(body, "tr").flatMap((line) => {
    const [round, job] = childElements(line).filter((el) => isW(el, "tc")).map((cell) => cell.textContent?.trim() ?? "");
    return /^(?:CC|QC)$/i.test(job ?? "") && /^\d+$/.test(round!) ? [Number(round)] : [];
  });
  const isTools = /^(?:(?:Old )?FN \d+ ATL|BTL(?: part \d+ of \d+)?|Old BTL part .*|It cited|Full sentence)$/;
  const names = paragraphs.flatMap((p) => {
    const [style, first] = [valOf(findW(p, "pPr"), "pStyle"), elements(p, "r").find((run) => run.textContent)];
    const name = first?.textContent?.trim() ?? "";
    return style === "ToFillIn" && valOf(findW(first, "rPr"), "rStyle") === NAME_STYLE && !isTools.test(name) && name !== NOTES ? [name] : [];
  });
  return newRecord({ round: Number(shown ?? Math.max(1, ...inSignOffs)), settings: { showFullSentence: true, customFields: [...new Set(names)] }, footnotes: [] });
}

/** Stands for something drawn, such as an arrow on a screenshot. */
export const DRAWING = "[drawing]";

/** What Word shows in a name or date that someone cleared, besides the tool's own prompts. */
const WORD_PROMPTS = [
  "Click or tap here to enter text.",
  "Click or tap to enter a date.",
  "Click here to enter text.",
  "Click here to enter a date.",
];
const ALL_PROMPTS = [...Object.values(PROMPTS), ...WORD_PROMPTS];

/** The fields that show today's date, or another that changes with the file. */
const UPDATING_FIELD = /^\s*(?:DATE|TIME|SAVEDATE|CREATEDATE|PRINTDATE)(?!\p{L})/iu;

const oneLine = (text: string) => text.replace(/\s+/g, " ").trim();
/** The lines that have words, without the spaces around them. */
const withWords = (lines: string[]) => lines.map((line) => line.trim()).filter(Boolean);
const linesOf = (paragraphs: Paragraph[]) => withWords(paragraphs.flatMap(({ text }) => text.split("\n")));

/**
 * A heading and what follows it, up to the next one. The first section has no heading, and holds the index. The start of
 * the deleted footnotes, above their first heading, has none either.
 */
interface Section {
  heading?: Paragraph;
  /** Of a part that isn't an entry. */
  title?: string;
  rows: Element[];
  outsideRows: Paragraph[];
}

interface Line {
  text: string;
  cell: Element | undefined;
  /** It starts with words that have the style of a field's name. Typing beside a name doesn't change that. */
  startsWithName: boolean;
  /** People's fields are there, and nothing from the draft. */
  isBelowSignOffs: boolean;
  paragraph: Element;
}

class BodyReader {
  private readonly styles: Styles;
  /** The headings as the tool wrote them, by footnote ID. */
  private readonly headings: Map<string, string>;
  private readonly sourcesById: Map<string, RecordedFootnote["sources"][number]>;
  private readonly footnoteBySourceId: Map<string, RecordedFootnote>;
  private readonly writtenBySource: Map<string, SignOff[]>;
  private readonly namedBySource: Map<string, string[]>;
  private readonly knownNamedKeys: Set<string>;
  private readonly wasElsewhereKeys: Map<string, number>;
  private readonly footnotes: Map<string, Element>;
  /** The footnote of each heading's bookmark, by the bookmark's ID in the file. */
  private readonly headingBookmarks: Map<string | null, string>;

  /** What people wrote in comments. */
  private readonly comments: SubDocComments;
  private readonly commentsByDraft: Stored["commentsByDraft"];

  constructor(private readonly file: WordFile, private readonly record: SubDocRecord, isRecordLost: boolean, commented: Commented) {
    this.styles = new Styles(file.related("styles"), true);
    const threads = readThreads(file, this.styles);
    this.comments = sortComments(threads, record, commented);
    this.commentsByDraft = (now) => (isRecordLost ? sortByDraft(threads, now.placed, record.round, commented) : sortComments(threads, record, commented, now));
    this.headings = new Map(record.footnotes.map((one) => [one.id, headingParts(one).filter(Boolean).join(HEADING_GAP)]));
    this.sourcesById = new Map();
    this.footnoteBySourceId = new Map();
    this.writtenBySource = new Map();
    this.namedBySource = new Map();
    this.knownNamedKeys = new Set();
    this.wasElsewhereKeys = new Map();
    for (const footnote of record.footnotes) {
      for (const source of footnote.sources) {
        this.sourcesById.set(source.id, source);
        this.footnoteBySourceId.set(source.id, footnote);
        const written = writtenSignOffs(source, record.round);
        this.writtenBySource.set(source.id, written);
        const named = written.filter(({ name }) => name).map(keyOf);
        this.namedBySource.set(source.id, named);
        for (const key of named) this.knownNamedKeys.add(key);
        for (const one of written) if (isDone(one)) this.wasElsewhereKeys.set(keyOf(one), (this.wasElsewhereKeys.get(keyOf(one)) ?? 0) + 1);
      }
      for (const one of addedSignOffs(footnote)) {
        if (one.name) this.knownNamedKeys.add(keyOf(one));
        if (isDone(one)) this.wasElsewhereKeys.set(keyOf(one), (this.wasElsewhereKeys.get(keyOf(one)) ?? 0) + 1);
      }
    }
    this.headingBookmarks = new Map(
      elements(file.document, "bookmarkStart").flatMap((el) => {
        const footnoteId = readHeadingBookmark(attr(el, "name"));
        return footnoteId ? [[attr(el, "id"), footnoteId]] : [];
      }),
    );
    this.footnotes = new Map(
      ["footnote", "endnote"].flatMap((kind) => {
        const part = file.related(`${kind}s`);
        return part ? elements(part, kind).map((el): [string, Element] => [`${kind}Reference ${attr(el, "id")}`, el]) : [];
      }),
    );
  }

  /**
   * The footnotes whose headings the tool put in this paragraph. A bookmark counts where it ends: when someone pastes a
   * row right above a heading, Word starts the heading's bookmark in that row.
   */
  private headingIds = ({ storedIn }: Paragraph) =>
    storedIn.flatMap(visible).flatMap((el) => (isW(el, "bookmarkEnd") ? (this.headingBookmarks.get(attr(el, "id")) ?? []) : []));

  read(body: Element): Omit<SubDoc, "record" | "isRecordLost"> {
    // Without the record, everything stays as it was.
    const nestedRows = this.record.footnotes.length === 0 ? [] : takeOutNestedRows(body, this.isSignOffTable);
    this.findFinished(body);
    const rowOf = new Map(outermost(body, "tr").flatMap((row) => elements(row, "p").map((p) => [p, row])));
    const paragraphsOf = new Map<Element, Paragraph[]>();
    const sections: Section[] = [{ rows: [], outsideRows: [] }];
    const markersOf = readMarkers([...new Set(rowOf.values())]);
    // The index has rows of its own. Above the first heading, a marker shows that a row is a source's, or that one in the same table is.
    const withMarkers = new Set([...markersOf].flatMap(([row, markers]) => (markers.length > 0 ? [row.parentNode] : [])));
    const isInEntry = (row: Element) => markersOf.get(row)!.length > 0 || (withMarkers.has(row.parentNode) && !elements(row, "pStyle").some((style) => attr(style, "val") === "IndexLine"));
    for (const paragraph of this.paragraphs(body)) {
      const row = rowOf.get(paragraph.storedIn[0]!);
      if (row && (sections.length > 1 || isInEntry(row))) {
        if (!paragraphsOf.has(row)) sections.at(-1)!.rows.push(row);
        paragraphsOf.set(row, [...(paragraphsOf.get(row) ?? []), paragraph]);
      } else if (this.headingIds(paragraph).length > 0 || looksLikeHeading(paragraph)) sections.push({ heading: paragraph, rows: [], outsideRows: [] });
      else if (titleOf(paragraph, sections.at(-1)!)) sections.push({ title: titleOf(paragraph, sections.at(-1)!), rows: [], outsideRows: [paragraph] });
      else sections.at(-1)!.outsideRows.push(paragraph);
    }

    const markers = this.settleMarkers(sections, markersOf);
    const toolLines = [...this.indexLines(), ...SECTIONS.flatMap(({ title, about }) => [title, about]), ...EARLIER_WORDS, ...(this.record.otherCommentLines ?? []).map(oneLine)];
    const rows: [Element, StoredRow][] = [];
    const outsideRows: Content[] = [];
    const starts: Stored["starts"] = new Map();
    const added: Stored["added"] = new Map();
    for (const section of sections) {
      const { heading, otherText, isEmptied } = this.readHeading(section.heading);
      const footnoteId = section.heading && this.headingIds(section.heading).filter((id) => this.headings.has(id)).at(-1);
      const start = (section.heading ?? section.outsideRows[0])?.storedIn[0];
      if (start) starts.set(start, { heading: section.heading && heading, footnoteId, title: section.title, isEmptied });
      rows.push(...section.rows.map((row): [Element, StoredRow] => [row, this.readRow(row, paragraphsOf.get(row)!, markers.get(row)!, heading, footnoteId, section.title === UNPLACED.title)]));
      const outside = (paragraph: Paragraph, words: string[]) => {
        const content = {
          heading,
          otherText: withWords([...words, ...paragraph.storedIn.flatMap((p) => this.detachedLines(p))]),
          ...this.readPictures(paragraph.storedIn),
        };
        if (content.otherText.length + content.screenshots.length + content.linkedPictures.length === 0) return;
        outsideRows.push(content);
        paragraph.storedIn.forEach((p) => added.set(p, content));
      };
      if (section.heading) outside(section.heading, otherText);
      for (const paragraph of section.outsideRows) {
        const at = section.heading ? -1 : toolLines.indexOf(oneLine(paragraph.text));
        // Each counts once, so that a name someone types is found even if the tool wrote it elsewhere in the index.
        if (at >= 0) toolLines.splice(at, 1);
        outside(paragraph, at >= 0 ? [] : paragraph.text.split("\n"));
      }
    }
    return { rows: rows.map(([, { row }]) => row), outsideRows, stored: { file: this.file, body, rows: new Map(rows), starts, added, nestedRows, looseSignOffs: this.looseSignOffs(body, new Map(rows)), comments: this.comments, commentsByDraft: this.commentsByDraft, pageWords: this.pageWords() } };
  }

  /**
   * Tells the original row of each source from copies, which lose the bookmark. When no row has it, one row alone is still
   * the source's, unless it is in the entry of another footnote while its own entry is there too.
   */
  private settleMarkers(sections: Section[], found: Map<Element, FoundMarker[]>): Map<Element, Marker[]> {
    const count = new Map<string, number>();
    for (const { sourceId } of [...found.values()].flat()) count.set(sourceId, (count.get(sourceId) ?? 0) + 1);
    const entries = sections.map(({ heading, rows }) => ({ ids: heading ? this.headingIds(heading) : [], rows }));
    const withHeading = new Set(entries.flatMap(({ ids }) => ids));
    const idsAbove = new Map(entries.flatMap(({ ids, rows }) => rows.map((row) => [row, ids] as const)));
    const isElsewhere = (row: Element, { footnoteId }: SourceIds) => {
      const ids = idsAbove.get(row) ?? [];
      return ids.length > 0 && !ids.includes(footnoteId) && withHeading.has(footnoteId);
    };
    return new Map(
      [...found].map(([row, markers]) => [row, markers.map(({ hasBookmark, ...ids }) => ({ ...ids, isCopy: !hasBookmark && (count.get(ids.sourceId)! > 1 || isElsewhere(row, ids)) }))]),
    );
  }

  /** Finds the comments that people started in a row, and which of them are in lines that are still as the tool wrote them. */
  private readComments(row: Element, roles: StoredRow["roles"]): CommentPlace[] {
    const paragraphOf = (el: Element | undefined) => {
      let above = el?.parentNode as Element | undefined;
      while (above && above !== row && !isW(above, "p")) above = above.parentNode as Element;
      return above;
    };
    return commentMarks(row).flatMap(({ el, id }): CommentPlace[] => {
      const started = this.comments.started.get(id);
      if (!started) return [];
      /** Where something is in the field it is in. */
      const placeOf = (mark: Element | undefined) => {
        const paragraph = paragraphOf(mark);
        const toolLine = paragraph && roles.get(paragraph)?.toolLine;
        return toolLine && { ...toolLine, at: toolLine.start + Math.max(offsetOf(mark!, paragraph) - toolLine.nameLength, 0) };
      };
      const end = placeOf(el);
      if (!end) return [{ id }];
      const { field, ids, content, at } = end;
      const start = elements(row, "commentRangeStart").find((one) => attr(one, "id") === id);
      const from = placeOf(start);
      const isSame = from?.field === field && from.ids.sourceId === ids.sourceId;
      const words = started.words && content.text.slice(isSame ? from.at : 0, at);
      const isPart = !(end.text.slice(0, end.nameLength) + words).replace(/\s+/g, "").endsWith(started.words.replace(/\s+/g, ""));
      return [{ id, on: { sourceId: ids.sourceId, field, start: isSame ? from.at : 0, words, isPart, isInWord: cutsWord(content.text, isSame ? from.at : 0, words.length) } }];
    });
  }

  private pageWords(): string[] {
    const lines = ["header", "footer"].flatMap((kind) => this.file.allRelated(kind)).flatMap((part) => this.paragraphs(part.documentElement!));
    return [...new Set(withWords(lines.map(({ text }) => oneLine(text))))];
  }

  /** The lines of the index as the tool wrote them. Where someone changed one, the whole line is reported. */
  private indexLines(): string[] {
    const entries = this.record.footnotes.map((footnote): Entry => {
      const [{ cc, qc } = { cc: [], qc: [] }] = footnote.sources;
      return { ...footnote, cc, qc, sources: footnote.sources.map((source) => ({ ...source, screenshots: undefined })), added: footnote.added && [{ signOffs: footnote.added.signOffs, shown: [], content: NO_CONTENT }] };
    });
    const xml = `<w:body xmlns:w="${W}">${writeIndex(entries, new Bookmarks(entries), this.record.round, this.record.newComments)}</w:body>`;
    return this.paragraphs(new DOMParser().parseFromString(xml, "text/xml").documentElement!).map(({ text }) => oneLine(text));
  }

  /** Each cell is read on its own, so that what people put in one is never taken for part of another, or of a heading. */
  private paragraphs = (root: Element) => readParagraphs(root, this.styles, { picture: "", joinCells: false });

  /**
   * Tells the tool's heading from what people put on the same line. It goes by its marker, so naming another footnote
   * there makes no difference. A copy has none, and only counts as the tool's if nothing was added to it.
   */
  private readHeading(paragraph: Paragraph | undefined): { heading: string; otherText: string[]; isEmptied?: boolean } {
    if (!paragraph) return { heading: "", otherText: [] };
    const words = oneLine(paragraph.text.replaceAll(BACK_TO_INDEX, " "));
    // A heading can follow what is left of a deleted one on its line, so the last marker counts first.
    for (const heading of this.headingIds(paragraph).reverse().flatMap((id) => this.headings.get(id) ?? [])) {
      const { start, end } = findWhole(words, oneLine(heading));
      if (start >= 0) return { heading, otherText: [words.slice(0, start), words.slice(end)] };
    }
    const [emptied] = words ? [] : this.headingIds(paragraph).flatMap((id) => this.headings.get(id) ?? []);
    if (emptied) return { heading: emptied, otherText: [], isEmptied: true };
    const copied = [...this.headings.values()].find((one) => oneLine(one) === words);
    return copied ? { heading: copied, otherText: [] } : { heading: words, otherText: [words] };
  }

  private readRow(row: Element, paragraphs: Paragraph[], markers: Marker[], heading: string, footnoteId: string | undefined, isUnplaced: boolean): StoredRow {
    const { signOffs: signOffRows, table: signOffTable, extraTables, oddLines } = this.readSignOffs(row, markers);
    const lines = readLines(row, paragraphs, new Set([...signOffRows.keys()].flatMap((line) => elements(line, "p"))));
    const isOwn = markers.some(({ isCopy }) => !isCopy);
    const toolLines = isOwn ? markers.flatMap((ids) => this.toolLines(ids)) : isUnplaced ? [] : this.findToolLines(lines, markers, footnoteId);
    const shown = new Map<string, StoredRow["shown"][number]>();
    const roles: StoredRow["roles"] = new Map();
    const foundLines: StoredRow["foundLines"] = new Map();
    const written = lines.filter(({ text, isBelowSignOffs, paragraph }) => {
      const at = isBelowSignOffs ? -1 : toolLines.findIndex((line) => oneLine(line.text) === oneLine(text));
      if (at < 0) return true;
      const [toolLine] = toolLines.splice(at, 1) as [ToolLine];
      const { ids, field } = toolLine;
      roles.set(paragraph, { toolLine });
      foundLines.set(toolLine, paragraph);
      const source = shown.get(ids.sourceId) ?? { ...ids, fields: [] };
      shown.set(ids.sourceId, { ...source, fields: [...new Set([...source.fields, field])] });
      return false;
    });
    // Something was added to a paragraph if any line of it isn't the tool's.
    const changed = new Set(written.map(({ paragraph }) => paragraph));
    for (const [toolLine, paragraph] of foundLines) {
      if (!changed.has(paragraph)) continue;
      toolLines.push(toolLine);
      foundLines.delete(toolLine);
      roles.delete(paragraph);
    }

    const { customFields } = this.record.settings;
    const names = [...customFields, NOTES];
    const starts = findFields(names, written, signOffRows.size > 0);
    const isFound = (name: string) => [...starts.values()].includes(name);
    const fields = new Map<string, string[]>(names.map((name) => [name, []]));
    const otherText: string[] = [];
    let field: { lines: string[]; cell: Element | undefined; isOpen: boolean } | undefined;
    written.forEach(({ text, cell, paragraph }, i) => {
      const name = starts.get(i);
      if (name !== undefined) {
        if (written[i - 1]?.paragraph !== paragraph) roles.set(paragraph, { field: name });
        const next = names[names.indexOf(name) + 1];
        // When the next field has lost its name, nothing shows where it starts, so only the first line is certain.
        field = { lines: fields.get(name)!, cell, isOpen: next === undefined || isFound(next) };
        field.lines.push(text.slice(fieldStart(text, name)));
      } else if (field?.isOpen && field.cell === cell) field.lines.push(text.trimEnd());
      else if (!ALL_PROMPTS.includes(oneLine(text))) otherText.push(text);
    });

    const textOf = (name: string) => fields.get(name)!.join("\n").trim();
    const read: SubDocRow = {
      heading,
      markers,
      signOffs: [...signOffRows.values()].flatMap((signOff) => signOff ?? []),
      customFields: customFields.map((name) => ({ name, text: textOf(name) })),
      notes: textOf(NOTES),
      otherText: withWords([...otherText, ...this.detachedLines(row)]),
      ...this.readPictures([row]),
    };
    return { row: read, roles, signOffTable, extraTables, oddLines, shown: [...shown.values()], foundLines, missingLines: toolLines, comments: this.readComments(row, roles) };
  }

  /** The lines the tool wrote in a source's row. */
  private toolLines({ footnoteId, sourceId }: SourceIds): ToolLine[] {
    const footnote = this.record.footnotes.find(({ id }) => id === footnoteId);
    const index = footnote?.sources.findIndex(({ id }) => id === sourceId) ?? -1;
    if (!footnote || index < 0) return [];
    const fields = toolFields(footnote, footnote.sources, index, this.record.settings);
    return fields.flatMap(({ key: field, name, content }) => {
      let start = 0;
      return plainLines({ name, content }).map((text, i) => {
        const nameLength = i === 0 ? text.length - content.text.split("\n")[0]!.length : 0;
        const line = { text, field, content, start, nameLength, ids: { footnoteId, sourceId } };
        start += text.length - nameLength + 1;
        return line;
      });
    });
  }

  /**
   * The same for a row that isn't a source's own, such as a copy. What people can see in it tells whose it is, because they
   * can type over a copy to use it for another source. The hidden marker it brought only decides between equals.
   */
  private findToolLines(lines: Line[], copied: SourceIds[], footnoteId: string | undefined): ToolLine[] {
    const seen = lines.filter(({ isBelowSignOffs }) => !isBelowSignOffs).map((line) => ({ ...line, text: oneLine(line.text) }));
    const holds = (line: ToolLine) =>
      seen.some(({ text }) => {
        const at = findWords(text, oneLine(line.text));
        // "FN 3 ATL" is also in "Old FN 3 ATL", which is another footnote's.
        return at >= 0 && !text.slice(0, at).endsWith("Old ");
      });
    const hasName = (name: string) => seen.some(({ text, startsWithName }) => startsWithName && findWords(text, name) === 0);
    const all = this.record.footnotes.flatMap((footnote) =>
      footnote.sources.map(({ id: sourceId }) => {
        const toolLines = this.toolLines({ footnoteId: footnote.id, sourceId });
        const firstOf = (field: string) => toolLines.find((line) => line.field === field)!;
        const [atlLine, partLine] = [firstOf("ATL"), firstOf("BTL part")];
        const atl = holds(atlLine) ? 2 : hasName(atlName(footnote)) ? 1 : 0;
        const part = holds(partLine) ? 2 : hasName(fieldNameOf(partLine)) ? 1 : 0;
        const isHere = footnote.id === footnoteId;
        const isCopied = copied.some((ids) => ids.sourceId === sourceId);
        return { toolLines, atl, part, isPossible: part === 2 || (isHere && (part > 0 || toolLines.some(holds))), rank: [atl, part, +isHere, +isCopied] };
      }),
    );
    // Its ATL has the footnote's number. Without one, only the whole part or the entry it is in can tell.
    const hasAtl = all.some(({ atl }) => atl > 0);
    const [best, second] = all.filter(({ atl, isPossible }) => (hasAtl ? atl > 0 : isPossible)).sort((a, b) => compareRanks(a.rank, b.rank));
    if (!best) return [];
    // When it could be either of two sources, only what they share is certain.
    return second && compareRanks(best.rank, second.rank) === 0 ? best.toolLines.filter(({ field }) => field !== "BTL part") : best.toolLines;
  }

  private looseSignOffs(body: Element, rows: Map<Element, StoredRow>): SignOff[] {
    const isInRow = (line: Element) => {
      let above = line.parentNode as Element | null;
      while (above && !rows.has(above)) above = above.parentNode as Element | null;
      return above !== null;
    };
    return visible(body).filter((el) => isW(el, "tr") && !isInRow(el)).flatMap((line) => this.readSignOff(line) ?? []);
  }

  private isHeader = (line: Element) => outermost(line, "tc").map((cell) => this.cellText(cell)).join() === SIGN_OFF_HEADER.join();
  private isSignOffTable = (table: Element) => linesIn(table).some(this.isHeader);

  /** The rows that have each finished sign-off. Someone who copied one to another row left it in both. */
  private readonly finished = new Map<string, Set<Element>>();
  private findFinished(body: Element): void {
    for (const row of outermost(body, "tr")) {
      for (const line of visible(row).filter((el) => isW(el, "tr"))) {
        const signOff = this.readSignOff(line);
        if (signOff && isDone(signOff)) this.finished.set(keyOf(signOff), (this.finished.get(keyOf(signOff)) ?? new Set()).add(row));
      }
    }
  }

  /**
   * The lines of a row's own sign-off table. The line with the names of the columns has no sign-off. A row can have more
   * tables, with what someone pasted there, and a sign-off must never count for a source that it isn't for.
   */
  private readSignOffs(row: Element, markers: Marker[]): { signOffs: Map<Element, SignOff | undefined>; table?: Element; oddLines: Element[] } & Pick<StoredRow, "extraTables"> {
    const found = new Map<Element, SignOff | undefined>();
    const lines = visible(row).filter((el) => isW(el, "tr"));
    const tableOf = (line: Element) => line.parentNode as Element;
    for (const line of lines) {
      const signOff = this.readSignOff(line);
      if (signOff || this.isHeader(line)) found.set(line, signOff);
    }
    const withHeader = new Set(lines.filter(this.isHeader).map(tableOf));
    if (withHeader.size > 0) {
      const [own, another] = markers.filter(({ isCopy }) => !isCopy);
      for (const table of new Set([...found.keys()].map(tableOf))) {
        if (withHeader.has(table)) continue;
        const inTable = [...found].filter(([line]) => tableOf(line) === table);
        if (!this.areSignOffs(inTable.flatMap(([, signOff]) => signOff ?? []), another ? undefined : own)) inTable.forEach(([line]) => found.delete(line));
      }
    }
    const tables = [...new Set([...found.keys()].map(tableOf))];
    const signOffsIn = (table: Element) => [...found].flatMap(([line, signOff]) => (signOff && tableOf(line) === table ? [signOff] : []));
    const table = this.ownTable(row, tables.map((one) => ({ table: one, signOffs: signOffsIn(one) })), markers);
    const extraTables = tables.filter((one) => one !== table).map((one) => ({ table: one, signOffs: signOffsIn(one), isNew: !isMarked(one, row) }));
    for (const line of [...found.keys()]) if (tableOf(line) !== table) found.delete(line);
    const oddLines = lines.filter((line) => !found.has(line) && tableOf(line) === table && !childElements(line).flatMap((cell) => childElements(cell)).every((el) => isW(el, "tcPr") || isBlank(el)));
    return { signOffs: found, table, extraTables, oddLines };
  }

  /** The table that is the row's own: the one with the sign-offs that the tool wrote there, or else the one below its source's marker. */
  private ownTable(row: Element, tables: { table: Element; signOffs: SignOff[] }[], markers: Marker[]): Element | undefined {
    const [source, another] = markers.filter(({ isCopy }) => !isCopy);
    const own = another ? undefined : source;
    /** The source whose marker is right above each table. */
    const above = new Map<Element, string | undefined>();
    let last: string | undefined;
    /** The first table below the marker that stays with the row. */
    let first: Element | undefined;
    let isBelow = false;
    for (const el of visible(row)) {
      isBelow ||= isW(el, "bookmarkStart") && own !== undefined && readMarkerIn(el)?.sourceId === own.sourceId;
      if (isBelow && tables.some(({ table }) => table === el)) first ??= el;
      last = (isW(el, "bookmarkStart") || isW(el, "sdtPr") ? readMarkerIn(el)?.sourceId : undefined) ?? last;
      if (isW(el, "tbl")) above.set(el, last);
    }
    const isCopy = (other: Element) => {
      const ids = readMarkers([other]).get(other)!.map(({ sourceId }) => sourceId);
      return own !== undefined && ids.length === 1 && ids[0] === own.sourceId;
    };
    /** Whether a row that isn't a copy of this one has the same finished sign-off. */
    const isInAnother = (one: SignOff) => [...(this.finished.get(keyOf(one)) ?? [])].some((other) => other !== row && !isCopy(other));
    /** Someone can delete a table that doesn't count, and leave the line that says so. It is then above the row's own. */
    const isUnderLeftLine = ({ signOffs }: (typeof tables)[number]) => {
      if (another || !tables.every((one) => isMarked(one.table, row))) return false;
      const namedOnes = (some: SignOff[]) => some.filter(({ name }) => name).map(keyOf);
      const keys = signOffs.map(keyOf);
      // Nothing shows which of the rows that someone added this is.
      const rows = own ? [{ signOffs: this.writtenIn(own.sourceId), tables: this.sourceOf(own.sourceId)?.notCounted }] : this.record.footnotes.flatMap(({ added }) => added?.notCounted ?? []);
      if (rows.some((one) => namedOnes(one.signOffs).length > 0 && namedOnes(one.signOffs).every((key) => keys.includes(key)))) return true;
      const isAsked = rows.some((one) => one.signOffs.some(({ round, job }) => signOffs.some((line) => line.round === round && line.job === job)));
      // A table that nobody had filled in can have any names now, so nothing tells it from the row's own.
      return isAsked && rows.every(({ tables: others }) => others?.map(namedOnes).every((some) => some.length > 0 && !some.some((key) => keys.includes(key))));
    };
    const isInSignOff = (table: Element) => tables.some((other) => other.table !== table && elements(other.table, "tbl").includes(table));
    /** What was finished in the rows that people added. If it is in no other row now, it is this one's. */
    const inAddedRows = new Set(markers.length === 0 ? this.record.footnotes.flatMap(addedSignOffs).filter(isDone).map(keyOf) : []);
    const movable = own ? this.finishedForOldParts(own.sourceId) : new Set<string>();
    const ranked = tables
      .filter((one) => (!isMarked(one.table, row) || isUnderLeftLine(one)) && !isInSignOff(one.table))
      .map(({ table, signOffs }) => {
        const keys = signOffs.map(keyOf);
        const countOf = (sourceId: string | undefined) => this.namedIn(sourceId).filter((key) => keys.includes(key)).length;
        const copies = signOffs.filter((one) => isInAnother(one)).length;
        const [ownCount, otherCount] = [countOf(own?.sourceId), countOf(above.get(table))];
        const asked = this.writtenIn(own?.sourceId).map(({ round, job }) => `${round} ${job}`);
        const askedCount = signOffs.filter(({ round, job }) => {
          const at = asked.indexOf(`${round} ${job}`);
          if (at >= 0) asked.splice(at, 1);
          return at >= 0;
        }).length;
        const isAnothers = own !== undefined && above.get(table) !== undefined && above.get(table) !== own.sourceId;
        // With several tables, one that isn't in the place of the row's own, and has none of the source's finished work, can be for anything.
        const finished = this.writtenIn(own?.sourceId).filter(isDone);
        const isCorrected = finished.some((line) => signOffs.some((one) => one.round === line.round && one.job === line.job && (one.name === line.name || one.date === line.date)));
        const isUncertain = tables.length > 1 && table !== first && ownCount === 0 && signOffs.some(isDone) && finished.length > 0 && !isCorrected;
        return {
          table,
          // A copied line can bring another marker, so the sign-offs decide.
          isPossible: !isUncertain && !(own && this.isAnothersTable(own.sourceId, signOffs, isInAnother)) && (!isAnothers || ownCount > otherCount || (ownCount === otherCount && copies === 0 && tables.length === 1)),
          rank: [ownCount + signOffs.filter((one) => inAddedRows.has(keyOf(one)) && !isInAnother(one)).length, askedCount * 2 - signOffs.filter((one) => !movable.has(keyOf(one))).length, +!isAnothers, +(own !== undefined && above.get(table) === own.sourceId), +(table === first), -copies],
        };
      })
      .filter(({ isPossible }) => isPossible);
    return ranked.sort((a, b) => compareRanks(a.rank, b.rank))[0]?.table;
  }

  /**
   * Whether a table is another source's, such as one that was pasted over this source's. It isn't if it has something of this
   * source's, and one other source must explain all of the rest. What was finished for an old part of the same BTL can be
   * there, because the sub doc asks people to move it.
   */
  private isAnothersTable(sourceId: string, signOffs: SignOff[], isInAnother: (one: SignOff) => boolean): boolean {
    const written = this.writtenIn(sourceId);
    const named = new Set(this.namedIn(sourceId));
    if (written.length === 0 || !signOffs.some(isDone) || signOffs.some((one) => named.has(keyOf(one)))) return false;
    const movable = this.finishedForOldParts(sourceId);
    const ownDoneCounts = new Map<string, number>();
    for (const one of written) if (isDone(one)) ownDoneCounts.set(keyOf(one), (ownDoneCounts.get(keyOf(one)) ?? 0) + 1);
    const others = this.record.footnotes.flatMap(({ sources, added }) => [...sources.filter(({ id }) => id !== sourceId).map(({ id }) => this.writtenIn(id)), added?.signOffs ?? [], added?.belowOldParts ?? []]);
    const isSameJob = (a: SignOff) => (b: SignOff) => a.round === b.round && a.job === b.job;
    /** Someone filled in a line, took it over or corrected it. A finished one doesn't turn into one that is somewhere else. */
    const isOwn = (one: SignOff) => {
      const asked = written.filter(isSameJob(one));
      const key = keyOf(one);
      const wasElsewhere = (this.wasElsewhereKeys.get(key) ?? 0) > (ownDoneCounts.get(key) ?? 0);
      return asked.some((line) => !isDone(line)) || (asked.length > 0 && !(isDone(one) && (wasElsewhere || isInAnother(one))));
    };
    if (!signOffs.some(isOwn)) return true;
    const finished = written.filter(isDone);
    const lostAll = finished.length > 0 && !finished.some((one) => signOffs.some(isSameJob(one)));
    if (signOffs.every((one) => isOwn(one) || movable.has(keyOf(one))) && !(lostAll && signOffs.some((one) => isDone(one) && isInAnother(one)))) return false;
    const keys = new Set(signOffs.map(keyOf));
    return others.some((lines) => {
      const done = lines.filter(isDone).map(keyOf);
      const open = lines.filter((one) => !isDone(one));
      return done.every((key) => keys.has(key)) && signOffs.every((one) => done.includes(keyOf(one)) || open.some(isSameJob(one)));
    });
  }

  /** What was finished for the old parts of the BTL that a source is in now, also in rows that people added below those. */
  private finishedForOldParts(sourceId: string): Set<string> {
    const { sources = [], added } = this.footnoteBySourceId.get(sourceId) ?? {};
    return new Set([...sources.filter(({ id, oldPart }) => oldPart && id !== sourceId).flatMap(({ id }) => this.writtenIn(id)), ...(added?.belowOldParts ?? [])].filter(isDone).map(keyOf));
  }

  /**
   * Whether lines without the names of the columns are sign-offs. People can have a table of their own with "CC" in it, but
   * it has no finished work for a round, no line that the tool wrote for someone, and not all of the row's own requests.
   */
  private areSignOffs(signOffs: SignOff[], own: Marker | undefined): boolean {
    const asked = this.writtenIn(own?.sourceId);
    return (
      signOffs.some((one) => this.knownNamedKeys.has(keyOf(one)) || (isDone(one) && /^\d+$/.test(one.round))) ||
      (asked.length > 0 && asked.every((line) => signOffs.some((one) => one.round === line.round && one.job === line.job)))
    );
  }

  private sourceOf = (sourceId: string | undefined) => (sourceId === undefined ? undefined : this.sourcesById.get(sourceId));
  /** The sign-offs that the tool wrote in a source's row. */
  private writtenIn = (sourceId: string | undefined): SignOff[] => (sourceId === undefined ? [] : (this.writtenBySource.get(sourceId) ?? []));
  private namedIn = (sourceId: string | undefined) => (sourceId === undefined ? [] : (this.namedBySource.get(sourceId) ?? []));

  /** One line of four cells, if it is a sign-off. */
  private readSignOff(line: Element): SignOff | undefined {
    const cells = outermost(line, "tc");
    if (cells.length !== SIGN_OFF_HEADER.length) return undefined;
    const [round, job] = cells.slice(0, 2).map((cell) => this.cellText(cell));
    if (!/^(CC|QC)$/i.test(job!)) return undefined;
    const readCell = (cell: Element) => (isInsidePlaceholder(cell, line) ? undefined : withoutPlaceholderControls(cell));
    const nameCell = readCell(cells[2]!);
    const dateCell = readCell(cells[3]!);
    const name = nameCell ? this.cellText(nameCell) : "";
    const date = dateCell ? this.cellText(dateCell) : "";
    // A date that Word keeps changing doesn't say when the work was done. The words keep the next round from trusting it.
    const dateParts = dateCell ? ownParts(dateCell) : [];
    const updates = date && UPDATING_FIELD.test(dateParts.map((el) => (isW(el, "instrText") ? el.textContent : isW(el, "fldSimple") ? attr(el, "instr") : "")).join(""));
    const storedDate = dateParts.flatMap((el) => (isW(el, "date") ? (attr(el, "fullDate") ?? "") : [])).find(Boolean);
    const backgrounds = cells.flatMap((cell, i): [number, string][] => {
      const fill = attr(findW(findW(cell, "tcPr"), "shd") ?? cell, "fill")?.toUpperCase();
      return fill && !["AUTO", DONE, NOT_DONE].includes(fill) ? [[i, fill]] : [];
    });
    return {
      round: round!,
      job: job!.toUpperCase() as Job,
      name,
      date: updates ? `${date} ${UPDATED}` : date && dateCell && isStruckOut(dateCell, this.styles) ? `${date} ${STRUCK_OUT}` : date,
      // Word can keep the date of a sign-off that someone cleared.
      ...(date && storedDate && { storedDate: storedDate.slice(0, 10) }),
      ...(backgrounds.length > 0 && { backgrounds: Object.fromEntries(backgrounds) }),
    };
  }

  private cellText(cell: Element): string {
    // Someone can paste a table in a name or date.
    const nested = new Set(elements(cell, "tbl").flatMap((table) => elements(table, "p")));
    const text = this.paragraphs(cell).flatMap((paragraph) => (nested.has(paragraph.storedIn[0]!) ? [] : [paragraph.text])).join(" ");
    return oneLine(ALL_PROMPTS.reduce((left, prompt) => left.replace(prompt, ""), oneLine(text)));
  }

  /** What paragraphs leave out: words in text boxes and footnotes, and that something is drawn, such as an arrow. */
  private detachedLines(root: Element): string[] {
    return visible(root).flatMap((el) => {
      if (el.localName === "txbxContent") return linesOf(this.paragraphs(el));
      if (isW(el, "footnoteReference") || isW(el, "endnoteReference")) {
        const note = this.footnotes.get(`${el.localName} ${attr(el, "id")}`);
        // A picture in a footnote isn't among the row's screenshots, so the words say that there is one.
        return note ? linesOf(readParagraphs(note, this.styles)) : [];
      }
      const isDrawing = isW(el, "drawing") || isW(el, "pict");
      return isDrawing && !visible(el).some((part) => part.localName! in PICTURE_LINKS || part.localName === "txbxContent") ? [DRAWING] : [];
    });
  }

  private readPictures(roots: Element[]): Pick<Content, "screenshots" | "linkedPictures"> {
    const screenshots: FoundScreenshot[] = [];
    const linkedPictures: string[] = [];
    for (const el of roots.flatMap(visible)) {
      const linkId = readPictureLink(el);
      const linked = linkId ? this.file.linked(linkId) : undefined;
      if (linked?.bytes) screenshots.push({ fingerprint: fingerprint(linked.bytes), bytes: linked.bytes });
      else if (linked) linkedPictures.push(linked.target);
    }
    return { screenshots, linkedPictures };
  }
}

/** The part of the sub doc that starts here. If someone deleted its title, the line below it shows that. */
const titleOf = ({ text }: Paragraph, above: Section) => SECTIONS.find(({ title, about }) => title === oneLine(text) || (about === oneLine(text) && above.title !== title))?.title;

/** Finds a heading in a line. "FN 1" isn't found in "FN 15", but it is found after it. */
function findWhole(line: string, heading: string): { start: number; end: number } {
  let start = line.indexOf(heading);
  while (start >= 0 && /^\d/.test(line.slice(start + heading.length))) start = line.indexOf(heading, start + 1);
  return { start, end: start + heading.length };
}

/** An entry's heading without a marker is a copy, or was typed over. The index's heading isn't one, even if it names a footnote. */
const looksLikeHeading = (paragraph: Paragraph) =>
  /FN \d/.test(paragraph.text) &&
  !paragraph.storedIn.flatMap(visible).some((el) => isW(el, "bookmarkStart") && attr(el, "name") === INDEX) &&
  valOf(findW(paragraph.storedIn.at(-1), "pPr"), "pStyle") === "Heading2";

/** Where the text of a field starts, after its name, a gap, and a colon if someone typed one. */
export const fieldStart = (line: string, name: string) => {
  const afterName = line.length - line.trimStart().length + name.length;
  return afterName + /^\s*:?\s*/.exec(line.slice(afterName))![0].length;
};

/** The lines of a row, without its sign-offs. */
function readLines(row: Element, paragraphs: Paragraph[], signOffs: Set<Element>): Line[] {
  const cellOf = new Map(outermost(row, "tc").flatMap((cell) => elements(cell, "p").map((p) => [p, cell])));
  let cellWithSignOffs: Element | undefined;
  return paragraphs.flatMap(({ text, storedIn: [p] }) => {
    const cell = cellOf.get(p!);
    if (signOffs.has(p!)) {
      cellWithSignOffs = cell;
      return [];
    }
    const isBelowSignOffs = cell !== undefined && cell === cellWithSignOffs;
    const startsWithName = valOf(findW(visible(p!).find((el) => isW(el, "r") && el.textContent), "rPr"), "rStyle") === NAME_STYLE;
    return [...OLD_PROMPTS, CHECK_PROOF, ...PROOF_PROMPTS].reduce((left, words) => left.replace(words, ""), text)
      .split("\n")
      .map((line, i) => ({ text: line, cell, isBelowSignOffs, startsWithName: startsWithName && i === 0, paragraph: p! }));
  });
}

/** Finds the lines where the fields that people fill in start. Article text can look the same, but it is above the sign-offs. */
function findFields(names: string[], lines: Line[], hasSignOffs: boolean): Map<number, string> {
  const starts = new Map<number, string>();
  // Longest first, so that "Topic" isn't found in "Topic two".
  for (const name of [...names].sort((a, b) => b.length - a.length)) {
    const candidates = lines.flatMap(({ text, startsWithName, isBelowSignOffs, cell, paragraph }, i) => {
      const line = text.trimStart();
      // In a table of their own, people can use any words.
      if (cell !== paragraph.parentNode) return [];
      if (starts.has(i) || !line.startsWith(name) || (hasSignOffs && !isBelowSignOffs)) return [];
      return [{ i, startsWithName, hasGap: /^(\s{2}|\s*$)/.test(line.slice(name.length)) }];
    });
    const start = candidates.find((one) => one.startsWithName) ?? candidates.find((one) => one.hasGap);
    if (start) starts.set(start.i, name);
  }
  return starts;
}

/** Everything under an element that a reader would see, in order. */
function visible(root: Element): Element[] {
  return childElements(root).flatMap((el) => (isGone(el) ? [] : [el, ...visible(el)]));
}

/** The elements with this name that aren't inside another one. */
function outermost(root: Element, name: string): Element[] {
  return childElements(root).flatMap((el) => (isGone(el) ? [] : isW(el, name) ? [el] : outermost(el, name)));
}

/** What is in a cell, but not in a table in it. */
function ownParts(cell: Element): Element[] {
  const nested = new Set(elements(cell, "tbl").flatMap((table) => [table, ...elements(table, "*")]));
  return visible(cell).filter((el) => !nested.has(el));
}

const isPlaceholder = (control: Element) => {
  const flag = findW(findW(control, "sdtPr"), "showingPlcHdr");
  return flag !== undefined && isOn(attr(flag, "val"), true);
};

/** Whether a sign-off cell sits inside a control displaying placeholder text. */
function isInsidePlaceholder(cell: Element, line: Element): boolean {
  let above = cell.parentNode as Element | null;
  while (above?.localName && above !== line) {
    if (isW(above, "sdt") && isPlaceholder(above)) return true;
    above = above.parentNode as Element | null;
  }
  return false;
}

/** Read around a displayed prompt without changing the original Word content. */
function withoutPlaceholderControls(cell: Element): Element {
  if (!elements(cell, "sdt").some(isPlaceholder)) return cell;
  const copy = cell.cloneNode(true) as Element;
  for (const control of elements(copy, "sdt").filter(isPlaceholder)) {
    control.parentNode?.removeChild(control);
  }
  return copy;
}

const linesIn = (table: Element) => visible(table).filter((el) => isW(el, "tr") && closest(el, "tbl") === table);
const keyOf = ({ round, job, name, date }: SignOff) => JSON.stringify([round, job, name, date]);
/** Puts the higher one first, by the first number that differs. */
const compareRanks = (a: number[], b: number[]) => a.map((one, i) => b[i]! - one).find((difference) => difference !== 0) ?? 0;

/** Whether the tool wrote in an earlier round that a table doesn't count. */
function isMarked(table: Element, row: Element): boolean {
  for (let el: Element | undefined = table; el && el !== row; el = el.parentNode as Element) {
    let above = el.previousSibling as Element | null;
    while (above && above.nodeType !== 1) above = above.previousSibling as Element | null;
    if (isW(el, "tbl") && above && isW(above, "p") && wordsOf(above).trim().startsWith(NOT_COUNTED)) return true;
  }
  return false;
}

/** Whether someone put a line through all the words, such as to take back a sign-off. Leftover prompt words ignored by cellText don't count. */
function isStruckOut(cell: Element, styles: Styles): boolean {
  let text = "";
  const struck: boolean[] = [];
  let lastParagraph: Element | undefined;
  for (const run of ownParts(cell).filter((el) => isW(el, "r"))) {
    const words = wordsOf(run);
    if (!words) continue;
    const paragraph = closest(run, "p");
    if (lastParagraph && paragraph !== lastParagraph) {
      text += " ";
      struck.push(false);
    }
    lastParagraph = paragraph;
    const format = paragraph ? styles.read(run, paragraph).format : {};
    const isStruck = Boolean(format.strikethrough || format.doubleStrikethrough);
    text += words;
    for (let i = 0; i < words.length; i++) struck.push(isStruck);
  }
  let clean = "";
  let cleanFlags: boolean[] = [];
  let inSpace = false;
  for (let i = 0; i < text.length; i++) {
    if (/\s/.test(text[i]!)) {
      if (clean.length > 0 && !inSpace) {
        clean += " ";
        cleanFlags.push(struck[i]!);
      }
      inSpace = true;
    } else {
      clean += text[i]!;
      cleanFlags.push(struck[i]!);
      inSpace = false;
    }
  }
  while (clean.endsWith(" ")) {
    clean = clean.slice(0, -1);
    cleanFlags.pop();
  }
  for (const prompt of ALL_PROMPTS) {
    const at = clean.indexOf(prompt);
    if (at >= 0) {
      clean = clean.slice(0, at) + clean.slice(at + prompt.length);
      cleanFlags = [...cleanFlags.slice(0, at), ...cleanFlags.slice(at + prompt.length)];
    }
  }
  let hasText = false;
  for (let i = 0; i < clean.length; i++) {
    if (!clean[i]!.trim()) continue;
    if (!cleanFlags[i]) return false;
    hasText = true;
  }
  return hasText;
}

export interface ToolLine {
  /** With the name of its field, if it is the first line. */
  text: string;
  nameLength: number;
  field: ToolField["key"];
  /** All of the field's text, and where this line starts in it. */
  content: FormattedText;
  start: number;
  ids: SourceIds;
}

/** The name that a line starts with, or nothing if it isn't the first line of its field. */
export const fieldNameOf = ({ text, nameLength }: ToolLine) => text.slice(0, nameLength).trimEnd();

type FoundMarker = SourceIds & { hasBookmark: boolean };

const readMarkerIn = (el: Element) => readMarkerName(isW(el, "bookmarkStart") ? attr(el, "name") : isW(el, "sdtPr") ? valOf(el, "tag") : null);

/** Finds the sources of every row. */
function readMarkers(rows: Element[]): Map<Element, FoundMarker[]> {
  return new Map(rows.map((row) => {
    const markers = new Map<string, FoundMarker>();
    for (const el of visible(row)) {
      const isBookmark = isW(el, "bookmarkStart");
      const ids = readMarkerIn(el);
      if (ids) markers.set(ids.sourceId, { ...ids, hasBookmark: isBookmark || (markers.get(ids.sourceId)?.hasBookmark ?? false) });
    }
    return [row, [...markers.values()]] as const;
  }));
}

/** The elements that show a picture, and where each has the ID of the link to its file. Older ones use "imagedata". */
const PICTURE_LINKS: Record<string, string[]> = { blip: ["embed", "link"], imagedata: ["id"] };

function readPictureLink(el: Element): string | undefined {
  const links = Array.from(el.attributes).filter((one) => one.namespaceURI?.endsWith("/relationships"));
  return PICTURE_LINKS[el.localName!]?.map((name) => links.find((one) => one.localName === name)?.value).find(Boolean);
}
