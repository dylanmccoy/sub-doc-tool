import { DOMParser, type Element } from "@xmldom/xmldom";
import { acceptChanges } from "./accept-changes";
import type { Job } from "./assignments";
import { readThreads } from "./article-comments";
import { Bookmarks, INDEX } from "./bookmarks";
import { isBlank, offsetOf } from "./edit-paragraph";
import { NO_CONTENT, type CommentPlace, type Entry } from "./entry";
import { atlName, BACK_TO_INDEX, EARLIER_WORDS, HEADING_GAP, headingParts, NAME_STYLE, NOTES, OLD_PROMPTS, plainLines, PROMPTS, PROOF_PROMPTS, SECTIONS, SIGN_OFF_HEADER, toolFields, type ToolField } from "./entry-fields";
import type { FormattedText } from "./formatted-text";
import { writeIndex } from "./index-page";
import { LeadError } from "./lead-error";
import { readHeadingBookmark, readMarkerName, type SourceIds } from "./markers";
import { isGone, readParagraphs, type Paragraph } from "./paragraphs";
import { readRecord, RECORD_NAMESPACE, type SubDocRecord } from "./record";
import { fingerprint } from "./screenshots";
import { DONE, NOT_DONE, type SignOff } from "./sign-offs";
import { Styles } from "./styles";
import { commentMarks, readCommentedWords, sortComments, type Commented, type SubDocComments } from "./sub-doc-comments";
import { attr, childElements, damaged, elements, findW, isW, valOf, W, WordFile } from "./word-file";
import { cutsWord, findWords } from "./words";

export interface SubDoc {
  /** What the tool stored when it made the sub doc. */
  record: SubDocRecord;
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
  /** Where each part of the sub doc starts, with the footnote whose entry it is. Other parts have none. */
  starts: Map<Element, { heading?: string; footnoteId?: string }>;
  /** The paragraphs outside the rows that people added or changed, with what they put there. */
  added: Map<Element, Content>;
  /** What people wrote in comments. */
  comments: SubDocComments;
  /** The lines that people put at the top or bottom of every page. */
  pageWords: string[];
}

export interface StoredRow {
  row: SubDocRow;
  /** What a paragraph is, if people didn't write it: a line of the tool's, or the one where a field starts. */
  roles: Map<Element, { field?: string; toolLine?: ToolLine }>;
  signOffTables: Element[];
  /** The lines of those tables that aren't sign-offs, though people put something in them. */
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
  const stored = file.relatedWith("customXml", RECORD_NAMESPACE);
  if (!stored) {
    throw new LeadError(
      "This Word document doesn't have the information this tool stores in a sub doc. Select a sub doc made with " +
        "version 0.8.0 of the tool or later.",
    );
  }
  const record = readRecord(stored.documentElement!.textContent ?? "");
  const body = findW(file.document.documentElement!, "body");
  if (!body) throw damaged();
  const commented = acceptWithComments(body);
  return { record, ...new BodyReader(file, record, commented).read(body) };
}

/** Accepts every tracked change. A comment on words that someone deleted still says something, so its mark stays where they were. */
function acceptWithComments(body: Element): Commented {
  const before = readCommentedWords(body, true);
  const onDeleted = new Set<string>();
  const moved = new Set<string>();
  const entryOf = new Map<string, string>();
  const inOrder = commentMarks(body).map(({ id }) => id);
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
  return { wordsOf: (id) => after.get(id) || before.get(id) || "", inOrder, onDeleted, moved, entryOf };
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
  private readonly footnotes: Map<string, Element>;
  /** The footnote of each heading's bookmark, by the bookmark's ID in the file. */
  private readonly headingBookmarks: Map<string | null, string>;

  /** What people wrote in comments. */
  private readonly comments: SubDocComments;

  constructor(private readonly file: WordFile, private readonly record: SubDocRecord, commented: Commented) {
    this.styles = new Styles(file.related("styles"), true);
    this.comments = sortComments(readThreads(file, this.styles), record, commented);
    this.headings = new Map(record.footnotes.map((one) => [one.id, headingParts(one).filter(Boolean).join(HEADING_GAP)]));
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

  read(body: Element): Omit<SubDoc, "record"> {
    const rowOf = new Map(outermost(body, "tr").flatMap((row) => elements(row, "p").map((p) => [p, row])));
    const paragraphsOf = new Map<Element, Paragraph[]>();
    const sections: Section[] = [{ rows: [], outsideRows: [] }];
    // The index has rows of its own, so above the first heading only a marker shows that a row is a source's.
    const markersOf = readMarkers([...new Set(rowOf.values())]);
    for (const paragraph of this.paragraphs(body)) {
      const row = rowOf.get(paragraph.storedIn[0]!);
      if (row && (sections.length > 1 || markersOf.get(row)!.length > 0)) {
        if (!paragraphsOf.has(row)) sections.at(-1)!.rows.push(row);
        paragraphsOf.set(row, [...(paragraphsOf.get(row) ?? []), paragraph]);
      } else if (this.headingIds(paragraph).length > 0 || looksLikeHeading(paragraph)) sections.push({ heading: paragraph, rows: [], outsideRows: [] });
      else if (SECTIONS.some(({ title }) => title === oneLine(paragraph.text))) sections.push({ rows: [], outsideRows: [paragraph] });
      else sections.at(-1)!.outsideRows.push(paragraph);
    }

    const toolLines = [...this.indexLines(), ...SECTIONS.flatMap(({ title, about }) => [title, about]), ...EARLIER_WORDS, ...(this.record.otherCommentLines ?? []).map(oneLine)];
    const rows: [Element, StoredRow][] = [];
    const outsideRows: Content[] = [];
    const starts: Stored["starts"] = new Map();
    const added: Stored["added"] = new Map();
    for (const section of sections) {
      const { heading, otherText } = this.readHeading(section.heading);
      const footnoteId = section.heading && this.headingIds(section.heading).filter((id) => this.headings.has(id)).at(-1);
      const start = (section.heading ?? section.outsideRows[0])?.storedIn[0];
      if (start) starts.set(start, { heading: section.heading && heading, footnoteId });
      rows.push(...section.rows.map((row): [Element, StoredRow] => [row, this.readRow(row, paragraphsOf.get(row)!, markersOf.get(row)!, heading, footnoteId)]));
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
    return { rows: rows.map(([, { row }]) => row), outsideRows, stored: { file: this.file, body, rows: new Map(rows), starts, added, comments: this.comments, pageWords: this.pageWords() } };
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
  private readHeading(paragraph: Paragraph | undefined): { heading: string; otherText: string[] } {
    if (!paragraph) return { heading: "", otherText: [] };
    const words = oneLine(paragraph.text.replaceAll(BACK_TO_INDEX, " "));
    // A heading can follow what is left of a deleted one on its line, so the last marker counts first.
    for (const heading of this.headingIds(paragraph).reverse().flatMap((id) => this.headings.get(id) ?? [])) {
      const { start, end } = findWhole(words, oneLine(heading));
      if (start >= 0) return { heading, otherText: [words.slice(0, start), words.slice(end)] };
    }
    const copied = [...this.headings.values()].find((one) => oneLine(one) === words);
    return copied ? { heading: copied, otherText: [] } : { heading: words, otherText: [words] };
  }

  private readRow(row: Element, paragraphs: Paragraph[], markers: Marker[], heading: string, footnoteId?: string): StoredRow {
    const { signOffs: signOffRows, tables: signOffTables, oddLines } = this.readSignOffs(row);
    const lines = readLines(row, paragraphs, new Set([...signOffRows.keys()].flatMap((line) => elements(line, "p"))));
    const isOwn = markers.some(({ isCopy }) => !isCopy);
    const toolLines = isOwn ? markers.flatMap((ids) => this.toolLines(ids)) : this.findToolLines(lines, markers, footnoteId);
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
    return { row: read, roles, signOffTables, oddLines, shown: [...shown.values()], foundLines, missingLines: toolLines, comments: this.readComments(row, roles) };
  }

  /** The lines the tool wrote in a source's row. */
  private toolLines({ footnoteId, sourceId }: SourceIds): ToolLine[] {
    const footnote = this.record.footnotes.find(({ id }) => id === footnoteId);
    const index = footnote?.sources.findIndex(({ id }) => id === sourceId) ?? -1;
    if (!footnote || index < 0) return [];
    const fields = toolFields(footnote, footnote.sources, index, this.record.settings.showFullSentence);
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
    const compareRanks = (a: number[], b: number[]) => a.map((one, i) => b[i]! - one).find((difference) => difference !== 0) ?? 0;
    const [best, second] = all.filter(({ atl, isPossible }) => (hasAtl ? atl > 0 : isPossible)).sort((a, b) => compareRanks(a.rank, b.rank));
    if (!best) return [];
    // When it could be either of two sources, only what they share is certain.
    return second && compareRanks(best.rank, second.rank) === 0 ? best.toolLines.filter(({ field }) => field !== "BTL part") : best.toolLines;
  }

  /** The lines of a row's sign-off table. The line with the names of the columns has no sign-off. */
  private readSignOffs(row: Element): { signOffs: Map<Element, SignOff | undefined>; tables: Element[]; oddLines: Element[] } {
    const found = new Map<Element, SignOff | undefined>();
    const lines = visible(row).filter((el) => isW(el, "tr"));
    const tableOf = (line: Element) => line.parentNode as Element;
    const isHeader = (line: Element) => outermost(line, "tc").map((cell) => this.cellText(cell)).join() === SIGN_OFF_HEADER.join();
    // People can have a table of their own with "CC" in it, and it has no such header.
    const withHeader = new Set(lines.filter(isHeader).map(tableOf));
    for (const line of lines) {
      if (withHeader.size > 0 && !withHeader.has(tableOf(line))) continue;
      const cells = outermost(line, "tc");
      const [round, job, name, date] = cells.map((cell) => this.cellText(cell));
      if (cells.length !== SIGN_OFF_HEADER.length) continue;
      if ([round, job, name, date].join() === SIGN_OFF_HEADER.join()) found.set(line, undefined);
      if (!/^(CC|QC)$/i.test(job!)) continue;
      // A date that Word keeps changing doesn't say when the work was done. The words keep the next round from trusting it.
      const updates = date && UPDATING_FIELD.test(visible(cells[3]!).map((el) => (isW(el, "instrText") ? el.textContent : isW(el, "fldSimple") ? attr(el, "instr") : "")).join(""));
      const storedDate = visible(cells[3]!).flatMap((el) => (isW(el, "date") ? (attr(el, "fullDate") ?? "") : [])).find(Boolean);
      const backgrounds = cells.flatMap((cell, i): [number, string][] => {
        const fill = attr(findW(findW(cell, "tcPr"), "shd") ?? cell, "fill")?.toUpperCase();
        return fill && !["AUTO", DONE, NOT_DONE].includes(fill) ? [[i, fill]] : [];
      });
      found.set(line, {
        round: round!,
        job: job!.toUpperCase() as Job,
        name: name!,
        date: updates ? `${date} (from a date that Word kept updating)` : date && isStruckOut(cells[3]!) ? `${date} (struck out)` : date!,
        // Word can keep the date of a sign-off that someone cleared.
        ...(date && storedDate && { storedDate: storedDate.slice(0, 10) }),
        ...(backgrounds.length > 0 && { backgrounds: Object.fromEntries(backgrounds) }),
      });
    }
    const tables = [...new Set([...found.keys()].map(tableOf))];
    const oddLines = lines.filter((line) => !found.has(line) && tables.includes(tableOf(line)) && !childElements(line).flatMap((cell) => childElements(cell)).every((el) => isW(el, "tcPr") || isBlank(el)));
    return { signOffs: found, tables, oddLines };
  }

  private cellText(cell: Element): string {
    const text = this.paragraphs(cell).map((paragraph) => paragraph.text).join(" ");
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
    return [...OLD_PROMPTS, ...PROOF_PROMPTS].reduce((left, words) => left.replace(words, ""), text)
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

/** Whether someone put a line through all the words, such as to take back a sign-off. */
function isStruckOut(cell: Element): boolean {
  const runs = elements(cell, "r").filter((run) => run.textContent?.trim());
  const isOn = (el: Element | undefined) => el !== undefined && !/^(?:0|false|off)$/.test(attr(el, "val") ?? "");
  return runs.length > 0 && runs.every((run) => ["strike", "dstrike"].some((name) => isOn(findW(findW(run, "rPr"), name))));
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

/** Finds the sources of every row. A row whose marker lost its bookmark, which copies never have, is a copy if another row has the marker too. */
function readMarkers(rows: Element[]): Map<Element, Marker[]> {
  const found = rows.map((row) => {
    const markers = new Map<string, SourceIds & { hasBookmark: boolean }>();
    for (const el of visible(row)) {
      const isBookmark = isW(el, "bookmarkStart");
      const ids = readMarkerName(isBookmark ? attr(el, "name") : isW(el, "sdtPr") ? valOf(el, "tag") : null);
      if (ids) markers.set(ids.sourceId, { ...ids, hasBookmark: isBookmark || (markers.get(ids.sourceId)?.hasBookmark ?? false) });
    }
    return [row, [...markers.values()]] as const;
  });
  const count = new Map<string, number>();
  for (const { sourceId } of found.flatMap(([, markers]) => markers)) count.set(sourceId, (count.get(sourceId) ?? 0) + 1);
  return new Map(found.map(([row, markers]) => [row, markers.map(({ hasBookmark, ...ids }) => ({ ...ids, isCopy: !hasBookmark && count.get(ids.sourceId)! > 1 }))]));
}

/** The elements that show a picture, and where each has the ID of the link to its file. Older ones use "imagedata". */
const PICTURE_LINKS: Record<string, string[]> = { blip: ["embed", "link"], imagedata: ["id"] };

function readPictureLink(el: Element): string | undefined {
  const links = Array.from(el.attributes).filter((one) => one.namespaceURI?.endsWith("/relationships"));
  return PICTURE_LINKS[el.localName!]?.map((name) => links.find((one) => one.localName === name)?.value).find(Boolean);
}
