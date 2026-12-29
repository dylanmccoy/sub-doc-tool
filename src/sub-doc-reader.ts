import type { Element } from "@xmldom/xmldom";
import type { Job } from "./assignments";
import { HEADING_GAP, headingParts, NO_PROOF, NOTES, plainLines, PROMPTS, SIGN_OFF_HEADER, toolFields } from "./entry-fields";
import { LeadError } from "./lead-error";
import { readMarkerName, type SourceIds } from "./markers";
import { isGone, readParagraphs, type Paragraph } from "./paragraphs";
import { readRecord, RECORD, type SubDocRecord } from "./record";
import { fingerprint } from "./screenshots";
import { Styles } from "./styles";
import { attr, childElements, damaged, elements, findW, isW, valOf, WordFile } from "./word-file";

export interface SubDoc {
  /** What the tool stored when it made the sub doc. */
  record: SubDocRecord;
  /** Every row of the entries, in order, with what people put in it. */
  rows: SubDocRow[];
  /** What people put between the entries, in order. */
  outsideRows: Content[];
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

/** One line of a row's sign-offs, as people see it. A name or date that nobody filled in is empty. */
export interface SignOff {
  round: string;
  job: Job;
  name: string;
  date: string;
  /** The date Word has stored for it, such as "2026-10-06". Word doesn't always store one, and it can differ. */
  storedDate?: string;
}

export interface FoundScreenshot {
  fingerprint: string;
  bytes: Uint8Array;
}

/** Reads a sub doc that the tool made, after people have worked in it. Tracked changes are read as if accepted. */
export function readSubDoc(bytes: Uint8Array): SubDoc {
  const file = WordFile.open(bytes, { wanted: "current sub doc", withPictures: true });
  const stored = file.allRelated("customXml").find((part) => part.documentElement?.namespaceURI === RECORD);
  if (!stored) {
    throw new LeadError(
      "This Word document doesn't have the information this tool stores in a sub doc. Select a sub doc made with " +
        "version 0.7.0 of the tool or later.",
    );
  }
  const record = readRecord(stored.documentElement!.textContent ?? "");
  const body = findW(file.document.documentElement!, "body");
  if (!body) throw damaged();
  return { record, ...new BodyReader(file, record).read(body) };
}

/** What Word shows in a name or date that someone cleared, besides the tool's own prompts. */
const WORD_PROMPTS = [
  "Click or tap here to enter text.",
  "Click or tap to enter a date.",
  "Click here to enter text.",
  "Click here to enter a date.",
];
const ALL_PROMPTS = [...Object.values(PROMPTS), ...WORD_PROMPTS];

const oneLine = (text: string) => text.replace(/\s+/g, " ").trim();
/** Whether there are words in a line, besides what stands for a picture. */
const hasWords = (line: string) => line.replaceAll("[image]", "").trim() !== "";

class BodyReader {
  private readonly styles: Styles;
  /** The headings as the tool wrote them, longest first, so that "FN 1" isn't found in "FN 1 (was 2)". */
  private readonly headings: string[];
  private readonly footnotes: Map<string, Element>;

  constructor(private readonly file: WordFile, private readonly record: SubDocRecord) {
    this.styles = new Styles(file.related("styles"), true);
    this.headings = record.footnotes
      .map((footnote) => headingParts(footnote).filter(Boolean).join(HEADING_GAP))
      .sort((a, b) => b.length - a.length);
    this.footnotes = new Map(
      ["footnote", "endnote"].flatMap((kind) => {
        const part = file.related(`${kind}s`);
        return part ? elements(part, kind).map((el): [string, Element] => [`${kind}Reference ${attr(el, "id")}`, el]) : [];
      }),
    );
  }

  read(body: Element): Omit<SubDoc, "record"> {
    const rowElements = outermost(body, "tr");
    const rowOf = new Map(rowElements.flatMap((row) => elements(row, "p").map((p) => [p, row])));
    const paragraphsOf = new Map<Element, Paragraph[]>(rowElements.map((row) => [row, []]));
    const headingOf = new Map<Element, string>();
    const outsideRows: Content[] = [];
    let heading = "";
    for (const paragraph of readParagraphs(body, this.styles)) {
      const row = rowOf.get(paragraph.elements[0]!);
      if (row) {
        paragraphsOf.get(row)!.push(paragraph);
        headingOf.set(row, heading);
        continue;
      }
      let lines = paragraph.text.split("\n");
      if (isHeading(paragraph)) ({ heading, lines } = this.readHeading(paragraph.text));
      lines.push(...paragraph.elements.flatMap((p) => this.detachedLines(p)));
      const content = { heading, otherText: lines.map((line) => line.trim()).filter(hasWords), ...this.readPictures(paragraph.elements) };
      if (content.otherText.length + content.screenshots.length + content.linkedPictures.length > 0) outsideRows.push(content);
    }
    const rows = rowElements.map((row) => this.readRow(row, paragraphsOf.get(row)!, headingOf.get(row) ?? heading));
    return { rows: findCopies(rows), outsideRows };
  }

  /** Tells the tool's heading from what people put on the same line. A heading that someone changed is reported too. */
  private readHeading(text: string): { heading: string; lines: string[] } {
    const words = oneLine(text.replaceAll("[image]", " "));
    for (const heading of this.headings) {
      const start = words.indexOf(oneLine(heading));
      const [before, after] = [words.slice(0, start), words.slice(start + oneLine(heading).length)];
      if (start >= 0 && !/^\d/.test(after)) return { heading, lines: [before, after] };
    }
    return { heading: words, lines: [words] };
  }

  private readRow(row: Element, paragraphs: Paragraph[], heading: string) {
    const { markers, originals } = readMarkers(row);
    const signOffRows = this.readSignOffs(row);
    const inSignOff = new Set([...signOffRows.keys()].flatMap((line) => elements(line, "p")));
    const cellOf = new Map(outermost(row, "tc").flatMap((cell) => elements(cell, "p").map((p) => [p, cell])));

    const toolLines = markers.flatMap((ids) => this.toolLines(ids));
    const { customFields } = this.record.settings;
    const fields = new Map<string, string[]>([...customFields, NOTES].map((name) => [name, []]));
    const notSeen = new Set(fields.keys());
    const otherText: string[] = [];
    let field: string[] | undefined;
    let cell: Element | undefined;
    const readLine = (line: string) => {
      const name = [...notSeen].find((one) => line.startsWith(one) && /^(\s{2}|\s*$)/.test(line.slice(one.length)));
      if (name !== undefined) {
        notSeen.delete(name);
        field = fields.get(name)!;
        return field.push(line.slice(name.length).trim());
      }
      if (field) return field.push(line.trimEnd());
      const known = toolLines.indexOf(oneLine(line));
      if (known >= 0) toolLines.splice(known, 1);
      else if (hasWords(line) && !ALL_PROMPTS.includes(oneLine(line))) otherText.push(line.trim());
    };
    for (const { text, elements } of paragraphs) {
      const p = elements[0]!;
      if (inSignOff.has(p)) continue;
      if (cellOf.get(p) !== cell) field = undefined; // A field ends with its cell.
      cell = cellOf.get(p);
      text.replace(NO_PROOF, "").split("\n").forEach(readLine);
    }
    otherText.push(...this.detachedLines(row));

    const textOf = (name: string) => fields.get(name)!.join("\n").trim();
    return {
      originals,
      content: {
        heading,
        markers,
        signOffs: [...signOffRows.values()].flatMap((signOff) => signOff ?? []),
        customFields: customFields.map((name) => ({ name, text: textOf(name) })),
        notes: textOf(NOTES),
        otherText,
        ...this.readPictures([row]),
      },
    };
  }

  /** The lines the tool wrote in a source's row. */
  private toolLines({ footnoteId, sourceId }: SourceIds): string[] {
    const footnote = this.record.footnotes.find(({ id }) => id === footnoteId);
    const index = footnote?.sources.findIndex(({ id }) => id === sourceId) ?? -1;
    if (!footnote || index < 0) return [];
    return toolFields(footnote, footnote.sources, index, this.record.settings.showFullSentence).flatMap(plainLines).map(oneLine);
  }

  /** The lines of a row's sign-off table. The line with the names of the columns has no sign-off. */
  private readSignOffs(row: Element): Map<Element, SignOff | undefined> {
    const found = new Map<Element, SignOff | undefined>();
    for (const line of visible(row).filter((el) => isW(el, "tr"))) {
      const cells = outermost(line, "tc");
      const [round, job, name, date] = cells.map((cell) => this.cellText(cell));
      if (cells.length !== SIGN_OFF_HEADER.length) continue;
      if ([round, job, name, date].join() === SIGN_OFF_HEADER.join()) found.set(line, undefined);
      if (!/^(CC|QC)$/i.test(job!)) continue;
      const storedDate = visible(cells[3]!).flatMap((el) => (isW(el, "date") ? (attr(el, "fullDate") ?? "") : [])).find(Boolean);
      found.set(line, {
        round: round!,
        job: job!.toUpperCase() as Job,
        name: name!,
        date: date!,
        // Word can keep the date of a sign-off that someone cleared.
        ...(date && storedDate && { storedDate: storedDate.slice(0, 10) }),
      });
    }
    return found;
  }

  private cellText(cell: Element): string {
    const text = readParagraphs(cell, this.styles).map((paragraph) => paragraph.text).join(" ");
    return oneLine(ALL_PROMPTS.reduce((left, prompt) => left.replace(prompt, ""), oneLine(text)));
  }

  /** What paragraphs leave out: words in text boxes and footnotes, and that something is drawn, such as an arrow. */
  private detachedLines(root: Element): string[] {
    const linesIn = (el: Element | undefined) =>
      el ? readParagraphs(el, this.styles).flatMap(({ text }) => text.split("\n")).map((line) => line.trim()).filter(hasWords) : [];
    return visible(root).flatMap((el) => {
      if (el.localName === "txbxContent") return linesIn(el);
      if (isW(el, "footnoteReference") || isW(el, "endnoteReference")) {
        return linesIn(this.footnotes.get(`${el.localName} ${attr(el, "id")}`));
      }
      const isDrawing = isW(el, "drawing") || isW(el, "pict");
      return isDrawing && !visible(el).some((part) => ["blip", "imagedata", "txbxContent"].includes(part.localName!)) ? ["[drawing]"] : [];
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

const isHeading = ({ text, elements }: Paragraph) =>
  /FN \d/.test(text) && valOf(findW(elements.at(-1), "pPr"), "pStyle") === "Heading2";

/** Everything under an element that a reader would see, in order. */
function visible(root: Element): Element[] {
  return childElements(root).flatMap((el) => (isGone(el) ? [] : [el, ...visible(el)]));
}

/** The elements with this name that aren't inside another one. */
function outermost(root: Element, name: string): Element[] {
  return childElements(root).flatMap((el) => (isGone(el) ? [] : isW(el, name) ? [el] : outermost(el, name)));
}

/** Finds a row's sources, and which of them still have their bookmark, which copies never do. */
function readMarkers(row: Element): { markers: SourceIds[]; originals: Set<string> } {
  const markers = new Map<string, SourceIds>();
  const originals = new Set<string>();
  for (const el of visible(row)) {
    const isBookmark = isW(el, "bookmarkStart");
    const ids = readMarkerName(isBookmark ? attr(el, "name") : isW(el, "sdtPr") ? valOf(el, "tag") : null);
    if (!ids) continue;
    markers.set(ids.sourceId, ids);
    if (isBookmark) originals.add(ids.sourceId);
  }
  return { markers: [...markers.values()], originals };
}

/** Works out which rows are copies, now that every row is known. */
function findCopies(rows: { originals: Set<string>; content: Omit<SubDocRow, "markers"> & { markers: SourceIds[] } }[]): SubDocRow[] {
  const count = new Map<string, number>();
  for (const { sourceId } of rows.flatMap(({ content }) => content.markers)) count.set(sourceId, (count.get(sourceId) ?? 0) + 1);
  return rows.map(({ originals, content }) => ({
    ...content,
    markers: content.markers.map((ids) => ({ ...ids, isCopy: !originals.has(ids.sourceId) && count.get(ids.sourceId)! > 1 })),
  }));
}

/** The ID of the link to a picture's file. Older pictures and embedded objects are stored as "imagedata". */
function readPictureLink(el: Element): string | undefined {
  const names = el.localName === "blip" ? ["embed", "link"] : el.localName === "imagedata" ? ["id"] : [];
  const links = Array.from(el.attributes).filter((one) => one.namespaceURI?.endsWith("/relationships"));
  return names.map((name) => links.find((one) => one.localName === name)?.value).find(Boolean);
}
