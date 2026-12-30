/** Reads a sub doc the way a person sees it in Word, without using any of the tool's own code. */
import { DOMParser, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

export interface SeenSignOff {
  round: string;
  job: string;
  /** A prompt that typing replaces is in square brackets, such as "[pick a date]". */
  who: string;
  date: string;
}

/** What a sign-off shows when nobody is assigned. */
export const NOBODY = "[Unassigned: type a name]";

/** One row of an entry. */
export interface SeenSource {
  /** The footnote number beside the ATL, such as "FN 4" or "Old FN 4". */
  footnote: string;
  /** The lines of each field on the left side, by its name, in order. "FN 4 ATL" is under "ATL". */
  fields: Record<string, string[]>;
  signOffs: SeenSignOff[];
  /** The lines on the right side. */
  proof: string[];
}

export interface SeenEntry {
  /** Without its link back to the index. */
  heading: string;
  /** The title of the section it is in, if it isn't with the footnotes of the draft. */
  section?: string;
  /** The link in the heading, such as "[Back to index → Index]". */
  headingLink: string;
  /** The background color of the heading, if it has one. */
  headingColor: string | null;
  /** Word shows it in the navigation pane. */
  inNavigation: boolean;
  startsNewPage: boolean;
  sources: SeenSource[];
  /** The fields of the first source. */
  fields: Record<string, string[]>;
  /** What people put between the heading and the rows, and below them. */
  above: string[];
  below: string[];
}

const all = (node: Document | Element, name: string) => Array.from(node.getElementsByTagNameNS(W, name));
const children = (node: Element, name: string) =>
  Array.from(node.childNodes).filter((child): child is Element => child.nodeType === 1 && child.localName === name);
const val = (el?: Element) => el?.getAttributeNS(W, "val") ?? null;

const formatName = (el: Element) => (val(el) === null ? el.localName! : `${el.localName}=${val(el)}`);
/** The name of a character style isn't formatting that came from the draft. */
const formatNames = (run: Element) =>
  Array.from(all(run, "rPr")[0]?.childNodes ?? [], (node) => node as Element).filter((el) => el.localName !== "rStyle").map(formatName);
const plainText = (node: Element) => all(node, "t").map((el) => el.textContent ?? "").join("");
const styleOf = (el: Element, kind: "pStyle" | "rStyle") => val(all(el, kind)[0]);

const part = (subDoc: Uint8Array, name: string) =>
  new DOMParser().parseFromString(strFromU8(unzipSync(subDoc)[name]!), "text/xml");

interface Show {
  /** Formatted words look like "{i:See} {b smallCaps:Ledger}", in Word's own names. */
  showFormatting?: boolean;
  /** Links look like "[note 3 → FN 3]", with the paragraph they go to. */
  showLinks?: boolean;
  /** People can put anything between entries, or in a row without any field. The tool itself never does. */
  hasSourcing?: boolean;
}

function seenText(runs: Element[], { showFormatting, showLinks }: Show): string {
  const seen = (run: Element) => {
    const format = showFormatting ? formatNames(run) : [];
    return format.length > 0 ? `{${format.join(" ")}:${plainText(run)}}` : plainText(run);
  };
  const linkOf = (run?: Element) => (showLinks && isLink(run?.parentNode) ? (run!.parentNode as Element) : undefined);
  return runs
    .map((run, i) => {
      const link = linkOf(run);
      const opens = link && link !== linkOf(runs[i - 1]);
      const closes = link && link !== linkOf(runs[i + 1]);
      return `${opens ? "[" : ""}${seen(run)}${closes ? ` → ${destination(link)}]` : ""}`;
    })
    .join("");
}

const isLink = (node?: unknown) => (node as Element | null | undefined)?.localName === "hyperlink";
const withoutLinks = (par: Element) => all(par, "r").filter((run) => !isLink(run.parentNode));

/** Finding the bookmarks takes long, so it happens once for each document. */
const bookmarksIn = new WeakMap<Document, Element[]>();

/** The text of the paragraph a link goes to. */
function destination(link: Element): string {
  const document = link.ownerDocument!;
  if (!bookmarksIn.has(document)) bookmarksIn.set(document, all(document, "bookmarkStart"));
  const anchor = link.getAttributeNS(W, "anchor")?.toLowerCase();
  // Word takes a name with other capitals as the same one, and goes to the first.
  const targets = bookmarksIn.get(document)!.filter((el) => el.getAttributeNS(W, "name")!.toLowerCase() === anchor);
  if (targets.length !== 1) throw new Error(`${targets.length} bookmarks are named ${anchor}`);
  return withoutLinks(targets[0]!.parentNode as Element).map(plainText).join("").trimEnd();
}

/** The text of a sign-off's cell, with the prompt of a blank control in brackets. */
const seenCell = (cell: Element) => (all(cell, "showingPlcHdr").length > 0 ? `[${plainText(cell)}]` : plainText(cell));

function readSource(row: Element, show: Show): SeenSource {
  const [left, right, ...more] = children(row, "tc");
  if (!left || !right || more.length > 0) throw new Error("A source's row doesn't have two sides");
  const fields: Record<string, string[]> = {};
  let footnote = "";
  let field: string[] | undefined;
  for (const par of children(left, "p")) {
    const [label, ...runs] = all(par, "r");
    if (label && styleOf(label, "rStyle") === "FieldLabel") {
      const [, number, name = ""] = /^(?:((?:Old )?FN \d+) (?=ATL$))?(.*)$/.exec(plainText(label))!;
      footnote ||= number ?? "";
      if (name in fields) throw new Error(`Two fields named ${name}`);
      // A gap separates the name from the text.
      field = fields[name] = [seenText(runs, show).replace(/^ {2}/, "")];
    } else if (field) field.push(seenText(all(par, "r"), show));
    else if (show.hasSourcing) field = fields[""] = [seenText(all(par, "r"), show)];
    else throw new Error(`Text before the first field: ${plainText(par)}`);
  }
  const isSignOffs = (table: Element) => !show.hasSourcing || plainText(children(table, "tr")[0]!).startsWith("RoundJob");
  const signOffs = children(left, "tbl").filter(isSignOffs).flatMap((table) => {
    const [header, ...rows] = children(table, "tr").map((tr) => children(tr, "tc").map(seenCell));
    if (header?.join() !== "Round,Job,Who,Date done") throw new Error(`Not a sign-off table: ${header?.join()}`);
    return rows.filter((cells) => !show.hasSourcing || cells.length === 4).map(([round, job, who, date]) => ({ round: round!, job: job!, who: who!, date: date! }));
  });
  return { footnote, fields, signOffs, proof: children(right, "p").map((par) => seenText(all(par, "r"), show)) };
}

const blocksOf = (subDoc: Uint8Array) =>
  Array.from(all(part(subDoc, "word/document.xml"), "body")[0]!.childNodes as Iterable<Element>).filter((el) => el.localName !== "sectPr");
const isEntryHeading = (block: Element) => block.localName === "p" && /^(?:Old )?FN \d/.test(plainText(block));

export function readBack(subDoc: Uint8Array, show: Show = {}): SeenEntry[] {
  const styles = new Map(all(part(subDoc, "word/styles.xml"), "style").map((s) => [s.getAttributeNS(W, "styleId"), s]));
  const entries: SeenEntry[] = [];
  const blocks = blocksOf(subDoc);
  let section: string | undefined;
  const first = blocks.findIndex((block) => isEntryHeading(block) || plainText(block) === "Deleted footnotes");
  const isSection = (block: Element) => ["Deleted footnotes", "Unplaced"].includes(plainText(block));
  for (const [i, block] of blocks.slice(first).entries()) {
    const entry = entries.at(-1);
    if (isSection(block)) section = plainText(block);
    // One paragraph below the title says what the section is.
    else if (section && isSection(blocks[first + i - 1]!)) continue;
    else if (section === "Unplaced") continue;
    else if (show.hasSourcing && entry && !isEntryHeading(block) && !(block.localName === "tbl" && entry.sources.length === 0)) (entry.sources.length > 0 ? entry.below : entry.above).push(plainText(block));
    else if (block.localName === "p") {
      const style = styles.get(styleOf(block, "pStyle"));
      if (!style || !val(all(style, "name")[0])?.startsWith("heading")) throw new Error(`Text outside an entry: ${plainText(block)}`);
      const has = (name: string) => all(block, name).length > 0 || all(style, name).length > 0;
      entries.push({
        heading: withoutLinks(block).map(plainText).join("").trimEnd(),
        ...(section && { section }),
        headingLink: seenText(all(block, "r").filter((run) => isLink(run.parentNode)), { showLinks: true }),
        headingColor: all(block, "shd")[0]?.getAttributeNS(W, "fill") ?? null,
        inNavigation: has("outlineLvl"),
        startsNewPage: has("pageBreakBefore"),
        sources: [],
        fields: {},
        above: [],
        below: [],
      });
    } else if (block.localName === "tbl") {
      if (!entry || entry.sources.length > 0) throw new Error("A table that doesn't follow a heading");
      entry.sources = children(block, "tr").map((row) => readSource(row, show));
      entry.fields = entry.sources[0]!.fields;
    }
  }
  return entries;
}

/** Everything before the first entry: its paragraphs as text, and its tables as rows of cells, each with one text per line. */
export function readIndex(subDoc: Uint8Array): (string | string[][][])[] {
  const blocks = blocksOf(subDoc);
  const lines = (el: Element) => children(el, "p").map((par) => seenText(all(par, "r"), { showLinks: true }));
  return blocks
    .slice(0, blocks.findIndex((block) => isEntryHeading(block) || plainText(block) === "Deleted footnotes"))
    .map((block) => (block.localName === "p" ? plainText(block) : children(block, "tr").map((row) => children(row, "tc").map(lines))));
}

/** The rows of the index's table under a heading, without the names of its columns. */
export function readIndexTable(subDoc: Uint8Array, heading: "Needs attention this round" | "All footnotes"): string[][][] {
  const index = readIndex(subDoc);
  const table = index[index.indexOf(heading) + 1];
  if (!index.includes(heading) || !Array.isArray(table)) throw new Error(`No table under ${heading}`);
  return table.slice(1);
}

/** The names in the "Who" column for one job, for each source. */
export const whoDoes = (job: "CC" | "QC", { sources }: SeenEntry) =>
  sources.map(({ signOffs }) => signOffs.filter((signOff) => signOff.job === job).map(({ who }) => who));

export interface SeenTable {
  /** Widths in twentieths of a point, as Word stores them. */
  grid: number[];
  rows: number[][];
  width: number;
  isFixed: boolean;
  /** The rows that appear again at the top of every page the table runs on to. */
  repeatedRows: number[];
  /** A row can start on one page and end on the next. */
  canSplitRows: boolean;
  /** The room there is for it: the page between its margins, or the cell it is in without its padding. */
  room: number;
}

/** The size of every table, including the ones inside others. */
export function readTables(subDoc: Uint8Array): { page: { width: number; height: number }; tables: SeenTable[] } {
  const number = (el: Element | undefined, name: string) => Number(el?.getAttributeNS(W, name) ?? NaN);
  const section = all(part(subDoc, "word/document.xml"), "sectPr")[0]!;
  const [size, margins] = [all(section, "pgSz")[0], all(section, "pgMar")[0]];
  const padding = all(part(subDoc, "word/styles.xml"), "tblCellMar")[0]!;
  const sides = number(all(padding, "left")[0], "w") + number(all(padding, "right")[0], "w");
  const cellWidth = (cell: Element) => number(all(children(cell, "tcPr")[0]!, "tcW")[0], "w");
  const tables = all(part(subDoc, "word/document.xml"), "tbl").map((table) => {
    const properties = children(table, "tblPr")[0]!;
    const outer = table.parentNode as Element;
    const rows = children(table, "tr");
    const has = (row: Element, setting: string) => children(row, "trPr").some((el) => children(el, setting).length > 0);
    return {
      grid: children(children(table, "tblGrid")[0]!, "gridCol").map((column) => number(column, "w")),
      rows: rows.map((row) => children(row, "tc").map(cellWidth)),
      width: number(children(properties, "tblW")[0], "w"),
      repeatedRows: rows.flatMap((row, i) => (has(row, "tblHeader") ? [i] : [])),
      canSplitRows: !rows.every((row) => has(row, "cantSplit")),
      isFixed: children(properties, "tblLayout")[0]?.getAttributeNS(W, "type") === "fixed",
      room: outer.localName === "tc" ? cellWidth(outer) - sides : number(size, "w") - number(margins, "left") - number(margins, "right"),
    };
  });
  return { page: { width: number(size, "w"), height: number(size, "h") }, tables };
}
