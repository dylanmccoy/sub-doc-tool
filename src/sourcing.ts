import type { Document, Element } from "@xmldom/xmldom";
import { ENTRY_BOOKMARK, INDEX } from "./bookmarks";
import { cutWords, isBlank, wordsOf } from "./edit-paragraph";
import { NAME_STYLE, NO_PROOF, PROOF_PROMPTS } from "./entry-fields";
import type { PartOfBtl, RowContent } from "./entry";
import { readMarks } from "./marks";
import { fieldStart, type StoredRow, type ToolLine } from "./sub-doc-reader";
import { attr, childElements, elements, findW, isW, RELATIONSHIPS, valOf, W } from "./word-file";

/** Things that people put in a paragraph besides words. */
const hasObject = (block: Element) => /^(?:drawing|pict|object|AlternateContent|altChunk)$/.test(block.localName!) || elements(block, "*").some((el) => /^(?:drawing|pict|object)$/.test(el.localName!)) || isW(block, "tbl");

/** Takes what people put in a row, and leaves out what the tool wrote there. It works on copies, so the sub doc stays as it is. */
export function takeContent(element: Element, { row, roles, signOffTables, oddLines, missingLines }: StoredRow, round: number): RowContent {
  const cells = childElements(element).flatMap(cellsIn);
  const isLeft = (cell: Element) => elements(cell, "*").some((el) => signOffTables.includes(el) || roles.has(el));
  const leftCount = Math.max(cells.map(isLeft).lastIndexOf(true), 0) + 1;
  const [left, right] = [cells.slice(0, leftCount), cells.slice(leftCount)];

  const content: RowContent = {
    aboveSignOffs: [],
    oddLines,
    belowSignOffs: [],
    fields: new Map(),
    rightSide: [],
    backgrounds: [left[0], right[0]].map((cell) => findW(findW(cell, "tcPr"), "shd")),
    screenshots: row.screenshots.map(({ fingerprint }) => fingerprint),
    widths: cells.length === 2 ? widthsOf(cells) : undefined,
    marks: [],
  };
  let prompt: string | undefined;
  /** A copy of what is left of a paragraph without the tool's words. */
  const cleaned = (block: Element): Element => {
    const copy = block.cloneNode(true) as Element;
    if (!isW(copy, "p")) return copy;
    for (const words of PROOF_PROMPTS) {
      const at = wordsOf(copy).indexOf(words);
      if (at < 0) continue;
      prompt ??= words;
      cutWords(copy, at, at + words.length);
    }
    return copy;
  };

  let place = content.aboveSignOffs;
  const addMarks = (block: Element, line: ToolLine, at: number, start = line.start) => content.marks.push(...readMarks(block, line, at + line.nameLength, start));
  /**
   * What someone added to a line of the tool's. Words before or after it are kept alone. When the change is inside it, they
   * would mean nothing alone, so the whole line is kept.
   */
  const takeEdit = (block: Element, copy: Element): Element[] => {
    const added = `Someone added this to the`;
    let field: string | undefined;
    for (let found = findLine(wordsOf(copy), missingLines); found; found = findLine(wordsOf(copy), missingLines)) {
      addMarks(block, found.line, wordsOf(block).indexOf(found.line.text));
      cutWords(copy, found.at, found.at + found.line.text.length);
      field ??= found.line.field;
    }
    const words = wordsOf(copy);
    if (field) {
      cutWords(copy, words.trimEnd().length, words.length);
      cutWords(copy, 0, words.length - words.trimStart().length);
      // It can mean nothing without the line it was on, such as "(check the year)".
      return isBlank(copy) ? [] : [words.trim() ? explain(copy, `${added} ${field} in round ${round}: `) : copy];
    }
    if (!startsWithName(block)) return [copy];
    const isEmptied = missingLines.some(({ text, nameLength }) => nameLength > 0 && text.slice(0, nameLength).trim() === words.trim());
    const found = findPart(words, missingLines);
    if (isEmptied || found) cutWords(copy, 0, words.length);
    else return [explain(copy, `Someone changed this line in round ${round}: `)];
    if (found) {
      content.part = { ...found.part, line: explain(block.cloneNode(true) as Element, `Someone changed this line in round ${round}: `) };
      addMarks(block, found.line, 0, found.part.start);
    }
    return isBlank(copy) ? [] : [copy];
  };
  /** The links that were on words of the tool's, which are gone from what is left of the paragraph. */
  const takeLinks = (block: Element, left: Element[], field: string): Element[] => {
    const kept = left.flatMap(peoplesLinks).map((link) => attr(link, "anchor") ?? link.getAttributeNS(RELATIONSHIPS, "id"));
    const links = peoplesLinks(block).filter((link) => !kept.includes(attr(link, "anchor") ?? link.getAttributeNS(RELATIONSHIPS, "id")));
    return links.map((link) => {
      const paragraph = block.ownerDocument!.createElementNS(W, "w:p");
      paragraph.appendChild(link.cloneNode(true));
      return explain(paragraph, `Someone added this link to the ${field} in round ${round}: `);
    });
  };
  for (const block of left.flatMap(blocksIn)) {
    if (signOffTables.includes(block) || elements(block, "tbl").some((table) => signOffTables.includes(table))) {
      if (place === content.aboveSignOffs) place = content.belowSignOffs;
      place.push(...pasteInSignOffs(block, oddLines));
      continue;
    }
    const role = roles.get(block);
    const copy = cleaned(block);
    if (role?.field !== undefined) {
      cutWords(copy, 0, fieldStart(wordsOf(copy), role.field));
      content.fields.set(role.field, (place = [copy]));
    } else if (role) {
      cutWords(copy, 0, wordsOf(copy).length);
      const { toolLine: line } = role;
      if (line && wordsOf(block) === line.text) addMarks(block, line, 0);
      if (!isBlank(copy)) place.push(copy);
      place.push(...takeLinks(block, [copy], line?.field ?? "text"));
    } else if (missingLines.length > 0 && isW(copy, "p")) {
      const left = takeEdit(block, copy);
      const line = missingLines.find(({ text, nameLength }) => nameLength > 0 && wordsOf(block).includes(text.slice(0, nameLength).trimEnd()));
      place.push(...left, ...(line ? takeLinks(block, left, line.field) : []));
    }
    else place.push(copy);
  }

  const sides = right.map((cell) => blocksIn(cell).map(cleaned)).filter((blocks) => !blocks.every(isBlank));
  content.rightSide = sides.length > 1 ? [sideBySide(element.ownerDocument!, sides)] : (sides[0] ?? []);
  content.aboveSignOffs = trimBlanks(content.aboveSignOffs);
  content.belowSignOffs = trimBlanks(content.belowSignOffs);
  content.rightSide = trimBlanks(content.rightSide);
  for (const [name, blocks] of content.fields) {
    const last = blocks.map(isBlank).lastIndexOf(false);
    content.fields.set(name, blocks.slice(0, last + 1));
  }

  // Someone who typed beside the prompt left it there. When it is gone, a screenshot can still be somewhere else in the row.
  if (!content.rightSide.some(hasObject)) {
    const isElsewhere = [...content.aboveSignOffs, ...content.belowSignOffs, ...[...content.fields.values()].flat()].some(hasObject);
    if (prompt || (content.rightSide.length === 0 && !isElsewhere)) content.prompt = prompt ?? NO_PROOF;
  }
  return content;
}

function widthsOf(cells: Element[]): [number, number] | undefined {
  const [left, right] = cells.map((cell) => {
    const width = findW(findW(cell, "tcPr"), "tcW");
    return width && attr(width, "type") === "dxa" ? Number(attr(width, "w")) : NaN;
  }) as [number, number];
  return left > 0 && right > 0 ? [left, right] : undefined;
}

const cellsIn = (el: Element): Element[] => (isW(el, "tc") ? [el] : /^(?:sdt|sdtContent|customXml)$/.test(el.localName!) ? childElements(el).flatMap(cellsIn) : []);
const blocksIn = (cell: Element) => childElements(cell).filter((el) => !isW(el, "tcPr"));

export function trimBlanks(blocks: Element[]): Element[] {
  const first = blocks.findIndex((block) => !isBlank(block));
  return first < 0 ? [] : blocks.slice(first, blocks.map(isBlank).lastIndexOf(false) + 1);
}

/** Pictures and other things that people put in a sign-off. Its words are read, not copied. */
const pasteInSignOffs = (table: Element, oddLines: Element[]): Element[] =>
  elements(table, "p")
    .filter((p) => hasObject(p) && !oddLines.some((line) => elements(line, "p").includes(p)))
    .map((p) => {
      const copy = p.cloneNode(true) as Element;
      cutWords(copy, 0, wordsOf(copy).length);
      return copy;
    });

const startsWithName = (p: Element) => valOf(findW(elements(p, "r").find((run) => run.textContent), "rPr"), "rStyle") === NAME_STYLE;

/** A line with the words of a tool's line in it, and where those start. "Tar 10" isn't in "Tar 100". */
function findLine(words: string, lines: ToolLine[]): { line: ToolLine; at: number } | undefined {
  const isCut = (at: number) => /^\w\w$/.test(words.slice(at - 1, at + 1));
  for (const line of lines) {
    // Without the name of its field, a line can be as short as a word.
    const at = line.nameLength > 0 ? words.indexOf(line.text) : -1;
    if (at >= 0 && !isCut(at) && !isCut(at + line.text.length)) return { line, at };
  }
  return undefined;
}

/** What someone left of the part of the BTL, such as when they split its row. The words they left are whole and together. */
function findPart(words: string, lines: ToolLine[]): { line: ToolLine; part: PartOfBtl } | undefined {
  for (const line of lines.filter(({ field, nameLength, content }) => field === "BTL part" && nameLength > 0 && !content.text.includes("\n"))) {
    const name = line.text.slice(0, line.nameLength).trimEnd();
    if (!words.startsWith(name)) continue;
    const left = words.slice(name.length).trim();
    const { text } = line.content;
    const start = text.indexOf(left);
    const isCut = (at: number) => /^\w\w$/.test(text.slice(at - 1, at + 1));
    if (/\w/.test(left) && start >= 0 && !isCut(start) && !isCut(start + left.length)) return { line, part: { sourceId: line.ids.sourceId, start, words: left } };
  }
  return undefined;
}

/** The links that people put on the tool's words. The tool's own go to the index and the entries. */
const peoplesLinks = (paragraph: Element) =>
  elements(paragraph, "hyperlink").filter((link) => {
    const anchor = attr(link, "anchor");
    return !anchor || (anchor !== INDEX && !ENTRY_BOOKMARK.test(anchor));
  });

/** Puts words in italics at the start of a paragraph. */
export function explain(paragraph: Element, words: string): Element {
  const make = (name: string, ...children: Element[]) => {
    const el = paragraph.ownerDocument!.createElementNS(W, `w:${name}`);
    children.forEach((child) => el.appendChild(child));
    return el;
  };
  const text = make("t");
  text.textContent = words;
  text.setAttribute("xml:space", "preserve");
  const settings = findW(paragraph, "pPr");
  paragraph.insertBefore(make("r", make("rPr", make("i")), text), settings ? settings.nextSibling : paragraph.firstChild);
  return paragraph;
}

/** Keeps things next to each other that people put in several cells. */
function sideBySide(document: Document, cells: Element[][]): Element {
  const make = (name: string, settings: Record<string, string> = {}, children: Element[] = []) => {
    const el = document.createElementNS(W, `w:${name}`);
    for (const [key, value] of Object.entries(settings)) el.setAttributeNS(W, `w:${key}`, value);
    children.forEach((child) => el.appendChild(child));
    return el;
  };
  const width = String(Math.floor(11700 / cells.length));
  const row = make("tr", {}, cells.map((blocks) => make("tc", {}, [make("tcPr", {}, [make("tcW", { w: width, type: "dxa" })]), ...blocks, ...(isW(blocks.at(-1)!, "p") ? [] : [make("p")])])));
  return make("tbl", {}, [make("tblPr", {}, [make("tblW", { w: "0", type: "auto" })]), make("tblGrid", {}, cells.map(() => make("gridCol", { w: width }))), row]);
}
