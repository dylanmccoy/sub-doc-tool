import type { Document, Element } from "@xmldom/xmldom";
import { cutWords, isBlank, wordsOf } from "./edit-paragraph";
import { NAME_STYLE, PROOF_PROMPTS } from "./entry-fields";
import type { RowContent } from "./entry";
import { readMarks } from "./marks";
import { fieldStart, type StoredRow } from "./sub-doc-reader";
import { attr, childElements, elements, findW, isW, valOf, W } from "./word-file";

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
    marks: [...roles].flatMap(([p, { toolLine: line }]) => (line && wordsOf(p) === line.text ? readMarks(p, line.field, line.content, line.nameLength, line.start) : [])),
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
      if (!isBlank(copy)) place.push(copy);
    } else if (missingLines.length > 0 && isW(copy, "p") && startsWithName(copy)) place.push(...takeEdit(copy, missingLines, round));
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
    if (prompt || (content.rightSide.length === 0 && !isElsewhere)) content.prompt = prompt ?? PROOF_PROMPTS[0];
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

/**
 * What someone added to a line of the tool's. Words at its start or end are kept alone. When the change is inside it, they
 * would mean nothing alone, so the whole line is kept.
 */
function takeEdit(copy: Element, toolLines: StoredRow["missingLines"], round: number): Element[] {
  const words = wordsOf(copy);
  if (toolLines.some((line) => isPartOf(words, line.text))) {
    cutWords(copy, 0, words.length);
    return isBlank(copy) ? [] : [copy];
  }
  const line = toolLines.find(({ text }) => words.startsWith(text) || words.endsWith(text));
  if (!line) return [explain(copy, `Someone changed this line in round ${round}: `)];
  const [from, to] = words.startsWith(line.text) ? [0, line.text.length] : [words.length - line.text.length, words.length];
  cutWords(copy, from, to);
  const left = wordsOf(copy);
  cutWords(copy, 0, left.length - left.trimStart().length);
  // It can mean nothing without the line it was on, such as "(check the year)".
  return [explain(copy, `Someone added this to the ${line.field} in round ${round}: `)];
}

/** Whether a text is what is left of a line after some words in one place were deleted. */
function isPartOf(text: string, line: string): boolean {
  let start = 0;
  while (start < text.length && text[start] === line[start]) start++;
  return line.endsWith(text.slice(start));
}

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
