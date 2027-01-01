import { DOMParser, type Document, type Element } from "@xmldom/xmldom";
import { ENTRY_BOOKMARK, INDEX } from "./bookmarks";
import { cutWords, explain, isBlank, offsetOf, wordsOf } from "./edit-paragraph";
import { EditedLines } from "./edited-lines";
import { CHECK_PROOF, NO_PROOF, OLD_PROMPTS, PROOF_PROMPTS } from "./entry-fields";
import type { RowContent } from "./entry";
import { run } from "./markup";
import { readCommentedWords } from "./sub-doc-comments";
import { fieldStart, type StoredRow } from "./sub-doc-reader";
import { cellsIn, closest, isEmpty } from "./nested-rows";
import { notCountedIn } from "./sign-offs";
import { attr, childElements, elements, findW, isW, RELATIONSHIPS, W } from "./word-file";
import { cutsWord } from "./words";

/** Things that people put in a paragraph besides words. */
const hasObject = (block: Element) => /^(?:drawing|pict|object|AlternateContent|altChunk)$/.test(block.localName!) || elements(block, "*").some((el) => /^(?:drawing|pict|object)$/.test(el.localName!)) || isW(block, "tbl");

/** What the tool wrote above a table that doesn't count. */
const NOT_COUNTED_LINE = new RegExp(`^${notCountedIn("\\d+")}`);

/**
 * Takes what people put in a row, and leaves out what the tool wrote there. It works on copies, so the sub doc stays as it is.
 * It also gives the fields from the draft that someone changed.
 */
export function takeContent(element: Element, stored: StoredRow, round: number, isOwnRow: boolean): { content: RowContent; changedFields: EditedLines["fields"] } {
  const { row, roles, signOffTable, extraTables, oddLines } = stored;
  const edited = new EditedLines(stored, round);
  const cells = childElements(element).flatMap(cellsIn);
  const isLeft = (cell: Element) => elements(cell, "*").some((el) => el === signOffTable || roles.has(el));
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
    marks: edited.marks,
    parts: [],
    comments: stored.comments,
    notCounted: extraTables.map(({ signOffs }) => signOffs),
  };
  let prompt: string | undefined;
  const notAsked = [...OLD_PROMPTS, CHECK_PROOF];
  /** A copy of what is left of a paragraph without the tool's words. */
  const cleaned = (block: Element): Element => {
    const copy = block.cloneNode(true) as Element;
    if (!isW(copy, "p")) return copy;
    // Someone can delete a table that doesn't count, and leave the line above it.
    const below = nextElement(block);
    const [line] = NOT_COUNTED_LINE.exec(wordsOf(copy)) ?? [];
    if (line && !(below && isW(below, "tbl") && below !== signOffTable)) cutWords(copy, 0, line.length);
    for (const words of [...notAsked, ...PROOF_PROMPTS]) {
      const at = wordsOf(copy).indexOf(words);
      if (at < 0) continue;
      if (!notAsked.includes(words)) prompt ??= words;
      if (words === CHECK_PROOF) content.mustCheckProof = true;
      cutWords(copy, at, at + words.length);
    }
    return copy;
  };

  /** Says above a table of sign-offs that someone pasted in the row that they don't count. */
  const notCounted = (): Element => explain(element.ownerDocument!.createElementNS(W, "w:p"), notCountedIn(round));
  const labeled = (block: Element, copy: Element): Element[] => {
    const isExtra = extraTables.some(({ table, isNew }) => isNew && (table === block || elements(block, "tbl").includes(table)));
    return isExtra ? [notCounted(), copy] : [copy];
  };

  let place = content.aboveSignOffs;
  /** The links that were on words of the tool's, which are gone from what is left of the paragraph. */
  const takeLinks = (block: Element, left: Element[], field = "text"): Element[] => {
    const kept = left.flatMap(peoplesLinks).map((link) => attr(link, "anchor") ?? link.getAttributeNS(RELATIONSHIPS, "id"));
    const links = peoplesLinks(block).filter((link) => !kept.includes(attr(link, "anchor") ?? link.getAttributeNS(RELATIONSHIPS, "id")));
    return links.map((link) => {
      const paragraph = block.ownerDocument!.createElementNS(W, "w:p");
      paragraph.appendChild(link.cloneNode(true));
      return explain(paragraph, `Someone added this link to the ${field} in round ${round}: `);
    });
  };
  /** A comment on words of the tool's goes with those, and not with what is left of the paragraph. */
  const takeComments = (block: Element, left: Element[]): void => {
    const [before, after] = [readCommentedWords(block), left.map((one) => readCommentedWords(one))];
    for (const [id, words] of before) {
      const known = content.comments.find((one) => one.id === id);
      if (!known || !words || after.some((one) => one.get(id))) continue;
      for (const copy of left) for (const el of ["commentRangeStart", "commentRangeEnd", "commentReference"].flatMap((name) => elements(copy, name))) if (attr(el, "id") === id) el.parentNode!.removeChild(el);
      const start = elements(block, "commentRangeStart").find((el) => attr(el, "id") === id);
      const place = edited.placeOf(block, start ? offsetOf(start, block) : 0);
      if (known.on || !place) continue;
      const { ids, field, content: text } = place.line;
      content.comments = content.comments.map((one) => (one === known ? { id, on: { sourceId: ids.sourceId, field, start: place.start, words, isPart: !start, isInWord: cutsWord(text.text, place.start, words.length) } } : one));
    }
  };
  for (const block of left.flatMap(blocksIn)) {
    if (signOffTable && (block === signOffTable || elements(block, "tbl").includes(signOffTable))) {
      if (place === content.aboveSignOffs) place = content.belowSignOffs;
      place.push(...around(block, signOffTable, extraTables.filter(({ isNew }) => isNew).map(({ table }) => table), notCounted), ...pasteInSignOffs(signOffTable, oddLines).flatMap((pasted) => labeled(pasted, withoutWords(pasted))));
      continue;
    }
    const role = roles.get(block);
    const copy = cleaned(block);
    if (role?.field !== undefined) {
      cutWords(copy, 0, fieldStart(wordsOf(copy), role.field));
      content.fields.set(role.field, (place = [copy]));
    } else if (role) {
      cutWords(copy, 0, wordsOf(copy).length);
      takeComments(block, [copy]);
      if (!isBlank(copy)) place.push(copy);
      place.push(...takeLinks(block, [copy], role.toolLine?.field));
    } else if (isW(copy, "p")) {
      const left = edited.take(block, copy);
      takeComments(block, left);
      const field = edited.fieldOf(block);
      place.push(...left, ...(field ? takeLinks(block, left, field) : []));
    } else place.push(...labeled(block, copy));
  }
  const { parts, otherLines } = edited.parts();
  // The previous fields expire. Keep people's own marks as notes on the exact words they saw,
  // without putting them on different text under the same label next round.
  content.marks = edited.marks.filter(({ field, words, format }) => {
    if (field !== "Previous ATL" && field !== "Previous BTL") return true;
    const note = run(`Someone marked this in the ${field} in round ${round}: `, {}) + run(words, format);
    content.aboveSignOffs.push(new DOMParser().parseFromString(`<w:p xmlns:w="${W}">${note}</w:p>`, "text/xml").documentElement!);
    return false;
  });
  content.parts = parts;
  content.aboveSignOffs.unshift(...otherLines);

  const sides = right.map((cell) => blocksIn(cell).flatMap((block) => labeled(block, cleaned(block)))).filter((blocks) => !blocks.every(isBlank));
  content.rightSide = sides.length > 1 ? [sideBySide(element.ownerDocument!, sides)] : (sides[0] ?? []);
  content.aboveSignOffs = trimBlanks(content.aboveSignOffs);
  content.belowSignOffs = trimBlanks(content.belowSignOffs);
  content.rightSide = trimBlanks(content.rightSide);
  for (const [name, blocks] of content.fields) {
    // Word can leave a live field without any visible result until it refreshes.
    const last = blocks.map((block) => !isBlank(block) || elements(block, "fldSimple").length > 0 || elements(block, "fldChar").length > 0).lastIndexOf(true);
    content.fields.set(name, blocks.slice(0, last + 1));
  }

  // Someone who typed beside the prompt left it there. When it is gone, a screenshot can still be somewhere else in the row.
  content.hasObjectOnLeft = [...content.aboveSignOffs, ...oddLines, ...content.belowSignOffs, ...[...content.fields.values()].flat()].some(hasObject);
  if (!content.rightSide.some(hasObject)) {
    content.prompt = prompt ?? (isOwnRow && content.rightSide.length === 0 && !content.hasObjectOnLeft ? NO_PROOF : undefined);
  }
  return { content, changedFields: edited.fields };
}

function widthsOf(cells: Element[]): [number, number] | undefined {
  const [left, right] = cells.map((cell) => {
    const width = findW(findW(cell, "tcPr"), "tcW");
    return width && attr(width, "type") === "dxa" ? Number(attr(width, "w")) : NaN;
  }) as [number, number];
  return left > 0 && right > 0 ? [left, right] : undefined;
}

export const blocksIn = (cell: Element) => childElements(cell).filter((el) => !isW(el, "tcPr"));

export function trimBlanks(blocks: Element[]): Element[] {
  const first = blocks.findIndex((block) => !isBlank(block));
  return first < 0 ? [] : blocks.slice(first, blocks.map(isBlank).lastIndexOf(false) + 1);
}

const nextElement = (el: Element): Element | undefined => {
  const siblings = childElements(el.parentNode as Element);
  return siblings[siblings.indexOf(el) + 1];
};

/** Pictures, tables and other things that people put in a sign-off. */
function pasteInSignOffs(table: Element, oddLines: Element[]): Element[] {
  const odd = new Set(oddLines.flatMap((line) => elements(line, "*")));
  const tables = elements(table, "tbl").filter((one) => !closest(one, "p"));
  const isInTable = (el: Element) => tables.some((one) => elements(one, "*").includes(el));
  return elements(table, "*").filter((el) => (tables.includes(el) || (isW(el, "p") && hasObject(el))) && !odd.has(el) && !isInTable(el));
}

/** The words of a sign-off are read, not copied. */
function withoutWords(pasted: Element): Element {
  const copy = pasted.cloneNode(true) as Element;
  if (isW(copy, "p")) cutWords(copy, 0, wordsOf(copy).length);
  return copy;
}

/** What is in something that people put around a row's sign-offs, such as a table with a remark. Other sign-offs in it get a line above them. */
function around(block: Element, signOffTable: Element, extraTables: Element[], notCounted: () => Element): Element[] {
  if (block === signOffTable) return [];
  const copy = block.cloneNode(true) as Element;
  const [tables, copies] = [elements(block, "tbl"), elements(copy, "tbl")];
  const inside = copies[tables.indexOf(signOffTable)]!;
  for (const [i, table] of tables.entries()) {
    const isInAnother = [signOffTable, ...extraTables].some((other) => other !== table && elements(other, "tbl").includes(table));
    if (extraTables.includes(table) && !isInAnother) copies[i]!.parentNode!.insertBefore(notCounted(), copies[i]!);
  }
  const parent = inside.parentNode as Element;
  parent.replaceChild(copy.ownerDocument!.createElementNS(W, "w:p"), inside);
  return isEmpty(copy) ? [] : [copy];
}

/** The tool's own links go to the index and the entries. */
export function isToolLink(link: Element): boolean {
  const anchor = attr(link, "anchor") ?? "";
  return anchor === INDEX || ENTRY_BOOKMARK.test(anchor);
}

/** The links that people put on the tool's words. */
const peoplesLinks = (paragraph: Element) => elements(paragraph, "hyperlink").filter((link) => !isToolLink(link));

/** What fits in the right side of a row, unless someone changed its width. Word counts 1440 to the inch. */
const RIGHT_SIDE_WIDTH = 11700;

/** Keeps things next to each other that people put in several cells. */
function sideBySide(document: Document, cells: Element[][]): Element {
  const make = (name: string, settings: Record<string, string> = {}, children: Element[] = []) => {
    const el = document.createElementNS(W, `w:${name}`);
    for (const [key, value] of Object.entries(settings)) el.setAttributeNS(W, `w:${key}`, value);
    children.forEach((child) => el.appendChild(child));
    return el;
  };
  const width = String(Math.floor(RIGHT_SIDE_WIDTH / cells.length));
  const row = make("tr", {}, cells.map((blocks) => make("tc", {}, [make("tcPr", {}, [make("tcW", { w: width, type: "dxa" })]), ...blocks, ...(isW(blocks.at(-1)!, "p") ? [] : [make("p")])])));
  return make("tbl", {}, [make("tblPr", {}, [make("tblW", { w: "0", type: "auto" })]), make("tblGrid", {}, cells.map(() => make("gridCol", { w: width }))), row]);
}
