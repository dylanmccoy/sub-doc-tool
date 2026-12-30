import type { Document, Element } from "@xmldom/xmldom";
import { ENTRY_BOOKMARK, INDEX } from "./bookmarks";
import { cutWords, explain, isBlank, offsetOf, wordsOf } from "./edit-paragraph";
import { EditedLines } from "./edited-lines";
import { NO_PROOF, OLD_PROMPTS, PROOF_PROMPTS } from "./entry-fields";
import type { RowContent } from "./entry";
import { readCommentedWords } from "./sub-doc-comments";
import { fieldStart, type StoredRow } from "./sub-doc-reader";
import { attr, childElements, elements, findW, isW, RELATIONSHIPS, W } from "./word-file";
import { cutsWord } from "./words";

/** Things that people put in a paragraph besides words. */
const hasObject = (block: Element) => /^(?:drawing|pict|object|AlternateContent|altChunk)$/.test(block.localName!) || elements(block, "*").some((el) => /^(?:drawing|pict|object)$/.test(el.localName!)) || isW(block, "tbl");

/**
 * Takes what people put in a row, and leaves out what the tool wrote there. It works on copies, so the sub doc stays as it is.
 * It also gives the fields from the draft that someone changed.
 */
export function takeContent(element: Element, stored: StoredRow, round: number, isOwnRow: boolean): { content: RowContent; changedFields: EditedLines["fields"] } {
  const { row, roles, signOffTables, oddLines } = stored;
  const edited = new EditedLines(stored, round);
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
    marks: edited.marks,
    parts: [],
    comments: stored.comments,
  };
  let prompt: string | undefined;
  /** A copy of what is left of a paragraph without the tool's words. */
  const cleaned = (block: Element): Element => {
    const copy = block.cloneNode(true) as Element;
    if (!isW(copy, "p")) return copy;
    for (const words of [...OLD_PROMPTS, ...PROOF_PROMPTS]) {
      const at = wordsOf(copy).indexOf(words);
      if (at < 0) continue;
      if (!OLD_PROMPTS.includes(words)) prompt ??= words;
      cutWords(copy, at, at + words.length);
    }
    return copy;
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
      takeComments(block, [copy]);
      if (!isBlank(copy)) place.push(copy);
      place.push(...takeLinks(block, [copy], role.toolLine?.field));
    } else if (isW(copy, "p")) {
      const left = edited.take(block, copy);
      takeComments(block, left);
      const field = edited.fieldOf(block);
      place.push(...left, ...(field ? takeLinks(block, left, field) : []));
    } else place.push(copy);
  }
  const { parts, otherLines } = edited.parts();
  content.parts = parts;
  content.aboveSignOffs.unshift(...otherLines);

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

/** The links that people put on the tool's words. The tool's own go to the index and the entries. */
const peoplesLinks = (paragraph: Element) =>
  elements(paragraph, "hyperlink").filter((link) => {
    const anchor = attr(link, "anchor");
    return !anchor || (anchor !== INDEX && !ENTRY_BOOKMARK.test(anchor));
  });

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
