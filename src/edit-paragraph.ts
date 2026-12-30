import type { Element } from "@xmldom/xmldom";
import { childElements, findW, isW, W } from "./word-file";

/** Characters that aren't stored as text. */
const CHARACTERS: Record<string, string> = { tab: " ", ptab: " ", br: "\n", cr: "\n", noBreakHyphen: "\u2011" };
/** What can be in a run or between runs that nobody sees. */
const UNSEEN = /^(?:pPr|rPr|sdtPr|sdtEndPr|smartTagPr|customXmlPr|fldChar|instrText|delText|softHyphen|lastRenderedPageBreak|proofErr|annotationRef|commentReference|\w+(?:Start|End))$/;
/** What holds runs. */
const HOLDERS = /^(?:p|r|hyperlink|sdt|sdtContent|smartTag|fldSimple|customXml|dir|bdo)$/;

interface Unit {
  el: Element;
  /** It is undefined for something that isn't text, such as a picture. */
  text?: string;
}

/** The words and other things in a paragraph, in order. The words in a text box belong to the box. */
function unitsOf(el: Element): Unit[] {
  return childElements(el).flatMap((child): Unit[] => {
    const name = child.localName!;
    if (isW(child, "t")) return [{ el: child, text: child.textContent ?? "" }];
    if (isW(child, name) && name in CHARACTERS) return [{ el: child, text: CHARACTERS[name] }];
    if (isW(child, name) && UNSEEN.test(name)) return [];
    if (isW(child, name) && HOLDERS.test(name)) return unitsOf(child);
    return [{ el: child }];
  });
}

export const wordsOf = (paragraph: Element) => unitsOf(paragraph).map(({ text = "" }) => text).join("");

/** How many characters of a paragraph's words come before something in it. */
export function offsetOf(el: Element, paragraph: Element): number {
  const order = Array.from(paragraph.getElementsByTagName("*"));
  const at = order.indexOf(el);
  return unitsOf(paragraph).reduce((count, unit) => (order.indexOf(unit.el) < at ? count + (unit.text?.length ?? 0) : count), 0);
}

/** Whether nobody would see anything in it but an empty line. */
export const isBlank = (block: Element): boolean =>
  isW(block, "p")
    ? unitsOf(block).every(({ text }) => text !== undefined && text.trim() === "")
    : isW(block, "sdt")
      ? childElements(block).flatMap((el) => (isW(el, "sdtContent") ? childElements(el) : [])).every(isBlank)
      : /^(?:\w+(?:Start|End)|proofErr)$/.test(block.localName!);

/** Takes out the words from one place to another, and leaves everything else, such as a picture between them. */
export function cutWords(paragraph: Element, from: number, to: number): void {
  let at = 0;
  for (const { el, text } of unitsOf(paragraph)) {
    if (text === undefined) continue;
    const [start, end] = [Math.max(from - at, 0), Math.min(to - at, text.length)];
    at += text.length;
    if (start >= end) continue;
    if (isW(el, "t") && end - start < text.length) {
      el.textContent = text.slice(0, start) + text.slice(end);
      el.setAttribute("xml:space", "preserve");
    } else removeWithEmptyParents(el, paragraph);
  }
}

function removeWithEmptyParents(el: Element, root: Element): void {
  const parent = el.parentNode as Element;
  parent.removeChild(el);
  const isEmpty = childElements(parent).every((child) => /^(?:rPr|sdtPr|sdtEndPr|sdtContent)$/.test(child.localName!) && childElements(child).every((one) => !isW(one, "r")));
  if (parent !== root && isEmpty) removeWithEmptyParents(parent, root);
}

/** Takes out the spaces at the start and end of a paragraph. */
export function trimWords(paragraph: Element): void {
  const words = wordsOf(paragraph);
  cutWords(paragraph, words.trimEnd().length, words.length);
  cutWords(paragraph, 0, words.length - words.trimStart().length);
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
