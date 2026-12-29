/** Reads what a draft says once every tracked change is accepted, without using any of the tool's own code. */
import { DOMParser, type Element, type Node } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";

export interface Char {
  text: string;
  /** Its italics, bold, underline, small caps and position, as one comparable value. */
  format: string;
}

export interface SeenFootnote {
  paragraph: Char[];
  /** Where its mark is in the paragraph, and where the mark before it is, if there is one. */
  offset: number;
  previousOffset: number;
  btl: Char[];
}

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const FORMATS = ["i", "b", "u", "smallCaps", "vertAlign"];
const SHOWN: Record<string, string> = { tab: " ", br: " ", noBreakHyphen: "\u2011" };

const children = (node: Node): Element[] => {
  const found: Element[] = [];
  for (let child = node.firstChild; child; child = child.nextSibling) if (child.nodeType === 1) found.push(child as Element);
  return found;
};
const child = (el: Element | undefined, name: string) => el && children(el).find((c) => c.localName === name);
const isDeleted = (el: Element) => el.localName === "del" || el.localName === "moveFrom";

export const parsePart = (docx: Uint8Array, name: string): Element =>
  new DOMParser().parseFromString(strFromU8(unzipSync(docx)[name]!), "text/xml").documentElement!;

function readParagraph(p: Element): { chars: Char[]; marks: { id: string; offset: number }[] } {
  const chars: Char[] = [];
  const marks: { id: string; offset: number }[] = [];
  const visit = (el: Element, format: string) => {
    if (isDeleted(el)) return;
    if (el.localName === "footnoteReference") marks.push({ id: el.getAttributeNS(W, "id")!, offset: chars.length });
    const text = el.localName === "t" ? el.textContent! : SHOWN[el.localName!];
    if (text) chars.push(...Array.from(text, (character) => ({ text: character, format })));
    else for (const c of children(el)) visit(c, el.localName === "r" ? formatOf(el) : format);
  };
  for (const c of children(p)) if (c.localName !== "pPr") visit(c, "");
  return { chars, marks };
}

function formatOf(run: Element): string {
  const properties = child(run, "rPr");
  return FORMATS.flatMap((name) => {
    const setting = child(properties, name);
    const value = setting && (setting.getAttributeNS(W, "val") || "on");
    return value && !["0", "false", "off", "none", "baseline"].includes(value) ? [`${name}=${value}`] : [];
  }).join(" ");
}

export function readFootnotes(docx: Uint8Array): SeenFootnote[] {
  const notes = new Map(
    children(parsePart(docx, "word/footnotes.xml")).map((note) => [note.getAttributeNS(W, "id"), children(note)]),
  );
  const footnotes: SeenFootnote[] = [];
  const visit = (el: Element) => {
    if (isDeleted(el)) return;
    if (el.localName !== "p") return children(el).forEach(visit);
    const { chars, marks } = readParagraph(el);
    marks.forEach(({ id, offset }, i) => {
      const btl = notes.get(id)!.flatMap((p, n) => [...(n > 0 ? [{ text: "\n", format: "" }] : []), ...readParagraph(p).chars]);
      footnotes.push({ paragraph: chars, offset, previousOffset: marks[i - 1]?.offset ?? 0, btl: trim(btl) });
    });
  };
  visit(parsePart(docx, "word/document.xml"));
  return footnotes;
}

export const textOf = (chars: Char[]) => chars.map((c) => c.text).join("");

export function trim(chars: Char[]): Char[] {
  const isSpace = (c?: Char) => c !== undefined && /\s/.test(c.text);
  let start = 0;
  let end = chars.length;
  while (isSpace(chars[start])) start++;
  while (end > start && isSpace(chars[end - 1])) end--;
  return chars.slice(start, end);
}
