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

interface ReadParagraph {
  chars: Char[];
  marks: { id: string; offset: number }[];
  /** Where each comment starts and ends, by its ID. */
  places: Map<string, { from: number; to: number }>;
}

function readParagraph(p: Element): ReadParagraph {
  const chars: Char[] = [];
  const places: ReadParagraph["places"] = new Map();
  const marks: { id: string; offset: number }[] = [];
  const visit = (el: Element, format: string) => {
    if (isDeleted(el)) return;
    if (el.localName === "footnoteReference") marks.push({ id: el.getAttributeNS(W, "id")!, offset: chars.length });
    if (el.localName === "commentRangeStart") places.set(el.getAttributeNS(W, "id")!, { from: chars.length, to: chars.length });
    if (el.localName === "commentRangeEnd") places.get(el.getAttributeNS(W, "id")!)!.to = chars.length;
    const text = el.localName === "t" ? el.textContent! : SHOWN[el.localName!];
    if (text) chars.push(...Array.from(text, (character) => ({ text: character, format })));
    else for (const c of children(el)) visit(c, el.localName === "r" ? formatOf(el) : format);
  };
  for (const c of children(p)) if (c.localName !== "pPr") visit(c, "");
  return { chars, marks, places };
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

export interface SeenComment {
  durableId: string;
  author: string;
  date: string;
  text: string;
  replyTo?: string;
  resolved: boolean;
  /** The paragraph it is in, and the part of its text that is commented. */
  paragraph: string;
  from: number;
  to: number;
}

/** Reads every comment, in the order Word stores them. */
export function readComments(docx: Uint8Array): SeenComment[] {
  const named = (part: string, name: string) => Array.from(parsePart(docx, part).getElementsByTagName(name));
  const paraIdOf = (comment: Element) => children(comment).at(-1)!.getAttribute("w14:paraId");
  const durableIds = new Map(named("word/commentsIds.xml", "w16cid:commentId").map((el) => [el.getAttribute("w16cid:paraId"), el.getAttribute("w16cid:durableId")!]));
  const extended = new Map(named("word/commentsExtended.xml", "w15:commentEx").map((el) => [el.getAttribute("w15:paraId"), el]));
  const places = new Map<string, { paragraph: string; from: number; to: number }>();
  for (const p of named("word/document.xml", "w:p")) {
    if (p.getElementsByTagName("w:commentRangeStart").length === 0) continue;
    const { chars, places: found } = readParagraph(p);
    for (const [id, { from, to }] of found) places.set(id, { paragraph: textOf(chars), from, to });
  }
  return named("word/comments.xml", "w:comment").map((comment) => {
    const more = extended.get(paraIdOf(comment))!;
    const parent = more.getAttribute("w15:paraIdParent");
    return {
      durableId: durableIds.get(paraIdOf(comment))!,
      author: comment.getAttribute("w:author")!,
      date: comment.getAttribute("w:date")!,
      text: Array.from(comment.getElementsByTagName("w:t"), (t) => t.textContent).join(""),
      ...(parent && { replyTo: durableIds.get(parent)! }),
      resolved: more.getAttribute("w15:done") === "1",
      ...places.get(comment.getAttribute("w:id")!)!,
    };
  });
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
