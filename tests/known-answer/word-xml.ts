/** Small edits to the XML of a Word file: finding text, splitting runs, and tracking changes. */
import { DOMParser, type Document, type Element, type Node } from "@xmldom/xmldom";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const TRACKED = `w:author="Editor A" w:date="2026-02-02T09:00:00Z"`;

export const childrenOf = (node: Node): Element[] => {
  const found: Element[] = [];
  for (let child = node.firstChild; child; child = child.nextSibling) if (child.nodeType === 1) found.push(child as Element);
  return found;
};
export const child = (el: Element, name: string) => childrenOf(el).find((c) => c.localName === name);
export const within = (el: Element | Document, name: string): Element[] => Array.from(el.getElementsByTagNameNS(W, name));
export const parse = (xml: string) => new DOMParser().parseFromString(xml, "text/xml");
export const insertAfter = (node: Node, after: Node) => after.parentNode!.insertBefore(node, after.nextSibling);
export const remove = (node: Node) => void node.parentNode!.removeChild(node);

/** Makes an element that can be inserted into a document. */
export function make(document: Document, xml: string): Element {
  const root = parse(`<w:x xmlns:w="${W}">${xml}</w:x>`).documentElement!;
  return document.importNode(root.firstChild as Element, true) as Element;
}

const setText = (t: Element, text: string) => {
  t.textContent = text;
  t.setAttribute("xml:space", "preserve");
};

/** A run with this text and the format of another run. */
export function runLike(run: Element, text: string): Element {
  const document = run.ownerDocument!;
  const copy = make(document, "<w:r><w:t/></w:r>");
  const format = child(run, "rPr");
  if (format) copy.insertBefore(format.cloneNode(true), copy.firstChild);
  setText(child(copy, "t")!, text);
  return copy;
}

/** The text of a paragraph's runs, and where each one starts. */
function pieces(p: Element): { t: Element; start: number; end: number }[] {
  let end = 0;
  return within(p, "t").map((t) => ({ t, start: end, end: (end += t.textContent!.length) }));
}
export const paragraphText = (p: Element) => within(p, "t").map((t) => t.textContent).join("");

/** Replaces part of a paragraph's text. The new text gets the format of the first character it replaces. */
export function replaceText(p: Element, from: number, to: number, text: string) {
  let toInsert = text;
  for (const { t, start, end } of pieces(p)) {
    if (end <= from || start >= to) continue;
    const old = t.textContent!;
    setText(t, old.slice(0, Math.max(0, from - start)) + toInsert + old.slice(to - start));
    toInsert = "";
  }
}

/** The runs that hold exactly this part of a paragraph's text, after splitting any that cross its ends. */
export function runsBetween(p: Element, from: number, to: number): Element[] {
  for (const offset of [from, to]) {
    const crossed = pieces(p).find(({ start, end }) => start < offset && offset < end);
    if (!crossed) continue;
    const run = crossed.t.parentNode as Element;
    const text = crossed.t.textContent!;
    insertAfter(runLike(run, text.slice(offset - crossed.start)), run);
    setText(crossed.t, text.slice(0, offset - crossed.start));
  }
  return pieces(p)
    .filter(({ start, end }) => start >= from && end <= to && end > start)
    .map(({ t }) => t.parentNode as Element);
}

let nextId = 900000;
/** Gives the tracked changes of each new pair the same IDs. */
export const resetIds = () => void (nextId = 900000);

/** Wraps a run in a tracked insertion or deletion. */
export function track(kind: "ins" | "del", run: Element) {
  const document = run.ownerDocument!;
  const wrapper = make(document, `<w:${kind} w:id="${nextId++}" ${TRACKED}/>`);
  run.parentNode!.insertBefore(wrapper, run);
  wrapper.appendChild(run);
  if (kind === "ins") return;
  for (const t of within(run, "t")) {
    const deleted = make(document, "<w:delText/>");
    setText(deleted, t.textContent!);
    run.insertBefore(deleted, t);
    remove(t);
  }
}

/** Whether a run can take italics as a visible change. */
export const isUpright = (run: Element) => !child(run, "rPr") || !["i", "rStyle"].some((name) => child(child(run, "rPr")!, name));

export function italicize(run: Element, tracked = false) {
  const document = run.ownerDocument!;
  if (!child(run, "rPr")) run.insertBefore(make(document, "<w:rPr/>"), run.firstChild);
  const format = child(run, "rPr")!;
  const old = format.cloneNode(true) as Element;
  // Word expects these settings in a fixed order.
  const before = childrenOf(format).filter((el) => ["rStyle", "rFonts", "b", "bCs"].includes(el.localName!)).at(-1);
  format.insertBefore(make(document, "<w:i/>"), before ? before.nextSibling : format.firstChild);
  if (!tracked) return;
  const change = make(document, `<w:rPrChange w:id="${nextId++}" ${TRACKED}/>`);
  change.appendChild(old);
  format.appendChild(change);
}
