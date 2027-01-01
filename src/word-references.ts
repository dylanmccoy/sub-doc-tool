import type { Element } from "@xmldom/xmldom";
import type { Bookmarks } from "./bookmarks";
import type { Previous } from "./carry-over";
import { unwrap } from "./accept-changes";
import { closest } from "./nested-rows";
import { attr, childElements, elements, isW, W } from "./word-file";

const XML = "http://www.w3.org/XML/1998/namespace";

/** A new entry can reuse an old bookmark name. Check the previous file before the new one. */
export function referenceTargets(previous: Previous, bookmarks: Bookmarks, root: Element) {
  const old = previous.file.document;
  const ends = new Set(elements(old, "bookmarkEnd").map((mark) => attr(mark, "id")));
  const names = new Map<string, Element | undefined>();
  for (const mark of elements(old, "bookmarkStart")) {
    const name = attr(mark, "name")?.toLowerCase();
    if (name) names.set(name, !names.has(name) && ends.has(attr(mark, "id")) ? mark : undefined);
  }
  const kept = new Set(elements(root, "bookmarkStart").map((mark) => attr(mark, "name")?.toLowerCase()));
  return (name: string) => {
    const mark = names.get(name);
    if (!mark) return;
    const heading = previous.headingTargets.get(mark);
    if (heading) return bookmarks.nameFor(heading);
    if (!/^entry_\d+$/.test(name) && kept.has(name)) return attr(mark, "name")!;
  };
}

interface Field {
  start: Element;
  code: Element[];
  separator?: Element;
  links: Element[];
}

/** Word splits field instructions across runs, including in the middle of a bookmark name. */
export function pointReferences(holder: Element, targetOf: (name: string) => string | undefined): void {
  const stack: Field[] = [];
  for (const el of elements(holder, "*")) {
    const current = stack.at(-1);
    if (isW(el, "fldSimple")) {
      update({ start: el, code: [], links: elements(el, "hyperlink") }, el);
    } else if (isW(el, "fldChar")) {
      const part = attr(el, "fldCharType");
      if (part === "begin") stack.push({ start: el, code: [], links: [] });
      else if (part === "separate" && current) current.separator = el;
      else if (part === "end" && current) update(stack.pop()!, el);
    } else if (current) {
      if (isW(el, "instrText") && !current.separator) current.code.push(el);
      if (isW(el, "hyperlink")) current.links.push(el);
    }
  }

  function update({ start, code, separator, links }: Field, end: Element) {
    const simple = start === end;
    const instruction = simple ? attr(start, "instr") ?? "" : code.map((one) => one.textContent).join("");
    const match = /^(\s*((?:PAGE)?REF)\s+)("[^"]*"|[^\s"\\]+)/i.exec(instruction);
    if (!match) return;
    const name = match[3]!.replaceAll('"', "");
    const target = targetOf(name.toLowerCase());
    if (target) {
      if (name === target) return;
      const updated = match[1] + target + instruction.slice(match[0].length);
      if (simple) start.setAttributeNS(W, "w:instr", updated);
      else {
        code[0]!.textContent = updated;
        code[0]!.setAttributeNS(XML, "xml:space", "preserve");
        for (const extra of code.slice(1)) extra.parentNode!.removeChild(extra);
      }
      return;
    }

    // Leave the cached result in place, even if the field had no result to show.
    const warning = holder.ownerDocument!.createElementNS(W, "w:t");
    warning.setAttributeNS(XML, "xml:space", "preserve");
    warning.textContent = ` [Check ${match[2]} ${name}. Could not find its bookmark.]`;
    const enclosing = closest(start, "hyperlink");
    if (enclosing && enclosing === closest(end, "hyperlink")) unlink(enclosing, start, end);
    for (const link of links) if (link.parentNode) unwrap(link);
    if (simple) {
      for (const child of childElements(start)) if (isW(child, "fldData")) start.removeChild(child);
      const run = holder.ownerDocument!.createElementNS(W, "w:r");
      run.appendChild(warning);
      start.appendChild(run);
      unwrap(start);
    } else {
      end.parentNode!.replaceChild(warning, end);
      for (const part of [start, ...code, separator]) part?.parentNode!.removeChild(part);
    }
  }
}

/** Leave words on either side of the field linked. */
function unlink(link: Element, start: Element, end: Element): void {
  const inside = (el: Element): Element => el.parentNode === link ? el : inside(el.parentNode as Element);
  const first = inside(start), last = inside(end);
  const after = link.cloneNode(false) as Element;
  const parent = link.parentNode!;
  while (last.nextSibling) after.appendChild(last.nextSibling);
  parent.insertBefore(after, link.nextSibling);
  while (first.parentNode === link && link.lastChild) parent.insertBefore(link.lastChild, link.nextSibling);
  if (!childElements(link).length) parent.removeChild(link);
  if (!childElements(after).length) parent.removeChild(after);
}
