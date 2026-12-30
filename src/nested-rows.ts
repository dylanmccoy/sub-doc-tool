import type { Element } from "@xmldom/xmldom";
import { isBlank } from "./edit-paragraph";
import { NAME_STYLE } from "./entry-fields";
import { readMarkerName } from "./markers";
import { attr, childElements, elements, findW, isW, valOf, W } from "./word-file";

/** The cells of a row, given each thing in it. */
export const cellsIn = (el: Element): Element[] => (isW(el, "tc") ? [el] : holdsBlocks(el) ? childElements(el).flatMap(cellsIn) : []);
const holdsBlocks = (el: Element) => /^(?:sdt|sdtContent|customXml)$/.test(el.localName!);
const isRowOfTable = (tr: Element, table: Element) => tableOf(tr) === table;

/** The closest element with this name around another one. */
export function closest(el: Element, name: string): Element | undefined {
  let above = el.parentNode as Element | null;
  while (above?.localName && !isW(above, name)) above = above.parentNode as Element | null;
  return above?.localName ? above : undefined;
}
const tableOf = (tr: Element) => closest(tr, "tbl");

/** Whether nobody would see anything in it, whatever tables it has. */
export const isEmpty = (el: Element) => elements(el, "p").every(isBlank) && elements(el, "altChunk").length === 0;

const hasMarker = (el: Element) => elements(el, "bookmarkStart").some((one) => readMarkerName(attr(one, "name"))) || elements(el, "sdtPr").some((one) => readMarkerName(valOf(one, "tag")));
const FIELD_NAME = /^\s*(?:(?:Old )?FN \d+ ATL|(?:Old )?BTL)(?!\w)/;
const startsWithFieldName = (p: Element) => {
  const run = elements(p, "r").find((one) => one.textContent);
  return valOf(findW(run, "rPr"), "rStyle") === NAME_STYLE && FIELD_NAME.test(run!.textContent!);
};

/**
 * Takes out rows that someone pasted inside another row, and puts each below it as a row of its own. Otherwise one source's
 * notes and sign-offs would look like another's. A table that someone only put around a row's sign-offs stays where it is.
 */
export function takeOutNestedRows(body: Element, isSignOffTable: (table: Element) => boolean): Element[] {
  const outerOf = (tr: Element) => {
    let outer: Element | undefined;
    for (let above = closest(tr, "tr"); above; above = closest(above, "tr")) outer = above;
    return outer;
  };
  /** What is in a row, but not in a table in it. */
  const own = (tr: Element, name: string) => elements(tr, name).filter((el) => closest(el, "tr") === tr);
  const isSourceRow = (tr: Element) => {
    if (closest(tr, "txbxContent") || isSignOffTable(tableOf(tr)!)) return false;
    const lines = own(tr, "p");
    if (lines.some(hasMarker)) return true;
    // People can also put a table of their own around the sign-offs, and it has no lines from the draft.
    return lines.some(startsWithFieldName) && own(tr, "tbl").some(isSignOffTable);
  };
  const nested = elements(body, "tr").flatMap((tr) => {
    const outer = outerOf(tr);
    return outer && isSourceRow(tr) ? [{ tr, outer }] : [];
  });
  const last = new Map<Element, Element>();
  for (const { tr, outer } of nested) {
    const table = tableOf(tr)!;
    tr.parentNode!.removeChild(tr);
    const above = last.get(outer) ?? outer;
    above.parentNode!.insertBefore(tr, above.nextSibling);
    last.set(outer, tr);
    if (elements(table, "tr").some((one) => isRowOfTable(one, table))) continue;
    const cell = closest(table, "tc");
    table.parentNode!.removeChild(table);
    if (cell && elements(cell, "p").length === 0) cell.appendChild(cell.ownerDocument!.createElementNS(W, "w:p"));
  }
  for (const outer of last.keys()) if (isEmpty(outer) && !hasMarker(outer)) outer.parentNode!.removeChild(outer);
  return nested.map(({ tr }) => tr);
}
