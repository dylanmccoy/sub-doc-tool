/** Damages a sub doc the way people do when they paste one row's content inside another, with a seed so that it can be repeated. */
import { DOMParser, XMLSerializer, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const PAGES = "word/document.xml";
const children = (el: Element, name?: string) => (Array.from(el.childNodes) as Element[]).filter((one) => one.nodeType === 1 && (!name || one.localName === name));
const all = (el: Element | Document, name: string) => Array.from(el.getElementsByTagNameNS(W, name));
const blocks = (cell: Element) => children(cell).filter(({ localName }) => localName !== "tcPr");
const open = (subDoc: Uint8Array) => new DOMParser().parseFromString(strFromU8(unzipSync(subDoc)[PAGES]!), "text/xml");
const closestCell = (el: Element): Element => (el.localName === "tc" ? el : closestCell(el.parentNode as Element));
const wordsIn = (el: Element) => all(el, "t").map((one) => one.textContent).join("");
/** Without a table inside the cell. */
const wordsOfCell = (cell: Element) => all(cell, "t").filter((one) => closestCell(one) === cell).map((one) => one.textContent).join("");
const isLine = (line: Element) => /^(?:CC|QC)$/.test(children(line, "tc").length === 4 ? wordsOfCell(children(line, "tc")[1]!) : "");
const isFinished = (line: Element) => /2026$/.test(wordsOfCell(children(line, "tc")[3]!));
/** One can be without the names of its columns. */
const isSignOffTable = (table: Element) => children(table, "tr").some(isLine) || children(children(table, "tr")[0] ?? table, "tc").map(wordsOfCell).join("").startsWith("RoundJob");
const signOffTable = (row: Element) => all(row, "tbl").find(isSignOffTable);
/** The rows of the entries, and not those of the index. */
const tagOf = (row: Element) => all(row, "tag").map((one) => one.getAttributeNS(W, "val")).find((one) => one?.startsWith("sd:"));
/** The marker that stays with the row when someone copies it. */
const originalOf = (row: Element) => all(row, "bookmarkStart").map((one) => one.getAttributeNS(W, "name")).find((one) => /^_sd_f\d+_s\d+$/.test(one ?? ""));
const footnoteOf = (row: Element) => originalOf(row)?.split("_")[2];
const rowsIn = (document: Document) => all(document, "body").flatMap((body) => children(body, "tbl")).flatMap((table) => children(table, "tr")).filter((row) => signOffTable(row));

type Pick = <T>(some: T[]) => T;
interface Tools {
  rows: Element[];
  pick: Pick;
  make: (name: string, ...children: Element[]) => Element;
  /** A copy as Word pastes it: without the bookmarks, and in some cases with a new note and another person. */
  copy: (el: Element) => Element;
  /** The lines of a row's sign-offs that were there from the start. */
  ownLines: (row: Element) => Element[];
  isOldPart: (row: Element) => boolean;
  /** The rows of old parts that someone deleted, by tag. */
  deleted: string[];
  nextPerson: () => string;
}
const twoRows = ({ rows, pick }: Tools) => {
  const from = pick(rows);
  return { from, to: pick(rows.filter((row) => row !== from)) };
};
const inTable = ({ make }: Tools, ...rows: Element[]) => make("tbl", make("tblPr"), make("tblGrid", make("gridCol")), ...rows);
const append = ({ make }: Tools, cell: Element, ...more: Element[]) => [...more, make("p")].forEach((one) => cell.appendChild(one));

export const PASTES: Record<string, (tools: Tools) => void> = {
  "nest a copy of a row": (tools) => {
    const { from, to } = twoRows(tools);
    append(tools, tools.pick(children(to, "tc")), inTable(tools, tools.copy(from)));
  },
  "nest a row that was cut": (tools) => {
    const { from, to } = twoRows(tools);
    append(tools, tools.pick(children(to, "tc")), inTable(tools, from));
  },
  "nest a copy of a row in a sign-off": (tools) => {
    const { from, to } = twoRows(tools);
    append(tools, tools.pick(all(signOffTable(to)!, "tc")), inTable(tools, tools.copy(from)));
  },
  "paste a left side in a cell": (tools) => {
    const { from, to } = twoRows(tools);
    append(tools, tools.pick(children(to, "tc")), ...blocks(children(tools.copy(from), "tc")[0]!));
  },
  "paste a left side above another": (tools) => {
    const { from, to } = twoRows(tools);
    const cell = children(to, "tc")[0]!;
    const first = blocks(cell)[0]!;
    for (const block of blocks(children(tools.copy(from), "tc")[0]!)) cell.insertBefore(block, first);
  },
  "paste sign-offs in a cell": (tools) => {
    const { from, to } = twoRows(tools);
    append(tools, tools.pick(children(to, "tc")), tools.copy(signOffTable(from)!));
  },
  "paste sign-offs in a sign-off": (tools) => {
    const { from, to } = twoRows(tools);
    append(tools, tools.pick(all(signOffTable(to)!, "tc")), tools.copy(signOffTable(from)!));
  },
  "put a table around sign-offs": (tools) => {
    const table = signOffTable(tools.pick(tools.rows))!;
    const words = tools.make("t");
    words.textContent = "note 99";
    const holder = tools.make("tc", tools.make("p", tools.make("r", words)));
    const outside = inTable(tools, tools.make("tr", holder));
    table.parentNode!.replaceChild(outside, table);
    holder.insertBefore(table, holder.firstChild);
  },
  "paste sign-offs over others": (tools) => {
    const { from, to } = twoRows(tools);
    signOffTable(to)!.parentNode!.replaceChild(signOffTable(from)!.cloneNode(true) as Element, signOffTable(to)!);
  },
  "paste sign-offs without a header": (tools) => {
    const { from, to } = twoRows(tools);
    const table = tools.copy(signOffTable(from)!);
    for (const line of children(table, "tr").filter((one) => !isLine(one))) table.removeChild(line);
    if (children(table, "tr").length > 0) append(tools, tools.pick(children(to, "tc")), table);
  },
  "place an old part's sign-offs": ({ rows, pick, isOldPart, ownLines }) => {
    const from = pick(rows.filter(isOldPart));
    const to = from && pick(rows.filter((row) => !isOldPart(row) && footnoteOf(row) === footnoteOf(from)));
    const [table, lines] = [to && ownLines(to)[0]?.parentNode, from && ownLines(from)];
    if (!table || !lines) return;
    for (const line of pick([lines, lines.slice(0, 1), lines.slice(1)])) table.insertBefore(line, pick([null, ...ownLines(to)]));
  },
  "delete an old part's row": ({ rows, pick, deleted, isOldPart }) => {
    // Not one that another row was pasted in.
    const row = pick(rows.filter((one) => isOldPart(one) && !all(one, "tr").some((inner) => originalOf(inner))));
    if (!row) return;
    deleted.push(originalOf(row)!.replace(/^_sd_(\w+)_(\w+)$/, "sd:$1.$2"));
    row.parentNode!.removeChild(row);
  },
  "copy a row": (tools) => {
    const { from, to } = twoRows(tools);
    to.parentNode!.insertBefore(tools.copy(from), to.nextSibling);
  },
  "move a row": (tools) => {
    const { from, to } = twoRows(tools);
    from.parentNode!.removeChild(from);
    to.parentNode!.insertBefore(from, to.nextSibling);
  },
};

/** What people do to rows that someone added, and to single sign-offs. The tests that use only the ones above keep their seeds. */
const LINE_EDITS: Record<string, (tools: Tools) => void> = {
  "delete an added row or its sign-offs": ({ rows, pick }) => {
    const row = pick(rows.filter((one) => originalOf(one) === undefined && tagOf(one) === undefined));
    if (!row) return;
    const table = signOffTable(row)!;
    const gone = pick([row, table, ...children(table, "tr").filter(isLine)]);
    gone.parentNode!.removeChild(gone);
  },
  "paste finished lines in another table": (tools) => {
    const { from, to } = twoRows(tools);
    const { pick } = tools;
    const lines = children(signOffTable(from)!, "tr").filter((line) => isLine(line) && isFinished(line));
    const [table, places] = [signOffTable(to)!, children(signOffTable(to)!, "tr").filter(isLine)];
    if (lines.length === 0 || places.length === 0) return;
    const before = pick([places[0]!, ...places, null]);
    for (const line of pick([lines, lines.slice(0, 1)])) table.insertBefore(line.cloneNode(true), before);
  },
  "fill in a row": ({ rows, pick, make, nextPerson }) => {
    const row = pick(rows.filter((one) => all(signOffTable(one)!, "showingPlcHdr").length > 0));
    if (!row) return;
    const person = nextPerson();
    for (const line of all(row, "tr").filter(isLine)) {
      for (const [at, words] of [[2, person], [3, "Oct 9, 2026"]] as const) {
        const cell = children(line, "tc")[at]!;
        if (all(cell, "showingPlcHdr").length === 0) continue;
        blocks(cell).forEach((one) => cell.removeChild(one));
        const text = make("t");
        text.textContent = words;
        cell.appendChild(make("p", make("r", text)));
      }
    }
  },
};
export const LINE_KINDS = Object.keys(LINE_EDITS);

/** What people do to old rows when they place what is in them. */
export const PLACING = ["place an old part's sign-offs", "delete an old part's row"];

/** Gives the damaged sub doc, and what was done to it. */
export function pasteAtRandom(subDoc: Uint8Array, seed: number, count: number, kinds = Object.keys(PASTES), nameOf = (nth: number) => `Filler ${"ABCDEFGH"[nth]}${nth}`): { damaged: Uint8Array; done: string; deleted: string[] } {
  let state = seed;
  const pick: Pick = (some) => {
    state = (state * 1103515245 + 12345) % 2147483648;
    return some[Math.floor((state / 2147483648) * some.length)]!;
  };
  const document = open(subDoc);
  const make = (name: string, ...inside: Element[]) => {
    const el = document.createElementNS(W, `w:${name}`);
    inside.forEach((one) => el.appendChild(one));
    return el;
  };
  let copies = 0;
  const copy = (original: Element) => {
    const one = original.cloneNode(true) as Element;
    const drop = (name: string) => all(one, name).forEach((el) => el.parentNode!.removeChild(el));
    ["bookmarkStart", "bookmarkEnd"].forEach(drop);
    if (pick([true, false, false])) drop("tag");
    if (pick([true, false])) {
      const mark = ++copies;
      for (const el of all(one, "t")) el.textContent = el.textContent!.replace(/note (\d+)$/, `note ${mark}00$1`).replace(/^([A-Z][a-z]+) ([A-Z][a-z]+)$/, (name) => (PEOPLE.test(name) ? `Copy ${"ABCDEFGH"[mark]}${name[0]}` : name));
    }
    return one;
  };
  let fillers = 0;
  const done: string[] = [];
  const deleted: string[] = [];
  const linesOf = new Map(rowsIn(document).map((row) => [originalOf(row), all(row, "tr").filter(isLine)]));
  const ownLines = (row: Element) => (linesOf.get(originalOf(row)) ?? []).filter((line) => all(row, "tr").includes(line));
  const old = new Set(rowsIn(document).filter((row) => /Old BTL part \d/.test(wordsIn(row))).map(originalOf));
  const isOldPart = (row: Element) => originalOf(row) !== undefined && old.has(originalOf(row));
  for (let i = 0; i < count; i++) {
    const name = pick(kinds);
    ({ ...PASTES, ...LINE_EDITS })[name]!({ rows: rowsIn(document), pick, make, copy, deleted, isOldPart, ownLines, nextPerson: () => nameOf(fillers++) });
    done.push(name);
  }
  return { damaged: zipSync({ ...unzipSync(subDoc), [PAGES]: strToU8(new XMLSerializer().serializeToString(document)) }), done: `${seed}: ${done.join(", then ")}`, deleted };
}
const PEOPLE = /^(?:Ana Lark|Ben Moss|Cy Fenn|Di Reed|Eli Voss|Flo Hart|Gus Pine|Hal Rowe|Ida Swan)$/;

/** What each source's own row has: its notes, and who finished the sign-offs that count there. */
export function readOwnRows(subDoc: Uint8Array): Map<string, { notes: string[]; people: string[]; hasRowInside: boolean }> {
  /** A table inside one that doesn't count doesn't either. */
  const isExtra = (el: Element): boolean => {
    const above = el.previousSibling as Element | null;
    return (el.localName === "tbl" && above !== null && wordsIn(above).startsWith("These sign-offs don't count")) || (el.localName !== "body" && isExtra(el.parentNode as Element));
  };
  return new Map(
    rowsIn(open(subDoc)).flatMap((row, _, rows) => {
      // Something pasted above the row's own left side has the marker of another row, but not its bookmark.
      const tag = originalOf(row)?.replace(/^_sd_(\w+)_(\w+)$/, "sd:$1.$2") ?? tagOf(row);
      if (!tag) return [];
      const lines = all(row, "tbl").filter((table) => isSignOffTable(table) && !isExtra(table)).flatMap((table) => children(table, "tr").filter(isLine));
      const people = lines.map((line) => children(line, "tc").map(wordsOfCell)).flatMap(([, , name, date]) => (/2026$/.test(date ?? "") ? [name!] : []));
      return [[tag, { notes: wordsIn(row).match(/note \d+/g) ?? [], people, hasRowInside: all(row, "tr").some((one) => rows.includes(one)) }] as const];
    }),
  );
}
/** Every finished sign-off, wherever it is. */
export const readFinished = (subDoc: Uint8Array) =>
  all(open(subDoc), "tr").map((line) => children(line, "tc").map(wordsOfCell)).flatMap((cells) => (cells.length === 4 && /^[A-Z]\w+ [A-Z]\w+$/.test(cells[2]!) && /2026$/.test(cells[3]!) ? [cells.slice(2).join(", ")] : []));
