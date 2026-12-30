/** Reads the comments of a sub doc the way a person sees them in Word, without using any of the tool's own code. */
import { DOMParser, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

export interface ShownComment {
  /** The heading it is under, such as "FN 1", and the name of the field it is in, such as "ATL". A part without entries has no fields. */
  entry: string;
  field: string;
  /** The words it is on. */
  on: string;
  author: string;
  /** Its lines. Text looks like "~~crossed out~~", "__underlined__" or "==underlined twice==". */
  text: string[];
  date: string | null;
  dateUtc?: string;
  resolved: boolean;
  /** The text of the comment it is under. */
  replyTo?: string;
  durableId: string;
  /** Addresses that it links to. */
  links: string[];
}

/** The lines in a part of the sub doc without entries, below its title. */
export function readLinesUnder(subDoc: Uint8Array, title: string): string[] {
  const document = new DOMParser().parseFromString(strFromU8(unzipSync(subDoc)["word/document.xml"]!), "text/xml").documentElement!;
  const lines = all(document, "p").map((p) => ({ isHeading: all(p, "pStyle").some((style) => get(style, "val") === "Heading2"), text: all(p, "t").map((t) => t.textContent).join("") }));
  const start = lines.findIndex(({ isHeading, text }) => isHeading && text === title);
  if (start < 0) return [];
  const end = lines.findIndex(({ isHeading }, i) => i > start && isHeading);
  return lines.slice(start + 1, end < 0 ? undefined : end).map(({ text }) => text);
}

const all = (node: Element, name: string) => Array.from(node.getElementsByTagNameNS("*", name));
const get = (el: Element | undefined, name: string) => Array.from(el?.attributes ?? []).find((one) => one.localName === name)?.value ?? null;

export function readShownComments(subDoc: Uint8Array): ShownComment[] {
  const files = unzipSync(subDoc);
  const parse = (name: string) => files[name] && new DOMParser().parseFromString(strFromU8(files[name]), "text/xml").documentElement!;
  const list = (name: string, item: string) => {
    const part = parse(`word/${name}.xml`);
    return part ? all(part, item) : [];
  };
  const byKey = (items: Element[], key: string) => new Map(items.map((el) => [get(el, key), el]));

  const places = new Map<string | null, { entry: string; field: string; on: string; references: number }>();
  const open = new Set<string | null>();
  let entry = "";
  let field = "";
  let isNewLine = false;
  const visit = (el: Element) => {
    const id = get(el, "id");
    if (el.localName === "p") {
      const text = all(el, "t").map((t) => t.textContent).join("");
      if (all(el, "pStyle").some((style) => get(style, "val") === "Heading2")) [entry, field] = [/^(?:Old )?FN \d+/.exec(text)?.[0] ?? text, ""];
      const label = all(el, "r").find((run) => get(all(run, "rStyle")[0], "val") === "FieldLabel");
      if (label) field = all(label, "t").map((t) => t.textContent).join("").replace(/^(?:Old )?FN \d+ /, "");
      isNewLine = true;
    }
    if (el.localName === "commentRangeStart") {
      if (places.has(id)) throw new Error(`Two ranges for comment ${id}`);
      open.add(id);
      places.set(id, { entry, field, on: "", references: 0 });
    } else if (el.localName === "commentRangeEnd") {
      if (!open.delete(id)) throw new Error(`Comment ${id} ends without a start`);
    } else if (el.localName === "commentReference") {
      if (!places.has(id) || open.has(id)) throw new Error(`The mark of comment ${id} isn't after its words`);
      places.get(id)!.references += 1;
    } else if (el.localName === "t") {
      for (const one of open) places.get(one)!.on += (isNewLine && places.get(one)!.on ? "\n" : "") + el.textContent;
      isNewLine = false;
    }
    for (const child of Array.from(el.childNodes)) if (child.nodeType === 1) visit(child as Element);
  };
  visit(parse("word/document.xml")!);
  if (open.size > 0) throw new Error("A commented range has no end");

  const comments = list("comments", "comment");
  const paraIds = comments.map((comment) => get(all(comment, "p").at(-1), "paraId"));
  if (new Set(paraIds).size !== comments.length || paraIds.some((id) => !/^[0-7][0-9A-F]{7}$/.test(id ?? ""))) throw new Error("A comment has no usable paragraph ID");
  const extended = byKey(list("commentsExtended", "commentEx"), "paraId");
  const ids = byKey(list("commentsIds", "commentId"), "paraId");
  const extensible = byKey(list("commentsExtensible", "commentExtensible"), "durableId");
  const links = new Map(Array.from(parse("word/_rels/comments.xml.rels")?.getElementsByTagName("Relationship") ?? [], (el) => [el.getAttribute("Id"), el.getAttribute("Target")!]));
  const linesOf = (comment: Element) => all(comment, "p").map((p) => all(p, "r").map(marked).join(""));
  const seen = comments.map((comment, i): ShownComment => {
    const place = places.get(get(comment, "id"));
    if (place?.references !== 1) throw new Error(`A comment is shown ${place?.references ?? 0} times`);
    const more = extended.get(paraIds[i]!)!;
    const parent = get(more, "paraIdParent");
    const durableId = get(ids.get(paraIds[i]!), "durableId")!;
    const dateUtc = get(extensible.get(durableId), "dateUtc");
    return {
      entry: place.entry,
      field: place.field,
      on: place.on,
      author: comment.getAttributeNS(W, "author")!,
      text: linesOf(comment),
      date: comment.getAttributeNS(W, "date"),
      ...(dateUtc && { dateUtc }),
      resolved: get(more, "done") === "1",
      ...(parent && { replyTo: linesOf(comments[paraIds.indexOf(parent)]!).join("\n") }),
      durableId,
      links: all(comment, "hyperlink").map((link) => links.get(get(link, "id"))!),
    };
  });
  if (places.size !== seen.length) throw new Error("A range has no comment");
  if (new Set(seen.map(({ durableId }) => durableId)).size !== seen.length) throw new Error("Two comments have the same ID");
  return seen;
}

function marked(run: Element): string {
  const text = all(run, "t").map((t) => t.textContent).join("");
  const underline = get(all(run, "u")[0], "val");
  const mark = all(run, "strike").length > 0 ? "~~" : underline === "single" ? "__" : underline === "double" ? "==" : "";
  return text && mark + text + mark;
}
