/** Acts out what Word does when people comment, reply and copy text in a file. It uses none of the tool's code. */
import { DOMParser, XMLSerializer, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const MICROSOFT = "http://schemas.microsoft.com/office";
const W14 = `${MICROSOFT}/word/2010/wordml`;
const PARTS = {
  comments: { root: "w:comments", ns: W, relationship: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" },
  commentsExtended: { root: "w15:commentsEx", ns: `${MICROSOFT}/word/2012/wordml`, relationship: `${MICROSOFT}/2011/relationships/commentsExtended` },
  commentsIds: { root: "w16cid:commentsIds", ns: `${MICROSOFT}/word/2016/wordml/cid`, relationship: `${MICROSOFT}/2016/09/relationships/commentsIds` },
  commentsExtensible: { root: "w16cex:commentsExtensible", ns: `${MICROSOFT}/word/2018/wordml/cex`, relationship: `${MICROSOFT}/2018/08/relationships/commentsExtensible` },
};
type Part = keyof typeof PARTS;

export interface Said {
  text: string;
  author?: string;
  /** Local and UTC. */
  date?: string;
  dateUtc?: string;
  /** The words to comment on. They have to be in one run. */
  on?: string;
  /** Or the text of the comment to answer. */
  replyTo?: string;
  /** Only looks at and after the last of these, such as a heading. */
  after?: string | string[];
}

const all = (root: Document | Element, name: string) => Array.from(root.getElementsByTagNameNS("*", name));
const get = (el: Element | undefined, name: string) => Array.from(el?.attributes ?? []).find((one) => one.localName === name)?.value;
const wordsOf = (el: Element) => all(el, "t").map((t) => t.textContent).join("");

/** Edits the document and its comments together. */
export class CommentedFile {
  readonly document: Document;
  private readonly files: Record<string, Uint8Array>;
  private readonly parts = new Map<Part, Document>();
  private count = 0;

  constructor(file: Uint8Array) {
    this.files = unzipSync(file);
    this.document = this.parse("word/document.xml");
    for (const name of Object.keys(PARTS) as Part[]) {
      const { root, ns, relationship } = PARTS[name];
      const path = `word/${name}.xml`;
      if (!this.files[path]) {
        this.files[path] = strToU8(`<${root} xmlns:${root.split(":")[0]}="${ns}"/>`);
        this.insert("[Content_Types].xml", "</Types>", `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`);
        this.insert("word/_rels/document.xml.rels", "</Relationships>", `<Relationship Id="own-${name}" Type="${relationship}" Target="${name}.xml"/>`);
      }
      this.parts.set(name, this.parse(path));
    }
    this.count = Math.max(100, ...all(this.parts.get("comments")!, "comment").map((el) => Number(get(el, "id"))));
  }

  private parse = (path: string) => new DOMParser().parseFromString(strFromU8(this.files[path]!), "text/xml");
  private insert = (path: string, end: string, xml: string) => (this.files[path] = strToU8(strFromU8(this.files[path]!).replace(end, () => xml + end)));

  /** Something whose words include these, after other words. */
  find(name: string, words: string, after: string | string[] = []): Element {
    const everything = Array.from(this.document.getElementsByTagName("*"));
    let from = 0;
    for (const one of [after].flat()) {
      from = everything.findIndex((el, i) => i > from && el.localName === "p" && wordsOf(el).includes(one));
      if (from < 0) throw new Error(`“${one}” isn't there`);
    }
    const found = everything.find((el, i) => i >= from && el.localName === name && wordsOf(el).includes(words));
    if (!found) throw new Error(`“${words}” isn't there`);
    return found;
  }

  say({ text, author = "Ana Lark", date = "2026-02-01T09:00:00Z", dateUtc = "2026-02-01T14:00:00Z", on, replyTo, after }: Said): this {
    if (replyTo !== undefined) {
      const texts = new Map(all(this.parts.get("comments")!, "comment").map((el) => [get(el, "id"), el]));
      const everything = Array.from(this.document.getElementsByTagName("*"));
      const from = after === undefined ? 0 : everything.indexOf(this.find("p", "", after));
      const mark = everything.find((el, i) => i >= from && el.localName === "commentReference" && wordsOf(texts.get(get(el, "id"))!) === replyTo);
      if (!mark) throw new Error(`There is no comment “${replyTo}”`);
      return this.answer(mark, { text, author, date, dateUtc });
    }
    const id = String(++this.count);
    const run = this.find("r", on!, after);
    const [first, ...rest] = wordsOf(run).split(on!);
    const pieces = [first!, on!, rest.join(on!)].map((words) => {
      const copy = run.cloneNode(true) as Element;
      all(copy, "t").slice(1).forEach((el) => copy.removeChild(el));
      all(copy, "t")[0]!.textContent = words;
      all(copy, "t")[0]!.setAttribute("xml:space", "preserve");
      return words ? copy : undefined;
    });
    this.surround(run, pieces, id);
    this.write(id, { text, author, date, dateUtc });
    return this;
  }

  /** Comments on something whole, such as a picture's run. */
  sayOn(run: Element, { text, author = "Ana Lark", date = "2026-02-01T09:00:00Z", dateUtc = "2026-02-01T14:00:00Z" }: Said): this {
    const id = String(++this.count);
    this.surround(run, [undefined, run.cloneNode(true) as Element, undefined], id);
    this.write(id, { text, author, date, dateUtc });
    return this;
  }

  private surround(run: Element, [before, on, after]: (Element | undefined)[], id: string): void {
    const mark = this.make("r");
    mark.appendChild(this.make("commentReference", id));
    for (const el of [before, this.make("commentRangeStart", id), on, this.make("commentRangeEnd", id), mark, after]) if (el) run.parentNode!.insertBefore(el, run);
    run.parentNode!.removeChild(run);
  }

  private make(name: string, id?: string): Element {
    const el = this.document.createElementNS(W, `w:${name}`);
    if (id) el.setAttributeNS(W, "w:id", id);
    return el;
  }

  /** Word makes up a random one, which no other comment in the file has. */
  private newDurableId(): string {
    const used = new Set(all(this.parts.get("commentsIds")!, "commentId").map((el) => get(el, "durableId")));
    let id = 0x50000000 + this.count;
    while (used.has(id.toString(16).toUpperCase())) id += 1;
    return id.toString(16).toUpperCase();
  }

  private paraIdOf = (comment: Element) => get(all(comment, "p").at(-1), "paraId")!;
  private about = (part: Part, key: string, value: string | undefined) => Array.from(this.parts.get(part)!.documentElement!.childNodes).find((el) => get(el as Element, key) === value) as Element | undefined;

  private write(id: string, { text, author, date, dateUtc }: Required<Pick<Said, "text" | "author" | "date" | "dateUtc">>, parent?: string): void {
    const paraId = (0x30000000 + Number(id)).toString(16).toUpperCase();
    const durableId = this.newDurableId();
    const add = (part: Part, name: string, values: Record<string, string | undefined>) => {
      const [prefix] = PARTS[part].root.split(":");
      const el = this.parts.get(part)!.createElementNS(PARTS[part].ns, `${prefix}:${name}`);
      for (const [key, value] of Object.entries(values)) if (value !== undefined) el.setAttributeNS(PARTS[part].ns, `${prefix}:${key}`, value);
      this.parts.get(part)!.documentElement!.appendChild(el);
      return el;
    };
    const comment = add("comments", "comment", { id, author, date, initials: "AL" });
    for (const [i, line] of text.split("\n").entries()) {
      const [p, r, t] = ["p", "r", "t"].map((name) => comment.ownerDocument!.createElementNS(W, `w:${name}`)) as [Element, Element, Element];
      t.textContent = line;
      r.appendChild(t);
      p.appendChild(r);
      if (i === text.split("\n").length - 1) p.setAttributeNS(W14, "w14:paraId", paraId);
      comment.appendChild(p);
    }
    add("commentsExtended", "commentEx", { paraId, paraIdParent: parent, done: "0" });
    add("commentsIds", "commentId", { paraId, durableId });
    add("commentsExtensible", "commentExtensible", { durableId, dateUtc });
  }

  /** Copies something and puts the copy below it, or somewhere else. Word gives each comment in it new IDs, and keeps its author, time and text. */
  copy(original: Element, before: Element | null = original.nextSibling as Element | null, into = (before ?? original).parentNode as Element): Element {
    const copy = original.cloneNode(true) as Element;
    for (const name of ["bookmarkStart", "bookmarkEnd"]) all(copy, name).forEach((el) => el.parentNode!.removeChild(el));
    const copied = all(copy, "commentReference").map((mark) => {
      const old = get(mark, "id")!;
      const comment = all(this.parts.get("comments")!, "comment").find((el) => get(el, "id") === old)!;
      return { old, comment, id: String(++this.count), paraId: this.paraIdOf(comment) };
    });
    // A reply can be before the comment that it answers.
    const paraIds = new Map(copied.map(({ paraId, id }) => [paraId, (0x30000000 + Number(id)).toString(16).toUpperCase()]));
    for (const { old, comment, id, paraId } of copied) {
      const twin = comment.cloneNode(true) as Element;
      const own = paraIds.get(paraId)!;
      const durableId = this.newDurableId();
      twin.setAttributeNS(W, "w:id", id);
      all(twin, "p").at(-1)!.setAttributeNS(W14, "w14:paraId", own);
      comment.parentNode!.appendChild(twin);
      const oldDurable = get(this.about("commentsIds", "paraId", paraId), "durableId");
      const put = (part: Part, item: Element | undefined, values: Record<string, string>) => {
        if (!item) return;
        const el = item.cloneNode(true) as Element;
        for (const one of Array.from(el.attributes)) if (values[one.localName!]) one.value = values[one.localName!]!;
        this.parts.get(part)!.documentElement!.appendChild(el);
      };
      const extended = this.about("commentsExtended", "paraId", paraId);
      const parent = get(extended, "paraIdParent");
      put("commentsExtended", extended, { paraId: own, ...(parent && { paraIdParent: paraIds.get(parent) ?? parent }) });
      put("commentsIds", this.about("commentsIds", "paraId", paraId), { paraId: own, durableId });
      put("commentsExtensible", this.about("commentsExtensible", "durableId", oldDurable), { durableId });
      for (const el of ["commentRangeStart", "commentRangeEnd", "commentReference"].flatMap((name) => all(copy, name))) if (get(el, "id") === old) el.setAttributeNS(W, "w:id", id);
    }
    into.insertBefore(copy, before);
    return copy;
  }

  /** Answers the comment that this mark is for. */
  answer(mark: Element, { text, author = "Ana Lark", date = "2026-02-01T09:00:00Z", dateUtc = "2026-02-01T14:00:00Z" }: Said): this {
    const id = String(++this.count);
    const run = mark.parentNode as Element;
    const start = all(this.document, "commentRangeStart").find((el) => get(el, "id") === get(mark, "id"));
    if (start) start.parentNode!.insertBefore(this.make("commentRangeStart", id), start.nextSibling);
    if (start) run.parentNode!.insertBefore(this.make("commentRangeEnd", id), run.nextSibling);
    const own = this.make("r");
    own.appendChild(this.make("commentReference", id));
    run.parentNode!.insertBefore(own, start ? run.nextSibling!.nextSibling : run.nextSibling);
    const comment = all(this.parts.get("comments")!, "comment").find((el) => get(el, "id") === get(mark, "id"))!;
    this.write(id, { text, author, date, dateUtc }, this.paraIdOf(comment));
    return this;
  }

  /** Deletes something. Word deletes the comments in it too. */
  remove(el: Element): void {
    const ids = all(el, "commentReference").map((mark) => get(mark, "id"));
    for (const comment of all(this.parts.get("comments")!, "comment")) if (ids.includes(get(comment, "id"))) comment.parentNode!.removeChild(comment);
    el.parentNode!.removeChild(el);
  }

  /** Gives the second mark of a comment one of its own, and deletes the comments without a mark. */
  tidy(): void {
    const seen = new Set<string>();
    const twins = new Map<string, string>();
    for (const el of Array.from(this.document.getElementsByTagName("*")).filter(({ localName }) => localName === "commentReference")) {
      const id = get(el, "id")!;
      if (!seen.has(id)) seen.add(id);
      else {
        // The ranges of a copy don't matter here, and a mark alone is a comment too.
        const run = el.parentNode as Element;
        const holder = this.make("p");
        holder.appendChild(run.cloneNode(true));
        const copy = this.copy(holder, run, run.parentNode as Element);
        const mark = all(copy, "commentReference")[0]!;
        twins.set(get(mark, "id")!, id);
        seen.add(get(mark, "id")!);
        run.parentNode!.insertBefore(copy.firstChild!, run);
        copy.parentNode!.removeChild(copy);
        run.parentNode!.removeChild(run);
      }
    }
    for (const name of ["commentRangeStart", "commentRangeEnd"]) {
      const ids = new Set<string>();
      for (const el of all(this.document, name)) {
        const id = get(el, "id")!;
        if (ids.has(id) || !seen.has(id)) el.parentNode!.removeChild(el);
        ids.add(id);
      }
    }
    for (const comment of all(this.parts.get("comments")!, "comment")) if (!seen.has(get(comment, "id")!)) comment.parentNode!.removeChild(comment);
  }

  /** The XML of the parts can be changed at the end. */
  save(edit: (name: string, xml: string) => string = (_, xml) => xml): Uint8Array {
    const write = (name: string, document: Document) => (this.files[name] = strToU8(edit(name, new XMLSerializer().serializeToString(document))));
    write("word/document.xml", this.document);
    for (const [name, part] of this.parts) write(`word/${name}.xml`, part);
    return zipSync(this.files);
  }
}

/** Adds comments and answers, one after the other. */
export const sayIn = (file: Uint8Array, ...said: Said[]) => said.reduce((open, one) => open.say(one), new CommentedFile(file)).save();

/** What Word makes of a file whose text someone moved, copied or deleted: a copied comment gets IDs of its own, and one without a mark is gone. */
export function tidyComments(file: Uint8Array): Uint8Array {
  const open = new CommentedFile(file);
  open.tidy();
  return open.save();
}
