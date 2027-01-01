import { DOMParser, XMLSerializer, type Element } from "@xmldom/xmldom";
import { strToU8 } from "fflate";
import { unwrap } from "./accept-changes";
import { ENTRY_BOOKMARK, INDEX, type Bookmarks } from "./bookmarks";
import type { Previous } from "./carry-over";
import type { WrittenComments } from "./comment-writer";
import { readHeadingBookmark, readMarkerName } from "./markers";
import { escape } from "./markup";
import { pointReferences, referenceTargets } from "./word-references";
import { recordsColors } from "./record";
import { commentMarks, readCommentedWords } from "./sub-doc-comments";
import { attr, childElements, elements, findW, isW, RELATIONSHIPS, valOf, W, type Link } from "./word-file";

const OLD_OFFICE = "urn:schemas-microsoft-com:office:office";
const WORD_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const COMPATIBILITY = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const PACKAGE_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships";

/** The parts that what people added can depend on without a link of its own, such as the numbers of a list. */
const SHARED_PARTS = ["numbering", "theme", "footnotes", "endnotes", "webSettings"];
/** What means nothing in the new file, or would change its pages. */
const LEFT_OUT = /^(?:commentRangeStart|commentRangeEnd|commentReference|proofErr|lastRenderedPageBreak|sectPr|dataBinding)$/;

interface NewPart {
  path: string;
  type?: string;
}

/**
 * Copies what people put in the previous sub doc to the new one as Word stored it, with the files, styles and lists it
 * depends on. The pictures' files stay the same, byte for byte.
 */
export class CarriedFile {
  readonly hasColorHistory: boolean;
  readonly files: Record<string, Uint8Array> = {};
  /** The type of each file that was copied. */
  readonly types: NewPart[] = [];
  private readonly links = new Map<string, Link>();
  private readonly used = new Map<string, string>();
  private readonly copied = new Map<string, string>();
  /** Styles of the previous sub doc that the new one has under another ID, because Word makes its own IDs when it saves. */
  private readonly styleIds = new Map<string, string>();
  private readonly newStyles: Element[] = [];
  private readonly serializer = new XMLSerializer();
  private readonly namespaces: [prefix: string, uri: string][];
  private readonly toolNamespaces: [prefix: string, uri: string][];
  private drawingId = 0;

  constructor(private readonly previous: Previous, private readonly bookmarks: Bookmarks, private readonly newId: () => number, toolStyles: string, private readonly rootTag: string, private readonly comments: Pick<WrittenComments, "startedOn">) {
    const { file } = previous;
    this.hasColorHistory = recordsColors(previous);
    for (const link of file.linksOf()) this.links.set(link.id, link);

    const nameOf = (style: Element) => (valOf(style, "name") ?? "").toLowerCase();
    const idOf = (style: Element) => attr(style, "styleId") ?? "";
    const own = new Map(elements(new DOMParser().parseFromString(toolStyles, "text/xml"), "style").map((style) => [nameOf(style), idOf(style)]));
    const ownIds = new Set(own.values());
    const old = file.related("styles");
    const styles = old ? elements(old, "style") : [];
    const takenIds = new Set([...ownIds, ...styles.map(idOf)]);
    const takenNames = new Set(styles.map(nameOf));
    for (const style of styles) {
      const id = own.get(nameOf(style));
      // Before 0.19 a style with one of these names could only have been a person's own.
      const collision = !this.hasColorHistory && ["PreviousText", "CurrentText", "ChangedReference"].includes(id ?? "");
      if (id !== undefined && !collision) this.styleIds.set(idOf(style), id);
      else {
        const copy = style.cloneNode(true) as Element;
        if (collision) {
          let name = valOf(style, "name")!;
          do name += " (carried)"; while (takenNames.has(name.toLowerCase()));
          takenNames.add(name.toLowerCase());
          findW(copy, "name")!.setAttributeNS(W, "w:val", name);
        }
        if (ownIds.has(idOf(style))) {
          let next = idOf(style);
          do next += "Carried"; while (takenIds.has(next));
          takenIds.add(next);
          this.styleIds.set(idOf(style), next);
        }
        this.newStyles.push(copy);
      }
    }
    for (const style of this.newStyles) {
      this.renameStyles(style);
      const id = this.styleIds.get(idOf(style));
      if (id) style.setAttributeNS(W, "w:styleId", id);
      // The other style of the pair is the tool's, which has no such link back.
      const link = findW(style, "link");
      if (link && ownIds.has(attr(link, "val") ?? "")) style.removeChild(link);
    }

    // What Word stored can name a namespace that only the start of the file declares.
    this.toolNamespaces = Array.from(rootTag.matchAll(/xmlns:(\w+)="([^"]*)"/g), ([, prefix, uri]) => [prefix!, uri!]);
    const taken = new Set(this.toolNamespaces.map(([prefix]) => prefix));
    this.namespaces = Array.from(file.document.documentElement!.attributes).flatMap((one): [string, string][] =>
      one.namespaceURI === XMLNS && one.localName !== "xmlns" && !taken.has(one.localName!) ? [[one.localName!, one.value]] : [],
    );
  }

  /** The declarations for the start of the new document. */
  get declarations(): string {
    return this.namespaces.map(([prefix, uri]) => ` xmlns:${prefix}="${escape(uri)}"`).join("");
  }

  /** The prefixes that older versions of Word can leave out. */
  get ignorable(): string[] {
    const listed = this.previous.file.document.documentElement!.getAttributeNS(COMPATIBILITY, "Ignorable")?.split(/\s+/) ?? [];
    return listed.filter((prefix) => this.namespaces.some(([one]) => one === prefix));
  }

  get styles(): string {
    return this.newStyles.map((style) => this.toXml(style)).join("");
  }

  /** The links of the new document to what was copied. */
  get relationships(): string {
    const shared = SHARED_PARTS.flatMap((kind) => {
      const link = [...this.links.values()].find((one) => one.type === `${RELATIONSHIPS}/${kind}` && !one.isExternal);
      const path = link && this.copy(link.target, `word/${kind}.xml`);
      return path ? [toRelationship({ id: `shared${kind}`, type: link.type, target: `/${path}`, isExternal: false })] : [];
    });
    return [...this.used].map(([id, newId]) => toRelationship({ ...this.withNewTarget(this.links.get(id)!), id: newId })).concat(shared).join("");
  }

  /** The XML of things from the previous sub doc. Word needs a paragraph after a table, and between two of them. */
  blocks(elements: Element[]): string {
    return this.preparedBlocks(this.prepare(elements));
  }

  private preparedBlocks(copies: Element[]): string {
    return copies.map((copy, i) => this.toXml(copy) + (isW(copy, "tbl") && (!copies[i + 1] || isW(copies[i + 1]!, "tbl")) ? "<w:p/>" : "")).join("");
  }

  /**
   * Points links at the entries that they went to. Word puts a bookmark of its own on a heading when someone links to it,
   * and the new heading doesn't have it.
   */
  withLinks(body: string): string {
    // Only now do we know which of people's own bookmarks survived the round.
    if (body.includes("fldSimple") || body.includes("instrText")) {
      const xml = this.rootTag + this.declarations + ">" + body + "</w:document>";
      const root = new DOMParser().parseFromString(xml, "text/xml").documentElement!;
      pointReferences(root, referenceTargets(this.previous, this.bookmarks, root));
      const result = this.serializer.serializeToString(root);
      body = result.slice(result.indexOf(">") + 1, result.lastIndexOf("</w:document>"));
    }
    const names = new Set(Array.from(body.matchAll(/<w:bookmarkStart [^>]*w:name="([^"]*)"/g), ([, name]) => name!.toLowerCase()));
    return body.replace(/(<w:hyperlink [^>]*w:anchor=")([^"]*)"/g, (all, start: string, anchor: string) => {
      const name = names.has(anchor.toLowerCase()) ? undefined : this.bookmarks.nameFor(this.previous.bookmarked.get(anchor.toLowerCase()) ?? "");
      return name ? `${start}${name}"` : all;
    });
  }

  /** The XML of lines of a table. */
  rows = (lines: Element[]) => this.prepare(lines).map((line) => this.toXml(line)).join("");

  /** A Word field can start on the first line of Notes and end on another. */
  field(start: string, paragraph: Element, following: Element[]): string {
    const [copy, ...more] = this.prepare([paragraph, ...following]) as [Element, ...Element[]];
    const settings = findW(copy, "pPr");
    const rest = childElements(copy).filter((el) => el !== settings);
    return `<w:p>${settings ? this.toXml(settings) : ""}${start}${rest.map((el) => this.toXml(el)).join("")}</w:p>` + this.preparedBlocks(more);
  }

  /** The background of a cell. */
  background = (shd: Element | undefined) => (shd ? this.toXml(shd) : "");

  /** Makes copies that fit in the new file. */
  private prepare(originals: Element[]): Element[] {
    const holder = originals[0]?.ownerDocument!.createElementNS(W, "w:body");
    if (!holder) return [];
    for (const original of originals) holder.appendChild(original.cloneNode(true));

    const all = Array.from(holder.getElementsByTagName("*"));
    this.keepComments(holder);
    for (const el of all) if (isW(el, el.localName!) && LEFT_OUT.test(el.localName!)) el.parentNode?.removeChild(el);
    const fieldParts = elements(holder, "fldChar").map((el) => attr(el, "fldCharType"));
    if (fieldParts.filter((type) => type === "begin").length !== fieldParts.filter((type) => type === "end").length) {
      // Part of a field would take in everything after it.
      for (const el of [...elements(holder, "fldChar"), ...elements(holder, "instrText")]) el.parentNode!.removeChild(el);
    }
    this.renameStyles(holder);
    // A correction can keep a whole line from the last draft, including its comparison styles.
    for (const style of elements(holder, "rStyle")) {
      const id = attr(style, "val");
      if (id === "ChangedReference") style.setAttributeNS(W, "w:val", "CrossReference");
      if (id === "CurrentText" || id === "PreviousText") style.parentNode!.removeChild(style);
    }
    this.renameBookmarks(holder);

    for (const sdt of elements(holder, "sdt")) {
      const settings = findW(sdt, "sdtPr");
      if (settings && readMarkerName(valOf(settings, "tag"))) {
        unwrap(findW(sdt, "sdtContent") ?? sdt);
        childElements(sdt).filter((el) => isW(el, "sdtPr") || isW(el, "sdtEndPr")).forEach((el) => sdt.removeChild(el));
        unwrap(sdt);
      } else if (settings) {
        const id = findW(settings, "id");
        if (id) id.setAttributeNS(W, "w:val", String(this.newId()));
      }
    }
    for (const el of Array.from(holder.getElementsByTagNameNS(WORD_DRAWING, "docPr"))) el.setAttribute("id", String(10000 + ++this.drawingId));
    for (const el of all) this.copyLinks(el);
    return childElements(holder);
  }

  /** Puts the comments that people started back on what they were on. The marks of all the others are left out. */
  private keepComments(holder: Element): void {
    const marks = commentMarks(holder);
    if (marks.length === 0) return;
    const wordsOf = readCommentedWords(holder);
    const starts = new Map(elements(holder, "commentRangeStart").map((el) => [attr(el, "id"), el]));
    for (const { el, id } of marks) {
      const xml = this.comments.startedOn(id, (words) => words !== wordsOf.get(id));
      if (!xml) continue;
      const mark = el.parentNode as Element;
      const insert = (xml: string, before: Element) => {
        const parsed = new DOMParser().parseFromString(`<w:p xmlns:w="${W}">${xml}</w:p>`, "text/xml").documentElement!;
        for (const one of childElements(parsed)) before.parentNode!.insertBefore(holder.ownerDocument!.importNode(one, true), before);
      };
      insert(xml.start, starts.get(id) ?? mark);
      insert(xml.end, mark);
    }
  }

  private renameStyles(root: Element): void {
    for (const el of ["pStyle", "rStyle", "tblStyle", "basedOn", "next", "link"].flatMap((name) => elements(root, name))) {
      const id = this.styleIds.get(attr(el, "val") ?? "");
      if (id) el.setAttributeNS(W, "w:val", id);
    }
  }

  /** Keeps the bookmarks that people made, and points links at the entries where those are now. */
  private renameBookmarks(holder: Element): void {
    const ends = new Map(elements(holder, "bookmarkEnd").map((el) => [attr(el, "id"), el]));
    for (const start of elements(holder, "bookmarkStart")) {
      const name = attr(start, "name") ?? "";
      const end = ends.get(attr(start, "id"));
      ends.delete(attr(start, "id"));
      const isTools = name === INDEX || name === "_GoBack" || ENTRY_BOOKMARK.test(name) || readMarkerName(name) || readHeadingBookmark(name);
      if (isTools || !end) for (const el of [start, end]) el?.parentNode!.removeChild(el);
      else {
        const id = String(this.bookmarks.newId());
        for (const el of [start, end]) el.setAttributeNS(W, "w:id", id);
      }
    }
    for (const end of ends.values()) end.parentNode!.removeChild(end);
    for (const link of elements(holder, "hyperlink")) {
      const [, position] = ENTRY_BOOKMARK.exec(attr(link, "anchor") ?? "") ?? [];
      const name = position && this.bookmarks.nameFor(this.previous.footnoteIds[Number(position) - 1] ?? "");
      if (name) link.setAttributeNS(W, "w:anchor", name);
    }
  }

  /** Copies the files that an element links to, such as a picture's. */
  private copyLinks(el: Element): void {
    for (const one of Array.from(el.attributes)) {
      if (one.namespaceURI !== RELATIONSHIPS && !(one.namespaceURI === OLD_OFFICE && one.localName === "relid")) continue;
      const link = this.links.get(one.value);
      if (!link || (!link.isExternal && !this.previous.file.partAt(link.target))) {
        if (one.value) el.removeAttributeNode(one);
        continue;
      }
      if (!this.used.has(one.value)) this.used.set(one.value, `carried${this.used.size + 1}`);
      one.value = this.used.get(one.value)!;
    }
  }

  private withNewTarget(link: Link): Link {
    return link.isExternal ? link : { ...link, target: `/${this.copy(link.target) ?? link.target}` };
  }

  /** Copies a file with everything it links to, and gives its new place. */
  private copy(path: string, newPath?: string): string | undefined {
    const part = this.previous.file.partAt(path);
    if (!part) return undefined;
    const known = this.copied.get(path);
    if (known) return known;
    const folder = path.slice(0, path.lastIndexOf("/") + 1);
    const target = newPath ?? `${folder}carried${this.copied.size + 1}${/\.\w+$/.exec(path)?.[0] ?? ""}`;
    this.copied.set(path, target);
    this.files[target] = part.bytes;
    this.types.push({ path: target, type: part.type });
    const links = this.previous.file.linksOf(path);
    if (links.length > 0) {
      const [, inFolder, name] = /^(.*\/)?([^/]+)$/.exec(target)!;
      const xml = links.map((link) => toRelationship(this.withNewTarget(link))).join("");
      this.files[`${inFolder ?? ""}_rels/${name}.rels`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">${xml}</Relationships>`);
    }
    return target;
  }

  /** The start of the file already declares most namespaces, and repeating them on every element would double its size. */
  private toXml(el: Element): string {
    let xml = this.serializer.serializeToString(el);
    for (const [prefix, uri] of [...this.toolNamespaces, ...this.namespaces]) {
      const declared = new Set(Array.from(xml.matchAll(new RegExp(` xmlns:${prefix}="([^"]*)"`, "g")), ([, one]) => one));
      if (declared.size === 1 && declared.has(escape(uri))) xml = xml.replaceAll(` xmlns:${prefix}="${escape(uri)}"`, "");
    }
    return xml;
  }
}

const toRelationship = ({ id, type, target, isExternal }: Link) =>
  `<Relationship Id="${escape(id)}" Type="${escape(type)}" Target="${escape(target)}"${isExternal ? ' TargetMode="External"' : ""}/>`;
