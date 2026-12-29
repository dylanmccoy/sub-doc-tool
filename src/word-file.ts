import { DOMParser, onErrorStopParsing, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { LeadError } from "./lead-error";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main";

const NOT_WORD = "This isn't a Word document. Select the article draft, saved as a Word Document (.docx).";

export const damaged = () =>
  new LeadError(
    "This Word file looks damaged, so no sub doc was made. Open it in Word, save a new copy as a Word Document " +
      "(.docx), then select that copy.",
  );

/** Reads the XML parts of a Word file, following the links between them. */
export class WordFile {
  readonly document: Document;
  private readonly documentPath: string;

  private constructor(private readonly files: Record<string, Uint8Array>) {
    const path = files["_rels/.rels"] && this.targets("", "officeDocument")[0];
    if (!path || !/\.xml$/i.test(path)) throw new LeadError(NOT_WORD);
    this.documentPath = path;
    this.document = this.parse(path);
    if (!isW(this.document.documentElement!, "document")) throw new LeadError(NOT_WORD);
  }

  static open(bytes: Uint8Array): WordFile {
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
      throw new LeadError(
        "This file is in an older format (.doc) or has a password. Open it in Word, remove any password, save it as a " +
          "Word Document (.docx), then select that copy.",
      );
    }
    if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new LeadError(NOT_WORD); // Word files are zip files: "PK"
    let files: Record<string, Uint8Array>;
    try {
      files = unzipSync(bytes, { filter: (file) => /\.(xml|rels)$/i.test(file.name) });
    } catch {
      throw damaged();
    }
    return new WordFile(files);
  }

  /** A part the main document links to, such as "footnotes" or "settings". */
  related(kind: string): Document | undefined {
    return this.allRelated(kind)[0];
  }

  allRelated(kind: string): Document[] {
    return this.targets(this.documentPath, kind).map((path) => this.parse(path));
  }

  private targets(source: string, kind: string): string[] {
    const folder = source.slice(0, source.lastIndexOf("/") + 1);
    const relsPath = `${folder}_rels/${source.slice(folder.length)}.rels`;
    if (!this.files[relsPath]) return [];
    return Array.from(this.parse(relsPath).getElementsByTagName("Relationship"))
      .filter((el) => el.getAttribute("Type")?.endsWith(`/${kind}`))
      .map((el) => el.getAttribute("Target") ?? "")
      .filter(Boolean)
      .map((target) => (target.startsWith("/") ? target.slice(1) : resolvePath(folder + target)));
  }

  private parse(path: string): Document {
    const bytes = this.files[path];
    if (!bytes) throw damaged();
    // Word's "Strict Open XML" format has the same contents under another name.
    const xml = strFromU8(bytes).replaceAll(STRICT_W, W);
    try {
      return new DOMParser({ onError: onErrorStopParsing }).parseFromString(xml, "text/xml");
    } catch {
      throw damaged();
    }
  }
}

/** Follows each ".." in a path, such as "word/../customXml/item1.xml". */
const resolvePath = (path: string) =>
  path
    .split("/")
    .reduce<string[]>((folders, name) => (name === ".." ? folders.slice(0, -1) : name === "." ? folders : [...folders, name]), [])
    .join("/");

export const isW = (el: Element, name: string) => el.namespaceURI === W && el.localName === name;
export const attr = (el: Element, name: string) => el.getAttributeNS(W, name);
export const childElements = (el: Element | undefined) =>
  Array.from(el?.childNodes ?? []).filter((node): node is Element => node.nodeType === 1);
export const findW = (el: Element | undefined, name: string) => childElements(el).find((child) => isW(child, name));
/** The w:val of a child element. */
export const valOf = (el: Element | undefined, name: string) => {
  const child = findW(el, name);
  return child ? attr(child, "val") : null;
};
export const elements = (root: Document | Element, name: string) => Array.from(root.getElementsByTagNameNS(W, name));
