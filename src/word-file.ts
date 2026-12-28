import { DOMParser, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/** Reads the XML parts of a Word file, following the links between them. */
export class WordFile {
  readonly document: Document;
  private readonly documentPath: string;

  constructor(private readonly files: Record<string, Uint8Array>) {
    this.documentPath = this.target("", "officeDocument")!;
    this.document = this.parse(this.documentPath);
  }

  static open(bytes: Uint8Array): WordFile {
    return new WordFile(unzipSync(bytes, { filter: (file) => /\.(xml|rels)$/i.test(file.name) }));
  }

  /** A part the main document links to, such as "footnotes" or "settings". */
  related(kind: string): Document | undefined {
    const path = this.target(this.documentPath, kind);
    return path === undefined ? undefined : this.parse(path);
  }

  private target(source: string, kind: string): string | undefined {
    const folder = source.slice(0, source.lastIndexOf("/") + 1);
    const rels = this.parse(`${folder}_rels/${source.slice(folder.length)}.rels`);
    const link = Array.from(rels.getElementsByTagName("Relationship")).find((el) =>
      el.getAttribute("Type")?.endsWith(`/${kind}`),
    );
    const target = link?.getAttribute("Target");
    if (!target) return undefined;
    return target.startsWith("/") ? target.slice(1) : folder + target;
  }

  private parse(path: string): Document {
    return new DOMParser().parseFromString(strFromU8(this.files[path]!), "text/xml");
  }
}

export const isW = (el: Element, name: string) => el.namespaceURI === W && el.localName === name;
export const attr = (el: Element, name: string) => el.getAttributeNS(W, name);
export const childElements = (el: Element) =>
  Array.from(el.childNodes).filter((node): node is Element => node.nodeType === 1);
export const elements = (root: Document | Element, name: string) => Array.from(root.getElementsByTagNameNS(W, name));
