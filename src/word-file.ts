import { DOMParser, onErrorStopParsing, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync } from "fflate";
import { LeadError } from "./lead-error";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const PACKAGE_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships";
const STRICT_OOXML = "http://purl.oclc.org/ooxml/";
const STRICT_RELATIONSHIPS = STRICT_OOXML + "officeDocument/relationships/";

const decodeCharRefs = (value: string) =>
  value.replace(/&#(?:(\d+)|x([0-9a-fA-F]+));/g, (raw, dec, hex) => {
    const code = dec ? Number.parseInt(dec, 10) : Number.parseInt(hex, 16);
    return code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : raw;
  });

/** Adapt Strict namespace declarations while preserving XML text and other attributes. */
function withUsualNames(xml: string): string {
  if (!xml.includes(STRICT_OOXML) && !xml.includes("&#")) return xml;
  // Consume comments, CDATA and processing instructions so that markup inside them stays literal.
  return xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<[^\s<>!?/](?:[^<>"']|"[^"]*"|'[^']*')*>/g, (tag) => {
    if (!tag.includes("xmlns") || tag.startsWith("<!") || tag.startsWith("<?")) return tag;
    if (!tag.includes(STRICT_OOXML) && !tag.includes("&#")) return tag;
    return tag.replace(/(\s+)([^\s=<>/]+)(\s*=\s*)(["'])([\s\S]*?)\4/g,
      (attribute, space, name, equals, quote, value) => {
        if (name !== "xmlns" && !name.startsWith("xmlns:")) return attribute;
        const decoded = decodeCharRefs(value);
        const usual = decoded.replace(/^http:\/\/purl\.oclc\.org\/ooxml\/(\w+)\/(\w+)$/, "http://schemas.openxmlformats.org/$1/2006/$2");
        return usual === decoded ? attribute : space + name + equals + quote + usual + quote;
      },
    );
  });
}

const notWord = (wanted: string) => new LeadError(`This isn't a Word document. Select the ${wanted}, saved as a Word Document (.docx).`);

export const damaged = () =>
  new LeadError(
    "This Word file looks damaged, so no sub doc was made. Open it in Word, save a new copy as a Word Document " +
      "(.docx), then select that copy.",
  );

export interface Link {
  id: string;
  type: string;
  target: string;
  isExternal: boolean;
}

/** Reads the XML parts of a Word file, following the links between them. */
export class WordFile {
  readonly document: Document;
  private readonly documentPath: string;
  private documentLinks?: Map<string, Link>;
  private contentTypes?: Element[];

  private constructor(private readonly files: Record<string, Uint8Array>, wanted: string) {
    const path = files["_rels/.rels"] && this.targets("", "officeDocument")[0];
    if (!path || !/\.xml$/i.test(path)) throw notWord(wanted);
    this.documentPath = path;
    this.document = this.parse(path);
    if (!isW(this.document.documentElement!, "document")) throw notWord(wanted);
  }

  /**
   * Messages ask for the wanted file by name. Pictures take much more memory than the rest, so they are left out unless
   * they are needed.
   */
  static open(bytes: Uint8Array, { wanted = "article draft", withPictures = false } = {}): WordFile {
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
      throw new LeadError(
        "This file is in an older format (.doc) or has a password. Open it in Word, remove any password, save it as a " +
          "Word Document (.docx), then select that copy.",
      );
    }
    if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw notWord(wanted); // Word files are zip files: "PK"
    let files: Record<string, Uint8Array>;
    try {
      files = unzipSync(bytes, { filter: (file) => withPictures || /\.(xml|rels)$/i.test(file.name) });
    } catch {
      throw damaged();
    }
    return new WordFile(files, wanted);
  }

  /** A part the main document links to, such as "footnotes" or "settings". */
  related(kind: string): Document | undefined {
    const [path] = this.targets(this.documentPath, kind);
    return path === undefined ? undefined : this.parse(path);
  }

  /** Every part of a kind, such as each "header". */
  allRelated = (kind: string): Document[] => this.targets(this.documentPath, kind).filter((path) => this.files[path]).map((path) => this.parse(path));

  /** The part of a kind that has these words in it. The others aren't read, because Word files can hold anyone's data. */
  relatedWith(kind: string, words: string): Document | undefined {
    const path = this.targets(this.documentPath, kind).find((one) => this.files[one] && strFromU8(this.files[one]).includes(words));
    return path === undefined ? undefined : this.parse(path);
  }

  /** A file that the main document links to by ID. It has no bytes if it isn't stored in the Word file. */
  linked(id: string): { target: string; bytes?: Uint8Array } | undefined {
    this.documentLinks ??= new Map(this.links(this.documentPath).map((link) => [link.id, link]));
    const link = this.documentLinks.get(id);
    return link && { target: link.target, bytes: link.isExternal ? undefined : this.files[link.target] };
  }

  /** The addresses that a part, such as "comments", links to on the web, by ID. */
  webLinks(kind?: string): Map<string, string> {
    const path = kind ? this.targets(this.documentPath, kind)[0] : this.documentPath;
    return new Map(path === undefined ? [] : this.links(path).flatMap(({ id, target, isExternal }) => (isExternal ? [[id, target]] : [])));
  }

  /** Every link of the main document, or of another part. */
  linksOf = (path = this.documentPath): Link[] => this.links(path);

  /** A part as it is stored, with its type. Only one in the "Strict" format changes, because the names in it have to fit the new file. */
  partAt(path: string): { bytes: Uint8Array; type?: string } | undefined {
    const stored = this.files[path];
    if (!stored) return undefined;
    const xml = /\.xml$/i.test(path) ? strFromU8(stored) : "";
    const usual = withUsualNames(xml);
    const bytes = usual === xml ? stored : strToU8(usual);
    this.contentTypes ??= this.files["[Content_Types].xml"] ? childElements(this.parse("[Content_Types].xml").documentElement!) : [];
    const types = this.contentTypes;
    const own = types.find((el) => el.getAttribute("PartName")?.toLowerCase() === `/${path}`.toLowerCase());
    const extension = path.slice(path.lastIndexOf(".") + 1).toLowerCase();
    const type = own ?? types.find((el) => el.getAttribute("Extension")?.toLowerCase() === extension);
    return { bytes, type: type?.getAttribute("ContentType") ?? undefined };
  }

  private targets(source: string, kind: string): string[] {
    return this.links(source)
      .filter((link) => link.type.endsWith(`/${kind}`) && !link.isExternal)
      .map((link) => link.target);
  }

  private links(source: string): Link[] {
    const folder = source.slice(0, source.lastIndexOf("/") + 1);
    const relsPath = `${folder}_rels/${source.slice(folder.length)}.rels`;
    if (!this.files[relsPath]) return [];
    return Array.from(this.parse(relsPath).getElementsByTagNameNS(PACKAGE_RELATIONSHIPS, "Relationship"))
      .filter((el) => el.getAttribute("Target"))
      .map((el) => {
        const target = el.getAttribute("Target")!;
        const isExternal = el.getAttribute("TargetMode") === "External";
        const type = el.getAttribute("Type") ?? "";
        return {
          id: el.getAttribute("Id") ?? "",
          type: type.startsWith(STRICT_RELATIONSHIPS) ? RELATIONSHIPS + "/" + type.slice(STRICT_RELATIONSHIPS.length) : type,
          target: isExternal ? target : target.startsWith("/") ? target.slice(1) : resolvePath(folder + target),
          isExternal,
        };
      });
  }

  private parse(path: string): Document {
    const bytes = this.files[path];
    if (!bytes) throw damaged();
    const xml = withUsualNames(strFromU8(bytes));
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
/** An attribute in any namespace, since each part about comments has its own. */
export const anyAttr = (el: Element, name: string) => Array.from(el.attributes).find((one) => one.localName === name)?.value;
/** The ID of the file or address that an element links to. */
export const linkId = (el: Element) => Array.from(el.attributes).find((one) => one.localName === "id" && one.namespaceURI?.endsWith("/relationships"))?.value;
export const RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const childElements = (el: Element | undefined) =>
  Array.from(el?.childNodes ?? []).filter((node): node is Element => node.nodeType === 1);
export const findW = (el: Element | undefined, name: string) => childElements(el).find((child) => isW(child, name));
/** The w:val of a child element. */
export const valOf = (el: Element | undefined, name: string) => {
  const child = findW(el, name);
  return child ? attr(child, "val") : null;
};
export const elements = (root: Document | Element, name: string) => Array.from(root.getElementsByTagNameNS(W, name));
