/** Finds what people put in a sub doc, and checks that Word can use it all, without using any of the tool's own code. */
import { createHash } from "node:crypto";
import { DOMParser, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const parse = (bytes: Uint8Array) => new DOMParser().parseFromString(strFromU8(bytes), "text/xml");
const all = (node: Document | Element, name: string) => Array.from(node.getElementsByTagNameNS(W, name));
const every = (node: Document | Element, name = "*") => Array.from(node.getElementsByTagNameNS("*", name));
const w = (el: Element | undefined, name: string) => el?.getAttributeNS(W, name) ?? undefined;
/** Inside a deletion that someone made with Track Changes on. */
const isDeleted = (el: Element): boolean => {
  for (let at = el.parentNode as Element | null; at?.localName; at = at.parentNode as Element | null) if (at.localName === "del" || at.localName === "moveFrom") return true;
  return false;
};

/** The file that a link goes to, as a path in the Word file or an address on the web. */
function targetsOf(files: Record<string, Uint8Array>, path: string): Map<string, { target: string; isExternal: boolean }> {
  const [, folder = "", name] = /^(.*\/)?([^/]+)$/.exec(path)!;
  const links = files[`${folder}_rels/${name}.rels`];
  return new Map(
    (links ? every(parse(links), "Relationship") : []).map((el) => {
      const target = el.getAttribute("Target")!;
      const isExternal = el.getAttribute("TargetMode") === "External";
      return [el.getAttribute("Id")!, { target: isExternal ? target : new URL(target, `file:///${folder}`).pathname.slice(1), isExternal }];
    }),
  );
}

export interface SeenPicture {
  /** Stands for the bytes of its file. */
  hash: string;
  /** As Word stores them, such as "2743200 x 1371600". */
  size: string;
  crop: string;
  turn: string;
}

/** Every picture that people can see, in order. */
export function readPictures(subDoc: Uint8Array): SeenPicture[] {
  const files = unzipSync(subDoc);
  const targets = targetsOf(files, "word/document.xml");
  return every(parse(files["word/document.xml"]!), "blip").filter((blip) => !isDeleted(blip)).map((blip) => {
    const id = blip.getAttributeNS(R, "embed")!;
    const link = targets.get(id);
    if (!link || !files[link.target]) throw new Error(`The picture ${id} has no file`);
    let drawing = blip.parentNode as Element;
    while (drawing.localName !== "drawing") drawing = drawing.parentNode as Element;
    const [extent, crop, turned] = [every(drawing, "extent")[0]!, every(drawing, "srcRect")[0], every(drawing, "xfrm")[0]];
    return {
      hash: createHash("sha256").update(files[link.target]!).digest("hex"),
      size: `${extent.getAttribute("cx")} x ${extent.getAttribute("cy")}`,
      crop: ["l", "t", "r", "b"].map((side) => crop?.getAttribute(side) ?? "0").join(),
      turn: turned?.getAttribute("rot") ?? "0",
    };
  });
}

/** The words of every paragraph from the first entry on, also in tables and text boxes. A paragraph without words isn't there. */
export function readWords(subDoc: Uint8Array): string[] {
  const document = parse(unzipSync(subDoc)["word/document.xml"]!);
  const paragraphs = every(document, "p").filter((el) => el.namespaceURI === W && !every(el, "Fallback").includes(el));
  const own = (p: Element) =>
    all(p, "t").filter((el) => {
      let at = el.parentNode as Element;
      while (!(at.namespaceURI === W && at.localName === "p")) at = at.parentNode as Element;
      return at === p && !isDeleted(el);
    });
  const words = paragraphs.map((p) => own(p).map((el) => el.textContent).join("").replace(/\s+/g, " ").trim());
  return words.slice(Math.max(words.lastIndexOf("All footnotes"), 0)).filter(Boolean);
}

/** Everything that would make Word leave something out, or call the file damaged. It is empty if the file is right. */
export function findDamage(subDoc: Uint8Array): string[] {
  const files = unzipSync(subDoc);
  const document = parse(files["word/document.xml"]!);
  const damage: string[] = [];

  const types = parse(files["[Content_Types].xml"]!);
  const extensions = every(types, "Default").map((el) => el.getAttribute("Extension")!.toLowerCase());
  const names = every(types, "Override").map((el) => el.getAttribute("PartName")!);
  for (const [kind, some] of [["extension", extensions], ["part name", names]] as const) damage.push(...repeated(some).map((one) => `The ${kind} ${one} has two types`));
  damage.push(...names.filter((name) => !files[name.slice(1)]).map((name) => `There is no ${name}`));
  for (const path of Object.keys(files)) {
    if (path !== "[Content_Types].xml" && !names.includes(`/${path}`) && !extensions.includes(path.split(".").at(-1)!.toLowerCase())) damage.push(`${path} has no type`);
    if (!/\.(?:xml|rels)$/.test(path)) continue;
    const xml = parse(files[path]!);
    if (path.endsWith(".rels")) {
      damage.push(...repeated(every(xml, "Relationship").map((el) => el.getAttribute("Id")!)).map((id) => `${path} has ${id} twice`));
      continue;
    }
    const targets = targetsOf(files, path);
    for (const { target, isExternal } of targets.values()) if (!isExternal && !files[target]) damage.push(`${path} links to ${target}, which isn't there`);
    for (const el of every(xml)) {
      for (const one of Array.from(el.attributes)) if (one.namespaceURI === R && !targets.has(one.value)) damage.push(`${path} has no link ${one.value}, for ${el.nodeName}`);
    }
  }

  const ids = (els: Element[], read: (el: Element) => string | null | undefined) => repeated(els.map((el) => read(el) ?? ""));
  damage.push(...ids(all(document, "bookmarkStart"), (el) => w(el, "id")).map((id) => `Two bookmarks have the ID ${id}`));
  damage.push(...ids(all(document, "bookmarkStart"), (el) => w(el, "name")?.toLowerCase()).map((name) => `Two bookmarks are named ${name}`));
  damage.push(...ids(every(document, "docPr"), (el) => el.getAttribute("id")).map((id) => `Two drawings have the ID ${id}`));
  damage.push(...ids(all(document, "sdtPr").flatMap((el) => all(el, "id")), (el) => w(el, "val")).map((id) => `Two controls have the ID ${id}`));

  const starts = all(document, "bookmarkStart").map((el) => w(el, "id")!).sort().join();
  if (starts !== all(document, "bookmarkEnd").map((el) => w(el, "id")!).sort().join()) damage.push("A bookmark has only one end");
  const places = new Set(all(document, "bookmarkStart").map((el) => w(el, "name")!.toLowerCase()));
  for (const link of all(document, "hyperlink")) {
    const anchor = w(link, "anchor");
    if (anchor && !places.has(anchor.toLowerCase())) damage.push(`A link goes to ${anchor}, which isn't there`);
  }
  for (const holder of ["body", "tc"].flatMap((name) => all(document, name))) {
    for (const el of Array.from(holder.childNodes as Iterable<Element>)) if (!/^(?:p|tbl|sdt|customXml|tcPr|sectPr|bookmarkStart|bookmarkEnd)$/.test(el.localName!)) damage.push(`${el.nodeName} isn't in a paragraph or a table`);
  }
  for (const cell of all(document, "tc")) if ((cell.lastChild as Element | null)?.localName !== "p") damage.push("A cell doesn't end with a paragraph");
  for (const name of ["del", "ins", "commentReference", "moveFrom", "moveTo"]) if (all(document, name).length > 0) damage.push(`It still has ${name}`);

  const styles = all(parse(files["word/styles.xml"]!), "style");
  damage.push(...ids(styles, (el) => w(el, "styleId")).map((id) => `Two styles have the ID ${id}`));
  damage.push(...ids(styles, (el) => w(all(el, "name")[0], "val")?.toLowerCase()).map((name) => `Two styles are named ${name}`));
  const styleIds = new Set(styles.map((el) => w(el, "styleId")));
  for (const el of ["pStyle", "rStyle", "tblStyle"].flatMap((name) => all(document, name))) if (!styleIds.has(w(el, "val"))) damage.push(`There is no style ${w(el, "val")}`);
  const lists = files["word/numbering.xml"] ? all(parse(files["word/numbering.xml"]), "num").map((el) => w(el, "numId")) : [];
  for (const el of all(document, "numId")) if (w(el, "val") !== "0" && !lists.includes(w(el, "val"))) damage.push(`There is no list ${w(el, "val")}`);
  return [...new Set(damage)];
}

const repeated = (some: string[]) => [...new Set(some.filter((one, i) => some.indexOf(one) !== i))];
