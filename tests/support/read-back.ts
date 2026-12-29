/** Reads a sub doc the way a person sees it in Word, without using any of the tool's own code. */
import { DOMParser, type Document, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

export interface SeenEntry {
  heading: string;
  /** Word shows it in the navigation pane. */
  inNavigation: boolean;
  startsNewPage: boolean;
  /** Paragraphs under each field name. */
  fields: Record<string, string[]>;
}

const all = (node: Document | Element, name: string) => Array.from(node.getElementsByTagNameNS(W, name));
const val = (el?: Element) => el?.getAttributeNS(W, "val") ?? null;

function seenText(par: Element, showFormatting: boolean): string {
  return all(par, "r")
    .map((run) => {
      const text = all(run, "t").map((el) => el.textContent ?? "").join("");
      const format = showFormatting ? Array.from(all(run, "rPr")[0]?.childNodes ?? [], (node) => formatName(node as Element)) : [];
      return format.length > 0 ? `{${format.join(" ")}:${text}}` : text;
    })
    .join("");
}

const formatName = (el: Element) => (val(el) === null ? el.localName! : `${el.localName}=${val(el)}`);

/** With showFormatting, formatted words look like "{i:See} {b smallCaps:Ledger}", in Word's own names. */
export function readBack(subDoc: Uint8Array, { showFormatting = false } = {}): SeenEntry[] {
  const files = unzipSync(subDoc);
  const part = (name: string) => new DOMParser().parseFromString(strFromU8(files[name]!), "text/xml");
  const styles = new Map(all(part("word/styles.xml"), "style").map((s) => [s.getAttributeNS(W, "styleId"), s]));

  const entries: SeenEntry[] = [];
  let field: string[] = [];
  for (const par of all(part("word/document.xml"), "p")) {
    const style = styles.get(val(all(par, "pStyle")[0]) ?? "");
    const styleName = style ? val(all(style, "name")[0]) : null;
    const text = seenText(par, showFormatting);
    const has = (name: string) => all(par, name).length > 0 || (style !== undefined && all(style, name).length > 0);
    if (styleName?.startsWith("heading")) {
      entries.push({ heading: text, inNavigation: has("outlineLvl"), startsNewPage: has("pageBreakBefore"), fields: {} });
    } else if (entries.length === 0) {
      throw new Error(`Text before the first entry: ${text}`);
    } else if (styleName === "Field Name") {
      field = entries.at(-1)!.fields[text] = [];
    } else {
      field.push(text);
    }
  }
  return entries;
}
