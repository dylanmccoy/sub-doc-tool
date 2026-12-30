import type { Document, Element } from "@xmldom/xmldom";
import type { Format } from "./formatted-text";
import { attr, childElements, elements, findW, valOf, W } from "./word-file";

/** Settings that are on or off, and that a paragraph style and a character style can cancel out. */
const TOGGLES = ["b", "i", "caps", "smallCaps", "strike", "vanish"] as const;
type Toggle = (typeof TOGGLES)[number];
/** Double strikethrough is on or off too, but it never cancels out. Like an underline, the closest setting wins. */
const ON_OFF = [...TOGGLES, "dstrike"] as const;
type OnOff = (typeof ON_OFF)[number];
/** What one place, such as a style, says about formatting. A setting it doesn't mention is missing. */
type Settings = Partial<Record<OnOff, boolean> & Record<"u" | "vertAlign" | "color", string>>;

/** Reads an on/off setting, which Word may write as 1, true or on. */
export const isOn = (value: string | null, whenMissing: boolean) =>
  value === null ? whenMissing : !["0", "false", "off"].includes(value);

/** Reads the settings in an element's w:rPr. The old settings of a tracked change are deeper inside, so they don't count. */
function readSettings(parent: Element | undefined): Settings {
  const settings: Settings = {};
  for (const el of childElements(findW(parent, "rPr"))) {
    if (el.namespaceURI !== W) continue;
    const name = el.localName!;
    const value = attr(el, "val");
    if (ON_OFF.includes(name as OnOff)) settings[name as OnOff] = isOn(value, true);
    else if (name === "color" && value) settings.color = value.toUpperCase();
    else if ((name === "u" || name === "vertAlign") && value) settings[name] = value;
  }
  return settings;
}

/** Works out the formatting Word shows for text, from the text itself, its styles and the document's defaults. */
export class Styles {
  private readonly defaults: Settings;
  private readonly paragraph = new Map<string, Settings>();
  private readonly character = new Map<string, Settings>();
  /** The style of a paragraph that names none, or one the file doesn't have. */
  private readonly defaultParagraph: string;

  /** Hidden text can be read like any other. */
  constructor(styles: Document | undefined, private readonly showHidden = false) {
    const root = styles?.documentElement ?? undefined;
    this.defaults = readSettings(findW(findW(root, "docDefaults"), "rPrDefault"));

    const all = styles ? elements(styles, "style") : [];
    const idOf = (el: Element) => attr(el, "styleId") ?? "";
    const byId = new Map(all.map((el) => [idOf(el), el]));
    const withInherited = (id: string, seen: string[] = []): Settings => {
      const style = byId.get(id);
      if (!style || seen.includes(id)) return {};
      return { ...withInherited(valOf(style, "basedOn") ?? "", [...seen, id]), ...readSettings(style) };
    };
    const isType = (el: Element, type: string) => attr(el, "type") === type;
    for (const el of all) {
      if (isType(el, "paragraph")) this.paragraph.set(idOf(el), withInherited(idOf(el)));
      if (isType(el, "character")) this.character.set(idOf(el), withInherited(idOf(el)));
    }
    const defaultParagraph = all.find((el) => isType(el, "paragraph") && isOn(attr(el, "default"), false));
    this.defaultParagraph = defaultParagraph ? idOf(defaultParagraph) : "";
  }

  /** The formatting of a run, and whether it is hidden text. */
  read(run: Element, paragraph: Element): { hidden: boolean; format: Format } {
    const own = readSettings(run);
    const named = this.paragraph.get(valOf(findW(paragraph, "pPr"), "pStyle") ?? "");
    const byParagraph = named ?? this.paragraph.get(this.defaultParagraph) ?? {};
    const byCharacter = this.character.get(valOf(findW(run, "rPr"), "rStyle") ?? "") ?? {};

    // In Word, a character style that differs from the document's default turns the paragraph's setting around. So bold
    // text in a bold paragraph isn't bold.
    const isSet = (name: Toggle) => {
      const byDefault = this.defaults[name] ?? false;
      return own[name] ?? (byParagraph[name] ?? byDefault) !== ((byCharacter[name] ?? byDefault) !== byDefault);
    };
    const { dstrike, u, vertAlign, color } = { ...this.defaults, ...byParagraph, ...byCharacter, ...own };
    return {
      hidden: !this.showHidden && isSet("vanish"),
      format: {
        ...(isSet("b") && { bold: true }),
        ...(isSet("i") && { italic: true }),
        ...(isSet("caps") && { allCaps: true }),
        ...(isSet("smallCaps") && { smallCaps: true }),
        ...(isSet("strike") && { strikethrough: true }),
        ...(dstrike && { doubleStrikethrough: true }),
        ...(color && /^[0-9A-F]{6}$/.test(color) && { color }),
        ...(u && u !== "none" && { underline: u }),
        ...((vertAlign === "superscript" || vertAlign === "subscript") && { position: vertAlign }),
      },
    };
  }
}
