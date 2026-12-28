import type { Document, Element } from "@xmldom/xmldom";
import { attr, childElements, elements, isW, W } from "./word-file";

/** A footnote mark in the article. */
export interface Mark {
  /** Where the mark sits in the paragraph's text. */
  offset: number;
  id: string;
  /** Typed by the author, such as *, so Word gives it no number. */
  custom: boolean;
}

export interface Paragraph {
  /** The words a reader sees, without footnote marks. */
  text: string;
  marks: Mark[];
  hasTrackedChanges: boolean;
  hasHiddenText: boolean;
  /** Set on the last paragraph of every section but the final one. */
  sectPr?: Element;
}

/** What a reader sees for the parts of a run that aren't plain text. */
const SHOWN_AS: Record<string, string> = {
  tab: " ",
  ptab: " ",
  br: "\n",
  cr: "\n",
  noBreakHyphen: "\u2011",
  sym: "[symbol]",
  object: "[object]",
};
const TRACKED = new Set(["ins", "del", "moveFrom", "moveTo"]);

/** Reads every paragraph under an element, in order, with tracked changes accepted. */
export function readParagraphs(root: Element, hiddenStyles: Set<string>): Paragraph[] {
  const paragraphs: Paragraph[] = [];
  const visit = (el: Element) => {
    if (isW(el, "p")) paragraphs.push(readParagraph(el, hiddenStyles));
    else childElements(el).forEach(visit);
  };
  visit(root);
  return paragraphs;
}

function readParagraph(p: Element, hiddenStyles: Set<string>): Paragraph {
  const result: Paragraph = { text: "", marks: [], hasTrackedChanges: false, hasHiddenText: false };
  // One item per open field: true until its result starts, because the instruction isn't shown.
  const inInstruction: boolean[] = [];
  const show = (text: string) => {
    if (!inInstruction.includes(true)) result.text += text;
  };

  const visit = (el: Element) => {
    const name = el.localName!;
    if (el.namespaceURI !== W) {
      if (name === "Fallback") return; // The same content again, for older versions of Word.
      if (name === "oMath") return show("[equation]");
    }
    if (isW(el, "r")) return readRun(el);
    if (isW(el, "sectPr")) {
      result.sectPr = el;
      return;
    }
    if (el.namespaceURI === W && TRACKED.has(name)) {
      result.hasTrackedChanges = true;
      if (name === "del" || name === "moveFrom") return;
    }
    childElements(el).forEach(visit);
  };

  const readRun = (run: Element) => {
    const hidden = isHidden(run, hiddenStyles);
    let typedMarkFollows = false;
    const visitPart = (el: Element) => {
      const name = el.localName!;
      if (el.namespaceURI !== W) {
        if (name !== "Fallback") childElements(el).forEach(visitPart);
      } else if (name === "footnoteReference") {
        typedMarkFollows = isOn(attr(el, "customMarkFollows"), false);
        result.marks.push({ offset: result.text.length, id: attr(el, "id") ?? "", custom: typedMarkFollows });
      } else if (name === "fldChar") {
        const type = attr(el, "fldCharType");
        if (type === "begin") inInstruction.push(true);
        else if (type === "separate" && inInstruction.length > 0) inInstruction[inInstruction.length - 1] = false;
        else if (type === "end") inInstruction.pop();
      } else {
        let text = shownText(el);
        if (typedMarkFollows && (name === "t" || name === "sym")) {
          text = name === "t" ? text.replace(/^\S+/, "") : "";
          typedMarkFollows = false;
        }
        if (hidden && text) result.hasHiddenText = true;
        else show(text);
      }
    };
    childElements(run).forEach(visitPart);
  };

  childElements(p).forEach(visit);
  return result;
}

function shownText(el: Element): string {
  const name = el.localName!;
  if (name === "t") return el.textContent ?? "";
  // Pictures and text boxes that float beside the text aren't part of the sentence.
  if (name === "drawing") return childElements(el).some((child) => child.localName === "inline") ? "[image]" : "";
  return SHOWN_AS[name] ?? "";
}

/** Reads an on/off setting, which Word may write as 1, true or on. */
const isOn = (value: string | null, whenMissing: boolean) =>
  value === null ? whenMissing : !["0", "false", "off"].includes(value);

const findW = (el: Element | undefined, name: string) => el && childElements(el).find((child) => isW(child, name));

/** Whether run formatting hides text, or undefined when it doesn't say. */
function vanish(parent: Element): boolean | undefined {
  const setting = findW(findW(parent, "rPr"), "vanish");
  return setting && isOn(attr(setting, "val"), true);
}

function isHidden(run: Element, hiddenStyles: Set<string>): boolean {
  const style = findW(findW(run, "rPr"), "rStyle");
  return vanish(run) ?? hiddenStyles.has((style && attr(style, "val")) ?? "");
}

/** The IDs of the character styles that hide text, directly or through the style they are based on. */
export function findHiddenStyles(styles: Document | undefined): Set<string> {
  const byId = new Map((styles ? elements(styles, "style") : []).map((el) => [attr(el, "styleId") ?? "", el]));
  const hides = (id: string, seen: string[] = []): boolean => {
    const style = byId.get(id);
    if (!style || seen.includes(id)) return false;
    const base = findW(style, "basedOn");
    return vanish(style) ?? hides((base && attr(base, "val")) ?? "", [...seen, id]);
  };
  return new Set([...byId.keys()].filter((id) => attr(byId.get(id)!, "type") === "character" && hides(id)));
}
