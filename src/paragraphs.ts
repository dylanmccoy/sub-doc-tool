import type { Document, Element } from "@xmldom/xmldom";
import { attr, childElements, elements, findW, isW, valOf, W } from "./word-file";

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
  hasHiddenText: boolean;
  hasEndnotes: boolean;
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
  // Parts that a reader never sees, or that are handled elsewhere.
  rPr: "",
  softHyphen: "",
  instrText: "",
  delText: "",
  delInstrText: "",
  lastRenderedPageBreak: "",
  footnoteRef: "",
  endnoteRef: "",
  commentReference: "",
  annotationRef: "",
};
const NOT_COPIED = "[content not copied]";

/** Whether a tracked change takes this element away. Text that was moved is also stored in its new place. */
const isDeletion = (el: Element) => isW(el, "del") || isW(el, "moveFrom");

const TRACKED_CHANGE = /^(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|\w+Change)$/;
export const hasTrackedChanges = (part: Document) => elements(part, "*").some((el) => TRACKED_CHANGE.test(el.localName!));

/** Reads every paragraph under an element, in order, with tracked changes accepted. */
export function readParagraphs(root: Element, hidingStyles: HidingStyles): Paragraph[] {
  const paragraphs: Paragraph[] = [];
  // Paragraphs whose end was deleted run on into the next one, even when that one is in a table, as in Word.
  let joined: Element[] = [];
  const visit = (el: Element) => {
    if (isW(el, "p")) {
      joined.push(el);
      if (isEndDeleted(el)) return;
      paragraphs.push(readParagraph(joined, hidingStyles));
      joined = [];
    } else if (el.localName !== "Fallback" && !isDeletedFromTable(el)) childElements(el).forEach(visit);
  };
  visit(root);
  if (joined.length > 0) paragraphs.push(readParagraph(joined, hidingStyles));
  return paragraphs;
}

const isEndDeleted = (p: Element) => childElements(findW(findW(p, "pPr"), "rPr")).some(isDeletion);

/** Whether this is a deleted row or cell. The text in it isn't always marked as deleted too. */
const isDeletedFromTable = (el: Element) =>
  (isW(el, "tr") && findW(findW(el, "trPr"), "del") !== undefined) ||
  (isW(el, "tc") && findW(findW(el, "tcPr"), "cellDel") !== undefined);

/** Reads one paragraph, which can be stored as several that were joined. The last one gives its style and section. */
function readParagraph(joined: Element[], hidingStyles: HidingStyles): Paragraph {
  const last = joined.at(-1)!;
  const result: Paragraph = {
    text: "",
    marks: [],
    hasHiddenText: false,
    hasEndnotes: false,
    // A deleted section break takes its settings with it.
    sectPr: isEndDeleted(last) ? undefined : findW(findW(last, "pPr"), "sectPr"),
  };
  // One item per open field: true until its result starts, because the instruction isn't shown.
  const inInstruction: boolean[] = [];
  const show = (text: string) => {
    if (!inInstruction.includes(true)) result.text += text;
  };

  const visit = (el: Element) => {
    const name = el.localName!;
    if (el.namespaceURI !== W) {
      if (name === "Fallback") return; // The same content again, for older versions of Word.
      if (name === "oMath") return show(hasRuns(el) ? "[equation]" : "");
    }
    if (isW(el, "r")) return readRun(el);
    if (isW(el, "pPr")) return;
    // A field can start or end in deleted text without being deleted itself.
    if (isDeletion(el)) return elements(el, "fldChar").forEach(readFieldPart);
    childElements(el).forEach(visit);
  };

  const readFieldPart = (el: Element) => {
    const type = attr(el, "fldCharType");
    if (type === "begin") inInstruction.push(true);
    else if (type === "separate" && inInstruction.length > 0) inInstruction[inInstruction.length - 1] = false;
    else if (type === "end") inInstruction.pop();
  };

  const readRun = (run: Element) => {
    const hidden = isHidden(run, last, hidingStyles);
    let typedMarkFollows = false;
    const showUnlessHidden = (text: string) => {
      if (hidden && text) result.hasHiddenText = true;
      else show(text);
    };
    const visitPart = (el: Element) => {
      const name = el.localName!;
      if (el.namespaceURI !== W) {
        if (name === "AlternateContent" || name === "Choice") childElements(el).forEach(visitPart);
        else if (name !== "Fallback") showUnlessHidden(name === "symEx" ? "[symbol]" : NOT_COPIED);
      } else if (name === "footnoteReference") {
        typedMarkFollows = isOn(attr(el, "customMarkFollows"), false);
        result.marks.push({ offset: result.text.length, id: attr(el, "id") ?? "", custom: typedMarkFollows });
      } else if (name === "fldChar") {
        readFieldPart(el);
      } else if (name === "endnoteReference") {
        result.hasEndnotes = true;
      } else {
        let text = shownText(el);
        if (typedMarkFollows && (name === "t" || name === "sym")) {
          text = name === "t" ? text.replace(/^([^\p{L}\p{N}\s.,;:?!]+|\S+$)/u, "") : "";
          typedMarkFollows = false;
        }
        showUnlessHidden(text);
      }
    };
    childElements(run).forEach(visitPart);
  };

  joined.flatMap(childElements).forEach(visit);
  return result;
}

/** Whether anything is left of an equation. */
const hasRuns = (equation: Element): boolean =>
  childElements(equation).some((el) => !isDeletion(el) && (el.localName === "r" || hasRuns(el)));

function shownText(el: Element): string {
  const name = el.localName!;
  if (name === "t") return el.textContent ?? "";
  // Pictures and text boxes that float beside the text aren't part of the sentence.
  if (name === "drawing") return childElements(el).some((child) => child.localName === "inline") ? "[image]" : "";
  if (name === "pict") {
    const floats = childElements(el).some((child) => /position:\s*absolute/.test(child.getAttribute("style") ?? ""));
    return floats ? "" : "[image]";
  }
  return SHOWN_AS[name] ?? NOT_COPIED;
}

/** Reads an on/off setting, which Word may write as 1, true or on. */
const isOn = (value: string | null, whenMissing: boolean) =>
  value === null ? whenMissing : !["0", "false", "off"].includes(value);

/** The IDs of the styles that hide text, directly or through the style they are based on. */
export interface HidingStyles {
  paragraph: Set<string>;
  character: Set<string>;
  /** The style of a paragraph that doesn't name one. */
  defaultParagraph: string;
}

/** Whether formatting hides text, or undefined when it doesn't say. */
function vanish(parent: Element): boolean | undefined {
  const setting = findW(findW(parent, "rPr"), "vanish");
  return setting && isOn(attr(setting, "val"), true);
}

function isHidden(run: Element, p: Element, styles: HidingStyles): boolean {
  const byCharacter = styles.character.has(valOf(findW(run, "rPr"), "rStyle") ?? "");
  const byParagraph = styles.paragraph.has(valOf(findW(p, "pPr"), "pStyle") ?? styles.defaultParagraph);
  // In Word, a hiding character style inside a hiding paragraph style shows the text again.
  return vanish(run) ?? byCharacter !== byParagraph;
}

export function findHidingStyles(styles: Document | undefined): HidingStyles {
  const all = styles ? elements(styles, "style") : [];
  const byId = new Map(all.map((el) => [attr(el, "styleId") ?? "", el]));
  const hides = (id: string, seen: string[] = []): boolean => {
    const style = byId.get(id);
    if (!style || seen.includes(id)) return false;
    return vanish(style) ?? hides(valOf(style, "basedOn") ?? "", [...seen, id]);
  };
  const ofType = (type: string) => all.filter((el) => attr(el, "type") === type);
  const idsThatHide = (type: string) => new Set(ofType(type).map((el) => attr(el, "styleId") ?? "").filter((id) => hides(id)));
  const defaultParagraph = ofType("paragraph").find((el) => isOn(attr(el, "default"), false));
  return {
    paragraph: idsThatHide("paragraph"),
    character: idsThatHide("character"),
    defaultParagraph: (defaultParagraph && attr(defaultParagraph, "styleId")) ?? "",
  };
}
