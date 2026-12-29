import type { Document, Element } from "@xmldom/xmldom";
import { append, type Format, type FormattedText } from "./formatted-text";
import { isOn, type Styles } from "./styles";
import { attr, childElements, elements, findW, isW, W } from "./word-file";

/** A footnote mark in the article. */
export interface Mark {
  /** Where the mark sits in the paragraph's text. */
  offset: number;
  id: string;
  /** Typed by the author, such as *, so Word gives it no number. */
  custom: boolean;
}

/** The words a reader sees, without footnote marks. */
export interface Paragraph extends FormattedText {
  marks: Mark[];
  hasHiddenText: boolean;
  hasEndnotes: boolean;
  /** Where it is stored, which is several places if it was joined with the ones after it. */
  storedIn: Element[];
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
/** Finds the words that stand for something the tool doesn't read. The same words can stand for two different things. */
export const STANDS_FOR_OTHER = /\[(?:symbol|object|equation|image|content not copied)\]/;

/** Whether a tracked change takes this element away. Text that was moved is also stored in its new place. */
const isDeletion = (el: Element) => isW(el, "del") || isW(el, "moveFrom");

const TRACKED_CHANGE = /^(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|\w+Change)$/;
export const hasTrackedChanges = (part: Document) => elements(part, "*").some((el) => TRACKED_CHANGE.test(el.localName!));

interface ParagraphOptions {
  /** The words that show where a picture is in a line. */
  picture?: string;
  /** Whether paragraphs in different cells, or in and outside a table, can be joined. */
  joinCells?: boolean;
}

/** Reads every paragraph under an element, in order, with tracked changes accepted. */
export function readParagraphs(root: Element, styles: Styles, { picture = "[image]", joinCells = true }: ParagraphOptions = {}): Paragraph[] {
  const paragraphs: Paragraph[] = [];
  // Paragraphs whose end was deleted run on into the next one, even when that one is in a table, as in Word.
  let joined: Element[] = [];
  const finish = () => {
    if (joined.length > 0) paragraphs.push(readParagraph(joined, styles, picture));
    joined = [];
  };
  const visit = (el: Element) => {
    if (isW(el, "p")) {
      joined.push(el);
      if (!isEndDeleted(el)) finish();
    } else if (!isRepeat(el) && !isDeletedFromTable(el)) {
      const isBorder = isW(el, "tc") && !joinCells;
      if (isBorder) finish();
      childElements(el).forEach(visit);
      if (isBorder) finish();
    }
  };
  visit(root);
  finish();
  return paragraphs;
}

const isEndDeleted = (p: Element) => childElements(findW(findW(p, "pPr"), "rPr")).some(isDeletion);

/** Whether this is a deleted row or cell. The text in it isn't always marked as deleted too. */
const isDeletedFromTable = (el: Element) =>
  (isW(el, "tr") && findW(findW(el, "trPr"), "del") !== undefined) ||
  (isW(el, "tc") && findW(findW(el, "tcPr"), "cellDel") !== undefined);

/** The same content again, for older versions of Word. */
const isRepeat = (el: Element) => el.localName === "Fallback";

/** Whether an element isn't there once tracked changes are accepted, or only repeats what is beside it. */
export const isGone = (el: Element) => isDeletion(el) || isDeletedFromTable(el) || isRepeat(el);

/** Reads one paragraph, which can be stored as several that were joined. The last one gives its style and section. */
function readParagraph(joined: Element[], styles: Styles, picture: string): Paragraph {
  const last = joined.at(-1)!;
  const result: Paragraph = {
    text: "",
    formats: [],
    marks: [],
    hasHiddenText: false,
    hasEndnotes: false,
    storedIn: joined,
    // A deleted section break takes its settings with it.
    sectPr: isEndDeleted(last) ? undefined : findW(findW(last, "pPr"), "sectPr"),
  };
  // One item per open field: true until its result starts, because the instruction isn't shown.
  const inInstruction: boolean[] = [];
  const show = (text: string, format?: Format) => {
    if (!inInstruction.includes(true)) append(result, text, format);
  };

  const visit = (el: Element) => {
    const name = el.localName!;
    if (el.namespaceURI !== W) {
      if (isRepeat(el)) return;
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
    const { hidden, format } = styles.read(run, last);
    let typedMarkFollows = false;
    const showUnlessHidden = (text: string) => {
      if (hidden && text) result.hasHiddenText = true;
      else show(text, format);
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
        let text = shownText(el, picture);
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

function shownText(el: Element, picture: string): string {
  const name = el.localName!;
  if (name === "t") return el.textContent ?? "";
  // Pictures and text boxes that float beside the text aren't part of the sentence.
  if (name === "drawing") return childElements(el).some((child) => child.localName === "inline") ? picture : "";
  if (name === "pict") {
    const floats = childElements(el).some((child) => /position:\s*absolute/.test(child.getAttribute("style") ?? ""));
    return floats ? "" : picture;
  }
  return SHOWN_AS[name] ?? NOT_COPIED;
}
