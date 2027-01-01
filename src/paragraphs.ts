import type { Document, Element } from "@xmldom/xmldom";
import { append, type Format, type FormattedText } from "./formatted-text";
import { PLACEHOLDERS } from "./placeholders";
import { isOn, type Styles } from "./styles";
import { anyAttr, attr, childElements, elements, findW, isW, linkId, W } from "./word-file";

/** A footnote mark in the article. */
export interface Mark {
  /** Where the mark sits in the paragraph's text. */
  offset: number;
  id: string;
  /** Typed by the author, such as *, so Word gives it no number. */
  custom: boolean;
}

/** What a tracked change did to something. Text that was moved is stored in both places. */
export type Edit = "inserted" | "deleted" | "movedAway" | "movedHere";

/** A character that is stored by its number in a font. */
export interface FontSymbol {
  font: string;
  char: string;
  /** The number means the same in any font, as for an emoji. */
  isUnicode: boolean;
}

export interface Move {
  name: string;
  isNewPlace: boolean;
}

/** Where something is, and what tracked changes did to it. */
export interface Place {
  /** Where it is in the paragraph's text. For something that is gone, where it would be. */
  at: number;
  isGone: boolean;
  edit?: Edit;
  /** Set if a tracked change inserted it, whatever happened to it after that. */
  wasInserted?: true;
  /** The move it is part of, in its old or its new place. The name ties the two together. It is empty if the file gives none. */
  move?: Move;
}

/** One thing in a paragraph as it is stored, with what tracked changes took away. */
export type Step = Place &
  (
    /** With the ID of the link it is in. A symbol's text only stands for it. */
    | { kind: "text"; text: string; link?: string; fragment?: string; fieldUrl?: string; symbol?: FontSymbol }
    /** Something that the sub doc leaves out: hidden text, or an endnote mark or a floating picture, which have no text. */
    | { kind: "unshown"; text: string }
    | { kind: "mark"; id: string; custom: boolean }
    | { kind: "commentStart" | "commentEnd" | "comment"; id: string }
    /** The end of a paragraph that was joined with the next one. */
    | { kind: "break" }
  );

/** The words a reader sees, without footnote marks. */
export interface Paragraph extends FormattedText {
  marks: Mark[];
  /** Everything in it in order, to find what article comments are attached to. */
  steps: Step[];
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
  sym: PLACEHOLDERS.symbol,
  object: PLACEHOLDERS.object,
  // Parts that a reader never sees, or that are handled elsewhere.
  rPr: "",
  delText: "",
  softHyphen: "",
  instrText: "",
  delInstrText: "",
  lastRenderedPageBreak: "",
  footnoteRef: "",
  endnoteRef: "",
  annotationRef: "",
};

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
export function readParagraphs(root: Element, styles: Styles, { picture = PLACEHOLDERS.picture, joinCells = true }: ParagraphOptions = {}): Paragraph[] {
  const paragraphs: Paragraph[] = [];
  const moves = findMoves(root);
  // Paragraphs whose end was deleted run on into the next one, even when that one is in a table, as in Word.
  let joined: Element[] = [];
  // A commented range can start or end between two paragraphs, or in a deleted row.
  const between = new Map<Element, Step[]>();
  let waiting: Step[] = [];
  const finish = () => {
    if (joined.length > 0) paragraphs.push(readParagraph(joined, styles, picture, moves, between, undefined, root));
    joined = [];
  };
  // What was in a deleted row or cell. An article comment can be on it, or on words around it too.
  const gone: Omit<Place, "at"> = { isGone: true, edit: "deleted" };
  const deletedSteps = (el: Element): Step[] => {
    if (isCommentAnchor(el)) return [anchorStep(el, { at: 0, ...gone })];
    if (isW(el, "p")) return [...readParagraph([el], styles, picture, moves, new Map(), gone).steps, { kind: "break", at: 0, ...gone }];
    return isRepeat(el) ? [] : childElements(el).flatMap(deletedSteps);
  };
  const visit = (el: Element) => {
    if (isW(el, "p")) {
      joined.push(el);
      between.set(el, waiting);
      waiting = [];
      if (!isEndDeleted(el)) finish();
    } else if (isCommentAnchor(el)) {
      waiting.push(anchorStep(el, { at: 0, isGone: false }));
    } else if (isDeletedFromTable(el)) {
      waiting.push(...deletedSteps(el));
    } else if (!isRepeat(el)) {
      const isBorder = isW(el, "tc") && !joinCells;
      if (isBorder) finish();
      childElements(el).forEach(visit);
      if (isBorder) finish();
    }
  };
  visit(root);
  finish();
  const last = paragraphs.at(-1);
  last?.steps.push(...waiting.map((step) => ({ ...step, at: last.text.length })));
  return paragraphs;
}

/** Reads the text boxes in a part of the file, each on its own, because they aren't in any paragraph's text. */
export function readTextBoxes(part: Document, styles: Styles): Paragraph[][] {
  const moves = findMoves(part.documentElement!);
  const around = (el: Element): Element[] => {
    const above = el.parentNode as Element | null;
    return above?.nodeType === 1 ? [above, ...around(above)] : [];
  };
  return elements(part, "txbxContent").map((box) => ({ box, above: around(box) })).filter(({ above }) => !above.some(isRepeat)).map(({ box, above }) => {
    const paragraphs = readParagraphs(box, styles);
    const move = above.map((el) => moves.get(el)).find((one) => one);
    const isCut = above.some((el) => isGone(el) && !isW(el, "moveFrom"));
    const edit: Edit | undefined = isCut ? "deleted" : move && (move.isNewPlace ? "movedHere" : "movedAway");
    if (!edit) return paragraphs;
    const isLeft = edit === "movedHere";
    const change = (step: Step): Step => ({ ...step, ...(!isLeft && { at: 0, isGone: true }), edit: step.isGone || (isLeft && step.edit) ? step.edit : edit, move: step.move ?? move });
    return paragraphs.map((one) => ({ ...one, ...(!isLeft && { text: "", formats: [] }), steps: one.steps.map(change) }));
  });
}

const COMMENT_ANCHORS = { commentRangeStart: "commentStart", commentRangeEnd: "commentEnd", commentReference: "comment" } as const;
const isCommentAnchor = (el: Element) => el.namespaceURI === W && el.localName! in COMMENT_ANCHORS;
const anchorStep = (el: Element, place: Place): Step => ({ kind: COMMENT_ANCHORS[el.localName as keyof typeof COMMENT_ANCHORS], id: attr(el, "id") ?? "", ...place });

/** Finds the name of the move that each piece of moved text belongs to. */
function findMoves(root: Element): Map<Element, Move> {
  const moves = new Map<Element, Move>();
  const open: { id: string | null; kind: string; name: string }[] = [];
  for (const el of elements(root, "*")) {
    const [, kind, edge] = /^(moveFrom|moveTo)(RangeStart|RangeEnd)?$/.exec(el.localName!) ?? [];
    if (!kind) continue;
    if (edge === "RangeStart") open.push({ id: attr(el, "id"), kind, name: attr(el, "name") ?? "" });
    else if (edge) {
      const at = open.findIndex((one) => one.id === attr(el, "id") && one.kind === kind);
      if (at >= 0) open.splice(at, 1);
    } else moves.set(el, { name: open.filter((one) => one.kind === kind).at(-1)?.name ?? "", isNewPlace: kind === "moveTo" });
  }
  return moves;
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

const EDITS: Record<string, Edit> = { ins: "inserted", del: "deleted", moveFrom: "movedAway", moveTo: "movedHere" };

/** Word can store a link as a field instead of a relationship. */
function hyperlinkField(code: string): string | undefined {
  const match = /^\s*HYPERLINK\s+(?:"([^"]+)"|([^\\\s"]+))/i.exec(code);
  if (!/^\s*HYPERLINK\s/i.test(code)) return;
  const target = match?.[1] ?? match?.[2];
  const fragment = /\s\\l\s+(?:"([^"]+)"|([^\s"]+))/i.exec(code.slice(match?.[0].length ?? 0));
  return fragment ? (target ?? "") + "#" + (fragment[1] ?? fragment[2]) : target;
}

/** Reads one paragraph, which can be stored as several that were joined. The last one gives its style and section. */
function readParagraph(joined: Element[], styles: Styles, picture: string, moves: Map<Element, Move>, between: Map<Element, Step[]>, within: Omit<Place, "at"> = { isGone: false }, root?: Element): Paragraph {
  const last = joined.at(-1)!;
  const result: Paragraph = {
    text: "",
    formats: [],
    marks: [],
    steps: [],
    hasHiddenText: false,
    hasEndnotes: false,
    storedIn: joined,
    // A deleted section break takes its settings with it.
    sectPr: isEndDeleted(last) ? undefined : findW(findW(last, "pPr"), "sectPr"),
  };
  // A field's instruction can span runs. Only its result is shown.
  const fields: { code: string; showing: boolean; outerUrl?: string }[] = [];
  let fieldUrl: string | undefined;
  // The tracked change and the link that what is being read is in.
  let around = within;
  let link: string | undefined;
  let fragment: string | undefined;
  const place = (): Place => ({ at: result.text.length, ...around });
  const show = (text: string, format?: Format, symbol?: FontSymbol) => {
    if (fields.some((field) => !field.showing) || text === "") return;
    result.steps.push({ kind: "text", text, ...place(), ...(link && { link }), ...(fragment && { fragment }), ...(fieldUrl && { fieldUrl }), ...(symbol && { symbol }) });
    if (!around.isGone) append(result, text, format);
  };

  const visit = (el: Element) => {
    const name = el.localName!;
    if (el.namespaceURI !== W) {
      if (isRepeat(el)) return;
      if (name === "oMath") return show(hasRuns(el) ? PLACEHOLDERS.equation : "");
    }
    if (isW(el, "r")) return readRun(el);
    if (isW(el, "pPr")) return;
    if (isCommentAnchor(el)) return void result.steps.push(anchorStep(el, place()));
    const outside = { around, link, fragment, fieldUrl };
    const edit = el.namespaceURI === W ? EDITS[name] : undefined;
    // What is deleted is read too, because a field can start or end there and an article comment can be on it.
    if (edit) around = { isGone: around.isGone || isDeletion(el), edit: around.isGone && !isDeletion(el) ? around.edit : edit, move: moves.get(el) ?? around.move, ...((around.wasInserted || name === "ins") && { wasInserted: true }) };
    if (isW(el, "fldSimple")) fieldUrl = hyperlinkField(attr(el, "instr") ?? "") ?? fieldUrl;
    if (isW(el, "hyperlink")) {
      link = linkId(el) ?? link;
      const anchor = attr(el, "anchor");
      if (link && anchor && root && isW(root, "comment")) fragment = anchor;
      else if (!link && anchor) fieldUrl = "#" + anchor;
    }
    childElements(el).forEach(visit);
    ({ around, link, fragment } = outside);
    if (isW(el, "fldSimple") || isW(el, "hyperlink")) fieldUrl = outside.fieldUrl;
  };

  const readFieldPart = (el: Element) => {
    const type = attr(el, "fldCharType");
    const field = fields.at(-1);
    if (type === "begin") fields.push({ code: "", showing: false, outerUrl: fieldUrl });
    else if (type === "separate" && field) {
      field.showing = true;
      fieldUrl = hyperlinkField(field.code) ?? field.outerUrl;
    } else if (type === "end" && field) {
      fields.pop();
      fieldUrl = field.outerUrl;
    }
  };

  const readRun = (run: Element) => {
    const { hidden, format } = styles.read(run, last);
    let typedMarkFollows = false;
    const showUnlessHidden = (text: string, symbol?: FontSymbol) => {
      // Comments emit Unicode symbols as text. Count their real UTF-16
      // width here too, so all following links retain the same offsets.
      if (root && isW(root, "comment") && symbol?.isUnicode && /^[0-9A-F]{1,6}$/i.test(symbol.char)) {
        const code = parseInt(symbol.char, 16);
        if (code <= 0x10ffff) {
          text = String.fromCodePoint(code);
          symbol = undefined;
        }
      }
      if (!hidden || !text) return show(text, format, symbol);
      result.steps.push({ kind: "unshown", text, ...place() });
      if (!around.isGone) result.hasHiddenText = true;
    };
    const visitPart = (el: Element) => {
      const name = el.localName!;
      if (el.namespaceURI !== W) {
        if (name === "AlternateContent" || name === "Choice") childElements(el).forEach(visitPart);
        else if (name !== "Fallback") showUnlessHidden(name === "symEx" ? PLACEHOLDERS.symbol : PLACEHOLDERS.other, name === "symEx" ? readSymbol(el) : undefined);
      } else if (name === "footnoteReference") {
        typedMarkFollows = isOn(attr(el, "customMarkFollows"), false);
        const mark = { id: attr(el, "id") ?? "", custom: typedMarkFollows };
        result.steps.push({ kind: "mark", ...mark, ...place() });
        if (!around.isGone) result.marks.push({ offset: result.text.length, ...mark });
      } else if (name === "instrText" && fields.length && !around.isGone) {
        fields.at(-1)!.code += el.textContent ?? "";
      } else if (name === "fldChar") {
        readFieldPart(el);
      } else if (isCommentAnchor(el)) {
        result.steps.push(anchorStep(el, place()));
      } else if (name === "endnoteReference") {
        result.steps.push({ kind: "unshown", text: "", ...place() });
        result.hasEndnotes ||= !around.isGone;
      } else {
        let text = name === "delText" && around.isGone ? (el.textContent ?? "") : shownText(el, picture, root);
        if (typedMarkFollows && (name === "t" || name === "sym")) {
          text = name === "t" ? text.replace(/^([^\p{L}\p{N}\s.,;:?!]+|\S+$)/u, "") : "";
          typedMarkFollows = false;
        }
        if (text === "" && (name === "drawing" || name === "pict")) result.steps.push({ kind: "unshown", text, ...place() });
        showUnlessHidden(text, name === "sym" ? readSymbol(el) : undefined);
      }
    };
    childElements(run).forEach(visitPart);
  };

  joined.forEach((p, i) => {
    if (i > 0) result.steps.push({ kind: "break", ...place() });
    result.steps.push(...(between.get(p) ?? []).map((step) => ({ ...step, at: result.text.length })));
    childElements(p).forEach(visit);
  });
  return result;
}

const readSymbol = (el: Element): FontSymbol => ({ font: anyAttr(el, "font") ?? "", char: anyAttr(el, "char") ?? "", isUnicode: el.localName === "symEx" });

/** Whether anything is left of an equation. */
const hasRuns = (equation: Element): boolean =>
  childElements(equation).some((el) => !isDeletion(el) && (el.localName === "r" || hasRuns(el)));

function shownText(el: Element, picture: string, root?: Element): string {
  const name = el.localName!;
  if (name === "t") return el.textContent ?? "";
  if (root && isW(root, "comment") && (name === "tab" || name === "ptab")) return "\t";
  // Floating objects aren't part of a sentence. Inside a footnote they belong to its BTL,
  // so leave a placeholder even when Word stores the picture outside the line.
  if (root && isW(root, "footnote") && (name === "drawing" || name === "pict")) return picture;
  if (name === "drawing") return childElements(el).some((child) => child.localName === "inline") ? picture : "";
  if (name === "pict") {
    const floats = childElements(el).some((child) => /position:\s*absolute/.test(child.getAttribute("style") ?? ""));
    return floats ? "" : picture;
  }
  return SHOWN_AS[name] ?? PLACEHOLDERS.other;
}
