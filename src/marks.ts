import type { Element } from "@xmldom/xmldom";
import { pieces, slice, type Format, type FormattedText, type FormatSpan } from "./formatted-text";
import type { ToolLine } from "./sub-doc-reader";
import type { ToolField } from "./entry-fields";
import { escape } from "./markup";
import { attr, elements, findW, isW, valOf } from "./word-file";
import { findWords, isInWord } from "./words";

/** Formatting that people put on words from the draft, such as a highlight on the ones to check. */
export interface Mark {
  /** Already located within the matched source. Never search other sources for it. */
  located?: boolean;
  /** The kind of field they are in. */
  field: ToolField["key"];
  /** Where the words start in the field's text. */
  start: number;
  words: string;
  /** The rest of the word that they start or end in. */
  before: string;
  after: string;
  /** The rest of the original Word run and its boundary words, if it was split. */
  runContext?: { before: string; after: string };
  format: Format;
}

const isOn = (settings: Element, name: string) => {
  const el = findW(settings, name);
  return el !== undefined && !/^(?:0|false|off|none)$/.test(attr(el, "val") ?? "");
};

/** The formatting of a run that the draft didn't have there. */
function addedFormat(run: Element, draft: Format): Format {
  const { bold, italic, allCaps, smallCaps, underline, strikethrough, doubleStrikethrough, color, position } = draft;
  const settings = findW(run, "rPr");
  if (!settings) return {};
  const fill = attr(findW(settings, "shd") ?? settings, "fill");
  const ink = valOf(settings, "color")?.toUpperCase();
  const align = valOf(settings, "vertAlign");
  const extra =
    (isOn(settings, "highlight") ? `<w:highlight w:val="${escape(valOf(settings, "highlight")!)}"/>` : "") +
    (fill && fill !== "auto" ? `<w:shd w:val="clear" w:color="auto" w:fill="${escape(fill)}"/>` : "");
  return {
    ...(ink && ink !== "AUTO" && ink !== color && { color: ink }),
    ...(!bold && isOn(settings, "b") && { bold: true as const }),
    ...(!italic && isOn(settings, "i") && { italic: true as const }),
    ...(!allCaps && isOn(settings, "caps") && { allCaps: true as const }),
    ...(!smallCaps && isOn(settings, "smallCaps") && { smallCaps: true as const }),
    ...(!underline && isOn(settings, "u") && { underline: valOf(settings, "u") ?? "single" }),
    ...(!strikethrough && isOn(settings, "strike") && { strikethrough: true as const }),
    ...(!doubleStrikethrough && isOn(settings, "dstrike") && { doubleStrikethrough: true as const }),
    ...(align !== position && (align === "superscript" || align === "subscript") && { position: align }),
    ...(extra && { marks: extra }),
  };
}

/**
 * Finds what people marked in a line that the tool wrote. The line's text starts at an offset in the paragraph, after the
 * name of the field, and at another one in the field. A line can have only some of the text, up to an end.
 */
export function readMarks(paragraph: Element, { field, content }: Pick<ToolLine, "field" | "content">, inParagraph: number, inField: number, end = content.text.length): Mark[] {
  const marks: Mark[] = [];
  let at = inField - inParagraph;
  // The runs of a text box are in a paragraph of its own.
  for (const run of elements(paragraph, "r").filter((one) => paragraphOf(one) === paragraph)) {
    const text = elements(run, "t").map((el) => el.textContent ?? "").join("");
    const start = Math.max(at, inField);
    // People can type more after the end of it.
    const typed = text.slice(start - at, Math.max(end - at, 0));
    at += text.length;
    const words = content.text.slice(start, start + typed.length);
    if (!words.trim() || words.toLowerCase() !== typed.toLowerCase()) continue;
    // Word can save one run across several spans of draft formatting.
    const runEnd = start + words.length;
    const outer = restOfWords(content.text, start, runEnd);
    let from = start;
    for (const { text: part, format: draft } of pieces(slice(content, start, runEnd))) {
      const to = from + part.length;
      const format = addedFormat(run, draft);
      if (Object.keys(format).length > 0) {
        const runContext = {
          before: outer.before + content.text.slice(start, from),
          after: content.text.slice(to, runEnd) + outer.after,
        };
        const boundary = from === start && to === runEnd ? outer : restOfWords(content.text, from, to);
        marks.push({ field, start: from, words: part, ...boundary, ...(part === words ? {} : { runContext }), format });
      }
      from = to;
    }
  }
  return marks;
}

export function restOfWords(text: string, from: number, to: number): Pick<Mark, "before" | "after"> {
  let [start, end] = [from, to];
  while (isInWord(text, start)) start--;
  while (isInWord(text, end)) end++;
  return { before: text.slice(start, from), after: text.slice(to, end) };
}

function paragraphOf(run: Element): Element {
  let el = run.parentNode as Element;
  while (!isW(el, "p")) el = el.parentNode as Element;
  return el;
}

/** Puts marks back on the same words, if the field still has them. */
export function addMarks(content: FormattedText, marks: Mark[]): FormattedText {
  let { formats } = content;
  for (const mark of marks) {
    const { start, words, format } = mark;
    if (mark.located) {
      if (content.text.startsWith(words, start)) formats = overlay(formats, { start, end: start + words.length, format });
      continue;
    }
    const { before, after } = mark.runContext ?? mark;
    const whole = before + words + after;
    const wasAt = start - before.length;
    const found = findWords(content.text, whole, wasAt) === wasAt ? wasAt : findWords(content.text, whole);
    // Words that are there more than once could be the wrong ones.
    if (found < 0 || (found !== wasAt && findWords(content.text, whole, found + 1) >= 0)) continue;
    const at = found + before.length;
    formats = overlay(formats, { start: at, end: at + words.length, format });
  }
  return { ...content, formats };
}

/** Keeps only the matching context within the selected text or source. */
export function clipRunContext(mark: Mark, from: number, to: number, start: number, end: number): Mark["runContext"] {
  const { runContext, words } = mark;
  if (!runContext) return undefined;
  const anchorAt = mark.start - runContext.before.length;
  const anchor = runContext.before + words + runContext.after;
  return {
    before: anchor.slice(Math.max(0, from - anchorAt), start - anchorAt),
    after: anchor.slice(end - anchorAt, to - anchorAt),
  };
}

/** Keeps a mark on a text that was edited in one place. The mark stays on the words before and after the edit. */
export function keepMark(mark: Mark, before: string, now: string): Mark[] {
  const context = mark.runContext ?? mark;
  const isThere = findWords(now, context.before + mark.words + context.after) >= 0;
  if (isThere) return [mark];
  let [same, sameAtEnd] = [0, 0];
  const shorter = Math.min(before.length, now.length);
  while (same < shorter && before[same] === now[same]) same++;
  while (same > 0 && (isInWord(before, same) || isInWord(now, same))) same--;
  while (sameAtEnd < shorter - same && before.at(-1 - sameAtEnd) === now.at(-1 - sameAtEnd)) sameAtEnd++;
  while (sameAtEnd > 0 && (isInWord(before, before.length - sameAtEnd) || isInWord(now, now.length - sameAtEnd))) sameAtEnd--;
  const end = mark.start + mark.words.length;
  const part = (first: number, last: number, from: number, to: number, moved: number): Mark[] => {
    if (first >= last) return [];
    const words = before.slice(first, last);
    const runContext = clipRunContext(mark, from, to, first, last);
    if (!words.trim() && !runContext?.before.trim() && !runContext?.after.trim()) return [];
    return [{ ...mark, runContext, start: first + moved, words, before: first === mark.start ? mark.before : "", after: last === end ? mark.after : "" }];
  };
  const suffix = before.length - sameAtEnd;
  return [...part(mark.start, Math.min(end, same), 0, same, 0), ...part(Math.max(mark.start, suffix), end, suffix, before.length, now.length - before.length)];
}

function overlay(spans: FormatSpan[], added: FormatSpan): FormatSpan[] {
  const edges = [...new Set([...spans, added].flatMap(({ start, end }) => [start, end]))].sort((a, b) => a - b);
  return edges.slice(1).flatMap((end, i) => {
    const start = edges[i]!;
    const covers = (span: FormatSpan) => span.start <= start && end <= span.end;
    const under = spans.find(covers)?.format;
    const mark = covers(added) ? added.format : {};
    const format = {
      ...under,
      ...mark,
      ...(mark.allCaps && { smallCaps: undefined }),
      ...(mark.smallCaps && { allCaps: undefined }),
      ...(mark.doubleStrikethrough && { strikethrough: undefined }),
      ...(mark.strikethrough && { doubleStrikethrough: undefined }),
      marks: (under?.marks ?? "") + (mark.marks ?? "") || undefined,
    };
    return Object.values(format).some(Boolean) ? [{ start, end, format }] : [];
  });
}
