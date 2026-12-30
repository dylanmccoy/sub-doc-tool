import type { Element } from "@xmldom/xmldom";
import type { Format, FormattedText, FormatSpan } from "./formatted-text";
import type { ToolLine } from "./sub-doc-reader";
import { escape } from "./markup";
import { attr, elements, findW, isW, valOf } from "./word-file";

/** Formatting that people put on words from the draft, such as a highlight on the ones to check. */
export interface Mark {
  /** The kind of field they are in. */
  field: string;
  /** Where the words start in the field's text. */
  start: number;
  words: string;
  format: Format;
}

const isOn = (settings: Element, name: string) => {
  const el = findW(settings, name);
  return el !== undefined && !/^(?:0|false|off|none)$/.test(attr(el, "val") ?? "");
};

/** The formatting of a run that the draft didn't have there. */
function addedFormat(run: Element, { bold, italic, underline, strikethrough, doubleStrikethrough }: Format): Format {
  const settings = findW(run, "rPr");
  if (!settings) return {};
  const fill = attr(findW(settings, "shd") ?? settings, "fill");
  const extra =
    (isOn(settings, "color") && valOf(settings, "color") !== "auto" ? `<w:color w:val="${escape(valOf(settings, "color")!)}"/>` : "") +
    (isOn(settings, "highlight") ? `<w:highlight w:val="${escape(valOf(settings, "highlight")!)}"/>` : "") +
    (fill && fill !== "auto" ? `<w:shd w:val="clear" w:color="auto" w:fill="${escape(fill)}"/>` : "");
  return {
    ...(!bold && isOn(settings, "b") && { bold: true as const }),
    ...(!italic && isOn(settings, "i") && { italic: true as const }),
    ...(!underline && isOn(settings, "u") && { underline: valOf(settings, "u") ?? "single" }),
    ...(!strikethrough && !doubleStrikethrough && isOn(settings, "strike") && { strikethrough: true as const }),
    ...(extra && { marks: extra }),
  };
}

/**
 * Finds what people marked in a line that the tool wrote. The line's text starts at an offset in the paragraph, after the
 * name of the field, and at another one in the field.
 */
export function readMarks(paragraph: Element, { field, content }: Pick<ToolLine, "field" | "content">, inParagraph: number, inField: number): Mark[] {
  const marks: Mark[] = [];
  let at = inField - inParagraph;
  // The runs of a text box are in a paragraph of its own.
  for (const run of elements(paragraph, "r").filter((one) => paragraphOf(one) === paragraph)) {
    const text = elements(run, "t").map((el) => el.textContent ?? "").join("");
    const start = Math.max(at, inField);
    // People can type more after the end of it.
    const words = text.slice(start - at, content.text.length - at);
    at += text.length;
    if (!words.trim() || content.text.slice(start, start + words.length) !== words) continue;
    const drafts = content.formats.find((span) => span.start <= start && start < span.end)?.format ?? {};
    const format = addedFormat(run, drafts);
    if (Object.keys(format).length > 0) marks.push({ field, start, words, format });
  }
  return marks;
}

function paragraphOf(run: Element): Element {
  let el = run.parentNode as Element;
  while (!isW(el, "p")) el = el.parentNode as Element;
  return el;
}

/** Puts marks back on the same words, if the field still has them. */
export function addMarks(content: FormattedText, marks: Mark[]): FormattedText {
  let { formats } = content;
  for (const { start, words, format } of marks) {
    const at = content.text.startsWith(words, start) ? start : content.text.indexOf(words);
    // Words that are there more than once could be the wrong ones.
    if (at < 0 || (at !== start && content.text.includes(words, at + 1))) continue;
    formats = overlay(formats, { start: at, end: at + words.length, format });
  }
  return { ...content, formats };
}

function overlay(spans: FormatSpan[], added: FormatSpan): FormatSpan[] {
  const edges = [...new Set([...spans, added].flatMap(({ start, end }) => [start, end]))].sort((a, b) => a - b);
  return edges.slice(1).flatMap((end, i) => {
    const start = edges[i]!;
    const covers = (span: FormatSpan) => span.start <= start && end <= span.end;
    const under = spans.find(covers)?.format;
    const format = { ...under, ...(covers(added) && { ...added.format, marks: (under?.marks ?? "") + (added.format.marks ?? "") || undefined }) };
    return Object.values(format).some(Boolean) ? [{ start, end, format }] : [];
  });
}
