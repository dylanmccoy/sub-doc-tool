/** The formatting that matters for citation form. A property that is missing is off. */
export interface Format {
  bold?: true;
  italic?: true;
  allCaps?: true;
  smallCaps?: true;
  strikethrough?: true;
  doubleStrikethrough?: true;
  /** Word's name for the kind of line, such as "single". */
  underline?: string;
  position?: "superscript" | "subscript";
  /** An explicit RGB text color. */
  color?: string;
  /** The XML of a highlight and a background that people added in a sub doc. */
  marks?: string;
  /** Character style for this round's comparison, only on the way to Word. */
  difference?: "PreviousText" | "CurrentText";
}

/** The part of a text that has some formatting, as offsets into it. */
export interface FormatSpan {
  start: number;
  end: number;
  format: Format;
}

export interface FormattedText {
  text: string;
  /** In order and without overlaps. Text outside them is plain. */
  formats: FormatSpan[];
}

const isPlain = (format: Format) => Object.keys(format).length === 0;
export const sameFormat = (a: Format, b: Format) => {
  const names = Object.keys({ ...a, ...b }) as (keyof Format)[];
  return names.every((name) => a[name] === b[name]);
};

/** Adds text to the end. */
export function append(to: FormattedText, text: string, format: Format = {}): void {
  const start = to.text.length;
  to.text += text;
  if (text === "" || isPlain(format)) return;
  const last = to.formats.at(-1);
  if (last?.end === start && sameFormat(last.format, format)) last.end = to.text.length;
  else to.formats.push({ start, end: to.text.length, format });
}

export function slice({ text, formats }: FormattedText, from: number, to: number): FormattedText {
  return {
    text: text.slice(from, to),
    formats: formats
      .map(({ start, end, format }) => ({ start: Math.max(start, from) - from, end: Math.min(end, to) - from, format }))
      .filter(({ start, end }) => start < end),
  };
}

export function trim(whole: FormattedText): FormattedText {
  const start = whole.text.length - whole.text.trimStart().length;
  return slice(whole, start, Math.max(start, whole.text.trimEnd().length));
}

/** Cuts a text at its line breaks. */
export function lines(whole: FormattedText): FormattedText[] {
  let start = 0;
  return whole.text.split("\n").map((line) => {
    const cut = slice(whole, start, start + line.length);
    start += line.length + 1;
    return cut;
  });
}

/** Puts one text on each line. */
export function joinLines(parts: FormattedText[]): FormattedText {
  const whole: FormattedText = { text: "", formats: [] };
  parts.forEach((part, i) => {
    if (i > 0) append(whole, "\n");
    for (const { text, format } of pieces(part)) append(whole, text, format);
  });
  return whole;
}

/** Rejoin spans that differ only in color when the previous sub doc didn't record colors. */
export function withoutColors(content: FormattedText): FormattedText {
  const plain: FormattedText = { text: "", formats: [] };
  for (const { text, format: { color: _, ...format } } of pieces(content)) append(plain, text, format);
  return plain;
}

/** Cuts a text into pieces that each have one format. */
export function pieces({ text, formats }: FormattedText): { text: string; format: Format }[] {
  const cut: { text: string; format: Format }[] = [];
  let at = 0;
  for (const { start, end, format } of formats) {
    if (start > at) cut.push({ text: text.slice(at, start), format: {} });
    cut.push({ text: text.slice(start, end), format });
    at = end;
  }
  if (at < text.length) cut.push({ text: text.slice(at), format: {} });
  return cut;
}

/** Whether two texts with the same words also have the same formatting. */
export const sameFormats = (a: FormatSpan[], b: FormatSpan[]) =>
  a.length === b.length && a.every(({ start, end, format }, i) => start === b[i]!.start && end === b[i]!.end && sameFormat(format, b[i]!.format));
