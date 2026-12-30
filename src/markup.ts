/** The WordprocessingML that both the index and the entries are made of. */
import { pieces, type Format, type FormattedText } from "./formatted-text";
import { LABEL_COLORS, type Label } from "./labels";

export const escape = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Word needs these in this order. */
const formatting = ({ bold, italic, allCaps, smallCaps, strikethrough, doubleStrikethrough, underline, position, color, marks }: Format) =>
  (bold ? "<w:b/>" : "") +
  (italic ? "<w:i/>" : "") +
  (allCaps ? "<w:caps/>" : "") +
  (smallCaps ? "<w:smallCaps/>" : "") +
  (strikethrough ? "<w:strike/>" : "") +
  (doubleStrikethrough ? "<w:dstrike/>" : "") +
  // A color and a highlight come before the underline, and a background after it.
  (color ? `<w:color w:val="${escape(color)}"/>` : "") +
  (marks?.replace(/<w:shd .*/, "") ?? "") +
  (underline ? `<w:u w:val="${escape(underline)}"/>` : "") +
  (marks ? (/<w:shd .*/.exec(marks)?.[0] ?? "") : "") +
  (position ? `<w:vertAlign w:val="${position}"/>` : "");
export const run = (text: string, format: Format, style?: string) => {
  if (format.difference) style = style === "CrossReference" ? "ChangedReference" : format.difference;
  const properties = (style ? `<w:rStyle w:val="${style}"/>` : "") + formatting(format);
  return `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;
};
export const formattedRuns = (content: FormattedText, style?: string) => pieces(content).map(({ text, format }) => run(text, format, style)).join("");
export const styledRun = (text: string, style: string, properties = "") =>
  `<w:r><w:rPr><w:rStyle w:val="${style}"/>${properties}</w:rPr><w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;
/** A label, always written out in its own color. */
export const labelRun = (label: Label) => `<w:r><w:rPr><w:b/><w:color w:val="${LABEL_COLORS[label].text}"/></w:rPr><w:t>${label}</w:t></w:r>`;
export const paragraph = (runs: string, style?: string) => `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ""}${runs}</w:p>`;

/** Word stores sizes as whole twentieths of a point. */
export const inches = (count: number) => Math.round(count * 1440);

/** The background is a color, or the XML of one. */
export const cell = (width: number, content: string, background?: string) => {
  const shading = !background || background.startsWith("<") ? (background ?? "") : `<w:shd w:val="clear" w:color="auto" w:fill="${background}"/>`;
  return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${shading}</w:tcPr>${content}</w:tc>`;
};
/**
 * The widths are fixed, so that a large screenshot can't squeeze the other column. Word on the desktop goes by the cells
 * and Word in a browser by the grid, so both come from the same numbers.
 */
export const table = (widths: number[], rows: string[]) =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${sum(widths)}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
  `<w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join("")}</w:tblGrid>${rows.join("")}</w:tbl>`;
const sum = (numbers: number[]) => numbers.reduce((total, number) => total + number, 0);

/** A link to a bookmark in the same file. */
export const link = (bookmark: string, runs: string) => `<w:hyperlink w:anchor="${bookmark}" w:history="1">${runs}</w:hyperlink>`;
/** Marks a place that links can go to. Each needs its own ID and name in the file. */
export const bookmark = (id: number, name: string, runs: string) =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${runs}<w:bookmarkEnd w:id="${id}"/>`;
