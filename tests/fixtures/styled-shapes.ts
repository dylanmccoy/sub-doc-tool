/**
 * Formatting that comes from styles, with what Word shows for it. Each answer was checked against desktop Word. The
 * formatting is written as Word's own names, in the order b, i, caps, smallCaps, strike, dstrike, u, vertAlign.
 */
import { fn, p, parStyle, t, type DraftParts } from "./draft";
import { gone, parMark, tracked } from "./tracked-shapes";

const style = (type: "paragraph" | "character", id: string, format: string, basedOn = "") =>
  `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${basedOn && `<w:basedOn w:val="${basedOn}"/>`}` +
  `<w:rPr>${format}</w:rPr></w:style>`;

const stylesWith = (normal: string) =>
  `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr>${normal}</w:rPr></w:style>` +
  style("paragraph", "BoldPar", "<w:b/>", "Normal") +
  style("paragraph", "PlainPar", '<w:b w:val="0"/>', "BoldPar") +
  style("paragraph", "UnderlinedPar", '<w:u w:val="single"/>') +
  style("paragraph", "SmallCapsPar", "<w:smallCaps/>") +
  style("paragraph", "DoubleStruckPar", "<w:dstrike/>") +
  style("paragraph", "NotDoubleStruckPar", '<w:dstrike w:val="0"/>') +
  style("paragraph", "LoweredPar", '<w:vertAlign w:val="subscript"/>') +
  style("character", "DoubleStruck", "<w:dstrike/>") +
  style("character", "NotDoubleStruck", '<w:dstrike w:val="0"/>') +
  style("character", "Bold", "<w:b/>") +
  style("character", "BoldAgain", "<w:b/>", "Bold") +
  style("character", "BoldItalic", "<w:i/>", "Bold") +
  style("character", "NotBold", '<w:b w:val="0"/>') +
  style("character", "NotUnderlined", '<w:u w:val="none"/>') +
  style("character", "Raised", '<w:vertAlign w:val="superscript"/>');

export interface StyledShape {
  name: string;
  parts: DraftParts;
  /** The formatting of the word "Lamps", as Word shows it. */
  format: string;
}

const shape = (name: string, paragraph: string, run: string, format: string, defaults = "", normal = ""): StyledShape => ({
  name,
  format,
  parts: {
    body: p(parStyle(paragraph), `<w:r><w:rPr>${run}</w:rPr><w:t>Lamps</w:t></w:r>`, fn(1)),
    footnotes: { 1: "One." },
    styles: (defaults && `<w:docDefaults><w:rPrDefault><w:rPr>${defaults}</w:rPr></w:rPrDefault></w:docDefaults>`) + stylesWith(normal),
  },
});
/** Paragraphs that are joined, because the ends of all but the last were deleted. */
const joined = (name: string, format: string, ...paragraphs: string[]): StyledShape => ({
  name,
  format,
  parts: { body: paragraphs.join("") + p(t("The end.")), footnotes: { 1: "One." }, styles: stylesWith("") },
});
const deletedText = tracked("del", gone("Gone."));
const uses = (id: string) => `<w:rStyle w:val="${id}"/>`;

export const styledShapes: StyledShape[] = [
  shape("no formatting", "Normal", "", ""),
  shape("a paragraph style", "BoldPar", "", "b"),
  shape("a paragraph style that undoes the one it is based on", "PlainPar", "", ""),
  shape("a paragraph style, undone in the text", "BoldPar", '<w:b w:val="0"/>', ""),
  shape("a paragraph style, repeated in the text", "BoldPar", "<w:b/>", "b"),
  shape("a character style", "Normal", uses("Bold"), "b"),
  shape("a character style based on another", "Normal", uses("BoldItalic"), "b i"),
  shape("a character style that repeats the one it is based on", "Normal", uses("BoldAgain"), "b"),
  shape("a bold character style in a bold paragraph, which cancel out", "BoldPar", uses("Bold"), ""),
  shape("the same with bold set in the text too", "BoldPar", uses("Bold") + "<w:b/>", "b"),
  shape("a character style that isn't bold in a bold paragraph", "BoldPar", uses("NotBold"), "b"),
  shape("a paragraph style used on text, which Word ignores", "Normal", uses("BoldPar"), ""),
  shape("an underlined paragraph", "UnderlinedPar", "", "u=single"),
  shape("an underlined paragraph with a style that isn't", "UnderlinedPar", uses("NotUnderlined"), ""),
  shape("a double underline", "Normal", '<w:u w:val="double"/>', "u=double"),
  shape("small caps from a paragraph style, with all caps", "SmallCapsPar", "<w:caps/>", "caps smallCaps"),
  shape("superscript from a character style", "Normal", uses("Raised"), "vertAlign=superscript"),
  shape("superscript from a character style, undone in the text", "Normal", uses("Raised") + '<w:vertAlign w:val="baseline"/>', ""),
  shape("subscript and strikethrough", "Normal", '<w:strike/><w:vertAlign w:val="subscript"/>', "strike vertAlign=subscript"),
  shape("double strikethrough", "Normal", "<w:dstrike/>", "dstrike"),
  shape("double strikethrough from both styles, which doesn't cancel out", "DoubleStruckPar", uses("DoubleStruck"), "dstrike"),
  shape("a double strikethrough paragraph with a style that isn't", "DoubleStruckPar", uses("NotDoubleStruck"), ""),
  shape(
    "the document's default of double strikethrough, undone by the paragraph style and set again by the character style",
    "NotDoubleStruckPar",
    uses("DoubleStruck"),
    "dstrike",
    "<w:dstrike/>",
  ),
  shape("the document's default of double strikethrough, undone by both styles", "NotDoubleStruckPar", uses("NotDoubleStruck"), "", "<w:dstrike/>"),
  shape("a subscript paragraph with a superscript style", "LoweredPar", uses("Raised"), "vertAlign=superscript"),
  shape("a paragraph that uses the default style", "Normal", "", "i", "", "<w:i/>"),
  shape("a paragraph style that the file doesn't have, which means the default one", "Missing", "", "i", "", "<w:i/>"),
  joined("text joined to a heading, which gives it its style", "b", p(parMark("del"), t("Lamps"), fn(1)), p(parStyle("BoldPar"), t(" glow."))),
  joined("text joined to a heading whose own words were deleted", "b", p(parMark("del"), t("Lamps"), fn(1), t(" glow.")), p(parStyle("BoldPar"), deletedText)),
  joined("a heading joined to text whose own words were deleted", "", p(parMark("del", { style: "BoldPar" }), t("Lamps"), fn(1), t(" glow.")), p(deletedText)),
  joined(
    "text joined to a paragraph after a deleted heading",
    "u=single",
    p(parMark("del"), t("Lamps"), fn(1)),
    p(parMark("del", { style: "BoldPar" }), deletedText),
    p(parStyle("UnderlinedPar"), t(" glow.")),
  ),
  shape("the document's default", "Normal", "", "b", "<w:b/>"),
  shape("the document's default with a bold character style", "Normal", uses("Bold"), "b", "<w:b/>"),
  shape("the document's default with a character style that isn't bold", "Normal", uses("NotBold"), "", "<w:b/>"),
  shape("the document's default, undone in the text", "Normal", '<w:b w:val="0"/>', "", "<w:b/>"),
  shape("the document's default with a paragraph style that isn't bold", "PlainPar", "", "", "<w:b/>"),
  shape("the document's default with both styles bold", "BoldPar", uses("Bold"), "b", "<w:b/>"),
  shape("the document's default, a plain paragraph style and a bold character style", "PlainPar", uses("Bold"), "", "<w:b/>"),
  shape("the document's default, undone by both styles, which cancel out", "PlainPar", uses("NotBold"), "b", "<w:b/>"),
  shape("the document's default, a bold paragraph style and a plain character style", "BoldPar", uses("NotBold"), "", "<w:b/>"),
];
