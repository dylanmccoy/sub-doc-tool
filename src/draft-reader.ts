import type { Document, Element } from "@xmldom/xmldom";
import { LeadError } from "./lead-error";
import { sentenceAt } from "./sentences";
import { attr, childElements, damaged, elements, isW, W, WordFile } from "./word-file";

export interface Footnote {
  number: number;
  /** The whole sentence the footnote is attached to. */
  fullSentence: string;
  /** The text of the footnote, with a line break between paragraphs. */
  btl: string;
}

export interface Draft {
  footnotes: Footnote[];
  warnings: string[];
}

interface Mark {
  offset: number;
  id: string;
  /** Typed by the author, such as *, so Word gives it no number. */
  custom: boolean;
}

interface Paragraph {
  text: string;
  marks: Mark[];
  /** Contains tracked changes. */
  tracked: boolean;
  /** Set on the last paragraph of every section but the final one. */
  sectPr?: Element;
}

export function readDraft(bytes: Uint8Array): Draft {
  const file = WordFile.open(bytes);
  const notesPart = file.related("footnotes");
  const notes = new Map((notesPart ? elements(notesPart, "footnote") : []).map((el) => [attr(el, "id"), el]));
  const settings = file.related("settings");

  const footnotes: Footnote[] = [];
  let customMarks = 0;
  let tracked = false;
  for (const { paragraphs, sectPr } of readSections(file.document)) {
    tracked ||= paragraphs.some((par) => par.tracked);
    const marks = paragraphs.flatMap(({ text, marks }) => marks.map((mark) => ({ ...mark, text })));
    const numbered = marks.filter((mark) => !mark.custom);
    customMarks += marks.length - numbered.length;
    if (numbered.length === 0) continue;

    // Word adds a section's start value to the count so far, even in a later section.
    const firstNumber = numberingStart(sectPr, settings) + footnotes.length;
    numbered.forEach(({ offset, id, text }, i) => {
      const stored = notes.get(id);
      if (!stored) throw damaged();
      const note = readParagraphs(stored);
      tracked ||= note.some((par) => par.tracked);
      footnotes.push({
        number: firstNumber + i,
        fullSentence: sentenceAt(text.replaceAll("\n", " "), offset),
        btl: note.map((par) => par.text).join("\n").trim(),
      });
    });
  }

  const hasEndnotes = elements(file.document, "endnoteReference").length > 0;
  if (footnotes.length === 0) throw new LeadError(whyNoFootnotes(customMarks > 0, hasEndnotes));

  const warnings: string[] = [];
  if (customMarks > 0) {
    warnings.push(
      customMarks === 1
        ? "1 note with its own mark, such as *, was left out because it has no footnote number."
        : `${customMarks} notes with their own marks, such as *, were left out because they have no footnote numbers.`,
    );
  }
  if (tracked) {
    warnings.push(
      "This draft has tracked changes. This version of the tool leaves out deleted text and keeps inserted text, but " +
        "can miss other tracked changes. For a reliable sub doc, accept or reject them all in Word first.",
    );
  }
  if (hasEndnotes) {
    warnings.push("This draft also has endnotes. They are not in the sub doc.");
  }
  return { footnotes, warnings };
}

function whyNoFootnotes(hasCustomMarks: boolean, hasEndnotes: boolean): string {
  if (hasEndnotes) {
    return (
      "This draft has endnotes instead of footnotes, so no sub doc was made. Convert them to footnotes in Word, save, " +
      "then try again."
    );
  }
  if (hasCustomMarks) {
    return "The only footnotes in this draft have their own marks, such as *, instead of numbers, so no sub doc was made.";
  }
  return (
    "This draft has no Word footnotes, so no sub doc was made. If it shows note numbers, they may have been typed by " +
    "hand instead of added with Insert Footnote in Word."
  );
}

function readSections(document: Document): { paragraphs: Paragraph[]; sectPr?: Element }[] {
  const body = childElements(document.documentElement!).find((el) => isW(el, "body"));
  if (!body) throw damaged();
  const sections: { paragraphs: Paragraph[]; sectPr?: Element }[] = [];
  let paragraphs: Paragraph[] = [];
  for (const paragraph of readParagraphs(body)) {
    paragraphs.push(paragraph);
    if (paragraph.sectPr) {
      sections.push({ paragraphs, sectPr: paragraph.sectPr });
      paragraphs = [];
    }
  }
  return [...sections, { paragraphs, sectPr: childElements(body).find((el) => isW(el, "sectPr")) }];
}

/** The section's first number, or an error when Word shows anything but 1, 2, 3 straight through. */
function numberingStart(sectPr: Element | undefined, settings: Document | undefined): number {
  const setting = (name: string) => {
    for (const parent of [sectPr, settings?.documentElement]) {
      const options = parent && childElements(parent).find((el) => isW(el, "footnotePr"));
      const option = options && childElements(options).find((el) => isW(el, name));
      if (option) return attr(option, "val");
    }
    return null;
  };
  if ((setting("numFmt") ?? "decimal") !== "decimal" || (setting("numRestart") ?? "continuous") !== "continuous") {
    throw new LeadError(
      "This draft's footnotes aren't numbered 1, 2, 3 straight through. In Word, open the Footnote and Endnote " +
        "settings, set the number format to 1, 2, 3 and the numbering to Continuous, then save and try again.",
    );
  }
  return Number(setting("numStart") ?? 1);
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

function readParagraphs(root: Element): Paragraph[] {
  const paragraphs: Paragraph[] = [];

  const visit = (el: Element, current?: Paragraph) => {
    const name = el.localName!;
    if (el.namespaceURI !== W) {
      if (name === "Fallback") return; // The same content again, for older versions of Word.
      if (name === "oMath") {
        if (current) current.text += "[equation]";
        return;
      }
    } else if (name === "p") {
      current = { text: "", marks: [], tracked: false };
      paragraphs.push(current);
    } else if (name === "sectPr") {
      if (current) current.sectPr = el;
      return;
    } else if (current) {
      if (TRACKED.has(name)) current.tracked = true;
      if (name === "del" || name === "moveFrom") return;
      if (name === "drawing" || name === "pict") {
        // Pictures and text boxes beside the text aren't part of the sentence.
        if (childElements(el).some((child) => child.localName === "inline")) current.text += "[image]";
        return;
      }
      if (name === "r") {
        const mark = childElements(el).find((child) => isW(child, "footnoteReference"));
        if (mark) {
          const custom = /^(1|true|on)$/.test(attr(mark, "customMarkFollows") ?? "");
          current.marks.push({ offset: current.text.length, id: attr(mark, "id") ?? "", custom });
          if (custom) return; // The rest of the run is the mark the author typed.
        }
      }
      if (name === "t") current.text += el.textContent ?? "";
      else current.text += (el.parentNode as Element).localName === "r" ? (SHOWN_AS[name] ?? "") : "";
    }
    for (const child of childElements(el)) visit(child, current);
  };

  visit(root);
  return paragraphs;
}
