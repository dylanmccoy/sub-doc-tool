import type { Document, Element } from "@xmldom/xmldom";
import { LeadError } from "./lead-error";
import { findHidingStyles, hasTrackedChanges, readParagraphs, type HidingStyles, type Paragraph } from "./paragraphs";
import { attachedText, type AttachedText } from "./sentences";
import { attr, damaged, elements, findW, valOf, WordFile } from "./word-file";

export interface Footnote extends AttachedText {
  number: number;
  /** The text of the footnote, with a line break between paragraphs. */
  btl: string;
}

export interface Draft {
  footnotes: Footnote[];
  warnings: string[];
}

export function readDraft(bytes: Uint8Array): Draft {
  const file = WordFile.open(bytes);
  const notesPart = file.related("footnotes");
  const notes = new Map((notesPart ? elements(notesPart, "footnote") : []).map((el) => [attr(el, "id"), el]));
  const settings = file.related("settings");
  const hidingStyles = findHidingStyles(file.related("styles"));

  const footnotes: Footnote[] = [];
  let customMarks = 0;
  let hasHiddenText = false;
  let hasEndnotes = false;
  const lookForWarnings = (paragraphs: Paragraph[]) => {
    hasHiddenText ||= paragraphs.some((par) => par.hasHiddenText);
    hasEndnotes ||= paragraphs.some((par) => par.hasEndnotes);
  };
  for (const { paragraphs, sectPr } of readSections(file.document, hidingStyles)) {
    lookForWarnings(paragraphs);
    const numbered = paragraphs.flatMap(({ text, marks }) => {
      const inParagraph = marks.filter((mark) => !mark.custom);
      customMarks += marks.length - inParagraph.length;
      const attached = attachedText(text.replaceAll("\n", " "), inParagraph.map((mark) => mark.offset));
      return inParagraph.map(({ id }, i) => ({ id, ...attached[i]! }));
    });
    if (numbered.length === 0) continue;

    const firstNumber = findFirstNumber(sectPr, settings, footnotes.length);
    numbered.forEach(({ id, atl, fullSentence }, i) => {
      const stored = notes.get(id);
      if (!stored) throw damaged();
      const note = readParagraphs(stored, hidingStyles);
      lookForWarnings(note);
      footnotes.push({
        number: firstNumber + i,
        atl,
        fullSentence,
        btl: note.map((par) => par.text).join("\n").trim(),
      });
    });
  }

  if (footnotes.length === 0) {
    const allDeleted = customMarks === 0 && elements(file.document, "footnoteReference").length > 0;
    throw new LeadError(whyNoFootnotes(customMarks > 0, hasEndnotes, allDeleted));
  }

  const warnings: string[] = [];
  if (customMarks > 0) {
    warnings.push(
      customMarks === 1
        ? "1 note with its own mark, such as *, was left out because it has no footnote number."
        : `${customMarks} notes with their own marks, such as *, were left out because they have no footnote numbers.`,
    );
  }
  if (hasTrackedChanges(file.document) || (notesPart && hasTrackedChanges(notesPart))) {
    warnings.push("This draft has tracked changes. The sub doc reads them as if they were all accepted.");
  }
  if (hasHiddenText) warnings.push("This draft has hidden text. It is not in the sub doc.");
  if (hasEndnotes) {
    warnings.push("This draft also has endnotes. They are not in the sub doc.");
  }
  return { footnotes, warnings };
}

function whyNoFootnotes(hasCustomMarks: boolean, hasEndnotes: boolean, allDeleted: boolean): string {
  if (hasEndnotes) {
    return (
      "This draft has endnotes instead of footnotes, so no sub doc was made. Convert them to footnotes in Word, save, " +
      "then try again."
    );
  }
  if (hasCustomMarks) {
    return "The only footnotes in this draft have their own marks, such as *, instead of numbers, so no sub doc was made.";
  }
  if (allDeleted) {
    return (
      "Every footnote in this draft is deleted in a tracked change, so no sub doc was made. To keep them, reject those " +
      "changes in Word, save, then try again."
    );
  }
  return (
    "This draft has no Word footnotes, so no sub doc was made. If it shows note numbers, they may have been typed by " +
    "hand instead of added with Insert Footnote in Word."
  );
}

function readSections(document: Document, hidingStyles: HidingStyles): { paragraphs: Paragraph[]; sectPr?: Element }[] {
  const body = findW(document.documentElement!, "body");
  if (!body) throw damaged();
  const sections: { paragraphs: Paragraph[]; sectPr?: Element }[] = [];
  let paragraphs: Paragraph[] = [];
  for (const paragraph of readParagraphs(body, hidingStyles)) {
    paragraphs.push(paragraph);
    if (paragraph.sectPr) {
      sections.push({ paragraphs, sectPr: paragraph.sectPr });
      paragraphs = [];
    }
  }
  return [...sections, { paragraphs, sectPr: findW(body, "sectPr") }];
}

/** The number of a section's first footnote, or an error when the tool can't know the numbers Word shows. */
function findFirstNumber(sectPr: Element | undefined, settings: Document | undefined, countSoFar: number): number {
  const setting = (name: string) =>
    valOf(findW(sectPr, "footnotePr"), name) ?? valOf(findW(settings?.documentElement ?? undefined, "footnotePr"), name);

  if ((setting("numFmt") ?? "decimal") !== "decimal") {
    throw new LeadError(
      "This draft's footnotes use a number format other than 1, 2, 3. In Word, open the Footnote and Endnote " +
        "settings, set Number format to 1, 2, 3, then save and try again.",
    );
  }
  const restart = setting("numRestart");
  const useContinuous =
    "In Word, open the Footnote and Endnote settings, set Numbering to Continuous, then save and try again.";
  if (restart === "eachPage") {
    throw new LeadError(
      `This draft's footnote numbers are set to restart on each page, which the tool can't follow. ${useContinuous}`,
    );
  }
  if (restart === "eachSect" && countSoFar > 0) {
    throw new LeadError(
      "This draft's footnote numbers restart in a later section, so two footnotes can have the same number. " +
        useContinuous,
    );
  }
  // Word adds a section's start value to the count so far, even in a later section.
  return Number(setting("numStart") ?? 1) + countSoFar;
}
