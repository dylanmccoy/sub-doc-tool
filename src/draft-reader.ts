import type { Document, Element } from "@xmldom/xmldom";
import { linksIn, type DraftLink } from "./draft-links";
import { readThreads } from "./article-comments";
import { placeComments, type CitedParagraph, type NoteText, type OtherThread, type PlacedThread } from "./comment-places";
import { OTHER_COMMENTS } from "./entry-fields";
import { LeadError } from "./lead-error";
import { joinLines, slice, trim, type FormatSpan, type FormattedText } from "./formatted-text";
import { hasTrackedChanges, readParagraphs, readTextBoxes, type Paragraph } from "./paragraphs";
import { attachedText } from "./sentences";
import { splitSources } from "./sources";
import { Styles } from "./styles";
import { RECORD_NAMESPACE } from "./record";
import { attr, damaged, elements, findW, valOf, WordFile } from "./word-file";

export interface Footnote {
  number: number;
  /** The part of the sentence after the previous footnote, if there is one. */
  atl: string;
  fullSentence: string;
  /** The text of the footnote, with a line break between paragraphs. */
  btl: string;
  /** Resolved destinations. Older sub docs did not record these. */
  links?: { atl: DraftLink[]; btl: DraftLink[] };
  /** Where each of those texts is formatted. */
  formats: Record<"atl" | "fullSentence" | "btl", FormatSpan[]>;
  /** The BTL cut into the sources it cites. There is always at least one. Put back together, they are exactly the BTL. */
  sources: FormattedText[];
  /** The article comments on its BTL, its mark or its sentence. */
  comments?: PlacedThread[];
}

export interface Draft {
  footnotes: Footnote[];
  /** The article comments that aren't on any of those, in the order of the article, and then those in footnotes, text boxes and endnotes. */
  otherComments: OtherThread[];
  warnings: string[];
}

export function readDraft(bytes: Uint8Array): Draft {
  const file = WordFile.open(bytes);
  const bodyLinks = file.webLinks();
  const noteLinks = file.webLinks("footnotes");
  const notesPart = file.related("footnotes");
  const notes = new Map((notesPart ? elements(notesPart, "footnote") : []).map((el) => [attr(el, "id"), el]));
  const settings = file.related("settings");
  const styles = new Styles(file.related("styles"));

  const footnotes: Footnote[] = [];
  const cited: CitedParagraph[] = [];
  const noteParagraphs = new Map<string | null, NoteText>();
  let customMarks = 0;
  let hasHiddenText = false;
  let hasEndnotes = false;
  const lookForWarnings = (paragraphs: Paragraph[]) => {
    hasHiddenText ||= paragraphs.some((par) => par.hasHiddenText);
    hasEndnotes ||= paragraphs.some((par) => par.hasEndnotes);
  };
  for (const { paragraphs, sectPr } of readSections(file.document, styles)) {
    lookForWarnings(paragraphs);
    let count = footnotes.length;
    const numbered = paragraphs.flatMap((paragraph) => {
      const { marks } = paragraph;
      const inParagraph = marks.filter((mark) => !mark.custom);
      customMarks += marks.length - inParagraph.length;
      const onOneLine = { text: paragraph.text.replaceAll("\n", " "), formats: paragraph.formats };
      const attached = attachedText(onOneLine.text, inParagraph.map((mark) => mark.offset));
      cited.push({ paragraph, cited: attached.map(({ atl, fullSentence }) => ({ footnote: count++, atl, sentence: fullSentence })) });
      return inParagraph.map(({ id }, i) => {
        const { atl, fullSentence } = attached[i]!;
        return { id, atlLinks: linksIn([paragraph], bodyLinks, atl.start, atl.end), atl: slice(onOneLine, atl.start, atl.end), fullSentence: slice(onOneLine, fullSentence.start, fullSentence.end) };
      });
    });
    if (numbered.length === 0) continue;

    const firstNumber = findFirstNumber(sectPr, settings, footnotes.length);
    numbered.forEach(({ id, atl, atlLinks, fullSentence }, i) => {
      const stored = notes.get(id);
      if (!stored) throw damaged();
      const note = readParagraphs(stored, styles);
      lookForWarnings(note);
      noteParagraphs.set(id, { id, kind: "footnote", paragraphs: note, footnote: footnotes.length });
      const lines = joinLines(note);
      const btl = trim(lines);
      const start = lines.text.length - lines.text.trimStart().length;
      footnotes.push({
        number: firstNumber + i,
        atl: atl.text,
        links: { atl: atlLinks, btl: linksIn(note, noteLinks, start, start + btl.text.length) },
        fullSentence: fullSentence.text,
        btl: btl.text,
        formats: { atl: atl.formats, fullSentence: fullSentence.formats, btl: btl.formats },
        sources: splitSources(btl),
      });
    });
  }

  if (footnotes.length === 0) {
    if (file.relatedWith("customXml", RECORD_NAMESPACE)) {
      throw new LeadError("The file selected as the article draft is a sub doc that this tool made. Select the article draft.");
    }
    const allDeleted = hasTrackedChanges(file.document) && elements(file.document, "footnoteReference").length > 0;
    throw new LeadError(whyNoFootnotes(customMarks > 0, hasEndnotes, allDeleted));
  }

  // A comment can also be on a footnote that isn't in the sub doc, such as a deleted one.
  for (const [id, stored] of notes) if (!noteParagraphs.has(id)) noteParagraphs.set(id, { id: id ?? "", kind: "footnote", paragraphs: readParagraphs(stored, styles) });
  // The sub doc has nothing from text boxes and endnotes, but a comment can be on their words.
  const endnotesPart = file.related("endnotes");
  const boxes = [file.document, notesPart, endnotesPart].flatMap((part) => (part ? readTextBoxes(part, styles) : []));
  const outside = [
    ...boxes.map((paragraphs, i): NoteText => ({ id: `text box ${i}`, kind: "text box", paragraphs })),
    ...(endnotesPart ? elements(endnotesPart, "endnote") : []).map((el, i): NoteText => ({ id: `endnote ${i}`, kind: "endnote", paragraphs: readParagraphs(el, styles) })),
  ];
  const { placed, others } = placeComments(readThreads(file, styles), cited, [...noteParagraphs.values(), ...outside]);
  for (const [i, comments] of placed) footnotes[i]!.comments = comments;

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
  if (others.length > 0) warnings.push(aboutOthers(others));
  return { footnotes, otherComments: others, warnings };
}

function aboutOthers(others: OtherThread[]): string {
  const count = others.reduce((total, { thread }) => total + thread.length, 0);
  const [comments, them] = count === 1 ? ["1 article comment isn't", "It is"] : [`${count} article comments, counting replies, aren't`, "They are"];
  return `${comments} tied to a footnote in the sub doc. ${them} under “${OTHER_COMMENTS.title}” near the end of it.`;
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

function readSections(document: Document, styles: Styles): { paragraphs: Paragraph[]; sectPr?: Element }[] {
  const body = findW(document.documentElement!, "body");
  if (!body) throw damaged();
  const sections: { paragraphs: Paragraph[]; sectPr?: Element }[] = [];
  let paragraphs: Paragraph[] = [];
  for (const paragraph of readParagraphs(body, styles)) {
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
