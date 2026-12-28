import type { Element } from "@xmldom/xmldom";
import { sentenceAt } from "./sentences";
import { attr, childElements, elements, isW, WordFile } from "./word-file";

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

interface Paragraph {
  text: string;
  marks: { offset: number; id: string }[];
}

export function readDraft(bytes: Uint8Array): Draft {
  const file = WordFile.open(bytes);
  const notes = new Map(elements(file.related("footnotes")!, "footnote").map((el) => [attr(el, "id"), el]));

  const footnotes: Footnote[] = [];
  for (const { text, marks } of readParagraphs(file.document.documentElement!)) {
    for (const { offset, id } of marks) {
      footnotes.push({
        number: footnotes.length + 1,
        fullSentence: sentenceAt(text, offset),
        btl: readParagraphs(notes.get(id)!).map((par) => par.text).join("\n").trim(),
      });
    }
  }
  return { footnotes, warnings: [] };
}

function readParagraphs(root: Element): Paragraph[] {
  const paragraphs: Paragraph[] = [];
  const visit = (el: Element, current?: Paragraph) => {
    if (isW(el, "p")) {
      current = { text: "", marks: [] };
      paragraphs.push(current);
    } else if (current && isW(el, "t")) {
      current.text += el.textContent ?? "";
    } else if (current && isW(el, "footnoteReference")) {
      current.marks.push({ offset: current.text.length, id: attr(el, "id") ?? "" });
    }
    for (const child of childElements(el)) visit(child, current);
  };
  visit(root);
  return paragraphs;
}
