import type { Element } from "@xmldom/xmldom";
import { attr, childElements, elements, findW, isW } from "./word-file";
import { isGone } from "./paragraphs";

/** Where Word notes that a paragraph's end, a row or a cell was added or deleted, and not the words in it. */
const PROPERTIES = /^(?:rPr|trPr|tcPr|ctrlPr)$/;
/** The old settings of something whose formatting changed, and the ends of moved text. */
const LEFTOVERS = /^(?:\w+Change|(?:move(?:From|To)|customXml(?:Ins|Del|MoveFrom|MoveTo))Range(?:Start|End))$/;
const MARKS = /^(?:ins|del|moveFrom|moveTo|cellIns|cellMerge)$/;

/** Accepts every tracked change under an element, as if someone had chosen Accept All in Word. */
export function acceptChanges(el: Element): void {
  for (const child of childElements(el)) {
    if (isW(child, child.localName!) && LEFTOVERS.test(child.localName!)) el.removeChild(child);
    else if (PROPERTIES.test(el.localName!)) {
      if (isW(child, child.localName!) && (child.localName === "ins" || child.localName === "moveTo")) el.removeChild(child);
      else acceptChanges(child);
    } else if (child.localName !== "Fallback" && isGone(child)) removeDeletion(child);
    else {
      acceptChanges(child);
      if (isW(child, "ins") || isW(child, "moveTo")) unwrap(child);
      else if (isW(child, "tbl") && childElements(child).every((part) => !holdsRows(part))) el.removeChild(child);
    }
  }
  joinParagraphs(el);
}

const holdsRows = (part: Element) => isW(part, "tr") || elements(part, "tr").length > 0;

export function unwrap(el: Element): void {
  while (el.firstChild) el.parentNode!.insertBefore(el.firstChild, el);
  el.parentNode!.removeChild(el);
}

/** A field can start or end in deleted text without being deleted itself, and Word needs all of its parts. */
function removeDeletion(deletion: Element): void {
  const parts = elements(deletion, "fldChar");
  const count = (type: string) => parts.filter((part) => attr(part, "fldCharType") === type).length;
  if (count("begin") !== count("end")) {
    for (const part of parts) {
      const run = part.parentNode as Element;
      for (const other of childElements(run)) if (other !== part && !isW(other, "rPr")) run.removeChild(other);
      deletion.parentNode!.insertBefore(run, deletion);
    }
  }
  deletion.parentNode!.removeChild(deletion);
}

/** A paragraph whose end was deleted runs on into the next one, which gives its style. */
function joinParagraphs(parent: Element): void {
  const all = childElements(parent);
  all.forEach((p, i) => {
    if (!isW(p, "p")) return;
    const settings = findW(findW(p, "pPr"), "rPr");
    const marks = childElements(settings).filter((el) => isW(el, el.localName!) && MARKS.test(el.localName!));
    marks.forEach((mark) => settings!.removeChild(mark));
    const next = all[i + 1];
    if (!marks.some((mark) => mark.localName === "del" || mark.localName === "moveFrom") || !next || !isW(next, "p")) return;
    const start = findW(next, "pPr")?.nextSibling ?? (findW(next, "pPr") ? null : next.firstChild);
    for (const child of childElements(p)) if (!isW(child, "pPr")) next.insertBefore(child, start);
    parent.removeChild(p);
  });
}
