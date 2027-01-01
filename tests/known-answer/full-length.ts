/**
 * Makes a second, full-length pair from a real article kept outside the repo. It changes the article's own Word file
 * and notes the right answer for each change as it makes it.
 *
 * It never works out where a sentence ends. It changes only footnotes where that is certain, such as one whose mark
 * follows a period and comes before a capital letter.
 */
import { execFileSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { dirname } from "node:path";
import { XMLSerializer, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import type { AnsweredSource, AnswerKey, ArticleComment, KnownAnswerPair, Label, UnsureAnswer } from "./answer-key";
import { addComments, commentEnd, commentStart, editParts, type CommentToWrite } from "./comments";
import {
  child,
  childrenOf,
  insertAfter,
  isUpright,
  italicize,
  make,
  paragraphText,
  parse,
  remove,
  replaceText,
  resetIds,
  runLike,
  runsBetween,
  track,
  W,
  within,
} from "./word-xml";

const ARTICLE_FOOTNOTES = 210;

/** The private folder, which is only in the main checkout, never in another worktree. */
export function privateFolder(): string {
  try {
    const args = ["rev-parse", "--path-format=absolute", "--git-common-dir"];
    const git = execFileSync("git", args, { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] });
    return `${dirname(git.trim())}/private`;
  } catch {
    return "private"; // A copy of the repo without Git.
  }
}

/** Count all Word footnote marks, including custom marks. */
export function findLocalArticle(folder = `${privateFolder()}/test-articles`, marks = ARTICLE_FOOTNOTES): Uint8Array | undefined {
  if (!existsSync(folder)) return undefined;
  return readdirSync(folder, { recursive: true, encoding: "utf8" })
    .filter((name) => name.endsWith(".docx"))
    .map((name) => new Uint8Array(readFileSync(`${folder}/${name}`)))
    .find((docx) => countFootnotes(docx) === marks);
}

function countFootnotes(docx: Uint8Array): number {
  try {
    return strFromU8(unzipSync(docx)["word/document.xml"]!).split("<w:footnoteReference ").length - 1;
  } catch {
    return 0; // Not a Word file, such as the "~$" file Word makes while a document is open.
  }
}

interface Note {
  /** Its number in round 1. */
  number: number;
  /** The run with its mark, and the paragraph that is in. */
  mark: Element;
  paragraph: Element;
  /** The footnote's own element, and its first paragraph. */
  element: Element;
  text: Element;
  btl: string;
  sources: string[];
  sourcesUncertain?: true;
  /** Its text is only plain runs, so parts of it can be moved around. */
  plain: boolean;
  /** Its mark ends a sentence, and so does the mark before it, so its sentence has no other footnote. */
  ownSentence: boolean;
  endsSentence: boolean;
  /** No sentence can end between its mark and the next one. */
  sharesSentenceWithNext: boolean;
  aloneInParagraph: boolean;
  /** It is "ibid", so it depends on the footnote before it. */
  isIbid: boolean;
  isReferredTo: boolean;
}

/** The answer for a footnote that was changed or added. Text is as in round 1, before renumbering. */
interface Outcome {
  label: "New" | "Changed" | "Minor";
  change: string;
  from: number[];
  sources: AnsweredSource[];
  splitFrom?: number;
  orUnsure?: UnsureAnswer;
}

const REFERENCE = /(?<=\(n )\d+(?=[),;])/g;

/**
 * Splits a footnote into sources only when it is plain where each one ends: at semicolons outside brackets and
 * quotation marks, in a footnote with no other sentence or signal inside it.
 */
export function splitWhenCertain(btl: string): string[] | undefined {
  let depth = 0;
  let outside = "";
  const sources: string[] = [];
  let start = 0;
  for (let i = 0; i < btl.length; i++) {
    if ("([".includes(btl[i]!)) depth++;
    if (depth === 0) outside += btl[i];
    if (")]".includes(btl[i]!)) depth--;
    if (depth !== 0 || btl[i] !== ";" || btl[i + 1] !== " ") continue;
    sources.push(btl.slice(start, i + 1));
    start = i + 2;
  }
  sources.push(btl.slice(start));
  const opensQuote = (text: string) => (text.match(/(?<=^|[\s(])['‘"“]/g) ?? []).length;
  const closesQuote = (text: string) => (text.match(/['’"”](?=[\s.,;)]|$)/g) ?? []).length;
  const unclear =
    depth !== 0 ||
    btl.includes("\n") ||
    // Another sentence.
    /[.?!]['’"”]?\s+['‘"“]?(?:\p{Lu}|(?:see|cf|eg|ibid)\b)/u.test(outside) ||
    // Words that go on after a semicolon, instead of a name, title or signal.
    sources.slice(1).some((source) => !/^(?:['‘"“]?\p{Lu}|(?:see|cf|eg|ibid)\b)/u.test(source)) ||
    /\S.*\b(?:see|cf)\b/i.test(outside.replace(/(^|; )(?:see|cf)\b/gi, "$1")) ||
    sources.some((source) => opensQuote(source) > closesQuote(source));
  return unclear ? undefined : sources;
}

const INVENTED = {
  sentence: "Lanterns were taxed in much the same way.",
  phrase: " in most towns",
  ending: "was left for the harbor council and the keepers of lanterns to settle among themselves",
  sources: ["Lantern Act of 1802, s 4", "Harbor Town Ledger (1803) 14", "Wick Rules (1808) 3", "Glass Duty Order (1806) 7"],
};

export function makeFullLengthPair(article: Uint8Array): KnownAnswerPair {
  resetIds();
  const files = unzipSync(article);
  const documentXml = parse(strFromU8(files["word/document.xml"]!));
  const footnotesXml = parse(strFromU8(files["word/footnotes.xml"]!));
  const notes = readNotes(within(documentXml, "p"), within(footnotesXml, "footnote"));
  const footnotesRoot = footnotesXml.documentElement!;
  const save = (comments: CommentToWrite[]) => {
    const xml = (document: typeof documentXml) => () => new XMLSerializer().serializeToString(document);
    return addComments(
      editParts(article, { "word/document.xml": xml(documentXml), "word/footnotes.xml": xml(footnotesXml) }),
      comments,
    );
  };

  // Choosing footnotes. Each change is kept away from the others, so that no two affect the same footnote.
  const taken = new Set<number>();
  const at = (number: number) => notes[number - 1];
  let searchFrom = 0;
  const take = (fits: (note: Note) => boolean): Note => {
    const order = [...notes.slice(searchFrom), ...notes.slice(0, searchFrom)];
    const found = order.find((note) => {
      const nearby = [-2, -1, 0, 1, 2].some((step) => taken.has(note.number + step));
      return !nearby && !note.isIbid && !at(note.number + 1)?.isIbid && fits(note);
    });
    if (!found) throw new Error("This article has no footnote that fits one of the changes");
    taken.add(found.number);
    // Spread the changes over the whole article.
    searchFrom = (found.number + 5) % notes.length;
    return found;
  };
  const separable = (count: number) => (note: Note) => note.plain && !note.sourcesUncertain && note.sources.length >= count;
  const noSignal = (note: Note) => !/^(?:see|eg|cf)\b/i.test(note.btl);
  const hasNoReferences = (note: Note) => !note.btl.match(REFERENCE);
  const replaceable = (note: Note) => note.plain && !note.isReferredTo;

  // Round 1 is the article itself with a few comments.
  const comments = makeComments(take, documentXml);
  const round1 = save(comments.round1.map(({ comment }) => comment));
  const round1Comments = comments.round1.map(({ comment, note }) => describeComment(comment, note.number));
  comments.applyRound2();

  const outcomes = new Map<string, Outcome>();
  const deleted: AnswerKey["deleted"] = [];
  const idOf = (mark: Element) => within(mark, "footnoteReference")[0]!.getAttributeNS(W, "id")!;
  const record = (note: Note, outcome: Omit<Outcome, "from"> & { from?: number[] }) =>
    outcomes.set(idOf(note.mark), { from: [note.number], ...outcome });
  /** The note's sources as they were, except as said. */
  const sourcesOf = (note: Note, needsNewSignOffs: boolean): AnsweredSource[] =>
    note.sources.map((text, i) => ({ text, previous: { footnote: note.number, source: i + 1 }, needsNewSignOffs }));
  const inventedSource = (index: number, end = "."): AnsweredSource => ({
    text: INVENTED.sources[index]! + end,
    needsNewSignOffs: true,
  });

  let nextNote = Math.max(...notes.map((note) => Number(idOf(note.mark)))) + 1;
  /** Copies a footnote and its mark under a new ID, with no text. */
  const copyEmpty = (note: Note) => {
    const id = String(nextNote++);
    const mark = note.mark.cloneNode(true) as Element;
    within(mark, "footnoteReference")[0]!.setAttributeNS(W, "w:id", id);
    const element = note.element.cloneNode(true) as Element;
    element.setAttributeNS(W, "w:id", id);
    const text = child(element, "p")!;
    const length = paragraphText(text).length;
    runsBetween(text, leadingSpace(text), length).forEach(remove);
    childrenOf(element).slice(1).forEach(remove);
    // Word's ID for the paragraph belongs to the original.
    for (const name of ["paraId", "textId"]) text.removeAttribute(`w14:${name}`);
    footnotesRoot.appendChild(element);
    return { id, mark, text };
  };
  const setSources = (text: Element, sources: AnsweredSource[], like: Element) =>
    text.appendChild(runLike(like, sources.map((source) => source.text).join(" ")));
  /** Where a source starts and ends in its paragraph, up to the next source. */
  const rangeOf = (note: Note, index: number): [from: number, to: number] => {
    const start = leadingSpace(note.text) + note.sources.slice(0, index).reduce((sum, source) => sum + source.length + 1, 0);
    return [start, start + note.sources[index]!.length + 1];
  };
  const runsOf = (note: Note, index: number) => runsBetween(note.text, ...rangeOf(note, index));
  const rewrite = (note: Note, sources: AnsweredSource[]) => {
    const runs = runsBetween(note.text, leadingSpace(note.text), paragraphText(note.text).length);
    setSources(note.text, sources, runs[0]!);
    runs.forEach(remove);
  };
  const deleteNote = (note: Note, change: string) => {
    deleted.push({ number: note.number, change });
    remove(note.element);
  };

  // Added footnotes, each with a new sentence after one that has certainly ended.
  for (const tracked of [false, false, true]) {
    const before = take((note) => note.endsSentence);
    const added = copyEmpty(before);
    const sources = tracked ? [inventedSource(0, ";"), inventedSource(1)] : [inventedSource(2)];
    setSources(added.text, sources, lastRunBefore(before));
    const sentence = runLike(lastRunBefore(before), ` ${INVENTED.sentence}`);
    insertAfter(sentence, before.mark);
    insertAfter(added.mark, sentence);
    if (tracked) [sentence, added.mark, ...textRuns(added.text)].forEach((run) => track("ins", run));
    const how = tracked ? " as a tracked change" : "";
    outcomes.set(added.id, { label: "New", change: `Added with a new sentence${how}`, from: [], sources });
  }

  // Deleted footnotes, whose sentences stay.
  for (const tracked of [false, false, true]) {
    const note = take((n) => n.ownSentence && replaceable(n));
    if (tracked) {
      deleted.push({ number: note.number, change: "Mark and footnote deleted as a tracked change" });
      [note.mark, ...textRuns(note.text)].forEach((run) => track("del", run));
    } else {
      deleteNote(note, "Mark and footnote deleted; its sentence stayed");
      remove(note.mark);
    }
  }

  // One sentence and footnote replaced by a completely different pair.
  {
    const note = take((n) => n.aloneInParagraph && replaceable(n));
    const added = copyEmpty(note);
    const paragraph = make(documentXml, "<w:p/>");
    const format = child(note.paragraph, "pPr");
    if (format) paragraph.appendChild(format.cloneNode(true));
    const sources = [inventedSource(3)];
    paragraph.appendChild(runLike(lastRunBefore(note), INVENTED.sentence));
    paragraph.appendChild(added.mark);
    setSources(added.text, sources, lastRunBefore(note));
    note.paragraph.parentNode!.replaceChild(paragraph, note.paragraph);
    deleteNote(note, "Paragraph and footnote replaced by a completely different pair");
    outcomes.set(added.id, { label: "New", change: "Paragraph and footnote replaced a completely different pair", from: [], sources });
  }

  // Sentences and footnotes edited.
  for (const tracked of [false, true]) {
    const note = take((n) => n.ownSentence && canAddPhrase(n));
    addPhrase(note, tracked);
    const how = tracked ? " as a tracked change" : "";
    record(note, { label: "Changed", change: `Words added to the sentence${how}`, sources: sourcesOf(note, true) });
  }
  {
    const note = take((n) => separable(2)(n) && canChangePage(n.sources.at(-1)!));
    const sources = sourcesOf(note, false);
    const last = sources.at(-1)!;
    const [from] = rangeOf(note, sources.length - 1);
    const page = /\d+(?=\.$)/.exec(last.text)!;
    const changed = String(Number(page[0]) + 1);
    replaceText(note.text, from + page.index, from + page.index + page[0].length, changed);
    last.text = `${last.text.slice(0, page.index)}${changed}.`;
    last.needsNewSignOffs = true;
    record(note, { label: "Changed", change: "Page or paragraph number of the last source changed", sources });
  }
  {
    const note = take(replaceable);
    const sources = [inventedSource(0, ";"), inventedSource(3)];
    rewrite(note, sources);
    record(note, { label: "Changed", change: "Footnote rewritten on the same sentence", sources });
  }
  {
    const note = take((n) => n.ownSentence && replaceable(n) && secondHalfOfSentence(n) !== undefined);
    const sources = [inventedSource(1)];
    replaceText(note.paragraph, ...secondHalfOfSentence(note)!, INVENTED.ending);
    rewrite(note, sources);
    record(note, {
      label: "Changed",
      change: "Footnote rewritten, and half of the sentence reworded",
      orUnsure: { because: "The footnote is completely different, and so is half of its sentence.", previous: [note.number], sources: [null] },
      sources,
    });
  }

  // A paragraph moved past at least ten other footnotes, to just before another paragraph.
  const newPlace = (note: Note) => {
    const distance = (n: Note) => Math.abs(n.number - note.number);
    return notes
      .filter((n) => distance(n) > 10 && at(n.number - 1)?.paragraph !== n.paragraph && !n.isIbid)
      .filter((n) => n.paragraph.parentNode === note.paragraph.parentNode)
      .sort((a, b) => distance(a) - distance(b))[0];
  };
  const isSectionEnd = (p: Element) => within(p, "sectPr").length > 0;
  const moved = take((n) => n.aloneInParagraph && !isSectionEnd(n.paragraph) && newPlace(n) !== undefined);
  const target = newPlace(moved)!.paragraph;
  target.parentNode!.insertBefore(moved.paragraph, target);

  // One footnote split in two, and two combined.
  {
    const note = take((n) => separable(3)(n) && noSignal(n) && !n.isReferredTo);
    const added = copyEmpty(note);
    const last = note.sources.length - 1;
    runsOf(note, last).forEach((run) => added.text.appendChild(run));
    // What is left now ends with the period.
    const end = paragraphText(note.text).trimEnd().length;
    replaceText(note.text, end - 1, paragraphText(note.text).length, ".");
    insertAfter(added.mark, note.mark);
    const sources = sourcesOf(note, false).slice(0, last);
    sources[last - 1]!.text = sources[last - 1]!.text.replace(/;$/, ".");
    record(note, { label: "Changed", change: "Split: its last source moved to its own footnote", sources });
    outcomes.set(added.id, {
      label: "New",
      change: "Split off the footnote before it",
      from: [],
      splitFrom: note.number,
      sources: [{ text: note.sources[last]!, needsNewSignOffs: true }],
    });
  }
  {
    const joinable = (n: Note) => separable(1)(n) && noSignal(n) && /[^.]\.$/.test(n.btl);
    const first = take((n) => {
      const next = at(n.number + 1);
      const after = at(n.number + 2);
      return Boolean(next) && n.sharesSentenceWithNext && !n.isReferredTo && joinable(n) && joinable(next!) && !after?.isIbid && !taken.has(n.number + 3);
    });
    const second = at(first.number + 1)!;
    taken.add(second.number);
    const text = first.btl.replace(/\.$/, "; ");
    const start = runsBetween(second.text, leadingSpace(second.text), paragraphText(second.text).length)[0]!;
    replaceText(first.text, paragraphText(first.text).trimEnd().length - 1, paragraphText(first.text).length, "; ");
    const runs = runsBetween(first.text, leadingSpace(first.text), leadingSpace(first.text) + text.length);
    runs.forEach((run) => start.parentNode!.insertBefore(run, start));
    remove(first.mark);
    remove(first.element);
    const sources = [...sourcesOf(first, true), ...sourcesOf(second, true)];
    const joint = sources[first.sources.length - 1]!;
    joint.text = joint.text.replace(/\.$/, ";");
    record(second, {
      label: "Changed",
      change: "Two footnotes in one sentence combined, so the ATL now covers both parts",
      from: [first.number, second.number],
      sources,
    });
  }

  // Formatting only.
  for (const tracked of [false, true]) {
    const note = take((n) => n.plain && hasNoReferences(n) && wordToItalicize(n) !== undefined);
    const [from, to] = wordToItalicize(note)!;
    runsBetween(note.text, from, to).forEach((run) => italicize(run, tracked));
    const how = tracked ? " as a tracked change" : "";
    record(note, { label: "Minor", change: `Italics added in the footnote${how}`, sources: sourcesOf(note, false) });
  }
  {
    const note = take((n) => n.ownSentence && hasNoReferences(n) && canAddPhrase(n) && isUpright(lastRunBefore(n)));
    italicize(splitLastRun(note, / \p{L}+(?=\.$)/u));
    record(note, { label: "Minor", change: "Italics added in the sentence", sources: sourcesOf(note, false) });
  }

  // Sources within a footnote.
  for (const tracked of [false, true]) {
    const how = tracked ? " as a tracked change" : "";
    {
      const note = take((n) => separable(3)(n) && noSignal(n));
      const sources = sourcesOf(note, false);
      const next = runsOf(note, 1)[0]!;
      const added = inventedSource(2, ";");
      const run = runLike(next, `${added.text} `);
      next.parentNode!.insertBefore(run, next);
      if (tracked) track("ins", run);
      sources.splice(1, 0, added);
      record(note, { label: "Changed", change: `Source added between two others${how}`, sources });
    }
    {
      const note = take((n) => separable(3)(n) && noSignal(n));
      const sources = sourcesOf(note, false);
      runsOf(note, 1).forEach((run) => (tracked ? track("del", run) : remove(run)));
      sources.splice(1, 1);
      record(note, { label: "Changed", change: `Second source removed${how}`, sources });
    }
  }
  {
    const note = take((n) => separable(3)(n) && noSignal(n));
    const sources = sourcesOf(note, false);
    const second = runsOf(note, 1);
    const first = runsOf(note, 0)[0]!;
    second.forEach((run) => first.parentNode!.insertBefore(run, first));
    sources.splice(0, 2, sources[1]!, sources[0]!);
    record(note, { label: "Changed", change: "First two sources swapped", sources });
  }

  // Every typed cross-reference is updated, except in one footnote where the author forgot.
  const forgotten = take((n) => separable(2)(n) && (n.btl.match(REFERENCE) ?? []).length === n.sources.length);
  const order = within(documentXml, "footnoteReference").filter((el) => (el.parentNode!.parentNode as Element).localName !== "del");
  const newNumbers = new Map(order.map((el, i) => [el.getAttributeNS(W, "id")!, i + 1]));
  const newNumberOf = new Map(notes.map((note) => [note.number, newNumbers.get(idOf(note.mark))]));
  const renumber = (text: string) => text.replace(REFERENCE, (old) => String(newNumberOf.get(Number(old))));
  for (const element of within(footnotesXml, "footnote")) {
    if (element === forgotten.element) continue;
    for (const p of within(element, "p")) {
      const references = [...paragraphText(p).matchAll(REFERENCE)].reverse();
      for (const { 0: old, index } of references) replaceText(p, index, index + old.length, renumber(`(n ${old})`).slice(3, -1));
    }
  }
  const pointsElsewhere = (text: string) => (text.match(REFERENCE) ?? []).some((old) => newNumberOf.get(Number(old)) !== Number(old));
  if (!forgotten.sources.some(pointsElsewhere)) throw new Error("The cross-references left alone still point to the same footnotes");
  record(forgotten, {
    label: "Changed",
    change: "Cross-references not updated, so they point to different footnotes",
    sources: sourcesOf(forgotten, false).map((source) => ({ ...source, needsNewSignOffs: pointsElsewhere(source.text) })),
  });

  const byId = new Map(notes.map((note) => [idOf(note.mark), note]));
  const answered = order.map((el, i): AnswerKey["round2"]["footnotes"][number] => {
    const id = el.getAttributeNS(W, "id")!;
    const number = i + 1;
    const note = byId.get(id);
    const outcome = outcomes.get(id);
    const uncertain = note?.sourcesUncertain && hasItsOwnText(outcome) ? { sourcesUncertain: true as const } : {};
    if (outcome) {
      const { from, sources, label, change, ...rest } = outcome;
      const text = note === forgotten ? (old: string) => old : renumber;
      return { number, previous: from, label, change, ...rest, ...uncertain, sources: sources.map((s) => ({ ...s, text: text(s.text) })) };
    }
    const renumbered = renumber(note!.btl) !== note!.btl;
    const label: Label = renumbered ? "Minor" : number === note!.number ? "Unchanged" : "Renumbered";
    const change = note === moved ? "Its paragraph moved" : "None of its own";
    const sources = sourcesOf(note!, false).map((source) => ({ ...source, text: renumber(source.text) }));
    return { number, previous: [note!.number], label, change: renumbered ? `${change}; cross-references renumbered` : change, ...uncertain, sources };
  });

  const round2 = save(comments.round2.map(({ comment }) => comment));
  return {
    round1,
    round2,
    key: {
      round1: {
        footnotes: notes.map(({ number, sources, sourcesUncertain }) => ({ number, sources, ...(sourcesUncertain && { sourcesUncertain }) })),
        comments: round1Comments,
      },
      round2: {
        footnotes: answered,
        comments: comments.round2.map(({ comment, note }) => describeComment(comment, newNumberOf.get(note.number)!)),
      },
      deleted: deleted.sort((a, b) => a.number - b.number),
    },
  };
}

/** Whether a footnote still has its own text, so that doubt about where its sources end still applies. */
const hasItsOwnText = (outcome?: Outcome) => !outcome || outcome.sources.some((source) => source.previous);

function readNotes(paragraphs: Element[], elements: Element[]): Note[] {
  const byId = new Map(elements.map((el) => [el.getAttributeNS(W, "id"), el]));
  const notes: Note[] = [];
  for (const paragraph of paragraphs) {
    const marks = within(paragraph, "footnoteReference");
    // The text before each mark, and after the last one.
    const between = [""];
    for (const el of within(paragraph, "r").flatMap(childrenOf)) {
      if (el.localName === "footnoteReference") between.push("");
      else if (el.localName === "t") between.push(between.pop()! + el.textContent!);
    }
    const endsSentence = (i: number) => /[\p{L})]\.$/u.test(between[i]!) && /^$|^ +[‘“]?\p{Lu}/u.test(between[i + 1]!);
    marks.forEach((reference, i) => {
      const element = byId.get(reference.getAttributeNS(W, "id"))!;
      const text = child(element, "p")!;
      const btl = childrenOf(element).map(paragraphText).join("\n").trim();
      const sources = splitWhenCertain(btl);
      const runs = childrenOf(text).filter((el) => el.localName !== "pPr");
      notes.push({
        number: notes.length + 1,
        mark: reference.parentNode as Element,
        paragraph,
        element,
        text,
        btl,
        sources: sources ?? [btl],
        ...(!sources && { sourcesUncertain: true }),
        plain:
          childrenOf(element).length === 1 &&
          runs.every((run) => run.localName === "r" && childrenOf(run).filter((el) => el.localName !== "rPr").length === 1),
        endsSentence: endsSentence(i),
        ownSentence: endsSentence(i) && (i === 0 || endsSentence(i - 1)),
        sharesSentenceWithNext: i + 1 < marks.length && !/[.?!:]/.test(between[i + 1]!) && /\p{L}/u.test(between[i + 1]!),
        aloneInParagraph: marks.length === 1 && endsSentence(i) && between[1] === "",
        isIbid: /^(?:see )?ibid/i.test(btl),
        isReferredTo: false,
      });
    });
  }
  const targets = new Set(notes.flatMap((note) => note.btl.match(REFERENCE) ?? []).map(Number));
  for (const note of notes) note.isReferredTo = targets.has(note.number);
  return notes;
}

const leadingSpace = (p: Element) => /^\s*/.exec(paragraphText(p))![0].length;
const textRuns = (p: Element) => within(p, "t").map((t) => t.parentNode as Element);

/** The run with the last text before a footnote's mark. */
function lastRunBefore(note: Note): Element {
  let run = note.mark.previousSibling;
  while (run && !(run.nodeType === 1 && (run as Element).localName === "r" && within(run as Element, "t").length > 0)) run = run.previousSibling;
  if (!run) throw new Error(`Nothing comes before footnote ${note.number}`);
  return run as Element;
}

const canAddPhrase = (note: Note) => / \p{L}+\.$/u.test(paragraphText(lastRunBefore(note)));
/** Where the second half of a note's sentence is, up to its period, if the sentence is long enough to keep a first half. */
function secondHalfOfSentence(note: Note): [from: number, to: number] | undefined {
  const sibling = (node: typeof note.mark.previousSibling): Element[] =>
    node ? [...sibling(node.previousSibling), ...(node.nodeType === 1 ? [node as Element] : [])] : [];
  const before = sibling(note.mark.previousSibling).map(paragraphText).join("");
  // Stopping at any punctuation may find less than the whole sentence, but never more.
  const ending = /[^.?!:;]*\.$/.exec(before)![0];
  const words = [...ending.matchAll(/\S+/g)];
  if (words.length < 12 || words.length > 30) return undefined;
  return [before.length - ending.length + words[Math.floor(words.length / 2)]!.index, before.length - 1];
}

const canChangePage = (source: string) => /(?:\s|–)\d+\.$/.test(source);

/** Splits the run before a mark around a match, and returns the run with just the match. */
function splitLastRun(note: Note, match: RegExp): Element {
  const run = lastRunBefore(note);
  const text = paragraphText(run);
  const found = match.exec(text)!;
  const parts = [text.slice(0, found.index), found[0], text.slice(found.index + found[0].length)].map((part) => runLike(run, part));
  parts.forEach((part) => run.parentNode!.insertBefore(part, run));
  remove(run);
  return parts[1]!;
}

function addPhrase(note: Note, tracked: boolean) {
  const phrase = splitLastRun(note, /(?=\.$)/);
  replaceEmpty(phrase, INVENTED.phrase);
  if (tracked) track("ins", phrase);
}

function replaceEmpty(run: Element, text: string) {
  within(run, "t")[0]!.textContent = text;
}

/** Where the first upright word of five letters or more is in a footnote. */
function wordToItalicize(note: Note): [from: number, to: number] | undefined {
  let offset = 0;
  for (const run of textRuns(note.text)) {
    const text = paragraphText(run);
    const word = /\p{L}{5,}/u.exec(text);
    if (word && isUpright(run)) return [offset + word.index, offset + word.index + word[0].length];
    offset += text.length;
  }
  return undefined;
}

interface PlacedComment {
  comment: CommentToWrite;
  note: Note;
}

/** Comments on footnote marks: one that gets a reply and is resolved, one that is deleted, and one that is new. */
function makeComments(take: (fits: (note: Note) => boolean) => Note, document: Parameters<typeof make>[0]) {
  const comment = (id: number, text: string, extra: Partial<CommentToWrite> = {}): CommentToWrite => ({
    id,
    durableId: (0x20000000 + id).toString(16).toUpperCase(),
    author: "Editor B",
    date: "2026-01-06T11:00:00Z",
    text,
    resolved: false,
    ...extra,
  });
  // Each on a sentence with no other footnote, so that it belongs in exactly one entry.
  const alone = (note: Note) => note.ownSentence;
  const [kept, dropped, added] = [take(alone), take(alone), take(alone)] as const;
  const attach = (note: Note, id: number, replyTo?: number) => {
    note.mark.parentNode!.insertBefore(make(document, commentStart(id)), note.mark);
    const answered = within(document, "commentReference").find((el) => el.getAttributeNS(W, "id") === String(replyTo));
    const range = make(document, `<w:x>${commentEnd(id)}</w:x>`);
    // Word needs a reply to come after the comment it answers.
    childrenOf(range).reverse().forEach((el) => insertAfter(el, answered?.parentNode ?? note.mark));
  };
  const detach = (id: number) => {
    for (const name of ["commentRangeStart", "commentRangeEnd", "commentReference"]) {
      const el = within(document, name).find((found) => found.getAttributeNS(W, "id") === String(id))!;
      remove(name === "commentReference" ? el.parentNode! : el);
    }
  };
  const first = comment(1, "Check this footnote.");
  const second = comment(2, "Is this still needed?");
  attach(kept, 1);
  attach(dropped, 2);
  return {
    round1: [{ comment: first, note: kept }, { comment: second, note: dropped }] as PlacedComment[],
    round2: [
      { comment: { ...first, resolved: true }, note: kept },
      { comment: comment(3, "Checked.", { author: "Editor C", replyTo: first.durableId, resolved: true }), note: kept },
      { comment: comment(4, "Add a page number."), note: added },
    ] as PlacedComment[],
    applyRound2() {
      detach(2);
      attach(kept, 3, 1);
      attach(added, 4);
    },
  };
}

const describeComment = ({ id: _, ...comment }: CommentToWrite, footnote: number): ArticleComment => ({
  ...comment,
  words: "",
  footnotes: [footnote],
});
