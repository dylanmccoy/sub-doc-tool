/**
 * Extends a 2-round full-length known-answer pair to a 3rd round so every carry-over, sign-off, expiry,
 * comment, and returning-footnote rule is tested across three real rounds.
 */
import { XMLSerializer, type Element } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readDraft } from "../../src/draft-reader";
import type { AnsweredSource, ArticleComment, KnownAnswerPair, Label } from "./answer-key";
import { addComments, commentEnd, commentStart, editParts, type CommentToWrite } from "./comments";
import { splitWhenCertain } from "./full-length";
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
  runLike,
  runsBetween,
  track,
  W,
  within,
} from "./word-xml";

export interface Round3FootnoteAnswer {
  number: number;
  /** Round 2 footnote number(s) it matches; empty if New or returned from Round 1. */
  previous: number[];
  /** Round 1 footnote number if this footnote was deleted in Round 2 and returned in Round 3. */
  returnedFromRound1?: number;
  /** Round 2 footnote number it was split from, if New by split. */
  splitFrom?: number;
  label: Label;
  change: string;
  sources: AnsweredSource[];
  sourcesUncertain?: true;
}

export interface FullLengthThreeRounds extends KnownAnswerPair {
  round3: Uint8Array;
  round3Key: {
    footnotes: Round3FootnoteAnswer[];
    deleted: { number: number; change: string }[];
    comments: ArticleComment[];
    /** Round 2 footnotes that were edited in Round 2 and untouched in Round 3 (previous text must expire). */
    expiredPreviousText: number[];
    /** Round 1 deleted footnote number that returned in Round 3, if one qualified. */
    returnedFromRound1?: number;
  };
}

interface Note {
  number: number;
  mark: Element;
  paragraph: Element;
  element: Element;
  text: Element;
  btl: string;
  sources: string[];
  sourcesUncertain?: true;
  plain: boolean;
  ownSentence: boolean;
  endsSentence: boolean;
  sharesSentenceWithNext: boolean;
  aloneInParagraph: boolean;
  isIbid: boolean;
  isReferredTo: boolean;
  touchedInRound2: boolean;
}

interface Outcome {
  label: "New" | "Changed" | "Minor";
  change: string;
  from: number[];
  sources: AnsweredSource[];
  splitFrom?: number;
  returnedFromRound1?: number;
}

const REFERENCE = /(?<=\(n )\d+(?=[),;])/g;
const INVENTED = {
  sentence: "Beacon lamps remained lit until dawn.",
  phrase: " after sunset",
  sources: [
    "Beacon Act of 1814, s 2",
    "Port Warden Ledger (1815) 9",
    "Tide Signal Rules (1816) 4",
    "Harbor Oil Order (1817) 12",
  ],
};

function stripComments(docx: Uint8Array): Uint8Array {
  const files = unzipSync(docx);
  delete files["word/comments.xml"];
  delete files["word/commentsExtended.xml"];
  delete files["word/commentsIds.xml"];
  const doc = parse(strFromU8(files["word/document.xml"]!));
  for (const name of ["commentRangeStart", "commentRangeEnd", "commentReference"]) {
    for (const el of within(doc, name)) {
      remove(name === "commentReference" ? (el.parentNode as Element) : el);
    }
  }
  const xml = new XMLSerializer().serializeToString(doc);
  const rels = strFromU8(files["word/_rels/document.xml.rels"]!).replace(/<Relationship Id="known-comments[^"]*"[^>]*\/>/g, "");
  const types = strFromU8(files["[Content_Types].xml"]!).replace(/<Override PartName="\/word\/comments[^"]*"[^>]*\/>/g, "");
  files["word/document.xml"] = strToU8(xml);
  files["word/_rels/document.xml.rels"] = strToU8(rels);
  files["[Content_Types].xml"] = strToU8(types);
  return zipSync(files, { mtime: "2026-01-01T00:00:00" });
}

export function makeFullLengthThreeRounds(pair: KnownAnswerPair): FullLengthThreeRounds {
  // Start from Round 2 without its comment XML parts so we can write Round 3 comment threads cleanly.
  const baseRound2 = stripComments(pair.round2);
  const files = unzipSync(baseRound2);
  const documentXml = parse(strFromU8(files["word/document.xml"]!));
  const footnotesXml = parse(strFromU8(files["word/footnotes.xml"]!));
  const r2CommentFns = new Set(pair.key.round2.comments.flatMap((c) => c.footnotes));
  const touchedInR2 = new Set(
    pair.key.round2.footnotes
      .filter((f) => f.label === "Changed" || f.label === "New" || Boolean(f.orUnsure) || f.change.includes("Italics"))
      .map((f) => f.number),
  );
  // Keep every footnote with a Round 2 comment out of structural edits so comment assertions stay clean.
  const r2Sentences = readDraft(baseRound2).footnotes.map((f) => f.fullSentence);
  const notes = readNotes(within(documentXml, "p"), within(footnotesXml, "footnote"), touchedInR2, r2CommentFns);
  const footnotesRoot = footnotesXml.documentElement!;

  const taken = new Set<number>();
  const at = (number: number) => notes[number - 1];
  let searchFrom = 10;
  const take = (fits: (note: Note) => boolean): Note => {
    const order = [...notes.slice(searchFrom), ...notes.slice(0, searchFrom)];
    const found = order.find((note) => {
      const nearby = [-2, -1, 0, 1, 2].some((step) => taken.has(note.number + step));
      return !nearby && !note.touchedInRound2 && !note.isIbid && !at(note.number + 1)?.isIbid && fits(note);
    });
    if (!found) throw new Error("No untouched Round 2 footnote fits a Round 3 edit");
    taken.add(found.number);
    searchFrom = (found.number + 7) % notes.length;
    return found;
  };
  const separable = (count: number) => (note: Note) => note.plain && !note.sourcesUncertain && note.sources.length >= count;
  const noSignal = (note: Note) => !/^(?:see|eg|cf)\b/i.test(note.btl);
  const hasNoReferences = (note: Note) => !note.btl.match(REFERENCE);
  const replaceable = (note: Note) => note.plain && !note.isReferredTo;

  const outcomes = new Map<string, Outcome>();
  const deleted: { number: number; change: string }[] = [];
  const idOf = (mark: Element) => within(mark, "footnoteReference")[0]!.getAttributeNS(W, "id")!;
  const record = (note: Note, outcome: Omit<Outcome, "from"> & { from?: number[] }) =>
    outcomes.set(idOf(note.mark), { from: [note.number], ...outcome });
  const sourcesOf = (note: Note, needsNewSignOffs: boolean): AnsweredSource[] =>
    note.sources.map((text, i) => ({ text, previous: { footnote: note.number, source: i + 1 }, needsNewSignOffs }));
  const inventedSource = (index: number, end = "."): AnsweredSource => ({
    text: INVENTED.sources[index]! + end,
    needsNewSignOffs: true,
  });

  let nextNote = Math.max(...notes.map((note) => Number(idOf(note.mark)))) + 1;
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
    for (const name of ["paraId", "textId"]) text.removeAttribute(`w14:${name}`);
    footnotesRoot.appendChild(element);
    return { id, mark, text };
  };
  const setSources = (text: Element, sources: AnsweredSource[], like: Element) =>
    text.appendChild(runLike(like, sources.map((source) => source.text).join(" ")));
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

  // Round 3 comments: keep Round 2 thread (comment 1 + reply 3) and add reply 5; drop comment 4; add new comment 6.
  const r2Doc = parse(strFromU8(unzipSync(pair.round2)["word/document.xml"]!));
  const r2KeptComment = pair.key.round2.comments.find((c) => !c.replyTo && c.resolved)!;
  const r2ReplyComment = pair.key.round2.comments.find((c) => c.replyTo === r2KeptComment.durableId)!;
  const keptNote = notes[r2KeptComment.footnotes[0]! - 1]!;
  taken.add(keptNote.number);
  const newCommentNote = take((n) => n.ownSentence);
  const commentDefs: { comment: CommentToWrite; note: Note; replyToId?: number }[] = [
    {
      comment: {
        id: 1,
        durableId: r2KeptComment.durableId,
        author: r2KeptComment.author,
        date: r2KeptComment.date,
        text: r2KeptComment.text,
        resolved: true,
      },
      note: keptNote,
    },
    {
      comment: {
        id: 3,
        durableId: r2ReplyComment.durableId,
        author: r2ReplyComment.author,
        date: r2ReplyComment.date,
        text: r2ReplyComment.text,
        replyTo: r2KeptComment.durableId,
        resolved: true,
      },
      note: keptNote,
      replyToId: 1,
    },
    {
      comment: {
        id: 5,
        durableId: "20000005",
        author: "Editor A",
        date: "2026-03-01T10:00:00Z",
        text: "Confirmed for round 3.",
        replyTo: r2KeptComment.durableId,
        resolved: true,
      },
      note: keptNote,
      replyToId: 3,
    },
    {
      comment: {
        id: 6,
        durableId: "20000006",
        author: "Editor A",
        date: "2026-03-01T10:05:00Z",
        text: "Verify this source in round 3.",
        resolved: false,
      },
      note: newCommentNote,
    },
  ];
  for (const { comment, note, replyToId } of commentDefs) {
    note.mark.parentNode!.insertBefore(make(documentXml, commentStart(comment.id)), note.mark);
    const answered = replyToId === undefined
      ? undefined
      : within(documentXml, "commentReference").find((el) => el.getAttributeNS(W, "id") === String(replyToId));
    const range = make(documentXml, `<w:x>${commentEnd(comment.id)}</w:x>`);
    childrenOf(range).reverse().forEach((el) => insertAfter(el, answered?.parentNode ?? note.mark));
  }
  void r2Doc;

  // Added footnotes (plain and tracked).
  for (const tracked of [false, true]) {
    const before = take((note) => note.endsSentence);
    const added = copyEmpty(before);
    const sources = tracked ? [inventedSource(0, ";"), inventedSource(1)] : [inventedSource(2)];
    setSources(added.text, sources, lastRunBefore(before));
    const sentence = runLike(lastRunBefore(before), ` ${INVENTED.sentence}`);
    insertAfter(sentence, before.mark);
    insertAfter(added.mark, sentence);
    if (tracked) [sentence, added.mark, ...textRuns(added.text)].forEach((run) => track("ins", run));
    const how = tracked ? " as a tracked change" : "";
    outcomes.set(added.id, { label: "New", change: `Added with a new sentence in round 3${how}`, from: [], sources });
  }

  // Deleted footnotes (plain and tracked).
  for (const tracked of [false, true]) {
    const note = take((n) => n.ownSentence && replaceable(n));
    if (tracked) {
      deleted.push({ number: note.number, change: "Mark and footnote deleted as a tracked change in round 3" });
      [note.mark, ...textRuns(note.text)].forEach((run) => track("del", run));
    } else {
      deleteNote(note, "Mark and footnote deleted in round 3; its sentence stayed");
      remove(note.mark);
    }
  }

  // Try to restore one Round 1 deleted footnote whose sentence stayed untouched in Round 2.
  let returnedFromRound1: number | undefined;
  {
    const r1Files = unzipSync(pair.round1);
    const r1Doc = parse(strFromU8(r1Files["word/document.xml"]!));
    const r1Fns = parse(strFromU8(r1Files["word/footnotes.xml"]!));
    const r1Notes = readNotes(within(r1Doc, "p"), within(r1Fns, "footnote"), new Set(), new Set());
    const candidates = pair.key.deleted
      .filter((d) => d.change === "Mark and footnote deleted; its sentence stayed")
      .map((d) => r1Notes[d.number - 1]!)
      .filter((n) => n && n.plain && !n.isIbid && !n.btl.match(REFERENCE) && /\d/.test(n.btl));
    for (const candidate of candidates) {
      const sentence = sentenceBeforeMark(candidate);
      if (!sentence) continue;
      // Find the exact sentence text inside an untouched paragraph of Round 2.
      const matchParagraph = within(documentXml, "p").find((p) => {
        const text = paragraphText(p);
        const atIdx = text.indexOf(sentence);
        return atIdx >= 0 && text.indexOf(sentence, atIdx + 1) < 0;
      });
      if (!matchParagraph) continue;
      const atIdx = paragraphText(matchParagraph).indexOf(sentence);
      const endOffset = atIdx + sentence.length;
      // Find the run containing the end of the sentence and insert the restored footnote mark there.
      const anchor = splitRunAtOffset(matchParagraph, endOffset);
      if (!anchor) continue;
      const id = String(nextNote++);
      const mark = notes[0]!.mark.cloneNode(true) as Element;
      within(mark, "footnoteReference")[0]!.setAttributeNS(W, "w:id", id);
      const element = candidate.element.cloneNode(true) as Element;
      element.setAttributeNS(W, "w:id", id);
      for (const p of within(element, "p")) {
        for (const name of ["paraId", "textId"]) p.removeAttribute(`w14:${name}`);
      }
      footnotesRoot.appendChild(element);
      insertAfter(mark, anchor);
      const sources = candidate.sources.map((text): AnsweredSource => ({ text, needsNewSignOffs: true }));
      outcomes.set(id, {
        label: "New",
        change: `Returned from deleted round 1 FN ${candidate.number}`,
        from: [],
        returnedFromRound1: candidate.number,
        sources,
      });
      returnedFromRound1 = candidate.number;
      break;
    }
  }

  // Words added to a sentence (plain and tracked).
  for (const tracked of [false, true]) {
    const note = take((n) => n.ownSentence && canAddPhrase(n));
    addPhrase(note, tracked);
    const how = tracked ? " as a tracked change" : "";
    record(note, { label: "Changed", change: `Words added to the sentence in round 3${how}`, sources: sourcesOf(note, true) });
  }

  // Page number changed on the last source of a multi-source footnote.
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
    record(note, { label: "Changed", change: "Page number of the last source changed in round 3", sources });
  }

  // Footnote rewritten on the same sentence.
  {
    const note = take(replaceable);
    const sources = [inventedSource(0, ";"), inventedSource(3)];
    rewrite(note, sources);
    record(note, { label: "Changed", change: "Footnote rewritten on the same sentence in round 3", sources });
  }

  // One footnote split in two.
  {
    const note = take((n) => separable(3)(n) && noSignal(n) && !n.isReferredTo);
    const added = copyEmpty(note);
    const last = note.sources.length - 1;
    runsOf(note, last).forEach((run) => added.text.appendChild(run));
    const end = paragraphText(note.text).trimEnd().length;
    replaceText(note.text, end - 1, paragraphText(note.text).length, ".");
    insertAfter(added.mark, note.mark);
    const sources = sourcesOf(note, false).slice(0, last);
    sources[last - 1]!.text = sources[last - 1]!.text.replace(/;$/, ".");
    record(note, { label: "Changed", change: "Split in round 3: its last source moved to its own footnote", sources });
    outcomes.set(added.id, {
      label: "New",
      change: "Split off the footnote before it in round 3",
      from: [],
      splitFrom: note.number,
      sources: [{ text: note.sources[last]!, needsNewSignOffs: true }],
    });
  }

  // Two footnotes combined in one sentence (if an eligible pair sharing a fullSentence exists in Round 2).
  {
    const joinable = (n: Note) => separable(1)(n) && noSignal(n) && /[^.]\.$/.test(n.btl);
    const first = notes.find((n) => {
      const nearby = [-2, -1, 0, 1, 2].some((step) => taken.has(n.number + step));
      const next = at(n.number + 1);
      const after = at(n.number + 2);
      const sameFullSentence = Boolean(next) && r2Sentences[n.number - 1] === r2Sentences[next!.number - 1];
      return !nearby && !n.touchedInRound2 && !n.isIbid && sameFullSentence && !next!.touchedInRound2 && n.sharesSentenceWithNext && !n.isReferredTo && joinable(n) && joinable(next!) && !after?.isIbid && !taken.has(n.number + 3);
    });
    if (first) {
      taken.add(first.number);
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
      sources[first.sources.length - 1]!.text = sources[first.sources.length - 1]!.text.replace(/\.$/, ";");
      record(second, {
        label: "Changed",
        change: "Two footnotes combined in round 3",
        from: [first.number, second.number],
        sources,
      });
    }
  }

  // Formatting-only edit (italics in BTL, plain and tracked).
  for (const tracked of [false, true]) {
    const note = take((n) => n.plain && hasNoReferences(n) && wordToItalicize(n) !== undefined);
    const [from, to] = wordToItalicize(note)!;
    runsBetween(note.text, from, to).forEach((run) => italicize(run, tracked));
    const how = tracked ? " as a tracked change" : "";
    record(note, { label: "Minor", change: `Italics added in the footnote in round 3${how}`, sources: sourcesOf(note, false) });
  }

  // Source added between two others, source removed, and sources reordered.
  {
    const note = take((n) => separable(3)(n) && noSignal(n));
    const sources = sourcesOf(note, false);
    const next = runsOf(note, 1)[0]!;
    const added = inventedSource(2, ";");
    const run = runLike(next, `${added.text} `);
    next.parentNode!.insertBefore(run, next);
    sources.splice(1, 0, added);
    record(note, { label: "Changed", change: "Source added between two others in round 3", sources });
  }
  {
    const note = take((n) => separable(3)(n) && noSignal(n));
    const sources = sourcesOf(note, false);
    runsOf(note, 1).forEach(remove);
    sources.splice(1, 1);
    record(note, { label: "Changed", change: "Second source removed in round 3", sources });
  }
  {
    const note = take((n) => separable(3)(n) && noSignal(n));
    const sources = sourcesOf(note, false);
    const second = runsOf(note, 1);
    const first = runsOf(note, 0)[0]!;
    second.forEach((run) => first.parentNode!.insertBefore(run, first));
    sources.splice(0, 2, sources[1]!, sources[0]!);
    record(note, { label: "Changed", change: "First two sources swapped in round 3", sources });
  }

  // Move one paragraph >10 footnotes away.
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

  // Renumber typed cross-references across Round 3 (except the one forgotten in Round 2 stays untouched).
  const order = within(documentXml, "footnoteReference").filter((el) => (el.parentNode!.parentNode as Element).localName !== "del");
  const newNumbers = new Map(order.map((el, i) => [el.getAttributeNS(W, "id")!, i + 1]));
  const newNumberOf = new Map(notes.map((note) => [note.number, newNumbers.get(idOf(note.mark))]));
  const r2Forgotten = pair.key.round2.footnotes.find((f) => f.change.includes("not updated"))?.number;
  const forgottenEl = r2Forgotten ? notes[r2Forgotten - 1]?.element : undefined;
  const renumber = (text: string) =>
    text.replace(REFERENCE, (old) => {
      const mapped = newNumberOf.get(Number(old));
      return mapped === undefined ? old : String(mapped);
    });
  for (const element of within(footnotesXml, "footnote")) {
    if (element === forgottenEl) continue;
    for (const p of within(element, "p")) {
      const references = [...paragraphText(p).matchAll(REFERENCE)].reverse();
      for (const { 0: old, index } of references) {
        const mapped = renumber(`(n ${old})`).slice(3, -1);
        if (mapped !== old) replaceText(p, index, index + old.length, mapped);
      }
    }
  }

  const byId = new Map(notes.map((note) => [idOf(note.mark), note]));
  const answered = order.map((el, i): Round3FootnoteAnswer => {
    const id = el.getAttributeNS(W, "id")!;
    const number = i + 1;
    const note = byId.get(id);
    const outcome = outcomes.get(id);
    const uncertain = note?.sourcesUncertain && (!outcome || outcome.sources.some((s) => s.previous)) ? { sourcesUncertain: true as const } : {};
    if (outcome) {
      const { from, sources, label, change, ...rest } = outcome;
      return {
        number,
        previous: from,
        label,
        change,
        ...rest,
        ...uncertain,
        sources: sources.map((s) => ({ ...s, text: renumber(s.text) })),
      };
    }
    const isForgotten = note!.number === r2Forgotten;
    const renumbered = !isForgotten && renumber(note!.btl) !== note!.btl;
    const label: Label = renumbered ? "Minor" : number === note!.number ? "Unchanged" : "Renumbered";
    const change = note === moved ? "Its paragraph moved" : "None of its own";
    const textFn = isForgotten ? (s: string) => s : renumber;
    return {
      number,
      previous: [note!.number],
      label,
      change: renumbered ? `${change}; cross-references renumbered` : change,
      ...uncertain,
      sources: sourcesOf(note!, false).map((source) => ({ ...source, text: textFn(source.text) })),
    };
  });

  const expiredPreviousText = pair.key.round2.footnotes
    .filter((f) => f.label === "Changed" && !taken.has(f.number))
    .map((f) => newNumberOf.get(f.number))
    .filter((n): n is number => n !== undefined);

  const xml = (doc: typeof documentXml) => () => new XMLSerializer().serializeToString(doc);
  const round3 = addComments(
    editParts(baseRound2, { "word/document.xml": xml(documentXml), "word/footnotes.xml": xml(footnotesXml) }),
    commentDefs.map(({ comment }) => comment),
  );
  const comments: ArticleComment[] = commentDefs.map(({ comment: { id: _, ...rest }, note }) => ({
    ...rest,
    words: "",
    footnotes: [newNumberOf.get(note.number)!],
  }));

  return {
    ...pair,
    round3,
    round3Key: {
      footnotes: answered,
      deleted: deleted.sort((a, b) => a.number - b.number),
      comments,
      expiredPreviousText,
      returnedFromRound1,
    },
  };
}

function isInsideDel(el: Element): boolean {
  for (let at = el.parentNode as Element | null; at?.localName; at = at.parentNode as Element | null) {
    if (at.localName === "del") return true;
  }
  return false;
}

function readNotes(paragraphs: Element[], elements: Element[], touchedInR2: Set<number>, commentFns: Set<number>): Note[] {
  const byId = new Map(elements.map((el) => [el.getAttributeNS(W, "id"), el]));
  const notes: Note[] = [];
  for (const paragraph of paragraphs) {
    const marks = within(paragraph, "footnoteReference").filter((ref) => !isInsideDel(ref));
    const between = [""];
    for (const el of within(paragraph, "r").flatMap(childrenOf)) {
      if (isInsideDel(el)) continue;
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
      const number = notes.length + 1;
      notes.push({
        number,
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
        touchedInRound2: touchedInR2.has(number) || commentFns.has(number),
      });
    });
  }
  const targets = new Set(notes.flatMap((note) => note.btl.match(REFERENCE) ?? []).map(Number));
  for (const note of notes) note.isReferredTo = targets.has(note.number);
  return notes;
}

const leadingSpace = (p: Element) => /^\s*/.exec(paragraphText(p))![0].length;
const textRuns = (p: Element) => within(p, "t").map((t) => t.parentNode as Element);

function lastRunBefore(note: Note): Element {
  let run = note.mark.previousSibling;
  while (run && !(run.nodeType === 1 && (run as Element).localName === "r" && within(run as Element, "t").length > 0)) run = run.previousSibling;
  if (!run) throw new Error(`Nothing comes before footnote ${note.number}`);
  return run as Element;
}

function sentenceBeforeMark(note: Note): string | undefined {
  const sibling = (node: typeof note.mark.previousSibling): Element[] =>
    node ? [...sibling(node.previousSibling), ...(node.nodeType === 1 ? [node as Element] : [])] : [];
  const before = sibling(note.mark.previousSibling).map(paragraphText).join("");
  const match = /[^.?!:;]*\.$/.exec(before)?.[0]?.trim();
  return match && match.split(/\s+/).length >= 4 ? match : undefined;
}

function splitRunAtOffset(paragraph: Element, offset: number): Element | undefined {
  let seen = 0;
  for (const run of within(paragraph, "r")) {
    const tNodes = within(run, "t");
    if (tNodes.length === 0) continue;
    const text = paragraphText(run);
    const next = seen + text.length;
    if (offset > seen && offset <= next) {
      const cut = offset - seen;
      if (cut === text.length) return run;
      const left = runLike(run, text.slice(0, cut));
      const right = runLike(run, text.slice(cut));
      run.parentNode!.insertBefore(left, run);
      run.parentNode!.insertBefore(right, run);
      remove(run);
      return left;
    }
    seen = next;
  }
  return undefined;
}

const canAddPhrase = (note: Note) => / \p{L}+\.$/u.test(paragraphText(lastRunBefore(note)));
const canChangePage = (source: string) => /(?:\s|–)\d+\.$/.test(source);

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
  within(phrase, "t")[0]!.textContent = INVENTED.phrase;
  if (tracked) track("ins", phrase);
}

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
