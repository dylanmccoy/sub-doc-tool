import type { Thread } from "./article-comments";
import { append, trim, type Format, type FormattedText } from "./formatted-text";
import type { Edit, Move, Paragraph, Step } from "./paragraphs";
import { attachedText, findSentences, type Span } from "./sentences";

/** An article comment and its replies, on the same words as in the article. */
export interface PlacedThread extends Span {
  thread: Thread;
  /** The text that its offsets are in. An endless one takes in whatever the entry shows there, such as why there is no ATL. */
  on: "ATL" | "BTL";
  /** What the article had, line by line, if a tracked change inserted, deleted or moved any of the commented words. */
  note?: FormattedText[];
}

/** A paragraph of the article, with the ATL of each of its numbered marks as offsets into its text. */
export interface CitedParagraph {
  paragraph: Paragraph;
  atls: { footnote: number; atl: Span }[];
}

/** The text of a footnote, including one that isn't in the sub doc. The BTL is all of it without the spaces around it. */
export interface NoteText {
  paragraphs: Paragraph[];
  footnote?: number;
}

export interface UnplacedThread {
  thread: Thread;
  /** The words it is on, including deleted ones. It is empty if it isn't on any. */
  words: string;
}

/** The text of a paragraph or a whole footnote, and everything in it in order. */
interface Block {
  text: string;
  steps: Located[];
  atls: CitedParagraph["atls"];
  /** Set for a footnote. */
  note?: { footnote?: number; btl: Span };
}
type Located = Step & { block: Block };
type TextStep = Extract<Located, { kind: "text" }>;

/** Where in the sub doc a comment goes. */
type Target = Omit<PlacedThread, "thread" | "note"> & { footnote: number };

const isText = (step: Located): step is TextStep => step.kind === "text";
const hasWord = (text: string) => /[\p{L}\p{N}]/u.test(text);
const textOf = (steps: Located[]) => steps.map((step) => (isText(step) || step.kind === "hidden" ? step.text : step.kind === "break" ? " " : "")).join("");
const oneLine = (text: string) => text.replace(/\s+/g, " ").trim();

/**
 * Finds the words in the sub doc for each article comment. One that isn't on the ATL or BTL of one footnote is left over.
 * Footnotes are given by their position in the draft.
 */
export function placeComments(threads: Thread[], cited: CitedParagraph[], notes: NoteText[]): { placed: Map<number, PlacedThread[]>; unplaced: UnplacedThread[] } {
  const steps = [...cited.map(paragraphBlock), ...notes.map(noteBlock)].flatMap((block) => block.steps);
  const placed = new Map<number, PlacedThread[]>();
  const unplaced: UnplacedThread[] = [];
  for (const { thread, covered, at } of mergeMoved(threads.map((thread) => findRange(thread, steps)))) {
    const { targets, followed } = at ? findTargets(covered, at, steps) : { targets: [], followed: false };
    const note = noteAbout(covered, followed);
    for (const { footnote, ...target } of targets) {
      placed.set(footnote, [...(placed.get(footnote) ?? []), { thread, ...target, ...(note && { note }) }]);
    }
    if (targets.length === 0) unplaced.push({ thread, words: oneLine(textOf(covered)) });
  }
  return { placed, unplaced };
}

function paragraphBlock({ paragraph, atls }: CitedParagraph): Block {
  const block: Block = { text: paragraph.text, steps: [], atls };
  block.steps = [...paragraph.steps, endOf(paragraph)].map((step) => ({ ...step, block }));
  return block;
}

function noteBlock({ paragraphs, footnote }: NoteText): Block {
  const text = paragraphs.map((one) => one.text).join("\n");
  const start = text.length - text.trimStart().length;
  const block: Block = { text, steps: [], atls: [], note: { footnote, btl: { start, end: Math.max(start, text.trimEnd().length) } } };
  let base = 0;
  for (const paragraph of paragraphs) {
    const from = base;
    block.steps.push(...[...paragraph.steps, endOf(paragraph)].map((step) => ({ ...step, at: step.at + from, block })));
    base += paragraph.text.length + 1;
  }
  return block;
}

const endOf = ({ text }: Paragraph): Step => ({ kind: "break", at: text.length, isGone: false });

interface Range {
  thread: Thread;
  /** Everything between the start and the end of the commented words. */
  covered: Located[];
  /** Its first anchor in the text. There is none if the file has lost it. */
  at?: Located;
}

/** Every comment in a thread is on the same words, so the first one that has an anchor counts. */
function findRange(thread: Thread, steps: Located[]): Range {
  for (const { id } of thread) {
    const find = (kind: Step["kind"]) => steps.findIndex((step) => step.kind === kind && "id" in step && step.id === id);
    const [start, reference] = [find("commentStart"), find("comment")];
    // Word shows the comment's mark at the end of its range.
    const end = [find("commentEnd"), reference].find((one) => one >= 0) ?? -1;
    const at = steps[[start, end].find((one) => one >= 0) ?? -1];
    if (at) return { thread, covered: start >= 0 ? steps.slice(start + 1, end) : [], at };
  }
  return { thread, covered: [] };
}

/**
 * When someone moves commented words with Track Changes on, Word leaves a comment in the old place and makes a copy in the new
 * one. Only the copy is still there once the change is accepted, so that one is kept, with any reply that it lacks.
 */
function mergeMoved(ranges: Range[]): Range[] {
  const isSame = (a: Thread[number], b: Thread[number]) =>
    a.author === b.author && a.date === b.date && a.paragraphs.map(({ text }) => text).join("\n") === b.paragraphs.map(({ text }) => text).join("\n");
  const things = (covered: Located[]) => covered.filter((step) => (isText(step) ? step.text.trim() : step.kind === "mark"));
  const isTwin = (before: Range, after: Range) => {
    const [old, current] = [things(before.covered), things(after.covered)];
    if (old.length === 0 || current.length === 0 || !old.every(({ isGone }) => isGone) || !isSame(before.thread[0], after.thread[0])) return false;
    if (old.some((a) => a.move && current.some((b) => b.move?.isNewPlace && a.move!.name === b.move.name))) return true;
    // Some moves are stored as a deletion and an insertion.
    return current.every(({ edit }) => edit === "inserted") && oneLine(textOf(old)) !== "" && oneLine(textOf(old)) === oneLine(textOf(current));
  };
  const result = new Set(ranges);
  const taken = new Set<Range>();
  for (const before of ranges) {
    const after = ranges.find((one) => one !== before && !taken.has(one) && isTwin(before, one));
    if (!after) continue;
    taken.add(after);
    result.delete(before);
    const missing = [...before.thread];
    const thread = after.thread.map((comment) => {
      const at = missing.findIndex((one) => isSame(one, comment));
      if (at < 0) return comment;
      const [old] = missing.splice(at, 1);
      return { ...comment, durableIds: [...comment.durableIds, ...old!.durableIds] };
    });
    after.thread = [...thread, ...missing] as Thread;
  }
  return [...result];
}

function findTargets(covered: Located[], at: Located, steps: Located[]): { targets: Target[]; followed: boolean } {
  const texts = covered.filter(isText);
  const kept = texts.filter(({ isGone }) => !isGone);
  const isEdited = texts.some(({ isGone, text }) => isGone && text.trim());
  const stay = (targets: Target[]) => ({ targets, followed: false });
  if (hasWord(textOf(kept)) || (!isEdited && textOf(kept).trim())) return stay(onWords(kept));

  const moved = followMove(texts, steps);
  if (moved) {
    const left = moved.filter(({ isGone }) => !isGone);
    return { targets: textOf(left).trim() ? onWords(left) : beside(moved, moved[0]!), followed: true };
  }
  const marks = covered.filter((step) => step.kind === "mark");
  if (!isEdited && marks.length > 0) {
    // The entry doesn't show the mark, so the comment is on everything the mark is attached to.
    const shown = marks.flatMap((mark) => mark.block.atls.filter((_, i) => numberedMarks(mark.block)[i] === mark));
    return stay(shown.map(({ footnote, atl }) => ({ footnote, on: "ATL", ...whole(atl.end - atl.start) })));
  }
  // Hidden words aren't in the sub doc, and nothing there would show what the comment was on.
  if (!isEdited && covered.some((step) => step.kind === "hidden" && step.text.trim())) return stay([]);
  return stay(beside(texts, texts[0] ?? at));
}

/** The marks of a paragraph that its ATLs belong to, in the same order. */
const numberedMarks = ({ steps }: Block) => steps.filter((step) => step.kind === "mark" && !step.custom && !step.isGone);

/** Attaches a comment to words that are still there, if they are all in one ATL or BTL. Marks in a row share an ATL. */
function onWords(kept: TextStep[]): Target[] {
  const words = kept.filter(({ text }) => text.trim());
  const [first, last] = [words[0]!, words.at(-1)!];
  if (words.some(({ block }) => block !== first.block)) return [];
  const start = first.at + first.text.length - first.text.trimStart().length;
  const end = last.at + last.text.trimEnd().length;
  const { note, atls } = first.block;
  if (note) return note.footnote === undefined ? [] : [{ footnote: note.footnote, on: "BTL", start: start - note.btl.start, end: end - note.btl.start }];
  const inOne = (span: Span): Target[] =>
    atls.filter(({ atl }) => contains(atl, span)).map(({ footnote, atl }) => ({ footnote, on: "ATL", start: span.start - atl.start, end: span.end - atl.start }));
  const all = inOne({ start, end });
  // The punctuation around the words can belong to the ATL before or after.
  const inner = /[\p{L}\p{N}](?:.*[\p{L}\p{N}])?/su.exec(first.block.text.slice(start, end));
  return all.length > 0 || !inner ? all : inOne({ start: start + inner.index, end: start + inner.index + inner[0].length });
}

const contains = (outer: Span, inner: Span) => outer.start < outer.end && outer.start <= inner.start && inner.end <= outer.end;

/** Attaches a comment whose words are gone to the next word in the ATL or BTL they were in, or to the one before. */
function beside(gone: TextStep[], at: Located): Target[] {
  const { block } = at;
  if (block.note) {
    const { footnote, btl } = block.note;
    return footnote === undefined ? [] : [{ footnote, on: "BTL", ...nearestWord(block.text.slice(btl.start, btl.end), at.at - btl.start) }];
  }
  return atlsAround(gone, at).map(({ footnote, atl }) => ({ footnote, on: "ATL", ...nearestWord(block.text.slice(atl.start, atl.end), at.at - atl.start) }));
}

function nearestWord(text: string, at: number): Span {
  const words = Array.from(text.matchAll(/[\p{L}\p{N}](?:[^\s—–]*[\p{L}\p{N}])?/gu), ({ index, 0: word }) => ({ start: index, end: index + word.length }));
  return words.find(({ end }) => end > at) ?? words.at(-1) ?? whole(text.length);
}

const whole = (length: number): Span => ({ start: 0, end: length || Infinity });

/**
 * The ATLs that words which are gone were in. That goes by the paragraph as it was before the tracked changes, because a deleted
 * sentence with its own footnote isn't part of the next one. If their mark is gone too, it is the ATL that now has the rest of
 * their sentence.
 */
function atlsAround(gone: TextStep[], at: Located): CitedParagraph["atls"] {
  const { block } = at;
  const before = paragraphBefore(block, at, gone);
  const attached = attachedText(before.text, before.marks.map(({ offset }) => offset));
  const touched = attached.map(({ atl }, i) => ({ atl, mark: before.marks[i]!.step })).filter(({ atl }) => atl.start < before.words.end && before.words.start < atl.end);
  if (new Set(touched.map(({ atl }) => atl.start)).size > 1) return [];
  const marks = numberedMarks(block);
  const own = touched.flatMap(({ atl, mark }) => (contains(atl, before.words) && !mark.isGone ? (block.atls[marks.indexOf(mark)] ?? []) : []));
  if (own.length > 0) {
    // Marks that shared an ATL can each have their own now.
    const { atl } = own.find((one) => one.atl.start <= at.at && at.at <= one.atl.end) ?? own[0]!;
    return own.filter((one) => one.atl.start === atl.start && one.atl.end === atl.end);
  }

  const sentence = findSentences(before.text, before.marks.map(({ offset }) => offset)).find(({ end }) => end > before.words.start);
  const isLeft = before.kept.some(({ start, end }) => sentence && start < sentence.end && sentence.start < end && hasWord(before.text.slice(Math.max(start, sentence.start), Math.min(end, sentence.end))));
  if (!isLeft) return [];
  const next = marks.findIndex((mark) => block.steps.indexOf(mark) > block.steps.indexOf(at));
  const spaces = /^\s*/.exec(block.text.slice(at.at))![0].length;
  const limit = marks[next]?.at ?? Infinity;
  const from = Math.min(at.at + spaces, limit);
  const nextAtl = block.atls[next]?.atl;
  const isInNext = from === limit && nextAtl !== undefined && nextAtl.start <= from;
  return block.atls.filter(({ atl }) => (isInNext ? atl.start === nextAtl!.start && atl.end === nextAtl!.end : atl.start <= from && from < atl.end));
}

/** The paragraph that something was in before the tracked changes. Text that was inserted and then deleted counts too. */
function paragraphBefore({ steps }: Block, at: Located, gone: TextStep[]): { text: string; marks: { offset: number; step: Located }[]; words: Span; kept: Span[] } {
  const index = steps.indexOf(at);
  const start = steps.slice(0, index).map(({ kind }) => kind).lastIndexOf("break") + 1;
  const length = steps.slice(start).findIndex(({ kind }, i) => kind === "break" && start + i >= index);
  let text = "";
  const marks: { offset: number; step: Located }[] = [];
  const kept: Span[] = [];
  let position = 0;
  let first: number | undefined;
  let last = 0;
  for (const step of steps.slice(start, length < 0 ? undefined : start + length)) {
    if (step === at) position = text.length;
    if (!step.isGone && (step.edit === "inserted" || step.edit === "movedHere")) continue;
    if (step.kind === "mark" && !step.custom) marks.push({ offset: text.length, step });
    if (!isText(step)) continue;
    const from = text.length;
    text += step.text.replaceAll("\n", " ");
    if (!step.isGone) kept.push({ start: from, end: text.length });
    if (gone.includes(step) && step.text.trim()) {
      first ??= from + step.text.length - step.text.trimStart().length;
      last = from + step.text.trimEnd().length;
    }
  }
  // A deleted comma after a mark belongs to the ATL before it, but the words after the comma don't.
  const inner = first === undefined ? null : /[\p{L}\p{N}](?:.*[\p{L}\p{N}])?/su.exec(text.slice(first, last));
  if (inner) [first, last] = [first! + inner.index, first! + inner.index + inner[0].length];
  return { text, marks, words: first === undefined ? { start: position, end: position + 1 } : { start: first, end: last }, kept };
}

/** Finds the new place of words that were moved. */
function followMove(texts: TextStep[], steps: Located[]): TextStep[] | undefined {
  const first = texts.find(({ edit, text }) => edit === "movedAway" && text.trim());
  if (!first) return undefined;
  const pieces = steps.filter(isText);
  const old = movesIn(pieces, false).find((one) => one.includes(first))!;
  const words = texts.filter((step) => old.includes(step));
  const text = textOf(old);
  const start = textOf(old.slice(0, old.indexOf(first))).length;
  const wanted = textOf(words);
  const places = movesIn(pieces, true).filter((one) => sameMove(one[0]!.move!, first.move!));
  const same = places.filter((one) => textOf(one) === text);
  if (same.length === 1) return cut(same[0]!, start, start + wanted.length);
  // Someone changed the text after moving it. The words have to be there once, or it isn't certain which ones they are.
  const found = first.move!.name ? places.flatMap((one) => [...textOf(one).matchAll(literally(wanted.trim()))].map(({ index }) => cut(one, index, index + wanted.trim().length))) : [];
  return found.length === 1 ? found[0] : undefined;
}

const sameMove = (a: Move, b: Move) => a.name === b.name;
const literally = (text: string) => new RegExp(text.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&"), "gu");

/** The text of each move, in its old or its new place, without what was changed there since. */
function movesIn(pieces: TextStep[], isNewPlace: boolean): TextStep[][] {
  const moves: TextStep[][] = [];
  let previous = -2;
  pieces.forEach((step, i) => {
    if (step.move?.isNewPlace !== isNewPlace || step.edit === (isNewPlace ? "inserted" : "deleted")) return;
    // Without a name, only text that is stored together is one move.
    const same = step.move.name ? moves.find(([one]) => sameMove(one!.move!, step.move!)) : previous === i - 1 && !moves.at(-1)?.[0]!.move!.name ? moves.at(-1) : undefined;
    if (same) same.push(step);
    else moves.push([step]);
    previous = i;
  });
  return moves;
}

/** Cuts pieces of text to a part of what they say together. */
function cut(pieces: TextStep[], start: number, end: number): TextStep[] {
  let at = 0;
  return pieces.flatMap((step) => {
    const [from, to] = [Math.max(0, start - at), Math.min(step.text.length, end - at)];
    at += step.text.length;
    // What is gone takes up no room.
    return from < to ? [from === 0 && to === step.text.length ? step : { ...step, text: step.text.slice(from, to), at: step.isGone ? step.at : step.at + from }] : [];
  });
}

const MARKED: Record<Edit, Format> = {
  deleted: { strikethrough: true },
  inserted: { underline: "single" },
  movedAway: { strikethrough: true },
  movedHere: { underline: "double" },
};

/** Says what the article had, if tracked changes made any difference to the commented words. */
function noteAbout(covered: Located[], followed: boolean): FormattedText[] | undefined {
  const pieces: { text: string; edit?: Edit }[] = [];
  for (const step of covered) {
    if (!isText(step) && step.kind !== "break") continue;
    const text = isText(step) ? step.text.replaceAll("\n", " ") : " ";
    const edit = isText(step) ? (followed && step.edit === "movedAway" ? "movedHere" : step.edit) : undefined;
    const last = pieces.at(-1);
    if (last && last.edit === edit) last.text += text;
    else pieces.push({ text, edit });
  }
  const without = (...edits: Edit[]) => oneLine(pieces.map(({ text, edit }) => (edit && edits.includes(edit) ? "" : text)).join(""));
  const isChanged = pieces.some(({ text, edit }) => edit && text.trim()) || without("deleted", "movedAway") !== without("inserted", "movedHere");
  if (!isChanged) return undefined;

  const words: FormattedText = { text: "", formats: [] };
  for (const { text, edit } of pieces) append(words, text, edit && MARKED[edit]);
  const article: FormattedText = { text: 'In the article, this comment was on "', formats: [] };
  const { text, formats } = trim(words);
  article.formats = formats.map(({ start, end, format }) => ({ start: start + article.text.length, end: end + article.text.length, format }));
  article.text += `${text}"`;

  // The marks could be hard to see, or lost when someone copies the text.
  const list = (edit: Edit, before: string, after = "") => {
    const quotes = pieces.filter((piece) => piece.edit === edit).map((piece) => (piece.text.trim() ? `"${oneLine(piece.text)}"` : "a space"));
    return quotes.length > 0 ? [`${before} ${joinWords(quotes)}${after}`] : [];
  };
  const changes = [...list("deleted", "deleted"), ...list("inserted", "inserted"), ...list("movedHere", "moved", " here"), ...list("movedAway", "moved", " somewhere else")];
  return [article, { text: `Tracked changes ${joinWords(changes)}.`, formats: [] }];
}

const joinWords = (words: string[]) => (words.length < 2 ? words.join("") : `${words.slice(0, -1).join(", ")} and ${words.at(-1)}`);
