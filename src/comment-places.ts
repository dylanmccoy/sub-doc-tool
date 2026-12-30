import type { ArticleComment, Thread } from "./article-comments";
import { append, trim, type Format, type FormattedText } from "./formatted-text";
import type { Edit, Paragraph, Step } from "./paragraphs";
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
  id: string;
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
/** Something a comment can be on. A part that was cut from a step knows which one. */
type Item = Extract<Located, { kind: "text" | "mark" | "unshown" }> & { cutFrom?: Item };

/** Where in the sub doc a comment goes. */
type Target = Omit<PlacedThread, "thread" | "note"> & { footnote: number };

const isText = (step: Located): step is TextStep => step.kind === "text";
const isItem = (step: Located): step is Item => isText(step) || step.kind === "mark" || step.kind === "unshown";
const THING = "\uFFFC";
/** What is in some items, with a sign for each thing that isn't text, so that places in it can be compared. */
const contentOf = (items: Item[]) => items.map((one) => (isText(one) ? one.text : `${THING}${one.kind === "unshown" ? one.text : ""}`)).join("");
/** The step that an item is, or that it was cut from. */
const stepOf = (one: Item) => one.cutFrom ?? one;
/** Whether content can be recognized. A sign is the same for every endnote mark and picture, so it takes more than that. */
const isRecognizable = (content: string) => content.replaceAll(THING, "").trim() !== "";
const hasWord = (text: string) => /[\p{L}\p{N}]/u.test(text);
const textOf = (steps: Located[]) => steps.map((step) => (isText(step) || step.kind === "unshown" ? step.text : step.kind === "break" ? " " : "")).join("");
const oneLine = (text: string) => text.replace(/\s+/g, " ").trim();

/** The part of a text from its first word to its last. */
function wordsIn(text: string, { start, end }: Span): Span | undefined {
  const found = /[\p{L}\p{N}](?:.*[\p{L}\p{N}])?/su.exec(text.slice(start, end));
  return found ? { start: start + found.index, end: start + found.index + found[0].length } : undefined;
}

/**
 * Finds the words in the sub doc for each article comment. One that isn't on the ATL or BTL of one footnote is left over.
 * Footnotes are given by their position in the draft.
 */
export function placeComments(threads: Thread[], cited: CitedParagraph[], notes: NoteText[]): { placed: Map<number, PlacedThread[]>; unplaced: UnplacedThread[] } {
  const noteBlocks = new Map(notes.map((note) => [note.id, noteBlock(note)]));
  const steps = [...cited.map(paragraphBlock), ...noteBlocks.values()].flatMap((block) => block.steps);
  const placed = new Map<number, PlacedThread[]>();
  const unplaced: UnplacedThread[] = [];
  const moves = readMoves(steps);
  const ranges = threads.map((thread) => findRange(thread, steps));
  for (const { thread, covered, history = covered, at } of mergeMoved(ranges, moves, noteBlocks)) {
    const places = at ? findPlaces(covered, history, at, moves) : [];
    for (const { targets, note } of places) {
      for (const { footnote, ...target } of targets) placed.set(footnote, [...(placed.get(footnote) ?? []), { thread, ...target, ...(note && { note }) }]);
    }
    if (places.length === 0) unplaced.push({ thread, words: oneLine(textOf(covered)) });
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

interface CommentRange {
  thread: Thread;
  /** Everything between the start and the end of the commented words. */
  covered: Located[];
  /** The same with what its old place had, if it was merged with the comment there. */
  history?: Located[];
  /** Its first anchor in the text. There is none if the file has lost it. */
  at?: Located;
}

/** Every comment in a thread is on the same words, so the first one that has an anchor counts. */
function findRange(thread: Thread, steps: Located[]): CommentRange {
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
function mergeMoved(ranges: CommentRange[], moves: Moves, notes: Map<string, Block>): CommentRange[] {
  const isSame = (a: ArticleComment, b: ArticleComment) =>
    a.author === b.author && a.date === b.date && a.paragraphs.map(({ text }) => text).join("\n") === b.paragraphs.map(({ text }) => text).join("\n");
  const result = new Set(ranges);
  const taken = new Set<CommentRange>();
  for (const before of ranges) {
    if (before.covered.length === 0 || !withoutSpaces(before.covered).every(({ isGone }) => isGone)) continue;
    const after = ranges.find((one) => one !== before && !taken.has(one) && isSame(before.thread[0], one.thread[0]) && isCopy(before.covered, one.covered, moves, notes));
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
    const copied = followMoves(before.covered, moves).find(({ places }) => places.some((to) => isAt(to, after.covered, moves)));
    if (copied) after.history = splice(before.covered, copied.from, after.covered);
  }
  return [...result];
}

const withoutSpaces = (steps: Located[]) => steps.filter(isItem).filter((one) => contentOf([one]).trim());
/** Whether a comment is exactly where the moved words or things of another one are now. */
function isCopy(old: Located[], current: Located[], moves: Moves, notes: Map<string, Block>): boolean {
  const followed = followMoves(old, moves);
  if (followed.length > 0 || current.some((step) => step.move?.isNewPlace && step.edit !== "inserted")) return followed.some(({ places }) => places.some((to) => isAt(to, current, moves)));
  // Some moves are stored as a deletion and an insertion. A mark counts by the footnote it is for, since its copy has another ID.
  const contents = (steps: Located[]) => oneLine(steps.map((step) => (step.kind === "mark" ? textOf(notes.get(step.id)?.steps ?? []) : step.kind === "unshown" ? step.text || THING : textOf([step]))).join(""));
  const inserted = withoutSpaces(current);
  return inserted.every(({ edit }) => edit === "inserted") && isRecognizable(contents(inserted)) && contents(withoutSpaces(old)) === contents(inserted);
}

/**
 * Whether a comment is exactly on a part of a move. Anything can be between the moved words by now, but at their edges there is only
 * what a tracked change put there. Other words show that the comment is a wider one.
 */
function isAt(to: Item[], covered: Located[], { current }: Moves): boolean {
  const move = current.find((one) => one.includes(stepOf(to[0]!)))!;
  const isInMove = (step: Item) => move.includes(step);
  const items = withoutSpaces(covered);
  const between = runOf(to).filter(isItem).map(stepOf);
  if (!items.every((step) => isInMove(step) || between.includes(step) || step.edit === "inserted" || step.move?.isNewPlace)) return false;
  const [one, other] = [withoutSpaces(to), items.filter(isInMove)];
  return one.length === other.length && one.every((item, i) => stepOf(item) === stepOf(other[i]!)) && contentOf(one).trim() === contentOf(other).trim();
}

/** Puts what is in the new place of moved words where they were. */
const splice = (covered: Located[], from: Item[], here: Located[]): Located[] => {
  const first = covered.indexOf(from[0]!);
  return [...covered.slice(0, first), ...here, ...covered.slice(first).filter((step) => !from.includes(step as Item))];
};

/** Everything from the first to the last of some items, with what was put between them since. */
function runOf(items: Item[]): Located[] {
  const steps = [...new Set(items.map(({ block }) => block))].flatMap((block) => block.steps);
  const run = steps.slice(steps.indexOf(stepOf(items[0]!)), steps.indexOf(stepOf(items.at(-1)!)) + 1);
  return run.map((step) => items.find((one) => stepOf(one) === step) ?? step);
}

interface CommentPlace {
  targets: Target[];
  note?: FormattedText[];
}

/** Finds where in the sub doc a comment goes. That is several places only if its words were moved to several. */
function findPlaces(covered: Located[], history: Located[], at: Located, moves: Moves, isFollowed = false): CommentPlace[] {
  const items = covered.filter(isItem);
  const texts = items.filter(isText);
  const kept = texts.filter(({ isGone }) => !isGone);
  const isEdited = texts.some(({ isGone, text }) => isGone && text.trim());
  const place = (targets: Target[], had = history): CommentPlace[] => (targets.length > 0 ? [{ targets, note: noteAbout(had, moves) }] : []);
  if (hasWord(textOf(kept)) || (!isEdited && textOf(kept).trim())) return place(onWords(kept));

  const followed = isFollowed ? [] : followMoves(covered, moves).filter(({ places }) => places.length === 1).map(({ from, places }) => ({ from, run: runOf(places[0]!) }));
  if (followed.length > 0) {
    const left = (run: Located[]) => run.filter(isText).filter(({ isGone }) => !isGone);
    const alive = followed.filter(({ run }) => hasWord(textOf(left(run))));
    if (alive.length === 0) {
      const [{ from, run }] = followed as [(typeof followed)[number]];
      return findPlaces(run, splice(history, from, run), run[0]!, moves, true);
    }
    // Parts that are in the same ATL or BTL again have one comment.
    const together = new Map<string, typeof followed>();
    for (const one of alive) {
      const key = onWords(left(one.run)).map(({ on, footnote }) => `${on} ${footnote}`).join();
      if (key) together.set(key, [...(together.get(key) ?? []), one]);
    }
    return [...together.values()].flatMap((parts) =>
      place(onWords(parts.flatMap(({ run }) => left(run)).sort((a, b) => a.at - b.at)), parts.reduce((had, { from, run }) => splice(had, from, run), history)),
    );
  }
  if (isEdited) return place(beside(texts, texts[0]!));
  const marks = items.filter((step) => step.kind === "mark" && !step.custom);
  // The entry doesn't show the mark, so the comment is on everything the mark is attached to.
  if (marks.length > 0) return place(marks.flatMap((mark) => mark.block.atls.filter((_, i) => numberedMarks(mark.block)[i] === mark)).map(wholeAtl));
  const unshown = items.find((step) => !isText(step));
  // Nobody can tell where something went that was moved away without a certain new place.
  if (items.some(({ edit }) => edit === "movedAway")) return [];
  const thing = unshown ?? texts[0] ?? at;
  const { note } = thing.block;
  if (!note) return place(atlsWith(thing).map((one) => (unshown ? wholeAtl(one) : besideIn(one, thing))));
  if (!unshown) return place(beside(texts, thing));
  return place(note.footnote === undefined ? [] : [{ footnote: note.footnote, on: "BTL", ...whole(note.btl.end - note.btl.start) }]);
}

const wholeAtl = ({ footnote, atl }: CitedParagraph["atls"][number]): Target => ({ footnote, on: "ATL", ...whole(atl.end - atl.start) });

/** The marks of a paragraph that its ATLs belong to, in the same order. */
const numberedMarks = ({ steps }: Block) => steps.filter((step) => step.kind === "mark" && !step.custom && !step.isGone);

/**
 * The ATLs that a place without words is inside. It has to have words of the ATL on both sides, or its mark after it. At the edge of
 * an ATL it could as well belong to the sentence beside it.
 */
function atlsWith(at: Located): CitedParagraph["atls"] {
  const { steps, atls } = at.block;
  const index = steps.indexOf(at);
  const marks = numberedMarks(at.block);
  const wordAt = (step: TextStep, found: number) => atls.filter(({ atl }) => atl.start <= step.at + found && step.at + found < atl.end);
  const before = steps.slice(0, index).filter(isText).filter(({ isGone, text }) => !isGone && hasWord(text)).at(-1);
  const after = steps.slice(index).find((step): step is Item => !step.isGone && (isText(step) ? hasWord(step.text) : marks.includes(step)));
  if (!before || !after) return [];
  const last = before.text.search(/[\p{L}\p{N}][^\p{L}\p{N}]*$/u);
  const next = isText(after) ? wordAt(after, after.text.search(/[\p{L}\p{N}]/u)) : atls.slice(marks.indexOf(after)).slice(0, 1);
  return wordAt(before, last).filter(({ atl }) => next.some((one) => one.atl.start === atl.start && one.atl.end === atl.end));
}

/** Attaches a comment to words that are still there, if they are all in one ATL or BTL. Marks in a row share an ATL. */
function onWords(kept: TextStep[]): Target[] {
  const pieces = kept.filter(({ text }) => text.trim());
  const [first, last] = [pieces[0]!, pieces.at(-1)!];
  if (pieces.some(({ block }) => block !== first.block)) return [];
  const start = first.at + first.text.length - first.text.trimStart().length;
  const end = last.at + last.text.trimEnd().length;
  const { note, atls } = first.block;
  if (note) return note.footnote === undefined ? [] : [{ footnote: note.footnote, on: "BTL", start: start - note.btl.start, end: end - note.btl.start }];
  const inOne = (span: Span): Target[] =>
    atls.filter(({ atl }) => contains(atl, span)).map(({ footnote, atl }) => ({ footnote, on: "ATL", start: span.start - atl.start, end: span.end - atl.start }));
  const all = inOne({ start, end });
  // The punctuation around the words can belong to the ATL before or after.
  const words = wordsIn(first.block.text, { start, end });
  return all.length > 0 || !words ? all : inOne(words);
}

const contains = (outer: Span, inner: Span) => outer.start < outer.end && outer.start <= inner.start && inner.end <= outer.end;

/** Attaches a comment whose words are gone to the next word in the ATL or BTL they were in, or to the one before. */
function beside(gone: TextStep[], at: Located): Target[] {
  const { block } = at;
  if (block.note) {
    const { footnote, btl } = block.note;
    return footnote === undefined ? [] : [{ footnote, on: "BTL", ...nearestWord(block.text.slice(btl.start, btl.end), at.at - btl.start) }];
  }
  return atlsAround(gone, at).map((one) => besideIn(one, at));
}

const besideIn = ({ footnote, atl }: CitedParagraph["atls"][number], { at, block }: Located): Target => ({ footnote, on: "ATL", ...nearestWord(block.text.slice(atl.start, atl.end), at - atl.start) });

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
  if (!sentence) return [];
  // The next word that is left of its sentence, or the one before, shows which ATL has the rest now.
  const words = before.kept.flatMap(({ start, step }) => Array.from(step.text.matchAll(/[\p{L}\p{N}]/gu), ({ index }) => ({ was: start + index, now: step.at + index }))).filter(({ was }) => sentence.start <= was && was < sentence.end);
  const near = words.find(({ was }) => was >= before.words.start) ?? words.at(-1);
  return near ? block.atls.filter(({ atl }) => atl.start <= near.now && near.now < atl.end) : [];
}

/** The paragraph that something was in before the tracked changes. Text that was inserted and then deleted counts too. */
function paragraphBefore({ steps }: Block, at: Located, gone: TextStep[]): { text: string; marks: { offset: number; step: Located }[]; words: Span; kept: { start: number; step: TextStep }[] } {
  const index = steps.indexOf(at);
  const start = steps.slice(0, index).map(({ kind }) => kind).lastIndexOf("break") + 1;
  const length = steps.slice(start).findIndex(({ kind }, i) => kind === "break" && start + i >= index);
  let text = "";
  const marks: { offset: number; step: Located }[] = [];
  const kept: { start: number; step: TextStep }[] = [];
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
    if (!step.isGone) kept.push({ start: from, step });
    if (gone.includes(step) && step.text.trim()) {
      first ??= from + step.text.length - step.text.trimStart().length;
      last = from + step.text.trimEnd().length;
    }
  }
  if (first === undefined) return { text, marks, words: { start: position, end: position + 1 }, kept };
  // A deleted comma after a mark belongs to the ATL before it, but the words after the comma don't.
  return { text, marks, words: wordsIn(text, { start: first, end: last }) ?? { start: first, end: last }, kept };
}

/** All the text and other things of each move, without what was changed there since. */
interface Moves {
  old: Item[][];
  current: Item[][];
}

interface Followed {
  from: Item[];
  /** Where they can be now. It is only certain if there is one. */
  places: Item[][];
}

/** The one answer to where something that was moved is now. */
function followMoves(covered: Located[], { old, current }: Moves): Followed[] {
  const items = covered.filter(isItem);
  return old.flatMap((move): Followed[] => {
    const from = items.filter((one) => move.includes(one));
    const wanted = contentOf(from);
    if (!wanted.trim()) return [];
    const { name } = from[0]!.move!;
    // Without a name, only what is in a move shows which one it is.
    if (!name && !isRecognizable(contentOf(move))) return [{ from, places: [] }];
    const isSame = (one: Item[]) => one[0]!.move!.name === name && contentOf(one) === contentOf(move);
    const same = current.filter(isSame);
    const start = contentOf(move.slice(0, move.indexOf(from[0]!))).length;
    if (same.length === 1 && old.filter(isSame).length === 1) return [{ from, places: [cut(same[0]!, start, start + wanted.length)] }];
    // Someone changed the text after moving it.
    const words = wanted.trim();
    const named = name ? current.filter(([one]) => one!.move!.name === name) : [];
    return [{ from, places: named.flatMap((one) => [...contentOf(one).matchAll(literally(words))].map(({ index }) => cut(one, index, index + words.length))) }];
  });
}

const literally = (text: string) => new RegExp(text.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&"), "gu");

function readMoves(steps: Located[]): Moves {
  const items = steps.filter(isItem);
  const movesIn = (isNewPlace: boolean) => {
    const moves: Item[][] = [];
    let previous = -2;
    items.forEach((step, i) => {
      if (step.move?.isNewPlace !== isNewPlace || step.edit === (isNewPlace ? "inserted" : "deleted")) return;
      // Without a name, only what is stored together is one move.
      const same = step.move.name ? moves.find(([one]) => one!.move!.name === step.move!.name) : previous === i - 1 && !moves.at(-1)?.[0]!.move!.name ? moves.at(-1) : undefined;
      if (same) same.push(step);
      else moves.push([step]);
      previous = i;
    });
    return moves;
  };
  return { old: movesIn(false), current: movesIn(true) };
}

/** Cuts items to a part of what they say together. */
function cut(items: Item[], start: number, end: number): Item[] {
  let at = 0;
  return items.flatMap((step): Item[] => {
    const length = contentOf([step]).length;
    const [from, to] = [Math.max(0, start - at), Math.min(length, end - at)];
    at += length;
    if (from >= to) return [];
    if (!isText(step) || to - from === length) return [step];
    // What is gone takes up no room.
    return [{ ...step, text: step.text.slice(from, to), at: step.isGone ? step.at : step.at + from, cutFrom: step }];
  });
}

/** What was done to commented words, as the note says it. */
const CHANGES = {
  deleted: (words: string) => `deleted ${words}`,
  inserted: (words: string) => `inserted ${words}`,
  movedHere: (words: string) => `moved ${words} here`,
  movedWithin: (words: string) => `moved ${words} within these words`,
  movedAway: (words: string) => `moved ${words} somewhere else`,
  movedThenDeleted: (words: string) => `moved and then deleted ${words}`,
};
const GONE: Format = { strikethrough: true };
const MARKED: Record<Edit, Format> = { deleted: GONE, movedAway: GONE, inserted: { underline: "single" }, movedHere: { underline: "double" } };

interface NotePiece {
  text: string;
  change?: keyof typeof CHANGES;
  format?: Format;
}

/** Says what the article had, if tracked changes made any difference to the commented words. */
function noteAbout(covered: Located[], moves: Moves): FormattedText[] | undefined {
  const pieces = piecesOf(covered, moves);
  const without = (isLeftOut: (format?: Format) => unknown) => oneLine(pieces.map(({ text, format }) => (isLeftOut(format) ? "" : text)).join(""));
  const isChanged = pieces.some(({ text, change }) => change && text.trim()) || without((format) => format?.strikethrough) !== without((format) => format?.underline);
  if (!isChanged) return undefined;

  const words: FormattedText = { text: "", formats: [] };
  for (const { text, format } of pieces) append(words, text, format);
  const { text, formats } = trim(words);
  const start = 'In the article, this comment was on "';
  const article: FormattedText = {
    text: `${start}${text}"`,
    formats: formats.map((one) => ({ ...one, start: one.start + start.length, end: one.end + start.length })),
  };
  // The marks could be hard to see, or lost when someone copies the text.
  const changes = Object.entries(CHANGES).flatMap(([name, say]) => {
    const quotes = pieces.filter(({ change }) => change === name).map((piece) => (piece.text.trim() ? `"${oneLine(piece.text)}"` : "a space"));
    return quotes.length > 0 ? [say(joinWords([...new Set(quotes)]))] : [];
  });
  return [article, { text: `Tracked changes ${joinWords(changes)}.`, formats: [] }];
}

/** The commented text with what was done to each piece. Words that the comment follows are as they are in their new place. */
function piecesOf(covered: Located[], moves: Moves): NotePiece[] {
  const pieces: NotePiece[] = [];
  const add = (text: string, change?: NotePiece["change"], format?: Format) => {
    const last = pieces.at(-1);
    if (last && last.change === change && last.format === format) last.text += text;
    else pieces.push({ text, change, format });
  };
  const followed = followMoves(covered, moves);
  const isHere = (to: Item[]) => to.every((one) => covered.some((step) => stepOf(step as Item) === stepOf(one)));
  for (const step of covered) {
    if (step.kind === "break") add(" ");
    if (!isText(step)) continue;
    const text = step.text.replaceAll("\n", " ");
    const move = followed.find(({ from, places }) => from.includes(step) || places.flat().some((one) => stepOf(one) === stepOf(step)));
    if (step.edit === "deleted" && step.move?.isNewPlace) add(text, "movedThenDeleted", GONE);
    else if ((step.edit === "movedAway" || step.edit === "movedHere") && move?.places.some(isHere)) add(text, "movedWithin", MARKED[step.edit]);
    else if (step.edit === "movedAway" && move && move.places.length > 0 && move.places.flat().every(({ isGone }) => isGone)) add(text, "movedThenDeleted", GONE);
    else add(text, step.edit, step.edit && MARKED[step.edit]);
  }
  return pieces;
}

const joinWords = (words: string[]) => (words.length < 2 ? words.join("") : `${words.slice(0, -1).join(", ")} and ${words.at(-1)}`);
