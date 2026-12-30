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

/** Where in the sub doc a comment goes. */
type Target = Omit<PlacedThread, "thread" | "note"> & { footnote: number };

const isText = (step: Located): step is TextStep => step.kind === "text";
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
  const ranges = threads.map((thread) => findRange(thread, steps));
  for (const { thread, covered, history = covered, at } of mergeMoved(ranges, steps, noteBlocks)) {
    const places = at ? findPlaces(covered, history, at, steps) : [];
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
function mergeMoved(ranges: CommentRange[], steps: Located[], notes: Map<string, Block>): CommentRange[] {
  const isSame = (a: ArticleComment, b: ArticleComment) =>
    a.author === b.author && a.date === b.date && a.paragraphs.map(({ text }) => text).join("\n") === b.paragraphs.map(({ text }) => text).join("\n");
  const pieces = steps.filter(isText);
  const result = new Set(ranges);
  const taken = new Set<CommentRange>();
  for (const before of ranges) {
    if (before.covered.length === 0 || !withoutSpaces(before.covered).every(({ isGone }) => isGone)) continue;
    const after = ranges.find((one) => one !== before && !taken.has(one) && isSame(before.thread[0], one.thread[0]) && isCopy(before.covered, one.covered, pieces, notes));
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
    // The rest of the old place shows what else was done to the words.
    const move = withoutSpaces(after.covered).find((step) => step.move?.isNewPlace)?.move;
    const first = move ? before.covered.findIndex((step) => step.edit === "movedAway" && step.move?.name === move.name) : -1;
    if (first >= 0) {
      const rest = before.covered.slice(first).filter((step) => !(step.edit === "movedAway" && step.move?.name === move!.name));
      after.history = [...before.covered.slice(0, first), ...after.covered, ...rest];
    }
  }
  return [...result];
}

/** The text and marks among some steps, without the spaces and anchors. */
const withoutSpaces = (steps: Located[]) => steps.filter((step) => (isText(step) ? step.text.trim() : step.kind === "mark"));

/** Whether a comment in the new place of a move covers the same words or marks as one in the old place. */
function isCopy(old: Located[], current: Located[], pieces: TextStep[], notes: Map<string, Block>): boolean {
  // A mark counts by the footnote it is for, since its copy has another ID.
  const contents = (steps: Located[]) => oneLine(steps.map((step) => (step.kind === "mark" ? textOf(notes.get(step.id)?.steps ?? []) : textOf([step]))).join(""));
  const haveSameContents = (a: Located[], b: Located[]) => contents(a) !== "" && contents(a) === contents(b);
  const from = placeInMove(old, false, pieces);
  const to = placeInMove(current, true, pieces);
  if (from && to) {
    if (from.name !== to.name) return false;
    // If someone changed the moved text later, the places in it can't be compared.
    if (from.moved !== to.moved) return haveSameContents(from.own, to.own);
    return from.start === to.start || (from.start < to.end && to.start < from.end);
  }
  // Some moves are stored as a deletion and an insertion.
  const inserted = withoutSpaces(current);
  return !from && !to && inserted.every(({ edit }) => edit === "inserted") && haveSameContents(withoutSpaces(old), inserted);
}

/** Which part of the text of a move some steps are, not counting what was changed there later. */
function placeInMove(covered: Located[], isNewPlace: boolean, pieces: TextStep[]): { name: string; moved: string; start: number; end: number; own: Located[] } | undefined {
  const own = withoutSpaces(covered).filter((step) => step.move?.isNewPlace === isNewPlace && step.edit !== (isNewPlace ? "inserted" : "deleted"));
  const [first] = own;
  if (!first) return undefined;
  const { name } = first.move!;
  const move = movesIn(pieces, isNewPlace).find((one) => (isText(first) ? one.includes(first) : one[0]!.move!.name === name && one.some(({ block }) => block === first.block))) ?? [];
  const order = orderOf(first, pieces);
  const start = textOf(move.filter((one) => pieces.indexOf(one) < order)).length;
  return { name, moved: textOf(move), start, end: start + textOf(own).length, own };
}

/** The position of a step among all pieces of text. For a mark, that of the text after it. */
function orderOf(step: Located, pieces: TextStep[]): number {
  if (isText(step)) return pieces.indexOf(step);
  const { steps } = step.block;
  const next = steps.slice(steps.indexOf(step)).find(isText);
  if (next) return pieces.indexOf(next);
  const last = steps.filter(isText).at(-1);
  return last ? pieces.indexOf(last) + 1 : 0;
}

interface CommentPlace {
  targets: Target[];
  note?: FormattedText[];
}

/** Commented words that were moved away, and what is in their new place, if that is certain. */
interface MovedWords {
  from: TextStep[];
  to?: TextStep[];
}

/** Finds where in the sub doc a comment goes. That is several places only if its words were moved to several. */
function findPlaces(covered: Located[], history: Located[], at: Located, steps: Located[]): CommentPlace[] {
  const texts = covered.filter(isText);
  const kept = texts.filter(({ isGone }) => !isGone);
  const isEdited = texts.some(({ isGone, text }) => isGone && text.trim());
  const moved = followMoves(texts, steps);
  const place = (targets: Target[], here?: MovedWords): CommentPlace[] => (targets.length > 0 ? [{ targets, note: noteAbout(history, moved, here) }] : []);
  if (hasWord(textOf(kept)) || (!isEdited && textOf(kept).trim())) return place(onWords(kept));

  const followed = moved.filter(({ to }) => to);
  if (followed.length > 0) {
    const left = ({ to }: MovedWords) => to!.filter(({ isGone }) => !isGone);
    const alive = followed.filter((one) => hasWord(textOf(left(one))));
    if (alive.length === 0) return place(beside(followed[0]!.to!, followed[0]!.to![0]!), followed[0]);
    const seen = new Set<string>();
    return alive.flatMap((one) => {
      const targets = onWords(left(one)).filter(({ footnote, on }) => !seen.has(`${on} ${footnote}`));
      for (const { footnote, on } of targets) seen.add(`${on} ${footnote}`);
      return place(targets, one);
    });
  }
  if (!isEdited) {
    const marks = covered.filter((step) => step.kind === "mark" && !step.custom);
    const shown = marks.flatMap((mark) => mark.block.atls.filter((_, i) => numberedMarks(mark.block)[i] === mark));
    // The entry doesn't show the mark, so the comment is on everything the mark is attached to.
    if (marks.length > 0) return place(shown.map(wholeAtl));
    const unshown = covered.find((step) => step.kind === "unshown" || step.kind === "mark");
    if (unshown) return place(allAround(unshown));
  }
  return place(beside(texts, texts[0] ?? at));
}

const wholeAtl = ({ footnote, atl }: CitedParagraph["atls"][number]): Target => ({ footnote, on: "ATL", ...whole(atl.end - atl.start) });

/** The whole ATL or BTL that has something the sub doc doesn't show. */
function allAround(unshown: Located): Target[] {
  const { note } = unshown.block;
  if (!note) return atlsAround([], unshown).map(wholeAtl);
  return note.footnote === undefined ? [] : [{ footnote: note.footnote, on: "BTL", ...whole(note.btl.end - note.btl.start) }];
}

/** The marks of a paragraph that its ATLs belong to, in the same order. */
const numberedMarks = ({ steps }: Block) => steps.filter((step) => step.kind === "mark" && !step.custom && !step.isGone);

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
  if (first === undefined) return { text, marks, words: { start: position, end: position + 1 }, kept };
  // A deleted comma after a mark belongs to the ATL before it, but the words after the comma don't.
  return { text, marks, words: wordsIn(text, { start: first, end: last }) ?? { start: first, end: last }, kept };
}

/** Finds the new place of the words that were moved away, one move at a time. */
function followMoves(texts: TextStep[], steps: Located[]): MovedWords[] {
  if (!texts.some(({ edit }) => edit === "movedAway")) return [];
  const pieces = steps.filter(isText);
  const newPlaces = movesIn(pieces, true);
  return movesIn(pieces, false).flatMap((old): MovedWords[] => {
    const from = texts.filter((step) => old.includes(step));
    const wanted = textOf(from);
    if (!wanted.trim()) return [];
    const { name } = from[0]!.move!;
    const start = textOf(old.slice(0, old.indexOf(from[0]!))).length;
    const places = newPlaces.filter(([one]) => one!.move!.name === name);
    const same = places.filter((one) => textOf(one) === textOf(old));
    if (same.length === 1) return [{ from, to: cut(same[0]!, start, start + wanted.length) }];
    // Someone changed the text after moving it. The words have to be there once, or it isn't certain which ones they are.
    const found = name ? places.flatMap((one) => [...textOf(one).matchAll(literally(wanted.trim()))].map(({ index }) => cut(one, index, index + wanted.trim().length))) : [];
    return [{ from, to: found.length === 1 ? found[0] : undefined }];
  });
}

const literally = (text: string) => new RegExp(text.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&"), "gu");

/** The text of each move, in its old or its new place, without what was changed there since. */
function movesIn(pieces: TextStep[], isNewPlace: boolean): TextStep[][] {
  const moves: TextStep[][] = [];
  let previous = -2;
  pieces.forEach((step, i) => {
    if (step.move?.isNewPlace !== isNewPlace || step.edit === (isNewPlace ? "inserted" : "deleted")) return;
    // Without a name, only text that is stored together is one move.
    const same = step.move.name ? moves.find(([one]) => one!.move!.name === step.move!.name) : previous === i - 1 && !moves.at(-1)?.[0]!.move!.name ? moves.at(-1) : undefined;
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
function noteAbout(covered: Located[], moved: MovedWords[], here: MovedWords | undefined): FormattedText[] | undefined {
  const pieces = piecesOf(covered, moved, here);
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
function piecesOf(covered: Located[], moved: MovedWords[], here: MovedWords | undefined): NotePiece[] {
  const pieces: NotePiece[] = [];
  const add = (text: string, change?: NotePiece["change"], format?: Format) => {
    const last = pieces.at(-1);
    if (last && last.change === change && last.format === format) last.text += text;
    else pieces.push({ text, change, format });
  };
  const isWithin = ({ move }: Located) => [true, false].every((isNewPlace) => covered.some((one) => isText(one) && one.move?.name === move?.name && one.move?.isNewPlace === isNewPlace));
  for (const step of covered) {
    if (step.kind === "break") add(" ");
    if (!isText(step)) continue;
    const text = step.text.replaceAll("\n", " ");
    const words = step.edit === "movedAway" ? moved.find(({ from }) => from.includes(step)) : undefined;
    if (words && words === here) {
      if (step === words.from[0]) for (const one of words.to!) add(one.text.replaceAll("\n", " "), one.isGone ? "movedThenDeleted" : "movedHere", MARKED[one.isGone ? "deleted" : "movedHere"]);
    } else if ((step.edit === "movedAway" || step.edit === "movedHere") && isWithin(step)) add(text, "movedWithin", MARKED[step.edit]);
    else if (words?.to?.every(({ isGone }) => isGone)) add(text, "movedThenDeleted", GONE);
    else add(text, step.edit, step.edit && MARKED[step.edit]);
  }
  return pieces;
}

const joinWords = (words: string[]) => (words.length < 2 ? words.join("") : `${words.slice(0, -1).join(", ")} and ${words.at(-1)}`);
