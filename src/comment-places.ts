import { beforeCharacter } from "./unicode-boundary";
import type { ArticleComment, Thread } from "./article-comments";
import { append, trim, type Format, type FormattedText } from "./formatted-text";
import type { Edit, Paragraph, Step } from "./paragraphs";
import { attachedText, findSentences, type Span } from "./sentences";

/** An article comment and its replies, on the same words as in the article. */
export interface PlacedThread extends Span {
  thread: Thread;
  /** The text that its offsets are in. An endless one takes in whatever the entry shows there, such as why there is no ATL. */
  on: "ATL" | "BTL" | "Full sentence";
  /** Where it goes on the ATL instead, if the entry doesn't show the full sentence. */
  withoutSentence?: Span & { note?: FormattedText[] };
  /** What the article had, line by line, if a tracked change touched the commented words or the entry doesn't show all of them. */
  note?: FormattedText[];
  /** What people answered in an earlier sub doc, to the comment and to the note. */
  answers?: ArticleComment[];
  noteAnswers?: ArticleComment[];
}

/** The text a numbered mark is attached to, as offsets into the text of its paragraph. */
export interface CitedText {
  footnote: number;
  atl: Span;
  sentence: Span;
}

/** A paragraph of the article, with what each of its numbered marks is attached to. */
export interface CitedParagraph {
  paragraph: Paragraph;
  cited: CitedText[];
}

/** Text that is stored outside the paragraphs of the article. */
export interface NoteText {
  /** What its mark calls it, if it is a footnote. */
  id: string;
  kind: "footnote" | "endnote" | "text box";
  paragraphs: Paragraph[];
  /** Set for a footnote in the sub doc. Its BTL is all of the text without the spaces around it. */
  footnote?: number;
}

/** A comment that no entry has a place for. It goes in a section of its own at the end. */
export interface OtherThread {
  thread: Thread;
  /** What the section says, which quotes the commented words if there are any. */
  line: string;
  /** The part of that line which the comment is on. */
  on: Span;
  note?: FormattedText[];
  answers?: ArticleComment[];
  noteAnswers?: ArticleComment[];
}

/** The text of a paragraph or a whole footnote, and everything in it in order. */
interface Block {
  text: string;
  steps: Located[];
  cited: CitedText[];
  /** Set for text outside the article's paragraphs. */
  note?: Pick<NoteText, "id" | "kind" | "footnote"> & { btl: Span };
}
type Located = Step & { block: Block };
type TextStep = Extract<Located, { kind: "text" }>;
/** Something a comment can be on. A part that was cut from a step knows which one, and where in its text it starts. */
type Item = Extract<Located, { kind: "text" | "mark" | "unshown" }> & Cut;
interface Cut {
  cutFrom?: Item;
  cutAt?: number;
}

/** Where in the sub doc a comment goes, with the part of the article that it is on there. */
type Target = Omit<PlacedThread, "thread" | "note" | "withoutSentence"> & { footnote: number; from: Part; withoutSentence?: Span & { from: Part } };
type Part = Span & { block: Block };

const isText = (step: Located): step is TextStep => step.kind === "text";
const isItem = (step: Located): step is Item => isText(step) || step.kind === "mark" || step.kind === "unshown";
const THING = "\uFFFC";
/** What is in some items, with a sign for each thing that isn't text, so that places in it can be compared. */
const contentOf = (items: Item[]) => items.map((one) => (isText(one) ? one.text : `${THING}${one.kind === "unshown" ? one.text : ""}`)).join("");
/** The step that an item is, or that it was cut from. */
const stepOf = <T extends Located>(one: T & Cut): T | Item => one.cutFrom ?? one;
/** Whether a tracked change put something where it is, whatever happened to it after that. */
const isAdded = (step: Located) => step.wasInserted || step.edit === "inserted" || step.move?.isNewPlace || step.edit === "movedHere";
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
 * Finds the words in the sub doc for each article comment: in every entry whose BTL, ATL or full sentence has them. The other
 * comments are left over, in the order of the article and then of the text outside its paragraphs. Footnotes are given by their position in the draft.
 */
export function placeComments(threads: Thread[], paragraphs: CitedParagraph[], notes: NoteText[]): { placed: Map<number, PlacedThread[]>; others: OtherThread[] } {
  const noteBlocks = new Map(notes.map((note) => [note.id, noteBlock(note)]));
  const steps = [...paragraphs.map(paragraphBlock), ...noteBlocks.values()].flatMap((block) => block.steps);
  const placed = new Map<number, PlacedThread[]>();
  const others: { at: number; other: OtherThread }[] = [];
  const moves = readMoves(steps);
  const ranges = threads.map((thread) => findRange(thread, steps));
  for (const { thread, covered, history = covered, at, oldMarks = [] } of mergeMoved(ranges, moves, noteBlocks)) {
    const places = at ? findPlaces(covered, history, at, moves) : [];
    // A comment on a mark and on words that are gone, or somewhere else now, is still about that footnote too.
    const onMarks = wholeAtlsOf([...liveMarks(covered), ...oldMarks]);
    if (onMarks.length > 0) places.push({ targets: onMarks, note: noteAbout(history, moves) });
    const all = places.flatMap(({ targets, note }) => targets.map((target) => ({ target, note })));
    // One copy in an entry is enough, even if its words are in two places there. The footnote's own text comes first.
    const inEntry = new Map<number, (typeof all)[number]>();
    const isBetter = (one: Target, other?: Target) => !other || (other.on === "Full sentence" && one.on !== "Full sentence" && !onMarks.includes(one));
    for (const one of all) if (isBetter(one.target, inEntry.get(one.target.footnote)?.target)) inEntry.set(one.target.footnote, one);
    for (const [footnote, { target: { on, start, end, from, withoutSentence }, note: changes }] of inEntry) {
      const note = isAllIn(covered, from) ? changes : noteOnRest(covered, changes);
      const instead = withoutSentence && { start: withoutSentence.start, end: withoutSentence.end, note: noteOnRest(covered, changes) };
      placed.set(footnote, [...(placed.get(footnote) ?? []), { thread, on, start, end, ...(instead && { withoutSentence: instead }), ...(note && { note }) }]);
    }
    if (inEntry.size === 0) others.push({ at: at ? steps.indexOf(at) : Infinity, other: { thread, ...describeOther(covered, history, at, moves, noteBlocks) } });
  }
  return { placed, others: others.sort((a, b) => (a.at === b.at ? 0 : a.at - b.at)).map(({ other }) => other) };
}

function paragraphBlock({ paragraph, cited }: CitedParagraph): Block {
  const block: Block = { text: paragraph.text, steps: [], cited };
  block.steps = [...paragraph.steps, endOf(paragraph)].map((step) => ({ ...step, block }));
  return block;
}

function noteBlock({ id, kind, paragraphs, footnote }: NoteText): Block {
  const text = paragraphs.map((one) => one.text).join("\n");
  const start = text.length - text.trimStart().length;
  const block: Block = { text, steps: [], cited: [], note: { id, kind, footnote, btl: { start, end: Math.max(start, text.trimEnd().length) } } };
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
  /** The marks that the comment there was on, if they weren't moved. */
  oldMarks?: Located[];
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
    // Without an end, or with one in another kind of text, nothing shows which words it is on.
    const isRange = start >= 0 && end >= 0 && storyOf(steps[start]!) === storyOf(steps[end]!);
    if (at) return { thread, covered: isRange ? steps.slice(start + 1, end) : [], at };
  }
  return { thread, covered: [] };
}

/** The article's own text, all footnotes, or one text box or endnote. */
const storyOf = ({ block: { note } }: Located) => (note?.kind === "footnote" ? "footnotes" : note?.id);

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
    // A mark beside the words can have stayed where it was.
    const oldMarks = liveMarks(before.covered);
    const gone = before.covered.filter((step) => !oldMarks.includes(step));
    if (withoutSpaces(gone).length === 0 || !withoutSpaces(gone).every(({ isGone }) => isGone)) continue;
    const after = ranges.find((one) => one !== before && !taken.has(one) && isSame(before.thread[0], one.thread[0]) && isCopy(gone, one.covered, moves, notes));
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
    after.oldMarks = oldMarks;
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

/** Finds where in the entries a comment goes. That is several places only if its words were moved to several. */
function findPlaces(covered: Located[], history: Located[], at: Located, moves: Moves, isFollowed = false): CommentPlace[] {
  const items = covered.filter(isItem);
  const texts = items.filter(isText);
  const kept = texts.filter(({ isGone }) => !isGone);
  const isEdited = texts.some(({ isGone, text }) => isGone && text.trim());
  const place = (targets: Target[], had = history): CommentPlace[] => (targets.length > 0 ? [{ targets, note: noteAbout(had, moves) }] : []);
  if (hasWord(textOf(kept)) || (!isEdited && textOf(kept).trim())) {
    const targets = onWords(kept);
    const found = new Set(targets.map(({ footnote }) => footnote));
    // Words that were deleted can be from the sentence of another footnote.
    const deleted = texts.filter(({ edit }) => edit === "deleted");
    return place([...targets, ...beside(deleted).filter(({ footnote }) => !found.has(footnote))]);
  }

  const followed = isFollowed ? [] : followMoves(covered, moves).filter(({ places }) => places.length === 1).map(({ from, places }) => ({ from, run: runOf(places[0]!) }));
  if (followed.length > 0) {
    const left = (run: Located[]) => run.filter(isText).filter(({ isGone }) => !isGone);
    const alive = followed.filter(({ run }) => hasWord(textOf(left(run))));
    // Words that were deleted in their new place can be from the sentence of another footnote.
    const cut = followed.filter((one) => !alive.includes(one)).flatMap(({ from, run }) => findPlaces(run, splice(history, from, run), run[0]!, moves, true));
    // Parts that are in the same ATL or BTL again have one comment, and so do parts that are only in the same full sentence.
    let together: { keys: string[]; parts: typeof followed }[] = [];
    const onParts = (parts: typeof followed) => {
      const targets = onWords(parts.flatMap(({ run }) => left(run)).sort((a, b) => a.at - b.at));
      const found = new Set(targets.map(({ footnote }) => footnote));
      return [...targets, ...wholeAtlsOf(parts.flatMap(({ run }) => liveMarks(run))).filter(({ footnote }) => !found.has(footnote))];
    };
    for (const one of alive) {
      const targets = onParts([one]);
      const own = targets.filter(({ on }) => on !== "Full sentence");
      const keys = (own.length > 0 ? own : targets).map(({ on, footnote }) => `${on} ${footnote}`);
      const same = together.filter((group) => keys.some((key) => group.keys.includes(key)));
      const joined = { keys: [...same.flatMap((group) => group.keys), ...keys], parts: [...same.flatMap(({ parts }) => parts), one] };
      if (keys.length > 0) together = [...together.filter((group) => !same.includes(group)), joined];
    }
    const places = together.flatMap(({ parts }) => place(onParts(parts), parts.reduce((had, { from, run }) => splice(had, from, run), history)));
    const found = new Set(places.flatMap(({ targets }) => targets.map(({ footnote }) => footnote)));
    return [...places, ...cut.map(({ targets, note }) => ({ targets: targets.filter(({ footnote }) => !found.has(footnote)), note }))];
  }
  if (isEdited) return place(beside(texts));
  // The entry doesn't show the mark, so the comment is on everything the mark is attached to.
  if (items.some((step) => step.kind === "mark" && !step.custom)) return place(wholeAtlsOf(liveMarks(items)));
  const unshown = items.find((step) => !isText(step));
  // Nobody can tell where something went that was moved away without a certain new place.
  if (items.some(({ edit }) => edit === "movedAway")) return [];
  const thing = unshown ?? texts[0] ?? at;
  const onThing = (targets: Target[]): CommentPlace[] => place(targets).map((one) => ({ ...one, note: one.note ?? NO_WORDS }));
  const { block } = thing;
  if (!block.note) {
    const { cited, field } = citedWith(thing);
    if (unshown && field === "sentence") return onThing(cited.flatMap((one) => inEntries(block, one.sentence).filter(({ footnote }) => footnote === one.footnote)));
    if (unshown) return onThing(cited.map((one) => wholeAtlIn(block, one)));
    return place(cited.slice(0, 1).flatMap((one) => nextTo(block, one, one[field], thing.at)));
  }
  if (!unshown) return place(besideInParagraph([], thing));
  const { footnote, btl } = block.note;
  return onThing(footnote === undefined ? [] : [{ footnote, on: "BTL", ...whole(btl.end - btl.start), from: { block, ...btl } }]);
}

const wholeAtlIn = (block: Block, { footnote, atl }: CitedText): Target => ({ footnote, on: "ATL", ...whole(atl.end - atl.start), from: { block, ...atl } });
const wholeAtlsOf = (marks: Located[]) => marks.flatMap((mark) => mark.block.cited.filter((_, i) => numberedMarks(mark.block)[i] === mark).map((one) => wholeAtlIn(mark.block, one)));

/** Footnote marks that are still there, with any that the author typed. */
const liveMarks = (steps: Located[]) => steps.filter((step) => step.kind === "mark" && !step.isGone);
/** The marks of a paragraph that its cited texts belong to, in the same order. */
const numberedMarks = ({ steps }: Block) => steps.filter((step) => step.kind === "mark" && !step.custom && !step.isGone);

/**
 * The ATLs, or else the full sentences, that a place without words is inside. It has to have words of the text on both sides, or its
 * mark after it. At the edge of a sentence it could as well belong to the one beside it.
 */
function citedWith(at: Located): { cited: CitedText[]; field: "atl" | "sentence" } {
  const { steps, cited } = at.block;
  const index = steps.indexOf(stepOf(at));
  const marks = numberedMarks(at.block);
  const before = steps.slice(0, index).filter(isText).filter(({ isGone, text }) => !isGone && hasWord(text)).at(-1);
  const after = steps.slice(index).find((step): step is Item => !step.isGone && (isText(step) ? hasWord(step.text) : marks.includes(step)));
  if (!before || !after) return { cited: [], field: "atl" };
  const last = before.text.search(/[\p{L}\p{N}][^\p{L}\p{N}]*$/u);
  const within = (field: "atl" | "sentence") => {
    const wordAt = (step: TextStep, found: number) => cited.filter((one) => one[field].start <= step.at + found && step.at + found < one[field].end);
    const next = isText(after) ? wordAt(after, after.text.search(/[\p{L}\p{N}]/u)) : cited.slice(marks.indexOf(after)).slice(0, 1);
    return wordAt(before, last).filter((one) => next.some((other) => isSameSpan(one[field], other[field])));
  };
  const inAtl = within("atl");
  return inAtl.length > 0 ? { cited: inAtl, field: "atl" } : { cited: within("sentence"), field: "sentence" };
}

const isSameSpan = (one: Span | undefined, other: Span | undefined) => one?.start === other?.start && one?.end === other?.end;

/** Attaches a comment to words that are still there, in the entry of every footnote whose sentence or BTL has some of them. */
function onWords(kept: TextStep[]): Target[] {
  const pieces = kept.filter(({ text }) => text.trim());
  return [...new Set(pieces.map(({ block }) => block))].flatMap((block): Target[] => {
    const own = pieces.filter((step) => step.block === block);
    const [first, last] = [own[0]!, own.at(-1)!];
    const span = { start: first.at + first.text.length - first.text.trimStart().length, end: last.at + last.text.trimEnd().length };
    if (!block.note) return inEntries(block, span);
    const { footnote, btl } = block.note;
    return footnote === undefined ? [] : [{ footnote, on: "BTL", start: span.start - btl.start, end: span.end - btl.start, from: { block, ...span } }];
  });
}

/** The part of some words that each entry shows. It is in the ATL if all of it is there, and otherwise in the full sentence. */
function inEntries(block: Block, span: Span): Target[] {
  const { text, cited } = block;
  const isShown = hasWord(text.slice(span.start, span.end)) ? hasWord : (part: string) => part.trim() !== "";
  const partIn = (field: Span): Span | undefined => {
    const [start, end] = [Math.max(span.start, field.start), Math.min(span.end, field.end)];
    const part = text.slice(start, Math.max(start, end));
    return isShown(part) ? { start: end - part.trimStart().length, end: start + part.trimEnd().length } : undefined;
  };
  const from = ({ start, end }: Span, field: Span) => ({ start: start - field.start, end: end - field.start, from: { block, start, end } });
  return cited.flatMap(({ footnote, atl, sentence }): Target[] => {
    const [inAtl, inSentence] = [partIn(atl), partIn(sentence)];
    // The punctuation around the words can belong to the ATL before or after.
    if (inAtl && (!inSentence || isSameSpan(wordsIn(text, inAtl) ?? inAtl, wordsIn(text, inSentence) ?? inSentence))) return [{ footnote, on: "ATL", ...from(inAtl, atl) }];
    if (!inSentence) return [];
    const wholeOne = { ...whole(atl.end - atl.start), from: { block, ...atl } };
    return [{ footnote, on: "Full sentence", ...from(inSentence, sentence), withoutSentence: inAtl ? from(inAtl, atl) : wholeOne }];
  });
}

const overlaps = (one: Span, other: Span) => one.start < other.end && other.start < one.end;

/** Attaches a comment whose words are gone to the next word in the ATL, sentence or BTL they were in, or to the one before. */
function beside(gone: TextStep[]): Target[] {
  // Old and added words were never surely in the paragraph together, so each kind is placed by the text it was in.
  const paragraphs = [new Map<Located, TextStep[]>(), new Map<Located, TextStep[]>()] as const;
  for (const step of gone) {
    const { steps } = step.block;
    const start = steps[steps.slice(0, steps.indexOf(stepOf(step))).map(({ kind }) => kind).lastIndexOf("break") + 1]!;
    const same = paragraphs[isAdded(step) ? 1 : 0];
    same.set(start, [...(same.get(start) ?? []), step]);
  }
  const targets = paragraphs.flatMap((some) => [...some.values()]).filter((texts) => texts.some(({ text }) => text.trim())).flatMap((texts) => besideInParagraph(texts, texts[0]!));
  // An entry has its own ATL's word before one from another part of the sentence.
  return [...targets.filter(({ on }) => on !== "Full sentence"), ...targets.filter(({ on }) => on === "Full sentence")];
}

function besideInParagraph(gone: TextStep[], at: Located): Target[] {
  const { block } = at;
  if (!block.note) return citedAround(gone, at).flatMap(({ one, field }) => (field ? nextTo(block, one, field, at.at) : [wholeAtlIn(block, one)]));
  const { footnote, btl } = block.note;
  const text = block.text.slice(btl.start, btl.end);
  const { start, end } = nearestWord(text, at.at - btl.start) ?? whole(text.length);
  return footnote === undefined ? [] : [{ footnote, on: "BTL", start, end, from: { block, start: btl.start + start, end: btl.start + end } }];
}

/** The nearest word in an ATL or sentence, in every entry that shows it. */
function nextTo(block: Block, one: CitedText, field: Span, at: number): Target[] {
  const word = nearestWord(block.text.slice(field.start, field.end), at - field.start);
  return word ? inEntries(block, { start: field.start + word.start, end: field.start + word.end }) : [wholeAtlIn(block, one)];
}

function nearestWord(text: string, at: number): Span | undefined {
  const words = Array.from(text.matchAll(/[\p{L}\p{N}](?:[^\s—–]*[\p{L}\p{N}])?/gu), ({ index, 0: word }) => ({ start: index, end: index + word.length }));
  return words.find(({ end }) => end > at) ?? words.at(-1);
}

const whole = (length: number): Span => ({ start: 0, end: length || Infinity });

/**
 * The ATLs that words which are gone were in. That goes by the paragraph as it was when it had them, because a deleted sentence with
 * its own footnote isn't part of the next one. If their marks are gone too, it is the ATL or sentence that now has the
 * rest of their sentence. There is no field if a mark is still there and its whole sentence is gone, because its ATL is now one that
 * the words were never in.
 */
function citedAround(gone: TextStep[], at: Located): { one: CitedText; field?: Span }[] {
  const { block } = at;
  const before = paragraphBefore(block, at, gone);
  const offsets = before.marks.map(({ offset }) => offset);
  const marks = numberedMarks(block);
  const own = new Map<number, CitedText[]>();
  attachedText(before.text, offsets).forEach(({ atl }, i) => {
    const now = block.cited[marks.indexOf(before.marks[i]!.step)];
    if (now && overlaps(atl, before.words)) own.set(atl.start, [...(own.get(atl.start) ?? []), now]);
  });
  const { sentences, letters } = sentencesIn(before);
  // Added text can be another sentence, or what is left of this one, so some of this goes by everything that is or was in the paragraph.
  const withAdded = paragraphBefore(block, at, gone, true);
  const all = sentencesIn(withAdded);
  const findOwn = () => {
    const isBefore = ({ was }: { was: number }) => all.sentences.every(({ start }) => was < start);
    const others = new Set([...letters.filter(({ was }) => !sentences.some(({ start, end }) => start <= was && was < end)), ...all.letters.filter(isBefore)].map(({ now }) => now));
    const isOthers = ({ start, end }: Span) => {
      const has = Array.from(block.text.slice(start, end).matchAll(/[\p{L}\p{N}]/gu), ({ index }) => start + index);
      return has.length > 0 && has.every((now) => others.has(now));
    };
    return [...own.values()].flatMap((sharing) => {
      if (sharing.every(({ atl }) => isOthers(atl))) return sharing.map((one) => ({ one }));
      // Marks that shared an ATL can each have their own now.
      const { atl } = sharing.find((one) => one.atl.start <= at.at && at.at <= one.atl.end) ?? sharing[0]!;
      return sharing.filter((one) => isSameSpan(one.atl, atl)).map((one) => ({ one, ...(!isOthers(atl) && { field: one.atl }) }));
    });
  };

  const inRest = (sentence: Span, some: typeof letters, from: number) => {
    // The next word that is left of its sentence, or the one before, shows which ATL or sentence has the rest now.
    const words = some.filter(({ was }) => sentence.start <= was && was < sentence.end);
    const near = words.find(({ was }) => was >= from) ?? words.at(-1);
    const has = ({ start, end }: Span) => near !== undefined && start <= near.now && near.now < end;
    const inAtl = block.cited.find(({ atl }) => has(atl));
    const inSentence = block.cited.find((one) => has(one.sentence));
    return inAtl ? [{ one: inAtl, field: inAtl.atl }] : inSentence ? [{ one: inSentence, field: inSentence.sentence }] : [];
  };
  const withoutMark = sentences.filter(({ start, end }) => ![...own.keys()].some((atl) => start <= atl && atl < end));
  const rest = withoutMark.flatMap((sentence) => inRest(sentence, letters, before.words.start));
  if (own.size > 0 || rest.length > 0) return [...findOwn(), ...rest];
  return all.sentences.flatMap((sentence) => inRest(sentence, all.letters, withAdded.words.start));
}

/** The sentences that some words were in, and where each letter that is left was and is now. */
function sentencesIn({ text, marks, words, kept }: ParagraphBefore) {
  const sentences = findSentences(text, marks.map(({ offset }) => offset)).filter((sentence) => overlaps(sentence, words));
  const letters = kept.flatMap(({ start, step }) => Array.from(step.text.matchAll(/[\p{L}\p{N}]/gu), ({ index }) => ({ was: start + index, now: step.at + index })));
  return { sentences, letters };
}

interface ParagraphBefore {
  text: string;
  marks: { offset: number; step: Located }[];
  words: Span;
  kept: { start: number; step: TextStep }[];
}

/**
 * The paragraph that something was in. For old words, that is what it had before the tracked changes. Added words were never there without the words that were added around them, so for them it is all the text.
 */
function paragraphBefore({ steps }: Block, at: Located, gone: TextStep[], withAdded = gone.length > 0 && gone.every(isAdded)): ParagraphBefore {
  const index = steps.indexOf(stepOf(at));
  const start = steps.slice(0, index).map(({ kind }) => kind).lastIndexOf("break") + 1;
  const length = steps.slice(start).findIndex(({ kind }, i) => kind === "break" && start + i >= index);
  let text = "";
  const marks: { offset: number; step: Located }[] = [];
  const kept: { start: number; step: TextStep }[] = [];
  let position = 0;
  let first: number | undefined;
  let last = 0;
  for (const step of steps.slice(start, length < 0 ? undefined : start + length)) {
    if (step === stepOf(at)) position = text.length;
    if (!withAdded && isAdded(step)) continue;
    if (step.kind === "mark" && !step.custom) marks.push({ offset: text.length, step });
    if (!isText(step)) continue;
    const from = text.length;
    text += step.text.replaceAll("\n", " ");
    if (!step.isGone) kept.push({ start: from, step });
    for (const one of gone as (TextStep & Cut)[]) {
      if (stepOf(one) !== step || !one.text.trim()) continue;
      const partAt = from + (one.cutAt ?? 0);
      first ??= partAt + one.text.length - one.text.trimStart().length;
      last = partAt + one.text.trimEnd().length;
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
  /** Every footnote mark, moved or not. */
  marks: Extract<Located, { kind: "mark" }>[];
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
  return { old: movesIn(false), current: movesIn(true), marks: steps.filter((step) => step.kind === "mark") };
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
    return [{ ...step, text: step.text.slice(from, to), at: step.isGone ? step.at : step.at + from, cutFrom: step, cutAt: from }];
  });
}

/** Says what a comment is on that no entry has a place for. */
function describeOther(covered: Located[], history: Located[], at: Located | undefined, moves: Moves, notes: Map<string, Block>): Omit<OtherThread, "thread"> {
  const wholeLine = (line: string) => ({ line, on: { start: 0, end: line.length } });
  if (!at) return wholeLine("The tool couldn't find what this comment is on.");
  const quoted = (intro: string, words: string) => ({ line: `${intro}“${words}”`, on: { start: intro.length + 1, end: intro.length + 1 + words.length } });
  // The file doesn't say which deletion came last. So of words that are all gone, only those from before the changes were surely one text.
  const wordsOf = (steps: Located[]) => {
    const read = (isRead: (step: TextStep) => boolean) => oneLine(textOf(steps.filter((step) => step.kind === "break" || (isText(step) && isRead(step)))));
    const [kept, before, added] = [read(({ isGone }) => !isGone), read((step) => step.isGone && !isAdded(step)), read((step) => step.isGone && isAdded(step) === true)];
    if (hasWord(kept) || !(before || added)) return { words: kept, isGone: false, which: "" };
    if (hasWord(before) || !added) return { words: before, isGone: true, which: added && ", before its tracked changes" };
    return { words: added, isGone: true, which: ", words that tracked changes had added" };
  };
  const { words, isGone, which } = wordsOf(covered);
  const aboutNote = ({ id, kind }: Pick<NoteText, "id" | "kind">) => {
    if (kind !== "footnote") return { intro: kind === "endnote" ? "Endnote" : "Text box", isDeleted: false };
    const mark = at.block.note?.id === id ? moves.marks.find((one) => one.id === id) : covered.find((step) => step.kind === "mark" && step.id === id);
    if (mark?.kind === "mark" && mark.custom && !mark.isGone) return { intro: "Footnote with its own mark", isDeleted: false };
    if (mark?.edit === "movedAway") return { intro: "Moved footnote", isDeleted: false };
    return mark?.isGone ? { intro: "Deleted footnote", isDeleted: true } : { intro: "Footnote that isn't in this sub doc", isDeleted: false };
  };
  const { note: own } = at.block;
  if (words) {
    const { intro, isDeleted } = own ? aboutNote(own) : { intro: "", isDeleted: false };
    // The quote already is what the deleted footnote had.
    const note = isDeleted ? undefined : noteAbout(history, moves);
    const followed = followMoves(covered, moves).some(({ places }) => places.length === 1 && places[0]!.some((one) => isText(one) && !one.isGone && hasWord(one.text)));
    const isDeletion = covered.filter(isText).every((step) => !step.text.trim() || step.edit === "deleted" || !step.isGone);
    const what = !isGone || isDeleted || followed ? "" : isDeletion ? "Deleted in the article: " : "Moved or deleted in the article: ";
    return { ...quoted((intro && `${intro}${isDeleted ? which : ""}: `) + what, words), ...(note && { note }) };
  }
  const things = covered.filter(isItem);
  // Word can't put a comment in a footnote, so one about its text is on its mark.
  const quotes = things.flatMap((mark) => {
    const note = mark.kind === "mark" && notes.get(mark.id);
    if (!note) return [];
    const { words: text, which } = wordsOf(note.steps);
    return text ? [quoted(`${aboutNote(note.note!).intro}${which}: `, text)] : [];
  });
  if (quotes.length > 0) {
    const line = quotes.map((one) => one.line).join("; ");
    return { line, on: { start: quotes[0]!.on.start, end: line.length - 1 } };
  }
  const near = findSentences(at.block.text, []).map(({ start, end }) => ({ end, text: oneLine(at.block.text.slice(start, end)) })).filter(({ text }) => text);
  const sentence = near.find(({ end }) => end > at.at) ?? near.at(-1);
  const what = things.some((one) => one.kind === "unshown" && one.text.trim()) ? "On hidden text." : "Not on any words.";
  return wholeLine(sentence ? `${what} The nearest sentence is “${sentence.text}”` : what);
}

/** What was done to commented words, as the note says it. */
const CHANGES = {
  deleted: (words: string) => `deleted ${words}`,
  insertedThenDeleted: (words: string) => `inserted and then deleted ${words}`,
  inserted: (words: string) => `inserted ${words}`,
  movedHere: (words: string) => `moved ${words} from somewhere else`,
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

const NO_WORDS: FormattedText[] = [{ text: "In the article, this comment wasn't on any words that the sub doc shows.", formats: [] }];

/** Whether a part of the article has all the commented words that are left. That goes by where they are, because an article repeats words. */
const isAllIn = (covered: Located[], part: Part) =>
  covered.filter(isText).every(({ isGone, block, at, text }) => {
    const words = isGone ? undefined : wordsIn(block.text, { start: at, end: at + text.length });
    return !words || (block === part.block && part.start <= words.start && words.end <= part.end);
  });

/** Says what a comment was on, for an entry that doesn't show all of it. What tracked changes did to it says that too. */
function noteOnRest(covered: Located[], changes?: FormattedText[]): FormattedText[] {
  const rest: FormattedText = { text: "This entry doesn't show all of the part of the article that the comment was on.", formats: [] };
  if (changes) return [...changes, rest];
  const words = oneLine(textOf(covered.filter((step) => step.kind === "break" || (isText(step) && !step.isGone))));
  if (!hasWord(words)) return [...NO_WORDS, rest];
  return [{ text: `In the article, this comment was on "${shorten({ text: words, formats: [] }).text}"`, formats: [] }, rest];
}

/** Leaves out the middle of a long quote, because every footnote of a long part of the article can have the same note. */
function shorten({ text, formats }: FormattedText, longest = 400): FormattedText {
  if (text.length <= longest) return { text, formats };
  const between = " … ";
  // It is cut between words, unless there is only one very long one.
  const start = text.slice(0, longest / 2).search(/\s\S*$/);
  const end = text.slice(-longest / 3).search(/\s\S/);
  const first = beforeCharacter(text, start > 0 ? start : Math.floor(longest / 2));
  const proposedLast = text.length - Math.floor(longest / 3) + (end >= 0 ? end + 1 : 0);
  const last = beforeCharacter(text, proposedLast) === proposedLast ? proposedLast : proposedLast + 1;
  const move = first + between.length - last;
  return {
    text: text.slice(0, first) + between + text.slice(last),
    formats: formats.flatMap((one) => [
      { ...one, end: Math.min(one.end, first) },
      { ...one, start: Math.max(one.start, last) + move, end: one.end + move },
    ]).filter(({ start, end }) => start < end),
  };
}

/** Says what the article had, if tracked changes made any difference to the commented words. */
function noteAbout(covered: Located[], moves: Moves): FormattedText[] | undefined {
  const pieces = piecesOf(covered, moves);
  const without = (isLeftOut: (format?: Format) => unknown) => oneLine(pieces.map(({ text, format }) => (isLeftOut(format) ? "" : text)).join(""));
  const isChanged = pieces.some(({ text, change }) => change && text.trim()) || without((format) => format?.strikethrough) !== without((format) => format?.underline);
  if (!isChanged) return undefined;

  const words: FormattedText = { text: "", formats: [] };
  for (const { text, format } of pieces) append(words, text, format);
  const { text, formats } = shorten(trim(words));
  const start = 'In the article, this comment was on "';
  const article: FormattedText = {
    text: `${start}${text}"`,
    formats: formats.map((one) => ({ ...one, start: one.start + start.length, end: one.end + start.length })),
  };
  // The marks could be hard to see, or lost when someone copies the text.
  const changes = Object.entries(CHANGES).flatMap(([name, say]) => {
    const quotes = pieces.filter(({ change }) => change === name).map((piece) => (piece.text.trim() ? `"${shorten({ text: oneLine(piece.text), formats: [] }, 120).text}"` : "a space"));
    const different = [...new Set(quotes)];
    const rest = different.length - 6;
    return quotes.length > 0 ? [say(joinWords(rest > 1 ? [...different.slice(0, 6), `${rest} others`] : different))] : [];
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
    else if (step.edit === "deleted" && step.wasInserted) add(text, "insertedThenDeleted", GONE);
    else if ((step.edit === "movedAway" || step.edit === "movedHere") && move?.places.some(isHere)) add(text, "movedWithin", MARKED[step.edit]);
    else if (step.edit === "movedAway" && move && move.places.length > 0 && move.places.flat().every(({ isGone }) => isGone)) add(text, "movedThenDeleted", GONE);
    else add(text, step.edit, step.edit && MARKED[step.edit]);
  }
  return pieces;
}

const joinWords = (words: string[]) => (words.length < 2 ? words.join("") : `${words.slice(0, -1).join(", ")} and ${words.at(-1)}`);
