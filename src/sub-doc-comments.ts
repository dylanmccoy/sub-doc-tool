import type { Element } from "@xmldom/xmldom";
import type { ArticleComment, CommentParagraph, Thread } from "./article-comments";
import type { OtherThread, PlacedThread } from "./comment-places";
import { TOOL_AUTHOR } from "./entry-fields";
import type { Entry } from "./entry";
import type { RecordedComment } from "./record";
import { attr, elements, isW } from "./word-file";

/** What people wrote in the comments of a sub doc, apart from everything that the tool put there. */
export interface SubDocComments {
  /** The comments that people started, with all their replies, by what the text calls the first one. */
  started: Map<string, StartedThread>;
  /** What people answered to the comments that the tool wrote. */
  answers: Answers[];
  /** The tool's comments, with what each said. */
  recorded: RecordedComment[];
  /** The footnote whose entry each of them is in, by what the text calls it. One that is outside the entries has none. */
  entryOf: Map<string, string>;
}

type Dated = Pick<ArticleComment, "date" | "dateUtc">;
type Written = Dated & { author: string; text: string };

export interface StartedThread {
  thread: Thread;
  /** The words that it is on. */
  words: string;
  /** Its first comment is the tool's, and says what the others are about. So it needs no note on where it was. */
  isExplained?: boolean;
}

export interface Answers {
  /** What the text calls the comment that they answer. */
  id: string;
  /** The comments that the tool wrote in this thread. */
  discussion: { recorded: RecordedComment; written: Written }[];
  answers: ArticleComment[];
}

/** An article comment that is new in this round, or has other words now. The index lists these. */
export interface NewComment {
  what: "New comment" | "New reply" | "Edited comment" | "Edited reply";
  author: string;
  text: string;
  /** The footnotes whose entries it is in. There are none if it is under "Other article comments". */
  footnoteIds: string[];
}

export const textOf = (paragraphs: CommentParagraph[]) => paragraphs.map(({ text }) => text).join("\n");
/** Word can change the spaces when it saves. */
const withoutSpaces = (text: string) => text.replace(/\s+/g, "");
const sameWords = (a: string, b: string) => withoutSpaces(a) === withoutSpaces(b);

/** The minute that a time is in, which is all that Word stores. Some programs leave out that it is in UTC. */
const minuteOf = (time: string) => Math.floor(Date.parse(/(?:Z|[+-]\d\d:?\d\d)$/i.test(time) ? time : `${time}Z`) / 60_000);
/** The local time only counts when there is no other, because Word in a browser can write it in another way. */
function sameTime(a: Dated, b: Dated): boolean {
  const [one, other] = a.dateUtc && b.dateUtc ? [a.dateUtc, b.dateUtc] : [a.date, b.date];
  return one && other ? minuteOf(one) === minuteOf(other) : !one && !other;
}
const asWritten = ({ author, date, dateUtc, paragraphs }: ArticleComment): Written => ({ author, date, dateUtc, text: textOf(paragraphs) });
/** Word gives a comment another ID when someone copies the text it is on, but keeps who wrote it, when, and its words. */
const isCopy = (a: Written, b: Written) => a.author === b.author && sameWords(a.text, b.text) && sameTime(a, b);
export const normalId = (id: string) => id.toUpperCase().padStart(8, "0");
const shareId = (a: string[], b: string[]) => a.some((one) => b.some((other) => normalId(one) === normalId(other)));

/** Versions before 0.18.0 recorded only the ID of a comment. */
const writtenIn = ({ author, date, dateUtc, text }: RecordedComment): Written | undefined => (author !== undefined && text !== undefined ? { author, date, dateUtc, text } : undefined);
/** Not every draft has IDs. Versions before 0.18.0 didn't record the number, so only the words are left then. */
function isSameArticleComment(a: RecordedComment, b: RecordedComment): boolean {
  if (a.number !== undefined && b.number !== undefined) return a.number === b.number;
  if (a.articleIds?.length && b.articleIds?.length) return shareId(a.articleIds, b.articleIds);
  const [one, other] = [writtenIn(a), writtenIn(b)];
  return a === b || (one !== undefined && other !== undefined && isCopy(one, other));
}

/**
 * Finds the recorded comment that each article comment of the new draft is. Its ID decides. Only a comment whose ID is gone can be
 * one that Word gave a new ID, and then only one comment is.
 */
function matchToRecorded(recorded: RecordedComment[], draft: Iterable<ArticleComment>): Map<ArticleComment, RecordedComment> {
  const known = new Map<ArticleComment, RecordedComment>();
  const ofArticle = recorded.filter(({ from }) => from === "article");
  const all = [...new Set(draft)];
  for (const comment of all) {
    const same = ofArticle.find(({ articleIds = [] }) => shareId(articleIds, comment.durableIds));
    if (same) known.set(comment, same);
  }
  for (const comment of all) {
    if (known.has(comment)) continue;
    const same = ofArticle.find((one) => {
      const written = writtenIn(one);
      return written && isCopy(written, asWritten(comment)) && ![...known.values()].some((other) => isSameArticleComment(one, other));
    });
    if (same) known.set(comment, same);
  }
  return known;
}

/** What the comments in a sub doc are on, by what the text calls each. */
export interface Commented {
  wordsOf: (id: string) => string;
  /** The ones whose place someone deleted with a tracked change. */
  onDeleted: Set<string>;
  /** The footnote whose entry has a place that is gone altogether, such as a deleted row. */
  entryOf: Map<string, string>;
}

/** Tells what people wrote in a sub doc's comments from what the tool did. */
export function sortComments(all: Thread[], { comments = [], round }: { comments?: RecordedComment[]; round: number }, { wordsOf, onDeleted, entryOf }: Commented): SubDocComments {
  const recorded = withWords(comments, all);
  // When someone moves text, Word keeps a copy of its comments in the old place.
  const isAlsoIn = (thread: Thread, other: Thread) => thread.every((one) => other.some((copy) => isCopy(asWritten(one), asWritten(copy))));
  const threads = all.filter((thread) => !onDeleted.has(thread[0].id) || !all.some((other) => !onDeleted.has(other[0].id) && isAlsoIn(thread, other)));
  const byId = new Map(recorded.map((one) => [normalId(one.id), one]));
  const findById = (comment: ArticleComment) => comment.durableIds.map((id) => byId.get(normalId(id))).find(Boolean);
  /** What each comment of the tool's that still has its ID is on. */
  const wordsOn = new Map(threads.flatMap((thread) => thread.flatMap((one) => (findById(one) ? [[findById(one)!, wordsOf(thread[0].id)] as const] : []))));
  const find = (comment: ArticleComment, thread: Thread) => {
    const inThread = thread.flatMap((one) => findById(one) ?? []);
    return (
      findById(comment) ??
      recorded.find((one) => {
        const written = writtenIn(one);
        if (!written) return false;
        // The tool's notes have no time, and nobody else has its name.
        if (one.from === "tool") return comment.author === TOOL_AUTHOR && sameWords(written.text, textOf(comment.paragraphs));
        // Someone can copy a whole discussion, but not one comment into its own discussion.
        if (!isCopy(written, asWritten(comment)) || inThread.some((other) => isSameArticleComment(one, other))) return false;
        // Without times, only a copy of the text it was on shows that this isn't someone else's comment with the same words.
        return written.date !== undefined || written.dateUtc !== undefined || wordsOn.get(one) === wordsOf(thread[0].id);
      })
    );
  };
  const isTools = ({ author }: ArticleComment) => author === TOOL_AUTHOR;
  const started: SubDocComments["started"] = new Map();
  const answers: Answers[] = [];
  for (const thread of threads) {
    const [first, ...replies] = thread;
    const to = find(first, thread);
    if (!to) {
      // The tool explains what people's comments are about. Without those, that is about nothing.
      if (!isTools(first) || !replies.every(isTools)) started.set(first.id, { thread, words: wordsOf(first.id), ...(isTools(first) && { isExplained: true }) });
      continue;
    }
    const discussion: Answers["discussion"] = [];
    const found: ArticleComment[] = [];
    for (const comment of thread) {
      const known = find(comment, thread);
      const written = known && writtenIn(known);
      if (known) discussion.push({ recorded: known, written: written ?? asWritten(comment) });
      const isEdited = written && !known.hasSymbols && !sameWords(written.text, textOf(comment.paragraphs));
      if (isEdited) found.push({ ...comment, id: "", durableIds: [], date: undefined, dateUtc: undefined, paragraphs: startingWith(`Edited in the sub doc in round ${round}: `, comment.paragraphs) });
      else if (!known) found.push(comment);
    }
    if (!found.every(isTools)) answers.push({ id: first.id, discussion, answers: found });
  }
  return { started, answers, recorded, entryOf: new Map(entryOf) };
}

/** Fills in what versions before 0.18.0 didn't record, from the comments that still have their IDs. */
function withWords(recorded: RecordedComment[], threads: Thread[]): RecordedComment[] {
  if (recorded.every(writtenIn)) return recorded;
  const byId = new Map(threads.flatMap((thread) => thread.flatMap((comment, i) => comment.durableIds.map((id) => [normalId(id), { comment, isFirst: i === 0 }] as const))));
  let about: string | undefined;
  return recorded.map((one) => {
    const { comment, isFirst } = byId.get(normalId(one.id)) ?? {};
    // They were recorded in order, with the tool's note after the discussion it is about.
    if (one.from === "article" && isFirst) about = one.id;
    return { ...one, ...(one.from === "tool" && about && { about }), ...(comment && asWritten(comment)), ...(writtenIn(one) && one) };
  });
}

const plain = (text: string): CommentParagraph => ({ text, formats: [], links: [], symbols: [] });
function startingWith(words: string, [first = plain(""), ...rest]: CommentParagraph[]): CommentParagraph[] {
  const move = <T extends { start: number; end: number }>(all: T[]) => all.map((one) => ({ ...one, start: one.start + words.length, end: one.end + words.length }));
  return [{ text: words + first.text, formats: move(first.formats), links: move(first.links), symbols: move(first.symbols) }, ...rest];
}

/** A comment from the tool. Later rounds keep it with the comments of people that it is about. */
export const explanation = (...lines: string[]): ArticleComment => ({ id: "", durableIds: [], author: TOOL_AUTHOR, initials: "SDT", paragraphs: lines.map(plain), isResolved: false });

/**
 * Puts what people answered to an article comment, or to a note of the tool's, back in the same discussion in the same entry. If the new
 * draft doesn't have that there, the answers become a thread of their own that first says what they were about.
 */
export function placeAnswers(comments: SubDocComments, entries: Entry[], others: OtherThread[], record: { round: number }): void {
  const round = `round ${record.round}`;
  const placed: { place: PlacedThread | OtherThread; footnoteId?: string }[] = [
    ...others.map((place) => ({ place })),
    ...entries.flatMap(({ id, comments: all = [] }) => all.map((place) => ({ place, footnoteId: id }))),
  ];
  const matched = matchToRecorded(comments.recorded, placed.flatMap(({ place }) => place.thread));
  for (const { id, discussion, answers } of comments.answers) {
    const [first] = discussion;
    const isNote = first!.recorded.from === "tool";
    const about = isNote ? comments.recorded.find((one) => one.id === first!.recorded.about) : first!.recorded;
    const isSame = (one: RecordedComment | undefined) => one !== undefined && about !== undefined && isSameArticleComment(one, about);
    const same = placed.filter(({ place }) => isSame(matched.get(place.thread[0])));
    const footnoteId = comments.entryOf.get(id);
    // What was outside the entries stays with its comment, wherever that is now.
    const target = footnoteId === undefined ? same[0] : same.find((one) => one.footnoteId === footnoteId);
    const before = discussion.map(({ written }) => written);
    const lines = (some: Written[]) => some.flatMap(({ author, text }) => `${author}: ${text}`.split("\n"));
    if (target) {
      const { place } = target;
      const add = (to: "answers" | "noteAnswers", ...some: ArticleComment[]) => {
        // Someone who copied a row copied its comments too.
        const isNew = (one: ArticleComment) => !place[to]?.some((other) => isCopy(asWritten(one), asWritten(other)));
        place[to] = [...(place[to] ?? []), ...some.filter(isNew)];
      };
      if (isNote && place.note && sameWords(first!.written.text, place.note.map(({ text }) => text).join("\n"))) add("noteAnswers", ...answers);
      else if (isNote) add("answers", explanation(`In ${round}, someone answered this tool's note beside this comment, which then said:`, ...lines(before)), ...answers);
      else {
        const isThere = ({ recorded, written }: Answers["discussion"][number]) =>
          place.thread.some((now) => {
            const known = matched.get(now);
            return known !== undefined && isSameArticleComment(known, recorded) && sameWords(textOf(now.paragraphs), written.text);
          });
        const gone = discussion.filter((one) => !isThere(one)).map(({ written }) => written);
        const change = gone.length > 0 ? [explanation(`In ${round}, this discussion also had these comments. They were edited or deleted in the article after that:`, ...lines(gone))] : [];
        add("answers", ...change, ...answers);
      }
      continue;
    }
    const article = `an article comment that isn't ${footnoteId === undefined ? "in" : "on this footnote in"} the round ${record.round + 1} draft`;
    const intro = !isNote ? `Someone answered ${article}.` : about ? `Someone answered this tool's note beside ${article}.` : "Someone answered a note of this tool's that isn't here now.";
    const quoted = [...((isNote && about && writtenIn(about) && [writtenIn(about)!]) || []), ...before];
    comments.started.set(id, { thread: [explanation(`${intro} In ${round}, it said:`, ...lines(quoted)), ...answers], words: "", isExplained: true });
  }
}

/** The article comments that the previous round didn't have, in the order of the entries. It gives nothing if that round doesn't say which ones it had. */
export function findNewComments(entries: Pick<Entry, "id" | "comments">[], others: OtherThread[], recorded: RecordedComment[] | undefined): NewComment[] | undefined {
  const footnotesOf = new Map<Thread, string[]>();
  for (const { id, comments = [] } of entries) for (const { thread } of comments) footnotesOf.set(thread, [...(footnotesOf.get(thread) ?? []), id]);
  for (const { thread } of others) footnotesOf.set(thread, []);
  if (!recorded) return footnotesOf.size === 0 ? [] : undefined;
  const matched = matchToRecorded(recorded, [...footnotesOf.keys()].flat());
  return [...footnotesOf].flatMap(([thread, footnoteIds]) =>
    thread.flatMap((comment, i): NewComment[] => {
      const known = matched.get(comment);
      const text = textOf(comment.paragraphs);
      // Without a number, the words were read from the sub doc, where a symbol can be another character.
      const isUncertain = known?.text === undefined || (known.number === undefined && comment.paragraphs.some(({ symbols }) => symbols.length > 0));
      if (known && (isUncertain || sameWords(known.text!, text))) return [];
      return [{ what: `${known ? "Edited" : "New"} ${i === 0 ? "comment" : "reply"}`, author: comment.author, text, footnoteIds }];
    }),
  );
}

/** The words that comments are on, by what the text calls each. Words that are deleted count too if they are asked for. */
export function readCommentedWords(root: Element, withDeleted = false): Map<string, string> {
  const words = new Map<string, string>();
  const open = new Set<string>();
  for (const el of Array.from(root.getElementsByTagName("*"))) {
    if (!isW(el, el.localName!)) continue;
    const id = attr(el, "id") ?? "";
    if (el.localName === "commentRangeStart") open.add(id);
    else if (el.localName === "commentRangeEnd") open.delete(id);
    else if (el.localName === "commentReference") {
      open.delete(id);
      if (!words.has(id)) words.set(id, "");
    } else {
      const text = el.localName === "t" || (withDeleted && el.localName === "delText") ? (el.textContent ?? "") : /^(?:p|tab|br|cr)$/.test(el.localName!) ? " " : "";
      if (text) for (const one of open) words.set(one, (words.get(one) ?? "") + text);
    }
  }
  return new Map([...words].map(([id, text]) => [id, text.replace(/\s+/g, " ").trim()]));
}

/** The marks of comments under an element, with what the text calls each. */
export const commentMarks = (root: Element) => elements(root, "commentReference").map((el) => ({ el, id: attr(el, "id") ?? "" }));

const LONGEST = 200;
/** Words to quote, which can be a whole page. */
export const shorten = (words: string) => (words.length > LONGEST ? `${words.slice(0, LONGEST).trimEnd()}…` : words);
