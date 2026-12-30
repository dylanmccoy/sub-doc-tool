import type { Element } from "@xmldom/xmldom";
import type { ArticleComment, CommentParagraph, Thread } from "./article-comments";
import type { OtherThread, PlacedThread } from "./comment-places";
import { TOOL_AUTHOR } from "./entry-fields";
import type { Entry } from "./entry";
import type { CarriedComment, CommentedPlace, RecordedComment, SubDocRecord } from "./record";
import { attr, elements, isW } from "./word-file";

/** What people wrote in the comments of a sub doc, apart from everything that the tool put there. */
export interface SubDocComments {
  /** The comments that people started, with all their replies, by what the text calls the first one. */
  started: Map<string, StartedThread>;
  /** What people answered to the comments that the tool wrote. */
  answers: Answers[];
  /** The tool's comments, with what each said. */
  recorded: RecordedComment[];
  /** What the text calls each of those that is still there. */
  idOf: Map<RecordedComment, string>;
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
  /** If someone copied the comment that they answer: the ones that it can be a copy of, by what it looks like and what it is on. */
  copyOf?: RecordedComment[];
}

/** An article comment that is new in this round, or has other words now. The index lists these. */
export interface NewComment {
  what: `${"New" | "Edited"} ${"comment" | "reply"}` | `${"Comment" | "Reply"} that may be ${"new" | "edited"}`;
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
const writtenIn = ({ author, date, dateUtc, text }: CarriedComment): Written | undefined => (author !== undefined && text !== undefined ? { author, date, dateUtc, text } : undefined);
const isDated = ({ date, dateUtc }: Dated) => Boolean(date || dateUtc);
const oneLine = (text: string) => text.replace(/\s+/g, " ").trim();

/** An article comment of the new draft, with everything that it is on. */
export interface PlacedComment {
  place: PlacedThread | OtherThread;
  at: CommentedPlace;
}

/** What a comment is on in an entry, in the words of the draft. */
export function placeIn({ id, atl, btl, fullSentence }: Pick<Entry, "id" | "atl" | "btl" | "fullSentence">, { on, start, end }: Pick<PlacedThread, "on" | "start" | "end">): CommentedPlace {
  return { footnoteId: id, field: on, start, words: oneLine({ ATL: atl, BTL: btl, "Full sentence": fullSentence }[on].slice(start, end)) };
}
/** What a comment on the full sentence is on where the sub doc doesn't show that. */
export function shownWithoutSentence({ atl }: Pick<Entry, "atl">, { withoutSentence }: Pick<PlacedThread, "withoutSentence">): Pick<CommentedPlace, "shown"> {
  return withoutSentence ? { shown: oneLine(atl.slice(withoutSentence.start, withoutSentence.end)) } : {};
}
/** The same for a comment that no entry has. */
export const placeInLine = ({ line, on: { start, end } }: OtherThread): CommentedPlace => ({ words: oneLine(line.slice(start, end)) });

/** Every article comment of the new draft, once for each entry that it is in. */
export const placeAll = (entries: Entry[], others: OtherThread[]): PlacedComment[] => [
  ...others.map((place) => ({ place, at: placeInLine(place) })),
  ...entries.flatMap((entry) => (entry.comments ?? []).map((place) => ({ place, at: { ...placeIn(entry, place), ...shownWithoutSentence(entry, place) } }))),
];

/** The new draft's comments as if the previous round had recorded them. */
function recordedIn(placed: PlacedComment[]): RecordedComment[] {
  const numbers = new Map([...new Set(placed.flatMap(({ place: { thread } }) => thread))].map((comment, i) => [comment, i + 1]));
  return placed.flatMap(({ place: { thread }, at }, i) =>
    thread.map((comment, k): RecordedComment => ({
      id: `new ${i} ${k}`,
      from: "article",
      articleIds: comment.durableIds,
      number: numbers.get(comment)!,
      ...asWritten(comment),
      ...(comment.paragraphs.some(({ symbols }) => symbols.length > 0) && { hasSymbols: true }),
      ...(k > 0 && { about: `new ${i} 0` }),
      place: at,
    })),
  );
}

/** Which of the new draft's comments the ones in a sub doc are, by what its text calls them. */
interface Matches {
  known: Map<string, RecordedComment>;
  /** The ones that look the same as one, but can be another that is gone from the draft. */
  unsure: Map<string, RecordedComment>;
}

/**
 * Tells what people wrote from what the article says when nothing shows what the tool wrote. A discussion is the article's if the new draft
 * has a comment that looks the same with the same ID, or on the same words. The draft has to have one for each of those.
 */
export function sortByDraft(all: Thread[], placed: PlacedComment[], round: number, commented: Commented): SubDocComments {
  const recorded = recordedIn(placed);
  const firsts = recorded.filter(({ about }) => !about);
  const looksLike = (one: RecordedComment, comment: ArticleComment) => isCopy(writtenIn(one)!, asWritten(comment));
  const matches: Matches = { known: new Map(), unsure: new Map() };
  const match = (thread: Thread, to: RecordedComment, kind: keyof Matches) => {
    const replies = recorded.filter(({ about }) => about === to.id);
    matches[kind].set(thread[0].id, to);
    for (const comment of thread.slice(1)) {
      const at = replies.findIndex((one) => looksLike(one, comment));
      if (at >= 0) matches[kind].set(comment.id, replies.splice(at, 1)[0]!);
    }
  };
  /** The comments of the draft that no discussion with the same ID took, once for each entry they are in. */
  const left = [...firsts];
  const others = all.filter((thread) => {
    const at = left.findIndex((one) => shareId(one.articleIds!, thread[0].durableIds) && looksLike(one, thread[0]));
    if (at >= 0) match(thread, left.splice(at, 1)[0]!, "known");
    return at < 0;
  });
  const fits = (one: RecordedComment, [first]: Thread) => looksLike(one, first) && [one.place!.words, one.place!.shown ?? one.place!.words].some((words) => sameWords(words, commented.wordsOf(first.id)));
  for (const thread of others) {
    const alike = left.filter((one) => fits(one, thread));
    const rivals = others.filter((other) => alike.some((one) => fits(one, other)));
    const isCertain = new Set(alike.map(({ number }) => number)).size === 1 && rivals.length <= alike.length;
    const [one] = isCertain ? alike : firsts.filter((some) => fits(some, thread));
    if (one) match(thread, one, isCertain ? "known" : "unsure");
  }
  return sortComments(all, { comments: recorded, round }, commented, matches);
}

/** What the tool knows of the new draft's article comments from the previous round. */
export interface FoundComments {
  placed: PlacedComment[];
  /** The recorded comment that each of them certainly is, with its copies in other entries. */
  same: Map<ArticleComment, RecordedComment[]>;
  /** The ones that could be new or not. */
  unsure: Set<ArticleComment>;
}

/** One article comment as the previous round had it, with its copies in other entries. */
interface Group {
  copies: RecordedComment[];
  written?: Written;
}

/**
 * What shows that comments with the same author, time and words are the same one, from the best sign to the weakest: the same place, the
 * same words, or the same entry. A place counts only if one comment fits it.
 */
const SIGNS = [
  ({ footnoteId = "", field = "", start = 0, words }: CommentedPlace) => [footnoteId, field, start, words].join("\n"),
  ({ footnoteId = "", words }: CommentedPlace) => [footnoteId, words].join("\n"),
  ({ footnoteId = "" }: CommentedPlace) => footnoteId,
  () => "",
];

/**
 * Finds which article comments the new draft still has. The ID decides. Other comments have to look the same, and if several do, where they
 * are has to show which is which. What that doesn't settle stays open: nothing may go by the order of the draft.
 */
export function matchComments({ recorded, idOf, entryOf }: SubDocComments, placed: PlacedComment[]): FoundComments {
  const placesOf = new Map<ArticleComment, CommentedPlace[]>();
  const firstOf = new Map<ArticleComment, ArticleComment>();
  const repliesBelow = new Map<ArticleComment, ArticleComment[]>();
  for (const { place: { thread }, at } of placed) {
    repliesBelow.set(thread[0], thread.slice(1));
    for (const comment of thread) {
      placesOf.set(comment, [...(placesOf.get(comment) ?? []), at]);
      firstOf.set(comment, thread[0]);
    }
  }
  // Versions before 0.18.0 didn't record what a comment is on, but the sub doc still shows it.
  for (const one of recorded) if (one.place && !one.number) one.place.footnoteId = entryOf.get(idOf.get(one) ?? "");
  const groups: Group[] = [];
  for (const one of recorded.filter(({ from }) => from === "article")) {
    const { number, articleIds = [] } = one;
    const group = groups.find(({ copies: [other] }) => (number !== undefined && other!.number !== undefined ? number === other!.number : shareId(articleIds, other!.articleIds ?? [])));
    if (group) group.copies.push(one);
    else groups.push({ copies: [one], written: writtenIn(one) });
  }

  const same: FoundComments["same"] = new Map();
  const settled = new Set<Group>();
  const settle = (group: Group, comment: ArticleComment) => {
    settled.add(group);
    same.set(comment, [...(same.get(comment) ?? []), ...group.copies]);
  };
  for (const comment of placesOf.keys()) for (const group of groups) if (group.copies.some(({ articleIds = [] }) => shareId(articleIds, comment.durableIds))) settle(group, comment);

  const looksLike = ({ written }: Group, comment: ArticleComment) => written !== undefined && isCopy(written, asWritten(comment));
  const alikeGroups = new Map([...placesOf.keys()].filter((comment) => !same.has(comment)).map((comment) => [comment, groups.filter((group) => !settled.has(group) && looksLike(group, comment))]));
  const openGroups = (comment: ArticleComment) => (alikeGroups.get(comment) ?? []).filter((group) => !settled.has(group));
  const openComments = () => [...placesOf.keys()].filter((comment) => !same.has(comment));
  /** Without a number or an ID, copies in several entries can't be told from different comments until the draft shows it. */
  const isOne = (some: Group[]) => some.length === 1 || (some.every(({ copies: [one] }) => one!.number === undefined) && new Set(some.map(({ copies: [one] }) => one!.place?.footnoteId)).size === some.length);
  const inWords = (replies: Written[]) => replies.map(({ author, text }) => `${author}: ${withoutSpaces(text)}`).join("\n");
  const repliesTo = ({ copies: [one] }: Group) => recorded.flatMap((other) => (other.from === "article" && other.about === one!.id ? (writtenIn(other) ?? []) : []));
  const pairByReplies = (alike: Group[], rivals: ArticleComment[]) => {
    const [groupsLeft, left] = [[...alike], [] as ArticleComment[]];
    for (const comment of rivals) {
      const at = groupsLeft.findIndex((group) => inWords(repliesTo(group)) === inWords((repliesBelow.get(comment) ?? []).map(asWritten)));
      if (at >= 0) settle(groupsLeft.splice(at, 1)[0]!, comment);
      else left.push(comment);
    }
    if (left.length === 1) settle(groupsLeft[0]!, left[0]!);
  };
  const settleBy = (isSame: (group: Group, comment: ArticleComment) => boolean, isExact: boolean) => {
    const fitting = new Map(openComments().map((comment) => [comment, openGroups(comment).filter((group) => isSame(group, comment))]));
    const candidates = (comment: ArticleComment) => fitting.get(comment)!.filter((group) => !settled.has(group));
    for (const comment of openComments()) {
      if (same.has(comment)) continue;
      const alike = candidates(comment);
      if (alike.length === 0) continue;
      const rivals = openComments().filter((other) => candidates(other).some((group) => alike.includes(group)));
      if (rivals.length === 1 && isOne(alike)) alike.forEach((group) => settle(group, comment));
      // If none is gone, only their replies can tell these apart. Where those are alike too, nobody could, so their order says nothing wrong.
      else if (isExact && alike.length === rivals.length && rivals.every((other) => candidates(other).length === alike.length && candidates(other).every((group) => alike.includes(group)))) pairByReplies(alike, rivals);
    }
  };
  const settleWhere = (isMeant: (group: Group, comment: ArticleComment) => boolean) =>
    SIGNS.forEach((sign, i) =>
      settleBy((group, comment) => {
        // Without a time, a comment on other words can be another one that says the same.
        if (!isMeant(group, comment) || (i > 1 && !isDated(comment))) return false;
        const here = placesOf.get(comment)!.map(sign);
        return group.copies.some(({ place }) => place && here.includes(sign(place)));
      }, i === 0),
    );
  // A reply belongs to its discussion, so those come first.
  const isFirst = (comment: ArticleComment) => firstOf.get(comment) === comment;
  settleWhere(({ copies: [one] }, comment) => !one!.about && isFirst(comment));
  for (const comment of openComments()) {
    if (isFirst(comment)) continue;
    const discussion = (same.get(firstOf.get(comment)!) ?? []).map(({ id }) => id);
    const reply = openGroups(comment).find(({ copies }) => copies.some(({ about }) => about && discussion.includes(about)));
    if (reply) settle(reply, comment);
  }
  settleWhere(() => true);

  const open = openComments();
  const isUnread = groups.some((group) => !settled.has(group) && !group.written);
  const unsure = open.filter((comment) => {
    const alike = openGroups(comment);
    if (alike.length === 0) return isUnread;
    // If the previous round had as many that look the same, this is one of them.
    return !isDated(comment) || open.filter((other) => looksLike(alike[0]!, other)).length > alike.length;
  });
  for (const comment of open) if (!unsure.includes(comment) && openGroups(comment).length > 0) same.set(comment, []);
  return { placed, same, unsure: new Set(unsure) };
}

/** What the comments in a sub doc are on, by what the text calls each. */
export interface Commented {
  wordsOf: (id: string) => string;
  /** The paragraph that each is in, in the order of the text. */
  paragraphs: Map<string, Element | undefined>;
  /** The ones whose place someone deleted with a tracked change. */
  onDeleted: Set<string>;
  /** The ones that tracked changes moved from or to where they are, or pasted there. */
  moved: Set<string>;
  /** The footnote whose entry has a place that is gone altogether, such as a deleted row. */
  entryOf: Map<string, string>;
}

/** Tells what people wrote in a sub doc's comments from what the tool did. */
export function sortComments(all: Thread[], { comments = [], carriedComments = [], round }: Pick<SubDocRecord, "comments" | "carriedComments" | "round">, { wordsOf, paragraphs, onDeleted, moved, entryOf }: Commented, matches?: Matches): SubDocComments {
  const recorded = withWords(comments, all, wordsOf);
  // When someone moves text, Word keeps a copy of its comments in the old place. Two comments that only look the same are both kept.
  const isAlsoIn = (thread: Thread, other: Thread) =>
    (moved.has(thread[0].id) || moved.has(other[0].id)) && wordsOf(thread[0].id) === wordsOf(other[0].id) && thread.every((one) => other.some((copy) => isCopy(asWritten(one), asWritten(copy))));
  const threads = all.filter((thread) => !onDeleted.has(thread[0].id) || !all.some((other) => !onDeleted.has(other[0].id) && isAlsoIn(thread, other)));
  const byId = new Map(recorded.map((one) => [normalId(one.id), one]));
  const carriedIds = new Set(carriedComments.map(({ id }) => normalId(id)));
  /** People's own comments can look the same as one of the article's, and a copy of one has another ID. */
  const looksCarried = (comment: ArticleComment, words?: string) =>
    carriedComments.some((one) => writtenIn(one) && isCopy(writtenIn(one)!, asWritten(comment)) && (words === undefined || one.words === undefined || sameWords(one.words, words)));
  const findById = (comment: ArticleComment) => (matches ? matches.known.get(comment.id) : comment.durableIds.map((id) => byId.get(normalId(id))).find(Boolean));
  const idOf = new Map(threads.flatMap((thread) => thread.flatMap((one) => (findById(one) ? [[findById(one)!, one.id] as const] : []))));
  /** The original can be gone, and then the record says what it was on. */
  const isOnWordsOf = (thread: Thread, one: RecordedComment) => sameWords(idOf.has(one) ? wordsOf(idOf.get(one)!) : (one.place?.shown ?? one.place?.words ?? ""), wordsOf(thread[0].id));
  /** Someone can copy a whole discussion, but not one comment into its own discussion. */
  const findAlike = (comment: ArticleComment, thread: Thread, first?: RecordedComment): RecordedComment[] => {
    if (matches) return [matches.unsure.get(comment.id) ?? []].flat();
    if (comment.durableIds.some((id) => carriedIds.has(normalId(id)))) return [];
    const inThread = thread.flatMap((one) => findById(one) ?? []).flatMap((one) => writtenIn(one) ?? []);
    const isOnSame = (one: RecordedComment) => isOnWordsOf(thread, one);
    const alike = recorded.filter((one) => {
      const written = writtenIn(one);
      if (!written) return false;
      // The tool's notes have no time, and nobody else has its name.
      if (one.from === "tool") return comment.author === TOOL_AUTHOR && sameWords(written.text, textOf(comment.paragraphs));
      // Without times, only a copy of the text it was on shows that this isn't someone else's comment with the same words.
      return isCopy(written, asWritten(comment)) && !inThread.some((other) => isCopy(other, written)) && (isDated(written) || isOnSame(one));
    });
    return [alike.filter((one) => first && one.about === first.id), alike.filter(isOnSame)].find((some) => some.length > 0) ?? (looksCarried(comment) ? [] : alike);
  };
  const find = (comment: ArticleComment, thread: Thread, first?: RecordedComment) => findById(comment) ?? findAlike(comment, thread, first)[0];
  const firsts = new Map(threads.map((thread) => [thread[0].id, thread]));
  const order = [...paragraphs.keys()];
  /** The article comment that a note of the tool's is right after. Someone can have deleted it, or moved the note. */
  const besideNote = (id: string): RecordedComment[] => {
    for (const other of order.slice(0, order.indexOf(id)).reverse()) {
      const above = firsts.get(other);
      if (!above) continue;
      if (paragraphs.get(other) !== paragraphs.get(id) || isTools(above[0])) return [];
      const known = findById(above[0]);
      const found = (known ? [known] : findAlike(above[0], above)).filter(({ from }) => from === "article");
      if (found.length > 0) return sameWords(wordsOf(other), wordsOf(id)) ? found : [];
    }
    return [];
  };
  /** The ones that a copied comment can be a copy of. There are none if nothing shows that. A note can say the same beside different comments. */
  const originalsOf = (thread: Thread): RecordedComment[] => {
    if (matches) return [];
    const alike = findAlike(thread[0], thread);
    if (alike[0]?.from !== "tool") return looksCarried(thread[0], wordsOf(thread[0].id)) ? [] : alike.filter((one) => isOnWordsOf(thread, one));
    const beside = besideNote(thread[0].id);
    return alike.filter(({ about }) => beside.some(({ id }) => id === about));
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
      const known = comment === first ? to : find(comment, thread, to);
      const written = known && writtenIn(known);
      if (known) discussion.push({ recorded: known, written: written ?? asWritten(comment) });
      const isEdited = written && !known.hasSymbols && !sameWords(written.text, textOf(comment.paragraphs));
      if (isEdited) found.push({ ...comment, id: "", durableIds: [], date: undefined, dateUtc: undefined, paragraphs: startingWith(`Edited in the sub doc in round ${round}: `, comment.paragraphs) });
      else if (!known) found.push(comment);
    }
    if (!found.every(isTools)) answers.push({ id: first.id, discussion, answers: found, ...(!findById(first) && { copyOf: originalsOf(thread) }) });
  }
  return { started, answers, recorded, idOf, entryOf: new Map(entryOf) };
}

/** Fills in what versions before 0.18.0 didn't record, from the comments that still have their IDs. */
function withWords(recorded: RecordedComment[], threads: Thread[], wordsOf: Commented["wordsOf"]): RecordedComment[] {
  if (recorded.every(writtenIn)) return recorded;
  const byId = new Map(threads.flatMap((thread) => thread.flatMap((comment, i) => comment.durableIds.map((id) => [normalId(id), { comment, isFirst: i === 0, words: wordsOf(thread[0].id) }] as const))));
  let about: string | undefined;
  return recorded.map((one) => {
    const { comment, isFirst, words } = byId.get(normalId(one.id)) ?? {};
    // They were recorded in order, with the tool's note after the discussion it is about.
    if (one.from === "article" && isFirst) about = one.id;
    return { ...one, ...(!isFirst && (comment || one.from === "tool") && about && { about }), ...(comment && { ...asWritten(comment), place: { words: words! } }), ...(writtenIn(one) && one) };
  });
}

const plain = (text: string): CommentParagraph => ({ text, formats: [], links: [], symbols: [] });
function startingWith(words: string, [first = plain(""), ...rest]: CommentParagraph[]): CommentParagraph[] {
  const move = <T extends { start: number; end: number }>(all: T[]) => all.map((one) => ({ ...one, start: one.start + words.length, end: one.end + words.length }));
  return [{ text: words + first.text, formats: move(first.formats), links: move(first.links), symbols: move(first.symbols) }, ...rest];
}

/** A comment from the tool. Later rounds keep it with the comments of people that it is about. */
export const explanation = (...lines: string[]): ArticleComment => ({ id: "", durableIds: [], author: TOOL_AUTHOR, initials: "SDT", paragraphs: lines.map(plain), isResolved: false });

/** Which one someone copied, if the sub doc shows it. A comment that is in two entries is one comment. */
function originalOf(copyOf: RecordedComment[], { recorded, idOf }: SubDocComments, footnoteId: string | undefined): RecordedComment | undefined {
  const keyOf = (one: RecordedComment): string => {
    const article = one.from === "tool" ? recorded.find(({ id }) => id === one.about) : one;
    return String(article?.number ?? article?.articleIds?.[0] ?? one.id);
  };
  // Someone who copies a row and deletes the original mostly stays in the entry.
  const areGone = copyOf.every((one) => !idOf.has(one));
  const inEntry = areGone ? copyOf.filter(({ place }) => place?.footnoteId === footnoteId) : [];
  const some = inEntry.length > 0 ? inEntry : copyOf;
  return new Set(some.map(keyOf)).size === 1 ? some[0] : undefined;
}

/** The comments of a copied thread as the ones in the discussion that it was copied from. */
const inDiscussionOf = (original: RecordedComment, discussion: Answers["discussion"], recorded: RecordedComment[]): Answers["discussion"] =>
  discussion.map((one, i) => {
    if (i === 0) return { ...one, recorded: original };
    const reply = recorded.find((other) => other.about === original.id && other.from === one.recorded.from && sameWords(other.text ?? "", one.written.text) && other.author === one.written.author);
    return { ...one, recorded: reply ?? one.recorded };
  });

/**
 * Puts what people answered to an article comment, or to a note of the tool's, back in the same discussion in the same entry. If the new
 * draft doesn't have that there, the answers become a thread of their own that first says what they were about.
 */
export function placeAnswers(comments: SubDocComments, { placed, same }: FoundComments, record: { round: number }): void {
  const round = `round ${record.round}`;
  const isSame = (one: RecordedComment, now: ArticleComment) => same.get(now)?.includes(one) ?? false;
  const articleCommentOf = (one: RecordedComment) => (one.from === "tool" ? comments.recorded.find(({ id }) => id === one.about) : one);
  for (const { id, discussion: asRead, answers, copyOf } of comments.answers) {
    const footnoteId = comments.entryOf.get(id);
    const original = copyOf && originalOf(copyOf, comments, footnoteId);
    const discussion = original ? inDiscussionOf(original, asRead, comments.recorded) : asRead;
    const [first] = discussion;
    const isNote = first!.recorded.from === "tool";
    const isUncertain = copyOf !== undefined && !original;
    // Alike article comments say the same, but the same note can be beside another comment.
    const about = isNote && isUncertain ? undefined : articleCommentOf(first!.recorded);
    // What was outside the entries stays with its comment, wherever that is now.
    const here = placed.filter(({ at }) => footnoteId === undefined || at.footnoteId === footnoteId);
    const target = about && !isUncertain && here.find(({ place }) => isSame(about, place.thread[0]));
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
          place.thread.some((now) => isSame(recorded, now) && sameWords(textOf(now.paragraphs), written.text));
        const gone = discussion.filter((one) => !isThere(one)).map(({ written }) => written);
        const change = gone.length > 0 ? [explanation(`In ${round}, this discussion also had these comments. They were edited or deleted in the article after that:`, ...lines(gone))] : [];
        add("answers", ...change, ...answers);
      }
      continue;
    }
    const written = about && writtenIn(about);
    // It may be the same one, so nothing here may say that it is gone.
    const isUnclear = written !== undefined && here.some(({ place: { thread: [now] } }) => isCopy(written, asWritten(now)) && (copyOf !== undefined || !same.get(now)?.length));
    const draft = `${footnoteId === undefined ? "in" : "on this footnote in"} the round ${record.round + 1} draft`;
    const article = isUnclear ? `an article comment that looks the same as one ${draft}, but the tool can't tell whether it is that one` : `an article comment that the tool didn't find ${draft}`;
    const intro = !isNote ? `Someone answered ${article}.` : about ? `Someone answered this tool's note beside ${article}.` : isUncertain ? "Someone answered this tool's note beside an article comment, but the tool can't tell which comment that was." : "Someone answered a note of this tool's that isn't here now.";
    const quoted = [...(isNote && written ? [written] : []), ...before];
    comments.started.set(id, { thread: [explanation(`${intro} In ${round}, it said:`, ...lines(quoted)), ...answers], words: "", isExplained: true });
  }
}

/** The article comments that the previous round didn't have, or had in other words, in the order of the entries. */
export function findNewComments({ placed, same, unsure }: FoundComments): NewComment[] {
  const footnotesOf = new Map<Thread, string[]>();
  for (const { place: { thread }, at: { footnoteId } } of placed) footnotesOf.set(thread, [...(footnotesOf.get(thread) ?? []), ...(footnoteId ? [footnoteId] : [])]);
  // The ones that no entry has come last.
  const inOrder = [...footnotesOf].sort(([, a], [, b]) => Number(a.length === 0) - Number(b.length === 0));
  return inOrder.flatMap(([thread, footnoteIds]) =>
    thread.flatMap((comment, i): NewComment[] => {
      const [kind, Kind] = i === 0 ? (["comment", "Comment"] as const) : (["reply", "Reply"] as const);
      const known = same.get(comment);
      const text = textOf(comment.paragraphs);
      const list = (what: NewComment["what"]) => [{ what, author: comment.author, text, footnoteIds }];
      if (!known) return list(unsure.has(comment) ? `${Kind} that may be new` : `New ${kind}`);
      if (known.length === 0 || known.some((one) => one.text !== undefined && sameWords(one.text, text))) return [];
      // Without a number, the words are from the sub doc, where someone can have edited them, and a symbol can be another character.
      return list(known.some(({ number }) => number !== undefined) ? `Edited ${kind}` : `${Kind} that may be edited`);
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
