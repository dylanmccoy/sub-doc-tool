import { linkEdits } from "./draft-links";
import { beforeCharacter } from "./unicode-boundary";
import type { Element } from "@xmldom/xmldom";
import type { ArticleComment, CommentParagraph, Thread } from "./article-comments";
import type { OtherThread, PlacedThread } from "./comment-places";
import { TOOL_AUTHOR } from "./entry-fields";
import type { Entry } from "./entry";
import { completeOlder, type NewDraft } from "./older-comments";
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
  /** A version before 0.18.0 didn't record what they said, so that is from the sub doc, where someone can have edited it. */
  isOlder: boolean;
  /** What the text calls each of those that is still there. */
  idOf: Map<RecordedComment, string>;
  /** The footnote whose entry each of them is in, by what the text calls it. One that is outside the entries has none. */
  entryOf: Map<string, string>;
}

type Dated = Pick<ArticleComment, "date" | "dateUtc">;
type Written = Dated & Pick<RecordedComment, "links"> & { author: string; text: string };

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
  discussion: { recorded: RecordedComment; written: Written; olderCopy?: ArticleComment }[];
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
export const sameWords = (a: string, b: string) => withoutSpaces(a) === withoutSpaces(b);

/** The minute that a time is in, which is all that Word stores. Some programs leave out that it is in UTC. */
const minuteOf = (time: string) => Math.floor(Date.parse(/(?:Z|[+-]\d\d:?\d\d)$/i.test(time) ? time : `${time}Z`) / 60_000);
/** The local time only counts when there is no other, because Word in a browser can write it in another way. */
function sameTime(a: Dated, b: Dated): boolean {
  const isSame = (one?: string, other?: string) => (one && other ? minuteOf(one) === minuteOf(other) : !one && !other);
  if (a.dateUtc && b.dateUtc) return isSame(a.dateUtc, b.dateUtc);
  // Some programs write the UTC time where Word writes the local one.
  return isSame(a.date, b.date) || (isDated(a) && isDated(b) && isSame(a.dateUtc ?? a.date, b.dateUtc ?? b.date));
}
/** As in textOf, each paragraph boundary takes one character. */
export function commentLinks(paragraphs: CommentParagraph[]) {
  let from = 0;
  return paragraphs.flatMap(({ text, links }) => {
    const offset = from;
    from += text.length + 1;
    return links.map(({ start, end, url }) => ({ start: offset + start, end: offset + end, url }));
  });
}

function sameLinks(a: Written["links"], b: Written["links"]): boolean {
  return !a || !b || (a.length === b.length && a.every(({ start, end, url }, i) =>
    url === b[i]!.url && start === b[i]!.start && end === b[i]!.end));
}

/** A bookmark belongs to the draft. Show it as text after the comment
 * instead of jumping to a possibly unrelated place in the sub doc. */
export function bookmarkNotes({ text, links }: Pick<Written, "text" | "links">): string {
  return (links ?? []).filter(({ url }) => url.startsWith("#"))
    .map(({ start, end, url }) => `\nBookmark destination for “${text.slice(start, end)}” — ${url}`).join("");
}

function asCopied(written: Written, recoveredText?: string): Written {
  const notes = bookmarkNotes(written);
  if (!notes) return written;
  // Before the tool explained bookmarks, a sub doc showed only the label.
  const bare = recoveredText !== undefined && sameWords(written.text, recoveredText);
  return { ...written, text: bare ? written.text : written.text + notes, links: written.links?.filter(({ url }) => !url.startsWith("#")) };
}

function sameContent(one: Pick<RecordedComment, "text" | "links">, other: Written): boolean {
  return one.text === other.text && sameLinks(one.links, other.links);
}

export const asWritten = ({ author, date, dateUtc, paragraphs }: ArticleComment): Written => ({ author, date, dateUtc, text: textOf(paragraphs), links: commentLinks(paragraphs) });
/** Word gives a comment another ID when someone copies the text it is on, but keeps who wrote it, when, and its words. */
export const isCopy = (a: Written, b: Written) => a.author === b.author && sameWords(a.text, b.text) && sameTime(a, b);
/** A loose match can locate a copied thread. Only discard duplicate content on an exact match. */
function identical(a: ArticleComment, b: ArticleComment): boolean {
  const left = asWritten(a);
  const right = asWritten(b);
  return left.author === right.author && sameTime(left, right) && sameContent(left, right);
}
export const normalId = (id: string) => id.toUpperCase().padStart(8, "0");
export const shareId = (a: string[], b: string[]) => a.some((one) => b.some((other) => normalId(one) === normalId(other)));

/** Versions before 0.18.0 recorded only the ID of a comment. */
const writtenIn = ({ author, date, dateUtc, text, links }: CarriedComment): Written | undefined => (author !== undefined && text !== undefined ? { author, date, dateUtc, text, links } : undefined);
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
      ...symbolsIn(comment.paragraphs),
      ...(k > 0 && { about: `new ${i} 0` }),
      place: at,
    })),
  );
}

/** Which of the new draft's comments the ones in a sub doc are, by what its text calls them. */
interface Matches {
  known: Map<string, RecordedComment>;
  /** Without the record: the ones that look the same as one, but can be another that is gone from the draft. */
  unsure?: Map<string, RecordedComment>;
}

/**
 * Tells what people wrote from what the article says when nothing shows what the tool wrote. A discussion is the article's if the new draft
 * has a comment that looks the same with the same ID, or on the same words. The draft has to have one for each of those.
 */
export function sortByDraft(threads: Thread[], placed: PlacedComment[], round: number, commented: Commented): SubDocComments {
  const recorded = recordedIn(placed);
  const firsts = recorded.filter(({ about }) => !about);
  const looksLike = (one: RecordedComment, comment: ArticleComment) => {
    const live = asWritten(comment);
    return isCopy(asCopied(writtenIn(one)!, live.text), live);
  };
  const matches: Required<Matches> = { known: new Map(), unsure: new Map() };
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
  const others = threads.filter((thread) => {
    const at = left.findIndex((one) => shareId(one.articleIds!, thread[0].durableIds) && looksLike(one, thread[0]));
    if (at >= 0) match(thread, left.splice(at, 1)[0]!, "known");
    return at < 0;
  });
  const fits = (one: RecordedComment, [first]: Thread) => looksLike(one, first) && sameWords(one.place!.words, commented.wordsOf(first.id));
  for (const thread of others) {
    const alike = left.filter((one) => fits(one, thread));
    const rivals = others.filter((other) => alike.some((one) => fits(one, other)));
    const isCertain = new Set(alike.map(({ number }) => number)).size === 1 && rivals.length <= alike.length;
    const [one] = isCertain ? alike : firsts.filter((some) => fits(some, thread));
    if (one) match(thread, one, isCertain ? "known" : "unsure");
  }
  return sortKnown(threads, { recorded, round }, commented, matches);
}

/** What the tool knows of the new draft's article comments from the previous round. */
export interface FoundComments {
  placed: PlacedComment[];
  /** The recorded comment that each of them certainly is, with its copies in other entries. */
  same: Map<ArticleComment, RecordedComment[]>;
  /** The ones that could be new or not. */
  unsure: Set<ArticleComment>;
  /** The two files disagree about a symbol or link whose earlier value is unknown. */
  uncertainEdits: Set<ArticleComment>;
  /** Unicode characters where a legacy record only kept a symbol placeholder. */
  rendered: Map<RecordedComment, string>;
  isOlder: boolean;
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
export function matchComments(comments: SubDocComments, placed: PlacedComment[]): FoundComments {
  const { recorded, isOlder, answers, idOf } = comments;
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
  const groups: Group[] = [];
  for (const one of recorded.filter(({ from }) => from === "article")) {
    const group = groups.find(({ copies: [other] }) => one.number === other!.number);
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

  // Older tools wrote Unicode into the visible copy but saved “[symbol]”.
  // Only trust the replacement where it fits a saved span and the new draft
  // agrees with the actual copy. Other characters and spaces remain exact.
  const rendered = new Map<RecordedComment, string>();
  for (const { id, copyOf, discussion } of answers) {
    if (copyOf && !originalOf(copyOf, comments, comments.entryOf.get(id))) continue;
    for (const { olderCopy, recorded, written } of discussion) {
      if (!olderCopy || !recorded.symbols || (idOf.has(recorded) && idOf.get(recorded) !== olderCopy.id)) continue;
      const text = textOf(olderCopy.paragraphs);
      if (text !== written.text && stillSays({ ...written, symbols: recorded.symbols }, text)) rendered.set(recorded, text);
    }
  }
  const looksLike = ({ written, copies }: Group, comment: ArticleComment) => {
    if (!written) return false;
    const live = asWritten(comment);
    if (isCopy(written, live)) return true;
    return copies.some((one) => rendered.get(one) === live.text) && isCopy({ ...written, text: live.text }, live);
  };
  const alikeGroups = new Map([...placesOf.keys()].filter((comment) => !same.has(comment)).map((comment) => [comment, groups.filter((group) => !settled.has(group) && looksLike(group, comment))]));
  const openGroups = (comment: ArticleComment) => (alikeGroups.get(comment) ?? []).filter((group) => !settled.has(group));
  const openComments = () => [...placesOf.keys()].filter((comment) => !same.has(comment));
  const repliesTo = ({ copies: [one] }: Group) => recorded.flatMap((other) => (other.from === "article" && other.about === one!.id ? (writtenIn(other) ?? []) : []));
  const pairByReplies = (alike: Group[], rivals: ArticleComment[]) => {
    const [groupsLeft, left] = [[...alike], [] as ArticleComment[]];
    for (const comment of rivals) {
      const replies = (repliesBelow.get(comment) ?? []).map(asWritten);
      const at = groupsLeft.findIndex((group) => {
        const before = repliesTo(group);
        return before.length === replies.length && before.every((one, i) => one.author === replies[i]!.author && sameContent(one, replies[i]!));
      });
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
      if (rivals.length === 1 && alike.length === 1) settle(alike[0]!, comment);
      // If none is gone, only their replies can tell these apart. Where those are alike too, nobody could, so their order says nothing wrong.
      else if (isExact && alike.length === rivals.length && rivals.every((other) => candidates(other).length === alike.length && candidates(other).every((group) => alike.includes(group)))) pairByReplies(alike, rivals);
    }
  };
  const unchanged = (group: Group, comment: ArticleComment) => group.written !== undefined && sameContent(group.written, asWritten(comment));
  const settleWhere = (isMeant: (group: Group, comment: ArticleComment) => boolean) =>
    SIGNS.forEach((sign, i) => {
      // Exact content breaks ties at a given place but cannot override a stronger location.
      for (const exact of [true, false]) {
        settleBy((group, comment) => {
          if (!isMeant(group, comment) || (i > 1 && !isDated(comment))) return false;
          if (exact && !unchanged(group, comment)) return false;
          const here = placesOf.get(comment)!.map(sign);
          return group.copies.some(({ place }) => place && here.includes(sign(place)));
        }, i === 0);
      }
    });
  // A reply belongs to its discussion, so those come first.
  const isFirst = (comment: ArticleComment) => firstOf.get(comment) === comment;
  settleWhere((group, comment) => !group.copies[0]!.about && isFirst(comment));
  for (const exact of [true, false]) {
    for (const comment of openComments()) {
      if (isFirst(comment)) continue;
      const discussion = (same.get(firstOf.get(comment)!) ?? []).map(({ id }) => id);
      const reply = openGroups(comment).find((group) => (!exact || unchanged(group, comment)) && group.copies.some(({ about }) => about && discussion.includes(about)));
      if (reply) settle(reply, comment);
    }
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
  return { placed, same, rendered, uncertainEdits: new Set(), unsure: new Set(unsure), isOlder };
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

/** Tells what people wrote in a sub doc's comments from what the tool did. The new draft says more about the sub doc of an older version. */
export function sortComments(threads: Thread[], { comments = [], carriedComments, round }: Pick<SubDocRecord, "comments" | "carriedComments" | "round">, commented: Commented, now?: NewDraft): SubDocComments {
  if (!comments.every(writtenIn)) {
    const { recorded, known } = completeOlder(comments, threads, commented, now);
    return { ...sortKnown(threads, { recorded, round }, commented, { known }), isOlder: true };
  }
  const byId = new Map(comments.map((one) => [normalId(one.id), one]));
  const known = new Map(threads.flat().flatMap((comment) => comment.durableIds.flatMap((id) => (byId.has(normalId(id)) ? [[comment.id, byId.get(normalId(id))!] as const] : []))));
  return sortKnown(threads, { recorded: comments, carriedComments, round }, commented, { known });
}

type Known = { recorded: RecordedComment[] } & Pick<SubDocRecord, "carriedComments" | "round">;

function sortKnown(all: Thread[], { recorded, carriedComments = [], round }: Known, { wordsOf, paragraphs, onDeleted, moved, entryOf }: Commented, { known: knownById, unsure }: Matches): SubDocComments {
  // When someone moves text, Word keeps a copy of its comments in the old place. Two comments that only look the same are both kept.
  const isAlsoIn = (thread: Thread, other: Thread) =>
    (moved.has(thread[0].id) || moved.has(other[0].id)) && wordsOf(thread[0].id) === wordsOf(other[0].id) && thread.every((one) => other.some((copy) => identical(one, copy)));
  const threads = all.filter((thread) => !onDeleted.has(thread[0].id) || !all.some((other) => !onDeleted.has(other[0].id) && isAlsoIn(thread, other)));
  const carriedById = new Map(carriedComments.map((one) => [normalId(one.id), one]));
  /** People's own comments can look the same as one of the article's, and a copy of one has another ID. */
  const looksCarried = (comment: ArticleComment, words?: string) =>
    carriedComments.some((one) => writtenIn(one) && isCopy(writtenIn(one)!, asWritten(comment)) && (words === undefined || one.words === undefined || sameWords(one.words, words)));
  const findById = (comment: ArticleComment) => knownById.get(comment.id);
  const idOf = new Map(threads.flatMap((thread) => thread.flatMap((one) => (findById(one) ? [[findById(one)!, one.id] as const] : []))));
  /** The original can be gone, and then the record says what it was on. */
  const isOnWordsOf = (thread: Thread, one: RecordedComment) => sameWords(idOf.has(one) ? wordsOf(idOf.get(one)!) : (one.place?.shown ?? one.place?.words ?? ""), wordsOf(thread[0].id));
  /** Someone can copy a whole discussion, but not one comment into its own discussion. */
  const findAlike = (comment: ArticleComment, thread: Thread, first?: RecordedComment): RecordedComment[] => {
    if (unsure) return [unsure.get(comment.id) ?? []].flat();
    if (carriedOf(comment)) return [];
    const inThread = thread.flatMap((one) => findById(one) ?? []).flatMap((one) => writtenIn(one) ?? []);
    const isOnSame = (one: RecordedComment) => isOnWordsOf(thread, one);
    const alike = recorded.filter((one) => {
      const written = writtenIn(one);
      if (!written) return false;
      // The tool's notes have no time, and nobody else has its name.
      if (one.from === "tool") return comment.author === TOOL_AUTHOR && sameWords(written.text, textOf(comment.paragraphs));
      // Without times, only a copy of the text it was on shows that this isn't someone else's comment with the same words.
      const live = asWritten(comment);
      const sameSymbol = !written.links && one.symbols && isOnSame(one) && sameTime(written, live) && written.author === live.author
        && stillSays({ ...written, symbols: one.symbols }, live.text);
      return (sameSymbol || isCopy(asCopied(written), live)) && !inThread.some((other) => isCopy(other, written)) && (isDated(written) || isOnSame(one));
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
    if (unsure) return [];
    const alike = findAlike(thread[0], thread);
    if (alike[0]?.from !== "tool") return looksCarried(thread[0], wordsOf(thread[0].id)) ? [] : alike.filter((one) => isOnWordsOf(thread, one));
    const beside = besideNote(thread[0].id);
    return alike.filter(({ about }) => beside.some(({ id }) => id === about));
  };
  const isTools = ({ author }: ArticleComment) => author === TOOL_AUTHOR;
  const carriedOf = (comment: ArticleComment) => comment.durableIds.map((id) => carriedById.get(normalId(id))).find(Boolean);
  const asEdited = (comment: ArticleComment) => copyWithPrefix(comment, `Edited in the sub doc in round ${round}: `);
  /** Someone can type into what the tool wrote about their comments in an earlier round. */
  const withEdit = (comment: ArticleComment): ArticleComment => {
    const { text } = carriedOf(comment) ?? {};
    return isTools(comment) && text !== undefined && !isEdit(comment) && !sameWords(text, textOf(comment.paragraphs)) ? asEdited(comment) : comment;
  };
  const isOnlyTools = (comment: ArticleComment) => isTools(comment) && !isEdit(comment);
  const started: SubDocComments["started"] = new Map();
  const answers: Answers[] = [];
  for (const thread of threads) {
    const [first] = thread;
    const to = find(first, thread);
    if (!to) {
      // The tool explains what people's comments are about. Without those, that is about nothing.
      const kept = thread.map(withEdit) as Thread;
      if (!kept.every(isOnlyTools)) started.set(first.id, { thread: kept, words: wordsOf(first.id), ...(isTools(first) && { isExplained: true }) });
      continue;
    }
    const discussion: Answers["discussion"] = [];
    const found: ArticleComment[] = [];
    for (const comment of thread) {
      const known = comment === first ? to : find(comment, thread, to);
      const written = known && writtenIn(known);
      if (!known) {
        found.push(withEdit(comment));
        continue;
      }
      const olderCopy = known.from === "article" && !known.links ? comment : undefined;
      discussion.push({ recorded: known, written: written ?? asWritten(comment), olderCopy });
      if (written && !olderCopy) {
        const live = asWritten(comment);
        const copy = asCopied(written, unsure && live.text);
        const sameText = stillSays({ ...copy, symbols: known.symbols }, live.text);
        const linksAgree = unsure
          ? linkEdits(copy.links ?? [], live.links ?? [], [copy.text, live.text]).length === 0
          : sameLinks(copy.links, live.links);
        // Recovery compares against a projection of today's draft. Neither file
        // tells which one changed, so don't attribute the difference to its author.
        if (!sameText || !linksAgree) found.push(unsure ? uncertainCopy(comment, linksAgree ? "record" : "link") : asEdited(comment));
      }
    }
    if (discussion.some(({ olderCopy }) => olderCopy) || !found.every(isOnlyTools)) answers.push({ id: first.id, discussion, answers: found, ...(!findById(first) && { copyOf: originalsOf(thread) }) });
  }
  return { started, answers, recorded, isOlder: false, idOf, entryOf: new Map(entryOf) };
}

/** What people typed into a comment that isn't theirs is kept as a comment of its own that starts like this. */
const isEdit = ({ paragraphs }: ArticleComment) => /^Edited in the sub doc in round \d+: /.test(paragraphs[0]?.text ?? "");

/** Where a comment has symbols, by the text of all its lines. */
export const symbolsIn = (paragraphs: CommentParagraph[]): Pick<RecordedComment, "symbols"> => {
  let from = 0;
  const symbols = paragraphs.flatMap(({ text, symbols }) => {
    const at = from;
    from += text.length + 1;
    return symbols.map(({ start, end }) => ({ start: at + start, end: at + end }));
  });
  return symbols.length > 0 ? { symbols } : {};
};
/** Whether nobody edited a comment. A symbol can be another character in the sub doc. */
function stillSays({ text, symbols = [] }: Pick<Written, "text"> & Pick<RecordedComment, "symbols">, now: string): boolean {
  if (text === now) return true;
  if (symbols.length === 0) return false;
  let previous = 0;
  let at = 0;
  for (const { start, end } of symbols) {
    const before = text.slice(previous, start);
    if (!now.startsWith(before, at)) return false;
    at += before.length;
    // A font symbol can remain a placeholder beside a rendered Unicode glyph.
    if (now.startsWith(text.slice(start, end), at)) at += end - start;
    else {
      const code = now.codePointAt(at);
      if (code === undefined || /\s/u.test(String.fromCodePoint(code))) return false;
      at += code > 0xffff ? 2 : 1;
    }
    previous = end;
  }
  return text.slice(previous) === now.slice(at);
}

function uncertainCopy(comment: ArticleComment, missing: "record" | "link" | "symbol"): ArticleComment {
  const why = {
    record: "The tool can't tell which file changed because the earlier record is unavailable.",
    link: "The tool can't tell which link changed because earlier destinations are unavailable.",
    symbol: "The tool didn't record the original symbol, so it can't tell which file changed.",
  };
  return copyWithPrefix(comment, `${why[missing]} The sub doc said: `);
}

function copyWithPrefix(comment: ArticleComment, prefix: string): ArticleComment {
  return { ...comment, id: "", durableIds: [], date: undefined, dateUtc: undefined, paragraphs: startingWith(prefix, comment.paragraphs) };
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
    const reply = recorded.find((other) => other.about === original.id && other.from === one.recorded.from && sameContent(other, one.written) && other.author === one.written.author);
    return { ...one, recorded: reply ?? one.recorded };
  });

/**
 * Puts what people answered to an article comment, or to a note of the tool's, back in the same discussion in the same entry. If the new
 * draft doesn't have that there, the answers become a thread of their own that first says what they were about.
 */
export function placeAnswers(comments: SubDocComments, { placed, same, uncertainEdits, rendered }: FoundComments, record: { round: number }): void {
  const round = `round ${record.round}`;
  const isSame = (one: RecordedComment, now: ArticleComment) => same.get(now)?.includes(one) ?? false;
  const articleCommentOf = (one: RecordedComment) => (one.from === "tool" ? comments.recorded.find(({ id }) => id === one.about) : one);
  /** What people answered to each comment of the tool's so far, in all the copies of its thread. */
  const taken = new Map<RecordedComment, ArticleComment[]>();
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
    const matches = ({ place }: PlacedComment) => about && !isUncertain && isSame(about, place.thread[0]);
    const hadAnswers = answers.length > 0;
    const target = here.find(matches) ?? (hadAnswers ? undefined : placed.find(matches));
    // Earlier records store the words but no destinations. Compare the two live
    // copies only after matching, so an unchanged link never creates a reply.
    for (const { olderCopy, recorded, written } of discussion) {
      if (!olderCopy) continue;
      // A renumbered copy may fit several legacy symbol placeholders. Do
      // not compare it to the first candidate as though the ID were certain.
      if (isUncertain && recorded.symbols && copyOf) {
        const visible = here.some(({ place: { thread } }) =>
          copyOf.some((candidate) => isSame(candidate, thread[0])) &&
          (recorded.about ? thread.slice(1) : [thread[0]]).some((one) => identical(olderCopy, one)));
        if (!visible) answers.push(uncertainCopy(olderCopy, "symbol"));
        continue;
      }
      const current = target?.place.thread.find((one) => isSame(recorded, one)) ?? [...same.keys()].find((one) => isSame(recorded, one));
      const links = commentLinks(olderCopy.paragraphs);
      const different = current && linkEdits(links, commentLinks(current.paragraphs), [textOf(olderCopy.paragraphs), textOf(current.paragraphs)]).length > 0;
      const saved = { ...written, symbols: recorded.symbols };
      const live = textOf(olderCopy.paragraphs);
      const edited = !stillSays(saved, live);
      const now = current && textOf(current.paragraphs);
      const symbolConflict = !!recorded.symbols && !edited && now !== undefined && now !== live && stillSays(saved, now);
      if (!different && !edited && !symbolConflict) continue;
      if (current && (different || symbolConflict) && now !== undefined && stillSays(saved, now)) uncertainEdits.add(current);
      answers.push(different || symbolConflict ? uncertainCopy(olderCopy, different ? "link" : "symbol") : copyWithPrefix(olderCopy, `Edited in the sub doc in round ${record.round}: `));
    }
    if (answers.length === 0) continue;
    const said = discussion.map(({ written }) => written);
    const did = answers.every(isEdit) ? "edited" : "answered";
    const lines = (some: Written[]) => some.flatMap(({ author, text, links = [] }) => [
      ...`${author}: ${text}`.split("\n"),
      ...links.map(({ start, end, url }) => `“${text.slice(start, end)}” linked to ${url}`),
    ]);
    if (target) {
      const { place } = target;
      // Someone who copied a row copied the answers in it too. Two answers in one thread are both kept, also if they look the same.
      const before = [...(taken.get(first!.recorded) ?? [])];
      const own = answers.filter((one) => {
        const at = before.findIndex((other) => identical(one, other));
        if (at >= 0) before.splice(at, 1);
        return at < 0;
      });
      if (own.length === 0) continue;
      taken.set(first!.recorded, [...(taken.get(first!.recorded) ?? []), ...own]);
      const add = (to: "answers" | "noteAnswers", ...some: ArticleComment[]) => (place[to] = [...(place[to] ?? []), ...some]);
      if (isNote && place.note && sameWords(first!.written.text, place.note.map(({ text }) => text).join("\n"))) add("noteAnswers", ...own);
      else if (isNote) {
        const quoted = first!.written.text ? [`In ${round}, someone ${did} this tool's note beside this comment, which then said:`, ...lines(said)] : [`In ${round}, someone ${did} this tool's note beside this comment.`];
        add("answers", explanation(...quoted), ...own);
      }
      else {
        const isThere = ({ recorded, written }: Answers["discussion"][number]) =>
          place.thread.some((now) => isSame(recorded, now) && (sameContent(written, asWritten(now)) || (!written.links && stillSays({ ...written, symbols: recorded.symbols }, textOf(now.paragraphs)))));
        const gone = discussion.filter((one) => !isThere(one)).map(({ written }) => written);
        const change = gone.length > 0 ? [explanation(`In ${round}, this discussion also had these comments. They were edited or deleted in the article after that:`, ...lines(gone))] : [];
        add("answers", ...change, ...own);
      }
      continue;
    }
    const written = about && writtenIn(about);
    // It may be the same one, so nothing here may say that it is gone.
    const isUnclear = written !== undefined && here.some(({ place: { thread: [now] } }) => isCopy(written, asWritten(now)) && (copyOf !== undefined || !same.get(now)?.length));
    const draft = `${footnoteId === undefined ? "in" : "on this footnote in"} the round ${record.round + 1} draft`;
    const article = isUnclear ? `an article comment that looks the same as one ${draft}, but the tool can't tell whether it is that one` : `an article comment that the tool didn't find ${draft}`;
    const intro = isUncertain && !hadAnswers
      ? "The tool could not identify the article comment that this sub doc copy came from."
      : !isNote ? `Someone ${did} ${article}.` : about ? `Someone ${did} this tool's note beside ${article}.` : isUncertain ? `Someone ${did} this tool's note beside an article comment, but the tool can't tell which comment that was.` : `Someone ${did} a note of this tool's that isn't here now.`;
    const quoted = [...(isNote && written ? [written] : []), ...said].filter(({ text }) => text !== "");
    comments.started.set(id, { thread: [explanation(quoted.length > 0 ? `${intro} In ${round}, it said:` : intro, ...lines(quoted)), ...answers], words: "", isExplained: true });
  }
}

/** The article comments that the previous round didn't have, or had in other words, in the order of the entries. */
export function findNewComments({ placed, same, unsure, uncertainEdits, rendered, isOlder }: FoundComments): NewComment[] {
  const footnotesOf = new Map<Thread, string[]>();
  for (const { place: { thread }, at: { footnoteId } } of placed) footnotesOf.set(thread, [...(footnotesOf.get(thread) ?? []), ...(footnoteId ? [footnoteId] : [])]);
  // The ones that no entry has come last.
  const inOrder = [...footnotesOf].sort(([, a], [, b]) => Number(a.length === 0) - Number(b.length === 0));
  return inOrder.flatMap(([thread, footnoteIds]) =>
    thread.flatMap((comment, i): NewComment[] => {
      const [kind, Kind] = i === 0 ? (["comment", "Comment"] as const) : (["reply", "Reply"] as const);
      const known = same.get(comment);
      const current = asWritten(comment);
      const { text } = current;
      const list = (what: NewComment["what"]) => [{ what, author: comment.author, text, footnoteIds }];
      if (!known) return list(unsure.has(comment) ? `${Kind} that may be new` : `New ${kind}`);
      const sameSymbol = known.some((one) => rendered.get(one) === text);
      if (uncertainEdits.has(comment)) return list(`${Kind} that may be edited`);
      if (known.length === 0 || sameSymbol || known.some((one) => sameContent(one, current))) return [];
      if (known.some((one) => !one.links && one.symbols && one.text !== undefined && stillSays({ text: one.text, symbols: one.symbols }, text))) return list(`${Kind} that may be edited`);
      // Before destinations were recorded, Word tabs were also saved as ordinary spaces.
      if (known.some((one) => !one.links && one.text === text.replaceAll("\t", " "))) return list(`${Kind} that may be edited`);
      // In the sub doc, someone else can have edited the words, and a symbol can be another character.
      return list(isOlder ? `${Kind} that may be edited` : `Edited ${kind}`);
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
export const shorten = (words: string) => (words.length > LONGEST ? `${words.slice(0, beforeCharacter(words, LONGEST)).trimEnd()}…` : words);
