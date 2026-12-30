import type { ArticleComment, Thread } from "./article-comments";
import { TOOL_AUTHOR } from "./entry-fields";
import type { RecordedComment } from "./record";
import { asWritten, isCopy, sameWords, shareId, normalId, type Commented, type PlacedComment } from "./sub-doc-comments";

/** What only the new round knows: where its article comments are, and whose entry each comment of the sub doc is in. */
export interface NewDraft {
  placed: PlacedComment[];
  entryOf: Map<string, string>;
}

interface Discussion {
  first: RecordedComment;
  replies: RecordedComment[];
}

/** What the tool wrote beside a comment, in every version before 0.18.0. */
const ITEM = '(?:".*?"|a space)';
const LIST = `${ITEM}(?:(?:, | and )(?:${ITEM}|\\d+ others))*`;
const CHANGE = `(?:deleted|inserted(?: and then deleted)?|moved(?: and then deleted)?) ${LIST}(?: (?:from somewhere else|within these words|somewhere else))?`;
const TRACKED = `Tracked changes ${CHANGE}(?:(?:, | and )${CHANGE})*\\.`;
const NOTE = new RegExp(`In the article, this comment (?:was on ".*?"(?=\\n|$)|wasn't on any words that the sub doc shows\\.)(?:\\n${TRACKED})?(?:\\nThis entry doesn't show all of the part of the article that the comment was on\\.)?`);

/** The part of a tool note that the tool wrote, or empty when edits changed its shape so no clean quote can be taken. */
function noteTextIn(text: string): string {
  const matched = NOTE.exec(text)?.[0];
  return matched && !text.replace(matched, "").includes("\nTracked changes ") ? matched : "";
}

/**
 * Versions before 0.18.0 recorded only the ID of each comment that the tool wrote, in order. This fills in the rest once, so that nothing
 * else has to know about those versions: who wrote it, when, what it says and is on, which discussion it is in, and which comments in
 * several entries are one. Most of that is in the sub doc. If the comment there got another ID, the new draft shows which one it is.
 */
export function completeOlder(comments: RecordedComment[], all: Thread[], { wordsOf, paragraphs }: Commented, now?: NewDraft): { recorded: RecordedComment[]; known: Map<string, RecordedComment> } {
  const order = new Map([...paragraphs.keys()].map((id, i) => [id, i]));
  const threads = [...all].sort((a, b) => (order.get(a[0].id) ?? 0) - (order.get(b[0].id) ?? 0));
  const recorded = comments.map((one) => ({ ...one }));
  const known = new Map<string, RecordedComment>();
  const places = new Map<Thread, { footnoteId?: string; words: string }[]>();
  for (const { place: { thread }, at } of now?.placed ?? []) places.set(thread, [...(places.get(thread) ?? []), at]);
  const drafts = [...places.keys()];

  const byId = new Map(threads.flatMap((thread) => thread.flatMap((comment) => comment.durableIds.map((id) => [normalId(id), { comment, thread }] as const))));
  const fill = (one: RecordedComment, comment: ArticleComment, thread: Thread) => {
    known.set(comment.id, one);
    Object.assign(one, asWritten(comment), { place: { words: wordsOf(thread[0].id), footnoteId: now?.entryOf.get(thread[0].id) } });
  };
  /** The exact note the new draft writes beside this comment on the same footnote, when only one note fits. */
  const draftNoteOf = (note: RecordedComment, article: RecordedComment): string | undefined => {
    if (!now) return undefined;
    const matches = now.placed.filter(({ place: { thread: [first] }, at }) => {
      const isSame = article.articleIds?.length
        ? shareId(article.articleIds, first.durableIds)
        : article.author !== undefined && article.text !== undefined && isCopy({ author: article.author, date: article.date, dateUtc: article.dateUtc, text: article.text }, asWritten(first));
      return isSame && (note.place?.footnoteId === undefined || at.footnoteId === note.place.footnoteId);
    });
    const exact = matches.filter(({ at }) => sameWords(at.shown ?? at.words, note.place?.words ?? ""));
    const chosen = exact.length > 0 ? exact : matches;
    const notes = [...new Set(chosen.flatMap(({ place }) => (place.note ? [place.note.map(({ text }) => text).join("\n")] : [])))];
    return chosen.length > 0 && chosen.every(({ place }) => place.note) && notes.length === 1 ? notes[0] : undefined;
  };
  const isKnown = (thread: Thread) => thread.some(({ id }) => known.has(id));
  const looksLike = (thread: Thread, other: Thread) => isCopy(asWritten(thread[0]), asWritten(other[0]));
  const isInSamePlace = (thread: Thread, other: Thread) => now?.entryOf.get(thread[0].id) === now?.entryOf.get(other[0].id) && sameWords(wordsOf(thread[0].id), wordsOf(other[0].id));
  /** A discussion in the sub doc that isn't recorded, but is in the new draft. Next to the recorded one, it is only a copy. */
  const findMoved = ({ articleIds = [] }: RecordedComment): Thread | undefined => {
    const own = articleIds.length > 0 ? drafts.filter(([first]) => shareId(articleIds, first.durableIds)) : drafts;
    const fitting = threads.filter((thread) => !isKnown(thread) && own.some((draft) => looksLike(thread, draft)) && !threads.some((other) => isKnown(other) && looksLike(thread, other) && isInSamePlace(thread, other)));
    const isOnSame = (thread: Thread) => own.some((draft) => places.get(draft)!.some(({ words }) => sameWords(words, wordsOf(thread[0].id))));
    return fitting.find(isOnSame) ?? fitting[0];
  };
  const noteBeside = (thread: Thread): Thread | undefined => {
    const next = threads[threads.indexOf(thread) + 1];
    return next && next[0].author === TOOL_AUTHOR && !isKnown(next) && paragraphs.get(next[0].id) === paragraphs.get(thread[0].id) ? next : undefined;
  };

  for (const one of recorded) {
    const { comment, thread } = byId.get(normalId(one.id)) ?? {};
    if (comment) fill(one, comment, thread!);
  }
  const discussions: Discussion[] = [];
  const isReply = (one: RecordedComment) => {
    const { comment, thread } = byId.get(normalId(one.id)) ?? {};
    const isInDraft = drafts.find((draft) => draft.some(({ durableIds }) => shareId(one.articleIds ?? [], durableIds)));
    return thread ? comment !== thread[0] : isInDraft !== undefined && !shareId(one.articleIds!, isInDraft[0].durableIds);
  };
  /** Which discussion of the sub doc each is, and its replies that aren't recorded by their ID there. */
  let current: Discussion | undefined;
  let moved: Thread | undefined;
  let left: ArticleComment[] = [];
  for (const one of recorded) {
    if (one.from === "tool") {
      // They were recorded in order, with the note after the discussion that it is about.
      const note = moved && !byId.has(normalId(one.id)) ? noteBeside(moved) : undefined;
      if (note) fill(one, note[0], note);
      if (current) one.about = current.first.id;
      // Nobody recorded what a note said. Use the new draft's exact note when it still has one, or the note's own form otherwise.
      if (one.text !== undefined) one.text = (current && draftNoteOf(one, current.first)) ?? noteTextIn(one.text);
      continue;
    }
    const isThere = byId.has(normalId(one.id));
    if (current && (isReply(one) || (!isThere && left.length > 0))) {
      one.about = current.first.id;
      current.replies.push(one);
      const reply = isThere ? undefined : left.shift();
      if (reply) fill(one, reply, moved!);
      continue;
    }
    current = { first: one, replies: [] };
    discussions.push(current);
    moved = isThere || !now ? undefined : findMoved(one);
    left = [];
    if (moved) {
      const draft = drafts.find((some) => looksLike(some, moved!))!;
      left = moved.slice(1).filter((reply) => draft.slice(1).some((some) => isCopy(asWritten(some), asWritten(reply))));
      fill(one, moved[0], moved);
    }
  }

  numberAll(discussions, places);
  return { recorded, known };
}

/** Gives a comment that is in several entries the same number in each. Without IDs, that is only certain if the new draft shows it. */
function numberAll(discussions: Discussion[], places: Map<Thread, { footnoteId?: string; words: string }[]>): void {
  const same: Discussion[][] = [];
  const drafts = [...places.keys()];
  const open = () => discussions.filter((one) => !same.some((group) => group.includes(one)));
  const looksLike = ({ first: { author, date, dateUtc, text } }: Discussion, [now]: Thread) => author !== undefined && text !== undefined && isCopy({ author, date, dateUtc, text }, asWritten(now));
  for (const draft of drafts) {
    const alike = open().filter((one) => !one.first.articleIds?.length && looksLike(one, draft));
    const isAlone = (one: Discussion) => drafts.filter((other) => looksLike(one, other)).length === 1;
    const fits = ({ first: { place } }: Discussion, some: Thread) => places.get(some)!.some(({ footnoteId, words }) => footnoteId === place?.footnoteId && sameWords(words, place?.words ?? ""));
    const group = alike.filter((one) => isAlone(one) || (fits(one, draft) && drafts.every((other) => other === draft || !looksLike(one, other) || !fits(one, other))));
    if (group.length > 1 && new Set(group.map(({ first }) => first.place?.footnoteId)).size === group.length) same.push(group);
  }
  for (const one of open()) {
    const group = same.find(([other]) => shareId(one.first.articleIds ?? [], other!.first.articleIds ?? []));
    if (group) group.push(one);
    else same.push([one]);
  }
  let last = 0;
  for (const group of same) {
    const inGroup = new Map<number, number>();
    for (const { first, replies } of group) [first, ...replies].forEach((one, i) => (one.number = inGroup.get(i) ?? inGroup.set(i, ++last).get(i)));
  }
}
