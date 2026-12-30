import type { Element } from "@xmldom/xmldom";
import type { FormattedText } from "./formatted-text";
import { readParagraphs, type FontSymbol } from "./paragraphs";
import type { Styles } from "./styles";
import { anyAttr, attr, elements, type WordFile } from "./word-file";

/** One comment or reply, as the article has it. */
export interface ArticleComment {
  /** What the ranges in the text call it. It can differ in every file. */
  id: string;
  /**
   * The IDs that Word keeps for it from draft to draft. There are none if an older version of Word saved the draft, and two
   * for a comment on text that was moved, because Word stores it in both places.
   */
  durableIds: string[];
  author: string;
  initials: string;
  /** The author's local time, and the same moment in UTC, each as Word stores it. */
  date?: string;
  dateUtc?: string;
  paragraphs: CommentParagraph[];
  isResolved: boolean;
  /** Its text says "[image]" where one is. */
  hasPicture?: boolean;
}

export interface CommentParagraph extends FormattedText {
  /** Web and email addresses, and the words that link to them. */
  links: { start: number; end: number; address: string }[];
  /** The symbols that its text has something else in place of. */
  symbols: { start: number; end: number; symbol: FontSymbol }[];
}

/** An article comment, then its replies in order. */
export type Thread = [first: ArticleComment, ...replies: ArticleComment[]];

/** Reads every article comment. Word keeps replies, resolved status and lasting IDs in parts of their own. */
export function readThreads(file: WordFile, styles: Styles): Thread[] {
  const comments = file.related("comments");
  if (!comments) return [];
  /** The items of a part about comments, by one of their attributes. */
  const itemsOf = (kind: string, item: string, key: string) =>
    new Map(Array.from(file.related(kind)?.getElementsByTagNameNS("*", item) ?? [], (el) => [anyAttr(el, key), el]));
  const extended = itemsOf("commentsExtended", "commentEx", "paraId");
  const ids = itemsOf("commentsIds", "commentId", "paraId");
  const extensible = itemsOf("commentsExtensible", "commentExtensible", "durableId");
  const addresses = file.webLinks("comments");

  const threads: Thread[] = [];
  const threadOf = new Map<string, Thread>();
  const replies: { comment: ArticleComment; paraId: string; parent: string }[] = [];
  for (const el of elements(comments, "comment")) {
    // The other parts name a comment by its last paragraph.
    const paraId = elements(el, "p").map((p) => anyAttr(p, "paraId")).at(-1) ?? "";
    const about = paraId ? extended.get(paraId) : undefined;
    const durableId = paraId ? anyAttr(ids.get(paraId) ?? el, "durableId") : undefined;
    const extra = durableId ? extensible.get(durableId) : undefined;
    const comment: ArticleComment = {
      id: attr(el, "id") ?? "",
      durableIds: durableId ? [durableId] : [],
      author: attr(el, "author") ?? "",
      initials: attr(el, "initials") ?? "",
      date: attr(el, "date") ?? undefined,
      dateUtc: extra && anyAttr(extra, "dateUtc"),
      paragraphs: readContent(el, styles, addresses),
      isResolved: ["1", "true", "on"].includes((about && anyAttr(about, "done")) ?? ""),
      ...(["drawing", "pict", "object"].some((name) => elements(el, name).length > 0) && { hasPicture: true }),
    };
    const parent = about && anyAttr(about, "paraIdParent");
    if (parent) replies.push({ comment, paraId, parent });
    else {
      const thread: Thread = [comment];
      threads.push(thread);
      if (paraId) threadOf.set(paraId, thread);
    }
  }
  // A reply can answer another reply, which can be stored later.
  const parentOf = new Map(replies.map(({ paraId, parent }) => [paraId, parent]));
  for (const { comment, parent } of replies) {
    let first: string | undefined = parent;
    for (let i = 0; i < replies.length && first && !threadOf.has(first); i++) first = parentOf.get(first);
    const thread = first && threadOf.get(first);
    // Without the comment it answers, a reply still has something to say.
    if (thread) thread.push(comment);
    else threads.push([comment]);
  }
  return threads;
}

const readContent = (comment: Element, styles: Styles, addresses: Map<string, string>): CommentParagraph[] =>
  readParagraphs(comment, styles).map(({ text, formats, steps }) => ({
    text,
    formats,
    links: steps.flatMap((step) => {
      const address = step.kind === "text" && !step.isGone && step.link ? addresses.get(step.link) : undefined;
      return address && step.kind === "text" ? [{ start: step.at, end: step.at + step.text.length, address }] : [];
    }),
    symbols: steps.flatMap((step) => (step.kind === "text" && !step.isGone && step.symbol ? [{ start: step.at, end: step.at + step.text.length, symbol: step.symbol }] : [])),
  }));
