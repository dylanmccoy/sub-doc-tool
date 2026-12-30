import type { ArticleComment, CommentParagraph, Thread } from "./article-comments";
import type { Anchor } from "./bookmarks";
import type { OtherThread } from "./comment-places";
import type { Entry } from "./entry";
import type { ToolField } from "./entry-fields";
import { slice, type FormattedText } from "./formatted-text";
import { escape, formattedRuns, run } from "./markup";
import type { RecordedComment } from "./record";
import type { Span } from "./sentences";
import { RELATIONSHIPS, W } from "./word-file";

const MICROSOFT = "http://schemas.microsoft.com/office";
const W14 = `${MICROSOFT}/word/2010/wordml`;

/** Who the tool's own notes are from. */
export const TOOL_AUTHOR = "sub-doc-tool";

interface Written {
  /** What ranges in the text call it. */
  id: number;
  /** Ties it to its replies, resolved status and lasting ID. It is on the comment's last paragraph. */
  paraId: string;
  durableId: string;
  /** The paragraph ID of the comment it replies to. */
  parent?: string;
  comment: Pick<ArticleComment, "author" | "initials" | "date" | "dateUtc" | "isResolved"> & { paragraphs: CommentParagraph[] };
}

/** Writes article comments as Word comments, with the tool's notes beside them. */
export class WrittenComments {
  readonly record: RecordedComment[] = [];
  /** The addresses that comments link to. */
  readonly links: { id: string; address: string }[] = [];
  private readonly written: Written[] = [];
  private readonly usedIds: Set<string>;
  private readonly keptIds = new Set<string>();
  private lastId = 0x10000000;

  constructor(entries: Entry[], others: OtherThread[]) {
    // An ID that the tool makes up must not be the one of a comment that it hasn't written yet.
    this.usedIds = new Set([...entries.flatMap(({ comments = [] }) => comments), ...others].flatMap(({ thread }) => thread.flatMap(({ durableIds }) => durableIds.map(normalId))));
  }

  /** The ranges in a field of an entry. Each comment is written when its range is asked for, so ask once. */
  anchorsIn(entry: Entry, field: ToolField["key"], length: number, showsSentence: boolean): Anchor[] {
    return (entry.comments ?? []).flatMap(({ thread, on, start, end, note, withoutSentence }) => {
      if (on === field) return this.anchors(thread, { start, end }, length, note);
      // A note about tracked changes already says what the article had.
      return withoutSentence && !showsSentence && field === "ATL" ? this.anchors(thread, withoutSentence, length, note ?? withoutSentence.note) : [];
    });
  }

  /** The start and end of a comment's range, with its replies and the tool's note. */
  anchors([first, ...replies]: Thread, { start, end }: Span, length: number, note?: FormattedText[]): Anchor[] {
    const top = this.add(first, "article");
    const all = [top, ...replies.map((reply) => this.add(reply, "article", top.paraId))];
    if (note) {
      const paragraphs = note.map((line) => ({ ...line, links: [], symbols: [] }));
      // It is only about the comment, so it is resolved with it.
      all.push(this.add({ author: TOOL_AUTHOR, initials: "SDT", durableIds: [], paragraphs, isResolved: first.isResolved }, "tool"));
    }
    return [
      { at: Math.min(start, length), isEnd: false, xml: all.map(({ id }) => `<w:commentRangeStart w:id="${id}"/>`).join("") },
      { at: Math.min(end, length), isEnd: true, xml: all.map(({ id }) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`).join("") },
    ];
  }

  private add(comment: Omit<ArticleComment, "id">, from: RecordedComment["from"], parent?: string): Written {
    const id = this.written.length;
    // The same comment can be in two entries, and Word needs a different ID for each.
    const own = comment.durableIds.map(normalId).find((one) => isValidId(one) && !this.keptIds.has(one)) ?? this.newId();
    this.keptIds.add(own);
    const one: Written = { id, paraId: hex(0x20000000 + id), durableId: own, parent, comment };
    this.written.push(one);
    this.record.push({ id: own, from, ...(from === "article" && { articleIds: comment.durableIds }) });
    return one;
  }

  private newId(): string {
    do this.lastId += 1;
    while (this.usedIds.has(hex(this.lastId)));
    return hex(this.lastId);
  }

  /** The files that hold the comments. There are none without comments. */
  parts(): { name: string; type: string; relationship: string; xml: string }[] {
    if (this.written.length === 0) return [];
    const each = (write: (one: Written) => string) => this.written.map(write).join("");
    const dated = this.written.filter(({ comment }) => comment.dateUtc);
    return [
      {
        name: "comments",
        type: "comments",
        relationship: `${RELATIONSHIPS}/comments`,
        xml: `<w:comments xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="${RELATIONSHIPS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">${each((one) => this.commentXml(one))}</w:comments>`,
      },
      {
        name: "commentsExtended",
        type: "commentsExtended",
        relationship: `${MICROSOFT}/2011/relationships/commentsExtended`,
        xml: `<w15:commentsEx xmlns:w15="${MICROSOFT}/word/2012/wordml">${each(
          ({ paraId, parent, comment }) => `<w15:commentEx w15:paraId="${paraId}"${parent ? ` w15:paraIdParent="${parent}"` : ""} w15:done="${comment.isResolved ? 1 : 0}"/>`,
        )}</w15:commentsEx>`,
      },
      {
        name: "commentsIds",
        type: "commentsIds",
        relationship: `${MICROSOFT}/2016/09/relationships/commentsIds`,
        xml: `<w16cid:commentsIds xmlns:w16cid="${MICROSOFT}/word/2016/wordml/cid">${each(
          ({ paraId, durableId }) => `<w16cid:commentId w16cid:paraId="${paraId}" w16cid:durableId="${durableId}"/>`,
        )}</w16cid:commentsIds>`,
      },
      ...(dated.length === 0
        ? []
        : [
            {
              name: "commentsExtensible",
              type: "commentsExtensible",
              relationship: `${MICROSOFT}/2018/08/relationships/commentsExtensible`,
              xml: `<w16cex:commentsExtensible xmlns:w16cex="${MICROSOFT}/word/2018/wordml/cex">${dated
                .map(({ durableId, comment }) => `<w16cex:commentExtensible w16cex:durableId="${durableId}" w16cex:dateUtc="${escape(comment.dateUtc!)}"/>`)
                .join("")}</w16cex:commentsExtensible>`,
            },
          ]),
    ];
  }

  private commentXml({ id, paraId, comment: { author, initials, date, paragraphs } }: Written): string {
    const lines = paragraphs.length > 0 ? paragraphs : [{ text: "", formats: [], links: [], symbols: [] }];
    const content = lines.map((line, i) => {
      const lastId = i === lines.length - 1 ? ` w14:paraId="${paraId}" w14:textId="77777777"` : "";
      return `<w:p${lastId}>${i === 0 ? "<w:r><w:annotationRef/></w:r>" : ""}${this.runs(line)}</w:p>`;
    });
    return `<w:comment w:id="${id}" w:author="${escape(author)}"${date ? ` w:date="${escape(date)}"` : ""} w:initials="${escape(initials)}">${content.join("")}</w:comment>`;
  }

  private runs(line: CommentParagraph): string {
    let at = 0;
    let runs = "";
    for (const { start, end, address } of line.links) {
      const id = `rIdLink${this.links.length + 1}`;
      this.links.push({ id, address });
      runs += withSymbols(line, at, start) + `<w:hyperlink r:id="${id}">${withSymbols(line, start, end, "Hyperlink")}</w:hyperlink>`;
      at = end;
    }
    return runs + withSymbols(line, at, line.text.length);
  }
}

/** The runs of part of a line, with its symbols as they were. */
function withSymbols(line: CommentParagraph, from: number, to: number, style?: string): string {
  const plain = (start: number, end: number) => withBreaks(formattedRuns(slice(line, start, end), style));
  let at = from;
  let runs = "";
  for (const { start, end, symbol } of line.symbols) {
    if (start < from || end > to) continue;
    const code = symbol.isUnicode && /^[0-9A-F]{1,6}$/i.test(symbol.char) ? parseInt(symbol.char, 16) : NaN;
    // Word can't open a symbol without a proper number.
    const isWhole = /^[0-9A-F]{4}$/i.test(symbol.char) && !symbol.isUnicode;
    const shown = code <= 0x10ffff ? run(String.fromCodePoint(code), {}) : isWhole ? `<w:r><w:sym w:font="${escape(symbol.font)}" w:char="${symbol.char}"/></w:r>` : plain(start, end);
    runs += plain(at, start) + shown;
    at = end;
  }
  return runs + plain(at, to);
}

/** A line break inside a paragraph is a line break in the text. */
const withBreaks = (runs: string) => runs.replaceAll("\n", '</w:t><w:br/><w:t xml:space="preserve">');

const hex = (id: number) => id.toString(16).toUpperCase().padStart(8, "0");
const normalId = (id: string) => id.toUpperCase().padStart(8, "0");
/** Word takes only these. */
const isValidId = (id: string) => /^[0-7][0-9A-F]{7}$/.test(id) && id !== "00000000" && id !== "7FFFFFFF";
