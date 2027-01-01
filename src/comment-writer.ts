import type { ArticleComment, CommentParagraph } from "./article-comments";
import type { Anchor } from "./bookmarks";
import type { OtherThread } from "./comment-places";
import type { CommentPlace, Entry } from "./entry";
import { TOOL_AUTHOR, type ToolField } from "./entry-fields";
import { slice } from "./formatted-text";
import { escape, formattedRuns, run } from "./markup";
import type { CarriedComment, CommentedPlace, RecordedComment } from "./record";
import type { Span } from "./sentences";
import { commentLinks, explanation, normalId, placeIn, shorten, shownWithoutSentence, type StartedThread, type SubDocComments, symbolsIn, textOf } from "./sub-doc-comments";
import { RELATIONSHIPS, W } from "./word-file";
import { cutsWord } from "./words";

const MICROSOFT = "http://schemas.microsoft.com/office";
const W14 = `${MICROSOFT}/word/2010/wordml`;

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

/** The XML for the start and the end of what a comment is on. */
export interface CommentXml {
  start: string;
  end: string;
}

/** Writes article comments as Word comments, with the tool's notes beside them, and the comments that people made in the previous sub doc. */
export class WrittenComments {
  readonly record: RecordedComment[] = [];
  /** The ones that people wrote, with the tool's words about them. */
  readonly carried: CarriedComment[] = [];
  /** The addresses that comments link to. */
  readonly links: { id: string; address: string }[] = [];
  private readonly written: Written[] = [];
  private readonly usedIds: Set<string>;
  private readonly numbers = new Map<Omit<ArticleComment, "id">, number>();
  private readonly keptIds = new Set<string>();
  private lastId = 0x10000000;
  private readonly started: SubDocComments["started"];
  private readonly entryOf: SubDocComments["entryOf"];
  /** Those of them that aren't written yet. */
  private readonly waiting: Set<string>;

  constructor(entries: Entry[], others: OtherThread[], previous: SubDocComments | undefined, private readonly previousRound: number) {
    this.started = previous?.started ?? new Map();
    this.entryOf = previous?.entryOf ?? new Map();
    this.waiting = new Set(this.started.keys());
    // An ID that the tool makes up must not be the one of a comment that it hasn't written yet.
    const placed = [...entries.flatMap(({ comments = [] }) => comments), ...others].flatMap(({ thread, answers = [], noteAnswers = [] }) => [...thread, ...answers, ...noteAnswers]);
    this.usedIds = new Set([...placed, ...[...this.started.values()].flatMap(({ thread }) => thread)].flatMap(({ durableIds }) => durableIds.map(normalId)));
  }

  /** The ranges in a field of an entry. Each comment is written when its range is asked for, so ask once. */
  anchorsIn(entry: Entry, field: ToolField["key"], length: number, showsSentence: boolean): Anchor[] {
    return (entry.comments ?? []).flatMap((place) => {
      const { on, start, end, withoutSentence } = place;
      const at = placeIn(entry, place);
      if (on === field) return this.anchors(place, at, { start, end }, length);
      return withoutSentence && !showsSentence && field === "ATL" ? this.anchors({ ...place, note: withoutSentence.note }, { ...at, ...shownWithoutSentence(entry, place) }, withoutSentence, length) : [];
    });
  }

  /** The start and end of a comment's range, with its replies and the tool's note. What people answered in the sub doc comes last. */
  anchors({ thread: [first, ...replies], note, answers = [], noteAnswers = [] }: Pick<OtherThread, "thread" | "note" | "answers" | "noteAnswers">, place: CommentedPlace, { start, end }: Span, length: number): Anchor[] {
    const top = this.add(first, { from: "article", place });
    // Word shows a discussion as resolved or not as a whole.
    const answer = (to: Written) => (one: ArticleComment) => this.add({ ...one, isResolved: first.isResolved }, undefined, to.paraId);
    const all = [top, ...replies.map((reply) => this.add(reply, { from: "article", place, about: top.durableId }, top.paraId)), ...answers.map(answer(top))];
    if (note) {
      const paragraphs = note.map((line) => ({ ...line, links: [], symbols: [] }));
      // It is only about the comment, so it is resolved with it.
      const beside = this.add({ author: TOOL_AUTHOR, initials: "SDT", durableIds: [], paragraphs, isResolved: first.isResolved }, { from: "tool", place, about: top.durableId });
      all.push(beside, ...noteAnswers.map(answer(beside)));
    }
    return toAnchors(rangeOf(all), { start: Math.min(start, length), end: Math.min(end, length) });
  }

  /** Whether a comment that someone started still has no place. */
  isWaiting = (id: string) => this.waiting.has(id);

  /**
   * A comment that someone started, with its replies. It is written once, at the first place that asks for it. If it is on other words
   * than before, a reply from the tool says what it was on.
   */
  startedOn(id: string, isMoved: (words: string) => boolean = () => true, previousField?: string): CommentXml | undefined {
    const started = this.started.get(id);
    if (!started || !this.waiting.delete(id)) return undefined;
    const [first, ...replies] = started.thread;
    const isOnOther = isMoved(started.words);
    // Where the tool put it after that says nothing more.
    const isNoted = replies.some(({ author, paragraphs }) => author === TOOL_AUTHOR && /^In round \d+, this sub doc comment was /.test(textOf(paragraphs)));
    const top = this.add(first, undefined, undefined, isOnOther ? undefined : started.words);
    const note = !started.isExplained && isOnOther && !isNoted ? [{ ...this.wasOn(started, previousField), isResolved: first.isResolved }] : [];
    return rangeOf([top, ...[...replies, ...note].map((reply) => this.add(reply, undefined, top.paraId))]);
  }

  private wasOn = ({ words }: StartedThread, previousField?: string) =>
    explanation(words ? `In round ${this.previousRound}, this sub doc comment was on “${shorten(words)}”${previousField ? " in the " + previousField : ""}.` : `In round ${this.previousRound}, this sub doc comment was somewhere else, and not on any words.`);

  /** The ranges for comments that people started on a field from the draft, or on something in its row that isn't there now. */
  startedIn(places: CommentPlace[], field: ToolField["key"], text: string): Anchor[] {
    return places.flatMap(({ id, on }) => {
      const previousField = on?.field === "Previous ATL" || on?.field === "Previous BTL" ? on.field : undefined;
      const isHere = !previousField && on?.field === field;
      const words = isHere ? on.words.trim() : "";
      const from = on ? on.start + on.words.length - on.words.trimStart().length : 0;
      const found: number[] = [];
      // "burns" isn't in "sunburns".
      if (words) for (let at = text.indexOf(words); at >= 0; at = text.indexOf(words, at + 1)) if (on!.isInWord || !cutsWord(text, at, words.length)) found.push(at);
      // Words that are there more than once could be the wrong ones.
      const at = found.includes(from) ? from : found.length === 1 ? found[0]! : -1;
      const xml = this.startedOn(id, () => (isHere && (!words || at >= 0) ? on.isPart : true), previousField);
      return xml ? toAnchors(xml, at < 0 ? { start: 0, end: text.length } : { start: at, end: at + words.length }) : [];
    });
  }

  /** Keeps a place in an entry for comments of its own that turn out to have no other. */
  slot = (footnoteId: string, length: number): Anchor[] => toAnchors({ start: `<!--start ${footnoteId}-->`, end: `<!--end ${footnoteId}-->` }, { start: 0, end: length });

  /** Writes the comments that have no place yet in the ones that were kept for them. The others are left. */
  fillSlots(body: string): string {
    const found = new Map<string, CommentXml[]>();
    for (const id of [...this.waiting]) {
      const footnoteId = this.entryOf.get(id);
      if (!footnoteId || !body.includes(`<!--start ${footnoteId}-->`)) continue;
      found.set(footnoteId, [...(found.get(footnoteId) ?? []), this.startedOn(id)!]);
    }
    return body.replace(/<!--(start|end) (f\d+)-->/g, (_, side: keyof CommentXml, footnoteId: string) => (found.get(footnoteId) ?? []).map((one) => one[side]).join(""));
  }

  /** The comments that no entry has. Each needs a line that says what it was on. */
  unplaced(): { line: string; anchors: Anchor[] }[] {
    return [...this.waiting].map((id) => {
      const { words, isExplained } = this.started.get(id)!;
      const line = isExplained ? "Answers that people wrote in an earlier sub doc" : words ? `Sub doc comment from round ${this.previousRound}, on “${shorten(words)}”` : `Sub doc comment from round ${this.previousRound}`;
      return { line, anchors: toAnchors(this.startedOn(id, () => false)!, { start: 0, end: line.length }) };
    });
  }

  /** Without a source, it is something that people wrote, or the tool about that. */
  private add(comment: Omit<ArticleComment, "id">, source?: Pick<RecordedComment, "from" | "about" | "place">, parent?: string, words?: string): Written {
    const id = this.written.length;
    // The same comment can be in two entries, and Word needs a different ID for each.
    const own = comment.durableIds.map(normalId).find((one) => isValidId(one) && !this.keptIds.has(one)) ?? this.newId();
    this.keptIds.add(own);
    const one: Written = { id, paraId: hex(0x20000000 + id), durableId: own, parent, comment };
    this.written.push(one);
    const { author, date, dateUtc, paragraphs } = comment;
    const looks = { author, ...(date && { date }), ...(dateUtc && { dateUtc }), text: textOf(paragraphs), links: commentLinks(paragraphs) };
    if (source) {
      this.record.push({
        id: own,
        ...source,
        ...(source.from === "article" && { articleIds: comment.durableIds, number: this.numberOf(comment) }),
        ...looks,
        ...symbolsIn(paragraphs),
      });
    } else this.carried.push({ id: own, ...looks, ...(words && { words }) });
    return one;
  }

  private numberOf(comment: Omit<ArticleComment, "id">): number {
    if (!this.numbers.has(comment)) this.numbers.set(comment, this.numbers.size + 1);
    return this.numbers.get(comment)!;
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
    for (const { start, end, url: address } of line.links) {
      // A bookmark of the article could name a different entry here. Keep
      // its destination in the ScreenTip, without making a live jump.
      if (address.startsWith("#")) {
        runs += withSymbols(line, at, start) + `<w:hyperlink w:tooltip="Draft bookmark: ${escape(address)}">${withSymbols(line, start, end)}</w:hyperlink>`;
        at = end;
        continue;
      }
      const id = `rIdLink${this.links.length + 1}`;
      this.links.push({ id, address });
      runs += withSymbols(line, at, start) + `<w:hyperlink r:id="${id}">${withSymbols(line, start, end, "Hyperlink")}</w:hyperlink>`;
      at = end;
    }
    return runs + withSymbols(line, at, line.text.length);
  }
}

const rangeOf = (all: Written[]): CommentXml => ({
  start: all.map(({ id }) => `<w:commentRangeStart w:id="${id}"/>`).join(""),
  end: all.map(({ id }) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`).join(""),
});
const toAnchors = (xml: CommentXml, { start, end }: Span): Anchor[] => [
  { at: start, isEnd: false, xml: xml.start },
  { at: end, isEnd: true, xml: xml.end },
];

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
const withBreaks = (runs: string) => runs.replaceAll("\t", '</w:t><w:tab/><w:t xml:space="preserve">').replaceAll("\n", '</w:t><w:br/><w:t xml:space="preserve">');

const hex = (id: number) => id.toString(16).toUpperCase().padStart(8, "0");
/** Word takes only these. */
const isValidId = (id: string) => /^[0-7][0-9A-F]{7}$/.test(id) && id !== "00000000" && id !== "7FFFFFFF";
