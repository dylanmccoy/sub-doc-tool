/**
 * Turns two short marked-up texts and a table of answers into a pair of Word drafts and their answer key.
 *
 *   [^name]            a footnote mark, whose number depends on its place
 *   {note name}        that footnote's number, as a Word cross-reference that updates itself
 *   *italic*  ~small caps~
 *   {+inserted+}  {-deleted-}  {=formatted=}   tracked changes ({= =} is text with tracked italics)
 *   {<moved away<}  {>moved here>}             a tracked move
 *   {c:id}words{/c:id}                         the words an article comment is attached to
 */
import { buildDraft } from "../fixtures/draft";
import type { AnsweredFootnote, AnsweredSource, AnswerKey, ArticleComment, KnownAnswerPair, Label, SourcePlace } from "./answer-key";
import { addComments, commentEnd, commentStart, type CommentToWrite } from "./comments";

export interface CommentText {
  author: string;
  date: string;
  text: string;
  resolved?: true;
  replies?: { author: string; date: string; text: string }[];
}

export interface DraftText {
  /** Each paragraph is a list of sentences. */
  paragraphs: string[][];
  /** Each footnote is a list of sources, with the punctuation that ends them. */
  notes: Record<string, string[]>;
  comments: Record<string, CommentText>;
}

export interface Answer {
  label: Label;
  change: string;
  /** The round 1 footnotes it matches, if not the one with the same name. */
  from?: string[];
  splitFrom?: string;
  /**
   * Set when Unsure is acceptable too. It then matches the same footnote, or for a split, the one it was split from.
   * Its sources are written as below, without a "*".
   */
  orUnsure?: { because: string; sources: string };
  /**
   * For each source in turn, "2" for the footnote's second source in round 1, "name.2" for one from another footnote,
   * or "new". A "*" means that it needs new sign-offs. Needed only for Changed: the other labels allow one answer.
   */
  sources?: string;
}

export interface PairText {
  round1: DraftText;
  round2: DraftText;
  answers: Record<string, Answer>;
  /** What was done to each footnote that is gone. */
  deleted: Record<string, string>;
}

export function buildPair({ round1, round2, answers, deleted }: PairText): KnownAnswerPair {
  const before = readDraftText(round1);
  const after = readDraftText(round2);
  const oldNumber = (name: string) => numberOf(before, name);

  const answered = after.footnotes.map(({ name, sources, ...footnote }): AnsweredFootnote => {
    const answer = answers[name];
    if (!answer) throw new Error(`No answer for ${name}`);
    const from = answer.label === "New" ? [] : (answer.from ?? [name]);
    const unsureFrom = answer.splitFrom ? [answer.splitFrom] : from;
    const plan = answer.sources ?? defaultSources(name, answer.label, sources.length);
    const places = placesOf(plan, from, oldNumber);
    if (places.length !== sources.length) throw new Error(`${name} has ${sources.length} sources, not ${places.length}`);
    return {
      ...footnote,
      previous: from.map(oldNumber),
      ...(answer.splitFrom && { splitFrom: oldNumber(answer.splitFrom) }),
      label: answer.label,
      ...(answer.orUnsure && {
        orUnsure: {
          because: answer.orUnsure.because,
          previous: unsureFrom.map(oldNumber),
          sources: placesOf(answer.orUnsure.sources, unsureFrom, oldNumber),
        },
      }),
      change: answer.change,
      sources: sources.map((text, i): AnsweredSource => {
        const previous = places[i];
        return { text, ...(previous && { previous }), needsNewSignOffs: plan.split(" ")[i]!.endsWith("*") };
      }),
    };
  });

  const key: AnswerKey = {
    round1: { footnotes: before.footnotes.map(({ name: _, ...footnote }) => footnote), comments: before.comments },
    round2: { footnotes: answered, comments: after.comments },
    deleted: Object.entries(deleted)
      .map(([name, change]) => ({ number: oldNumber(name), change }))
      .sort((a, b) => a.number - b.number),
  };
  return { round1: before.docx, round2: after.docx, key };
}

/** Reads a list such as "2 wax.1* new". A number without a name belongs to the first footnote it matches. */
function placesOf(plan: string, from: string[], oldNumber: (name: string) => number): (SourcePlace | null)[] {
  return plan.split(" ").map((item) => {
    const place = item.replace("*", "");
    if (place === "new") return null;
    const [owner, index] = place.includes(".") ? place.split(".") : [from[0]!, place];
    return { footnote: oldNumber(owner!), source: Number(index) };
  });
}

function defaultSources(name: string, label: Label, count: number): string {
  if (label === "Changed") throw new Error(`Say what happened to the sources of ${name}`);
  return Array.from({ length: count }, (_, i) => (label === "New" ? "new*" : `${i + 1}`)).join(" ");
}

function numberOf(draft: { footnotes: { name: string; number: number }[] }, name: string): number {
  const found = draft.footnotes.find((footnote) => footnote.name === name);
  if (!found) throw new Error(`No footnote ${name} in that draft`);
  return found.number;
}

type Change = "ins" | "del" | "moveFrom" | "moveTo";
interface Token {
  kind: "text" | "mark" | "reference" | "commentStart" | "commentEnd" | "moveStart" | "moveEnd";
  value: string;
  change?: Change;
  italic: boolean;
  smallCaps: boolean;
  newlyItalic: boolean;
}

const CODES = /\[\^(\w+)\]|\{note (\w+)\}|\{c:(\w+)\}|\{\/c:(\w+)\}|\{([-+<>=])|([-+<>=])\}|([*~])/g;
const CHANGES: Record<string, Change> = { "+": "ins", "-": "del", "<": "moveFrom", ">": "moveTo" };

function tokenize(text: string): Token[] {
  const tokens: Token[] = [];
  const state: Omit<Token, "kind" | "value"> = { italic: false, smallCaps: false, newlyItalic: false };
  const add = (kind: Token["kind"], value: string) => value && tokens.push({ kind, value, ...state });
  let end = 0;
  for (const match of text.matchAll(CODES)) {
    add("text", text.slice(end, match.index));
    end = match.index + match[0].length;
    const [, mark, reference, commentStart, commentEnd, open, close, format] = match;
    if (mark) add("mark", mark);
    if (reference) add("reference", reference);
    if (commentStart) add("commentStart", commentStart);
    if (commentEnd) add("commentEnd", commentEnd);
    if (format === "*") state.italic = !state.italic;
    if (format === "~") state.smallCaps = !state.smallCaps;
    if (open === "=" || close === "=") state.newlyItalic = Boolean(open);
    else if (open) {
      state.change = CHANGES[open];
      if (state.change?.startsWith("move")) add("moveStart", state.change);
    } else if (close) {
      if (state.change?.startsWith("move")) add("moveEnd", state.change);
      state.change = undefined;
    }
  }
  add("text", text.slice(end));
  return tokens;
}

const isShown = ({ change }: Token) => change !== "del" && change !== "moveFrom";
const hasShownText = (tokens: Token[]) => tokens.some((token) => token.kind === "text" && isShown(token));

/** Joins sentences or sources with spaces, but adds none for one that is deleted. */
function joinShown(parts: Token[][]): Token[] {
  const space: Token = { kind: "text", value: " ", italic: false, smallCaps: false, newlyItalic: false };
  let shownBefore = false;
  return parts.flatMap((part) => {
    const shown = hasShownText(part);
    const joined = shown && shownBefore ? [space, ...part] : part;
    shownBefore ||= shown;
    return joined;
  });
}

function readDraftText(draft: DraftText) {
  const paragraphs = draft.paragraphs.map((sentences) => sentences.map(tokenize));
  const notes = Object.fromEntries(Object.entries(draft.notes).map(([name, sources]) => [name, sources.map(tokenize)]));
  // A tracked move holds two marks for the same footnote, each with its own copy of the text, as in Word.
  const marks = paragraphs.flat(2).filter((token) => token.kind === "mark");
  const shownNames = marks.filter(isShown).map((mark) => mark.value);
  if (new Set(shownNames).size !== shownNames.length) throw new Error("A footnote name is used twice");
  const numbers = new Map(shownNames.map((name, i) => [name, i + 1]));
  const plain = (tokens: Token[]) =>
    tokens
      .filter((token) => isShown(token) && (token.kind === "text" || token.kind === "reference"))
      .map(({ kind, value }) => (kind === "text" ? value : numbers.get(value)))
      .join("");

  const footnotes = paragraphs.flat().flatMap((tokens) => {
    const sentence = plain(tokens).trim();
    let atl = "";
    let start = 0;
    return tokens.flatMap((token, i) => {
      if (token.kind !== "mark" || !isShown(token)) return [];
      // Marks with no words between them cover the same words.
      atl = plain(tokens.slice(start, i)).trim() || atl;
      start = i + 1;
      const sources = (notes[token.value] ?? []).map((source) => plain(source).trim()).filter(Boolean);
      if (sources.length === 0) throw new Error(`Footnote ${token.value} has no text`);
      return [{ name: token.value, number: numbers.get(token.value)!, sentence, atl, sources }];
    });
  });

  const written = writeComments(draft.comments);
  const comments = written.map(({ id: _, name, ...comment }): ArticleComment => ({
    ...comment,
    ...findCommented(name, paragraphs, numbers, plain),
  }));
  return { footnotes, comments, docx: writeDocx(paragraphs, notes, marks, numbers, written) };
}

interface NamedComment extends CommentToWrite {
  /** The name its thread has in the marked-up text. */
  name: string;
}

function writeComments(comments: DraftText["comments"]): NamedComment[] {
  let id = 0;
  return Object.entries(comments).flatMap(([name, { replies = [], resolved = false, ...first }]) => {
    // The same name gives the same ID in both drafts.
    const hash = [...name].reduce((sum, character) => sum * 31 + character.charCodeAt(0), 0) % 0x0ffffff0;
    const durableId = (i: number) => (0x10000000 + hash + i).toString(16).toUpperCase();
    const replyTo = durableId(0);
    return [
      { name, id: id++, durableId: replyTo, ...first, resolved },
      ...replies.map((reply, i) => ({ name, id: id++, durableId: durableId(i + 1), ...reply, replyTo, resolved })),
    ];
  });
}

/** Word allows comments only in the article's text, so a comment about a footnote is attached to its mark. */
function findCommented(
  name: string,
  paragraphs: Token[][][],
  numbers: Map<string, number>,
  plain: (tokens: Token[]) => string,
): { words: string; footnotes: number[] } {
  for (const sentences of paragraphs) {
    const all = joinShown(sentences);
    const find = (kind: Token["kind"]) => all.findIndex((token) => token.kind === kind && token.value === name);
    if (find("commentStart") < 0) continue;
    const commented = all.slice(find("commentStart"), find("commentEnd"));
    const footnotes = sentences
      .filter((sentence) => sentence.some((token) => commented.includes(token)))
      .flatMap((sentence) => sentence.filter((token) => token.kind === "mark" && isShown(token)))
      .map((mark) => numbers.get(mark.value)!);
    return { words: plain(commented), footnotes };
  }
  throw new Error(`Comment ${name} isn't attached to any words`);
}

function writeDocx(
  paragraphs: Token[][][],
  notes: Record<string, Token[][]>,
  marks: Token[],
  numbers: Map<string, number>,
  comments: NamedComment[],
): Uint8Array {
  let nextId = 1000;
  const by = () => `w:id="${nextId++}" w:author="Editor A" w:date="2026-02-02T09:00:00Z"`;
  const inFields = [...paragraphs.flat(2), ...Object.values(notes).flat(2)].filter((token) => token.kind === "reference");
  const bookmarked = new Set(inFields.map((token) => token.value));
  const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;");

  const run = (token: Token, content: string, format = "") => {
    const properties =
      (token.italic || token.newlyItalic ? "<w:i/>" : "") +
      (token.smallCaps ? "<w:smallCaps/>" : "") +
      format +
      (token.newlyItalic ? `<w:rPrChange ${by()}><w:rPr/></w:rPrChange>` : "");
    const xml = `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}${content}</w:r>`;
    return token.change ? `<w:${token.change} ${by()}>${xml}</w:${token.change}>` : xml;
  };
  const write = (token: Token): string => {
    const { kind, value } = token;
    if (kind === "text") {
      const tag = token.change === "del" ? "delText" : "t";
      return run(token, `<w:${tag} xml:space="preserve">${esc(value)}</w:${tag}>`);
    }
    if (kind === "mark") {
      const mark = run(token, `<w:footnoteReference w:id="${marks.indexOf(token) + 1}"/>`, SUPERSCRIPT);
      if (!bookmarked.has(value) || !isShown(token)) return mark;
      const id = nextId++;
      return `<w:bookmarkStart w:id="${id}" w:name="_Ref${value}"/>${mark}<w:bookmarkEnd w:id="${id}"/>`;
    }
    if (kind === "reference") {
      const number = numbers.get(value);
      if (!number) throw new Error(`A cross-reference points to ${value}, which isn't in that draft`);
      const field = (type: string) => run(token, `<w:fldChar w:fldCharType="${type}"/>`);
      const code = run(token, `<w:instrText xml:space="preserve"> NOTEREF _Ref${value} \\h </w:instrText>`);
      return field("begin") + code + field("separate") + run(token, `<w:t>${number}</w:t>`) + field("end");
    }
    if (kind === "moveStart") return `<w:${value}RangeStart ${by()} w:name="move1"/>`;
    // Word links the two ends of a range by ID, and the last ID given out may not be the start's.
    if (kind === "moveEnd") return `<w:${value}RangeEnd w:id="MOVE-${value}"/>`;
    // Every comment in a thread covers the same words.
    const thread = comments.filter((comment) => comment.name === value);
    return thread.map(({ id }) => (kind === "commentStart" ? commentStart(id) : commentEnd(id))).join("");
  };
  const linkMoves = (xml: string) =>
    xml.replace(/MOVE-(\w+)/g, (_, kind) => new RegExp(`<w:${kind}RangeStart w:id="(\\d+)"`).exec(xml)![1]!);

  const body = paragraphs.map((sentences) => `<w:p>${joinShown(sentences).map(write).join("")}</w:p>`).join("");
  const footnotes = Object.fromEntries(
    marks.map((mark, i) => {
      // Word also tracks the text of a footnote whose mark was inserted or deleted.
      const change = mark.change && (isShown(mark) ? "ins" : "del");
      const text = joinShown(notes[mark.value]!).map((token) => write(change ? { ...token, change } : token));
      return [i + 1, `<w:p><w:r><w:rPr>${SUPERSCRIPT}</w:rPr><w:footnoteRef/></w:r>${run(NO_FORMAT, SPACE)}${text.join("")}</w:p>`];
    }),
  );
  return addComments(buildDraft({ body: linkMoves(body), footnotes }), comments);
}

const SUPERSCRIPT = '<w:vertAlign w:val="superscript"/>';
const SPACE = '<w:t xml:space="preserve"> </w:t>';
const NO_FORMAT: Token = { kind: "text", value: " ", italic: false, smallCaps: false, newlyItalic: false };
