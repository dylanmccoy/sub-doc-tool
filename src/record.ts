import type { DraftLink } from "./draft-links";
import { version } from "../package.json";
import type { Footnote } from "./draft-reader";
import type { FormattedText } from "./formatted-text";
import { isDeleted, LABEL_COLORS, type Change } from "./labels";
import { LeadError } from "./lead-error";
import type { Span } from "./sentences";
import type { SignOff } from "./sign-offs";
import type { NewComment } from "./sub-doc-comments";

/** The namespace that tells the record apart from other data in a Word file. It must never change. */
export const RECORD_NAMESPACE = "urn:sub-doc-tool:record";
/**
 * Add one when an older version of the tool would misread the record. Versions before 0.13.0 don't know old parts of a BTL, and those before
 * 0.17.0 take the lines about proof to check and sources that are no longer cited for something that people typed.
 * Versions before 0.19.0 would do the same with a previous ATL or BTL and draft text colors.
 * Versions before 0.20.0 would do the same with the old footnote label on a combined source row.
 */
const FORMATS = { first: 1, withOldParts: 2, withMatchedSources: 3, withComparisonsAndColors: 4, withSplitAndCombined: 5 } as const;

/** 0.19 introduced both text colors in the draft and the tool's comparison styles. */
export function recordsColors({ toolVersion }: Pick<SubDocRecord, "toolVersion">) {
  const [major, minor] = String(toolVersion).split(".").map(Number);
  return major! > 0 || (major === 0 && minor! >= 19);
}

/** What a sub doc remembers for later rounds. People don't see it, and nothing they do in Word changes it. */
export interface SubDocRecord {
  /** The first one that has everything in it, so that older versions can still read what they know. */
  format: (typeof FORMATS)[keyof typeof FORMATS];
  /** The version of the tool that made the sub doc. */
  toolVersion: string;
  round: number;
  settings: { showFullSentence: boolean; customFields: string[] };
  /** The skeleton, in the order of the entries. The deleted footnotes of every earlier round come last. */
  footnotes: RecordedFootnote[];
  /** The fingerprint of each screenshot in the part of the sub doc for unplaced things. */
  unplacedScreenshots?: string[];
  /** Every comment the tool wrote, so that a later round can tell them from the ones people make in the sub doc. */
  comments?: RecordedComment[];
  /** The comments that people wrote and the tool carried over. One can look the same as an article comment. Versions before 0.18.0 left this out. */
  carriedComments?: CarriedComment[];
  /** The article comments that the index lists as new. It is null if the round before didn't say which ones it had. */
  newComments?: NewComment[] | null;
  /** The lines in the part of the sub doc for the article comments that aren't in any entry. */
  otherCommentLines?: string[];
}

export interface RecordedComment {
  /** The ID that Word keeps for it in this sub doc, whatever people do to it. */
  id: string;
  /** Where it came from. The tool's own notes are beside article comments. */
  from: "article" | "tool";
  /** The IDs that Word keeps for an article comment in the article, if the draft has any. */
  articleIds?: string[];
  /** Which of the draft's comments it is. One that is in two entries has the same number in both. Versions before 0.18.0 left this out. */
  number?: number;
  /** Who wrote it, when, and what it says. Word gives a copied comment another ID, but keeps these. Versions before 0.18.0 left them out. */
  author?: string;
  date?: string;
  dateUtc?: string;
  text?: string;
  /** Missing in earlier rounds. An empty list means no destinations. */
  links?: DraftLink[];
  /** Where its text has symbols, which can become other characters in the sub doc. */
  symbols?: Span[];
  /** The ID here of the article comment that it is below, for a reply, or beside, for a note of the tool's. Versions before 0.18.0 left this out. */
  about?: string;
  /** Tells it from others that look the same when the draft has no IDs. Versions before 0.18.0 left it out. */
  place?: CommentedPlace;
}

export interface CarriedComment extends Pick<RecordedComment, "id" | "author" | "date" | "dateUtc" | "text" | "links"> {
  /** What the first one of a discussion is on, unless it had to move to other words. */
  words?: string;
}

/** What a comment of the tool's is on. */
export interface CommentedPlace {
  /** The footnote whose entry it is in. One under "Other article comments" has none. */
  footnoteId?: string;
  field?: string;
  start?: number;
  words: string;
  /** What the sub doc shows it on, if that is only a part of the words, because the lead turned full sentences off. */
  shown?: string;
}

export interface RecordedFootnote extends Omit<Footnote, "sources" | "comments"> {
  /** Stays the same in every round, whatever the footnote's number is. */
  id: string;
  /** What this round's heading says about it. Round 1 has none. */
  change?: Change;
  sources: RecordedSource[];
  /** The sign-offs and the fingerprints of the screenshots that the tool put in its entry outside the rows of its sources. `signOffs` doesn't have those below old parts. */
  added?: {
    signOffs: SignOff[];
    screenshots: string[];
    /** The finished sign-offs in rows below an old part. People can place these, as they do with the old part's own. Versions before 0.17.1 don't store them. */
    belowOldParts?: SignOff[];
    /** The rows with a table that doesn't count: the row's own sign-offs, and those of each such table. Versions before 0.17.1 don't store them. */
    notCounted?: { signOffs: SignOff[]; tables: SignOff[][] }[];
  };
}

export interface RecordedSource extends FormattedText {
  /** Stays the same in every round, and no other source in the sub doc has it, even in another footnote. */
  id: string;
  /**
   * The name of its field in the sub doc, such as "Old BTL part 1 of 2, round 1". The BTL changed after that round, or may mean another
   * source, so this is no longer a part of it, but the entry still has its sourcing. These come after the sources that the BTL has now.
   */
  oldPart?: string;
  /** Whether the BTL certainly doesn't cite this old part any more. Otherwise someone has to find out where its sourcing belongs. */
  isRemoved?: true;
  /** For an old part such as "Id." or "Doe, supra note 1": the full citation that it meant in its round. */
  meant?: string;
  /** When footnotes were combined in this round, the old footnote number this source came from. */
  fromNote?: number;
  /**
   * The people assigned in round 1. In a later round, everyone named in the sign-offs it started with. The visible sign-offs
   * say who really did the work.
   */
  cc: string[];
  qc: string[];
  /** The sign-offs the tool wrote in its row. Without them, it wrote a blank one for each person assigned. */
  signOffs?: SignOff[];
  /** The lines that people wrote in the row of an old part, so that the lead is told when someone deletes it. Versions before 0.16.0 don't store them. */
  notes?: string[];
  /** The sign-offs of each table in its row that doesn't count, so that a later round can tell them from the row's own. Versions before 0.17.1 don't store them. */
  notCounted?: SignOff[][];
  /** The fingerprint of each screenshot the tool put in the source's row, in order. */
  screenshots: string[];
}

export const newRecord = (content: Omit<SubDocRecord, "format" | "toolVersion">, hasProofToCheck = false): SubDocRecord => ({
  format: formatFor(content.footnotes, hasProofToCheck),
  toolVersion: version,
  ...content,
});

function formatFor(footnotes: RecordedFootnote[], hasProofToCheck: boolean) {
  if (footnotes.some(({ change, sources }) => (change?.previousNumbers?.length ?? 0) > 1 || sources.some(({ fromNote }) => fromNote !== undefined))) return FORMATS.withSplitAndCombined;
  if (footnotes.some(({ change, formats, sources }) => change?.previousAtl || change?.previousBtl ||
    [...Object.values(formats), ...sources.map((one) => one.formats)].some((spans) => spans.some(({ format }) => format.color)))) return FORMATS.withComparisonsAndColors;
  if (hasProofToCheck || footnotes.some(({ sources }) => sources.some(({ isRemoved, meant }) => isRemoved || meant))) return FORMATS.withMatchedSources;
  return footnotes.some(({ sources }) => sources.some(({ oldPart }) => oldPart)) ? FORMATS.withOldParts : FORMATS.first;
}

/** The sign-offs that the tool put in rows that people added to an entry. Of those below old parts, only the finished ones are known. */
export const addedSignOffs = ({ added }: Pick<RecordedFootnote, "added">): SignOff[] => [...(added?.signOffs ?? []), ...(added?.belowOldParts ?? [])];

/** The sources that the BTL has now, without its old parts. */
export const currentSources = <T extends Pick<RecordedSource, "oldPart">>(sources: T[]): T[] => sources.filter(({ oldPart }) => !oldPart);

const LABELS = new Set(Object.keys(LABEL_COLORS));
const NEW_COMMENT_WHATS = new Set(
  Object.keys({
    "New comment": true,
    "New reply": true,
    "Edited comment": true,
    "Edited reply": true,
    "Comment that may be new": true,
    "Comment that may be edited": true,
    "Reply that may be new": true,
    "Reply that may be edited": true,
  } satisfies Record<NewComment["what"], true>),
);

const FOOTNOTE_ID = /^f\d+$/;
const SOURCE_ID = /^s\d+$/;
const XML_SAFE_ATTR = '(?:[^"<>&]|&(?:amp|lt|gt|quot);)+';
const MARKS_XML = new RegExp(`^(?:<w:highlight w:val="${XML_SAFE_ATTR}"/>|<w:shd w:val="clear" w:color="auto" w:fill="${XML_SAFE_ATTR}"/>)*$`);
const BACKGROUND_FILL = /^[A-Za-z0-9_-]+$/;

/** Reads what recordToXml wrote, or gives nothing if it is damaged. Only one from a newer version stops the lead. */
export function readRecord(json: string): SubDocRecord | undefined {
  let record: Partial<SubDocRecord> | null = null;
  try {
    record = JSON.parse(json);
  } catch {
    return undefined;
  }
  if (typeof record?.format !== "number" || !Number.isInteger(record.format) || record.format < FORMATS.first) return undefined;
  if (typeof record.toolVersion !== "string" || record.toolVersion === "") return undefined;
  if (record.format > FORMATS.withSplitAndCombined) {
    throw new LeadError(
      `This sub doc was made with a newer version of the tool (${record.toolVersion}). Use that version or a later one.`,
    );
  }
  const isObj = (one: unknown): one is Record<string, unknown> => typeof one === "object" && one !== null && !Array.isArray(one);
  const isText = (one: unknown) => one === undefined || typeof one === "string";
  const isTexts = (one: unknown) => Array.isArray(one) && one.every((item) => typeof item === "string");
  const isNumber = (one: unknown) => one === undefined || (typeof one === "number" && Number.isFinite(one));
  const isNoteNumber = (one: unknown) => typeof one === "number" && Number.isInteger(one) && one >= 1;
  const isOptNoteNumber = (one: unknown) => one === undefined || isNoteNumber(one);
  const isOptNoteNumbers = (one: unknown) => one === undefined || (Array.isArray(one) && one.every(isNoteNumber));
  const isSpan = (one: unknown, maxLength?: number): one is { start: number; end: number; format?: unknown } =>
    isObj(one) && typeof one.start === "number" && Number.isInteger(one.start) && one.start >= 0 &&
    typeof one.end === "number" && Number.isInteger(one.end) && one.end > one.start &&
    (maxLength === undefined || one.end <= maxLength);
  const isSpans = (one: unknown, maxLength?: number, checkItem: (span: { start: number; end: number; format?: unknown }) => boolean = () => true) =>
    Array.isArray(one) && one.every((span, i) => {
      if (!isSpan(span, maxLength) || !checkItem(span)) return false;
      return i === 0 || span.start >= (one[i - 1] as { end: number }).end;
    });
  const isLinks = (links: unknown, length: number) => isSpans(links, length, (link) => "url" in link && typeof link.url === "string" && link.url.length > 0);
  const isOptTrue = (one: unknown) => one === undefined || one === true;
  const isFormat = (one: unknown) =>
    isObj(one) &&
    [one.bold, one.italic, one.allCaps, one.smallCaps, one.strikethrough, one.doubleStrikethrough].every(isOptTrue) &&
    [one.underline, one.color].every(isText) &&
    (one.marks === undefined || (typeof one.marks === "string" && MARKS_XML.test(one.marks))) &&
    (one.position === undefined || one.position === "superscript" || one.position === "subscript") &&
    (one.difference === undefined || one.difference === "PreviousText" || one.difference === "CurrentText");
  const isFormats = (one: unknown, maxLength: number) => isSpans(one, maxLength, (span) => isFormat(span.format));
  const isPrevious = (one: unknown) => one === undefined || (isObj(one) && typeof one.text === "string" && isFormats(one.formats, one.text.length));
  const isChange = (one: unknown) => one === undefined || (
    isObj(one) && typeof one.label === "string" && LABELS.has(one.label) &&
    isOptNoteNumber(one.previousNumber) && isOptNoteNumbers(one.previousNumbers) &&
    isText(one.reason) && isPrevious(one.previousAtl) && isPrevious(one.previousBtl)
  );
  const isSignOff = (one: unknown) =>
    isObj(one) && (one.job === "CC" || one.job === "QC") &&
    typeof one.round === "string" && typeof one.name === "string" && typeof one.date === "string" &&
    isText(one.storedDate) &&
    (one.backgrounds === undefined || (isObj(one.backgrounds) && Object.values(one.backgrounds).every((value) => typeof value === "string" && BACKGROUND_FILL.test(value))));
  const isSignOffs = (one: unknown) => Array.isArray(one) && one.every(isSignOff);
  const isSignOffTables = (one: unknown) => Array.isArray(one) && one.every(isSignOffs);
  const isAdded = (one: unknown) => one === undefined || (
    isObj(one) && isSignOffs(one.signOffs) && isTexts(one.screenshots) &&
    (one.belowOldParts === undefined || isSignOffs(one.belowOldParts)) &&
    (one.notCounted === undefined || (Array.isArray(one.notCounted) && one.notCounted.every((row) =>
      isObj(row) && isSignOffs(row.signOffs) && isSignOffTables(row.tables))))
  );
  const seenFootnotes = new Set<string>();
  const seenSources = new Set<string>();
  const seenActiveNumbers = new Set<number>();
  const isSource = (one: unknown) => {
    if (!isObj(one) || typeof one.id !== "string" || !SOURCE_ID.test(one.id) || seenSources.has(one.id)) return false;
    seenSources.add(one.id);
    return typeof one.text === "string" && isFormats(one.formats, one.text.length) && [one.cc, one.qc, one.screenshots].every(isTexts) &&
      isOptNoteNumber(one.fromNote) && isText(one.oldPart) && isOptTrue(one.isRemoved) && isText(one.meant) &&
      (one.signOffs === undefined || isSignOffs(one.signOffs)) &&
      (one.notes === undefined || isTexts(one.notes)) &&
      (one.notCounted === undefined || isSignOffTables(one.notCounted));
  };
  const isFootnote = (one: unknown) => {
    if (!isObj(one) || typeof one.id !== "string" || !FOOTNOTE_ID.test(one.id) || seenFootnotes.has(one.id)) return false;
    seenFootnotes.add(one.id);
    if (typeof one.atl !== "string" || typeof one.btl !== "string" || typeof one.fullSentence !== "string" || !isNoteNumber(one.number)) return false;
    if (one.links !== undefined && (!isObj(one.links) || !isLinks(one.links.atl, one.atl.length) || !isLinks(one.links.btl, one.btl.length))) return false;
    if (!isObj(one.formats) || !isFormats(one.formats.atl, one.atl.length) || !isFormats(one.formats.fullSentence, one.fullSentence.length) || !isFormats(one.formats.btl, one.btl.length)) return false;
    if (!Array.isArray(one.sources) || !one.sources.every(isSource)) return false;
    const current = currentSources(one.sources as RecordedSource[]);
    if (current.length === 0 || current.map(({ text }) => text).join("") !== one.btl) return false;
    if (!isAdded(one.added) || !isChange(one.change)) return false;
    if (!isDeleted({ change: one.change as Change | undefined })) {
      if (seenActiveNumbers.has(one.number as number)) return false;
      seenActiveNumbers.add(one.number as number);
    }
    return true;
  };
  const isWhole = Array.isArray(record.footnotes) && record.footnotes.every(isFootnote) && seenActiveNumbers.size > 0;
  const isPlace = (one: unknown) => isObj(one) && typeof one.words === "string" && isText(one.footnoteId) && isText(one.field) && isNumber(one.start) && isText(one.shown);
  const isCarriedComment = (one: unknown) =>
    isObj(one) && typeof one.id === "string" && [one.author, one.date, one.dateUtc, one.text, one.words].every(isText) &&
    (one.links === undefined || (typeof one.text === "string" && isLinks(one.links, one.text.length)));
  const isRecordedComment = (one: unknown) =>
    isCarriedComment(one) && isObj(one) && (one.from === "article" || one.from === "tool") &&
    (one.articleIds === undefined || isTexts(one.articleIds)) &&
    isNumber(one.number) && isText(one.about) &&
    (one.symbols === undefined || isSpans(one.symbols, typeof one.text === "string" ? one.text.length : undefined)) &&
    (one.place === undefined || isPlace(one.place));
  const isNewComment = (one: unknown) =>
    isObj(one) && typeof one.what === "string" && NEW_COMMENT_WHATS.has(one.what) &&
    typeof one.author === "string" && typeof one.text === "string" && isTexts(one.footnoteIds);
  const hasComments =
    (record.comments === undefined || (Array.isArray(record.comments) && record.comments.every(isRecordedComment))) &&
    (record.carriedComments === undefined || (Array.isArray(record.carriedComments) && record.carriedComments.every(isCarriedComment)));
  const hasNewComments =
    record.newComments === undefined || record.newComments === null || (Array.isArray(record.newComments) && record.newComments.every(isNewComment));
  const hasOtherCommentLines = record.otherCommentLines === undefined || isTexts(record.otherCommentLines);
  const hasScreenshots = record.unplacedScreenshots === undefined || isTexts(record.unplacedScreenshots);
  const hasSettings = isObj(record.settings) && typeof record.settings.showFullSentence === "boolean" && isTexts(record.settings.customFields);
  return isWhole && hasComments && hasNewComments && hasOtherCommentLines && hasScreenshots && hasSettings && isNoteNumber(record.round)
    ? (record as SubDocRecord)
    : undefined;
}

/** Whether a newer version of the tool made a sub doc that this one can still read. */
export function isFromNewerVersion({ toolVersion }: SubDocRecord): boolean {
  const numbersOf = (one: string) => one.split(".").map((part) => parseInt(part, 10) || 0);
  const [theirs, own] = [numbersOf(String(toolVersion)), numbersOf(version)];
  const at = theirs.findIndex((number, i) => number !== (own[i] ?? 0));
  return at >= 0 && theirs[at]! > (own[at] ?? 0);
}

/** Only plain characters are left as they are, so that nothing Word does to text or XML can change the rest. */
export const recordToXml = (record: SubDocRecord) => {
  const json = JSON.stringify(record).replace(/[^ -~]|[<>&]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`);
  return `<record xmlns="${RECORD_NAMESPACE}">${json}</record>`;
};
