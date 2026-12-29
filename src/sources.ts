import { isAbbreviation } from "./abbreviations";
import { slice, type FormattedText } from "./formatted-text";
import { findSentences, type Span } from "./sentences";

/**
 * Divides a footnote into the sources it cites. Put back together, they are exactly the text that came in.
 *
 * Citations vary too much for rules to be certain, and a wrong split is worse than none. So a source ends only at a
 * semicolon between two plain citations, or at the end of a plain citation when the next sentence starts with a signal.
 * Anything else is kept together.
 */
export function splitSources(btl: FormattedText): FormattedText[] {
  const parts = findParts(btl.text);
  const starts = parts.filter((part, i) => i > 0 && startsSource(parts[i - 1]!, part)).map(({ start }) => start);
  return [0, ...starts].map((start, i) => slice(btl, start, starts[i] ?? btl.text.length));
}

/** A stretch of a footnote, up to a semicolon or the end of a sentence. */
interface Part {
  start: number;
  /** What comes before it. */
  follows: "semicolon" | "sentence";
  outline: string;
  /** Its sentence uses the signal "Compare", so a semicolon can separate two things that are compared. */
  compares: boolean;
}

function startsSource(before: Part, part: Part): boolean {
  // Explanatory text can lead up to a signal, as in "On lamps, see Lamp Act § 4".
  const lastSignal = [...before.outline.matchAll(ANY_SIGNAL)].at(-1);
  const cited = lastSignal ? before.outline.slice(lastSignal.index + lastSignal[0].length) : before.outline;
  if (!isPlainCitation(cited)) return false;

  const next = part.outline.replace(FIRST_SIGNAL, "");
  if (part.follows === "semicolon") return !part.compares && isPlainCitation(next);
  // "Accord" can also be the subject of a sentence.
  return next !== part.outline && (isPlainCitation(next) || (CERTAIN.test(next) && !/^(?:accord|contra)/i.test(part.outline)));
}

const EG = "(?:e\\.\\s?g\\.|eg)";
const SEE = "(?:but\\s+)?(?:see|cf\\.?)(?:\\s+(?:also|generally|especially|particularly|esp\\.?))?";
const SIGNAL = `(?:${SEE}(?:,?\\s*${EG})?|${EG}|accord|contra|compare)(?![\\p{L}\\p{N}]),?\\s*`;
const FIRST_SIGNAL = new RegExp(`^${SIGNAL}`, "iu");
const ANY_SIGNAL = new RegExp(`(?<![\\p{L}\\p{N}.])${SIGNAL}`, "giu");
/** The end of a sentence before a signal. In some styles the signal isn't capitalized: "Lamp (n 3) 4. cf Wick (n 5)". */
const BEFORE_SIGNAL = new RegExp(`([.?!])["'”’)\\]]*\\s+(?=${SIGNAL})`, "giu");

function findParts(text: string): Part[] {
  const { enclosed, unclosedFrom } = findEnclosed(text);
  // After a bracket or quotation mark that never closes, nothing is certain.
  const isOutside = (at: number) => at < unclosedFrom && !enclosed.some(({ start, end }) => start < at && at < end);

  const cuts = new Map<number, Part["follows"]>();
  const sentences = findSentences(text, []).map(({ start }) => start);
  const signals = Array.from(text.matchAll(BEFORE_SIGNAL), ({ index, 0: match, 1: mark }) => ({ index, mark, start: index + match.length }))
    .filter(({ index, mark, start }) => mark !== "." || !isAbbreviation(text.slice(0, index), text.slice(start)))
    .map(({ start }) => start);
  for (const start of [...sentences, ...signals]) {
    // "‘Why Tax Lamps?’ (1802) 4" goes on after the title.
    if (start > 0 && isOutside(start - 1) && !/^[(\[\d]/.test(text.slice(start))) cuts.set(start, "sentence");
  }
  for (const { index, 0: match } of text.matchAll(/;\s+(?=\S)/g)) {
    if (isOutside(index)) cuts.set(index + match.length, "semicolon");
  }

  let compares = false;
  const starts = [0, ...[...cuts.keys()].sort((a, b) => a - b)];
  return starts.map((start, i) => {
    const follows = cuts.get(start) ?? "sentence";
    const outline = outlineOf(text, { start, end: starts[i + 1] ?? text.length }, enclosed);
    compares = (follows === "semicolon" && compares) || /(?<![\p{L}\p{N}])compare(?![\p{L}\p{N}])/iu.test(outline);
    return { start, follows, outline, compares };
  });
}

const CLOSED_BY: Record<string, string> = { "(": ")", "[": "]" };
const QUOTES = [/["“”]/g, /['‘’]/g];

/** Finds what is inside brackets and quotation marks. When it isn't clear where one closes, it takes the longer reading. */
function findEnclosed(text: string): { enclosed: Span[]; unclosedFrom: number } {
  const enclosed: Span[] = [];
  const unclosed: number[] = [];

  const open: { closing: string; start: number }[] = [];
  for (const { 0: character, index } of text.matchAll(/[()[\]]/g)) {
    if (CLOSED_BY[character]) open.push({ closing: CLOSED_BY[character], start: index });
    else if (open.at(-1)?.closing === character) enclosed.push({ start: open.pop()!.start, end: index + 1 });
  }
  unclosed.push(...open.map(({ start }) => start));

  for (const marks of QUOTES) {
    let start: number | undefined;
    let end: number | undefined;
    let isEndCertain = false;
    for (const { 0: character, index } of text.matchAll(marks)) {
      const next = text.slice(index + 1);
      const canOpen = character === "“" || (character !== "”" && /(?:^|[\s([“‘"'—–/])$/.test(text.slice(0, index)) && /^\S/.test(next));
      if (canOpen) {
        if (/^\d0s/.test(next)) continue; // ’90s
        if (start !== undefined && end === undefined) continue;
        if (start !== undefined) enclosed.push({ start, end: end! });
        [start, end, isEndCertain] = [index, undefined, false];
      } else if (start !== undefined && !isEndCertain && !/^[\p{L}\p{N}]/u.test(next)) {
        // The first mark in "‘Others’ Lamps’ (1802)" is an apostrophe, so go on to one that a bracket follows, or the last.
        end = index + 1;
        isEndCertain = /^\s*[(\[]/.test(next);
      }
    }
    if (start !== undefined && end !== undefined) enclosed.push({ start, end });
    else if (start !== undefined) unclosed.push(start);
  }
  return { enclosed, unclosedFrom: Math.min(...unclosed, Infinity) };
}

/**
 * What a part says outside its brackets, quotation marks and links. All that is left of those is whether they show that
 * something is cited: "(1802)" for any brackets with a year, "(n 3)" for a cross-reference, and "<link>".
 */
function outlineOf(text: string, { start, end }: Span, enclosed: Span[]): string {
  let outline = "";
  let at = start;
  for (const span of [...enclosed].sort((a, b) => a.start - b.start)) {
    if (span.start < at || span.start >= end) continue;
    const inside = text.slice(span.start, span.end);
    outline += text.slice(at, span.start);
    if (!/^[([]/.test(inside)) outline += "“”";
    else if (/^\(nn? \d/.test(inside)) outline += "(n 3)";
    else outline += /(?<!\d)1[5-9]\d\d(?!\d)|(?<!\d)20\d\d(?!\d)/.test(inside) ? "(1802)" : "()";
    at = span.end;
  }
  return (outline + text.slice(at, end)).replace(/<?https?:\/\/[^\s>]+>?/g, "<link>").trim();
}

const NUMBER = "(?:\\p{Lu}?\\d|[IVXLC]+(?![\\p{L}\\p{N}]))";
/** A volume, a reporter, journal or code, then a page or section: "12 Harv. L. Rev. 34" or "42 U.S.C. § 5". */
const VOLUME = "\\d+\\s+(?:(?:\\p{Lu}[\\p{L}\\d.'’]*|&|\\d[a-z]+\\.?)\\s*){1,8}(?:§+\\s*)?\\d";
/**
 * What can come after a number that starts a citation: a code, a public record, or a treatise, as in "2 Doe, Lamps § 5".
 * "3 F.3d 4" alone isn't one of these, because it can be a second place to find the case before it.
 */
const UNNAMED = "\\d+\\s+(?:(?:\\p{Lu}[\\p{L}\\d.'’]*|&)\\s*){1,8}§+\\s*\\d|\\d+\\s+(?:Cong\\.\\s+Rec|Fed\\.\\s+Reg)\\.\\s+\\p{Lu}?\\d|\\d+\\s+\\p{Lu}[^\\d,;]*,\\s+\\p{Lu}";
/** Shapes that only a citation has. */
const CERTAIN = new RegExp(
  `\\(n 3\\)|<link>|(?<![\\p{L}\\p{N}])(?:id\\.|ibid|supra|infra|ECLI|vs?\\.\\s+\\p{Lu}|v\\s+\\p{Lu}|(?:C|T)-\\d+/\\d|${VOLUME})|[§¶]+\\s*\\d`,
  "u",
);
/** Shapes that a citation has when nothing else is in it: a year in brackets, "art. IV", or a page at the end. */
const LIKELY = new RegExp(
  `\\(1802\\)|(?<![\\p{L}\\p{N}])(?:arts?|amends?|chs?|cls?|pts?|paras?|pp?|ss?|at|notes?)\\.?\\s+${NUMBER}|\\p{L}[\\p{L}.,'’]*\\s+\\d(?:[\\d\\s,–-]|\\(\\))*[.;]*$`,
  "u",
);

/** How a citation can start: a name, a title in quotation marks, "id." or a code. */
const STARTS_CITATION = new RegExp(`^(?:\\p{Ll}?\\p{Lu}|“”|[Ii]d\\.|ibid|supra|infra|${UNNAMED})`, "u");
/** Another part of the source before it, as in "Lamp Act § 4; Schedule 2". */
const PINPOINT = new RegExp(
  "^(?:Articles?|Arts?|Sections?|Secs?|Parts?|Pts?|Chapters?|Chs?|Titles?|Schedules?|Scheds?|Schs?|Annex(?:es)?|Appendix|Apps?|" +
    "Exhibits?|Exs?|Tables?|Figures?|Figs?|Recitals?|Rules?|Regs?|Clauses?|Cls?|Paragraphs?|Paras?|Amendments?|Amends?|" +
    `Volumes?|Vols?|Books?|Nos?|Protocols?|Pages?|Notes?)\\.?\\s+(?:${NUMBER}|\\p{Lu}(?![\\p{L}\\p{N}]))`,
  "u",
);

const setOf = (words: string) => new Set(words.split(/\s+/));
/** The words in lowercase that names, titles and citations use. Any other word can mean that the text says something. */
const CITATION_WORDS = setOf(
  "a an the of and or in on for to at by with from as into under over between against upon about within without through toward towards " +
    "v vs et al ed eds edn rev supp vol vols no nos n nn note notes p pp para paras art arts s ss sec secs ch chs cl cls pt pts r rr reg regs " +
    "sch app amend amends const cong sess tit subd fig figs tbl pmbl cmt cmts ex rel re parte per se nom sub cert denied granted aff'd rev'd aff'g rev'g " +
    "vacated remanded supra infra id ibid passim contrario mem accessed last visited available accompanying text author forthcoming unpublished online trans tr " +
    "dissenting concurring opinion opinions judgment de la le les du des der den van von und di da del do el y e et",
);

/** Whether this is a citation and nothing else, except in brackets. */
function isPlainCitation(outline: string): boolean {
  if (!STARTS_CITATION.test(outline) || PINPOINT.test(outline)) return false;
  if (!CERTAIN.test(outline) && !LIKELY.test(outline)) return false;
  const words = outline.replaceAll("<link>", "").match(/(?<![\p{L}\p{M}\p{N}.'’-])\p{Ll}[\p{L}\p{M}'’]*/gu) ?? [];
  return words.every((word) => CITATION_WORDS.has(word.replaceAll("’", "'")) || /^\p{Ll}\p{Lu}/u.test(word));
}
