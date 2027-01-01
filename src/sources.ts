import { isAbbreviation } from "./abbreviations";
import { slice, type FormattedText } from "./formatted-text";
import { findSentences, type Span } from "./sentences";

/**
 * Divides a footnote into the sources it cites. Put back together, they are exactly the text that came in.
 *
 * Citations vary too much for rules to be certain, and a wrong split is worse than none. So a source ends only at a
 * semicolon between two complete citations that can't belong to one title, or at the end of one when the next sentence
 * starts with a signal. Anything else is kept together.
 */
export function splitSources(btl: FormattedText): FormattedText[] {
  const stretches = findStretches(btl.text);
  const starts = stretches.filter((_, i) => i > 0 && startsSource(stretches, i)).map(({ start }) => start);
  return [0, ...starts].map((start, i) => slice(btl, start, starts[i] ?? btl.text.length));
}

/**
 * Whether a text certainly names a source, so that an "id." after it can't mean one from before it. "Id." doesn't name one, and
 * neither do words that only point to a place in the article, such as "infra Part II" or "supra note 3 and accompanying text".
 */
export const citesItself = (text: string) =>
  findStretches(text).some(({ outline }) => {
    const cited = afterSignals(outline);
    return !PREVIOUS_SOURCE.test(cited) && isCitation(cited, "sentence") && (!POINTS_ELSEWHERE.test(cited) || NAMED_SHORT_FORM.test(cited));
  });

const POINTS_ELSEWHERE = /(?<!\p{L})(?:supra|infra)(?!\p{L})|<note>/iu;
/** "Doe, supra note 3" or "Doe, Lamps (n 3)", with nothing that points elsewhere before it. */
const NAMED_SHORT_FORM = /^(?!<note>)(?:(?!(?:[Ss]upra|[Ii]nfra)(?!\p{L})).)+(?:,\s+supra\s+note\s+\d|\s<note>)/u;

/** Words for the source cited just before. */
export const PREVIOUS_SOURCE = /(?<!\p{L})(?:id\.|id(?=,?\s+at\s)|ibid|ibidem|idem)(?!\p{L})/iu;

/** Whether a footnote's "Id." can refer to a source in an earlier one, because nothing before it in its own certainly names one. */
export function refersToEarlier(sources: { text: string }[]): boolean {
  const named = sources.findIndex(({ text }) => citesItself(text));
  return sources.slice(0, named < 0 ? undefined : named + 1).some(({ text }) => PREVIOUS_SOURCE.test(text));
}

/**
 * Cuts a text at every semicolon that isn't inside brackets or quotation marks. What is between two of them is nearly always one
 * citation, but it isn't certain, so this is only for comparing two texts.
 */
export function splitAtSemicolons(text: string): string[] {
  const starts = [0, ...findStretches(text).flatMap(({ start, follows }) => (follows === "semicolon" ? [start] : [])), text.length];
  return starts.slice(1).map((end, i) => text.slice(starts[i], end));
}

/** Whether a source can start at a place in a footnote, once an earlier round has shown that the text around it cites sources. */
export function canStartAt(text: string, at: number): boolean {
  const stretches = findStretches(text).map((stretch) => ({ ...stretch, cites: true }));
  const i = stretches.findIndex(({ start }) => start === at);
  return i > 0 && startsSource(stretches, i);
}

/** A stretch of a footnote, up to a semicolon or the end of a sentence. */
interface Stretch {
  start: number;
  /** What comes before it. */
  follows: "semicolon" | "sentence";
  outline: string;
  /** Its sentence has had a signal or a certain citation, so what looks like a citation is meant as one. */
  cites: boolean;
  /** Its sentence uses the signal "Compare", so a semicolon can separate two things that are compared. */
  compares: boolean;
}

function startsSource(stretches: Stretch[], i: number): boolean {
  const [before, stretch] = [stretches[i - 1]!, stretches[i]!];
  const cited = afterSignals(before.outline);
  const next = withoutSignal(stretch);
  // The first source often has no signal, and the next one's signal shows that both are cited: "Doe, Lamps 4 (1802). See also ...".
  const beforeSignal = before.follows === "sentence" && next !== stretch.outline;
  // Require a pinpoint page to distinguish a second citation from a bare cross-reference.
  const beforePinpoint = stretch.follows === "semicolon" && /^.+,\s+supra\s+note\s+\d+,\s+at\s+\d/u.test(next);
  const context = beforePinpoint ? "signal" : beforeSignal ? "sentence" : undefined;
  if (!isCitation(cited, supportFor(before, cited) ?? context)) return false;
  if (stretch.follows === "semicolon") return !stretch.compares && isCitation(next, supportFor(stretch, next)) && !canShareTitle(cited, stretches.slice(i));
  // "Accord" can also be the subject of a sentence.
  return next !== stretch.outline && (isCitation(next, "signal") || (NAMES_A_SOURCE.test(next) && !/^(?:accord|contra)/i.test(stretch.outline)));
}

/** What shows that a stretch is meant as a citation, besides its form: a signal of its own, or what it stands next to. */
type Support = "signal" | "sentence" | undefined;
const supportFor = ({ outline, cites }: Stretch, afterSignal: string): Support =>
  afterSignal !== outline ? "signal" : cites ? "sentence" : undefined;

/**
 * Whether what is cited could be the start of a title with semicolons in it, which ends in a later stretch: "Lamp Order No. 5;
 * Oil Order No. 6; Final Rule, 34 Lamp Reg. 5". The less a citation shows where it was published, the more could follow.
 */
function canShareTitle(cited: string, rest: Stretch[]): boolean {
  // A title goes no further than the end of the sentence, or a signal in lowercase.
  const end = rest.findIndex((stretch) => stretch.follows === "sentence" || (/^\p{Ll}/u.test(stretch.outline) && withoutSignal(stretch) !== stretch.outline));
  const later = rest.slice(0, end < 0 ? undefined : end).map(withoutSignal);
  if (matches(PUBLISHED, cited)) return later.length > 0 && ENDS_TITLE.test(later[0]!);
  if (matches(NUMBERED, cited)) return !later.every(cannotEndTitle);
  return later.some((outline) => ENDS_TITLE.test(outline) || !isCitation(outline, "sentence"));
}

const withoutSignal = ({ outline }: Stretch) => outline.replace(FIRST_SIGNAL, "");

/** Explanatory text can lead up to a signal, as in "On lamps, see Lamp Act § 4". */
function afterSignals(outline: string): string {
  const lead = outline.replace(FIRST_SIGNAL, "");
  const last = [...lead.matchAll(LATER_SIGNAL)].at(-1);
  return last ? lead.slice(last.index + last[0].length) : lead;
}

const ALSO = "(?:\\s+(?:also|generally|especially|particularly|in\\s+particular|esp\\.?))?";
const EG = "(?:e\\.\\s?g\\.|eg|for\\s+example)";
const ENDS_SIGNAL = "(?![\\p{L}\\p{N}]),?\\s*";
const SEE = `(?:but\\s+)?(?:see|cf\\.?)${ALSO}`;
export const SIGNAL = `(?:(?:${SEE}|accord|contra|compare)(?:,?\\s*${EG})?|${EG})${ENDS_SIGNAL}`;
export const FIRST_SIGNAL = new RegExp(`^${SIGNAL}`, "iu");
/** A signal after other words. A capital there is part of a name, as in "The Lamp Accord". */
const LATER_SIGNAL = new RegExp(`(?<![\\p{L}\\p{N}.])(?:${SEE}(?:,?\\s*${EG})?|${EG})${ENDS_SIGNAL}`, "gu");
/** The end of a sentence before a signal. In some styles the signal isn't capitalized: "Lamp (n 3) 4. cf Wick (n 5)". */
const BEFORE_SIGNAL = new RegExp(`([.?!])["'”’)\\]]*\\s+(?=${SIGNAL})`, "giu");

function findStretches(text: string): Stretch[] {
  const { enclosed, unclosedFrom } = findEnclosed(text);
  // After a bracket or quotation mark that never closes, nothing is certain.
  const isOutside = (at: number) => at < unclosedFrom && !enclosed.some(({ start, end }) => start < at && at < end);

  const cuts = new Map<number, Stretch["follows"]>();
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
  let cites = false;
  const starts = [0, ...[...cuts.keys()].sort((a, b) => a - b)];
  return starts.map((start, i) => {
    const follows = cuts.get(start) ?? "sentence";
    const outline = outlineOf(text, { start, end: starts[i + 1] ?? text.length }, enclosed);
    const goesOn = follows === "semicolon";
    compares = (goesOn && compares) || /(?:^C|(?<!\p{L})c)ompare(?!\p{L})/u.test(outline);
    cites = (goesOn && cites) || afterSignals(outline) !== outline || isCitation(outline);
    return { start, follows, outline, cites, compares };
  });
}

const CLOSED_BY: Record<string, string> = { "(": ")", "[": "]", "{": "}", "«": "»" };
const QUOTES = [/["“”„]/g, /['‘’]/g];

/** Finds what is inside brackets and quotation marks. When it isn't clear where one closes, it takes the longer reading. */
function findEnclosed(text: string): { enclosed: Span[]; unclosedFrom: number } {
  const enclosed: Span[] = [];
  const unclosed: number[] = [];

  const open: { closing: string; start: number }[] = [];
  for (const { 0: character, index } of text.matchAll(/[()[\]{}«»]/g)) {
    if (CLOSED_BY[character]) open.push({ closing: CLOSED_BY[character], start: index });
    else if (open.at(-1)?.closing === character) enclosed.push({ start: open.pop()!.start, end: index + 1 });
    // One too many, as in "1) lamps", so an earlier one may not have closed what it seemed to.
    else enclosed.push({ start: 0, end: index + 1 });
  }
  unclosed.push(...open.map(({ start }) => start));

  const brackets = enclosed.slice();
  for (const marks of QUOTES) {
    let start: number | undefined;
    let end: number | undefined;
    let isEndCertain = false;
    for (const { 0: character, index } of text.matchAll(marks)) {
      // A missing closing quote in one explanatory parenthesis mustn't swallow the next citation.
      if (brackets.some(({ start, end }) => start < index && index < end)) continue;
      const next = text.slice(index + 1);
      const canOpen = character === "“" || character === "„" || (character !== "”" && /(?:^|[\s([“‘"'—–/])$/.test(text.slice(0, index)) && /^\S/.test(next));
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
 * What a stretch says outside its brackets, quotation marks and links. Those become markers for what they show: "<note>" for a
 * cross-reference such as "(n 3)", "<case number>", "<year>" for a date, "<published>" for a year with a publisher, court
 * or edition, "<title>" for quotation marks, "<link>", and "()" for any other brackets.
 */
function outlineOf(text: string, { start, end }: Span, enclosed: Span[]): string {
  let outline = "";
  let at = start;
  for (const span of [...enclosed].sort((a, b) => a.start - b.start)) {
    if (span.start < at || span.start >= end) continue;
    outline += text.slice(at, span.start) + markerFor(text.slice(span.start, span.end));
    at = span.end;
  }
  return (outline + text.slice(at, end)).replace(/<?https?:\/\/[^\s>]+>?/g, "<link>").trim();
}

function markerFor(enclosed: string): string {
  if (!/^[([]/.test(enclosed)) return "<title>";
  if (/^\(nn? \d/.test(enclosed)) return "<note>";
  if (/^\((?:App\.? )?[Nn]os?\.? \d/.test(enclosed)) return "<case number>";
  if (!/(?<!\d)(?:1[5-9]|20)\d\d(?!\d)/.test(enclosed)) return "()";
  if (/(?<!\p{L})(?:Press|Publish\p{Ll}+|edn?)\.?,?\s+\d{4}[)\]]$/u.test(enclosed)) return "<publisher>";
  return /\p{Lu}/u.test(enclosed.replace(MONTHS, "")) ? "<published>" : "<year>";
}

const MONTH = "(?<!\\p{L})(?:Jan|Feb|Mar|Apr|May|June?|July?|Aug|Sept?|Oct|Nov|Dec)(?:\\p{Ll}*|\\.)(?!\\p{L})";
const MONTHS = new RegExp(MONTH, "gu");
const NUMBER = "(?:\\p{Lu}?\\d|[IVXLC]+(?![\\p{L}\\p{N}]))";
const NAME = "(?:\\p{Lu}[\\p{L}\\d.'’]*|&|\\d[a-z]+\\.?)";
/** Up to eight names, one of them abbreviated. Without that, "1820 Lamp Rates 1821" would look like a reporter. */
const ABBREVIATED = `(?=(?:\\s+[\\p{L}&'’]+){0,7}\\s+(?:\\p{L}[\\p{L}\\d'’]*\\.|\\p{Lu}{2}))(?:\\s+${NAME}){1,8}`;
/** "34 Lamp Rep. 5" or "34 Lamp Rep. at 5", but not the date "5 Nov. 1802". */
const REPORTER = `(?<![\\p{L}\\p{N}.])\\d+(?!\\s+${MONTH})${ABBREVIATED}\\s+(?:at\\s+\\*?)?\\d[\\d,]*(?!\\d|\\.\\d)`;
/** "42 U.S.C. § 5" and other law that is cited by a number in front. */
const CODE =
  `\\d+(?:(?:\\s+${NAME}){1,8}\\s*(?:§+|\\s(?:pts?|chs?)\\.)\\s*\\d|\\s+(?:Cong\\.\\s+Rec|Fed\\.\\s+Reg|Stat)\\.\\s+\\p{Lu}?\\d)`;
const SHORT_FORM = "(?:<note>|(?<!\\p{L})(?:[Ii]d\\.|[Ii]bid|[Ss]upra|[Ii]nfra)(?!\\p{L}))";
const CASE = "(?:(?<!\\p{L})vs?\\.?\\s+\\p{Lu}|^In\\s+re\\s|^Ex\\s+parte\\s|^Matter\\s+of\\s)";
const ACT = "(?<!\\p{L})(?:Acts?|Code|Laws?|Stats?|Const|Constitution|Regs?|Regulations?|Rules?|Restatement|Ordinances?|Statutes?|Charter|Convention|Treaty|Directive|C|R)(?!\\p{L})";
const DIVISION = "(?:§+|¶+|(?<!\\p{L})(?:ss?|arts?|amends?|chs?|pts?|secs?|tit)\\.?\\s)";

/** The forms that name a law, a case or a document by its number. A title can hold these: "Oils Under Lamp Act § 5; Final Rule". */
const NUMBERED = [
  // A code section with a compound number and no section sign.
  "^[^,]*\\bCode\\s+\\d+\\.\\d+[-–]\\d+",
  // "42 U.S.C. § 5" or "Lamp Act, 42 U.S.C. § 5"
  `^(?:[^,]*${ACT}[^,]*,\\s+)?${CODE}`,
  // "Lamp Act § 5", "Lamp Act of 1802, ch. 4, § 5" or "U.S. Const. art. I"
  `^[^,]*${ACT}[^,]*(?:,\\s+${DIVISION}\\s*[\\p{L}\\d]+)*,?\\s*${DIVISION}\\s*${NUMBER}`,
  "(?:Fed|Ct)\\.\\s+R\\.\\s+(?:\\p{Lu}[\\p{L}.]*\\s+)*\\d",
  "(?:Pub\\.\\s+L|Rep|Doc|Res|Order)\\.?\\s+Nos?\\.\\s*\\d",
  `${CASE}.*\\sNos?\\.\\s*\\d`,
].map((form) => new RegExp(form, "u"));

/** The forms that show where a source was published, or which earlier one is meant. */
const PUBLISHED = [
  // "Lamp, supra note 3, at 5", "id. at 5" or "Lamp (n 3) 5"
  SHORT_FORM,
  // "Lamp v. Oil, 34 Lamp Rep. 5", "In re Lamp, 34 Lamp Rep. 5" or "Lamp v Oil (App no 12/34)"
  `${CASE}.*(?:${REPORTER}|<case number>)`,
  "ECLI:|(?<!\\p{L})[CT]-\\d+/\\d",
  // "Lamp, 34 Lamp Rep. at 5"
  `^[^,]+,\\s+\\d+${ABBREVIATED}\\s+at\\s+\\*?\\d`,
  // "Jane Doe, Lamps, 34 Lamp L. Rev. 5". Without an author it could be the rest of a title.
  `^(?!(?:An?|The)\\s)[^,]+,\\s.+,\\s+${REPORTER}`,
  // "Jane Doe, “Lamps” (1802) 34 Lamp LJ 5", or a web page
  `(?:^|,\\s+)<title>.*(?:${REPORTER}|<link>|<(?:year|published)>\\s+\\d+\\s+\\p{Lu}[^,]*\\s\\d)`,
  // "Jane Doe, Lamps (Lamp Press 1802)"
  ",.*<publisher>",
  ",.*<link>",
  "^(?:Interview|Letter|E-?mail|Memorandum|Memo|Brief|Transcript)\\s(?:from|to|with|of|for|by|in|on)\\s.*<(?:year|published)>",
  // "Jane Doe, Lamps, Lamp Post, May 2, 1802, at A1"
  ",.*,\\s+\\p{Lu}\\p{Ll}+\\.?\\s+\\d+,\\s+\\d{4},\\s+at\\s",
].map((form) => new RegExp(form, "u"));
/**
 * "Jane Doe, Lamps 4 (1802)". "Mill Town, Ohio 4 (1802)" looks the same, so it counts only once something else shows that
 * the sentence cites sources. Without a page, as in "Affirmed, Harbor Court (1805)", it needs a signal of its own.
 */
const DATED = new RegExp(`^(?!.*${CASE}).*,.*\\s\\d[\\d\\s,–-]*<(?:year|published)>`, "u");
const DATED_AFTER_SIGNAL = new RegExp(`^(?!.*${CASE}).*,.*<(?:year|published)>`, "u");

/** Enough to tell which source a sentence is about, whatever else it says. */
const NAMES_A_SOURCE = new RegExp(`${SHORT_FORM}|<link>|ECLI:|${REPORTER}|(?<![\\p{L}\\p{N}])${CODE}`, "u");
/** "Final Rule, 34 Lamp Reg. 5" or "Rehearing Denied, 34 Lamp Rep. 5" can be the end of a title, or more about a case. */
const ENDS_TITLE = new RegExp(`^(?!.*${CASE})[^,]+,\\s+(?:(?!\\d+${ABBREVIATED}\\s+at\\s)${REPORTER}|Nos?\\.\\s)`, "u");
/** A form that can't be the rest of a title: one that starts with a number, a short form or a case. */
const WITHOUT_TITLE = new RegExp(`^\\d|${SHORT_FORM}|${CASE}`, "u");
/** A number, then where it was published, as in "Oil Order No. 6, 84 Lamp Register 5". So the number can be in a title. */
const NUMBER_THEN_PUBLISHED = new RegExp(`${REPORTER}|[\\d>][^\\s,:]*[,:]\\s+(?!${CODE})(?:\\p{Lu}|\\d+\\s+\\p{Lu})|<link>`, "u");

/** How a citation can start: a name, a title in quotation marks, "id.", a code, or a treatise, as in "2 Doe, Lamps § 5". */
const STARTS_CITATION = new RegExp(`^(?:\\p{Ll}?\\p{Lu}|<title>|${SHORT_FORM}|${CODE}|\\d+\\s+\\p{Lu}[^\\d,;]*,\\s+\\p{Lu})`, "u");
/** Something about the source before it: another part of it, an opinion, its later history, or the rest of its title. */
const GOES_ON = new RegExp(
  "^(?:(?:Articles?|Arts?|(?:Sub)?[Ss]ections?|Secs?|(?:Sub)?[Pp]arts?|Pts?|(?:Sub)?[Cc]hapters?|(?:Subc|C)hs?|(?:Sub)?[Tt]itles?|Tits?|" +
    "Divisions?|Schedules?|Scheds?|Schs?|Annex(?:es)?|Appendix|Apps?|Exhibits?|Exs?|Tables?|Figures?|Figs?|Recitals?|Rules?|Regs?|" +
    "Clauses?|Cls?|(?:Sub)?[Pp]aragraphs?|Paras?|Amendments?|Amends?|Volumes?|Vols?|Books?|Nos?|Protocols?|Pages?|Illustrations?|Illus|" +
    `Provisos?|Preamble|Pmbl)\\.?\\s+(?:${NUMBER}|[(<]|\\p{Lu}(?![\\p{L}\\p{N}]))|` +
    "(?:\\p{Lu}[\\p{Ll}'’]+\\s+)?(?:Notes?|Comments?|Cmts?)\\.?\\s+(?:[\\d(<¶]|\\p{Lu}(?!\\p{L}))|" +
    "[^,]+,\\s+(?:C\\.\\s?)?JJ?\\.|(?:Cert|Aff['’]d|Rev['’]d|Vacated|Remanded|Overruled|Affirmed|Reversed|Rehearing|Reh['’]g|" +
    "Appeal|Modified|Superseded|Amended|Repealed|Codified|Reprinted|Translated|Its|Their|His|Her|Or|And|But|Why|How|What|When|Where|Whether|Who)(?!\\p{L}))",
  "u",
);

const setOf = (words: string) => new Set(words.split(/\s+/));
/** The words in lowercase that names, titles and citations use. Any other word can mean that the text says something. */
const CITATION_WORDS = setOf(
  "a an the of and or in on for to at by with from as into under over between against upon about within without through toward towards " +
    "v vs et al ed eds edn rev supp vol vols no nos n nn note notes p pp para paras art arts s ss sec secs ch chs cl cls pt pts r rr reg regs " +
    "sch app amend amends const cong sess tit subd fig figs tbl pmbl cmt cmts ex rel re parte per se nom sub cert denied granted aff'd rev'd aff'g rev'g " +
    "vacated remanded supra infra id ibid passim contrario mem accessed last visited available accompanying text author forthcoming unpublished online trans tr " +
    "on grounds other overruled slip op dissenting concurring opinion opinions judgment de la le les du des der den van von und di da del do el y e et",
);

const matches = (forms: RegExp[], outline: string) => forms.some((form) => form.test(outline));
/** Whether this is certainly a citation of its own, and not where a title from before it ends. */
const cannotEndTitle = (outline: string) =>
  isCitation(outline) && (WITHOUT_TITLE.test(outline) || (matches(NUMBERED, outline) && !NUMBER_THEN_PUBLISHED.test(outline)));

/** Whether this is a complete citation and nothing else, except in brackets. */
function isCitation(outline: string, support?: Support): boolean {
  if (!STARTS_CITATION.test(outline) || GOES_ON.test(outline)) return false;
  const dated = support && (support === "signal" ? DATED_AFTER_SIGNAL : DATED).test(outline);
  if (!dated && !matches([...NUMBERED, ...PUBLISHED], outline)) return false;
  const words = outline.replace(/<[\p{Ll} ]+>/gu, "").match(/(?<![\p{L}\p{M}\p{N}.'’-])\p{Ll}[\p{L}\p{M}'’]*/gu) ?? [];
  return words.every((word) => CITATION_WORDS.has(word.replaceAll("’", "'")) || /^\p{Ll}\p{Lu}/u.test(word));
}
