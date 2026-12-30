import type { Footnote } from "./draft-reader";
import { slice, type FormattedText } from "./formatted-text";
import { COMMON_WORDS, numberless, withoutExplanation } from "./likeness";
import { POINTS_BACK } from "./matcher";
import { fullCitation, isSame, type Meaning, type Meanings } from "./meaning";
import { hasPlaceholder } from "./placeholders";
import { canStartAt, citesItself, FIRST_SIGNAL, splitAtSemicolons } from "./sources";

export interface SourceMatches {
  /** What the BTL cites now, in order. Put back together, they are the BTL. */
  sources: MatchedSource[];
  /** The places of the old sources that this BTL certainly doesn't cite any more. */
  removed: Set<number>;
  /** For an old "Id." or "Doe, supra note 1", by its place: the full citation that it meant. */
  meant: Map<number, string>;
}

export interface MatchedSource extends FormattedText {
  /** The place of the same source in the previous round. Without it, the source is new, or it isn't certain which one it was. */
  previous?: number;
  /** Whether its words changed, other than the numbers of the notes it refers to. Its proof can be of another page, for example. */
  isEdited?: boolean;
}

/** One footnote of a round, with what it takes to work out what its sources mean. */
export interface Cited {
  footnotes: Footnote[];
  meanings: Meanings;
  place: number;
  sources: FormattedText[];
}

/** A text between two semicolons of a BTL, which is nearly always one citation. */
interface Unit {
  text: string;
  /** Where it starts in the BTL. */
  start: number;
  /** The place of the source it is in. */
  source: number;
  meaning: Meaning;
  /** What it cites, if that is certain. */
  work?: Work;
}

/** What tells one work from another. */
interface Work {
  /** Its words, without explanations, and without a page that is certainly one. */
  words: string;
  /** What comes before its first comma, such as the parties of a case or the author. */
  name: string;
  /** For a case or an article that is cited in the usual way: "12 f3d 45", and the words between its name and that. */
  published?: { at: string; title: string };
}

/** Words in the names of many cases, which don't tell one from another. */
const COMMON_NAMES = new Set(
  "in re ex parte rel matter estate united states state people commonwealth commissioner secretary board department dept bureau city county town co corp corporation inc llc ltd company et al jr sr".split(" "),
);
const lettersOf = (text: string): string[] => text.toLowerCase().match(/\p{L}{2,}/gu) ?? [];

/** "12 F.3d 45", "58 Lamp Reg. 51,735" or "12 F.3d at 47". Groups: the volume, the reporter, "at" and the page. */
const PUBLISHED =
  /(?<![\p{L}\p{N}.])(\d+)\s+((?:(?:\p{Lu}[\p{L}\d.'’]*|&|\d+[a-z]+\.?)\s+){1,8}?)(at\s+)?(\d{1,3}(?:,\d{3})+|\d+|#)(?![\p{L}\p{N}])/gu;
/** In "No. 12 Civ. 345", the numbers are those of a court's file. It can have many papers and orders. */
const FILE_NUMBER = /(?<!\p{L})nos?\.?\s*$/iu;
const COURT_FILE = /^(?:civ|cv|crim|cr|misc|mc|adv|bankr|bk|ch|civil|criminal)\.?\s+(?:action\s+)?(?:nos?\.?\s+)?$/iu;

interface Published {
  volume: string;
  page?: string;
  at: number;
  end: number;
}

function allPublished(citation: string): Published[] {
  return [...citation.matchAll(PUBLISHED)].flatMap((match) => {
    const [whole, volume, reporter = "", isPinpoint, page] = match;
    // "5 Nov. 1802" is a date.
    const isReporter = /\.|^\p{Lu}{2}/u.test(reporter) && !/^(?:Jan|Feb|Mar|Apr|May|June?|July?|Aug|Sept?|Oct|Nov|Dec)\.?\s+$/.test(reporter);
    if (!isReporter || FILE_NUMBER.test(citation.slice(0, match.index)) || COURT_FILE.test(reporter)) return [];
    const name = `${volume} ${reporter.toLowerCase().replace(/[^\p{L}\p{N}]/gu, "")}`;
    return [{ volume: name, page: isPinpoint || page === "#" ? undefined : page, at: match.index, end: match.index + whole.length }];
  });
}
const readPublished = (citation: string): Published | undefined => allPublished(citation)[0];

/** What a paper in a case is called. The brief and the reply in one case are cited with the same page of a reporter. */
const PAPER =
  /(?<!\p{L})(?:briefs?|petitions?|transcripts?|tr|motions?|memorand(?:um|a)|complaints?|answers?|reply|replies|orders?|opinions?|op|slip|appendix|app|records?|affidavits?|declarations?|testimony|arguments?|exhibits?|depositions?|dep|indictments?|pleadings?|stipulations?|hearings?|judgments?|decrees?|amic(?:us|i))(?!\p{L})/iu;
const VERSUS = /(?<!\p{L})vs?\.\s/iu;
const nameOf = (citation: string) => citation.split(",")[0]!.trim();
/** After its first page, a case or an article has only the pages cited and the court or year. Anything more can be another source. */
const AFTER_PUBLISHED = /^(?:,\s+(?:at\s+)?\*?(?:#|\d[\d,]*(?:[–-]\d+)?)(?:\s+(?:&|and)\s+(?:#|\d+))?(?:\s+nn?\.\s*\d+)?)*(?:\s+\([^()]*(?:1[5-9]|20)\d\d\))?$/u;
/** Before it, a number can tell which section or file is meant, and a small letter after a comma can start another source. */
const NOT_ONLY_A_NAME = /[\d#§¶()]|,\s+\p{Ll}|\p{Ll}{4,}\.\s/u;

function readWork(citation: string): Work["published"] {
  const published = readPublished(citation);
  if (!published?.page || !AFTER_PUBLISHED.test(citation.slice(published.end)) || CODE.test(citation)) return undefined;
  const before = citation.slice(0, published.at);
  if (NOT_ONLY_A_NAME.test(before) || PAPER.test(VERSUS.test(before) || /^in\s+re\s/i.test(before) ? before : nameOf(before))) return undefined;
  return { at: `${published.volume} ${published.page}`, title: before.slice(nameOf(before).length).replace(/^[,\s]+|[,\s]+$/g, "").toLowerCase() };
}

/** In a code, the numbers are sections. */
const CODE = /(?<!\p{L})(?:U\.?\s?S\.?\s?C|C\.?\s?F\.?\s?R|Code|Stat\.\s+Ann|Gen\.\s+(?:Stat|Laws)|Rev\.\s+Stat)(?!\p{L})/u;
/** After one of these, a number tells which rule or report is meant: "Lamp Report 5 (1801)" isn't "Lamp Report 6 (1801)". */
const NUMBERED_BY =
  /(?:^|[\s.])(?:nos?|numbers?|vols?|volumes?|parts?|pts?|books?|bks?|chs?|chapters?|titles?|tits?|arts?|articles?|secs?|sections?|rules?|regs?|regulations?|orders?|reports?|reps?|acts?|laws?|bills?|cases?|dockets?|opinions?|ops?|circulars?|bulletins?|releases?|notices?|letters?|memos?|memorand(?:um|a)|directives?|resolutions?|res|docs?|documents?|exhibits?|exs?|appendix|apps?|tables?|figs?|figures?|forms?|series|ser|phases?|stages?|issues?|papers?|stud(?:y|ies)|tracts?|treat(?:y|ies)|decisions?|decs?|advisory|standards?|propos(?:al|ition)s?|annex(?:es)?|amendments?|schedules?|protocols?|measures?|questions?|clauses?|paragraphs?|items?|counts?|claims?|charts?|maps?|plates?|attachments?|versions?|editions?|drafts?|sessions?|congress|districts?|episodes?|lectures?|declarations?|conventions?|comments?|briefs?|briefings?|statements?|rulings?|proclamations?|participants?|interviews?|boxe?s?|folders?|§+|¶+)\.?$/iu;
/** The page of a book: "Jane Doe, Lamps 5 (1801)" or "Doe, Lamps 5, 7–9 (2d ed. 1801)". */
const BOOK_PAGE = /^(.*[\p{L}\p{N}.,”"’')])\s(\d{1,4}(?:[–-]\d+)?(?:,\s\d+(?:[–-]\d+)?)*)(\s\(([^()]*)(?:1[5-9]|20)\d\d\))$/u;

/** Words that are in the names of bodies, places and documents. A name with one isn't certainly a person's. */
const NOT_A_PERSON = new Set(
  (
    "academy accord act acts administration affairs agency agreement alliance american amnesty archive archives article assembly association authority bank bar board british bulletin bureau cabinet canadian " +
    "center centre chamber charter church circular city clinic coalition code college comment commerce commission committee community company conference congress constitution convention corp corporation council county " +
    "court covenant daily declaration defense department district draft east economic education encyclopedia energy environmental europe european executive federal federation fire forum foundation french fund gazette " +
    "general german global government great group guide handbook health herald high house human inc india institute institution international interview japan journal justice kingdom labor labour law league legal letter " +
    "library london magazine manual memorandum mercantile ministry minutes model museum national nations network new news north office organization palace paris parish parliament party police policy post press project " +
    "protocol public records reform register registry report republic research restatement review rights river royal rules saint school secretary security senate service social society south staff state states statement " +
    "study supreme survey task tax testimony the times town trade treasury treaty tribune trust uniform union united universal university village washington west white women workers world york"
  ).split(" "),
);
/** Whether a name is written like a person's: "Jane Doe", "J. Doe & Carl A. Moss". */
function isPerson(name: string): boolean {
  const words = name.replace(/,?\s+et\s+al\.?$/i, "").split(/\s+/).filter((word) => !/^(?:&|and|de|del|der|di|du|la|le|van|von)$/.test(word));
  return words.length > 1 && words.length < 9 && words.every((word) => /^\p{Lu}[\p{L}.'’-]*$/u.test(word) && !NOT_A_PERSON.has(word.toLowerCase().replace(/\.$/, "")));
}

/**
 * A citation without the page of a book. Only a person's book or one with an edition has a number that is certainly a page. Anything
 * else can be one of a series, such as "Lamp Comment 12 (1999)", and then another number is another source.
 */
function withoutBookPage(citation: string): string {
  const [, before = "", page = "", end = "", publisher = ""] = BOOK_PAGE.exec(citation) ?? [];
  const isBook = (isPerson(nameOf(before)) && before.includes(",")) || /(?<!\p{L})(?:eds?|edn|trans)\.\s/u.test(publisher);
  if (!isBook || NUMBERED_BY.test(before.replace(/,$/, "")) || /^(?:1[5-9]|20)\d\d$/.test(page) || /§|¶|\)|\sat$/u.test(before) || VERSUS.test(before) || readPublished(citation)) return citation;
  return `${before} #${end}`;
}

const toWork = (citation: string): Work => {
  const own = withoutExplanation(citation);
  return { words: withoutBookPage(own).toLowerCase().replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/\s+/g, " "), name: nameOf(own), published: readWork(own) };
};

const isWithin = (some: string[], others: string[]) => some.length > 0 && some.every((one) => others.includes(one));
const isEitherWithin = (some: string[], others: string[]) => isWithin(some, others) || isWithin(others, some);
/** The words of a name, for each side of a case. */
const sidesOf = (name: string) => name.split(VERSUS).map((side) => lettersOf(side).filter((word) => !COMMON_WORDS.has(word) && !["et", "al", "inc", "co", "corp", "llc", "ltd"].includes(word)));
const tellingNames = (name: string) => sidesOf(name).flat().filter((word) => !COMMON_NAMES.has(word));

/** Whether two names can be a longer and a shorter one of the same case or author. Several cases can start on one page. */
function isSameName(a: string, b: string): boolean {
  const [some, others] = [sidesOf(a), sidesOf(b)];
  if (some.length === others.length) return some.every((side, i) => isEitherWithin(side, others[i]!));
  const [short, sides] = some.length < others.length ? [some, others] : [others, some];
  return short.length === 1 && short[0]!.some((word) => !COMMON_NAMES.has(word)) && sides.some((side) => isWithin(short[0]!, side));
}

/** The same words, or the same first page in the same volume with a name and a title that agree. */
const isSameWork = (a: Work | undefined, b: Work | undefined) =>
  a !== undefined &&
  b !== undefined &&
  (a.words === b.words ||
    (a.published !== undefined && a.published.at === b.published?.at && isSameName(a.name, b.name) && (a.published.title === b.published.title || !a.published.title || !b.published.title)));

const cleaned = (text: string) => text.trim().replace(FIRST_SIGNAL, "").replace(/[.;\s]+$/, "");

/** Whether a case is cited as "Smith, 12 F.3d at 47". */
const isShortCase = (citation: string) => {
  const published = readPublished(citation);
  return published !== undefined && !published.page && /\sat\s+[\d#][\d,]*$/.test(citation.slice(published.at, published.end));
};

/** Finds the full citation of such a case, if only one in the round fits. */
function findCase(citation: string, footnotes: Footnote[]): Work | undefined {
  const { volume } = readPublished(citation)!;
  const names = tellingNames(nameOf(citation));
  const found = footnotes.flatMap(({ btl }) => splitAtSemicolons(btl)).flatMap((text) => {
    const pages = allPublished(text).filter((one) => one.page && one.volume === volume);
    return pages.length > 0 && isWithin(names, lettersOf(text)) ? [{ pages, work: toWork(cleaned(text)) }] : [];
  });
  const isOne = new Set(found.flatMap(({ pages }) => pages.map(({ page }) => page))).size === 1;
  return isOne ? found.find(({ work }) => work.published && isWithin(names, tellingNames(work.name)))?.work : undefined;
}

/** Whether a number that looks like a page can be a section, or part of a title such as "Lamps at 50 (2014)". */
const mayNotBePage = (text: string) => CODE.test(text) || /[^,\s]\s+at\s+\d+\s+\([^()]*\d{4}\)/.test(text);

function workOf(meaning: Meaning, footnotes: Footnote[]): Work | undefined {
  const found = fullCitation(meaning);
  const citation = found && mayNotBePage(found.written) ? found.written : found?.words;
  if (citation === undefined || POINTS_BACK.test(citation) || hasPlaceholder(citation)) return undefined;
  return isShortCase(citation) ? findCase(citation, footnotes) : toWork(citation);
}

/** The words that say what a source is about. The name of a reporter doesn't. */
function tellingWords(citation: string): string[] {
  const words = withoutExplanation(citation);
  const published = readPublished(words);
  const own = published ? words.slice(0, published.at) + words.slice(published.end) : words;
  return lettersOf(own).filter((word) => word.length > 2 && !COMMON_WORDS.has(word) && !COMMON_NAMES.has(word));
}

const yearOf = (citation: string) => /\([^()]*?((?:1[5-9]|20)\d\d)\)/.exec(citation)?.[1];
const isCaseOrAuthored = ({ name, words }: Work) => !/§|¶/.test(words) && (VERSUS.test(name) || (isPerson(name) && words.length > name.length));

/**
 * Whether two full citations can't be of one source. Only a case with two parties, or what a person wrote, has a name that every
 * citation of it shares. A law or a treaty can be cited by its name, its short name, or its place in any of several series.
 */
function areOthers(a: Work, b: Work): boolean {
  if (![a, b].every((one) => isCaseOrAuthored(one) && (one.published || yearOf(one.words)))) return false;
  if (tellingWords(a.words).some((word) => tellingWords(b.words).includes(word))) return false;
  return a.published !== undefined && b.published !== undefined ? a.published.at !== b.published.at : yearOf(a.words) !== yearOf(b.words);
}

/** The same for two texts alone, when nothing shows what an "Id." in them means. */
export function mayCiteSame(before: string, now: string): boolean {
  const [some, others] = [before, now].map((text) => splitAtSemicolons(text).map(cleaned));
  return some!.some((one) => others!.some((other) => ![one, other].every((text) => citesItself(text) && !/(?<!\p{L})(?:id|ibid|supra|infra|notes?|nn?)(?!\p{L})/iu.test(text)) || !areOthers(toWork(one), toWork(other))));
}

/** Whether a source can be in what was added to another one, such as "(quoting Moss, Wax 7)". */
export function mayHaveAdded(source: string, before: string, now: string): boolean {
  const earlier = lettersOf(before);
  const added = lettersOf(now).filter((word) => !earlier.includes(word));
  return tellingWords(source).some((word) => added.includes(word));
}

const plain = (text: string) => text.trim().replace(/[.;\s]+$/, "").replace(/\s+/g, " ").toLowerCase();
const withoutSignal = (text: string) => plain(cleaned(text));

/** Whether nothing can show what a text refers to. Then the same words can mean another source. */
const isUnclear = ({ text, meaning }: Unit) => hasPlaceholder(text) || POINTS_BACK.test(text.trim()) || meaning.isUnclear === true;

/** Whether the same words of a case in its short form lead to the same case. The page can't show that. */
const isSameShortCase = (before: Unit, now: Unit) => !isShortCase(cleaned(now.text)) || (before.work === undefined && now.work === undefined) || isSameWork(before.work, now.work);

/** Ways for two units to cite the same source, the surest first. The last one is for another form, such as "Id." for a full citation. */
const SAME: ((before: Unit, now: Unit) => boolean)[] = [
  (before, now) => plain(before.text) === plain(now.text) && isSame(before.meaning, now.meaning) && isSameShortCase(before, now),
  (before, now) => withoutSignal(numberless(before.text)) === withoutSignal(numberless(now.text)) && isSame(before.meaning, now.meaning) && isSameShortCase(before, now),
  // With another page, "Doe, supra note 1" can mean the other one of two works by Doe in that note, and "Smith, 12 F.3d at 5" another case.
  (before, now) =>
    before.meaning.words === now.meaning.words &&
    isSame(before.meaning, now.meaning) &&
    !mayNotBePage(now.text) &&
    ((!isReference(now) && !isShortCase(cleaned(now.text))) || isSameWork(before.work, now.work)),
  (before, now) => hasSameForm(before, now) && isSameWork(before.work, now.work),
  (before, now) => !hasSameForm(before, now) && isSameWork(before.work, now.work),
];
const isReference = ({ meaning }: Unit) => meaning.earlier.length + meaning.notes.length > 0;
const hasSameForm = (before: Unit, now: Unit) => isReference(before) === isReference(now) && (!isReference(now) || before.meaning.words === now.meaning.words);

function unitsOf({ footnotes, meanings, place, sources }: Cited): Unit[] {
  let start = 0;
  const units = sources.flatMap(({ text: whole }, source) =>
    splitAtSemicolons(whole).map((text) => {
      const unit = { text, start, source };
      start += text.length;
      return unit;
    }),
  );
  const cited = meanings.ofParts(place, units.map(({ text }) => text));
  return units.map((unit, i) => {
    const read = { ...unit, meaning: cited[i]! };
    return { ...read, work: isUnclear(read) ? undefined : workOf(read.meaning, footnotes) };
  });
}

/** Pairs the units that cite the same source, by their places. When a unit could be any of several, it has no pair. */
function pairUnits(before: Unit[], now: Unit[]): Map<number, { was: number; isEdited: boolean }> {
  const pairs = new Map<number, { was: number; isEdited: boolean }>();
  const used = new Set<number>();
  SAME.forEach((isPair, level) => {
    const isLast = level === SAME.length - 1;
    const partners = (one: Unit, others: Unit[], isFree: (i: number) => boolean, test: (one: Unit, other: Unit) => boolean) =>
      others.flatMap((other, i) => (!isUnclear(one) && !isUnclear(other) && isFree(i) && test(one, other) ? [i] : []));
    // A unit of the same form that already has a pair still makes the others uncertain: two pages of one book, and then two others.
    const wasOf = now.map((unit) => partners(unit, before, (b) => !isLast || !used.has(b), (n, b) => isPair(b, n)));
    const isOf = before.map((unit) => partners(unit, now, (n) => !isLast || !pairs.has(n), isPair));
    now.forEach((unit, n) => {
      if (pairs.has(n)) return;
      const was = wasOf[n]!;
      const same = was.length > 0 ? isOf[was[0]!]! : [];
      // Exactly the same citations stay in their order, if there are as many as before.
      const isCertain = level === 0 ? was.length === same.length && was.every((b) => isOf[b]!.join() === same.join()) : was.length === 1 && same.length === 1;
      const b = was[same.indexOf(n)];
      if (!isCertain || b === undefined || used.has(b)) return;
      pairs.set(n, { was: b, isEdited: plain(numberless(before[b]!.text)) !== plain(numberless(unit.text)) || (level > 1 && !/\sat\s/.test(unit.text)) });
      used.add(b);
    });
  });
  return pairs;
}

/**
 * Finds the sources that a footnote still cites. A wrong match puts proof beside the wrong citation, which is worse than leaving it for
 * someone to place. So how alike two citations are, or where they stand, proves nothing. Only the same words, or the same work, do.
 *
 * A source can be several citations that couldn't be told apart. It is matched only if all of them are still together, or if the new
 * BTL can be divided where the old one was.
 */
export function matchSources(old: Cited, current: Cited): SourceMatches {
  const [before, now] = [unitsOf(old), unitsOf(current)];
  const pairs = pairUnits(before, now);
  const btl = current.sources.map(({ text }) => text).join("");
  const whole = joined(current.sources);
  const sources: MatchedSource[] = [];
  const matched = new Set<number>();

  current.sources.forEach((source, at) => {
    const units = now.flatMap((unit, n) => (unit.source === at ? [{ ...unit, n, end: unit.start + unit.text.length }] : []));
    const ownerOf = (n: number) => (pairs.has(n) ? before[pairs.get(n)!.was]!.source : undefined);
    const isAllHere = (owner: number) => before.every((unit, b) => unit.source !== owner || units.some(({ n }) => pairs.get(n)?.was === b));
    const owned = units.map((unit) => {
      const owner = ownerOf(unit.n);
      return { ...unit, owner: owner !== undefined && isAllHere(owner) ? owner : undefined };
    });
    const runs: (typeof owned)[] = [];
    for (const unit of owned) if (runs.length > 0 && runs.at(-1)![0]!.owner === unit.owner) runs.at(-1)!.push(unit);
    else runs.push([unit]);
    const owners = runs.flatMap(([unit]) => (unit!.owner === undefined ? [] : [unit!.owner]));
    // Two old sources next to each other show where the first one ends. Beside anything else, the text has to show it.
    const canDivide = runs.slice(1).every(([unit], i) => (unit!.owner !== undefined && runs[i]![0]!.owner !== undefined) || canStartAt(btl, unit!.start));
    const add = (some: typeof owned, previous: number | undefined) => {
      const [from, to] = [some[0]!.start, some.at(-1)!.end];
      const isEdited = some.some(({ n }) => !pairs.has(n) || pairs.get(n)!.isEdited);
      sources.push({ ...slice(whole, from, to), ...(previous !== undefined && { previous, isEdited }) });
      if (previous !== undefined) matched.add(previous);
    };
    if (canDivide && new Set(owners).size === owners.length) for (const run of runs) add(run, run[0]!.owner);
    // Something was added between citations that one row had. All that the row had is still for what it cites. When the row still starts
    // and ends the same, a semicolon in a title can't have joined something else to it.
    else add(owned, new Set(owners).size === 1 && (canDivide || (runs[0]![0]!.owner !== undefined && runs.at(-1)![0]!.owner !== undefined)) ? owners[0] : undefined);
  });

  const removed = new Set(old.sources.flatMap((_, i) => (!matched.has(i) && isRemoved(before.filter(({ source }) => source === i), before, now, pairs) ? [i] : [])));
  const meant = before.flatMap((unit, _, all): [number, string][] => {
    const citation = isReference(unit) && all.filter(({ source }) => source === unit.source).length === 1 ? fullCitation(unit.meaning)?.written : undefined;
    return citation ? [[unit.source, citation]] : [];
  });
  return { sources, removed, meant: new Map(meant) };
}

/** Whether nothing in the new BTL can be any of these. */
function isRemoved(units: Unit[], before: Unit[], now: Unit[], pairs: Map<number, { was: number; isEdited: boolean }>): boolean {
  return units.every(({ work, text, ...unit }) =>
    now.every((other, n) => {
      if (!work || SAME.some((isPair) => isPair({ ...unit, work, text }, other))) return false;
      const pair = pairs.get(n);
      // An "Id." that can't be followed can be this source, wherever it was before.
      if (isReference(other) && !other.work) return false;
      if (pair && !pair.isEdited) return true;
      // An "Id." can lead somewhere else only because the author forgot to change it.
      if (!pair) return !isReference(other) && other.work !== undefined && areOthers(work, other.work);
      return !mayHaveAdded(work.words, before[pair.was]!.text, other.text);
    }),
  );
}

function joined(sources: FormattedText[]): FormattedText {
  let start = 0;
  const formats = sources.flatMap((source) => {
    const at = start;
    start += source.text.length;
    return source.formats.map((span) => ({ ...span, start: span.start + at, end: span.end + at }));
  });
  return { text: sources.map(({ text }) => text).join(""), formats };
}
