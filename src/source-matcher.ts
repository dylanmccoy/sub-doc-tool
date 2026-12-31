import type { Footnote } from "./draft-reader";
import { slice, type FormattedText } from "./formatted-text";
import { COMMON_WORDS, numberless, withoutExplanation, withoutPages } from "./likeness";
import { POINTS_BACK } from "./matcher";
import { fullCitation, isSame, type Meaning, type Meanings } from "./meaning";
import { hasPlaceholder } from "./placeholders";
import { canStartAt, citesItself, FIRST_SIGNAL, PREVIOUS_SOURCE, splitAtSemicolons } from "./sources";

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
  /** For "Smith at 47": the full citations with that name. */
  named?: string;
}

/** What tells one work from another. */
interface Work {
  /** The citation as the draft has it. */
  written: string;
  /** Its words, and the same without the explanations at its end. */
  words: string;
  unexplained: string;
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

/** What shows that a name between two numbers is one of a reporter or journal, so that the second one is a page. In "5 Lamp Rules 12" it is a rule. */
const REPORTER_NAME =
  /(?<!\p{L})(?:Revs?|J|L\.?\s?J|Q|Journal|Review|Probs|Persp|Mag)(?!\p{L})|(?<!\p{L})(?:Rep|Reports|Rptr|Reg|Register|F|P|A|So|Supp|App|S\.\s?Ct|[NS]\.\s?[EW]|N\.\s?Y\.\s?S|U\.\s?S|L\.\s?Ed|WL|LEXIS|[LU]\.\s?N\.\s?T\.\s?S|I\.\s?L\.\s?M)\.?$|\s?\d(?:d|th|st|nd|rd)\.?$|^Stat\.$/u;
/** Finds "5 Lamp Rules 12, 14": a name between a number and others, where nothing shows that those are pages. */
const unknownSeries = (text: string) => Array.from(text.matchAll(/(?<![\p{L}\p{N}.])\d+\s((?:(?:[\p{Lu}&]|\d+\p{Ll})[^\s,;()§]*\s)+)\d+(?:[–-]\d+)?,\s\d/gu)).filter((one) => !isReporter(one[1]!, text.slice(0, one.index)) && !OTHER_JOURNALS.test(one[1]!.trim()));
/** Names that don't look like one of a journal. */
const OTHER_JOURNALS = /^(?:Foreign Aff\.|Bus\. Law\.|Const\. Comment\.|Judicature|Lab\. Law\.|Antitrust Bull\.|Cong\. Rec\.)$/;
/** Behind the name of a case, any name between two numbers is one of a reporter. */
const isReporter = (name: string, before: string) => REPORTER_NAME.test(name.trim()) || (!COURT_FILE.test(name) && /(?:(?<!\p{L})vs?\.|(?<!\p{L})in\s+re)\s[^\d;()§¶]*,\s+$/iu.test(before));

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
    const isName = /\.|^\p{Lu}{2}/u.test(reporter) && !/^(?:Jan|Feb|Mar|Apr|May|June?|July?|Aug|Sept?|Oct|Nov|Dec)\.?\s+$/.test(reporter);
    if (!isName || !(isPinpoint || isReporter(reporter, citation.slice(0, match.index))) || FILE_NUMBER.test(citation.slice(0, match.index)) || COURT_FILE.test(reporter)) return [];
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

/** In a code, the numbers are sections. In "The Lamp Code in Oil, 5 Inv. L. Rev. 4", a comma shows that the number isn't one of the code. */
const CODE = /(?<!\p{L})(?:U\.?\s?S\.?\s?C|C\.?\s?F\.?\s?R|Code|Stat\.\s+Ann|Gen\.\s+(?:Stat|Laws)|Rev\.\s+Stat|(?:\p{Lu}\.\s?)+S\.\s?A\.?|(?:\p{Lu}\.\s?)+R\.\s?S|A\.\s?R\.\s?S|O\.\s?C\.\s?G\.\s?A|P\.\s?S|Gen\.\s+L|R\.\s+(?:Civ|Crim|App|Evid|Bankr)|Treas\.\s+Reg)(?!\p{L})[^,;]*?[\d§¶]/u;
/** "Doe, Lamps, p. 88" says that it is a page. */
const NAMED_PAGE = /(?<=(?<!\p{L})pp?\.\s)\d+(?:[–-]\d+)?/gu;
/** Other places where only a page can be, if nothing else in the citation makes that uncertain. The rest of the tool doesn't know them. */
const OTHER_PAGES = [
  // "Jane Doe, Lamps, N.Y. Times, May 2, 1999, at A1". Without the author and title, another page can have another article.
  /(?<=^[^,]+,\s[^,]+,\s[^,]+,\s(?:Jan|Feb|Mar|Apr|May|June?|July?|Aug|Sept?|Oct|Nov|Dec)\.?\s\d{1,2},\s(?:1[5-9]|20)\d\d,\sat\s)\p{Lu}\d+(?=$|\s\()/gu,
  // "Jane Doe, Lamps, in Oils 40, 47 (Ruth Roe ed., 1999)".
  /(?<=^[^,]+,\s[^,]+,\sin\s(?!.*(?<!\p{L})(?:Rules?|Reg\p{L}*|Acts?|Laws?|Nos?)(?!\p{L}))[^,;()\d§¶]+\s\d+,\s)\d+(?:[–-]\d+)?(?=\s\([^()]*(?<!\p{L})eds?\.,[^()]*\d{4}\)$)/gu,
  // "5 Inv. L. Rev. 40, 47 & n.3".
  /(?<=(?<![\p{L}\p{N}.])\d+\s(?:(?:[\p{Lu}&]|\d+\p{Ll})[^\s,;()§]*\s)+\d+,\s)\d+(?:[–-]\d+)?(?=\s&\snn?\.\s?\d)/gu,
];

const toWork = (citation: string): Work => {
  const own = withoutExplanation(citation);
  const pages = mayNotBePage(citation) ? [NAMED_PAGE] : [NAMED_PAGE, ...OTHER_PAGES];
  const same = (text: string) => pages.reduce((left, page) => left.replace(page, "#"), text).toLowerCase().replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/\s+/g, " ");
  return { written: citation, words: same(citation), unexplained: same(own), name: nameOf(own), published: readWork(own) };
};

/** Whether two citations differ only in numbers that could be pages. That proves neither that they are one source nor that they are two. */
const isSameButNumbers = (a: Work, b: Work) => {
  const [some, others] = [a, b].map(({ unexplained }) => unexplained.replace(/(?<![§¶][\s\d.–-]*)\d+/g, "#"));
  return some === others;
};

const isWithin = (some: string[], others: string[]) => some.length > 0 && some.every((one) => others.includes(one));
const isEitherWithin = (some: string[], others: string[]) => isWithin(some, others) || isWithin(others, some);
/** The words of a name, for each side of a case. */
const sidesOf = (name: string) => name.split(VERSUS).map((side) => lettersOf(side).filter((word) => !COMMON_WORDS.has(word) && !["et", "al", "inc", "co", "corp", "llc", "ltd"].includes(word)));
const tellingNames = (name: string) => sidesOf(name).flat().filter((word) => !COMMON_NAMES.has(word));

/** Whether two names can be a longer and a shorter one of the same case or author. Several cases can start on one page. */
function isSameName(a: string, b: string): boolean {
  const [some, others] = [sidesOf(a), sidesOf(b)];
  return some.length === others.length && some.every((side, i) => isEitherWithin(side, others[i]!));
}

/** The same words, or the same first page in the same volume with a name and a title that agree. */
const isSameWork = (a: Work | undefined, b: Work | undefined) =>
  a !== undefined &&
  b !== undefined &&
  (a.words === b.words ||
    // Two explanations can be all that tells two letters or two orders apart.
    (a.unexplained === b.unexplained && [a, b].some(({ words, unexplained }) => words === unexplained)) ||
    (a.published !== undefined && a.published.at === b.published?.at && isSameName(a.name, b.name) && (a.published.title === b.published.title || !a.published.title || !b.published.title)));

const cleaned = (text: string) => text.trim().replace(FIRST_SIGNAL, "").replace(/[.;\s]+$/, "");

/** Whether a case is cited as "Smith, 12 F.3d at 47", whatever comes after that. */
const isShortCase = (citation: string) => {
  const published = readPublished(citation);
  return published !== undefined && !published.page && /\sat\s+[\d#][\d,]*$/.test(citation.slice(published.at, published.end));
};
/** Whether it cites nothing else, such as in "Compare Smith, 12 F.3d at 47, with Doe, Lamps 5 (1801)". */
const isOnlyShortCase = (citation: string) => /^(?:[\s\d#,&*–-]|nn?\.|\s\(\d{4}\))*$/u.test(withoutExplanation(citation).slice(readPublished(citation)!.end));

/** Finds the full citation of such a case, if only one in the round fits. In the brackets of another case it isn't cited in full. */
function findCase(citation: string, footnotes: Footnote[]): Work | undefined {
  const { volume } = readPublished(citation)!;
  const names = tellingNames(nameOf(citation));
  const found = footnotes.flatMap(({ btl }) => splitAtSemicolons(btl)).flatMap((text) => {
    const pages = allPublished(text).filter((one) => one.page && one.volume === volume);
    return pages.length > 0 && isWithin(names, lettersOf(text)) ? [{ pages, work: toWork(cleaned(text)) }] : [];
  });
  const isOne = new Set(found.flatMap(({ pages }) => pages.map(({ page }) => page))).size === 1;
  return isOne ? found.find(({ pages, work }) => work.published?.at === `${volume} ${pages[0]!.page}` && isWithin(names, tellingNames(work.name)))?.work : undefined;
}

/** What comes before "at 5" when that is a page: a comma, a number, a reporter, "id.", or a paper such as "Brief for Petitioner". */
const BEFORE_PAGE = /(?:[,\d#)]|(?<!\p{L})(?:id|ibid|ibidem|idem)\.?|^(?:\p{Lu}\p{Ll}+\s+)?(?:Brief|Transcript|Tr|Petition|Complaint|Answer|Reply|Appendix|App|Record|Motion|Memorandum|Opinion|Op)(?!\p{L})[^,;]*)$/u;
/** Whether a number that looks like a page can be a section, or part of a title such as "Lamps at 50". */
const mayNotBePage = (text: string) =>
  CODE.test(text) ||
  [...text.matchAll(/\s+at\s+\d/g)].some(({ index }) => !BEFORE_PAGE.test(cleaned(text.slice(0, index))) && !allPublished(text).some(({ at, end }) => at < index && index < end)) ||
  // "Lamp Rules (Oil Board 1975) 12" has a rule there, and "Lamps (Lamp Press 1975) 12" a page.
  /\((?![^()]*(?:Press|Publish\p{Ll}+|[CO]UP|edn?)(?!\p{L}))\p{Lu}[^()]*\d\)\s\d/u.test(text) ||
  unknownSeries(text).length > 0;

function workOf(meaning: Meaning, footnotes: Footnote[]): Work | undefined {
  const found = fullCitation(meaning);
  const citation = found && mayNotBePage(found.written) ? found.written : found?.words;
  if (citation === undefined || POINTS_BACK.test(citation) || hasPlaceholder(citation)) return undefined;
  if (!isShortCase(citation)) return toWork(citation);
  const cited = findCase(citation, footnotes);
  if (!cited || isOnlyShortCase(citation)) return cited;
  const whole = toWork(citation);
  return { ...whole, written: `${whole.written} | ${cited.written}`, words: `${whole.words} | ${cited.words}`, unexplained: `${whole.unexplained} | ${cited.words}`, published: undefined };
}

/** The words that say what a source is about. The name of a reporter doesn't. */
function tellingWords(citation: string): string[] {
  const words = withoutExplanation(citation);
  const published = readPublished(words);
  const own = published ? words.slice(0, published.at) + words.slice(published.end) : words;
  return lettersOf(own).filter((word) => word.length > 2 && !COMMON_WORDS.has(word) && !COMMON_NAMES.has(word));
}

/** The name of a journal, as "5 invlrev 4" has it. */
const JOURNAL = /rev$|review$|lj$|journal$|^j|quarterly$/;
const yearsOf = (citation: string) => Array.from(citation.matchAll(/\([^()]*?((?:1[5-9]|20)\d\d)\)/g), ([, year]) => year);

/**
 * Whether two full citations can't be of one source. Their names prove nothing, since either can be initials, an abbreviation or another
 * name. But one reporter has a case in one place, and a case was decided in one year.
 */
function areOthers(a: Work, b: Work): boolean {
  if (tellingWords(a.words).some((word) => tellingWords(b.words).includes(word))) return false;
  const [one, other] = [a, b].map(({ published }) => published?.at.replace(/^\d+ | \S+$/g, ""));
  // A treaty can be in one volume twice, but a case or an article isn't.
  if (one !== undefined && one === other && ([a, b].every(({ name }) => VERSUS.test(name)) || JOURNAL.test(one))) return a.published!.at !== b.published!.at;
  const [years, others] = [a, b].map(({ words }) => yearsOf(words));
  return [a, b].some(({ name }) => VERSUS.test(name)) && years!.length === 1 && others!.length === 1 && years![0] !== others![0];
}

/** What ends the citation of a source itself: its date, brackets with something else, or words that lead to another one. */
const OWN_DATE = /\s\((?!\p{Ll}{3})[^()]*\d{4}\)/u;
const LEADS_ON = /\s\((?=\p{Ll}{3}|\p{Lu}[^()]*,\s(?:C\.\s?)?J+\.)|,\s+(?:with|and|quot\p{Ll}+|cit\p{Ll}+|over\p{Ll}+|rev\p{Ll}*['’.]|aff\p{Ll}*['’.]|vacat\p{Ll}+|cert\.|in)(?!\p{L})/u;
/** What comes after a source's own citation, such as "(quoting Moss, Wax 7)". It can cite others. */
function behindCitation(text: string): string {
  const ends = [OWN_DATE, LEADS_ON].flatMap((end, i) => {
    const found = end.exec(text);
    return found ? [found.index + (i === 0 ? found[0].length : 0)] : [];
  });
  return ends.length > 0 ? text.slice(Math.min(...ends)) : "";
}

/** What can name a source: its words without its date and reporter, its numbers, and the volumes that it is in. */
function namesOf(citation: string): Record<"words" | "capitals" | "initials" | "numbers" | "volumes", string[]> {
  const published = allPublished(citation);
  const rest = published.reduceRight((left, { at, end }) => `${left.slice(0, at)} ${left.slice(end)}`, citation).replace(/\((?!\p{Ll}{3})[^()]*(?:1[5-9]|20)\d\d\)/gu, " ");
  return {
    words: lettersOf(rest).filter((word) => !COMMON_WORDS.has(word) && !COMMON_NAMES.has(word)),
    capitals: rest.match(/(?<!\p{L})\p{Lu}[\p{L}'’]*/gu) ?? [],
    /** "NLB" or "N.L.B." */
    initials: (rest.match(/(?<!\p{L})(?:\p{Lu}{2,}(?!\p{Ll})|(?:\p{Lu}\.\s?){2,})/gu) ?? []).map((one) => one.replace(/[^\p{L}]/gu, "")),
    numbers: published.length > 0 ? published.flatMap(({ page }) => page ?? []) : (rest.match(/\d+/g) ?? []),
    volumes: published.map(({ volume }) => volume),
  };
}

/** Whether anything in the text of a source, brackets and all, can name another one. Then it can still be cited there. */
function mayName(work: Work, text: string): boolean {
  const [own, others] = [namesOf(work.written), namesOf(text)];
  // "Nat" of "Nat'l" is how "National" starts.
  const isWord = (a: string, b: string) => a === b || (Math.min(a.length, b.length) > 2 && (a.startsWith(b) || b.startsWith(a)));
  if (own.words.some((word) => lettersOf(text).some((other) => isWord(word, other)))) return true;
  if (own.numbers.some((number) => [...text.matchAll(/\d+/g)].some(([other]) => other === number))) return true;
  if (own.volumes.some((volume) => others.volumes.includes(volume))) return true;
  const canStand = (initials: string[], capitals: string[]) => initials.some((some) => capitals.some((name) => name[0] === some[0]));
  if (canStand(others.initials, own.capitals)) return true;
  // A law has other names than its number, and initials can stand for any name.
  const behind = behindCitation(text);
  return (own.words.length === 0 || own.initials.length > 0) && /\p{Lu}\p{Ll}/u.test(behind);
}

/** Whether what a source quotes or cites in its brackets isn't certainly something else. */
function mayBeInside(work: Work, text: string): boolean {
  const behind = behindCitation(text);
  return behind.split(/\((?=\p{Ll}{3})|\)\s*(?=\()|;\s|,\s+(?:with|and)\s/u).some((piece) => {
    const isCiting = /^\W*(?:quot|cit)\p{Ll}+\s/u.test(piece);
    const cited = piece.replace(/^[\s,(]*(?:\p{Ll}[\p{Ll}'’]*\.?\s+)+/u, "").replace(/[\s).;]+$/, (end) => (end.startsWith(")") && /\(\D*\d{4}$/.test(piece.slice(0, piece.length - end.length)) ? ")" : ""));
    const cites = isCiting ? /\p{Lu}|\d/u.test(cited) : allPublished(cited).length > 0 || VERSUS.test(cited) || yearsOf(cited).length > 0;
    return cites && (allPublished(cited).length > 1 || yearsOf(cited).length > 1 || !areOthers(work, toWork(cited)));
  }) || /(?<!\p{L})(?:id\.|ibid|supra)/iu.test(behind);
}

/** Whether a source can still be cited somewhere in a text. */
const mayBeIn = (work: Work, text: string) => mayName(work, text) || mayBeInside(work, text);

/** The same for two texts alone, when nothing shows what an "Id." in them means. */
export function mayCiteSame(before: string, now: string): boolean {
  const [some, others] = [before, now].map((text) => splitAtSemicolons(text).map(cleaned));
  return some!.some((one) => others!.some((other) => mayBeIn(toWork(one), other) || ![one, other].every((text) => citesItself(text) && !/(?<!\p{L})(?:id|ibid|supra|infra|notes?|nn?)(?!\p{L})/iu.test(text)) || !areOthers(toWork(one), toWork(other))));
}

/** Whether a source can be in what was added to another one, such as "(quoting Moss, Wax 7)". */
export function mayHaveAdded(source: string, before: string, now: string): boolean {
  if (splitAtSemicolons(now).some((text) => mayBeIn(toWork(cleaned(source)), cleaned(text)))) return true;
  const earlier = lettersOf(before);
  const added = lettersOf(now).filter((word) => !earlier.includes(word));
  // Initials or an abbreviation can be of anything.
  const names = (text: string) => (cleaned(text).match(/\p{Lu}[\p{L}\p{N}.'’]*/gu) ?? []).filter((name) => !/^(?:id|ibid|ibidem|idem)\.?$/i.test(name));
  return tellingWords(source).some((word) => added.includes(word)) || names(now).some((name) => !before.includes(name));
}

const plain = (text: string) => text.trim().replace(/[.;\s]+$/, "").replace(/\s+/g, " ").toLowerCase();
const withoutSignal = (text: string) => plain(cleaned(text));

/** Whether nothing can show what a text refers to. Then the same words can mean another source. */
const isUnclear = ({ text }: Unit) => hasPlaceholder(text) || POINTS_BACK.test(text.trim());

/** "Smith at 47" or "Doe, Lamps, at 9", with nothing else to follow. */
const NAME_AND_PAGE = /^[^\d#]*\sat\s+\*?\d[\d,\s–-]*$/u;
const isNameAndPage = (text: string) => NAME_AND_PAGE.test(cleaned(text)) && !PREVIOUS_SOURCE.test(text);

/** A deleted entry no longer has the other full citations needed to resolve these short forms. */
export function needsFullCitation({ sources }: Footnote): boolean {
  return sources.some(({ text }) => splitAtSemicolons(text).some((part) => isNameAndPage(part) || isShortCase(cleaned(part))));
}

function findNamed(text: string, footnotes: Footnote[]): string | undefined {
  if (!isNameAndPage(text)) return undefined;
  const names = lettersOf(text.replace(/\sat\s.*$/su, "")).filter((word) => !COMMON_WORDS.has(word) && !/^(?:see|cf|also|but|accord)$/.test(word));
  const all = footnotes.flatMap(({ btl }) => splitAtSemicolons(btl)).filter((one) => yearsOf(one).length > 0 && isWithin(names, lettersOf(one)));
  return [...new Set(all.map((one) => withoutSignal(withoutPages(one))))].sort().join(";");
}

/** Whether the same words of a case in its short form lead to the same case. The page can't show that. */
const isSameShortCase = (before: Unit, now: Unit) => before.named === now.named && (!isShortCase(cleaned(now.text)) || (before.work === undefined && now.work === undefined) || isSameWork(before.work, now.work));

/** Whether an "Id." in both stands behind the same words, where those can be of more than one source. */
const isAfterSame = (before: Unit, now: Unit) => before.meaning.unclearAfter === now.meaning.unclearAfter;

/** Ways for two units to cite the same source, the surest first. The last one is for another form, such as "Id." for a full citation. */
const SAME: ((before: Unit, now: Unit) => boolean)[] = [
  (before, now) => plain(before.text) === plain(now.text) && isSame(before.meaning, now.meaning) && isAfterSame(before, now) && isSameShortCase(before, now),
  (before, now) => withoutSignal(numberless(before.text)) === withoutSignal(numberless(now.text)) && isSame(before.meaning, now.meaning) && isAfterSame(before, now) && isSameShortCase(before, now),
  // With another page, "Doe, supra note 1" can mean the other one of two works by Doe in that note, and "Smith, 12 F.3d at 5" another case.
  (before, now) =>
    before.meaning.words === now.meaning.words &&
    isSame(before.meaning, now.meaning) &&
    before.named === now.named &&
    isAfterSame(before, now) &&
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
    return { ...read, named: findNamed(unit.text, footnotes), work: isUnclear(read) ? undefined : workOf(read.meaning, footnotes) };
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
export function matchSources(old: Cited | Cited[], current: Cited): SourceMatches {
  const olds = Array.isArray(old) ? old : [old];
  const oldSources = olds.flatMap(({ sources }) => sources);
  let sourceOffset = 0;
  const before = olds.flatMap((one) => {
    const units = unitsOf(one).map((unit) => ({ ...unit, source: unit.source + sourceOffset }));
    sourceOffset += one.sources.length;
    return units;
  });
  const now = unitsOf(current);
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

  const removed = new Set(oldSources.flatMap((_, i) => (!matched.has(i) && isRemoved(before.filter(({ source }) => source === i), before, now, pairs) ? [i] : [])));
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
      if (!work || SAME.some((isPair) => isPair({ ...unit, work, text }, other)) || (other.work && isSameButNumbers(work, other.work))) return false;
      const pair = pairs.get(n);
      // An unchanged source can still name this one, and an "Id." names what it leads to.
      if ([cleaned(other.text), other.work?.written ?? ""].some((one) => mayBeIn(work, one))) return false;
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
