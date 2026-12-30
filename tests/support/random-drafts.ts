/** Invents pairs of drafts with random edits, and knows which footnote is which, so that a test can count wrong matches. */
import type { Footnote } from "../../src/draft-reader";
import { splitSources } from "../../src/sources";

const WORDS =
  "lamps oils harbor shops guild wicks ledger senate treaty courts rule burdens keeper glass tar candles ports taxes crews sailors winter storms ropes barrels trade licenses inspectors clerks towns roads mills smoke ships cargo wages prices law judges petition markets salt iron timber cotton engines bridges canals wells farms orchards bakers tailors".split(" ");
const SMALL_WORDS = "the of in and that for with by from to many most often every".split(" ");
const NAMES = "Doe Roe Moss Hale Ash Reed Lark Birch Stone Marsh Finch Wells Crane Holt Frost Vale".split(" ");
const ENDS = "lawful void valid proved barred reversed waived timely".split(" ");
const SHORT = ["The court agreed", "The senate agreed", "The court disagreed"];
const OPINIONS = ["Reed, J., dissenting", "Vale, J., concurring"];
const VERBS = ["quoting", "citing", "applying", "discussing", "upholding", "criticizing"];
const FIRST_NAMES = ["Jane", "Ruth", "Carl", "Nina"];

interface Cite {
  source: number;
  page: number;
  /** Another source that it quotes or cites in brackets. */
  quoted?: { source: number; page: number };
  /** For a case: only another judge's opinion in it, such as "(Reed, J., dissenting)". */
  opinion?: string;
  /** For a case: also cited in a second reporter, or as "Doe, 12 F.3d at 47" once it was cited in full. */
  isParallel?: boolean;
  isShort?: boolean;
}
interface One {
  id: number;
  words: string[];
  /** Footnotes with the same one are in one sentence, and the words of each are its ATL. */
  sentence: number;
  cites: Cite[];
  /** Words that name no source, in place of citations. */
  aside?: string;
  signal?: string;
  /** What this round's edit did to it, if anything. */
  edit?: string;
}

/** A stretch of a BTL that cites one source, by its number. "Id." has the number of the source that it leads to. */
export interface CitedAt {
  start: number;
  end: number;
  source: number;
  /** The source that it quotes or cites in brackets, which is still cited that way. */
  quoted?: number;
}

export const EDITS = ["word", "sentence", "page", "word and page", "new BTL", "added source", "source before an Id."] as const;
/** What else happens to footnotes that cite several sources. */
const EDITS_OF_SEVERAL = ["page", "added source", "removed source", "reordered", "replaced source", "similar source", "signal", "word and page", "quoted by another source", "quoted source", "short case", "parallel cite", "moved source"] as const;

export interface RandomPair {
  before: Footnote[];
  now: Footnote[];
  /**
   * For each footnote in the new draft, its place in the old one, or undefined if it was added, and what happened to it. The
   * last one is whether its text means other sources than it did, even if it has the same words.
   */
  truth: { previous: number | undefined; edit: string; isOnOtherSource: boolean }[];
  /** Where each footnote cites what, in both drafts. */
  cited: { before: CitedAt[][]; now: CitedAt[][] };
}

/** From here on, a source is a different one that looks like the source with this much less. */
const SIMILAR = 1000;
/** From here on, only one number or name tells a source from the next ones: a comment in a series, a section of a law, or a case on one page with others. */
const SERIAL = 2000;

/** With several sources, most footnotes have up to four, some of which look alike, and more of the edits are about them. */
export function makeRandomPair(seed: number, size = 40, hasSeveral = false): RandomPair {
  let state = seed * 7919 + 1;
  const random = () => (state = (state * 48271) % 2147483647) / 2147483647;
  const below = (count: number) => Math.floor(random() * count);
  const pick = <T>(all: readonly T[]) => all[below(all.length)]!;
  let ids = 0;

  /** The same source always has the same words. The numbers are different for each, because a year and a page alone prove nothing. */
  const fullCitation = (source: number, page: number): string => {
    if (source >= SERIAL) {
      const [kind, nth] = [source % 3, Math.floor((source - SERIAL) / 3)];
      if (kind === 0) return `Smith v. ${NAMES[nth % NAMES.length]}, 500 U.S. 901 (1991)`;
      return kind === 1 ? `General Primer ${12 + nth} (1975)` : `Clean Lamp Act, Pub. L. No. 94-5, § ${3 + nth}, 90 Stat. 45, ${46 + page} (1976)`;
    }
    if (source >= SIMILAR) {
      const like = fullCitation(source - SIMILAR, page);
      const [volume, first] = [10 + source - SIMILAR, 100 + (source - SIMILAR) * 13];
      if (/ F\.3d /.test(like)) return like.replace(/ v\. \w+/, " v. Lamont").replace(`${volume} F.3d ${first}, ${first + page}`, `${volume} F.3d ${first + 70}, ${first + 70 + page}`);
      if (/The Uses/.test(like)) return like.replace("The Uses of", "New Uses of").replace(`Rev. ${first}, ${first + page}`, `Rev. ${first + 70}, ${first + 70 + page}`);
      return / U\.S\.C\. /.test(like) ? `${like}(a)` : like.replace(/, (\w+) (\d+) \(/, ", $1 and Trade $2 (");
    }
    const [name, other] = [NAMES[source % NAMES.length]!, NAMES[(source * 5 + 3) % NAMES.length]!];
    const topic = WORDS[(source * 11) % WORDS.length]!;
    const [volume, first, year] = [10 + source, 100 + source * 13, 1801 + (source % 90)];
    if (source % 4 === 0) return `${name} v. ${other}, ${volume} F.3d ${first}, ${first + page} (2d Cir. ${year})`;
    if (source % 4 === 1) return `${FIRST_NAMES[source % FIRST_NAMES.length]} ${name}, The Uses of ${capital(topic)}, ${volume} Inv. L. Rev. ${first}, ${first + page} (${year})`;
    if (source % 4 === 2) return `${volume} U.S.C. § ${first}`;
    return `${FIRST_NAMES[source % FIRST_NAMES.length]} ${name}, ${capital(topic)} ${page} (${year})`;
  };
  const shortName = (source: number): string => (source >= SIMILAR ? shortName(source - SIMILAR) : source % 4 === 2 ? `${10 + source} U.S.C.` : NAMES[source % NAMES.length]!);

  /** Many legal sentences have the same form, or are short and repeated. */
  const sentence = () => {
    const kind = random();
    if (kind < 0.3) return `The court held that the ${pick(WORDS)} of the ${pick(WORDS)} was ${pick(ENDS)}`.split(" ");
    if (kind < 0.35) return pick(SHORT).split(" ");
    return Array.from({ length: 5 + below(9) }, (_, i) => pick(i % 4 === 0 ? SMALL_WORDS : WORDS));
  };
  /** Few sources, so that many are cited again. */
  const plainCite = () => ({ source: hasSeveral && random() < 0.2 ? SERIAL + below(18) : below(size * 0.6), page: 1 + below(60) });
  const cite = (): Cite => {
    const one: Cite = plainCite();
    if (!hasSeveral) return one;
    if (random() < 0.15) one.quoted = plainCite();
    if (random() < 0.08) one.opinion = pick(OPINIONS);
    if (random() < 0.1) one.isParallel = true;
    if (random() < 0.5) one.isShort = true;
    return one;
  };
  const isCase = (source: number) => (source >= SERIAL ? source % 3 === 0 : source % SIMILAR % 4 === 0);
  const similar = ({ source }: Cite): Cite => ({ source: source >= SERIAL ? source + (source < SERIAL + 15 ? 3 : -3) : source >= SIMILAR ? source - SIMILAR : source + SIMILAR, page: 1 + below(60) });
  const newOne = (previous?: One): One => {
    const kind = random();
    const id = ids++;
    const one: One = { id, words: sentence(), sentence: random() < 0.12 && previous ? previous.sentence : id, cites: [cite()] };
    if (kind < 0.06) one.aside = pick(["Emphasis added.", "See infra Part II.", "See the preceding note."]);
    else if (kind < 0.35 && previous?.cites[0]) one.cites = [{ source: previous.cites.at(-1)!.source, page: 1 + below(60) }];
    else if (kind < 0.5) one.cites.push(cite());
    if (hasSeveral && !one.aside) {
      while (random() < 0.6 && one.cites.length < 4) one.cites.push(random() < 0.25 ? similar(one.cites[0]!) : cite());
      const first = one.cites[0]!;
      if (isCase(first.source) && random() < 0.2) one.cites.push({ source: first.source, page: 1 + below(60), opinion: pick(OPINIONS) });
      if (random() < 0.7) one.signal = pick(["See", "See, e.g.,", "But see"]);
      if (one.cites.length > 1 && random() < 0.15) one.signal = "Compare";
    }
    return one;
  };

  /** Cites a source in full where it is first, and then as a short form or "Id.", the way authors do. */
  const write = (all: One[], staleIds: Set<number>) => {
    const firstIn = new Map<number, number>();
    let last: number | undefined;
    return all.map((one, i): { footnote: Footnote; meaning: string; cited: CitedAt[] } => {
      const meaning: number[] = [];
      const citeOne = ({ source, page, isShort, isParallel, opinion }: Cite) => {
        const [first, isLast] = [firstIn.get(source), last === source];
        if (last !== undefined && (isLast || staleIds.has(one.id))) {
          meaning.push(last);
          return page % 4 === 0 ? "Id." : `Id. at ${page}.`;
        }
        if (first === undefined) firstIn.set(source, i + 1);
        last = source;
        meaning.push(source);
        const hasPages = source < SERIAL && isCase(source);
        const [, volume, start] = / (\d+) F\.3d (\d+),/.exec(hasPages ? fullCitation(source, page) : "") ?? [];
        if (hasPages && opinion && first === i + 1) return fullCitation(source, page);
        if (hasPages && isShort && first !== undefined) return `${shortName(source)}, ${volume} F.3d at ${Number(start) + page}`;
        if (hasPages && isParallel) return fullCitation(source, page).replace(" (2d", `, ${Number(volume) + 200} Lamp Rep. ${Number(start) + 9}, ${Number(start) + 9 + page} (2d`);
        if (first === undefined || source >= SERIAL) return fullCitation(source, page);
        // With two works by one name in that note, an author adds the title or the other party.
        const isAlone = !hasSeveral || all[first - 1]!.cites.flatMap((other) => [other, other.quoted ?? []].flat()).filter((other) => shortName(other.source) === shortName(source)).length === 1;
        const title = isAlone ? "" : `, ${/, (?!\d)([^,]+?)(?: \d+ \(|, )/.exec(fullCitation(source, page))?.[1] ?? fullCitation(source, page).split(",")[0]}`;
        return `${shortName(source)}${title}, supra note ${first}, at ${page}`;
      };
      // Such a footnote doesn't show what it would cite.
      const parts = (hasSeveral && one.aside ? [] : one.cites).map((each) => {
        const cited = citeOne(each);
        const own = each.opinion && isCase(each.source) ? `${cited.replace(/\.$/, "")} (${each.opinion})` : cited;
        if (!each.quoted) return own;
        const { source, page } = each.quoted;
        const full = fullCitation(source, page);
        const plainOwn = own.replace(/\.$/, "");
        if (page % 7 === 0) return `${plainOwn}, ${page % 2 === 0 ? "aff'g" : "superseded by statute,"} ${full}`;
        const short = / F\.3d /.test(full) ? full.replace(/ v\. \w+/, "").replace(/ \d+, (\d+) \(.*/, " at $1") : / U\.S\.C\. /.test(full) ? full.replace(/.*(?=§)/, "") : source < SERIAL ? shortName(source) : full;
        return `${plainOwn} (${VERBS[page % VERBS.length]} ${page % 3 === 0 ? short : full})`;
      });
      if (one.aside) last = undefined;
      const signal = one.signal ? `${one.signal} ` : "";
      // Then no semicolon shows where a source ends.
      const between = one.signal === "Compare" ? ", with " : "; ";
      const btl = one.aside ?? `${signal}${parts.join(between).replace(/\.$/, "")}.`;
      let at = 0;
      const cited = one.aside ? [] : parts.map((part, k) => {
        const start = at;
        at += part.length + (k === 0 ? signal.length : 0) + between.length;
        return { start, end: Math.min(at, btl.length), source: meaning[k]!, ...(one.cites[k]!.quoted && { quoted: one.cites[k]!.quoted.source }) };
      });
      const atl = one.words.join(" ");
      const fullSentence = `${capital(all.filter(({ sentence }) => sentence === one.sentence).map(({ words }) => words.join(" ")).join(", and "))}.`;
      const footnote = { number: i + 1, atl, fullSentence, btl, formats: { atl: [], fullSentence: [], btl: [] }, sources: splitSources({ text: btl, formats: [] }) };
      return { footnote, meaning: one.aside ?? meaning.join(), cited };
    });
  };

  const old: One[] = [];
  while (old.length < size) old.push(newOne(old.at(-1)));
  const before = write(old, new Set());

  const now: One[] = [];
  const staleIds = new Set<number>();
  const change = (one: One, words: number) => {
    for (let i = 0; i < words; i++) one.words[below(one.words.length)] = pick(WORDS);
  };
  old.forEach((original, i) => {
    if (random() < 0.08) now.push({ ...newOne(now.at(-1)), edit: "added" });
    // A new footnote that cites a source before the footnote that had it in full.
    if (random() < 0.06) now.push({ id: ids, words: sentence(), sentence: ids++, cites: [{ source: original.cites[0]!.source, page: 1 + below(60) }], edit: "added" });
    if (random() < 0.1) return;
    const one = structuredClone(original);
    now.push(one);
    if (random() > 0.45) return;
    const edit = pick<string>(hasSeveral && random() < 0.8 ? EDITS_OF_SEVERAL : EDITS);
    const which = hasSeveral ? below(one.cites.length) : 0;
    if (one.aside && edit !== "word" && edit !== "sentence") return;
    one.edit = edit;
    if (edit === "word" || edit === "word and page") change(one, 1);
    if (edit === "sentence") change(one, Math.ceil(one.words.length * 0.6));
    if (edit === "page" || edit === "word and page") one.cites[which]!.page += 1;
    if (edit === "removed source" && one.cites.length > 1) one.cites.splice(which, 1);
    if (edit === "reordered") one.cites.push(...one.cites.splice(0, 1 + which));
    if (edit === "replaced source") one.cites[which] = cite();
    if (edit === "quoted by another source") one.cites[which] = { ...cite(), quoted: { source: one.cites[which]!.source, page: one.cites[which]!.page } };
    if (edit === "quoted source") {
      const { quoted, ...rest } = one.cites[which]!;
      one.cites[which] = quoted ? (random() < 0.5 ? quoted : rest) : { ...rest, quoted: plainCite() };
    }
    if (edit === "short case") one.cites[which]!.isShort = !one.cites[which]!.isShort;
    if (edit === "parallel cite") one.cites[which]!.isParallel = !one.cites[which]!.isParallel;
    if (edit === "moved source" && one.cites.length > 1) {
      const other = now.filter((some) => some !== one && some.cites.length > 0 && !some.aside).at(-1);
      if (other) {
        other.cites.push(...one.cites.splice(which, 1));
        other.edit ??= edit;
      }
    }
    if (edit === "similar source") one.cites[which] = similar(one.cites[which]!);
    if (edit === "signal") one.signal = one.signal ? undefined : "See";
    if (edit === "new BTL") one.cites = [cite()];
    if (edit === "added source") one.cites.splice(hasSeveral ? which : one.cites.length, 0, cite());
    if (edit === "source before an Id.") {
      one.cites = [cite()];
      // The author forgets that the next footnote's "Id." now means something else, or replaces that footnote too.
      const next = old[i + 1];
      if (next && before[i + 1]!.footnote.btl.startsWith("Id.")) staleIds.add(next.id);
    }
  });
  // An added footnote right after it can take over a forgotten "Id." on a sentence of its own.
  for (const id of staleIds) {
    const at = now.findIndex((one) => one.id === id);
    if (at >= 0 && random() < 0.5) {
      const replaced = { ...now[at]!, id: ids, words: sentence(), sentence: ids++, edit: "added" };
      staleIds.add(replaced.id);
      now[at] = replaced;
    }
  }
  // One footnote moves.
  now.splice(below(now.length), 0, ...now.splice(below(now.length), 1));

  const places = new Map(old.map(({ id }, i) => [id, i]));
  const after = write(now, staleIds);
  return {
    before: before.map(({ footnote }) => footnote),
    now: after.map(({ footnote }) => footnote),
    cited: { before: before.map(({ cited }) => cited), now: after.map(({ cited }) => cited) },
    truth: now.map(({ id, edit = "none" }, i) => {
      const previous = places.get(id);
      return { previous, edit, isOnOtherSource: previous !== undefined && before[previous]!.meaning !== after[i]!.meaning };
    }),
  };
}

const capital = (text: string) => text.charAt(0).toUpperCase() + text.slice(1);
