/** Invents pairs of drafts with random edits, and knows which footnote is which, so that a test can count wrong matches. */
import type { Footnote } from "../../src/draft-reader";
import { splitSources } from "../../src/sources";

const WORDS =
  "lamps oils harbor shops guild wicks ledger senate treaty courts rule burdens keeper glass tar candles ports taxes crews sailors winter storms ropes barrels trade licenses inspectors clerks towns roads mills smoke ships cargo wages prices law judges petition markets salt iron timber cotton engines bridges canals wells farms orchards bakers tailors".split(" ");
const SMALL_WORDS = "the of in and that for with by from to many most often every".split(" ");
const NAMES = "Doe Roe Moss Hale Ash Reed Lark Birch Stone Marsh Finch Wells Crane Holt Frost Vale".split(" ");
const FIRST_NAMES = ["Jane", "Ruth", "Carl", "Nina"];

type Cite = { source: number; page: number };
interface One {
  id: number;
  words: string[];
  cites: Cite[];
  /** Words that name no source, in place of citations. */
  aside?: string;
  /** What this round's edit did to it, if anything. */
  edit?: string;
}

export const EDITS = ["word", "sentence", "page", "word and page", "new BTL", "added source", "source before an Id."] as const;

export interface RandomPair {
  before: Footnote[];
  now: Footnote[];
  /** For each footnote in the new draft, its place in the old one, or undefined if it was added, and what happened to it. */
  truth: { previous: number | undefined; edit: string }[];
}

export function makeRandomPair(seed: number, size = 40): RandomPair {
  let state = seed * 7919 + 1;
  const random = () => (state = (state * 48271) % 2147483647) / 2147483647;
  const below = (count: number) => Math.floor(random() * count);
  const pick = <T>(all: readonly T[]) => all[below(all.length)]!;
  let ids = 0;

  /** The same source always has the same words. The numbers are different for each, because a year and a page alone prove nothing. */
  const fullCitation = (source: number, page: number) => {
    const [name, other] = [NAMES[source % NAMES.length]!, NAMES[(source * 5 + 3) % NAMES.length]!];
    const topic = WORDS[(source * 11) % WORDS.length]!;
    const [volume, first, year] = [10 + source, 100 + source * 13, 1801 + (source % 90)];
    if (source % 4 === 0) return `${name} v. ${other}, ${volume} F.3d ${first}, ${first + page} (2d Cir. ${year})`;
    if (source % 4 === 1) return `${FIRST_NAMES[source % FIRST_NAMES.length]} ${name}, The Uses of ${capital(topic)}, ${volume} Inv. L. Rev. ${first}, ${first + page} (${year})`;
    if (source % 4 === 2) return `${volume} U.S.C. § ${first}`;
    return `${FIRST_NAMES[source % FIRST_NAMES.length]} ${name}, ${capital(topic)} ${page} (${year})`;
  };
  const shortName = (source: number) => (source % 4 === 2 ? `${10 + source} U.S.C.` : NAMES[source % NAMES.length]!);

  const sentence = () => Array.from({ length: 5 + below(9) }, (_, i) => pick(i % 4 === 0 ? SMALL_WORDS : WORDS));
  /** Few sources, so that many are cited again. */
  const cite = (): Cite => ({ source: below(size * 0.6), page: 1 + below(60) });
  const newOne = (previous?: One): One => {
    const kind = random();
    const one: One = { id: ids++, words: sentence(), cites: [cite()] };
    if (kind < 0.06) one.aside = pick(["Emphasis added.", "See infra Part II.", "See the preceding note."]);
    else if (kind < 0.35 && previous?.cites[0]) one.cites = [{ source: previous.cites.at(-1)!.source, page: 1 + below(60) }];
    else if (kind < 0.5) one.cites.push(cite());
    return one;
  };

  /** Cites a source in full where it is first, and then as a short form or "Id.", the way authors do. */
  const write = (all: One[], staleIds: Set<number>): Footnote[] => {
    const firstIn = new Map<number, number>();
    let last: number | undefined;
    return all.map((one, i) => {
      const parts = one.cites.map(({ source, page }) => {
        const [first, isLast] = [firstIn.get(source), last === source];
        if (first === undefined) firstIn.set(source, i + 1);
        last = source;
        if (isLast || staleIds.has(one.id)) return page % 4 === 0 ? "Id." : `Id. at ${page}.`;
        return first === undefined ? fullCitation(source, page) : `${shortName(source)}, supra note ${first}, at ${page}`;
      });
      if (one.aside) last = undefined;
      const btl = one.aside ?? `${parts.join("; ").replace(/\.$/, "")}.`;
      const text = `${capital(one.words.join(" "))}.`;
      return { number: i + 1, atl: text, fullSentence: text, btl, formats: { atl: [], fullSentence: [], btl: [] }, sources: splitSources({ text: btl, formats: [] }) };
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
    if (random() < 0.06) now.push({ id: ids++, words: sentence(), cites: [{ source: original.cites[0]!.source, page: 1 + below(60) }], edit: "added" });
    if (random() < 0.1) return;
    const one = structuredClone(original);
    now.push(one);
    if (random() > 0.45) return;
    const edit = pick(EDITS);
    if (one.aside && edit !== "word" && edit !== "sentence") return;
    one.edit = edit;
    if (edit === "word" || edit === "word and page") change(one, 1);
    if (edit === "sentence") change(one, Math.ceil(one.words.length * 0.6));
    if (edit === "page" || edit === "word and page") one.cites[0]!.page += 1;
    if (edit === "new BTL") one.cites = [cite()];
    if (edit === "added source") one.cites.push(cite());
    if (edit === "source before an Id.") {
      one.cites = [cite()];
      // The author forgets that the next footnote's "Id." now means something else, or replaces that footnote too.
      const next = old[i + 1];
      if (next && before[i + 1]!.btl.startsWith("Id.")) staleIds.add(next.id);
    }
  });
  // An added footnote right after it can take over a forgotten "Id." on a sentence of its own.
  for (const id of staleIds) {
    const at = now.findIndex((one) => one.id === id);
    if (at >= 0 && random() < 0.5) {
      const replaced = { ...now[at]!, id: ids++, words: sentence(), edit: "added" };
      staleIds.add(replaced.id);
      now[at] = replaced;
    }
  }
  // One footnote moves.
  now.splice(below(now.length), 0, ...now.splice(below(now.length), 1));

  const places = new Map(old.map(({ id }, i) => [id, i]));
  return { before, now: write(now, staleIds), truth: now.map(({ id, edit = "none" }) => ({ previous: places.get(id), edit })) };
}

const capital = (text: string) => text.charAt(0).toUpperCase() + text.slice(1);
