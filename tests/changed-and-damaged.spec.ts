/** Sources that change and rows that people damage, in the same rounds. */
import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc } from "../src/create-sub-doc";
import { currentSources } from "../src/record";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { pasteAtRandom, PLACING, readFinished, readOwnRows } from "./support/damage-at-random";
import { both, prove, ROW } from "./support/edit-rows";
import { editEntries } from "./support/edit-word";
import { everyWorkIn, worksIn } from "./support/placed-sources";
import { makeRandomPair, type RandomPair } from "./support/random-drafts";
import { findDamage, readWords } from "./support/sourcing";

const draftOf = (footnotes: RandomPair["now"]) =>
  buildDraft({ body: footnotes.map(({ atl }, i) => p(t(atl), fn(i + 1))).join(""), footnotes: Object.fromEntries(footnotes.map(({ btl }, i) => [i + 1, btl])) });
/** Fills in the names and dates that are still blank. */
const signBlanks = (name: string) => (row: string) =>
  row.replace(/<w:sdt><w:sdtPr><w:id w:val="\d+"\/><w:showingPlcHdr\/>(<w:text\/>|<w:date>).*?<\/w:sdt>/gs, (_, kind: string) => t(kind === "<w:text/>" ? name : "Oct 6, 2026"));

/** What is in one list and not, or not as often, in the other. */
const missing = (before: string[], after: string[]) => {
  const left = [...after];
  return before.filter((one) => {
    const at = left.indexOf(one);
    if (at >= 0) left.splice(at, 1);
    return at < 0;
  });
};
/** What people typed. A citation can say "supra note 1". */
const NOTE = /note \d{4,}/g;
const notesIn = (subDoc: Uint8Array) => readWords(subDoc).flatMap((line) => line.match(NOTE) ?? []);
const NOTE_ONLY = /^note \d{4,}$/;
const sourcesIn = (subDoc: Uint8Array) => readSubDoc(subDoc).record.footnotes.flatMap(({ id, sources }) => sources.map((source) => ({ ...source, tag: `sd:${id}.${source.id}` })));

interface Run {
  wrong: string[];
  /** In each round, what was done, how many finished sign-offs each row has, and what the lead is told. No name is in it. */
  outcome: string[][];
}

/** Three rounds after the first one, with people's work and damage in each. Everyone signs one row a round, or one person signs them all. */
function run(seed: number, damageCount: number, { isOnePerson = false, kinds = undefined as string[] | undefined } = {}): Run {
  const pair = makeRandomPair(seed, 10, true);
  const wrong: string[] = [];
  const outcome: string[][] = [];
  const rounds = [[pair.before, pair.cited.before], [pair.now, pair.cited.now], [pair.before, pair.cited.before], [pair.now, pair.cited.now]] as const;
  let subDoc = createSubDoc({ draft: draftOf(rounds[0]![0]) }).subDoc;
  /** Which works each source that the BTL has now cites. */
  const readWorks = (subDoc: Uint8Array, cited: (typeof rounds)[number][1]) =>
    new Map(
      readSubDoc(subDoc).record.footnotes.slice(0, cited.length).flatMap(({ id, sources }, i) => {
        const current = currentSources(sources);
        return worksIn(current, cited[i]!).map((some, k) => [`sd:${id}.${current[k]!.id}`, some] as const);
      }),
    );
  let works: Map<string, Set<number>> = readWorks(subDoc, rounds[0]![1]);
  for (const [i, [footnotes, cited]] of rounds.slice(1).entries()) {
    const round = i + 2;
    // About a third of the rows is left open.
    let nth = 0;
    const worked = editEntries(subDoc, (xml) => xml.replace(ROW, (row) => (nth++, (nth * 7 + seed + round) % 3 === 0 ? row : both(signBlanks(isOnePerson ? "Ana Lark" : `Round${round} N${nth}`), prove(p(t(`note ${round * 1000 + nth}`))))(row))));
    const { damaged, done, deleted } = damageCount === 0 ? { damaged: worked, done: `${seed}`, deleted: [] } : pasteAtRandom(worked, seed * 10 + round, damageCount, kinds);
    const say = (some: unknown[], words: string) => some.length > 0 && wrong.push(`${done}, round ${round}: ${words} ${some.join()}`);
    const draft = draftOf(footnotes);
    // When one person fills in a line that someone else had finished in another row that day, it looks pasted.
    const isAskedAnyway = (warning: string) => kinds !== undefined && warning.startsWith("These finished sign-offs were added");
    const previousWarnings = checkSettings({ draft, previousSubDoc: damaged }).previousWarnings.filter((one) => !isAskedAnyway(one));
    if (/^\d+(?:: place an old part's sign-offs(, then place an old part's sign-offs)*)?$/.test(done)) say(previousWarnings, "called damage:");
    const later = createSubDoc({ draft, previousSubDoc: damaged }).subDoc;
    say(findDamage(later), "not a good file");
    const finished = readFinished(later);
    say(missing(notesIn(damaged), notesIn(later)), "lost");
    say(missing(readFinished(damaged), finished), "lost the sign-offs of");
    const recorded = sourcesIn(subDoc);
    // With one person, the names show nothing here. Only comparing with many people does.
    // What was finished before this round comes back when it is gone, or the lead is told.
    for (const { tag, oldPart, signOffs = [] } of recorded) {
      const gone = signOffs.filter(({ name, date }) => /2026$/.test(date) && !finished.some((line) => line.startsWith(name)));
      const isTold = (name: string) => deleted.includes(tag) && previousWarnings.some((one) => one.startsWith("Rows for old parts") && one.includes(`(${oldPart}): `) && one.includes(`by ${name}`));
      say(gone.filter(({ name }) => !isTold(name)).map(({ name }) => name), `${tag} lost, and nobody was told,`);
    }
    const [had, own, after] = [worked, damaged, later].map(readOwnRows) as [ReturnType<typeof readOwnRows>, ReturnType<typeof readOwnRows>, ReturnType<typeof readOwnRows>];
    for (const [tag, { people, notes }] of after) {
      // A row that is inside another one now, or that was copied, still has what it had.
      const before = [had, own].flatMap((rows) => rows.get(tag) ?? []);
      const written = recorded.find((one) => one.tag === tag)?.signOffs?.map(({ name }) => name) ?? [];
      const allowed = [...before.flatMap((one) => one.people), ...written];
      say(people.filter((who) => !allowed.includes(who)), `${tag} has the sign-offs of`);
      say(notes.filter((note) => NOTE_ONLY.test(note) && !before.some((one) => one.notes.includes(note))), `${tag} has`);
    }
    const inAnyName = (words: string) => words.replace(/Ana Lark|Round\d+ N\d+/g, "someone");
    outcome.push([done, ...[...after].map(([tag, { people }]) => `${tag}: ${people.length}`), ...previousWarnings.map(inAnyName)]);
    const now = readWorks(later, cited);
    for (const [tag, some] of now) say([...(works.get(tag) ?? [])].filter((work) => !some.has(work)), `${tag} is beside another source, not`);
    readSubDoc(later).record.footnotes.slice(0, cited.length).forEach(({ id, sources }, k) => {
      for (const source of sources) {
        const tag = `sd:${id}.${source.id}`;
        if (source.isRemoved) say([...(works.get(tag) ?? [])].filter((work) => everyWorkIn(cited[k]!).has(work)), `${tag} is called no longer cited, but cites`);
      }
    });
    works = new Map([...works, ...now]);
    subDoc = later;
  }
  return { wrong, outcome };
}

test("nobody is told about damage when sources only change, in three rounds", () => {
  test.setTimeout(240_000);
  expect(Array.from({ length: 3 }, (_, i) => run(i + 1, 0).wrong).flat()).toEqual([]);
});

test("whatever people paste, move or delete in rounds where sources change too, nothing is lost and it counts for the right source", () => {
  test.setTimeout(240_000);
  expect(Array.from({ length: 9 }, (_, i) => run(i + 1, 1 + (i % 3)).wrong).flat()).toEqual([]);
});

test("one person who signs everything on one day gets the same as many people when old rows are placed and deleted", () => {
  test.setTimeout(240_000);
  for (let seed = 1; seed <= 8; seed++) {
    const [many, one] = [false, true].map((isOnePerson) => run(seed, 3, { isOnePerson, kinds: PLACING })) as [Run, Run];
    expect([...many.wrong, ...one.wrong]).toEqual([]);
    expect(one.outcome).toEqual(many.outcome);
  }
});
