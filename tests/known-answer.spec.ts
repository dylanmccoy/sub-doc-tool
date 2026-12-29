import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { readDraft } from "../src/draft-reader";
import type { AnsweredFootnote, KnownAnswerPair } from "./known-answer/answer-key";
import { invented } from "./known-answer/invented";
import { buildPair } from "./known-answer/markup";
import { parsePart, readFootnotes, textOf } from "./known-answer/read-draft-text";
import { crossReferences, deriveAnswers, readAll, withoutEnding } from "./known-answer/rules";

const btlOf = (footnote: { sources: string[] }) => footnote.sources.join(" ");
const texts = (footnote: AnsweredFootnote) => footnote.sources.map((source) => source.text);

/** Checks that hold for any pair, however it was made. */
function describePair(getPair: () => KnownAnswerPair) {
  test("the key gives the text of every footnote, in order", () => {
    const { round1, round2, key } = getPair();
    const before = readFootnotes(round1).map(({ btl }) => textOf(btl));
    const after = readFootnotes(round2).map(({ btl }) => textOf(btl));
    expect(key.round1.footnotes.map(btlOf)).toEqual(before);
    expect(key.round2.footnotes.map((footnote) => texts(footnote).join(" "))).toEqual(after);
    expect(key.round1.footnotes.map(({ number }) => number)).toEqual(before.map((_, i) => i + 1));
    expect(key.round2.footnotes.map(({ number }) => number)).toEqual(after.map((_, i) => i + 1));
  });

  test("the tool reads the same footnotes from both drafts", () => {
    const { round1, round2, key } = getPair();
    expect(readDraft(round1).footnotes.map(({ number, btl }) => [number, btl])).toEqual(
      key.round1.footnotes.map((footnote) => [footnote.number, btlOf(footnote)]),
    );
    expect(readDraft(round2).footnotes.map(({ number, btl }) => [number, btl])).toEqual(
      key.round2.footnotes.map((footnote) => [footnote.number, texts(footnote).join(" ")]),
    );
  });

  test("every round 1 footnote is matched once or deleted", () => {
    const { key } = getPair();
    const accountedFor = [...key.round2.footnotes.flatMap(({ previous }) => previous), ...key.deleted.map(({ number }) => number)];
    expect(accountedFor.sort((a, b) => a - b)).toEqual(key.round1.footnotes.map(({ number }) => number));
  });

  test("every source is matched within its own footnote, and never missed", () => {
    const { key } = getPair();
    for (const { number, previous, splitFrom, sources } of key.round2.footnotes) {
      if (splitFrom) expect(key.round2.footnotes.some((other) => other.previous.includes(splitFrom))).toBe(true);
      const old = previous.flatMap((footnote) =>
        key.round1.footnotes[footnote - 1]!.sources.map((text, i) => ({ id: `${footnote}.${i + 1}`, text: withoutEnding(text) })),
      );
      const used = sources.flatMap((source) => (source.previous ? [`${source.previous.footnote}.${source.previous.source}`] : []));
      expect(old.map(({ id }) => id), `footnote ${number}`).toEqual(expect.arrayContaining(used));
      expect(new Set(used).size, `footnote ${number}`).toBe(used.length);
      const unused = old.filter(({ id }) => !used.includes(id)).map(({ text }) => text);
      for (const source of sources) if (!source.previous) expect(unused).not.toContain(withoutEnding(source.text));
    }
  });

  test("every label and sign-off follows from the drafts and the spec's rules", () => {
    const { round1, round2, key } = getPair();
    const sentences = (docx: Uint8Array) => readDraft(docx).footnotes.map(({ fullSentence }) => fullSentence);
    const derived = deriveAnswers(key, readAll(round1, sentences(round1)), readAll(round2, sentences(round2)));
    expect(
      key.round2.footnotes.map(({ number, label, sources }) => ({
        number,
        label,
        needsNewSignOffs: sources.map((source) => source.needsNewSignOffs),
      })),
    ).toEqual(derived);
  });

  test.describe("the changes include", () => {
    type Look = (pair: KnownAnswerPair) => unknown[];
    const labeled = (label: string, look: (footnote: AnsweredFootnote, pair: KnownAnswerPair) => boolean): Look => (pair) =>
      pair.key.round2.footnotes.filter((footnote) => footnote.label === label && look(footnote, pair));
    const oldTexts = ({ key }: KnownAnswerPair, footnote: AnsweredFootnote) =>
      footnote.previous.flatMap((number) => key.round1.footnotes[number - 1]!.sources);
    const kept = (footnote: AnsweredFootnote) => footnote.sources.flatMap((source) => source.previous ?? []);
    const oneToOne = (footnote: AnsweredFootnote) => footnote.previous.length === 1;
    const wasSplit = (footnote: AnsweredFootnote, { key }: KnownAnswerPair) =>
      key.round2.footnotes.some(({ splitFrom }) => footnote.previous.includes(splitFrom!));
    const refs = (footnote: AnsweredFootnote) => crossReferences(texts(footnote).join(" ")).join();
    const oldRefs = (pair: KnownAnswerPair, footnote: AnsweredFootnote) => crossReferences(oldTexts(pair, footnote).join(" ")).join();
    const tracked = (...names: string[]): Look => ({ round2 }) =>
      ["word/document.xml", "word/footnotes.xml"].flatMap((part) =>
        names.flatMap((name) => Array.from(parsePart(round2, part).getElementsByTagName(`w:${name}`))),
      );
    const someWordsShared = (a: string, b: string) => {
      const words = new Set(a.match(/\p{L}{3,}/gu));
      return (b.match(/\p{L}{3,}/gu) ?? []).some((word) => words.has(word));
    };

    const kinds: Record<string, Look> = {
      "an added footnote": labeled("New", ({ splitFrom }) => !splitFrom),
      "a deleted footnote": ({ key }) => key.deleted,
      "a renumbered footnote": labeled("Renumbered", () => true),
      "a lightly edited footnote": labeled(
        "Changed",
        (footnote, pair) =>
          oneToOne(footnote) &&
          footnote.sources.some(
            ({ text, previous }) =>
              previous &&
              withoutEnding(text) !== withoutEnding(oldTexts(pair, footnote)[previous.source - 1]!) &&
              someWordsShared(text, oldTexts(pair, footnote)[previous.source - 1]!),
          ),
      ),
      "a rewritten footnote": labeled("Changed", (footnote) => oneToOne(footnote) && kept(footnote).length === 0),
      "a moved footnote": labeled("Renumbered", ({ number, previous }, { key }) =>
        key.round2.footnotes.slice(0, number - 1).some((other) => other.previous.some((old) => old > previous[0]!)),
      ),
      "a split footnote": labeled("New", ({ splitFrom }) => Boolean(splitFrom)),
      "combined footnotes": labeled("Changed", ({ previous }) => previous.length > 1),
      "a formatting-only edit": labeled("Minor", (footnote, pair) => refs(footnote) === oldRefs(pair, footnote)),
      "a cross-reference that was only renumbered": labeled("Minor", (footnote, pair) => refs(footnote) !== oldRefs(pair, footnote)),
      "a cross-reference that points to a different footnote": labeled(
        "Changed",
        (footnote, pair) => oneToOne(footnote) && refs(footnote) !== "" && texts(footnote).join(" ") === oldTexts(pair, footnote).join(" "),
      ),
      "a new article comment": ({ key }) =>
        key.round2.comments.filter((comment) => !key.round1.comments.some(({ durableId }) => durableId === comment.durableId)),
      "a deleted article comment": ({ key }) =>
        key.round1.comments.filter((comment) => !key.round2.comments.some(({ durableId }) => durableId === comment.durableId)),
      "a reply and a resolved comment": ({ key: { round2 } }) =>
        round2.comments.some(({ replyTo }) => replyTo) ? round2.comments.filter(({ resolved }) => resolved) : [],
      "tracked insertions": tracked("ins"),
      "tracked deletions": tracked("del"),
      "tracked formatting": tracked("rPrChange"),
      "a source added within a footnote": labeled("Changed", (footnote) => kept(footnote).length > 0 && kept(footnote).length < footnote.sources.length),
      "a source removed within a footnote": labeled(
        "Changed",
        (footnote, pair) => !wasSplit(footnote, pair) && kept(footnote).length > 0 && kept(footnote).length < oldTexts(pair, footnote).length,
      ),
      "sources reordered within a footnote": labeled("Changed", (footnote) => {
        const order = kept(footnote).map(({ source }) => source);
        return oneToOne(footnote) && order.join() !== order.sort((a, b) => a - b).join();
      }),
      "a source edited within a footnote that keeps another as it was": labeled(
        "Changed",
        (footnote) =>
          footnote.sources.some(({ previous, needsNewSignOffs }) => previous && needsNewSignOffs) &&
          footnote.sources.some(({ needsNewSignOffs }) => !needsNewSignOffs),
      ),
    };
    for (const [kind, look] of Object.entries(kinds)) {
      test(kind, () => expect(look(getPair())).not.toEqual([]));
    }
  });
}

test.describe("the invented pair", () => {
  const pair = buildPair(invented);
  describePair(() => pair);

  test("the files in the repo are up to date (npm run test-drafts writes them)", () => {
    const saved = (name: string) => readFileSync(`tests/fixtures/known-answer/${name}`);
    const parts = (docx: Uint8Array) => Object.entries(unzipSync(docx)).map(([name, bytes]) => [name, strFromU8(bytes)]);
    expect(parts(saved("round-1.docx"))).toEqual(parts(pair.round1));
    expect(parts(saved("round-2.docx"))).toEqual(parts(pair.round2));
    expect(JSON.parse(saved("answer-key.json").toString())).toEqual(pair.key);
  });

  test("the key gives the sentence and ATL of every footnote", () => {
    for (const [docx, { footnotes }] of [[pair.round1, pair.key.round1], [pair.round2, pair.key.round2]] as const) {
      expect(readDraft(docx).footnotes.map(({ fullSentence }) => fullSentence)).toEqual(footnotes.map(({ sentence }) => sentence));
      expect(readAll(docx, footnotes.map(({ sentence }) => sentence!)).map(({ atl }) => atl)).toEqual(footnotes.map(({ atl }) => atl));
    }
  });
});
