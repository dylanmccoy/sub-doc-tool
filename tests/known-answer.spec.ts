import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { readDraft } from "../src/draft-reader";
import type { AnsweredFootnote, KnownAnswerPair } from "./known-answer/answer-key";
import { findLocalArticle, makeFullLengthPair, splitWhenCertain } from "./known-answer/full-length";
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

  test("every comment's mark is in the text, with replies after the comment they answer, as Word needs", () => {
    const { round1, round2, key } = getPair();
    for (const [docx, { comments }] of [[round1, key.round1], [round2, key.round2]] as const) {
      const ids = (part: string, name: string, attribute: string) =>
        Array.from(parsePart(docx, part).getElementsByTagName(name)).map((el) => el.getAttribute(attribute));
      const written = ids("word/comments.xml", "w:comment", "w:id");
      const marks = ids("word/document.xml", "w:commentReference", "w:id");
      expect([...marks].sort()).toEqual([...written].sort());
      const place = (durableId: string) => marks.indexOf(written[comments.findIndex((comment) => comment.durableId === durableId)]!);
      for (const { durableId, replyTo } of comments) if (replyTo) expect(place(durableId)).toBeGreaterThan(place(replyTo));
    }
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

test.describe("the full-length pair lists sources one by one only when it is plain where each one ends", () => {
  const cases: [btl: string, sources: string[] | undefined][] = [
    ["Lantern Act 1802, s 4.", ["Lantern Act 1802, s 4."]],
    ["See, eg Lamp (n 3) para 4; Wick (n 5).", ["See, eg Lamp (n 3) para 4;", "Wick (n 5)."]],
    ["Lamp (n 3) 4; cf Wick (n 5) 6.", ["Lamp (n 3) 4;", "cf Wick (n 5) 6."]],
    ["Lamp (oil; wax) 4; Wick 5.", ["Lamp (oil; wax) 4;", "Wick 5."]],
    ["Doe, 'Why Tax Lamps?' (1802) 4; Lamp Order, Art. 17.", ["Doe, 'Why Tax Lamps?' (1802) 4;", "Lamp Order, Art. 17."]],
    ["Doe, 'Others' Lamps' (1802) 4; Wick 5.", ["Doe, 'Others' Lamps' (1802) 4;", "Wick 5."]],
    ["Doe, 'Lamps; Wicks' (1802) 4.", undefined],
    ["Lamp (n 3) [16]. cf Wick (n 5) 6.", undefined],
    ["Lamps glowed. See Wick (n 5) 6.", undefined],
    ["Lamps glowed in two ways: (a) brightly (Wick (n 5)); (b) dimly (Oil (n 6)).", undefined],
    ["Lamps glowed in Lamp (n 3); and dimmed in Wick (n 5).", undefined],
    ["On lamps see Lamp (n 3); Wick (n 5).", undefined],
    ["Lamp (n 3; Wick (n 5).", undefined],
  ];
  for (const [btl, sources] of cases) test(btl, () => expect(splitWhenCertain(btl)).toEqual(sources));
});

test.describe("the full-length pair, made from the local article", () => {
  const article = findLocalArticle();
  test.skip(!article, "The article isn't on this computer.");
  let pair: KnownAnswerPair | undefined;
  describePair(() => (pair ??= makeFullLengthPair(article!)));
});
