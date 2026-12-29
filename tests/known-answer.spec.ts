import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { readDraft } from "../src/draft-reader";
import { append, pieces, type FormatSpan, type FormattedText } from "../src/formatted-text";
import type { AnsweredFootnote, KnownAnswerPair } from "./known-answer/answer-key";
import { findLocalArticle, makeFullLengthPair, privateFolder, splitWhenCertain } from "./known-answer/full-length";
import { invented } from "./known-answer/invented";
import { buildPair } from "./known-answer/markup";
import { parsePart, readComments, readFootnotes, textOf } from "./known-answer/read-draft-text";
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

  test("the tool never divides a source, and its sources put back together are the BTL with its formatting", () => {
    const { round1, round2, key } = getPair();
    const answers = [key.round1.footnotes, key.round2.footnotes.map((footnote) => ({ ...footnote, sources: texts(footnote) }))];
    [round1, round2].forEach((docx, round) => {
      readDraft(docx).footnotes.forEach(({ number, btl, formats, sources }, i) => {
        const whole: FormattedText = { text: "", formats: [] };
        for (const source of sources) for (const { text, format } of pieces(source)) append(whole, text, format);
        expect(whole, `round ${round + 1}, footnote ${number}`).toEqual({ text: btl, formats: formats.btl });
        const answer = answers[round]![i]!;
        if (answer.sourcesUncertain) return;
        const ends = (all: string[]) => all.map((_, n) => all.slice(0, n + 1).join(" ").length);
        const seen = sources.map(({ text }) => text.trim());
        expect(ends(answer.sources), `round ${round + 1}, footnote ${number}`).toEqual(expect.arrayContaining(ends(seen)));
      });
    });
  });

  test("every round 1 footnote is matched once or deleted", () => {
    const { key } = getPair();
    const accountedFor = [...key.round2.footnotes.flatMap(({ previous }) => previous), ...key.deleted.map(({ number }) => number)];
    expect(accountedFor.sort((a, b) => a - b)).toEqual(key.round1.footnotes.map(({ number }) => number));
  });

  test("every article comment's mark is in the text, with replies after the comment they answer, as Word needs", () => {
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

  test("the key gives every article comment as the draft has it, under each footnote whose sentence it touches", () => {
    const { round1, round2, key } = getPair();
    for (const [docx, { comments }] of [[round1, key.round1], [round2, key.round2]] as const) {
      const sentences = readDraft(docx).footnotes.map(({ fullSentence }) => fullSentence);
      const attached = readFootnotes(docx).map(({ paragraph, offset }, i) => {
        const text = textOf(paragraph);
        const start = text.lastIndexOf(sentences[i]!, offset);
        return { paragraph: text, start, end: start + sentences[i]!.length };
      });
      const seen = readComments(docx).map(({ paragraph, from, to, ...comment }) => ({
        ...comment,
        words: paragraph.slice(from, to),
        footnotes: attached.flatMap((s, i) => (s.paragraph === paragraph && s.start <= to && from <= s.end ? [i + 1] : [])),
      }));
      expect(comments).toEqual(seen);
    }
  });

  test("Unsure is fine only where the edit really is ambiguous, and names the footnote it may match", () => {
    const { round1, round2, key } = getPair();
    const words = (text: string): string[] => text.match(/[\p{L}\p{N}]+/gu) ?? [];
    const alike = (a: string, b: string) => {
      const shared = words(a).filter((word) => words(b).includes(word)).length;
      return (2 * shared) / (words(a).length + words(b).length);
    };
    const [before, after] = [readDraft(round1).footnotes, readDraft(round2).footnotes];
    const ambiguous = key.round2.footnotes.filter(({ orUnsure }) => orUnsure);
    expect(ambiguous).not.toEqual([]);
    for (const { number, orUnsure } of ambiguous) {
      const [now, old] = [after[number - 1]!, before[orUnsure!.previous[0]! - 1]!];
      const [btl, sentence] = [alike(now.btl, old.btl), alike(now.fullSentence, old.fullSentence)];
      expect(btl, `footnote ${number}: the BTL is too alike to be ambiguous`).toBeLessThan(0.8);
      // With a completely new BTL, the spec calls it Changed if the sentence is the same.
      if (btl < 0.3) expect(sentence, `footnote ${number}: the sentence is too alike to be ambiguous`).toBeLessThan(0.8);
    }
  });

  test("an Unsure answer matches each source too, and never misses one whose text is the same", () => {
    const { key } = getPair();
    for (const { number, orUnsure, sources } of key.round2.footnotes) {
      if (!orUnsure) continue;
      expect(orUnsure.sources, `footnote ${number}`).toHaveLength(sources.length);
      const oldText = (place: { footnote: number; source: number }) => key.round1.footnotes[place.footnote - 1]!.sources[place.source - 1]!;
      const old = orUnsure.previous.flatMap((footnote) => key.round1.footnotes[footnote - 1]!.sources.map((_, i) => ({ footnote, source: i + 1 })));
      sources.forEach(({ text }, i) => {
        const match = orUnsure.sources[i]!;
        if (match) expect(old).toContainEqual(match);
        const same = old.find((place) => withoutEnding(oldText(place)) === withoutEnding(text));
        if (same) expect(match, `footnote ${number}, source ${i + 1}`).toEqual(same);
      });
    }
  });

  test("no two paragraphs in the footnotes share an ID", () => {
    const { round2 } = getPair();
    const ids = Array.from(parsePart(round2, "word/footnotes.xml").getElementsByTagName("w:p")).flatMap((p) => p.getAttribute("w14:paraId") ?? []);
    expect(new Set(ids).size).toBe(ids.length);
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
    const matchedSources = (footnote: AnsweredFootnote) => footnote.sources.flatMap((source) => source.previous ?? []);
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
      "a rewritten footnote": labeled("Changed", (footnote) => oneToOne(footnote) && matchedSources(footnote).length === 0),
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
      "a reply and a resolved article comment": ({ key: { round2 } }) =>
        round2.comments.some(({ replyTo }) => replyTo) ? round2.comments.filter(({ resolved }) => resolved) : [],
      "tracked insertions": tracked("ins"),
      "tracked deletions": tracked("del"),
      "tracked formatting": tracked("rPrChange"),
      "a source added within a footnote": labeled("Changed", (footnote) => matchedSources(footnote).length > 0 && matchedSources(footnote).length < footnote.sources.length),
      "a source removed within a footnote": labeled(
        "Changed",
        (footnote, pair) => !wasSplit(footnote, pair) && matchedSources(footnote).length > 0 && matchedSources(footnote).length < oldTexts(pair, footnote).length,
      ),
      "sources reordered within a footnote": labeled("Changed", (footnote) => {
        const order = matchedSources(footnote).map(({ source }) => source);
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

  test("the tool reads the same formatting in the ATL, the BTL and the full sentence", () => {
    // The tool's formatting for each character, written the way read-draft-text.ts writes it.
    const formatOf = (text: string, spans: FormatSpan[]) =>
      Array.from(text, (_, at) => {
        const { bold, italic, underline, smallCaps, position } = spans.find(({ start, end }) => start <= at && at < end)?.format ?? {};
        const names = [italic && "i=on", bold && "b=on", underline && `u=${underline}`, smallCaps && "smallCaps=on", position && `vertAlign=${position}`];
        return names.filter(Boolean).join(" ");
      });
    let formatted = 0;
    for (const docx of [pair.round1, pair.round2]) {
      const seen = readFootnotes(docx);
      readDraft(docx).footnotes.forEach(({ atl, fullSentence, btl, formats }, i) => {
        const { paragraph, offset, btl: note } = seen[i]!;
        const inParagraph = (words: string) => {
          const start = textOf(paragraph).lastIndexOf(words, offset);
          return paragraph.slice(start, start + words.length).map(({ format }) => format);
        };
        expect(formatOf(btl, formats.btl)).toEqual(note.map(({ format }) => format));
        expect(formatOf(atl, formats.atl)).toEqual(inParagraph(atl));
        expect(formatOf(fullSentence, formats.fullSentence)).toEqual(inParagraph(fullSentence));
        formatted += formats.btl.length + formats.atl.length;
      });
    }
    expect(formatted).toBeGreaterThan(20);
  });

  test("the tool divides the footnotes that show what they cite, and keeps the others whole", () => {
    // Most of the others are like "Patrol Log 10 (1842); Night Watch Returns 6 (1843)", which could be a list of numbers.
    const drafts = [
      { docx: pair.round1, answers: pair.key.round1.footnotes.map(({ sources }) => sources), divided: [3, 16, 35] },
      { docx: pair.round2, answers: pair.key.round2.footnotes.map(texts), divided: [4, 15, 36] },
    ];
    for (const { docx, answers, divided } of drafts) {
      const expected = answers.map((sources, i) => (divided.includes(i + 1) ? sources : [sources.join(" ")]));
      expect(readDraft(docx).footnotes.map(({ sources }) => sources.map(({ text }) => text.trim()))).toEqual(expected);
    }
  });

  test("the key gives the sentence and ATL of every footnote", () => {
    for (const [docx, { footnotes }] of [[pair.round1, pair.key.round1], [pair.round2, pair.key.round2]] as const) {
      expect(readDraft(docx).footnotes.map(({ fullSentence, atl }) => [fullSentence, atl])).toEqual(
        footnotes.map(({ sentence, atl }) => [sentence, atl]),
      );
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
    ["Lamp Act 1802, s 4; which was later repealed.", undefined],
    ["Lamp Act 1802; emphasis added.", undefined],
    ["On lamps see Lamp (n 3); Wick (n 5).", undefined],
    ["Lamp (n 3; Wick (n 5).", undefined],
  ];
  for (const [btl, sources] of cases) test(btl, () => expect(splitWhenCertain(btl)).toEqual(sources));
});

test("looking for the local article passes over files it can't read, such as the one Word makes while a file is open", () => {
  const folder = mkdtempSync(join(tmpdir(), "articles-"));
  try {
    writeFileSync(join(folder, "~$article.docx"), "Editor A");
    writeFileSync(join(folder, "notes.docx"), "not a Word file");
    expect(findLocalArticle(folder)).toBeUndefined();
    expect(findLocalArticle(join(folder, "missing"))).toBeUndefined();
  } finally {
    rmSync(folder, { recursive: true });
  }
});

test("without Git, the private folder is looked for in the current folder", () => {
  const before = process.env.GIT_DIR;
  process.env.GIT_DIR = join(tmpdir(), "no-such-repository");
  try {
    expect(privateFolder()).toBe("private");
  } finally {
    if (before === undefined) delete process.env.GIT_DIR;
    else process.env.GIT_DIR = before;
  }
});

test.describe("the full-length pair, made from the local article", () => {
  const article = findLocalArticle();
  test.skip(!article, "The article isn't on this computer.");
  let pair: KnownAnswerPair | undefined;
  describePair(() => (pair ??= makeFullLengthPair(article!)));
});
