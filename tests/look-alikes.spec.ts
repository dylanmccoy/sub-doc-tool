import { expect, test } from "@playwright/test";
import type { Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { gone, tracked } from "./fixtures/tracked-shapes";
import { addComments, commentEnd, commentStart, type CommentToWrite } from "./known-answer/comments";
import { CommentedFile, sayIn, tidyComments } from "./support/comment-in-word";
import { editPart } from "./support/edit-word";
import { readShownComments } from "./support/read-comments";

/** Comments of one editor in one minute with the same words. What tells them apart is where they are. */
const cite = (id: number, more: Partial<CommentToWrite> = {}): CommentToWrite => ({ id, durableId: `1000000${id}`, author: "Editor A", date: "2026-01-05T10:00:00Z", text: "Cite?", resolved: false, ...more });
const on = (id: number, ...content: string[]) => commentStart(id) + content.join("") + commentEnd(id);
const NOTES = { 1: "See Doe, Oils 5 (1803).", 2: "Moss, Tar 7 (1805).", 3: "Reed, Wax 8 (1806)." };
const draftWith = (body: string, ...comments: CommentToWrite[]) => addComments(buildDraft({ body, footnotes: NOTES }), comments);
const LAMPS = (words = t("Lamps")) => p(words, t(" glow now."), fn(1));
const OIL = (words = t("Oil")) => p(words, t(" burns."), fn(2));
const WAX = (words = t("Wax")) => p(words, t(" melts."), fn(3));
const LAMPS_1 = LAMPS(on(1, t("Lamps")));
const OIL_2 = OIL(on(2, t("Oil")));

const withoutIds = (draft: Uint8Array) => editPart(draft, "word/commentsIds.xml", (xml) => xml.replace(/<w16cid:commentId .*?\/>/g, ""));
const undated = (draft: Uint8Array) => editPart(draft, "word/comments.xml", (xml) => xml.replace(/ w:date="[^"]*"/g, ""));
const next = (previousSubDoc: Uint8Array, draft: Uint8Array) => createSubDoc({ draft, previousSubDoc });
/** Versions before 0.18.0 recorded only the IDs. */
const asOlder = (subDoc: Uint8Array) =>
  editPart(subDoc, "customXml/item1.xml", (xml) =>
    xml.replace(/("comments":)(\[.*?\])(?=,"(?:newComments|otherCommentLines)"|\}<)/s, (_, name: string, all: string) => name + JSON.stringify((JSON.parse(all) as Record<string, unknown>[]).map(({ id, from, articleIds }) => ({ id, from, articleIds })))),
  );
/** Each comment with what is under it. */
function threads(subDoc: Uint8Array): string[] {
  const result: string[] = [];
  for (const { entry, on: words, author, text, replyTo } of readShownComments(subDoc)) {
    if (replyTo === undefined) result.push(`${entry} ${words} | ${author === "Editor A" ? "" : `${author}: `}${text.join(" / ")}`);
    else result[result.length - 1] += ` -> ${text.join(" / ")}`;
  }
  return result.sort();
}
function listed(subDoc: Uint8Array): string[] {
  const xml = strFromU8(unzipSync(subDoc)["word/document.xml"]!);
  const rows = xml.slice(xml.indexOf(">New article comments<"), xml.indexOf(">All footnotes<")).match(/<w:tr>.*?<\/w:tr>/gs) ?? [];
  return rows.slice(1).map((row) => (row.match(/<w:tc>.*?<\/w:tc>/gs) ?? []).map((one) => one.replace(/<[^>]*>/g, "")).join(" | "));
}
/** Answers the first and the second “Cite?”, or whatever they say, each with its own words. */
function answerBoth(subDoc: Uint8Array, text = "Cite?"): Uint8Array {
  const file = sayIn(subDoc, { text: "To the first", replyTo: text }, { text: "To the second", replyTo: text });
  const paraIds = Array.from(strFromU8(unzipSync(file)["word/comments.xml"]!).matchAll(/<w:comment .*?<\/w:comment>/gs), ([xml]) => ({ says: xml.replace(/<[^>]*>/g, ""), id: /w14:paraId="(\w+)"/.exec(xml)![1]! }));
  const second = paraIds.filter(({ says }) => says === text)[1]!.id;
  const answer = paraIds.find(({ says }) => says === "To the second")!.id;
  return editPart(file, "word/commentsExtended.xml", (xml) => xml.replace(new RegExp(`(w15:paraId="${answer}" w15:paraIdParent=")\\w+`), `$1${second}`));
}
const answerEach = (subDoc: Uint8Array) => sayIn(subDoc, { text: "To the first", replyTo: "Cite?", after: "FN 1 ATL" }, { text: "To the second", replyTo: "Cite?", after: "FN 2 ATL" });
const GONE = "sub-doc-tool: Someone answered an article comment that the tool didn't find on this footnote in the round 2 draft. In round 1, it said: / Editor A: Cite?";
const UNCLEAR = "sub-doc-tool: Someone answered an article comment that looks the same as one on this footnote in the round 2 draft, but the tool can't tell whether it is that one. In round 1, it said: / Editor A: Cite?";

test.describe("article comments that look the same go by where they are", () => {
  const both = draftWith(LAMPS_1 + OIL_2 + WAX(), cite(1), cite(2));
  const second = draftWith(LAMPS() + OIL_2 + WAX(), cite(2));
  const pasted = draftWith(LAMPS() + OIL_2 + WAX(), cite(2, { durableId: "10000009" }));

  test("when the first is gone, the answer to the second stays with it", () => {
    for (const [name, one, two] of [["no IDs", withoutIds(both), withoutIds(second)], ["no IDs or times", undated(withoutIds(both)), undated(withoutIds(second))], ["a new ID", both, pasted]] as const) {
      const { subDoc } = next(answerEach(createSubDoc({ draft: one }).subDoc), two);
      expect(threads(subDoc), name).toEqual([`FN 1 Lamps glow now. | ${GONE} -> To the first`, "FN 2 Oil | Cite? -> To the second"]);
      expect(listed(subDoc), name).toEqual([]);
      expect(threads(next(subDoc, two).subDoc), name).toEqual(threads(subDoc));
    }
  });

  test("when the footnotes change places", () => {
    const { subDoc } = next(answerEach(createSubDoc({ draft: withoutIds(both) }).subDoc), withoutIds(draftWith(OIL_2 + LAMPS_1 + WAX(), cite(1), cite(2))));
    expect(threads(subDoc)).toEqual(["FN 1 Oil | Cite? -> To the second", "FN 2 Lamps | Cite? -> To the first"]);
  });

  test("in one entry, by their words", () => {
    const line = (first: string, last: string) => p(first, t(" and "), last, t(" glow."), fn(1)) + OIL() + WAX();
    const one = withoutIds(draftWith(line(on(1, t("Lamps")), on(2, t("lights"))), cite(1), cite(2)));
    const two = withoutIds(draftWith(line(t("Lamps"), on(2, t("lights"))), cite(2)));
    expect(threads(next(answerBoth(createSubDoc({ draft: one }).subDoc), two).subDoc)).toEqual([`FN 1 Lamps and lights glow. | ${GONE} -> To the first`, "FN 1 lights | Cite? -> To the second"]);
  });

  test("under Other article comments, and between that and an entry", () => {
    const line = (first: string, last: string) => OIL() + p(first, t(" and "), last, t(" are here."));
    const one = withoutIds(draftWith(line(on(1, t("Nobody")), on(2, t("nothing"))), cite(1), cite(2)));
    const { subDoc } = next(answerBoth(createSubDoc({ draft: one }).subDoc), withoutIds(draftWith(line(t("Nobody"), on(2, t("nothing"))), cite(2))));
    expect(threads(subDoc)[0]).toBe("Other article comments nothing | Cite? -> To the second");
    expect(threads(subDoc)[1]).toContain("that the tool didn't find in the round 2 draft. In round 1, it said: / Editor A: Cite? -> To the first");
    const uncited = p(on(2, t("Nobody")), t(" is here."));
    const mixed = withoutIds(draftWith(LAMPS_1 + uncited, cite(1), cite(2)));
    expect(threads(next(answerBoth(createSubDoc({ draft: mixed }).subDoc), withoutIds(draftWith(LAMPS() + uncited, cite(2)))).subDoc)).toEqual([`FN 1 Lamps glow now. | ${GONE} -> To the first`, "Other article comments Nobody | Cite? -> To the second"]);
  });

  test("replies go by their discussion", () => {
    const yes = (id: number, to: string) => cite(id, { text: "Yes", author: "Editor A", replyTo: to });
    const line = (first: string, last: string) => p(first, t(" and "), last, t(" glow."), fn(1)) + OIL() + WAX();
    const [which, why] = [cite(1, { text: "Which?" }), cite(2, { text: "Why?" })];
    const one = withoutIds(draftWith(line(on(1, on(3, t("Lamps"))), on(2, on(4, t("lights")))), which, why, yes(3, "10000001"), yes(4, "10000002")));
    const two = withoutIds(draftWith(line(on(1, t("Lamps")), on(2, on(4, t("lights")))), which, why, yes(4, "10000002")));
    const { subDoc } = next(sayIn(createSubDoc({ draft: one }).subDoc, { text: "A", replyTo: "Which?" }, { text: "B", replyTo: "Why?" }), two);
    expect(threads(subDoc)).toEqual(["FN 1 Lamps | Which? -> In round 1, this discussion also had these comments. They were edited or deleted in the article after that: / Editor A: Yes -> A", "FN 1 lights | Why? -> Yes -> B"]);
    expect(listed(subDoc)).toEqual([]);
  });

  test("an answer in a copied row goes to the comment of that row", () => {
    const copyOf = (draft: Uint8Array, words: string, say: string) => {
      const file = new CommentedFile(createSubDoc({ draft }).subDoc);
      file.copy(file.find("tr", words, "FN 1 ATL"));
      return file.say({ text: "On the copy", replyTo: say, after: ["FN 2 ATL", "FN 2 ATL"] }).save();
    };
    expect(threads(next(copyOf(both, "Oil burns.", "Cite?"), both).subDoc)).toEqual(["FN 1 Lamps | Cite?", "FN 2 Oil | Cite? -> On the copy"]);
    // If both are on the same words, nothing shows which one was copied.
    const alike = draftWith(LAMPS_1 + p(on(2, t("Lamps")), t(" burn."), fn(2)) + WAX(), cite(1), cite(2));
    expect(threads(next(copyOf(alike, "Lamps burn.", "Cite?"), alike).subDoc)).toEqual(["FN 1 Lamps | Cite?", `FN 2 Lamps burn. | ${UNCLEAR} -> On the copy`, "FN 2 Lamps | Cite?"]);
  });

  test("an answer in a copied row whose original was deleted goes to the comment that was on the same words", () => {
    const moveRows = (subDoc: Uint8Array, ...rows: [words: string, after: string][]) => {
      const file = new CommentedFile(subDoc);
      for (const [words, after] of rows) {
        const row = file.find("tr", words, after);
        file.copy(row);
        file.remove(row);
      }
      return file.save();
    };
    const line = p(on(1, t("Lamps")), t(" and "), on(2, t("lights")), t(" glow."), fn(1)) + OIL() + WAX();
    const one = draftWith(line, cite(1), cite(2));
    const copied = moveRows(answerBoth(createSubDoc({ draft: one }).subDoc), ["Lamps and lights glow.", "FN 1"]);
    for (const draft of [one, withoutIds(one)]) expect(threads(next(copied, draft).subDoc)).toEqual(["FN 1 Lamps | Cite? -> To the first", "FN 1 lights | Cite? -> To the second"]);
    // Both are on the same words, in two entries.
    const alike = draftWith(LAMPS_1 + p(on(2, t("Lamps")), t(" burn."), fn(2)) + WAX(), cite(1), cite(2));
    const both = moveRows(answerEach(createSubDoc({ draft: alike }).subDoc), ["Lamps glow now.", "FN 1"], ["Lamps burn.", "FN 1 ATL"]);
    expect(threads(next(both, alike).subDoc)).toEqual(["FN 1 Lamps | Cite? -> To the first", "FN 2 Lamps | Cite? -> To the second"]);
    // On the same words in one entry, nothing shows which is which.
    const twice = draftWith(LAMPS(on(1, on(2, t("Lamps")))) + OIL() + WAX(), cite(1), cite(2));
    const kept = threads(next(moveRows(answerBoth(createSubDoc({ draft: twice }).subDoc), ["Lamps glow now.", "FN 1"]), twice).subDoc);
    expect(kept).toEqual([`FN 1 Lamps glow now. | ${UNCLEAR} -> To the first`, `FN 1 Lamps glow now. | ${UNCLEAR} -> To the second`, "FN 1 Lamps | Cite?", "FN 1 Lamps | Cite?"]);
  });

  test("a copied discussion keeps its replies, also when another one has the same reply", () => {
    const yes = (id: number, to: string) => cite(id, { text: "Yes", replyTo: to });
    const one = draftWith(p(on(1, on(3, t("Lamps"))), t(" and "), on(2, on(4, t("lights"))), t(" glow."), fn(1)) + OIL() + WAX(), cite(1), cite(2), yes(3, "10000001"), yes(4, "10000002"));
    const file = new CommentedFile(answerBoth(createSubDoc({ draft: one }).subDoc));
    const row = file.find("tr", "Lamps and lights glow.", "FN 1");
    file.copy(row);
    file.remove(row);
    expect(threads(next(file.save(), one).subDoc)).toEqual(["FN 1 Lamps | Cite? -> Yes -> To the first", "FN 1 lights | Cite? -> Yes -> To the second"]);
  });

  test("an answer to a note in a copied row stays with the note of the same comment", () => {
    const deletedDim = (words: string) => tracked("del", gone("Dim ")) + t(words);
    const why = cite(2, { text: "Why?", author: "Editor B" });
    const isAnswered = (shown: ReturnType<typeof readShownComments>) => shown.map(({ author, text }) => (author === "sub-doc-tool" ? "note" : text.join()));
    /** Answers the note beside the last comment in a copy of the row, and can delete the original. */
    const answerCopy = (draft: Uint8Array, words: string, after: string, deletes: boolean) => {
      const file = new CommentedFile(createSubDoc({ draft }).subDoc);
      const row = file.find("tr", words, after);
      const copy = file.copy(row);
      const marks = Array.from(copy.getElementsByTagNameNS("*", "commentReference"));
      if (deletes) file.remove(row);
      file.answer(marks.at(-1)!, { text: "On why" });
      return next(file.save(), draft).subDoc;
    };
    for (const deletes of [true, false]) {
      const one = draftWith(p(on(1, on(2, deletedDim("lamps"))), t(" glow."), fn(1)) + OIL() + WAX(), cite(1), why);
      expect(isAnswered(readShownComments(answerCopy(one, "lamps glow.", "FN 1", deletes)))).toEqual(["Cite?", "note", "Why?", "note", "On why"]);
      const two = draftWith(p(on(1, deletedDim("lamps")), t(" glow."), fn(1)) + p(on(2, deletedDim("lamps")), t(" burn."), fn(2)) + WAX(), cite(1), why);
      expect(isAnswered(readShownComments(answerCopy(two, "lamps burn.", "FN 1 ATL", deletes)))).toEqual(["Cite?", "note", "Why?", "note", "On why"]);
    }
  });

  test("comments on exactly the same words go by their replies", () => {
    const reply = (id: number, text: string, to: string) => cite(id, { text, replyTo: to });
    const [first, second] = [on(1, on(3, "")), on(2, on(4, ""))].map((marks) => (words: string) => marks.replace(/(?=<w:commentRangeEnd)/, words)) as [(words: string) => string, (words: string) => string];
    const draft = (words: string, ...comments: CommentToWrite[]) => withoutIds(draftWith(p(words, t(" glow now."), fn(1)) + OIL() + WAX(), ...comments));
    const one = draft(first(second(t("Lamps"))), cite(1), cite(2), reply(3, "Yes", "10000001"), reply(4, "No", "10000002"));
    const swapped = draft(first(second(t("Lamps"))), cite(1), cite(2), reply(3, "No", "10000001"), reply(4, "Yes", "10000002"));
    const answered = answerBoth(createSubDoc({ draft: one }).subDoc);
    for (const two of [one, swapped]) expect(threads(next(answered, two).subDoc)).toEqual(["FN 1 Lamps | Cite? -> No -> To the second", "FN 1 Lamps | Cite? -> Yes -> To the first"]);
    const neither = threads(next(answered, draft(on(1, on(2, t("Lamps"))), cite(1), cite(2))).subDoc);
    expect(neither.filter((one) => one.includes("can't tell whether"))).toHaveLength(2);
  });
});

test.describe("what nothing can settle", () => {
  test("an answer is kept apart, and nothing says that its comment is gone", () => {
    const one = withoutIds(draftWith(LAMPS(on(1, on(2, t("Lamps")))) + OIL() + WAX(), cite(1), cite(2)));
    const two = withoutIds(draftWith(LAMPS_1 + OIL() + WAX(), cite(1)));
    const answered = answerBoth(createSubDoc({ draft: one }).subDoc);
    expect(threads(next(answered, one).subDoc)).toEqual(["FN 1 Lamps | Cite? -> To the first", "FN 1 Lamps | Cite? -> To the second"]);
    const { subDoc } = next(answered, two);
    expect(threads(subDoc)).toEqual([`FN 1 Lamps glow now. | ${UNCLEAR} -> To the first`, `FN 1 Lamps glow now. | ${UNCLEAR} -> To the second`, "FN 1 Lamps | Cite?"]);
    expect(listed(subDoc)).toEqual([]);
    expect(threads(next(subDoc, two).subDoc)).toEqual(threads(subDoc));
  });

  test("the index says which comments may be new", () => {
    const one = draftWith(LAMPS_1 + OIL() + WAX(), cite(1));
    const two = draftWith(LAMPS() + OIL_2 + WAX(on(3, t("Wax"))), cite(2), cite(3));
    expect(listed(next(createSubDoc({ draft: withoutIds(one) }).subDoc, withoutIds(two)).subDoc)).toEqual(["2 | Comment that may be new | Editor A | Cite?", "3 | Comment that may be new | Editor A | Cite?"]);
    // The one that stayed is known, wherever it is in the order.
    const three = draftWith(LAMPS_1 + OIL_2 + WAX(), cite(1), cite(2));
    const only = draftWith(LAMPS() + OIL_2 + WAX(), cite(2));
    expect(listed(next(createSubDoc({ draft: withoutIds(only) }).subDoc, withoutIds(three)).subDoc)).toEqual(["1 | New comment | Editor A | Cite?"]);
    // Without a time, the same words somewhere else can be another comment.
    const bare = (draft: Uint8Array) => undated(withoutIds(draft));
    expect(listed(next(createSubDoc({ draft: bare(one) }).subDoc, bare(only)).subDoc)).toEqual(["2 | Comment that may be new | Editor A | Cite?"]);
  });
});

test.describe("a sub doc from before 0.18.0", () => {
  const both = withoutIds(draftWith(LAMPS_1 + OIL_2 + WAX(), cite(1), cite(2)));

  test("keeps apart two comments that look the same, and knows one that is in two entries", () => {
    const { subDoc } = next(asOlder(answerEach(createSubDoc({ draft: both }).subDoc)), both);
    expect(threads(subDoc)).toEqual(["FN 1 Lamps | Cite? -> To the first", "FN 2 Oil | Cite? -> To the second"]);
    expect(listed(subDoc)).toEqual([]);
    const shared = withoutIds(draftWith(p(t("Lamps "), on(1, t("glow"), fn(1), t(" at")), t(" night"), fn(2), t(".")) + WAX(), cite(1)));
    const again = next(asOlder(answerEach(createSubDoc({ draft: shared }).subDoc)), shared).subDoc;
    expect(threads(again)).toEqual(["FN 1 glow at | Cite? -> To the first", "FN 2 glow at | Cite? -> To the second"]);
    expect(listed(again)).toEqual([]);
  });

  test("doesn't claim more than it knows about comments whose words it can't compare", () => {
    const why = (text: string) => draftWith(LAMPS_1 + OIL() + WAX(), cite(1, { text }));
    const made = asOlder(createSubDoc({ draft: why("Why?") }).subDoc);
    const deleted = editPart(
      editPart(made, "word/document.xml", (xml) => xml.replace(/<w:commentRange(?:Start|End)[^>]*>|<w:r><w:commentReference[^>]*><\/w:r>/g, "")),
      "word/comments.xml",
      (xml) => xml.replace(/<w:comment .*<\/w:comment>/s, ""),
    );
    expect(listed(next(deleted, why("Cut this?")).subDoc)).toEqual(["1 | Comment that may be edited | Editor A | Cut this?"]);
    // Someone edited it in the sub doc, not in the article.
    expect(listed(next(editPart(made, "word/comments.xml", (xml) => xml.replace(">Why?<", ">Why now?<")), why("Why?")).subDoc)).toEqual(["1 | Comment that may be edited | Editor A | Why?"]);
    const noId = asOlder(createSubDoc({ draft: withoutIds(why("Why?")) }).subDoc);
    const lost = editPart(noId, "word/comments.xml", (xml) => xml.replace(/<w:comment .*<\/w:comment>/s, ""));
    const bare = editPart(lost, "word/document.xml", (xml) => xml.replace(/<w:commentRange(?:Start|End)[^>]*>|<w:r><w:commentReference[^>]*><\/w:r>/g, ""));
    expect(listed(next(bare, withoutIds(why("Why?"))).subDoc)).toEqual(["1 | Comment that may be new | Editor A | Why?"]);
  });
});

test("sub doc comments that look the same are both kept when a tracked change deletes the row of one", () => {
  const draft = draftWith(LAMPS_1 + OIL() + WAX(), cite(1));
  for (const [first, last] of [["Lamps glow now.", "Oil burns."], ["No proof yet", "No proof yet"]] as const) {
    const plain = createSubDoc({ draft: draftWith(LAMPS() + OIL() + WAX(), cite(1)) }).subDoc;
    const file = new CommentedFile(sayIn(plain, { text: "Check", on: first, after: "FN 1 ATL" }, { text: "Check", on: last, after: "FN 2 ATL" }));
    const row = file.find("tr", "Oil burns.", "FN 1 ATL");
    const deletion: Element = file.document.createElementNS(row.namespaceURI!, "w:del");
    deletion.setAttributeNS(row.namespaceURI!, "w:id", "900");
    row.getElementsByTagNameNS(row.namespaceURI!, "trPr")[0]!.appendChild(deletion);
    expect(readShownComments(next(file.save(), draft).subDoc).filter(({ author }) => author === "Ana Lark").map(({ entry }) => entry)).toEqual(["FN 1", "FN 2"]);
  }
});

test.describe("without the information that the tool stores", () => {
  const lost = (subDoc: Uint8Array) => editPart(subDoc, "customXml/item1.xml", (xml) => xml.replace(/>[^<]+</, ">damaged<"));
  const both = draftWith(LAMPS_1 + OIL_2 + WAX(), cite(1), cite(2));
  const second = draftWith(LAMPS() + OIL_2 + WAX(), cite(2));
  const answered = (draft: Uint8Array) => lost(answerEach(createSubDoc({ draft }).subDoc));
  const kept = "Unplaced Lamps | Cite? -> To the first";

  test("each answer stays with its comment, and one whose comment is gone keeps it under “Unplaced”", () => {
    const [first, other] = ["FN 1 Lamps | Cite? -> To the first", "FN 2 Oil | Cite? -> To the second"];
    for (const edit of [(draft: Uint8Array) => draft, withoutIds]) {
      expect(threads(next(answered(edit(both)), edit(both)).subDoc)).toEqual([first, other]);
      const third = next(answered(edit(both)), edit(second)).subDoc;
      expect(threads(third)).toEqual([other, kept]);
      expect(threads(next(third, edit(second)).subDoc)).toEqual([other, kept]);
      // It still isn't the article's when the article has one like it again.
      expect(threads(next(third, edit(both)).subDoc)).toEqual(["FN 1 Lamps | Cite?", other, kept]);
      const edited = draftWith(LAMPS_1 + OIL_2 + WAX(), cite(1, { text: "Cite this?" }), cite(2));
      expect(threads(next(answered(edit(both)), edit(edited)).subDoc)).toEqual(["FN 1 Lamps | Cite this?", other, kept]);
    }
  });

  test("a kept one doesn't become the article's when someone copies it to an entry, or when its ID is gone", () => {
    for (const [edit, isMoved] of [[(draft: Uint8Array) => draft, true], [(draft: Uint8Array) => draft, false], [withoutIds, true]] as const) {
      const file = new CommentedFile(next(answered(edit(both)), edit(second)).subDoc);
      // Everything of the old sub doc is under “Unplaced” at the end.
      const line = Array.from(file.document.getElementsByTagNameNS("*", "tr")).filter((el) => /FN 1 ATL.*Lamps glow now\./s.test(el.textContent!)).at(-1)!;
      const row = file.find("tr", "Oil burns.", "FN 1 ATL");
      file.copy(line, row.nextSibling as Element | null, row.parentNode as Element);
      if (isMoved) file.remove(line);
      const fourth = threads(next(file.save(), edit(second)).subDoc);
      const own = "FN 2 Lamps | Cite? -> To the first";
      expect(fourth.sort()).toEqual(["FN 2 Oil | Cite? -> To the second", own, ...(isMoved ? [] : [kept])].sort());
    }
    const withoutAny = withoutIds(next(answered(both), second).subDoc);
    expect(threads(next(withoutAny, second).subDoc)).toEqual(["FN 2 Oil | Cite? -> To the second", kept]);
  });

  test("on the same words, only the ID shows which is which", () => {
    const [one, two] = [p(on(1, t("Lamps")), t(" glow."), fn(1)), p(on(2, t("Lamps")), t(" burn."), fn(2))];
    const [draft, left] = [draftWith(one + two + WAX(), cite(1), cite(2)), draftWith(p(t("Lamps glow."), fn(1)) + two + WAX(), cite(2))];
    const [apart, ...rest] = threads(next(answered(draft), left).subDoc).reverse();
    expect(rest).toEqual(["FN 2 Lamps | Cite? -> To the second"]);
    expect(apart).toMatch(/^Unplaced .*can't tell whether it is that one.* -> To the first$/);
    const unclear = threads(next(answered(withoutIds(draft)), withoutIds(left)).subDoc);
    expect(unclear[0]).toBe("FN 2 Lamps | Cite?");
    expect(unclear.slice(1).map((one) => one.replace(/^.*can't tell whether it is that one.* -> /, ""))).toEqual(["To the first", "To the second"]);
  });

  test("an answer to a note stays under “Unplaced”, and doesn't move to a note that says the same", () => {
    const dim = (id: number, more: string, note: number) => p(on(id, tracked("del", gone("Dim ")), t("lamps")), t(more), fn(note));
    const draft = draftWith(dim(1, " glow.", 1) + dim(2, " burn.", 2) + WAX(), cite(1), cite(2, { text: "Why?" }));
    const file = new CommentedFile(createSubDoc({ draft }).subDoc);
    file.answer(Array.from(file.document.getElementsByTagNameNS("*", "commentReference"))[1]!, { text: "On the note" });
    let subDoc = lost(file.save());
    for (let round = 0; round < 3; round++) {
      subDoc = next(subDoc, draft).subDoc;
      const answer = readShownComments(subDoc).filter(({ text }) => text.join() === "On the note");
      expect(answer.map(({ entry }) => entry)).toEqual(["Unplaced"]);
    }
  });
});

test("a copied note whose comment was deleted isn't taken for the note of another comment", () => {
  const dim = (id: number, more: string, note: number) => p(on(id, tracked("del", gone("Dim ")), t("lamps")), t(more), fn(note));
  const draft = draftWith(dim(1, " glow.", 1) + dim(2, " burn.", 2) + WAX(), cite(1), cite(2, { text: "Why?" }));
  const file = new CommentedFile(createSubDoc({ draft }).subDoc);
  const row = file.find("tr", "lamps burn.", "FN 1 ATL");
  const copy = file.copy(row);
  file.remove(row);
  const [comment, note] = Array.from(copy.getElementsByTagNameNS("*", "commentReference"));
  file.answer(note!, { text: "On the note" });
  comment!.parentNode!.removeChild(comment!);
  const { subDoc } = next(tidyComments(file.save()), draft);
  const shown = threads(subDoc).filter((one) => one.includes("On the note"));
  expect(shown).toHaveLength(1);
  expect(shown[0]).toMatch(/^FN 2 .*note beside an article comment, but the tool can't tell which comment that was/);
  expect(shown[0]).not.toMatch(/Cite|didn't find/);
});

test("an answer in a copied row goes to no comment on other words", () => {
  const draft = draftWith(LAMPS_1 + OIL_2 + WAX(), cite(1), cite(2));
  const file = new CommentedFile(answerEach(createSubDoc({ draft }).subDoc));
  const row = file.find("tr", "Oil burns.", "FN 1 ATL");
  const copy = file.copy(row);
  file.remove(row);
  // Someone typed over the words in the copy.
  const words = Array.from(copy.getElementsByTagNameNS("*", "t")).find((el) => el.textContent === "Oil")!;
  words.textContent = "Tar";
  const { subDoc } = next(file.save(), draft);
  expect(threads(subDoc).filter((one) => one.includes("To the second"))).toEqual([expect.stringMatching(/^FN 2 .*can't tell whether it is that one/)]);
});

test.describe("a comment on a sentence with two footnotes", () => {
  const draft = draftWith(p(t("Lamps "), on(1, t("glow"), fn(1), t(" and oil burns.")), fn(2)) + WAX(), cite(1));
  const without = (previousSubDoc?: Uint8Array) => createSubDoc({ draft, showFullSentence: false, ...(previousSubDoc && { previousSubDoc }) }).subDoc;

  test("the stored information has the words that the sub doc shows", () => {
    for (const showFullSentence of [true, false]) {
      const { subDoc } = createSubDoc({ draft, showFullSentence });
      const recorded = readSubDoc(subDoc).record.comments!.filter(({ from }) => from === "article").map(({ place }) => place!.shown ?? place!.words);
      expect(recorded).toEqual(readShownComments(subDoc).filter(({ author }) => author === "Editor A").map((one) => one.on));
    }
  });

  test("an answer stays with it in a copied row when full sentences are off", () => {
    for (const heading of ["FN 1", "FN 2"]) {
      const file = new CommentedFile(without());
      file.say({ text: "Mine", replyTo: "Cite?", after: `${heading} ATL` });
      const row = file.find("tr", `${heading} ATL`);
      file.copy(row);
      file.remove(row);
      const shown = readShownComments(without(file.save()));
      expect(shown.filter(({ replyTo }) => replyTo).map(({ entry, text, replyTo }) => [entry, replyTo, text.join()])).toEqual([[heading, "Cite?", "Mine"]]);
    }
  });

  test("without the stored information, an answer goes to no comment on other words", () => {
    const [LAMPS, TAR] = [cite(1), cite(2)];
    const oil = t(" and oil burns.");
    const tar = [on(2, t("Tar")), t(" drips."), fn(3)] as const;
    const first = draftWith(p(on(1, t("Lamps")), t(" glow"), fn(1), oil, fn(2), t(" "), ...tar) + WAX(), LAMPS, TAR);
    const made = createSubDoc({ draft: first, showFullSentence: false }).subDoc;
    const lost = editPart(answerEach(made), "customXml/item1.xml", (xml) => xml.replace(/>[^<]+</, ">damaged<"));
    // The comment on "Lamps" is gone, and the alike one on "Tar" is in the same sentence as FN 2 now.
    const second = draftWith(p(...tar, oil, fn(2)) + WAX(), TAR);
    const shown = readShownComments(next(lost, second).subDoc);
    expect(shown.filter(({ entry, author }) => entry !== "Unplaced" && author === "Ana Lark")).toEqual([]);
    expect(shown.filter(({ author }) => author === "Ana Lark")).toHaveLength(readShownComments(lost).filter(({ author }) => author === "Ana Lark").length);
  });
});
