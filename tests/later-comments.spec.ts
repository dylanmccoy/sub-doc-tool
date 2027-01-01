import { expect, test } from "@playwright/test";
import { strFromU8, strToU8 as bytes, unzipSync, zipSync as rezip } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { gone, tracked } from "./fixtures/tracked-shapes";
import { editParts, addComments, commentEnd, commentStart, type CommentToWrite } from "./known-answer/comments";
import { invented } from "./known-answer/invented";
import { buildPair } from "./known-answer/markup";
import { CommentedFile, sayIn } from "./support/comment-in-word";
import { editEntries, editPart } from "./support/edit-word";
import { readBack } from "./support/read-back";
import { readLinesUnder, readShownComments } from "./support/read-comments";
import { findDamage } from "./support/sourcing";
import { stripes } from "./worked-in/sub-doc";

const comment = (id: number, text: string, more: Partial<CommentToWrite> = {}): CommentToWrite => ({ id, durableId: `1000000${id}`, author: "Editor A", date: "2026-01-05T10:00:00Z", text, resolved: false, ...more });
/** Words with a comment on them. */
const on = (id: number, ...content: string[]) => commentStart(id) + content.join("") + commentEnd(id);
const draftWith = (body: string, footnotes: Record<number, string>, ...comments: CommentToWrite[]) => addComments(buildDraft({ body, footnotes }), comments);

const NOTES = { 1: "See Doe, Oils 5 (1803); Roe, Wicks 6 (1804).", 2: "Moss, Tar 7 (1805).", 3: "Reed, Wax 8 (1806)." };
const LAMPS = p(t("Lamps "), on(1, t("glow")), t(" now."), fn(1));
const OILS = p(t("Oil burns."), fn(2));
const WAX = p(t("Wax melts."), fn(3));
const WHY = comment(1, "Why?");
const DRAFT = draftWith(LAMPS + OILS + WAX, NOTES, WHY);
const PLAIN = draftWith(p(t("Lamps glow now."), fn(1)) + OILS + WAX, NOTES);

const next = (previousSubDoc: Uint8Array, draft = DRAFT) => createSubDoc({ draft, previousSubDoc });
/** Where each comment is and what it says, with an arrow for one that answers another. */
const brief = (subDoc: Uint8Array) => readShownComments(subDoc).map(({ entry, field, on: words, author, text, replyTo }) => `${entry}${field && ` ${field}`}: ${replyTo === undefined ? `${words} |` : "->"} ${author}: ${text.join(" / ")}`);
const ofPeople = (subDoc: Uint8Array) => brief(subDoc).filter((line) => !line.includes("| Editor A") && !line.includes("| sub-doc-tool"));
/** What Word would leave out or repair. The marks of comments are read on their own. */
const damageIn = (subDoc: Uint8Array) => findDamage(subDoc).filter((one) => !one.includes("commentReference"));
/** The same for two more rounds, with nothing new in any of them. */
function stays(subDoc: Uint8Array, draft = DRAFT): void {
  const before = brief(subDoc);
  let previous = subDoc;
  for (let more = 0; more < 2; more++) {
    const { subDoc: later, newComments } = next(previous, draft);
    expect(brief(later).sort()).toEqual([...before].sort());
    expect(newComments).toBe(0);
    expect(damageIn(later)).toEqual([]);
    previous = later;
  }
}

/** The rows of a part of the index. */
function listed(subDoc: Uint8Array): string[] {
  const xml = strFromU8(unzipSync(subDoc)["word/document.xml"]!);
  const section = xml.slice(xml.indexOf(">New article comments<"), xml.indexOf(">All footnotes<"));
  const words = (some: string) => Array.from(some.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g), ([, text]) => text).join("");
  const rows = section.match(/<w:tr>.*?<\/w:tr>/gs) ?? [];
  return rows.length > 0 ? rows.slice(1).map((row) => (row.match(/<w:tc>.*?<\/w:tc>/gs) ?? []).map(words).join(" | ")) : [words(section.slice(section.indexOf("</w:p>")))];
}
const NONE_NEW = (round: number) => [`None. The tool found no article comment or reply that is new, or that has other words than in round ${round}.`];

test("the comments of the last draft are replaced by those of the new one, for four rounds", () => {
  const second = draftWith(p(on(2, t("Lamps")), t(" glow now."), fn(1)) + OILS + WAX, NOTES, comment(2, "Which?"));
  let { subDoc } = createSubDoc({ draft: DRAFT });
  for (const [draft, expected] of [[second, "FN 1 ATL: Lamps | Editor A: Which?"], [DRAFT, "FN 1 ATL: glow | Editor A: Why?"], [DRAFT, "FN 1 ATL: glow | Editor A: Why?"]] as const) {
    subDoc = next(subDoc, draft).subDoc;
    expect(brief(subDoc)).toEqual([expected]);
  }
  expect(readShownComments(next(subDoc, PLAIN).subDoc)).toEqual([]);
});

test("new comments and replies are listed apart from the labels, also for unchanged footnotes", () => {
  const one = createSubDoc({ draft: DRAFT }).subDoc;
  const draft = draftWith(LAMPS + p(on(3, t("Oil")), t(" burns."), fn(2)) + WAX + p(on(4, t("Nobody cites this."))), NOTES, WHY, comment(2, "See FN 2.", { replyTo: "10000001", author: "Editor B" }), comment(3, "Check\nthis"), comment(4, "Cut?"));
  const two = next(one, draft);
  expect(two.labels).toEqual({ Unchanged: 3 });
  expect(two.newComments).toBe(3);
  expect(listed(two.subDoc)).toEqual([
    "1 | New reply | Editor B | See FN 2.",
    "2 | New comment | Editor A | Check this",
    "None. See “Other article comments” | New comment | Editor A | Cut?",
  ]);
  // The next round has nothing new, and takes nothing in the list for something people typed.
  const three = next(two.subDoc, draft);
  expect(listed(three.subDoc)).toEqual(NONE_NEW(2));
  expect(readLinesUnder(three.subDoc, "Unplaced")).toEqual([]);
  expect(three.warnings.join()).not.toContain("Unplaced");
  expect(strFromU8(unzipSync(one)["word/document.xml"]!)).not.toContain("New article comments");
});

test("a comment in several entries is listed once, and one with other words than before is listed as edited", () => {
  const body = p(t("Lamps "), on(1, t("glow"), fn(1), t(" at")), t(" night"), fn(2), t("."));
  const one = createSubDoc({ draft: draftWith(p(t("Lamps glow"), fn(1), t(" at night"), fn(2), t(".")), NOTES) }).subDoc;
  const two = next(one, draftWith(body, NOTES, WHY)).subDoc;
  expect(listed(two)).toEqual(["1, 2 | New comment | Editor A | Why?"]);
  const three = next(two, draftWith(body, NOTES, comment(1, "Why not?")));
  expect(listed(three.subDoc)).toEqual(["1, 2 | Edited comment | Editor A | Why not?"]);
});

test("a comment that was cut and pasted with its text isn't new, whichever of its IDs changed", () => {
  const one = createSubDoc({ draft: DRAFT }).subDoc;
  const body = OILS + p(t("Lamps "), on(9, t("glow")), t(" now."), fn(1)) + WAX;
  for (const pasted of [
    // The paragraph ID is another one.
    editPart(draftWith(body, NOTES, comment(9, "Why?", { durableId: "10000001" })), "word/comments.xml", (xml) => xml.replace("11000001", "22222222")),
    // Word can also give it another lasting ID.
    draftWith(body, NOTES, comment(9, "Why?")),
  ]) {
    const files = strFromU8(unzipSync(pasted)["word/comments.xml"]!);
    const draft = files.includes("22222222") ? ["commentsExtended", "commentsIds"].reduce((file, name) => editPart(file, `word/${name}.xml`, (xml) => xml.replace("11000001", "22222222")), pasted) : pasted;
    expect(listed(next(one, draft).subDoc)).toEqual(NONE_NEW(1));
  }
  // The same words at another time are another comment.
  expect(listed(next(one, draftWith(body, NOTES, comment(9, "Why?", { date: "2026-01-06T10:00:00Z" }))).subDoc)).toEqual(["2 | New comment | Editor A | Why?"]);
});

test("times are compared in UTC, because Word in a browser can write the local one in another way", () => {
  const withUtc = (draft: Uint8Array, local: string, utc: string, id = "10000001") => {
    const file = new CommentedFile(draft).save((name, xml) =>
      name.endsWith("Extensible.xml")
        ? xml.replace(/\/>$/, `><w16cex:commentExtensible w16cex:durableId="${id}" w16cex:dateUtc="${utc}"/></w16cex:commentsExtensible>`)
        : xml.replace('"2026-01-05T10:00:00Z"', `"${local}"`),
    );
    return file;
  };
  const one = createSubDoc({ draft: withUtc(DRAFT, "2026-01-05T10:00:00Z", "2026-01-05T15:00:00Z") }).subDoc;
  const pasted = draftWith(p(t("Lamps "), on(9, t("glow")), t(" now."), fn(1)) + OILS + WAX, NOTES, comment(9, "Why?"));
  expect(listed(next(one, withUtc(pasted, "2026-01-05T15:00:00.000", "2026-01-05T15:00:00.000", "10000009")).subDoc)).toEqual(NONE_NEW(1));
  expect(listed(next(one, withUtc(pasted, "2026-01-05T10:00:00Z", "2026-01-05T16:00:00Z", "10000009")).subDoc)).toHaveLength(1);
  expect(listed(next(one, withUtc(pasted, "2026-01-05T10:00:00Z", "2026-01-05T16:00:00Z", "10000009")).subDoc)[0]).toContain("New comment");
  // A copy of the tool's own in the sub doc, saved in a browser, isn't somebody's.
  const file = new CommentedFile(one);
  file.copy(file.find("tr", "FN 1 ATL", "FN 1"));
  const saved = file.save((name, xml) => (name === "word/comments.xml" ? xml.replaceAll('"2026-01-05T10:00:00Z"', '"2026-01-05T15:00:00.000"') : xml));
  expect(brief(next(saved, withUtc(DRAFT, "2026-01-05T10:00:00Z", "2026-01-05T15:00:00Z")).subDoc)).toEqual(["FN 1 ATL: glow | Editor A: Why?"]);
  // Another program may leave out IDs and dateUtc, and put the UTC time in w:date.
  const answered = sayIn(one, { text: "Because", replyTo: "Why?" });
  const withoutIdsOrUtc = editPart(editPart(pasted, "word/commentsIds.xml", (xml) => xml.replace(/<w16cid:commentId .*?\/>/g, "")), "word/comments.xml", (xml) => xml.replace('"2026-01-05T10:00:00Z"', '"2026-01-05T15:00:00Z"'));
  const mixed = next(answered, withoutIdsOrUtc).subDoc;
  expect(listed(mixed)).toEqual(NONE_NEW(1));
  expect(brief(mixed)).toEqual(["FN 1 ATL: glow | Editor A: Why?", "FN 1 ATL: -> Ana Lark: Because"]);
});

test("comments never change a label", () => {
  const one = createSubDoc({ draft: PLAIN }).subDoc;
  const said = sayIn(one, { text: "Hm", on: "Oil burns.", after: "FN 2 ATL" });
  expect(next(said).labels).toEqual({ Unchanged: 3 });
  expect(readBack(next(said).subDoc).map(({ heading }) => heading)).toEqual(readBack(next(one, PLAIN).subDoc).map(({ heading }) => heading));
});

test("an old sub doc that doesn't say which comments it had can't tell which are new", () => {
  const old = editPart(createSubDoc({ draft: PLAIN }).subDoc, "customXml/item1.xml", (xml) => xml.replace('"comments":[],', "").replace(',"comments":[]', ""));
  expect(readSubDoc(old).record.comments).toBeUndefined();
  const { subDoc, newComments } = next(old);
  expect(listed(subDoc)).toEqual(["The tool can't tell which ones are new, because the round 1 sub doc doesn't say which ones it had. Look at all of them."]);
  expect(newComments).toBe(0);
  expect(next(old).warnings.join()).toContain("The tool can't tell which article comments are new");
  expect(next(old, PLAIN).warnings.join()).not.toContain("can't tell which");
  expect(readLinesUnder(next(subDoc).subDoc, "Unplaced")).toEqual([]);
  expect(listed(next(old, PLAIN).subDoc)).toEqual(NONE_NEW(1));
});

test.describe("a comment that someone starts in the sub doc", () => {
  const one = createSubDoc({ draft: DRAFT, cc: [{ person: "Ben Moss", footnotes: "1-3" }], customFields: ["Topic"] }).subDoc;
  const typed = editEntries(one, (xml) => xml.replace(/(Notes<\/w:t><\/w:r><w:r><w:t xml:space="preserve"> {2})/, "$1See page 5 again."));

  test("stays on the same words of the draft's text, with its author, times and replies", () => {
    const said = sayIn(one, { text: "Odd word", on: "burns", after: "FN 2 ATL", date: "2026-02-01T09:00:00Z", dateUtc: "2026-02-01T14:00:00Z" }, { text: "Agreed", author: "Ben Moss", replyTo: "Odd word" }, { text: "Which edition?", on: "Wicks 6", after: "BTL part 2 of 2" });
    const { subDoc, warnings } = next(said);
    expect(brief(subDoc)).toEqual([
      "FN 1 ATL: glow | Editor A: Why?",
      "FN 1 BTL part 2 of 2: Wicks 6 | Ana Lark: Which edition?",
      "FN 2 ATL: burns | Ana Lark: Odd word",
      "FN 2 ATL: -> Ben Moss: Agreed",
    ].sort((a, b) => brief(subDoc).indexOf(a) - brief(subDoc).indexOf(b)));
    expect(readShownComments(subDoc).find(({ text }) => text.join() === "Odd word")).toMatchObject({ date: "2026-02-01T09:00:00Z", dateUtc: "2026-02-01T14:00:00Z", durableId: "50000065", resolved: false });
    expect(warnings.join()).not.toMatch(/comment|Unplaced/);
    stays(subDoc);
  });

  test("follows what people added in a row, and goes along to a new number", () => {
    const said = sayIn(typed, { text: "Page 6?", on: "page 5" });
    const draft = draftWith(OILS + LAMPS + WAX, NOTES, WHY);
    const { subDoc } = next(said, draft);
    expect(ofPeople(subDoc)).toEqual(["FN 2 Notes: page 5 | Ana Lark: Page 6?"]);
    stays(subDoc, draft);
  });

  test("stays on a screenshot", () => {
    const picture = '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdShot"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const withPicture = new CommentedFile(editEntries(one, (xml) => xml.replace(/<w:p><w:pPr><w:pStyle w:val="NoProof"\/><\/w:pPr>.*?<\/w:p>/s, `<w:p>${picture}</w:p>`)));
    const run = Array.from(withPicture.document.getElementsByTagNameNS("*", "drawing"))[0]!.parentNode!;
    const parts = unzipSync(withPicture.sayOn(run as never, { text: "Blurry" }).save());
    const linked = strFromU8(parts["word/_rels/document.xml.rels"]!).replace("</Relationships>", '<Relationship Id="rIdShot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/shot.png"/>$&');
    const types = strFromU8(parts["[Content_Types].xml"]!).replace("</Types>", '<Default Extension="png" ContentType="image/png"/>$&');
    let subDoc: Uint8Array = rezip({ ...parts, "word/media/shot.png": new Uint8Array(stripes(1).bytes), "word/_rels/document.xml.rels": bytes(linked), "[Content_Types].xml": bytes(types) });
    for (let round = 2; round < 5; round++) {
      subDoc = next(subDoc).subDoc;
      expect(ofPeople(subDoc)).toEqual([expect.stringMatching(/\| Ana Lark: Blurry$/)]);
      expect(strFromU8(unzipSync(subDoc)["word/document.xml"]!)).toMatch(/<w:commentRangeStart w:id="\d+"\/><w:r><w:drawing>.*?<\/w:drawing><\/w:r><w:commentRangeEnd/s);
      expect(damageIn(subDoc)).toEqual([]);
    }
  });

  test("goes on the ATL if what it was on isn't there any more, and says what that was", () => {
    const cases: [on: string, after: string | string[], row: string][] = [
      ["Ben Moss", ["FN 2 ATL", "Who"], "FN 2 ATL: Oil burns."],
      ["No proof yet", "FN 2 ATL", "FN 2 ATL: Oil burns."],
      ["Back to index", "FN 2", "FN 2 ATL: Oil burns."],
    ];
    for (const [words, after, place] of cases) {
      const { subDoc } = next(sayIn(one, { text: "Hm", on: words, after: ["All footnotes", "Lamps glow now.", "FN 1 ATL", ...[after].flat()] }));
      expect(ofPeople(subDoc)).toEqual([`${place} | Ana Lark: Hm`, `FN 2 ATL: -> sub-doc-tool: In round 1, this sub doc comment was on “${words}”.`]);
      stays(subDoc);
    }
  });

  test("goes on the whole ATL when its words changed, and keeps only one explanation", () => {
    const said = sayIn(one, { text: "Hm", on: "burns", after: "FN 2 ATL" });
    const draft = draftWith(LAMPS + p(t("Oil often smokes."), fn(2)) + WAX, NOTES, WHY);
    const { subDoc } = next(said, draft);
    expect(ofPeople(subDoc)).toEqual(["FN 2 ATL: Oil often smokes. | Ana Lark: Hm", "FN 2 ATL: -> sub-doc-tool: In round 1, this sub doc comment was on “burns”."]);
    const third = draftWith(LAMPS + p(t("Water flows."), fn(2)) + WAX, NOTES, WHY);
    expect(ofPeople(next(subDoc, third).subDoc)).toEqual(["FN 2 ATL: Water flows. | Ana Lark: Hm", "FN 2 ATL: -> sub-doc-tool: In round 1, this sub doc comment was on “burns”."]);
    stays(subDoc, draft);
  });

  test("a sub doc comment follows the Unsure entry and survives the next round once", () => {
    const said = sayIn(one, { text: "Check the date", on: "Oil", after: "FN 2 ATL" });
    const draft = draftWith(LAMPS + p(t("Oil often burns."), fn(2)) + WAX, { ...NOTES, 2: "Hale, Ice 9 (1807)." }, WHY);
    const { subDoc } = next(said, draft);
    expect(readBack(subDoc, { hasSourcing: true })[1]!.heading).toContain("Unsure");
    expect(ofPeople(subDoc)).toEqual(["FN 2 ATL: Oil | Ana Lark: Check the date"]);
    stays(subDoc, draft);
  });

  test("in the index, goes to the entry on that line, or under Unplaced", () => {
    const said = sayIn(one, { text: "Mine", on: "Oil burns.", after: "All footnotes" }, { text: "Old?", on: "snapshot" });
    const { subDoc, warnings } = next(said);
    expect(ofPeople(subDoc)).toEqual([
      "FN 2 ATL: Oil burns. | Ana Lark: Mine",
      "FN 2 ATL: -> sub-doc-tool: In round 1, this sub doc comment was on “Oil burns.”.",
      "Unplaced: Sub doc comment from round 1, on “snapshot” | Ana Lark: Old?",
    ]);
    expect(warnings.join()).toContain("under “Unplaced”");
    stays(subDoc);
  });

  test("on a deleted footnote stays with its entry, and comes back to it in every round", () => {
    const said = sayIn(typed, { text: "Hm", on: "burns", after: "FN 2 ATL" });
    const draft = draftWith(LAMPS + WAX, NOTES, WHY);
    const { subDoc } = next(said, draft);
    expect(ofPeople(subDoc)).toEqual(["Old FN 2 ATL: burns | Ana Lark: Hm"]);
    stays(subDoc, draft);
  });

  test("on a source whose citation changed stays with the old one, and one on the ATL is on the new row", () => {
    const said = sayIn(one, { text: "Which edition?", on: "Wicks 6", after: "BTL part 2 of 2" }, { text: "Hm", on: "now", after: ["FN 1 ATL", "FN 1 ATL"] });
    const draft = draftWith(LAMPS + OILS + WAX, { ...NOTES, 1: "See Doe, Oils 5 (1803); Hale, Ice 9 (1807)." }, WHY);
    const { subDoc } = next(said, draft);
    expect(ofPeople(subDoc)).toEqual(["FN 1 ATL: now | Ana Lark: Hm", "FN 1 Old BTL part 2 of 2, round 1: Wicks 6 | Ana Lark: Which edition?"]);
    stays(subDoc, draft);
  });

  test("on words that someone then deleted with a tracked change isn't lost, and a moved one isn't there twice", () => {
    const wrap = (name: string) => (xml: string) => xml.replace(/<w:commentRangeStart w:id="(10\d)"\/>(<w:r>.*?<\/w:r>)<w:commentRangeEnd w:id="\1"\/><w:r><w:commentReference w:id="\1"\/><\/w:r>/s, (all: string) => `<w:${name} w:id="900" w:author="Ana">${all.replaceAll("<w:t ", "<w:delText ").replaceAll("</w:t>", "</w:delText>")}</w:${name}>`);
    const said = sayIn(typed, { text: "Page 6?", on: "page 5" });
    const { subDoc } = next(editEntries(said, wrap("del")));
    expect(ofPeople(subDoc)).toEqual(["FN 1 Notes:  | Ana Lark: Page 6?", "FN 1 Notes: -> sub-doc-tool: In round 1, this sub doc comment was on “page 5”."]);
    const file = new CommentedFile(said);
    const p6 = file.find("p", "page 5");
    file.copy(p6, null, p6.parentNode as never);
    const moved = editEntries(file.save(), wrap("moveFrom"));
    expect(ofPeople(next(moved).subDoc)).toHaveLength(1);
  });

  test("in a copied row is kept in both, and the copy of an article comment is nobody's", () => {
    const file = new CommentedFile(sayIn(typed, { text: "Page 6?", on: "page 5" }, { text: "Because", replyTo: "Why?" }));
    file.copy(file.find("tr", "page 5"), file.find("tr", "Oil burns.", "FN 1 ATL"));
    const { subDoc } = next(file.save());
    expect(brief(subDoc).sort()).toEqual([
      "FN 1 ATL: -> Ana Lark: Because",
      "FN 1 ATL: glow | Editor A: Why?",
      "FN 1 Notes: page 5 | Ana Lark: Page 6?",
      "FN 2 ATL: -> Ana Lark: Because",
      "FN 2 ATL: Oil burns. | sub-doc-tool: Someone answered an article comment that the tool didn't find on this footnote in the round 2 draft. In round 1, it said: / Editor A: Why?",
      "FN 2 Notes: page 5 | Ana Lark: Page 6?",
    ]);
    stays(subDoc);
    // Below its own row, one answer is enough.
    const below = new CommentedFile(sayIn(typed, { text: "Because", replyTo: "Why?" }));
    below.copy(below.find("tr", "page 5"));
    expect(ofPeople(next(below.save()).subDoc)).toEqual(["FN 1 ATL: -> Ana Lark: Because"]);
  });

  test("on words of the BTL or the full sentence stays on them when the BTL changed", () => {
    const sentence = p(t("Lamps glow"), fn(1), t(" at night."));
    const first = createSubDoc({ draft: draftWith(sentence + OILS, NOTES) }).subDoc;
    const said = sayIn(first, { text: "On BTL", on: "Wicks 6", after: "FN 1 ATL" }, { text: "On it all", on: "at night", after: "Full sentence" });
    const draft = draftWith(sentence + OILS, { ...NOTES, 1: "See Doe, Oils 5 (1803); Roe, Wicks 6 (1804); Hale, Ice 9 (1807)." });
    const { subDoc } = next(said, draft);
    expect(ofPeople(subDoc).sort()).toEqual(["FN 1 BTL: Wicks 6 | Ana Lark: On BTL", "FN 1 Full sentence: at night | Ana Lark: On it all"]);
    stays(subDoc, draft);
  });

  test("stays on the draft's words when someone typed on their line, and on the typed words if it is on those", () => {
    const lineOf = (xml: string) => xml.replace(/Oil burns\.<\/w:t>(?!.*Oil burns\.<\/w:t>)/s, "$& ").replace(/(.*)Oil burns\./s, "$1Oil burns. (check the year)");
    const edited = editEntries(one, lineOf);
    const { subDoc } = next(sayIn(edited, { text: "Hm", on: "burns", after: "FN 2 ATL" }, { text: "Which?", on: "year", after: "FN 2 ATL" }));
    expect(ofPeople(subDoc)).toEqual(["FN 2 BTL part 1 of 1: year | Ana Lark: Which?", "FN 2 ATL: burns | Ana Lark: Hm"]);
    stays(subDoc);
  });

  test("isn't put on a part of another word", () => {
    const said = sayIn(one, { text: "Hm", on: "burns", after: "FN 2 ATL" });
    const { subDoc } = next(said, draftWith(LAMPS + p(t("Oil sunburns."), fn(2)) + WAX, NOTES, WHY));
    expect(ofPeople(subDoc)[0]).toBe("FN 2 ATL: Oil sunburns. | Ana Lark: Hm");
  });

  test("stays with its entry when its row was deleted with a tracked change", () => {
    const file = new CommentedFile(sayIn(one, { text: "Hm", on: "burns", after: "FN 2 ATL" }, { text: "Because", replyTo: "Why?" }));
    for (const row of [file.find("tr", "Oil burns.", "FN 1 ATL"), file.find("tr", "Lamps", "FN 1")]) {
      const w = row.namespaceURI!;
      const settings = row.getElementsByTagNameNS(w, "trPr")[0]!;
      const deletion = file.document.createElementNS(w, "w:del");
      deletion.setAttributeNS(w, "w:id", "900");
      deletion.setAttributeNS(w, "w:author", "Ana Lark");
      settings.appendChild(deletion);
    }
    const { subDoc } = next(file.save());
    expect(ofPeople(subDoc)).toEqual(["FN 1 ATL: -> Ana Lark: Because", "FN 2 ATL: Oil burns. | Ana Lark: Hm", "FN 2 ATL: -> sub-doc-tool: In round 1, this sub doc comment was on “burns”."]);
    stays(subDoc);
  });
});

test.describe("comments that look the same", () => {
  const cite = (id: number, more: Partial<CommentToWrite> = {}) => comment(id, "Cite?", more);
  const TWO = draftWith(p(on(1, t("Lamps")), t(" "), on(2, t("glow")), t(" now."), fn(1)) + OILS + WAX, NOTES, cite(1), cite(2));

  test("keep their own answers", () => {
    const file = new CommentedFile(createSubDoc({ draft: TWO }).subDoc);
    file.say({ text: "Done", replyTo: "Cite?" });
    // The answer goes from the first to the second.
    const ids = file.save();
    const extended = strFromU8(unzipSync(ids)["word/commentsExtended.xml"]!);
    const paras = Array.from(extended.matchAll(/w15:paraId="(\w+)"/g), ([, id]) => id!);
    const moved = editPart(ids, "word/commentsExtended.xml", (xml) => xml.replace(`w15:paraIdParent="${paras[0]}"`, `w15:paraIdParent="${paras[1]}"`));
    const { subDoc } = next(moved, TWO);
    const shown = readShownComments(subDoc);
    expect(brief(subDoc)).toEqual(["FN 1 ATL: Lamps | Editor A: Cite?", "FN 1 ATL: glow | Editor A: Cite?", "FN 1 ATL: -> Ana Lark: Done"]);
    expect(shown).toHaveLength(3);
    // Without the second one in the draft, the answer isn't about the first.
    const { subDoc: without } = next(moved, draftWith(p(on(1, t("Lamps")), t(" glow now."), fn(1)) + OILS + WAX, NOTES, cite(1)));
    expect(brief(without).join("\n")).toContain("Someone answered an article comment that the tool didn't find on this footnote");
  });

  test("are each new or not, also without times", () => {
    const undated = (draft: Uint8Array) => editPart(draft, "word/comments.xml", (xml) => xml.replace(/ w:date="[^"]*"/g, ""));
    const only = draftWith(p(on(1, t("Lamps")), t(" glow now."), fn(1)) + OILS + WAX, NOTES, cite(1));
    const more = draftWith(p(on(1, t("Lamps")), t(" glow now."), fn(1)) + p(on(2, t("Oil")), t(" burns."), fn(2)) + WAX, NOTES, cite(1), cite(2));
    for (const change of [undated, (draft: Uint8Array) => draft]) {
      const { subDoc, newComments } = next(createSubDoc({ draft: change(only) }).subDoc, change(more));
      expect([newComments, listed(subDoc)]).toEqual([1, ["2 | New comment | Editor A | Cite?"]]);
    }
  });

  test("without times, someone's own comment isn't taken for a copy of the article's, unless it is on a copy of the same words", () => {
    const undated = (file: Uint8Array) => editPart(file, "word/comments.xml", (xml) => xml.replace(/ w:date="[^"]*"/g, "").replaceAll("Ana Lark", "Editor A"));
    const draft = undated(DRAFT);
    const plain = (file: Uint8Array) => editPart(undated(file), "word/commentsExtensible.xml", (xml) => xml.replace(/<w16cex:commentExtensible .*?\/>/g, ""));
    const own = plain(sayIn(createSubDoc({ draft }).subDoc, { text: "Why?", on: "burns", after: "FN 2 ATL" }, { text: "Why?", replyTo: "Why?" }));
    expect(brief(next(own, draft).subDoc)).toEqual(["FN 1 ATL: glow | Editor A: Why?", "FN 1 ATL: -> Editor A: Why?", "FN 2 ATL: burns | Editor A: Why?"]);
    const file = new CommentedFile(createSubDoc({ draft }).subDoc);
    file.copy(file.find("tr", "glow", "FN 1"));
    expect(brief(next(file.save(), draft).subDoc)).toEqual(["FN 1 ATL: glow | Editor A: Why?"]);
  });
});

/** Version 0.15.0 recorded only the IDs of a comment. */
const asOlder = (subDoc: Uint8Array) => editPart(subDoc, "customXml/item1.xml", (xml) => xml.replace(/,"number":\d+,"author":"Editor A","date":"[^"]*","text":"Why\?","links":\[\]/, "").replace(/"place":\{[^}]*\},/, ""));

test("a sub doc that says only which IDs its comments had still tells the copy of an article comment from someone's own", () => {
  const { subDoc: made } = createSubDoc({ draft: DRAFT });
  const older = asOlder(made);
  expect(readSubDoc(older).record.comments).toEqual([{ id: "10000001", from: "article", articleIds: ["10000001"] }]);
  const file = new CommentedFile(older);
  file.copy(file.find("tr", "glow", "FN 1"));
  expect(brief(next(file.save()).subDoc)).toEqual(["FN 1 ATL: glow | Editor A: Why?"]);
  expect(brief(next(file.save(), PLAIN).subDoc)).toEqual([]);
  expect(listed(next(older).subDoc)).toEqual(NONE_NEW(1));
});

test.describe("an answer in the sub doc to an article comment", () => {
  const one = createSubDoc({ draft: DRAFT }).subDoc;
  const said = sayIn(one, { text: "Because", replyTo: "Why?" });

  test("stays in the discussion, after new replies in the article, in every round", () => {
    const { subDoc, labels, warnings } = next(said);
    expect(brief(subDoc)).toEqual(["FN 1 ATL: glow | Editor A: Why?", "FN 1 ATL: -> Ana Lark: Because"]);
    expect([labels, warnings.join().includes("comment")]).toEqual([{ Unchanged: 3 }, false]);
    stays(subDoc);
    const draft = draftWith(LAMPS + OILS + WAX, NOTES, WHY, comment(2, "Never mind", { replyTo: "10000001" }));
    const three = next(sayIn(subDoc, { text: "Sure?", author: "Ben Moss", replyTo: "Why?" }), draft);
    expect(listed(three.subDoc)).toEqual(["1 | New reply | Editor A | Never mind"]);
    expect(brief(three.subDoc).map((line) => line.split(": ").slice(1).join(": "))).toEqual(["glow | Editor A: Why?", "-> Editor A: Never mind", "-> Ana Lark: Because", "-> Ben Moss: Sure?"]);
    stays(three.subDoc, draft);
  });

  test("is kept when the comment was resolved, which only the article decides", () => {
    const draft = draftWith(LAMPS + OILS + WAX, NOTES, { ...WHY, resolved: true });
    const shown = readShownComments(next(said, draft).subDoc);
    expect(shown.map(({ text, resolved }) => [text.join(), resolved])).toEqual([["Why?", true], ["Because", true]]);
    expect(readShownComments(next(next(said, draft).subDoc).subDoc).every(({ resolved }) => !resolved)).toBe(true);
  });

  test("says what the comment was when it is edited in the new draft", () => {
    const draft = draftWith(LAMPS + OILS + WAX, NOTES, comment(1, "Cut this?"));
    const { subDoc } = next(said, draft);
    expect(brief(subDoc)).toEqual([
      "FN 1 ATL: glow | Editor A: Cut this?",
      "FN 1 ATL: -> sub-doc-tool: In round 1, this discussion also had these comments. They were edited or deleted in the article after that: / Editor A: Why?",
      "FN 1 ATL: -> Ana Lark: Because",
    ]);
    stays(subDoc, draft);
  });

  test("keeps what it was about when the comment is gone, in the entry or the deleted entry", () => {
    const { subDoc } = next(said, PLAIN);
    const about = (words: string) => `${words} | sub-doc-tool: Someone answered an article comment that the tool didn't find on this footnote in the round 2 draft. In round 1, it said: / Editor A: Why?`;
    expect(brief(subDoc)).toEqual([`FN 1 ATL: ${about("Lamps glow now.")}`, "FN 1 ATL: -> Ana Lark: Because"]);
    stays(subDoc, PLAIN);
    const deleted = draftWith(OILS + WAX, NOTES);
    expect(brief(next(said, deleted).subDoc)).toEqual([`Old FN 1 ATL: ${about("Lamps glow now.")}`, "Old FN 1 ATL: -> Ana Lark: Because"]);
    // Once people delete their answers, nothing is left to explain.
    const cleared = new CommentedFile(subDoc);
    const mine = Array.from(cleared.document.getElementsByTagNameNS("*", "*")).filter((el) => /^comment/.test(el.localName!) && Array.from(el.attributes).some(({ value }) => value === "1"));
    mine.forEach((el) => el.parentNode!.removeChild(el));
    const without = cleared.save((name, xml) => (name === "word/comments.xml" ? xml.replace(/<w:comment w:id="1".*?<\/w:comment>/s, "") : xml));
    expect(brief(next(without, PLAIN).subDoc)).toEqual([]);
  });

  test("stays in the one entry that it was made in", () => {
    const draft = draftWith(p(t("Lamps "), on(1, t("glow"), fn(1), t(" at")), t(" night"), fn(2), t(".")), NOTES, WHY);
    const answered = sayIn(createSubDoc({ draft }).subDoc, { text: "Because", replyTo: "Why?", after: "FN 2 ATL" });
    const { subDoc } = next(answered, draft);
    expect(ofPeople(subDoc)).toEqual(["FN 2 Full sentence: -> Ana Lark: Because"]);
    stays(subDoc, draft);
  });

  test("under Other article comments, stays with its comment, wherever that is now", () => {
    const draft = draftWith(OILS + p(on(1, t("Nobody cites this."))), NOTES, WHY);
    const answered = sayIn(createSubDoc({ draft }).subDoc, { text: "Because", replyTo: "Why?" });
    const { subDoc } = next(answered, draft);
    expect(brief(subDoc)).toEqual(["Other article comments: Nobody cites this. | Editor A: Why?", "Other article comments: -> Ana Lark: Because"]);
    stays(subDoc, draft);
    const cited = draftWith(OILS + p(on(1, t("Nobody cites this.")), fn(3)), NOTES, WHY);
    expect(brief(next(answered, cited).subDoc)).toEqual(["FN 2 ATL: Nobody cites this. | Editor A: Why?", "FN 2 ATL: -> Ana Lark: Because"]);
    const without = next(answered, draftWith(OILS, NOTES));
    expect(brief(without.subDoc)).toEqual([
      "Unplaced: Answers that people wrote in an earlier sub doc | sub-doc-tool: Someone answered an article comment that the tool didn't find in the round 2 draft. In round 1, it said: / Editor A: Why?",
      "Unplaced: -> Ana Lark: Because",
    ]);
    expect(without.warnings.join()).toContain("under “Unplaced”");
    stays(without.subDoc, draftWith(OILS, NOTES));
  });

  test("to a note of the tool's stays with that note, or says what it was", () => {
    const body = (...more: string[]) => p(on(1, tracked("del", gone("Dim ")), t("lamps")), t(" glow."), fn(1), ...more);
    const [draft, accepted] = [draftWith(body(), NOTES, WHY), draftWith(p(on(1, t("lamps")), t(" glow."), fn(1)), NOTES, WHY)];
    const first = createSubDoc({ draft }).subDoc;
    const note = readShownComments(first).find(({ author }) => author === "sub-doc-tool")!.text.join("").replaceAll("~~", "");
    const answered = sayIn(first, { text: "Good", replyTo: note });
    const same = next(answered, draft).subDoc;
    expect(readShownComments(same).find(({ text }) => text.join() === "Good")!.replyTo!.replaceAll("~~", "")).toBe(readShownComments(first)[1]!.text.join("\n").replaceAll("~~", ""));
    stays(same, draft);
    const { subDoc } = next(answered, accepted);
    expect(brief(subDoc)).toEqual([
      "FN 1 ATL: lamps | Editor A: Why?",
      "FN 1 ATL: -> sub-doc-tool: In round 1, someone answered this tool's note beside this comment, which then said: / sub-doc-tool: In the article, this comment was on \"Dim lamps\" / Tracked changes deleted \"Dim\".",
      "FN 1 ATL: -> Ana Lark: Good",
    ]);
    stays(subDoc, accepted);
  });

  test("keeps both of two identical answers when the note beside a comment goes away", () => {
    const [draft, accepted] = [draftWith(p(on(1, tracked("del", gone("Dim ")), t("lamps")), t(" glow."), fn(1)), NOTES, WHY), draftWith(p(on(1, t("lamps")), t(" glow."), fn(1)), NOTES, WHY)];
    const file = new CommentedFile(createSubDoc({ draft }).subDoc);
    const [commentMark, noteMark] = Array.from(file.document.getElementsByTagNameNS("*", "commentReference"));
    const at = { date: "2026-02-01T09:00:00Z", dateUtc: "2026-02-01T14:00:00Z" };
    file.answer(commentMark!, { text: "Done", ...at });
    file.answer(noteMark!, { text: "Done", ...at });
    const { subDoc } = next(file.save(), accepted);
    expect(brief(subDoc)).toEqual([
      "FN 1 ATL: lamps | Editor A: Why?",
      "FN 1 ATL: -> Ana Lark: Done",
      "FN 1 ATL: -> sub-doc-tool: In round 1, someone answered this tool's note beside this comment, which then said: / sub-doc-tool: In the article, this comment was on \"Dim lamps\" / Tracked changes deleted \"Dim\".",
      "FN 1 ATL: -> Ana Lark: Done",
    ]);
    stays(subDoc, accepted);
  });

  test("words typed into a tool's note are kept in a reply", () => {
    const [draft, accepted] = [draftWith(p(on(1, tracked("del", gone("Dim ")), t("lamps")), t(" glow."), fn(1)), NOTES, WHY), draftWith(p(on(1, t("lamps")), t(" glow."), fn(1)), NOTES, WHY)];
    const typed = editPart(createSubDoc({ draft }).subDoc, "word/comments.xml", (xml) => xml.replace(/(sub-doc-tool.*?<w:t[^>]*>)/s, "$1Page 12 is wrong. "));
    const same = next(typed, draft).subDoc;
    expect(brief(same)).toEqual([
      "FN 1 ATL: lamps | Editor A: Why?",
      "FN 1 ATL: lamps | sub-doc-tool: In the article, this comment was on \"~~Dim ~~lamps\" / Tracked changes deleted \"Dim\".",
      "FN 1 ATL: -> sub-doc-tool: Edited in the sub doc in round 1: Page 12 is wrong. In the article, this comment was on \"~~Dim ~~lamps\" / Tracked changes deleted \"Dim\".",
    ]);
    stays(same, draft);
    expect(brief(next(typed, accepted).subDoc)).toEqual([
      "FN 1 ATL: lamps | Editor A: Why?",
      "FN 1 ATL: -> sub-doc-tool: In round 1, someone edited this tool's note beside this comment, which then said: / sub-doc-tool: In the article, this comment was on \"Dim lamps\" / Tracked changes deleted \"Dim\".",
      "FN 1 ATL: -> sub-doc-tool: Edited in the sub doc in round 1: Page 12 is wrong. In the article, this comment was on \"~~Dim ~~lamps\" / Tracked changes deleted \"Dim\".",
    ]);
  });

  test("an article comment that someone edited in the sub doc is there both ways, also with a symbol", () => {
    const edited = editPart(one, "word/comments.xml", (xml) => xml.replace(">Why?<", ">Why now?<"));
    const { subDoc } = next(edited);
    expect(brief(subDoc)).toEqual(["FN 1 ATL: glow | Editor A: Why?", "FN 1 ATL: -> Editor A: Edited in the sub doc in round 1: Why now?"]);
    stays(subDoc);
    // A symbol can change to another character without being an edit, but changed words are kept.
    const withSym = editPart(DRAFT, "word/comments.xml", (xml) => xml.replace(">Why?<", '>Why </w:t></w:r><w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r><w:r><w:t xml:space="preserve">?<'));
    const symMade = createSubDoc({ draft: withSym }).subDoc;
    expect(strFromU8(unzipSync(symMade)["word/comments.xml"]!)).toContain("<w:sym");
    const swapped = editPart(symMade, "word/comments.xml", (xml) => xml.replace(/<w:sym [^>]*\/>/, '<w:t xml:space="preserve">→</w:t>'));
    expect(readShownComments(next(swapped, withSym).subDoc)).toHaveLength(1);
    const removed = editPart(symMade, "word/comments.xml", (xml) => xml.replace(/<w:sym [^>]*\/>/, ""));
    expect(readShownComments(next(removed, withSym).subDoc).at(-1)?.text).toEqual(["Edited in the sub doc in round 1: Why ?"]);
    const symEdited = editPart(symMade, "word/comments.xml", (xml) => xml.replace(">Why <", ">Why not <"));
    expect(readShownComments(next(symEdited, withSym).subDoc).map(({ text }) => text.join(""))).toEqual(["Why ?", "Edited in the sub doc in round 1: Why not ?"]);
  });
});

test("a sub doc that says only which IDs its comments had still tells which are edited or got a new ID", () => {
  const older = asOlder(createSubDoc({ draft: DRAFT }).subDoc);
  const at = (id: number, text: string) => draftWith(p(t("Lamps "), on(id, t("glow")), t(" now."), fn(1)) + OILS + WAX, NOTES, comment(id, text));
  expect(readSubDoc(older).record.comments).toEqual([{ id: "10000001", from: "article", articleIds: ["10000001"] }]);
  expect(listed(next(older, at(1, "Cut this?")).subDoc)).toEqual(["1 | Comment that may be edited | Editor A | Cut this?"]);
  expect(listed(next(older, at(9, "Why?")).subDoc)).toEqual(NONE_NEW(1));
});

test.describe("a draft whose comments have no IDs", () => {
  const withoutIds = (draft: Uint8Array) => editPart(draft, "word/commentsIds.xml", (xml) => xml.replace(/<w16cid:commentId .*?\/>/g, ""));
  const cite = (id: number) => comment(id, "Cite?");
  const ONE = draftWith(p(on(1, t("Lamps")), t(" glow now."), fn(1)) + OILS + WAX, NOTES, cite(1));
  const TWO = draftWith(p(on(1, t("Lamps")), t(" glow now."), fn(1)) + p(on(2, t("Oil")), t(" burns."), fn(2)) + WAX, NOTES, cite(1), cite(2));

  test("keeps the answers with their comments, in an entry and under Other article comments", () => {
    for (const [first, second] of [[withoutIds(DRAFT), withoutIds(DRAFT)], [withoutIds(DRAFT), DRAFT], [DRAFT, withoutIds(DRAFT)]] as const) {
      const said = sayIn(createSubDoc({ draft: first }).subDoc, { text: "Because", replyTo: "Why?" });
      const { subDoc } = next(said, second);
      expect(brief(subDoc)).toEqual(["FN 1 ATL: glow | Editor A: Why?", "FN 1 ATL: -> Ana Lark: Because"]);
      expect(listed(subDoc)).toEqual(NONE_NEW(1));
      stays(subDoc, second);
    }
    const other = withoutIds(draftWith(OILS + p(on(1, t("Nobody cites this."))), NOTES, WHY));
    const answered = sayIn(createSubDoc({ draft: other }).subDoc, { text: "Because", replyTo: "Why?" });
    expect(brief(next(answered, other).subDoc)).toEqual(["Other article comments: Nobody cites this. | Editor A: Why?", "Other article comments: -> Ana Lark: Because"]);
  });

  test("lists a new comment that says the same as another, and keeps the answer to each apart", () => {
    const { subDoc } = next(createSubDoc({ draft: withoutIds(ONE) }).subDoc, withoutIds(TWO));
    expect(listed(subDoc)).toEqual(["2 | New comment | Editor A | Cite?"]);
    const said = sayIn(subDoc, { text: "On oil", replyTo: "Cite?", after: "FN 2 ATL" });
    expect(brief(next(said, withoutIds(TWO)).subDoc)).toEqual(["FN 1 ATL: Lamps | Editor A: Cite?", "FN 2 ATL: Oil | Editor A: Cite?", "FN 2 ATL: -> Ana Lark: On oil"]);
  });
});

test("an article comment whose author has another name now isn't called edited or deleted", () => {
  const said = sayIn(createSubDoc({ draft: DRAFT }).subDoc, { text: "Because", replyTo: "Why?" });
  const draft = editPart(DRAFT, "word/comments.xml", (xml) => xml.replace('w:author="Editor A"', 'w:author="Author"'));
  const { subDoc } = next(said, draft);
  expect(brief(subDoc)).toEqual(["FN 1 ATL: glow | Author: Why?", "FN 1 ATL: -> Ana Lark: Because"]);
  expect(listed(subDoc)).toEqual(NONE_NEW(1));
  stays(subDoc, draft);
});

test("sub doc comments aren't lost when the markers, a heading or a table are gone", () => {
  const said = sayIn(createSubDoc({ draft: DRAFT }).subDoc, { text: "Hm", on: "burns", after: "FN 2 ATL" }, { text: "Because", replyTo: "Why?" });
  const withoutMarkers = editEntries(said, (xml) => xml.replace(/<w:bookmark(?:Start|End) [^>]*\/>/g, "").replace(/<w:tag [^>]*\/>/g, ""));
  const file = new CommentedFile(said);
  const heading = file.find("p", "FN 2", ["All footnotes", "FN 1 ATL"]);
  heading.parentNode!.removeChild(heading);
  const loose = new CommentedFile(said);
  const row = loose.find("tr", "Oil burns.", "FN 1 ATL");
  const table = row.parentNode!;
  for (const line of Array.from(row.getElementsByTagNameNS("*", "p"))) table.parentNode!.insertBefore(line, table);
  table.parentNode!.removeChild(table);
  for (const damaged of [withoutMarkers, file.save(), loose.save()]) {
    const { subDoc } = next(damaged);
    expect(readShownComments(subDoc).filter(({ author }) => author === "Ana Lark").map(({ text }) => text.join()).sort()).toEqual(["Because", "Hm"]);
  }
});

test("the invented pair: the list has exactly the comments that the key doesn't have in round 1", () => {
  const { round1, round2, key } = buildPair(invented);
  const { subDoc } = next(createSubDoc({ draft: round1 }).subDoc, round2);
  const known = new Set(key.round1.comments.map(({ durableId }) => durableId));
  const added = key.round2.comments.filter(({ durableId }) => !known.has(durableId)).map(({ author, text }) => `${author} | ${text}`);
  expect(added.length).toBeGreaterThan(0);
  expect(listed(subDoc).filter((line) => line.includes(" | New ")).map((line) => line.split(" | ").slice(2).join(" | ")).sort()).toEqual(added.sort());
});

test("a comment on everything in a full-length sub doc is there exactly once in each of three more rounds, and so is an answer to each comment", () => {
  const { round1, round2 } = buildPair(invented);
  const file = new CommentedFile(createSubDoc({ draft: round1, cc: [{ person: "Ben Moss", footnotes: "1-44" }], customFields: ["Topic"] }).subDoc);
  const runs = Array.from(file.document.getElementsByTagNameNS("*", "r")).filter((run) => run.getElementsByTagNameNS("*", "t").length > 0);
  runs.forEach((run, i) => file.sayOn(run, { text: `Comment ${i} from Ana`, dateUtc: `2026-02-01T${String(Math.floor(i / 60) % 24).padStart(2, "0")}:${String(i % 60).padStart(2, "0")}:00Z` }));
  const answered = readShownComments(createSubDoc({ draft: round1 }).subDoc).filter(({ author, replyTo }) => author !== "sub-doc-tool" && replyTo === undefined).map(({ text }) => text.join("")).filter((text, i, all) => all.indexOf(text) === i);
  answered.forEach((text, i) => file.say({ text: `Answer ${i} from Ana`, replyTo: text }));
  const expected = [...runs.map((_, i) => `Comment ${i} from Ana`), ...answered.map((_, i) => `Answer ${i} from Ana`)].sort();
  expect(runs.length).toBeGreaterThan(500);
  expect(answered.length).toBeGreaterThan(3);
  let subDoc = file.save();
  for (const draft of [round2, round1, round2]) {
    subDoc = next(subDoc, draft).subDoc;
    expect(readShownComments(subDoc).filter(({ author }) => author === "Ana Lark").map(({ text }) => text.join("")).sort()).toEqual(expected);
    expect(damageIn(subDoc)).toEqual([]);
  }
});

test("a returning footnote recovers its sub doc comment and answer exactly once", () => {
  const worked = sayIn(createSubDoc({ draft: DRAFT }).subDoc, { text: "Look here", on: "Wicks 6", after: "BTL part 2 of 2" }, { text: "Because", replyTo: "Why?" });
  const absent = next(worked, draftWith(OILS + WAX, NOTES)).subDoc;
  const back = next(absent, draftWith(OILS + LAMPS + WAX, NOTES, WHY)).subDoc;
  expect(readShownComments(back).filter(({ author }) => author === "Ana Lark").map(({ entry, text }) => [entry, ...text]).sort()).toEqual([["FN 2", "Because"], ["FN 2", "Look here"]]);
});

test.describe("exact article comment edits", () => {
  const discussion = (reply: boolean, words: string) =>
    draftWith(LAMPS, { 1: "Lamp Act § 5." }, ...(reply ? [WHY, comment(2, words, { replyTo: WHY.durableId })] : [comment(1, words)]));

  const a = "https://example.org/A";
  const b = "https://example.org/B";
  const linked = (reply: boolean, url: string, id = "ref") => {
    const draft = discussion(reply, "Source");
    if (!url) return draft;
    const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    return editParts(draft, {
      "word/comments.xml": (xml) => xml.replace("<w:comments ", `<w:comments xmlns:r="${rel}" `)
        .replace(t("Source"), `<w:hyperlink r:id="${id}">${t("Source")}</w:hyperlink>`),
      "word/_rels/comments.xml.rels": () => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${rel}/hyperlink" Target="${url}" TargetMode="External"/></Relationships>`,
    });
  };
  const changeLink = (file: Uint8Array) => editPart(file, "word/_rels/comments.xml.rels", (xml) => xml.replace(a, b));

  for (const reply of [false, true]) {
    const kind = reply ? "reply" : "comment";
    if (!reply) test("a precise location outranks a swapped link when durable IDs are missing", () => {
      const pair = (left: string, right: string) => {
        const draft = draftWith(p(on(1, t("Lamps")), t(" "), on(2, t("glow")), t(" now."), fn(1)), { 1: "Lamp Act § 5." }, comment(1, "Left"), comment(2, "Right"));
        const field = (url: string) => `<w:fldSimple w:instr='HYPERLINK "${url}"'>${t("Source")}</w:fldSimple>`;
        return editParts(draft, {
          "word/commentsIds.xml": (xml) => xml.replace(/<w16cid:commentId .*?\/>/g, ""),
          "word/comments.xml": (xml) => xml.replace(t("Left"), field(left)).replace(t("Right"), field(right)),
        });
      };
      const one = sayIn(createSubDoc({ draft: pair(a, b) }).subDoc, { text: "Checked lamps", replyTo: "Source" });
      const two = next(one, pair(b, a));
      expect(two.newComments).toBe(2);
      expect(readShownComments(two.subDoc).find(({ text }) => text[0] === "Checked lamps")?.on).toBe("Lamps");
    });

    test(`reordering similar ${reply ? "replies" : "comments"} without durable IDs lists only real edits`, () => {
      const pair = (first: string, second: string) => {
        const body = reply ? LAMPS : p(t("Lamps "), on(1, on(2, t("glow"))), t(" now."), fn(1));
        const more = reply ? { replyTo: WHY.durableId } : {};
        const draft = draftWith(body, { 1: "Lamp Act § 5." }, ...(reply ? [WHY] : []), comment(reply ? 2 : 1, "First", more), comment(reply ? 3 : 2, "Second", more));
        const words = (value: string) => value.startsWith("https") ? `<w:fldSimple w:instr='HYPERLINK "${value}"'>${t("Source")}</w:fldSimple>` : t(value);
        return editParts(draft, {
          "word/commentsIds.xml": () => '<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"/>',
          "word/comments.xml": (xml) => xml.replace(t("First"), words(first)).replace(t("Second"), words(second)),
        });
      };
      for (const [one, two, three] of [[a, b, "https://example.org/C"], ["nowhere", "now here", "now  here"]] as const) {
        const previous = createSubDoc({ draft: pair(one, two) }).subDoc;
        expect(next(previous, pair(two, one)).newComments).toBe(0);
        expect(next(previous, pair(three, one)).newComments).toBe(1);
      }
    });

    test(`every authored space in a ${kind} counts on either side`, () => {
      for (const [before, after] of [
        ["now here", "nowhere"], ["apart", "a part"], ["now here", "now  here"],
        ["now here", " now here"], ["now here", "now here "], ["now here", "now\u00a0here"],
      ] as const) {
        const draft = discussion(reply, before);
        const one = createSubDoc({ draft }).subDoc;
        const changed = next(one, discussion(reply, after));
        expect(changed.newComments, after).toBe(1);
        expect(listed(changed.subDoc)[0]).toContain(`Edited ${kind}`);
        const edited = editPart(one, "word/comments.xml", (xml) => xml.replace(`>${before}<`, `>${after}<`));
        const kept = next(edited, draft);
        expect(kept.newComments).toBe(0);
        expect(readShownComments(kept.subDoc).at(-1)).toMatchObject({
          text: [`Edited in the sub doc in round 1: ${after}`], replyTo: reply ? "Why?" : before,
        });
        expect(next(changed.subDoc, discussion(reply, after)).newComments).toBe(0);
      }
    });

    test(`Word tabs and line breaks survive edits to a ${kind}`, () => {
      const draft = discussion(reply, "now here");
      const one = createSubDoc({ draft }).subDoc;
      for (const tag of ["tab", "br", "cr"]) {
        const change = (file: Uint8Array) => editPart(file, "word/comments.xml", (xml) => xml.replace("now here", `now</w:t><w:${tag}/><w:t>here`));
        const changed = next(one, change(draft));
        expect(changed.newComments, tag).toBe(1);
        const kept = next(change(one), draft);
        for (const file of [changed.subDoc, kept.subDoc]) {
          expect(strFromU8(unzipSync(file)["word/comments.xml"]!)).toContain(`now</w:t><w:${tag === "tab" ? "tab" : "br"}/><w:t xml:space="preserve">here`);
        }
        expect(readShownComments(kept.subDoc).at(-1)?.replyTo).toBe(reply ? "Why?" : "now here");
        expect(next(changed.subDoc, change(draft)).newComments).toBe(0);
      }
    });

    test(`link-only changes to a ${kind} appear once and leave signed sources alone`, () => {
      const draft = linked(reply, a);
      const assigned = [{ person: "Editor B", footnotes: "1" }];
      const one = editEntries(createSubDoc({ draft, cc: assigned, qc: assigned }).subDoc, (xml) =>
        xml.replace(/<w:sdt>(?:(?!<\/w:sdt>).)*?<w:date>.*?<\/w:sdt>/g, (date) => date.replace("<w:showingPlcHdr/>", "")
          .replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">')
          .replace(/<w:sdtContent>.*?<\/w:sdtContent>/, `<w:sdtContent>${t("Oct 6, 2026")}</w:sdtContent>`)));
      expect(readShownComments(one).at(-1)?.links).toEqual([a]);
      const changed = next(one, linked(reply, b));
      expect(listed(changed.subDoc)).toEqual([`1 | Edited ${kind} | Editor A | Source`]);
      expect(readShownComments(changed.subDoc).at(-1)?.links).toEqual([b]);
      const kept = next(changeLink(one), draft);
      expect(kept.newComments).toBe(0);
      expect(readShownComments(kept.subDoc).slice(-2).map(({ links }) => links)).toEqual([[a], [b]]);
      expect(readShownComments(kept.subDoc).at(-1)).toMatchObject({ replyTo: reply ? "Why?" : "Source", text: ["Edited in the sub doc in round 1: __Source__"] });
      for (const result of [changed, kept, next(one, discussion(reply, " Source"))]) {
        expect(result.labels).toEqual({ Unchanged: 1 });
        expect(readBack(result.subDoc)[0]!.sources[0]!.signOffs).toEqual(["CC", "QC"].map((job) => ({ round: "1", job, who: "Editor B", date: "Oct 6, 2026" })));
      }
      expect(next(changed.subDoc, linked(reply, b)).newComments).toBe(0);
      expect(readShownComments(next(kept.subDoc, draft).subDoc).flatMap(({ links }) => links)).toEqual([a, b]);
      expect(next(one, linked(reply, "")).newComments).toBe(1);
      expect(next(createSubDoc({ draft: linked(reply, "") }).subDoc, draft).newComments).toBe(1);
    });

    test(`renumbered link and split runs leave the ${kind} alone`, () => {
      const split = (file: Uint8Array) => editPart(file, "word/comments.xml", (xml) => xml.replace("Source", 'Sou</w:t></w:r><w:r><w:t>rce'));
      const one = createSubDoc({ draft: linked(reply, a) }).subDoc;
      const two = next(split(one), split(linked(reply, a, "renamed")));
      expect(two.newComments).toBe(0);
      expect(readShownComments(two.subDoc)).toHaveLength(reply ? 2 : 1);
    });

    test(`upgrade keeps conflicting ${kind} links with an explanation, then compares the new baseline`, () => {
      const draft = linked(reply, a);
      const one = createSubDoc({ draft }).subDoc;
      const old = editPart(one, "customXml/item1.xml", (xml) => xml.replace(/,"links":\[[^\]]*\]/g, ""));
      expect(readSubDoc(old).record.comments!.at(-1)?.links).toBeUndefined();
      const same = next(old, draft);
      expect(same.newComments).toBe(0);
      expect(readShownComments(same.subDoc)).toHaveLength(reply ? 2 : 1);
      for (const [previous, current, urls] of [
        [changeLink(old), draft, [a, b]],
        [old, linked(reply, b), [b, a]],
        [old, linked(reply, ""), [a]],
      ] as const) {
        const two = next(previous, current);
        const shown = readShownComments(two.subDoc);
        expect(shown.flatMap(({ links }) => links)).toEqual(urls);
        expect(shown.at(-1)?.replyTo).toBe(reply ? "Why?" : "Source");
        expect(shown.flatMap(({ text }) => text).join(" ")).toContain("which link changed");
        expect(listed(two.subDoc)[0]).toContain(reply ? "Reply that may be edited" : "Comment that may be edited");
        const three = next(two.subDoc, current);
        expect(three.newComments).toBe(0);
        expect(readShownComments(three.subDoc).flatMap(({ links }) => links)).toEqual(urls);
        expect(brief(three.subDoc)).toEqual(brief(two.subDoc));
      }
      expect(listed(next(same.subDoc, linked(reply, b)).subDoc)).toEqual([`1 | Edited ${kind} | Editor A | Source`]);
    });

    test(`simple and split HYPERLINK fields in a ${kind} compare by destination`, () => {
      const first = createSubDoc({ draft: linked(reply, a) }).subDoc;
      for (const field of [
        `<w:fldSimple w:instr='HYPERLINK "${b}"'>${t("Source")}</w:fldSimple>`,
        `<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>HYPER</w:instrText></w:r><w:r><w:instrText>LINK "${b}"</w:instrText><w:fldChar w:fldCharType="separate"/></w:r>${t("Source")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
      ]) {
        const draft = editPart(discussion(reply, "Source"), "word/comments.xml", (xml) => xml.replace(t("Source"), field));
        const two = next(first, draft);
        expect(two.newComments).toBe(1);
        expect(readShownComments(two.subDoc).at(-1)?.links).toEqual([b]);
        expect(next(two.subDoc, linked(reply, b)).newComments).toBe(0);
      }
    });

    test(`an answer to a changed ${kind} keeps the earlier destination as context`, () => {
      const one = createSubDoc({ draft: linked(reply, a) }).subDoc;
      const answered = sayIn(one, { text: "Verified this", replyTo: reply ? "Why?" : "Source" });
      const two = next(answered, linked(reply, b));
      const shown = readShownComments(two.subDoc);
      expect(shown.at(-2)?.text.join(" ")).toContain(a);
      expect(shown.at(-1)?.text).toEqual(["Verified this"]);
      expect(brief(next(two.subDoc, linked(reply, b)).subDoc)).toEqual(brief(two.subDoc));
    });

    test(`different space edits to copies of the same ${kind} are both kept`, () => {
      const draft = discussion(reply, "now here");
      const file = new CommentedFile(createSubDoc({ draft }).subDoc);
      file.copy(file.find("tr", "FN 1 ATL", "FN 1"));
      const both = file.save((name, xml) => name === "word/comments.xml" ? xml.replace("now here", "nowhere").replace("now here", "now  here") : xml);
      const result = next(both, draft);
      expect(readShownComments(result.subDoc).filter((one) => one.text[0]?.startsWith("Edited")).map(({ text }) => text[0]).sort()).toEqual([
        "Edited in the sub doc in round 1: now  here",
        "Edited in the sub doc in round 1: nowhere",
      ]);
    });

    test(`moving the link with a space in an older ${kind} does not invent a destination edit`, () => {
      const spaced = (file: Uint8Array, lead: string) => editPart(file, "word/comments.xml", (xml) => xml.replace("<w:hyperlink ", `${t(lead)}<w:hyperlink `));
      const draft = spaced(linked(reply, a), "See ");
      const old = editPart(createSubDoc({ draft }).subDoc, "customXml/item1.xml", (xml) => xml.replace(/,"links":\[[^\]]*\]/g, ""));
      const sub = next(spaced(old, " "), draft);
      expect(sub.newComments).toBe(0);
      expect(readShownComments(sub.subDoc).at(-1)?.text[0]).toContain("Edited in the sub doc in round 1: See  ");
      const article = next(old, spaced(draft, " "));
      expect(listed(article.subDoc)[0]).toContain(`Edited ${kind}`);
      expect(readShownComments(article.subDoc)).toHaveLength(reply ? 2 : 1);
    });

    test(`the fragment on an external ${kind} link is part of its destination`, () => {
      const withAnchor = (anchor: string) => editPart(linked(reply, a), "word/comments.xml", (xml) => xml.replace("<w:hyperlink ", `<w:hyperlink w:anchor="${anchor}" `));
      const draft = withAnchor("part1");
      const one = createSubDoc({ draft }).subDoc;
      expect(readShownComments(one).at(-1)?.links).toEqual([a + "#part1"]);
      const two = next(one, withAnchor("part2"));
      expect(two.newComments).toBe(1);
      expect(readShownComments(two.subDoc).at(-1)?.links).toEqual([a + "#part2"]);
      const edited = editPart(one, "word/_rels/comments.xml.rels", (xml) => xml.replace("#part1", "#part2"));
      expect(readShownComments(next(edited, draft).subDoc).flatMap(({ links }) => links)).toEqual([a + "#part1", a + "#part2"]);
    });

    test(`different link edits to copies of the same ${kind} are both kept`, () => {
      const draft = linked(reply, a);
      const file = new CommentedFile(createSubDoc({ draft }).subDoc);
      file.copy(file.find("tr", "FN 1 ATL", "FN 1"));
      const c = "https://example.org/C";
      const edited = editParts(file.save(), {
        "word/comments.xml": (xml) => xml.replace(/r:id="rIdLink1"/, 'r:id="second"'),
        "word/_rels/comments.xml.rels": (xml) => xml.replace(/<Relationship .*?\/>/, (rel) => rel.replace(a, b) + rel.replace(a, c).replace("rIdLink1", "second")),
      });
      expect(readShownComments(next(edited, draft).subDoc).flatMap(({ links }) => links).sort()).toEqual([a, b, c]);
    });

    test(`an older ${kind} stored tabs as spaces, so the first comparison is uncertain`, () => {
      const plain = discussion(reply, "See Source");
      const old = editPart(createSubDoc({ draft: plain }).subDoc, "customXml/item1.xml", (xml) => xml.replace(/,"links":\[\]/g, ""));
      const draft = editPart(plain, "word/comments.xml", (xml) => xml.replace("See Source", "See</w:t><w:tab/><w:t>Source"));
      const two = next(old, draft);
      expect(listed(two.subDoc)[0]).toContain(reply ? "Reply that may be edited" : "Comment that may be edited");
      expect(strFromU8(unzipSync(two.subDoc)["word/comments.xml"]!)).toContain("<w:tab/>");
      expect(next(two.subDoc, draft).newComments).toBe(0);
      expect(listed(next(two.subDoc, plain).subDoc)[0]).toContain(`Edited ${kind}`);
    });

    test(`an older linked ${kind} follows the draft to another entry without inventing an answer`, () => {
      const at = (n: number, url: string) => editParts(linked(reply, url), {
        "word/document.xml": () => strFromU8(unzipSync(buildDraft({
          body: n === 1 ? LAMPS + OILS : p(t("Lamps glow now."), fn(1)) + p(on(1, t("Oil")), t(" burns."), fn(2)),
          footnotes: NOTES,
        }))["word/document.xml"]!),
        "word/footnotes.xml": () => strFromU8(unzipSync(buildDraft({ body: LAMPS + OILS, footnotes: NOTES }))["word/footnotes.xml"]!),
      });
      const old = editPart(createSubDoc({ draft: at(1, a) }).subDoc, "customXml/item1.xml", (xml) => xml.replace(/,"links":\[[^\]]*\]/g, ""));
      const same = next(old, at(2, a));
      expect(same.newComments).toBe(0);
      expect(readShownComments(same.subDoc).map(({ entry }) => entry)).toEqual(reply ? ["FN 2", "FN 2"] : ["FN 2"]);
      const changed = next(old, at(2, b));
      expect(listed(changed.subDoc)[0]).toContain(reply ? "Reply that may be edited" : "Comment that may be edited");
      expect(readShownComments(changed.subDoc).flatMap(({ links }) => links).sort()).toEqual([a, b]);
    });

    test(`an internal ${kind} bookmark stays internal when its name changes`, () => {
      const anchored = (name: string) => editPart(discussion(reply, "Source"), "word/comments.xml", (xml) =>
        xml.replace(t("Source"), `<w:hyperlink w:anchor="${name}">${t("Source")}</w:hyperlink>`));
      const one = createSubDoc({ draft: anchored("Lamp") }).subDoc;
      const two = next(one, anchored("Wick"));
      expect(two.newComments).toBe(1);
      const xml = strFromU8(unzipSync(two.subDoc)["word/comments.xml"]!);
      expect(xml).toContain("Bookmark destination for “Source” — #Wick");
      expect(xml).not.toContain("w:hyperlink");
      expect(xml).not.toContain("w:anchor=");
      expect(next(two.subDoc, anchored("Wick")).newComments).toBe(0);
      expect(readShownComments(next(two.subDoc, anchored("Wick")).subDoc)).toHaveLength(reply ? 2 : 1);
      expect(unzipSync(two.subDoc)["word/_rels/comments.xml.rels"]).toBeUndefined();
      const lost = editPart(two.subDoc, "customXml/item1.xml", (xml) => xml.replace(/>[^<]+</, ">damaged<"));
      const recovered = next(lost, anchored("Wick"));
      expect(brief(recovered.subDoc)).toEqual(brief(two.subDoc));
      expect(recovered.warnings.join(" ")).not.toContain("which comments in");
    });

    test(`deleting an older linked ${kind} does not invent an answer`, () => {
      const one = createSubDoc({ draft: linked(reply, a) }).subDoc;
      const old = editPart(one, "customXml/item1.xml", (xml) => xml.replace(/,"links":\[[^\]]*\]/g, ""));
      const draft = reply ? discussion(false, "Why?") : buildDraft({ body: p(t("Lamps glow now."), fn(1)), footnotes: { 1: "Lamp Act § 5." } });
      expect(readShownComments(next(old, draft).subDoc)).toHaveLength(reply ? 1 : 0);
    });

    test(`changed wording and a link on different words in an older ${kind} preserve both versions`, () => {
      const before = editPart(linked(reply, a), "word/comments.xml", (xml) => xml.replace("Source", "Alpha").replace("</w:hyperlink>", "</w:hyperlink>" + t(" Beta")));
      const after = editPart(linked(reply, a), "word/comments.xml", (xml) => xml.replace("Source", "Beta").replace("<w:hyperlink ", t("Alpha  ") + "<w:hyperlink "));
      const old = editPart(createSubDoc({ draft: before }).subDoc, "customXml/item1.xml", (xml) => xml.replace(/,"links":\[[^\]]*\]/g, ""));
      const two = next(old, after);
      expect(readShownComments(two.subDoc).flatMap(({ links }) => links)).toEqual([a, a]);
      expect(readShownComments(two.subDoc).at(-1)?.text.join(" ")).toContain("which link changed");
      expect(listed(two.subDoc)[0]).toContain(`Edited ${kind}`);
    });

    test(`recovery does not blame either file for an unresolved ${kind} link`, () => {
      const one = createSubDoc({ draft: linked(reply, a) }).subDoc;
      const lost = editPart(one, "customXml/item1.xml", (xml) => xml.replace(/>[^<]+</, ">damaged<"));
      const two = next(lost, linked(reply, b));
      expect(readShownComments(two.subDoc).flatMap(({ links }) => links)).toEqual([b, a]);
      expect(readShownComments(two.subDoc).at(-1)?.text.join(" ")).toContain("which link changed");
    });

    test(`a supplementary symbol before a linked ${kind} label leaves the copy unchanged`, () => {
      const symbol = '<w:r><w16se:symEx xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" w16se:font="Segoe UI Emoji" w16se:char="1F642"/></w:r>';
      const draft = editPart(linked(reply, a), "word/comments.xml", (xml) => xml.replace("<w:hyperlink ", symbol + "<w:hyperlink "));
      const one = createSubDoc({ draft }).subDoc;
      const two = next(one, draft);
      expect(readShownComments(two.subDoc)).toHaveLength(reply ? 2 : 1);
      expect(two.newComments).toBe(0);
      expect(readShownComments(next(changeLink(one), draft).subDoc).flatMap(({ links }) => links)).toEqual([a, b]);
    });

    test(`a ${kind} anchor appends to the full relationship target`, () => {
      const at = (url: string) => editPart(linked(reply, url), "word/comments.xml", (xml) => xml.replace("<w:hyperlink ", '<w:hyperlink w:anchor="x" '));
      const two = next(createSubDoc({ draft: at(a + "#old") }).subDoc, at(a + "#new"));
      expect(two.newComments).toBe(1);
      expect(readShownComments(two.subDoc).at(-1)?.links).toEqual([a + "#new#x"]);
    });

    test(`upgrading a ${kind} with a legacy symbol compares the actual copies`, () => {
      const symbol = '<w:r><w16se:symEx xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" w16se:font="Segoe UI Emoji" w16se:char="1F642"/></w:r>';
      const draft = editPart(linked(reply, a), "word/comments.xml", (xml) => xml.replace("<w:hyperlink ", symbol + "<w:hyperlink "));
      const legacy = editPart(createSubDoc({ draft }).subDoc, "customXml/item1.xml", (xml) =>
        xml.replace(/,"links":\[[^\]]*\]/g, "").replace('"text":"\\ud83d\\ude42Source"', '"text":"[symbol]Source","symbols":[{"start":0,"end":8}]'));
      expect(readSubDoc(legacy).record.comments!.at(-1)).toMatchObject({ text: "[symbol]Source", symbols: [{ start: 0, end: 8 }] });
      const same = next(legacy, draft);
      expect(same.newComments).toBe(0);
      expect(readShownComments(same.subDoc)).toHaveLength(reply ? 2 : 1);
      const noId = editPart(draft, "word/commentsIds.xml", (xml) => xml.replace(/<w16cid:commentId .*?\/>/g, ""));
      expect(next(legacy, noId).newComments).toBe(0);
      const spaced = editPart(draft, "word/comments.xml", (xml) => xml.replace("Source", " Source"));
      expect(next(legacy, spaced).newComments).toBe(1);
      const changed = editPart(draft, "word/comments.xml", (xml) => xml.replace("1F642", "1F643"));
      const changedCopy = editPart(legacy, "word/comments.xml", (xml) => xml.replace("🙂", "🙃"));
      for (const two of [next(legacy, changed), next(changedCopy, draft)]) {
        expect(listed(two.subDoc)[0]).toContain(reply ? "Reply that may be edited" : "Comment that may be edited");
        expect(brief(two.subDoc).join(" ")).toContain("🙂");
        expect(brief(two.subDoc).join(" ")).toContain("🙃");
        expect(brief(two.subDoc).join(" ")).toContain("didn't record the original symbol");
      }
      expect(next(same.subDoc, changed).newComments).toBe(1);
      expect(next(legacy, linked(reply, a)).newComments).toBe(1);
      expect(listed(next(legacy, changeLink(draft)).subDoc)[0]).toContain(reply ? "Reply that may be edited" : "Comment that may be edited");
    });

    test(`recovery compares the projected ${kind} with internal and external links`, () => {
      const mixed = (url: string, lead: string) => editPart(linked(reply, url), "word/comments.xml", (xml) =>
        xml.replace("<w:hyperlink ", `<w:hyperlink w:anchor="Lamp">${t("See")}</w:hyperlink>${t(lead)}<w:hyperlink `));
      const first = createSubDoc({ draft: mixed(a, " ") }).subDoc;
      const lost = editPart(first, "customXml/item1.xml", (xml) => xml.replace(/>[^<]+</, ">damaged<"));
      expect(brief(next(lost, mixed(a, " ")).subDoc)).toEqual(brief(first));
      const space = next(lost, mixed(a, "  "));
      expect(readShownComments(space.subDoc).at(-1)?.text[0]).toContain("which file changed");
      const link = next(lost, mixed(b, " "));
      expect(readShownComments(link.subDoc).flatMap(({ links }) => links)).toEqual([b, a]);
      expect(readShownComments(link.subDoc).at(-1)?.text[0]).toContain("which link changed");
    });

    test(`a bare ${kind} bookmark from an older tool is recognized after record loss`, () => {
      const draft = editPart(discussion(reply, "Source"), "word/comments.xml", (xml) =>
        xml.replace(t("Source"), `<w:hyperlink w:anchor="Lamp">${t("Source")}</w:hyperlink>`));
      // The older writer left only the label. Neither the bookmark nor a note survived.
      const old = createSubDoc({ draft: discussion(reply, "Source") }).subDoc;
      const lost = editPart(old, "customXml/item1.xml", (xml) => xml.replace(/>[^<]+</, ">damaged<"));
      const recovered = next(lost, draft);
      expect(brief(recovered.subDoc)).toEqual(brief(createSubDoc({ draft }).subDoc));
      expect(recovered.warnings.join(" ")).not.toContain("which comments in");
    });

    test(`mixed legacy symbols in a ${kind} survive an ID change without a false edit`, () => {
      const icons = '<w:r><w16se:symEx xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" w16se:font="Segoe UI Emoji" w16se:char="1F642"/></w:r><w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>';
      const draft = editPart(linked(reply, a), "word/comments.xml", (xml) => xml.replace("<w:hyperlink ", icons + "<w:hyperlink "));
      const legacy = editPart(createSubDoc({ draft }).subDoc, "customXml/item1.xml", (xml) =>
        xml.replace(/,"links":\[[^\]]*\]/g, "").replace('"text":"\\ud83d\\ude42[symbol]Source","symbols":[{"start":2,"end":10}]', '"text":"[symbol][symbol]Source","symbols":[{"start":0,"end":8},{"start":8,"end":16}]'));
      expect(readSubDoc(legacy).record.comments!.at(-1)?.text).toBe("[symbol][symbol]Source");
      const renumbered = editPart(legacy, "word/commentsIds.xml", (xml) => xml.replaceAll(reply ? "10000002" : "10000001", "20000007"));
      for (const previous of [legacy, renumbered]) {
        const two = next(previous, draft);
        expect(two.newComments).toBe(0);
        expect(readShownComments(two.subDoc)).toHaveLength(reply ? 2 : 1);
      }
    });

    test(`renumbering two indistinguishable legacy records invents no edits or answers for a ${kind}`, () => {
      const base = draftWith(p(t("Lamps "), on(1, on(2, t("glow"))), t(" now."), fn(1)), { 1: "Lamp Act § 5." }, comment(1, "Left"), comment(2, "Right"),
        ...(reply ? [comment(3, "Left reply", { author: "Editor B", replyTo: "10000001" }), comment(4, "Right reply", { author: "Editor B", replyTo: "10000002" })] : []));
      const words = (code: string) => t("See ") + `<w:r><w16se:symEx xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" w16se:font="Segoe UI Emoji" w16se:char="${code}"/></w:r>` + t(" Source");
      const draft = editPart(base, "word/comments.xml", (xml) => xml.replace(t("Left"), words("1F642")).replace(t("Right"), words("1F643"))
        .replace(t("Left reply"), words("1F644")).replace(t("Right reply"), words("1F645")));
      const old = editPart(createSubDoc({ draft }).subDoc, "customXml/item1.xml", (xml) =>
        xml.replace(/"text":"See \\ud83d\\ude4[2-5] Source","links":\[\]/g, '"text":"See [symbol] Source","symbols":[{"start":4,"end":12}]'));
      expect(readSubDoc(old).record.comments!.map(({ text }) => text)).toEqual(Array(reply ? 4 : 2).fill("See [symbol] Source"));
      const renumbered = editPart(old, "word/commentsIds.xml", (xml) => xml.replaceAll("1000000", "2000000"));
      for (const previous of [old, renumbered]) {
        const result = next(previous, draft);
        expect(brief(result.subDoc)).toEqual(brief(old));
        expect(listed(result.subDoc).join(" ")).not.toMatch(/Edited (comment|reply)/);
      }
    });
  }
});
