import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, customFn, fn, p, t, type DraftParts } from "./fixtures/draft";
import { gone, parMark, tracked } from "./fixtures/tracked-shapes";
import { addComments, commentEnd, commentStart, editParts, type CommentToWrite } from "./known-answer/comments";
import { invented } from "./known-answer/invented";
import { buildPair } from "./known-answer/markup";
import { editBody, editEntries, editPart } from "./support/edit-word";
import { readBack } from "./support/read-back";
import { readLinesUnder, readShownComments, type ShownComment } from "./support/read-comments";

const comment = (id: number, text: string, more: Partial<CommentToWrite> = {}): CommentToWrite => ({
  id,
  durableId: `1000000${id}`,
  author: "Editor A",
  date: "2026-01-05T10:00:00Z",
  text,
  resolved: false,
  ...more,
});
/** Words with a comment on them. */
const on = (id: number, ...content: string[]) => commentStart(id) + content.join("") + commentEnd(id);
const NOTE = "<w:r><w:footnoteRef/></w:r>";
/** The end of the tool's note in an entry that doesn't show all of what a comment was on. */
const REST = "This entry doesn't show all of the part of the article that the comment was on.";
const NO_WORDS = "In the article, this comment wasn't on any words that the sub doc shows.";

/** Makes a draft where every comment that has a range says "Comment 1" and so on. */
function draftWith(body: string, footnotes: Record<number, string> = { 1: "One.", 2: "Two.", 3: "Three.", 9: "Doe is a lamplighter." }, comments?: CommentToWrite[], more: Partial<DraftParts> = {}) {
  const ids = [...new Set([...(body + Object.values(footnotes).join("")).matchAll(/commentReference w:id="(\d+)"/g)].map(([, id]) => Number(id)))];
  return addComments(buildDraft({ body, footnotes, ...more }), comments ?? ids.map((id) => comment(id, `Comment ${id}`)));
}
const make = (draft: Uint8Array) => {
  const { subDoc, warnings } = createSubDoc({ draft });
  return { subDoc, warnings, shown: readShownComments(subDoc), others: readLinesUnder(subDoc, OTHERS).slice(1) };
};
const OTHERS = "Other article comments";
/** Where each comment is, such as "FN 1 ATL: glow" or "Other: town", and what it says. */
const brief = (shown: ShownComment[]) => shown.map(({ entry, field, on, text }) => [`${entry === OTHERS ? "Other" : `${entry} ${field}`}: ${on}`, ...text]);
/** The same without the copies in the full sentence field, which the entries of the other footnotes in the sentence have. */
const inOwnEntry = (shown: ShownComment[]) => brief(shown.filter(({ field }) => field !== "Full sentence"));
const TOLD = "tied to a footnote in the sub doc.";

test("a comment is on the same words of the ATL or BTL, in the first row only", () => {
  const { shown, warnings } = make(
    draftWith(
      p(t("Lamps "), on(1, t("gl"), t("ow")), t(" at night"), fn(1), t(" and "), on(2, t("oil burns.")), fn(2)),
      { 1: p(NOTE, t(" See Lamp v. Oil, 12 U.S. 34 (1804); "), on(3, t("Wick v. Glass")), t(", 13 U.S. 5 (1805).")), 2: p(NOTE, t(" First.")) + p(t("Second "), on(4, t("line")), t(".")) },
    ),
  );
  expect(brief(shown)).toEqual([
    ["FN 1 ATL: glow", "Comment 1"],
    ["FN 1 BTL: Wick v. Glass", "Comment 3"],
    ["FN 1 Full sentence: oil burns.", "Comment 2"],
    ["FN 2 ATL: oil burns.", "Comment 2"],
    ["FN 2 BTL: line", "Comment 4"],
    ["FN 2 Full sentence: glow", "Comment 1"],
  ]);
  expect(warnings).toEqual([]);
});

test("a comment can cover several lines, part of a link and words that other comments are on", () => {
  const { shown } = make(
    draftWith(p(on(1, on(2, t("Lamps")), t(" glow")), on(3, t(".")), fn(1)) + p(t("Oil."), fn(2)), {
      1: p(NOTE, t(" See "), on(4, t("Doe, "), "<w:r><w:rPr><w:i/></w:rPr><w:t>supra</w:t></w:r>", t(" no")), t("te 2.")) + p(on(5, t("One"))) + p(t("Two.")),
      2: p(NOTE, t(" "), commentStart(6), t("First.")) + p(t("Second"), commentEnd(6), t(".")),
    }),
  );
  expect(brief(shown).sort()).toEqual([
    ["FN 1 ATL: .", "Comment 3"],
    ["FN 1 ATL: Lamps glow", "Comment 1"],
    ["FN 1 ATL: Lamps", "Comment 2"],
    ["FN 1 BTL: Doe, supra no", "Comment 4"],
    ["FN 1 BTL: One", "Comment 5"],
    ["FN 2 BTL: First.\nSecond", "Comment 6"],
  ]);
});

test("authors, dates, replies and resolved status are kept", () => {
  const thread = [
    comment(1, "Check & <fix>", { author: 'Ana "A" Ruiz', resolved: true }),
    comment(2, "Fixed.", { author: "Editor B", date: "2026-02-06T08:30:00Z", replyTo: "10000001", resolved: true }),
    comment(3, "Thanks.", { author: "Editor C", date: "2026-02-07T08:30:00Z", replyTo: "10000001", resolved: true }),
    comment(4, "Another", { author: "Editor B" }),
  ];
  const draft = draftWith(p(t("Lamps "), on(1, on(2, on(3, t("glow")))), t(" "), on(4, t("often.")), fn(1)), undefined, thread);
  const extensible = editParts(draft, {
    "[Content_Types].xml": (xml) => xml.replace("</Types>", '<Override PartName="/word/commentsExtensible.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/></Types>'),
    "word/_rels/document.xml.rels": (xml) => xml.replace("</Relationships>", '<Relationship Id="utc" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/></Relationships>'),
    "word/commentsExtensible.xml": () =>
      '<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"><w16cex:commentExtensible w16cex:durableId="10000002" w16cex:dateUtc="2026-02-06T13:30:00Z"/></w16cex:commentsExtensible>',
  });
  const place = { entry: "FN 1", field: "ATL", on: "glow", links: [], resolved: true };
  expect(make(extensible).shown).toEqual([
    { ...place, author: 'Ana "A" Ruiz', text: ["Check & <fix>"], date: "2026-01-05T10:00:00Z", durableId: "10000001" },
    { ...place, author: "Editor B", text: ["Fixed."], date: "2026-02-06T08:30:00Z", dateUtc: "2026-02-06T13:30:00Z", durableId: "10000002", replyTo: "Check & <fix>" },
    { ...place, author: "Editor C", text: ["Thanks."], date: "2026-02-07T08:30:00Z", durableId: "10000003", replyTo: "Check & <fix>" },
    { ...place, on: "often.", author: "Editor B", text: ["Another"], date: "2026-01-05T10:00:00Z", durableId: "10000004", resolved: false },
  ]);
});

test("a comment keeps its lines, formatting and links, and one from an old version of Word has no replies", () => {
  const draft = draftWith(p(on(1, t("Lamps")), t(" "), on(2, t("glow.")), fn(1)));
  const old = editParts(draft, {
    "word/comments.xml": (xml) =>
      xml
        .replace("<w:comments ", '<w:comments xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
        .replace(/ w14:paraId="[^"]*"/g, "")
        .replace(/<w:t [^>]*>Comment 1<\/w:t><\/w:r><\/w:p>/, '<w:rPr><w:strike/></w:rPr><w:t>First</w:t><w:br/><w:t>line</w:t></w:r></w:p><w:p/><w:p><w:hyperlink r:id="web"><w:r><w:t>here</w:t></w:r></w:hyperlink></w:p>'),
    "word/_rels/comments.xml.rels": () =>
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="web" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/></Relationships>',
  });
  const { subDoc, shown } = make(old);
  expect(shown.map(({ text, links }) => ({ text, links }))).toEqual([
    { text: ["~~Firstline~~", "", "here"], links: ["https://example.com/?a=1&b=2"] },
    { text: ["Comment 2"], links: [] },
  ]);
  expect(strFromU8(unzipSync(subDoc)["word/comments.xml"]!)).toContain("<w:br/>");
});

/** What tracked changes do to a comment. Each has the text of the article, and where the comment ends up with the tool's note. */
const EDITED: [name: string, body: string, expected: string[][], other?: string][] = [
  ["some words deleted", p(t("Lamps "), on(1, tracked("del", gone("almost ")), t("always")), t(" glow."), fn(1)), [["always", '~~almost ~~always', 'deleted "almost"']]],
  ["the end deleted", p(on(1, t("Lamps glow"), tracked("del", gone(" at night"))), t("."), fn(1)), [["Lamps glow", "Lamps glow~~ at night~~", 'deleted "at night"']]],
  ["words inserted", p(t("Lamps "), on(1, t("glow"), tracked("ins", t(" often"))), t("."), fn(1)), [["glow often", "glow__ often__", 'inserted "often"']]],
  ["words replaced", p(t("Lamps "), on(1, tracked("del", gone("never")), tracked("ins", t("often"))), t(" glow."), fn(1)), [["often", "~~never~~__often__", 'deleted "never" and inserted "often"']]],
  ["all deleted, with a word after", p(t("Lamps "), on(1, tracked("del", gone("never "))), t("glow, at night."), fn(1)), [["glow", "~~never~~", 'deleted "never"']]],
  ["all deleted at the end of the ATL", p(t("Lamps glow"), on(1, tracked("del", gone(" often"))), fn(1), t(" at night"), fn(2)), [["glow", "~~often~~", 'deleted "often"']]],
  ["all deleted at the start of the ATL after a mark", p(t("Lamps glow"), fn(1), on(1, tracked("del", gone(" only"))), t(" at night"), fn(2)), [["at", "~~only~~", 'deleted "only"', "FN 2"]]],
  ["all deleted, with only a period after", p(t("Lamps glow "), on(1, tracked("del", gone("often"))), t("."), fn(1)), [["glow", "~~often~~", 'deleted "often"']]],
  ["inserted, then deleted", p(t("Lamps "), on(1, tracked("ins", tracked("del", gone("never ")))), t("glow."), fn(1)), [["glow", "~~never~~", 'inserted and then deleted "never"']]],
  ["a changed number deleted", p(t("Lamps "), on(1, tracked("del", gone("burn 8")), tracked("ins", tracked("del", gone("9")))), t(" hours."), fn(1)), [["hours", "~~burn 89~~", 'deleted "burn 8" and inserted and then deleted "9"']]],
  ["the whole ATL replaced", p(on(1, tracked("del", gone("Lamps glow."))), tracked("ins", t("Oil burns.")), fn(1)), [["Oil", "~~Lamps glow.~~", 'deleted "Lamps glow."']]],
  ["the whole ATL deleted", p(on(1, tracked("del", gone("Lamps glow."))), fn(1)), [["(This footnote's paragraph has no visible text.)", "~~Lamps glow.~~", 'deleted "Lamps glow."']]],
  ["a space deleted", p(t("Lamps glow "), on(1, t("to"), tracked("del", gone(" ")), t("day")), t("."), fn(1)), [["today", "to~~ ~~day", "deleted a space"]]],
  ["a footnote deleted, but not its sentence", p(t("Lamps "), on(1, tracked("del", gone("never "))), t("glow"), tracked("del", fn(1)), t(" at night."), fn(2)), [["glow", "~~never~~", 'deleted "never"']]],
  ["two marks that no longer share an ATL", p(t("Lamps "), on(1, tracked("del", gone("never "))), t("glow."), fn(1), tracked("ins", t(" Oil burns.")), fn(2)), [["glow", "~~never~~", 'deleted "never"']]],
  ["punctuation after a mark deleted with the words", p(t("Lamps glow"), fn(1), on(1, tracked("del", gone(", mostly"))), t(", and burn."), fn(2)), [["and", "~~, mostly~~", 'deleted ", mostly"', "FN 2"]]],
  ["a sentence deleted with its footnote", p(on(1, tracked("del", gone("Lamps glow."))), tracked("del", fn(1)), t(" Oil burns."), fn(2)), [["Lamps glow.", "~~Lamps glow.~~", 'deleted "Lamps glow."', "Other"]], "Deleted in the article: “Lamps glow.”"],
  ["a paragraph deleted with its footnote", p(parMark("del"), on(1, tracked("del", gone("Lamps glow."))), tracked("del", fn(1))) + p(t("Oil burns."), fn(2)), [["Lamps glow.", "~~Lamps glow.~~", 'deleted "Lamps glow."', "Other"]], "Deleted in the article: “Lamps glow.”"],
  ["words deleted from two ATLs", p(t("Lamps "), on(1, tracked("del", gone("glow")), fn(1), tracked("del", gone(" at night"))), t(" still."), fn(2)), [["Lamps", "~~glow at night~~", 'deleted "glow at night"'], ["still", "~~glow at night~~", 'deleted "glow at night"', "FN 2"]]],
];
for (const [name, body, expected, other] of EDITED) {
  test(`a comment on edited words: ${name}`, () => {
    const { shown, warnings, others } = make(draftWith(body));
    expect(inOwnEntry(shown)).toEqual(
      expected.flatMap(([words, had, changes, entry = "FN 1"]) => {
        const place = `${entry === "Other" ? entry : `${entry} ATL`}: ${words}`;
        return [[place, "Comment 1"], [place, `In the article, this comment was on "${had}"`, `Tracked changes ${changes}.`]];
      }),
    );
    expect(others).toEqual(other ? [other] : []);
    const about = warnings.filter((warning) => warning.includes("article comment"));
    expect(about).toEqual(other ? [`1 article comment isn't ${TOLD} It is under “Other article comments” near the end of it.`] : []);
  });
}

test("a comment on deleted words of a BTL is on the next word there, or the one before", () => {
  const { shown } = make(
    draftWith(p(t("Lamps."), fn(1)) + p(t("Oil."), fn(2)), {
      1: p(NOTE, t(" See "), on(1, tracked("del", gone("also "))), t("Lamp 9.")),
      2: p(NOTE, t(" See Oil 5"), on(2, tracked("del", gone(" and 6"))), t(".")),
    }),
  );
  expect(brief(shown).map(([place]) => place)).toEqual(["FN 1 BTL: Lamp", "FN 1 BTL: Lamp", "FN 2 BTL: 5", "FN 2 BTL: 5"]);
});

const move = (tag: "moveFrom" | "moveTo", name: string, ...content: string[]) =>
  `<w:${tag}RangeStart w:id="${name.length + 70}" w:author="Editor A" w:date="2026-01-01T00:00:00Z" w:name="${name}"/>${tracked(tag, ...content)}<w:${tag}RangeEnd w:id="${name.length + 70}"/>`;

test("a comment follows moved words to another footnote's entry", () => {
  const moved = [["FN 2 ATL: burns", "Comment 1"], ["FN 2 ATL: burns", 'In the article, this comment was on "==burns=="', 'Tracked changes moved "burns" from somewhere else.']];
  // Word copies the comment to the new place. Other programs may leave it in the old one.
  for (const [there, comments] of [[t("burns"), 1], [on(2, t("burns")), 2]] as const) {
    const body = p(move("moveFrom", "a", t("Oil "), on(1, t("burns")), t(" well. ")), t("Lamps glow."), fn(1)) + p(move("moveTo", "a", t("Oil "), there, t(" well. ")).replace(/ $/, ""), fn(2));
    const both = [comment(1, "Comment 1"), comment(2, "Comment 1")].slice(0, comments);
    const { subDoc, shown } = make(draftWith(body, undefined, both));
    expect(brief(shown)).toEqual(moved);
    expect(readSubDoc(subDoc).record.comments![0]).toMatchObject({ id: shown[0]!.durableId, from: "article", articleIds: comments === 2 ? ["10000002", "10000001"] : ["10000001"] });
  }
});

test("a comment that Word stored in both places of a move keeps every reply once", () => {
  const body =
    p(move("moveFrom", "a", on(1, on(2, on(3, t("Oil burns. "))))), t("Lamps glow."), fn(1)) + p(move("moveTo", "a", on(4, on(5, t("Oil burns.")))), fn(2));
  const { shown } = make(
    draftWith(body, undefined, [
      comment(1, "Why?"),
      comment(2, "Because.", { replyTo: "10000001" }),
      comment(3, "Added in the old place.", { replyTo: "10000001" }),
      comment(4, "Why?"),
      comment(5, "Because.", { replyTo: "10000004" }),
    ]),
  );
  expect(brief(shown).map(([place, text]) => [place, text])).toEqual([
    ["FN 2 ATL: Oil burns.", "Why?"],
    ["FN 2 ATL: Oil burns.", "Because."],
    ["FN 2 ATL: Oil burns.", "Added in the old place."],
    ["FN 2 ATL: Oil burns.", expect.stringContaining("In the article")],
  ]);
});

const cite = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, i) => comment(from + i, "Cite?"));

test("a comment whose words were moved to two places is in both", () => {
  const body =
    p(on(1, move("moveFrom", "a", t("Oil ")), move("moveFrom", "bb", t("burns"))), t(" Lamps glow."), fn(1)) + p(move("moveTo", "a", t("Oil ")), t("lasts."), fn(2)) + p(t("Wax "), move("moveTo", "bb", t("burns")), t("."), fn(3));
  expect(brief(make(draftWith(body)).shown)).toEqual([
    ["FN 2 ATL: Oil", "Comment 1"],
    ["FN 2 ATL: Oil", 'In the article, this comment was on "==Oil ==~~burns~~"', 'Tracked changes moved "Oil" from somewhere else and moved "burns" somewhere else.'],
    ["FN 3 ATL: burns", "Comment 1"],
    ["FN 3 ATL: burns", 'In the article, this comment was on "~~Oil ~~==burns=="', 'Tracked changes moved "burns" from somewhere else and moved "Oil" somewhere else.'],
  ]);
});

test("the note tells what was deleted before and after a move, and what was moved within the commented words", () => {
  const after = p(move("moveFrom", "a", on(1, t("very dark"))), t(" Lamps glow."), fn(1)) + p(t("Oil is "), move("moveTo", "a", t("very"), tracked("del", gone(" dark"))), t(" thick."), fn(2));
  expect(brief(make(draftWith(after)).shown)).toEqual([
    ["FN 2 ATL: very", "Comment 1"],
    ["FN 2 ATL: very", 'In the article, this comment was on "==very==~~ dark~~"', 'Tracked changes moved "very" from somewhere else and moved and then deleted "dark".'],
  ]);
  const all = p(move("moveFrom", "a", on(1, t("burns"))), t(" Lamps glow."), fn(1)) + p(t("Oil "), move("moveTo", "a", tracked("del", gone("burns "))).replace("burns ", "burns"), t(" lasts."), fn(2));
  expect(brief(make(draftWith(all)).shown)).toEqual([
    ["FN 2 ATL: lasts", "Comment 1"],
    ["FN 2 ATL: lasts", 'In the article, this comment was on "~~burns~~"', 'Tracked changes moved and then deleted "burns".'],
  ]);
  const before = p(on(1, tracked("del", gone("never ")), move("moveFrom", "a", t("burns"))), t(" Lamps glow."), fn(1)) + p(t("Oil "), move("moveTo", "a", on(2, t("burns"))), t("."), fn(2));
  expect(brief(make(draftWith(before, undefined, cite(1, 2))).shown)).toEqual([
    ["FN 2 ATL: burns", "Cite?"],
    ["FN 2 ATL: burns", 'In the article, this comment was on "~~never ~~==burns=="', 'Tracked changes deleted "never" and moved "burns" from somewhere else.'],
  ]);
  const within = p(on(1, move("moveFrom", "a", t("often ")), t("Lamps glow "), move("moveTo", "a", t("often "))), t("now."), fn(1));
  expect(brief(make(draftWith(within)).shown)[1]).toEqual(["FN 1 ATL: Lamps glow often", 'In the article, this comment was on "~~often ~~Lamps glow ==often=="', 'Tracked changes moved "often" within these words.']);
});

test("only a comment on the same words is taken for the copy of a moved one", () => {
  const body = p(move("moveFrom", "a", on(1, t("Oil")), t(" and "), on(2, t("wick"))), t(" Lamps glow."), fn(1)) + p(move("moveTo", "a", t("Oil"), t(" and "), on(3, t("wick"))), t(" burn."), fn(2));
  const { subDoc, shown } = make(draftWith(body, undefined, cite(1, 3)));
  expect(brief(shown).filter(([, text]) => text === "Cite?")).toEqual([["FN 2 ATL: Oil", "Cite?"], ["FN 2 ATL: wick", "Cite?"]]);
  expect(readSubDoc(subDoc).record.comments!.flatMap(({ articleIds }) => (articleIds ? [articleIds] : []))).toEqual([["10000001"], ["10000003", "10000002"]]);
});

test("a comment on a mark that was moved with its sentence is there once, without a warning", () => {
  const footnotes = { 1: "See Oil 5.", 2: "Two.", 3: "See Oil 5." };
  for (const [away, here] of [[(...xml: string[]) => move("moveFrom", "a", ...xml), (...xml: string[]) => move("moveTo", "a", ...xml)], [(...xml: string[]) => tracked("del", ...xml), (...xml: string[]) => tracked("ins", ...xml)]] as const) {
    const body = p(away(t("Oil burns."), on(1, fn(1))), t(" Lamps glow."), fn(2)) + p(here(t("Oil burns."), on(2, fn(3))));
    const { shown, warnings } = make(draftWith(body, footnotes, cite(1, 2)));
    expect(brief(shown)).toEqual([["FN 2 ATL: Oil burns.", "Cite?"]]);
    expect(warnings.join()).not.toContain("article comment");
  }
});

const HIDDEN = "<w:r><w:rPr><w:vanish/></w:rPr><w:t>check this</w:t></w:r>";
const ENDNOTE = '<w:r><w:endnoteReference w:id="1"/></w:r>';
const FLOATING = '<w:r><w:drawing><wp:anchor/></w:drawing></w:r>';
const point = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;

test("a comment that overlaps another one is only taken for the copy of the same words", () => {
  const body = p(move("moveFrom", "a", on(1, t("oil and "), on(2, t("wick")))), t(" Lamps glow."), fn(1)) + p(t("The "), move("moveTo", "a", t("oil and "), on(3, t("wick"))), t(" burn."), fn(2));
  const { shown } = make(draftWith(body, undefined, cite(1, 3)));
  expect(brief(shown).filter(([, text]) => text === "Cite?").sort()).toEqual([["FN 2 ATL: oil and wick", "Cite?"], ["FN 2 ATL: wick", "Cite?"]]);
});

test("a wider comment around the new place of a move isn't taken for the copy", () => {
  const away = p(t("Lamps glow "), move("moveFrom", "a", on(1, t("often "))), t("here."), fn(1));
  const both = [["FN 2 ATL: Oil often burns", "Cite?"], ["FN 2 ATL: often", "Cite?"]];
  for (const copy of [false, true]) {
    const words = copy ? on(3, t("often ")) : t("often ");
    const body = away + p(on(2, t("Oil "), move("moveTo", "a", words), t("burns")), t("."), fn(2));
    const { shown } = make(draftWith(body, undefined, cite(1, copy ? 3 : 2)));
    expect(brief(shown).filter(([, text]) => text === "Cite?").sort()).toEqual(both);
  }
});

test("a copied comment is there once, whatever was put between the moved words since", () => {
  const added = [t("truly "), tracked("ins", tracked("del", gone("truly "))), tracked("ins", t("truly ")), ENDNOTE, FLOATING, tracked("del", ENDNOTE)];
  for (const between of added) {
    const body =
      p(t("Lamps are "), move("moveFrom", "a", on(1, t("very dark "))), t("here."), fn(1)) + p(t("Oil is "), commentStart(2), move("moveTo", "a", t("very ")), between, move("moveTo", "a", t("dark ")), commentEnd(2), t("too."), fn(2));
    const { shown, warnings } = make(draftWith(body, undefined, cite(1, 2)));
    expect(brief(shown).filter(([, text]) => text === "Cite?")).toEqual([[expect.stringMatching(/^FN 2 ATL: very (truly )?dark$/), "Cite?"]]);
    expect(warnings.join()).not.toContain("article comment");
  }
});

test("a comment without words between two sentences isn't guessed to be on either", () => {
  for (const unshown of [HIDDEN, ENDNOTE, customFn(9)]) {
    for (const body of [p(t("Nobody cites this."), on(1, unshown), t(" Oil burns."), fn(1)), p(t("Lamps glow."), fn(1), on(1, unshown), t(" Oil burns."), fn(2))]) {
      const { shown, warnings, others } = make(draftWith(body));
      const line = `${unshown === HIDDEN ? "On hidden text." : "Not on any words."} The nearest sentence is “${body.includes("Nobody") ? "Nobody cites this." : "Lamps glow."}”`;
      const isCustom = unshown !== HIDDEN && unshown !== ENDNOTE;
      expect(others).toEqual([isCustom ? "Footnote with its own mark: “Doe is a lamplighter.”" : line]);
      expect(brief(shown)).toEqual([[`Other: ${isCustom ? "Doe is a lamplighter." : line}`, "Comment 1"]]);
      expect(warnings.join()).toContain(TOLD);
    }
    // Before the mark of its own sentence it is certain.
    expect(brief(make(draftWith(p(t("Lamps glow"), on(1, unshown), t("."), fn(1), t(" Oil."), fn(2)))).shown)).toEqual([["FN 1 ATL: Lamps glow.", "Comment 1"], ["FN 1 ATL: Lamps glow.", NO_WORDS]]);
  }
  for (const nothing of [on(1, t(" ")), point(1) + t(" ")]) {
    const { shown, warnings } = make(draftWith(p(t("Nobody cites this."), nothing, t("Oil burns."), fn(1)), undefined, [comment(1, "Comment 1")]));
    expect(brief(shown)).toEqual([["Other: Not on any words. The nearest sentence is “Nobody cites this.”", "Comment 1"]]);
    expect(warnings.join()).toContain(TOLD);
  }
  const { shown } = make(draftWith(p(t("Why glow?"), on(1, tracked("del", gone(" he asked."))), t(" Oil burns."), fn(1))));
  expect(brief(shown).map(([place]) => place)).toEqual(["Other: he asked.", "Other: he asked."]);
});

test("a comment on something without words that was moved is only in the new place", () => {
  for (const unshown of [HIDDEN, ENDNOTE, FLOATING]) {
    const ways: [(...xml: string[]) => string, (...xml: string[]) => string][] = [
      [(...xml) => move("moveFrom", "a", ...xml), (...xml) => move("moveTo", "a", ...xml)],
      [(...xml) => tracked("del", ...xml), (...xml) => tracked("ins", ...xml)],
    ];
    // If an endnote mark or a picture was deleted and inserted, nothing shows that it is the same one.
    for (const [away, here] of unshown === HIDDEN ? ways : ways.slice(0, 1)) {
      const body = p(t("Lamps glow "), away(t("often "), on(1, unshown)), t("here."), fn(1)) + p(t("Oil burns "), here(t("often "), on(2, unshown)), t("too."), fn(2));
      expect(brief(make(draftWith(body, undefined, cite(1, 2))).shown).filter(([, text]) => text === "Cite?")).toEqual([["FN 2 ATL: Oil burns often too.", "Cite?"]]);
    }
  }
  const body = p(t("Lamps glow "), move("moveFrom", "a", t("often "), on(1, ENDNOTE)), t("here."), fn(1)) + p(t("Oil burns "), move("moveTo", "a", t("often "), ENDNOTE), t("too."), fn(2));
  expect(brief(make(draftWith(body)).shown)[0]).toEqual(["FN 2 ATL: Oil burns often too.", "Comment 1"]);
});

test("comments on two different things without words are both kept", () => {
  for (const [away, here] of [["del", "ins"], ["moveFrom", "moveTo"]] as const) {
    for (const [one, other] of [[FLOATING, ENDNOTE], [ENDNOTE, ENDNOTE.replace('"1"', '"2"')]] as const) {
      const body = p(t("Lamps glow "), tracked(away, on(1, one)), t("here."), fn(1)) + p(t("Oil burns "), tracked(here, on(2, other)), t("too."), fn(2));
      const { shown } = make(draftWith(body, undefined, cite(1, 2)));
      expect(brief(shown).filter(([, text]) => text === "Cite?")).toHaveLength(2);
    }
  }
});

test("a comment on two moved paragraphs is in both entries, also if their words were deleted there", () => {
  const away = p(move("moveFrom", "a", commentStart(1), t("Wax melts."), fn(1))) + p(move("moveFrom", "a", t("Oil burns."), commentEnd(1), fn(2)));
  const parts = (one: string, two: string) => p(t("Lamps glow."), fn(3)) + p(move("moveTo", "a", one, fn(4))) + p(move("moveTo", "a", two, fn(5)));
  const notes = { 1: "One.", 2: "Two.", 3: "Three.", 4: "One.", 5: "Two." };
  const deleted = parts(tracked("del", gone("Wax melts.")), tracked("del", gone("Oil burns.")));
  expect(brief(make(draftWith(away + parts(t("Wax melts."), t("Oil burns.")), notes)).shown).filter(([, text]) => text === "Comment 1")).toEqual([["FN 2 ATL: Wax melts.", "Comment 1"], ["FN 3 ATL: Oil burns.", "Comment 1"]]);
  // The footnotes are still there, so they have entries, with nothing in their ATLs.
  const { shown, others } = make(draftWith(away + deleted, notes));
  expect(shown.filter(({ text }) => text[0] === "Comment 1").map(({ entry, field }) => `${entry} ${field}`)).toEqual(["FN 2 ATL", "FN 3 ATL"]);
  expect(others).toEqual([]);
});

/** The places of the first comment, and what is in the section at the end. */
const placesOf = (body: string, comments?: CommentToWrite[], notes = { 1: "One.", 2: "Two.", 3: "Three.", 4: "Four." }) => {
  const { shown, others } = make(draftWith(body, notes, comments));
  return [...brief(shown).filter(([place, text]) => !place!.startsWith("Other") && text === (comments?.[0]?.text ?? "Comment 1")).map(([place]) => place!), ...others];
};
const add = (...content: string[]) => tracked("ins", ...content);
const addedThenCut = (text: string) => add(tracked("del", gone(text)));

test("a comment on a deleted word of text that was added is in the entry that has that text", () => {
  const wax = t("Wax melts.") + fn(1);
  const oil = t(" Oil burns.") + fn(3);
  const very = on(1, addedThenCut("very "));
  const cases: [name: string, body: string, places: string[]][] = [
    ["an added sentence at the end", p(wax, add(t(" Lamps ")), very, add(t("glow."), fn(2))), ["FN 2 ATL: glow"]],
    ["an added sentence in the middle", p(wax, add(t(" Lamps ")), very, add(t("glow."), fn(2)), oil), ["FN 2 ATL: glow"]],
    ["with a word that is left", p(wax, add(t(" Lamps ")), on(1, addedThenCut("very "), add(t("glow"))), add(t("."), fn(2))), ["FN 2 ATL: glow"]],
    ["from the sentence before", p(t("Wax "), on(1, t("melts."), fn(1), add(t(" Lamps ")), addedThenCut("very ")), add(t("glow."), fn(2)), oil), ["FN 1 ATL: melts.", "FN 2 ATL: Lamps"]],
    ["an added paragraph", p(wax) + p(add(t("Lamps ")), very, add(t("glow."), fn(2))), ["FN 2 ATL: glow"]],
    ["the first word", p(wax, add(t(" ")), very, add(t("Lamps glow."), fn(2)), oil), ["FN 2 ATL: Lamps"]],
    ["the last word", p(wax, add(t(" Lamps glow")), on(1, addedThenCut(" often")), add(t("."), fn(2)), oil), ["FN 2 ATL: glow"]],
    ["footnotes that share the sentence", p(wax, add(t(" Lamps ")), very, add(t("glow"), fn(2), t(" at night"), fn(3), t("."))), ["FN 2 ATL: glow", "FN 3 Full sentence: glow"]],
    ["the last word before a second footnote of the sentence", p(add(t("Lamps glow"), fn(1), t(" at night")), on(1, addedThenCut(" often")), add(fn(2), t("."))), ["FN 1 Full sentence: night", "FN 2 ATL: night"]],
    ["an added part of an old sentence", p(t("Wax melts "), add(t("and lamps ")), very, add(t("glow ")), t("now."), fn(1)), ["FN 1 ATL: glow"]],
    ["an added sentence without a footnote", p(wax, add(t(" Lamps ")), very, add(t("glow.")), oil), ["Deleted in the article: “very”"]],
    ["the whole added sentence with its footnote", p(wax, on(1, add(tracked("del", gone(" Lamps glow."), fn(2)))), oil), ["Deleted in the article: “Lamps glow.”"]],
    ["the whole added sentence before its footnote", p(wax, on(1, addedThenCut(" Lamps glow.")), add(fn(2)), oil), ["FN 2 ATL: Wax melts."]],
    ["the whole old sentence before its footnote", p(wax, on(1, tracked("del", gone(" Lamps glow."))), fn(2), oil), ["FN 2 ATL: Wax melts."]],
    ["the whole old sentence before two footnotes", p(wax, on(1, tracked("del", gone(" Lamps glow."))), fn(2), fn(4), oil), ["FN 2 ATL: Wax melts.", "FN 3 ATL: Wax melts."]],
    ["old words of a sentence without a footnote, before an added one that lost a word", p(wax, t(" Lamps "), on(1, tracked("del", gone("often "))), t("glow."), add(t(" ")), addedThenCut("Dim "), add(t("Wicks last."), fn(2)), oil), ["Deleted in the article: “often”"]],
    ["an old sentence replaced before its footnote", p(wax, on(1, tracked("del", gone(" Lamps glow."))), add(t(" Wicks last.")), fn(2), oil), ["FN 2 ATL: Wicks"]],
    ["beside an old word that is deleted too", p(wax, on(1, tracked("del", gone(" Dim")), addedThenCut(" Bright")), add(t(" Lamps glow.")), fn(2), oil), ["FN 2 ATL: Lamps"]],
  ];
  for (const [name, body, places] of cases) expect([name, ...placesOf(body)]).toEqual([name, ...places]);
});

test("a comment on a deleted sentence whose mark is still there isn't in the entry of an added sentence before it", () => {
  const oil = t("Oil dims.") + fn(1);
  const lamps = on(1, tracked("del", gone(" Lamps glow."))) + fn(3) + t(" Glass cracks.") + fn(4);
  const cases: [name: string, body: string][] = [
    ["added", p(oil, add(t(" Wax melts."), fn(2)), lamps)],
    ["moved in", p(oil, move("moveTo", "a", t(" Wax melts."), fn(2)), lamps) + p(move("moveFrom", "a", t(" Wax melts."), fn(5)))],
    ["with an added word", p(oil, t(" Wax "), add(t("melts.")), fn(2), lamps)],
    ["the deleted one was moved in", p(oil, t(" Wax melts."), fn(2), move("moveTo", "a", on(1, tracked("del", gone(" Lamps glow."))), fn(3)), t(" Glass cracks."), fn(4)) + p(move("moveFrom", "a", t(" Lamps glow."), fn(5)))],
    ["old", p(oil, t(" Wax melts."), fn(2), lamps)],
  ];
  const notes = { 1: "One.", 2: "Two.", 3: "Three.", 4: "Four.", 5: "Five." };
  for (const [name, body] of cases) expect([name, ...placesOf(body, undefined, notes)]).toEqual([name, "FN 3 ATL: Wax melts."]);
});

test("a comment on deleted words of a sentence that another footnote's mark is on now is in that entry", () => {
  // The mark's own sentence is gone, so its ATL is the one before.
  const dim = tracked("del", gone(" Dim.")) + fn(2);
  const both = p(on(1, tracked("del", gone("Old ")), t("Lamps glow."), fn(1), tracked("del", gone(" Hot"))), t(" Wax melts."), dim);
  expect(placesOf(both)).toEqual(["FN 1 ATL: Lamps glow.", "FN 2 ATL: Wax"]);
  // All the old words of the sentence were replaced.
  const replaced = p(t("Lamps glow."), fn(1), add(t(" Wax")), on(1, tracked("del", gone(" Oil"))), t("."), dim);
  expect(placesOf(replaced)).toEqual(["FN 2 ATL: Wax"]);
});

test("a comment on a word that was deleted after its text was moved is in the entry that has that text", () => {
  const oil = (first: string) => p(move("moveTo", "a", first, t("Oil burns hot."), fn(3)));
  const away = p(move("moveFrom", "a", on(1, t("Old ")), t("Oil burns hot."), fn(1))) + p(t("Lamps glow."), fn(2));
  const wax = t("Wax melts.") + fn(4);
  const cut = tracked("del", gone("Old "));
  expect(placesOf(away + oil(cut))).toEqual(["FN 2 ATL: Oil"]);
  expect(placesOf(away + oil(on(2, cut)), cite(1, 2))).toEqual(["FN 2 ATL: Oil"]);
  // Between other sentences.
  const between = away + p(wax, t(" "), move("moveTo", "a", on(2, cut), t("Oil burns hot."), fn(3)));
  expect(placesOf(between, cite(1, 2))).toEqual(["FN 3 ATL: Oil"]);
  // Added, and then moved.
  const added = p(add(move("moveFrom", "a", on(1, t("Old ")), t("Oil burns hot."), fn(1)))) + p(t("Lamps glow."), fn(2)) + p(wax, t(" "), move("moveTo", "a", cut, t("Oil burns hot."), fn(3)));
  expect(placesOf(added)).toEqual(["FN 3 ATL: Oil"]);
  // Two moves, of which one or both are deleted in their new places.
  const two = (one: string, other: string) =>
    p(commentStart(1), move("moveFrom", "a", t("Oil burns."), fn(1))) + p(move("moveFrom", "bb", t("Wax melts."), fn(2)), commentEnd(1)) + p(move("moveTo", "a", one, fn(3))) + p(t("Dim."), fn(5)) + p(move("moveTo", "bb", other, fn(4)));
  const notes = { 1: "One.", 2: "Two.", 3: "One.", 4: "Two.", 5: "Five." };
  const entries = (body: string) => placesOf(body, undefined, notes).map((place) => place.split(" ATL")[0]);
  expect(entries(two(t("Oil burns."), tracked("del", gone("Wax melts."))))).toEqual(["FN 1", "FN 3"]);
  expect(entries(two(tracked("del", gone("Oil burns.")), tracked("del", gone("Wax melts."))))).toEqual(["FN 1", "FN 3"]);
});

test("a comment in the old place of a move, on a part of what was deleted in the new place, is in the entry that has the rest", () => {
  const notes = { 1: "One.", 2: "Two.", 3: "Three.", 4: "Four.", 5: "One." };
  const stays = p(t("Lamps glow."), fn(3)) + p(t("Oil dims."), fn(4), move("moveTo", "a", t(" Hot "), tracked("del", gone("wax slowly often ")), t("melts away."), fn(5)));
  const draftOf = (...sentence: string[]) => p(move("moveFrom", "a", ...sentence, fn(1)), t(" Wicks smoke."), fn(2)) + stays;
  const cases: [name: string, body: string, place: string][] = [
    ["first", draftOf(t(" Hot "), on(1, t("wax")), t(" slowly often melts away.")), "FN 4 ATL: melts"],
    ["in the middle", draftOf(t(" Hot wax "), on(1, t("slowly")), t(" often melts away.")), "FN 4 ATL: melts"],
    ["last", draftOf(t(" Hot wax slowly "), on(1, t("often")), t(" melts away.")), "FN 4 ATL: melts"],
    ["ends inside", draftOf(t(" "), on(1, t("Hot wax")), t(" slowly often melts away.")), "FN 4 ATL: Hot"],
    ["starts inside", draftOf(t(" Hot wax "), on(1, t("slowly often melts")), t(" away.")), "FN 4 ATL: melts"],
  ];
  for (const [name, body, place] of cases) expect([name, ...placesOf(body, undefined, notes)]).toEqual([name, place]);
  // One deleted run can have the ends of two sentences, and the comment is on one of them.
  const across = (...old: string[]) =>
    p(move("moveFrom", "a", ...old, fn(1)), t(" Wicks smoke."), fn(2)) + p(t("Lamps glow."), fn(3)) + p(move("moveTo", "a", t("Oil dims"), tracked("del", gone(" now. Hot")), t(" wax melts."), fn(5)));
  expect(placesOf(across(t("Oil dims now. "), on(1, t("Hot")), t(" wax melts.")), undefined, notes)).toEqual(["FN 3 ATL: wax"]);
});

test("a comment on a deleted sentence that two marks shared isn't in the entry of the footnote before them", () => {
  const body = p(t("Oil dims."), fn(1), on(1, tracked("del", gone(" Lamps glow."))), fn(2), add(t(" Wax melts.")), fn(3));
  expect(placesOf(body)).toEqual(["FN 2 ATL: Oil dims."]);
});

test("in random drafts with added and moved sentences, a comment is in exactly the entries whose sentences it touches", () => {
  let seed = 12;
  const random = (below: number) => (seed = (seed * 48271) % 2147483647) % below;
  const people = ["Editor A", "Editor B", "Editor C"];
  const by = (xml: string) => xml.replace(/w:author="[^"]*"/, () => `w:author="${people[random(3)]}"`);
  for (let round = 0; round < 200; round++) {
    const made = Array.from({ length: 2 + random(4) }, (_, i) => ({
      kind: ["old", "added", "moved"][random(3)]!,
      hasNote: i === 0 || random(4) > 0,
      startsParagraph: random(3) === 0,
      // An old sentence can have words that someone added.
      words: Array.from({ length: 2 + random(4) }, (_, j) => ({ isAdded: random(4) === 0, text: `Word${"abcdef"[i]}${"abcdef"[j]}`, isCut: random(3) === 0 })),
    }));
    // If all the words of an old sentence were added, its mark was on the sentence before, so that one's comments could rightly be in its entry too.
    for (const { words } of made) if (words.every(({ isAdded }) => isAdded)) words[0]!.isAdded = false;
    const isGone = made.map(({ words }) => words.every(({ isCut }) => isCut));
    const all = made.flatMap(({ words }, i) => words.map((_, j) => ({ i, j })));
    const from = random(all.length);
    const to = Math.min(all.length - 1, from + (random(2) ? 0 : random(5)));
    const isAt = (one: { i: number; j: number }, i: number, j: number) => one.i === i && one.j === j;
    // Word leaves a comment only in the old place of moved words if someone made it there later.
    const isInOldPlace = all[from]!.i === all[to]!.i && made[all[from]!.i]!.kind === "moved" && random(2) === 0;
    let [body, paragraph, away] = ["", "", ""];
    made.forEach(({ kind, hasNote, startsParagraph, words }, i) => {
      if (startsParagraph && paragraph) [body, paragraph] = [body + p(paragraph), ""];
      const wrap = (xml: string) => (kind === "old" ? xml : by(tracked(kind === "added" ? "ins" : "moveTo", xml)));
      const textAt = (j: number) => (j ? " " : "") + words[j]!.text;
      const starts = (j: number) => (isAt(all[from]!, i, j) ? commentStart(1) : "");
      const ends = (j: number) => (isAt(all[to]!, i, j) ? commentEnd(1) : "");
      let [text, run] = ["", ""];
      words.forEach(({ isCut, isAdded }, j) => {
        run += textAt(j);
        const next = words[j + 1];
        // Words with the same changes can be stored together, unless a comment starts or ends between them.
        const isTogether = next && next.isCut === isCut && (kind !== "old" || next.isAdded === isAdded) && (isInOldPlace || !(starts(j + 1) || ends(j))) && random(2) === 0;
        if (isTogether) return;
        const xml = isCut ? by(tracked("del", gone(run))) : t(run);
        text += (kind === "old" && isAdded ? by(add(xml)) : wrap(xml)) + (isInOldPlace ? "" : ends(j)) + (next && !isInOldPlace ? starts(j + 1) : "");
        run = "";
      });
      const ending = wrap(isGone[i] ? tracked("del", gone(".")) : t("."));
      const place = (tag: "moveFrom" | "moveTo", xml: string) => {
        const edge = (end: string, more = "") => `<w:${tag}Range${end} w:id="${(tag === "moveTo" ? 800 : 700) + i}"${more}/>`;
        return edge("Start", ` w:author="Editor A" w:date="2026-01-01T00:00:00Z" w:name="move${i}"`) + xml + edge("End");
      };
      const sentence = (isInOldPlace ? "" : starts(0)) + text + ending + (hasNote ? wrap(fn(i + 1)) : "");
      paragraph += (paragraph ? wrap(t(" ")) : "") + (kind === "moved" ? place("moveTo", sentence) : sentence);
      if (kind !== "moved") return;
      const old = isInOldPlace ? words.map((_, j) => starts(j) + t(textAt(j)) + ends(j)).join("") + t(".") : t(`${words.map((one) => one.text).join(" ")}.`);
      away += p(place("moveFrom", tracked("moveFrom", old, ...(hasNote ? [fn(i + 11)] : []))));
    });
    body += p(paragraph) + away;
    const notes = Object.fromEntries(made.flatMap((_, i) => [[i + 1, `Note ${i}.`], [i + 11, `Note ${i}.`]]));
    const touched = new Set(all.slice(from, to + 1).map(({ i }) => i));
    const numbers = made.flatMap(({ hasNote }, i) => (hasNote ? [i] : []));
    // A mark whose own sentence is all gone is on the one before it now, or else on the one after it, so its entry has that one's comments too.
    const paragraphOf = (i: number) => made.slice(1, i + 1).filter(({ startsParagraph }) => startsParagraph).length;
    const left = made.flatMap((_, i) => (isGone[i] ? [] : [i]));
    const shownBy = (i: number) => {
      const near = left.filter((one) => paragraphOf(one) === paragraphOf(i));
      return near.filter((one) => one <= i).at(-1) ?? near[0] ?? i;
    };
    const expected = numbers.flatMap((i, n) => (touched.has(i) || touched.has(shownBy(i)) ? [`FN ${n + 1}`] : []));
    const { shown, others } = make(draftWith(body, notes));
    const entries = shown.filter(({ entry, text }) => entry.startsWith("FN") && text[0] === "Comment 1").map(({ entry }) => entry);
    expect({ round, body, entries, others: others.length }).toEqual({ round, body, entries: expected, others: expected.length ? 0 : 1 });
  }
});

test("words moved into other moved words don't make a second comment", () => {
  for (const [name, inner] of [["a", "bb"], ["", ""]] as const) {
    const moved = (tag: "moveFrom" | "moveTo", id: string, ...xml: string[]) => (id ? move(tag, id, ...xml) : tracked(tag, ...xml));
    const body =
      p(moved("moveFrom", name, on(1, t("Oil burns "))), t("Lamps glow."), fn(1)) +
      p(t("The "), commentStart(2), moved("moveTo", name, t("Oil ")), moved("moveTo", inner, t("often ")), moved("moveTo", name, t("burns ")), commentEnd(2), t("here."), fn(2)) +
      p(moved("moveFrom", inner, t("often ")), t("Wax melts."), fn(3));
    const { shown } = make(draftWith(body, undefined, cite(1, 2)));
    if (name) expect(brief(shown).filter(([, text]) => text === "Cite?")).toEqual([["FN 2 ATL: Oil often burns", "Cite?"]]);
    else expect(brief(shown)).toContainEqual(["FN 2 ATL: Oil often burns", "Cite?"]);
  }
});

test("the note tells moves apart, puts parts together that are in one ATL again, and has what was added since", () => {
  const unnamed =
    p(on(1, tracked("moveFrom", t("often ")), t("Lamps glow "), tracked("moveTo", t("well "))), t("here."), fn(1)) + p(t("Oil "), tracked("moveTo", t("often ")), t("burns "), tracked("moveFrom", t("well ")), t("too."), fn(2));
  expect(brief(make(draftWith(unnamed)).shown)[1]).toEqual([
    "FN 1 ATL: Lamps glow well",
    'In the article, this comment was on "~~often ~~Lamps glow ==well=="',
    'Tracked changes moved "well" from somewhere else and moved "often" somewhere else.',
  ]);
  const together = p(on(1, move("moveFrom", "a", t("Oil ")), move("moveFrom", "bb", t("burns "))), t("Lamps glow."), fn(1)) + p(move("moveTo", "bb", t("burns ")), t("in "), move("moveTo", "a", t("Oil ")), t("lasts."), fn(2));
  const { shown } = make(draftWith(together));
  expect(brief(shown)).toHaveLength(2);
  expect(brief(shown)[0]).toEqual(["FN 2 ATL: burns in Oil", "Comment 1"]);
  expect(brief(shown)[1]!.at(-1)).toBe('Tracked changes moved "Oil burns" from somewhere else.');
  const added = p(move("moveFrom", "a", on(1, t("very dark"))), t(" Lamps glow."), fn(1)) + p(t("Oil is "), move("moveTo", "a", t("very "), tracked("ins", t("truly ")), t("dark")), t("."), fn(2));
  expect(brief(make(draftWith(added)).shown)).toEqual([
    ["FN 2 ATL: very truly dark", "Comment 1"],
    ["FN 2 ATL: very truly dark", 'In the article, this comment was on "==very ==__truly __==dark=="', 'Tracked changes inserted "truly" and moved "very" and "dark" from somewhere else.'],
  ]);
});

test("the note quotes a deleted row as the article shows it", () => {
  const row = (...cells: string[]) =>
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr>${tracked("del")}</w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${cells.join("")}</w:tc></w:tr></w:tbl>`;
  const note = (...cells: string[]) => brief(make(draftWith(row(...cells) + p(t("Bright"), commentEnd(1), t(" lamps glow."), fn(1)))).shown)[1]![1];
  expect(note(p(commentStart(1), t("A")), p('<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>', t("B")))).toBe('In the article, this comment was on "~~A~~ ~~B~~ Bright"');
  expect(note(p(commentStart(1), '<w:r><w:t>well</w:t><w:noBreakHyphen/><w:t>lit</w:t><w:cr/><w:t>x</w:t></w:r>'))).toBe('In the article, this comment was on "~~well\u2011lit x~~ Bright"');
});

test("a comment stays on the words that weren't moved, and follows words that were changed after the move", () => {
  const body =
    p(t("Lamps "), on(1, t("glow"), move("moveFrom", "a", t(" at night"))), t("."), fn(1), move("moveFrom", "bb", t(" It is "), on(2, t("very")), t(" dark."))) +
    p(t("Oil burns"), move("moveTo", "a", t(" at night")), t(". It is"), move("moveTo", "bb", tracked("del", gone(" It is ")), t("very"), tracked("ins", t(" nearly")), t(" dark.")), fn(2));
  const { shown } = make(draftWith(body));
  expect(brief(shown)).toEqual([
    ["FN 1 ATL: glow", "Comment 1"],
    ["FN 1 ATL: glow", 'In the article, this comment was on "glow~~ at night~~"', 'Tracked changes moved "at night" somewhere else.'],
    ["FN 2 ATL: very", "Comment 2"],
    ["FN 2 ATL: very", 'In the article, this comment was on "==very=="', 'Tracked changes moved "very" from somewhere else.'],
  ]);
});

test("words that were cut and pasted keep one comment, even if they weren't stored as a move", () => {
  const body = p(t("Lamps "), on(1, tracked("del", gone("often"))), t(" glow."), fn(1)) + p(t("Oil burns "), on(2, tracked("ins", t("often"))), t("."), fn(2));
  const same = make(draftWith(body, undefined, [comment(1, "Cite?"), comment(2, "Cite?", { resolved: true })])).shown;
  expect(brief(same)).toEqual([["FN 2 ATL: often", "Cite?"], ["FN 2 ATL: often", 'In the article, this comment was on "__often__"', 'Tracked changes inserted "often".']]);
  // The new copy is the one that is left once the changes are accepted.
  expect(same.map(({ resolved }) => resolved)).toEqual([true, true]);
  expect(brief(make(draftWith(body)).shown).map(([, text]) => text)).toEqual(["Comment 1", expect.any(String), "Comment 2", expect.any(String)]);
});

const deletedRow = (...content: string[]) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr>${tracked("del")}</w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(...content)}</w:tc></w:tr></w:tbl>`;

test("a commented range that starts or ends in a deleted row is on the words that are left", () => {
  const { shown, others } = make(
    draftWith(
      deletedRow(commentStart(1), t("Old row")) + p(t("Bright lamps"), commentEnd(1), t(" glow "), commentStart(2), t("at night."), fn(1)) + deletedRow(t("Dim"), commentEnd(2)) + p(t("Oil."), fn(2)) + deletedRow(on(3, t("Gone"))),
    ),
  );
  expect(brief(shown).slice(0, 4)).toEqual([
    ["FN 1 ATL: Bright lamps", "Comment 1"],
    ["FN 1 ATL: Bright lamps", 'In the article, this comment was on "~~Old row~~ Bright lamps"', 'Tracked changes deleted "Old row".'],
    ["FN 1 ATL: at night.", "Comment 2"],
    ["FN 1 ATL: at night.", 'In the article, this comment was on "at night. ~~Dim~~"', 'Tracked changes deleted "Dim".'],
  ]);
  expect(others).toEqual(["Deleted in the article: “Gone”"]);
});

test("a comment on something the sub doc doesn't show is on the whole ATL or BTL", () => {
  const hidden = "<w:r><w:rPr><w:vanish/></w:rPr><w:t>check this</w:t></w:r>";
  const endnote = '<w:r><w:endnoteReference w:id="1"/></w:r>';
  const floating = '<w:r><w:drawing><wp:anchor/></w:drawing></w:r>';
  for (const unshown of [hidden, endnote, floating, customFn(9)]) {
    const { shown, others } = make(draftWith(p(t("Oil."), fn(2), t(" Lamps "), on(1, unshown), t("glow."), fn(1), t(" Uncited."), on(2, unshown))));
    expect(brief(shown)[0]).toEqual(["FN 2 ATL: Lamps glow.", "Comment 1"]);
    // The sub doc has no hidden text, so the section doesn't quote it either.
    const line = `${unshown === hidden ? "On hidden text." : "Not on any words."} The nearest sentence is “Uncited.”`;
    expect(others).toEqual([[hidden, endnote, floating].includes(unshown) ? line : "Footnote with its own mark: “Doe is a lamplighter.”"]);
  }
  expect(brief(make(draftWith(p(t("Oil."), fn(1)), { 1: p(NOTE, t(" See "), on(1, hidden), t("Lamp 9.")) })).shown)).toEqual([["FN 1 BTL: See Lamp 9.", "Comment 1"], ["FN 1 BTL: See Lamp 9.", NO_WORDS]]);
});

test("symbols in a comment are kept", () => {
  const draft = editParts(draftWith(p(on(1, t("Lamps.")), fn(1))), {
    "word/comments.xml": (xml) =>
      xml.replace("<w:comments ", '<w:comments xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" ').replace(
        /<w:t [^>]*>Comment 1<\/w:t><\/w:r>/,
        '<w:t>Ask </w:t></w:r><w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r><w:r><mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F642"/></mc:Choice><mc:Fallback><w:t>?</w:t></mc:Fallback></mc:AlternateContent></w:r><w:r><w:t> Ana</w:t></w:r>',
      ),
  });
  const { subDoc, shown } = make(draft);
  expect(shown[0]!.text).toEqual(["Ask \u{1F642} Ana"]);
  expect(strFromU8(unzipSync(subDoc)["word/comments.xml"]!)).toContain('Ask </w:t></w:r><w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>');
});

test("three rounds have each comment once, and an answer from the sub doc is kept", () => {
  const draft = draftWith(p(t("Lamps "), on(1, tracked("del", gone("almost ")), t("always")), t(" glow."), fn(1)) + p(t("Oil burns."), fn(2)), { 1: "See Lamp v. Oil, 12 U.S. 34 (1804); Wick v. Glass, 13 U.S. 5 (1805).", 2: "Two." });
  const one = createSubDoc({ draft });
  const typed = editEntries(one.subDoc, (xml) => xml.replace(/(Notes<\/w:t><\/w:r><w:r><w:t xml:space="preserve"> {2})/, "$1My note."));
  const two = createSubDoc({ draft, previousSubDoc: typed });
  const three = createSubDoc({ draft, previousSubDoc: two.subDoc });
  expect(readShownComments(one.subDoc)).toHaveLength(2);
  for (const { subDoc, warnings } of [two, three]) {
    expect(readShownComments(subDoc)).toEqual(readShownComments(one.subDoc));
    expect(warnings.join()).not.toContain("comment");
    const everything = strFromU8(unzipSync(subDoc)["word/document.xml"]!);
    expect(everything.split("My note.")).toHaveLength(2);
    expect(everything).not.toContain("almost");
  }
  // Someone answers the article comment in the sub doc.
  const reply = '<w:comment w:id="99" w:author="Ana"><w:p w14:paraId="40000001"><w:r><w:t>Done.</w:t></w:r></w:p></w:comment>';
  const answered = editPart(editBody(two.subDoc, (xml) => xml.replace(/<w:commentRangeEnd /, '<w:r><w:commentReference w:id="99"/></w:r>$&')), "word/comments.xml", (xml) => xml.replace("</w:comments>", `${reply}$&`));
  expect(createSubDoc({ draft, previousSubDoc: answered }).warnings.join()).not.toContain("comment");
  // Without the parts that Word keeps replies in, it is a comment of its own.
  const kept = readShownComments(createSubDoc({ draft, previousSubDoc: answered }).subDoc).filter(({ author }) => author === "Ana");
  expect(brief(kept)).toEqual([["FN 1 ATL: Lamps always glow.", "Done."]]);
});

test("when a BTL changed, its comments are on the new text only, and none is in the rows for the old one", () => {
  const draftOf = (title: string, wicks: string) => draftWith(p(t("Lamps "), on(1, t("glow.")), fn(1)), { 1: p(NOTE, t(` See Doe, ${title} 5 (1803); `), on(2, t(wicks)), t(" (1804).")) });
  const one = createSubDoc({ draft: draftOf("Oils", "Roe, Wicks 6") });
  const typed = editEntries(one.subDoc, (xml) => xml.replace(/(Notes<\/w:t><\/w:r><w:r><w:t xml:space="preserve"> {2})/, "$1My note."));
  let subDoc = createSubDoc({ draft: draftOf("Old Oils", "Roe, Wicks 66"), previousSubDoc: typed }).subDoc;
  for (let round = 2; round < 4; round++) {
    expect(brief(readShownComments(subDoc))).toEqual([
      ["FN 1 ATL: glow.", "Comment 1"],
      ["FN 1 BTL: Roe, Wicks 66", "Comment 2"],
    ]);
    const words = strFromU8(unzipSync(subDoc)["word/document.xml"]!);
    expect(words).toContain("Old BTL part");
    expect(words).toContain("My note.");
    const next = createSubDoc({ draft: draftOf("Old Oils", "Roe, Wicks 66"), previousSubDoc: subDoc });
    expect(next.warnings.join()).not.toContain("comment");
    subDoc = next.subDoc;
  }
});

test("rows for an old BTL get no comments, and the section at the end is made again beside them", () => {
  const draftOf = (oils: string) =>
    draftWith(
      p(t("Lamps "), on(1, t("glow"), fn(1), t(" at")), t(" night"), fn(2), t(" in "), on(2, t("town")), t(".")) + p(on(3, t("Nobody cites this."))) + p(t("Dim."), tracked("del", on(4, fn(3)))),
      { 1: p(NOTE, t(" See Doe, Oils 5 (1803); "), on(5, t(oils)), t(" (1804).")), 2: "Two.", 3: "Three." },
    );
  const one = createSubDoc({ draft: draftOf("Roe, Wicks 6") });
  const typed = editEntries(one.subDoc, (xml) => xml.replace(/(Notes<\/w:t><\/w:r><w:r><w:t xml:space="preserve"> {2})/g, "$1My note."));
  const lines = ["“Nobody cites this.”", "Deleted footnote: “Three.”"];
  expect(readLinesUnder(one.subDoc, OTHERS).slice(1)).toEqual(lines);
  let previousSubDoc = typed;
  for (let round = 2; round < 5; round++) {
    const { subDoc, warnings } = createSubDoc({ draft: draftOf("Roe, Wicks 66"), previousSubDoc });
    expect(strFromU8(unzipSync(subDoc)["word/document.xml"]!)).toContain("Old BTL part");
    expect(brief(readShownComments(subDoc)).sort()).toEqual([
      ["FN 1 BTL: Roe, Wicks 66", "Comment 5"],
      ["FN 1 Full sentence: glow at", "Comment 1"],
      ["FN 1 Full sentence: town", "Comment 2"],
      ["FN 2 Full sentence: glow at", "Comment 1"],
      ["FN 2 Full sentence: town", "Comment 2"],
      ["Other: Nobody cites this.", "Comment 3"],
      ["Other: Three.", "Comment 4"],
    ]);
    expect(readLinesUnder(subDoc, OTHERS).slice(1)).toEqual(lines);
    expect(readLinesUnder(subDoc, "Unplaced")).toEqual([]);
    expect(warnings.join()).not.toContain("Sub doc comments");
    previousSubDoc = subDoc;
  }
});

test("a comment on a footnote's mark is on its whole ATL, in the entry of each footnote that shares it", () => {
  const { shown, warnings } = make(draftWith(p(t("Lamps glow."), on(1, fn(1)), fn(2)) + p(on(2, fn(3)), t("Oil."))));
  expect(brief(shown)).toEqual([
    ["FN 1 ATL: Lamps glow.", "Comment 1"],
    ["FN 3 ATL: (This footnote comes before all the text in its paragraph.)", "Comment 2"],
  ]);
  expect(warnings).toEqual([]);
  const shared = make(draftWith(p(on(1, t("Lamps")), t(" glow."), fn(1), fn(2))));
  expect(brief(shared.shown)).toEqual([["FN 1 ATL: Lamps", "Comment 1"], ["FN 2 ATL: Lamps", "Comment 1"]]);
  expect(readSubDoc(shared.subDoc).record.comments!.map(({ articleIds }) => articleIds)).toEqual([["10000001"], ["10000001"]]);
});

test("the tool's note is a comment of its own, without a date, and is resolved with the article comment", () => {
  const { subDoc, shown } = make(draftWith(p(on(1, tracked("del", gone("Dim ")), t("lamps")), t(" glow."), fn(1)), undefined, [comment(1, "Why?", { resolved: true })]));
  expect(shown[0]).toMatchObject({ author: "Editor A", text: ["Why?"], date: "2026-01-05T10:00:00Z", resolved: true, durableId: "10000001" });
  expect(shown[1]).toMatchObject({ author: "sub-doc-tool", date: null, resolved: true });
  expect(shown[1]!.replyTo).toBeUndefined();
  const place = { footnoteId: "f1", field: "ATL", start: 0, words: "lamps" };
  expect(readSubDoc(subDoc).record.comments).toEqual([
    { id: "10000001", from: "article", articleIds: ["10000001"], number: 1, author: "Editor A", date: "2026-01-05T10:00:00Z", text: "Why?", links: [], place },
    { id: shown[1]!.durableId, from: "tool", about: "10000001", author: "sub-doc-tool", text: shown[1]!.text.join("\n").replaceAll("~~", ""), links: [], place },
  ]);
});

test("a comment on another part of the sentence is in the full sentence field, or on the whole ATL if that isn't shown", () => {
  const draft = draftWith(p(t("Lamps glow"), fn(1), t(" at "), on(2, t("night")), fn(2), t(" in "), on(1, t("town")), t(".")) + p(t("Oil burns."), fn(3)));
  expect(brief(make(draft).shown)).toEqual([
    ["FN 1 Full sentence: night", "Comment 2"],
    ["FN 1 Full sentence: town", "Comment 1"],
    ["FN 2 ATL: night", "Comment 2"],
    ["FN 2 Full sentence: town", "Comment 1"],
  ]);
  const { subDoc } = createSubDoc({ draft, showFullSentence: false });
  const note = (words: string) => [`In the article, this comment was on "${words}"`, REST];
  const without = brief(readShownComments(subDoc));
  expect(without).toHaveLength(7);
  expect(without).toEqual(
    expect.arrayContaining([
      ["FN 1 ATL: Lamps glow", "Comment 1"],
      ["FN 1 ATL: Lamps glow", ...note("town")],
      ["FN 1 ATL: Lamps glow", "Comment 2"],
      ["FN 1 ATL: Lamps glow", ...note("night")],
      ["FN 2 ATL: night", "Comment 2"],
      ["FN 2 ATL: at night", "Comment 1"],
      ["FN 2 ATL: at night", ...note("town")],
    ]),
  );
});

test("a comment covering several footnotes is in each of their entries", () => {
  const inOne = draftWith(p(t("Lamps "), on(1, t("glow"), fn(1), t(" at")), t(" night."), fn(2)));
  expect(brief(make(inOne).shown)).toEqual([["FN 1 Full sentence: glow at", "Comment 1"], ["FN 2 Full sentence: glow at", "Comment 1"]]);
  const without = brief(readShownComments(createSubDoc({ draft: inOne, showFullSentence: false }).subDoc));
  expect(without.map(([place]) => place)).toEqual(["FN 1 ATL: glow", "FN 1 ATL: glow", "FN 2 ATL: at", "FN 2 ATL: at"]);
  // Over sentences and paragraphs, with one that has no footnote.
  const { shown, others } = make(draftWith(p(t("Lamps "), on(1, t("glow."), fn(1), t(" Nobody cites this. Oil burns."), fn(2)).replace(commentEnd(1), "")) + p(t("Wax"), commentEnd(1), t(" melts."), fn(3))));
  const wider = ['In the article, this comment was on "glow. Nobody cites this. Oil burns. Wax"', REST];
  expect(brief(shown)).toEqual(["FN 1 ATL: glow.", "FN 2 ATL: Oil burns.", "FN 3 ATL: Wax"].flatMap((place) => [[place, "Comment 1"], [place, ...wider]]));
  expect(others).toEqual([]);
  // One of the footnotes only has its mark in it.
  expect(brief(make(draftWith(p(t("Lamps glow."), on(1, fn(1), t(" Oil")), t(" burns."), fn(2)))).shown)).toEqual([
    ["FN 1 ATL: Lamps glow.", "Comment 1"],
    ["FN 1 ATL: Lamps glow.", 'In the article, this comment was on "Oil"', REST],
    ["FN 2 ATL: Oil", "Comment 1"],
  ]);
  expect(brief(make(draftWith(p(t("Lamps."), on(1, fn(1), fn(2)), t(" Oil."), fn(3)))).shown)).toEqual([["FN 1 ATL: Lamps.", "Comment 1"], ["FN 2 ATL: Lamps.", "Comment 1"]]);
  // Other programs can put one in the footnotes.
  const btls = { 1: p(NOTE, t(" See "), commentStart(1), t("Lamp 9.")), 2: p(NOTE, t(" See Oil"), commentEnd(1), t(" 5.")) };
  expect(brief(make(draftWith(p(t("Lamps."), fn(1)) + p(t("Oil."), fn(2)), btls)).shown).filter(([, text]) => text === "Comment 1")).toEqual([["FN 1 BTL: Lamp 9.", "Comment 1"], ["FN 2 BTL: See Oil", "Comment 1"]]);
});

test("a comment on a mark and on words that were deleted or moved is in that footnote's entry too", () => {
  const places = (body: string, comments?: CommentToWrite[]) => {
    const { shown, others } = make(draftWith(body, undefined, comments));
    expect(others).toEqual([]);
    return brief(shown).filter(([, text]) => !text!.startsWith("In the article")).map(([place]) => place);
  };
  const onMark = (...words: string[]) => t("Lamps glow.") + on(1, fn(1), ...words);
  expect(places(p(onMark(tracked("del", gone(" Oil burns hot."))), t(" Wax melts."), fn(2)))).toEqual(["FN 1 ATL: Lamps glow."]);
  expect(places(p(onMark(tracked("del", gone(" Very"))), t(" Hot wax melts."), fn(2)))).toEqual(["FN 1 ATL: Lamps glow.", "FN 2 ATL: Hot"]);
  const oil = move("moveTo", "a", t("Oil burns hot."));
  for (const there of [oil, on(2, oil)]) {
    const body = p(onMark(move("moveFrom", "a", t(" Oil burns hot."))), t(" Wax melts."), fn(2)) + p(t("Wicks last. "), there, fn(3));
    expect(places(body, cite(1, there === oil ? 1 : 2))).toEqual(["FN 1 ATL: Lamps glow.", "FN 3 ATL: Oil burns hot."]);
  }
});

test("a note doesn't say that words were moved to an entry that they aren't in", () => {
  const body = p(t("Lamps glow."), on(1, fn(1), move("moveFrom", "a", t(" Oil burns hot."))), t(" Wax melts."), fn(2)) + p(t("Wicks last. "), on(2, move("moveTo", "a", t("Oil burns hot."))), fn(3));
  const moved = ['In the article, this comment was on "==Oil burns hot.=="', 'Tracked changes moved "Oil burns hot." from somewhere else.'];
  expect(brief(make(draftWith(body, undefined, cite(1, 2))).shown)).toEqual([
    ["FN 1 ATL: Lamps glow.", "Cite?"],
    ["FN 1 ATL: Lamps glow.", ...moved, REST],
    ["FN 3 ATL: Oil burns hot.", "Cite?"],
    ["FN 3 ATL: Oil burns hot.", ...moved],
  ]);
});

test("a comment whose words were moved apart within one sentence isn't on the words between them", () => {
  const body =
    p(on(1, move("moveFrom", "a", t("Oil ")), move("moveFrom", "bb", t("burns"))), t(" Lamps glow."), fn(1)) +
    p(move("moveTo", "a", t("Oil ")), t("lasts and wax"), fn(2), t(" while much "), move("moveTo", "bb", t("burns")), t(" bright"), fn(3), t("."));
  expect(brief(make(draftWith(body)).shown).filter(([, text]) => text === "Comment 1")).toEqual([["FN 2 ATL: Oil", "Comment 1"], ["FN 3 ATL: burns", "Comment 1"]]);
});

test("a note says what a comment was on if its entry shows only some of it, or something else", () => {
  const notes = (body: string, showFullSentence: boolean) => {
    const shown = readShownComments(createSubDoc({ draft: draftWith(body, { 1: "One.", 2: "Two.", 3: "Three.", 4: "Four.", 9: "Doe." }, [comment(1, "Comment 1")]), showFullSentence }).subDoc);
    return shown.filter(({ author }) => author === "sub-doc-tool").map(({ entry, text }) => `${entry}: ${text.join(" ")}`);
  };
  const says = (entry: string, words: string) => `${entry}: In the article, this comment was on "${words}" ${REST}`;
  const wide = p(t("Lamps glow"), fn(1), t(" at "), commentStart(1), t("night."), fn(2)) + p(t("Oil burns in"), commentEnd(1), t(" town"), fn(3), t(" all day."), fn(4));
  for (const isOn of [true, false]) expect(notes(wide, isOn)).toEqual(["FN 1", "FN 2", "FN 3", "FN 4"].map((entry) => says(entry, "night. Oil burns in")));
  for (const place of [point(1), on(1, t(" "))]) {
    const body = p(t("Lamps glow"), fn(1), t(" at"), place, t(" night"), fn(2), t("."));
    expect(notes(body, true)).toEqual([]);
    expect(notes(body, false)).toEqual([`FN 1: In the article, this comment wasn't on any words that the sub doc shows. ${REST}`]);
  }
  for (const body of [p(t("Lamps glow."), on(1, fn(1), t(" Nobody cites this."))), p(t("Lamps glow."), commentStart(1), fn(1)) + p(t("Nobody cites this."), commentEnd(1))]) expect(notes(body, true)).toEqual([says("FN 1", "Nobody cites this.")]);
  const long = notes(p(t("Lamps glow."), on(1, fn(1), t(` ${"Nobody cites this. ".repeat(40)}`))), true)[0]!;
  expect(long.length).toBeLessThan(500);
  expect(long).toContain(" … ");
});

test("the note goes by where the commented words are, because an article repeats words", () => {
  const notes = (body: string, showFullSentence: boolean) =>
    brief(readShownComments(createSubDoc({ draft: draftWith(body), showFullSentence }).subDoc).filter(({ author }) => author === "sub-doc-tool"));
  const was = (words: string) => `In the article, this comment was on "${words}"`;
  const oil = t("Lamps burn oil,") + fn(1) + t(" wax,") + fn(2) + t(" and more ");
  const cases: [body: string, withoutSentence: string[][], withSentence: string[][]][] = [
    [p(oil, on(1, t("wax")), t(".")), [["FN 1 ATL: Lamps burn oil,", was("wax"), REST], ["FN 2 ATL: wax,", was("wax"), REST]], []],
    [p(t("Oil,"), fn(1), t(" wax and "), on(1, t("Oil")), t(" burn."), fn(2)), [["FN 1 ATL: Oil,", was("Oil"), REST]], []],
    // The words are also inside a longer ATL, or only have the same letters.
    [p(t("Lamps burn oil and wax,"), fn(1), t(" and more "), on(1, t("wax")), t("."), fn(2)), [["FN 1 ATL: Lamps burn oil and wax,", was("wax"), REST]], []],
    [p(t("now here,"), fn(1), t(" "), on(1, t("nowhere")), t(" else."), fn(2)), [["FN 1 ATL: now here,", was("nowhere"), REST]], []],
    // The mark's own entry has the same words, but not the ones in the comment.
    ...[p(t("Lamps glow."), on(1, fn(1), t(" Lamps glow."))), p(t("Lamps glow."), commentStart(1), fn(1)) + p(t("Lamps glow."), commentEnd(1)), p(t("Lamps glow."), on(1, fn(1), t(" Lamps glow."), fn(2)))].map(
      (body): [string, string[][], string[][]] => [body, [["FN 1 ATL: Lamps glow.", was("Lamps glow."), REST]], [["FN 1 ATL: Lamps glow.", was("Lamps glow."), REST]]],
    ),
    // What tracked changes did doesn't say where it was.
    [
      p(oil, on(1, tracked("del", gone("fine ")), t("wax")), t(".")),
      ["FN 1 ATL: Lamps burn oil,", "FN 2 ATL: wax,"].map((place) => [place, was("~~fine ~~wax"), 'Tracked changes deleted "fine".', REST]),
      ["FN 1", "FN 2"].map((entry) => [`${entry} Full sentence: wax`, was("~~fine ~~wax"), 'Tracked changes deleted "fine".']),
    ],
    // Nothing is missing here.
    ...[p(t("Lamps "), on(1, t("glow."), fn(1))), p(t("Lamps "), on(1, t("gl"), HIDDEN, t("ow.")), fn(1)), p(on(1, "<w:r><w:t>Lamps</w:t><w:br/><w:t>glow</w:t></w:r>"), t("."), fn(1)), p(t("Lamps glow"), on(1, t(".")), fn(1))].map(
      (body): [string, string[][], string[][]] => [body, [], []],
    ),
    // Punctuation on both sides of a mark.
    [p(t("Lamps glow"), on(1, t(","), fn(1), t(" — ")), t("often."), fn(2)), ["FN 1 ATL: ,", "FN 2 ATL: —"].map((place) => [place, "In the article, this comment wasn't on any words that the sub doc shows.", REST]), []],
  ];
  for (const [body, without, withIt] of cases) expect([notes(body, false), notes(body, true)]).toEqual([without, withIt]);
});

test("a comment on something without words in another part of the sentence is on the full sentence", () => {
  for (const unshown of [HIDDEN, ENDNOTE, FLOATING, customFn(9)]) {
    const draft = draftWith(p(t("Lamps glow"), fn(1), t(" in "), on(1, unshown), t("town.")));
    expect(brief(make(draft).shown)).toEqual([["FN 1 Full sentence: Lamps glow in town.", "Comment 1"], ["FN 1 Full sentence: Lamps glow in town.", NO_WORDS]]);
    expect(brief(readShownComments(createSubDoc({ draft, showFullSentence: false }).subDoc))).toEqual([
      ["FN 1 ATL: Lamps glow", "Comment 1"],
      ["FN 1 ATL: Lamps glow", "In the article, this comment wasn't on any words that the sub doc shows.", REST],
    ]);
  }
});

test("a comment that also had deleted words of another footnote's sentence is in that entry too", () => {
  const cases: [body: string, places: string[]][] = [
    [p(t("Lamps "), on(1, t("glow."), fn(1), tracked("del", gone(" Dim"))), t(" Oil burns."), fn(2)), ["FN 1 ATL: glow.", "FN 2 ATL: Oil"]],
    [p(t("Lamps "), on(1, t("glow."), fn(1), tracked("del", gone(" Dim oil."))), tracked("ins", t(" Wax melts.")), fn(2)), ["FN 1 ATL: glow.", "FN 2 ATL: Wax"]],
    [p(t("Lamps "), commentStart(1), t("glow."), fn(1)) + p(tracked("del", gone("Dim ")), commentEnd(1), t("oil burns."), fn(2)), ["FN 1 ATL: glow.", "FN 2 ATL: oil"]],
    [p(t("Nobody "), on(1, t("cites this. "), tracked("del", gone("Old "))), t("Lamps glow."), fn(1)), ["FN 1 ATL: Lamps"]],
  ];
  for (const [body, places] of cases) {
    const { shown, others } = make(draftWith(body));
    expect(brief(shown).filter(([, text]) => text === "Comment 1").map(([place]) => place)).toEqual(places);
    expect(shown.filter(({ author }) => author === "sub-doc-tool")).toHaveLength(places.length);
    expect(others).toEqual([]);
  }
});

test("comments that aren't tied to a footnote are in a section at the end that quotes their words", () => {
  const body =
    p(t("By Doe."), on(4, customFn(9))) +
    p(on(3, t("Nobody "), tracked("del", gone("ever ")), t("cites"), t(" this.")), t(" Nor this.")) +
    p(on(5, t("First & last.")), t(" ")) +
    p(t("Lamps glow."), fn(1), t(" But "), on(7, t("why?")));
  const comments = [comment(3, "Sure?"), comment(4, "Bio?", { resolved: true }), comment(5, "Cut?"), comment(6, "Yes.", { replyTo: "10000003", author: "Editor B" }), comment(7, "Ha.")];
  const { subDoc, shown, others, warnings } = make(draftWith(body, undefined, comments));
  expect(others).toEqual(["Footnote with its own mark: “Doe is a lamplighter.”", "“Nobody cites this.”", "“First & last.”", "“why?”"]);
  expect(brief(shown)).toEqual([
    ["Other: Doe is a lamplighter.", "Bio?"],
    ["Other: Nobody cites this.", "Sure?"],
    ["Other: Nobody cites this.", "Yes."],
    ["Other: Nobody cites this.", 'In the article, this comment was on "Nobody ~~ever ~~cites this."', 'Tracked changes deleted "ever".'],
    ["Other: First & last.", "Cut?"],
    ["Other: why?", "Ha."],
  ]);
  expect(shown[2]).toMatchObject({ author: "Editor B", replyTo: "Sure?" });
  expect(shown[0]).toMatchObject({ author: "Editor A", resolved: true, durableId: "10000004" });
  expect(warnings).toContain(`5 article comments, counting replies, aren't ${TOLD} They are under “Other article comments” near the end of it.`);
  expect(readSubDoc(subDoc).record.comments!.flatMap(({ articleIds = [] }) => articleIds)).toEqual(["10000004", "10000003", "10000006", "10000005", "10000007"]);
});

test("a comment on the text of a deleted footnote is in that section, with the deleted text and without the tool's note", () => {
  const texts = [p(NOTE, on(1, t(" See Lamp 9."))), p(tracked("del", NOTE, on(1, gone(" See Lamp 9.")))), p(tracked("del", NOTE, gone(" See Lamp 9.")))];
  for (const [i, text] of texts.entries()) {
    for (const sentence of [t("Lamps glow."), tracked("del", gone("Lamps glow."))]) {
      const mark = tracked("del", i === 2 ? on(1, fn(8)) : fn(8));
      const { shown, others } = make(draftWith(p(sentence, mark) + p(t("Oil burns."), fn(2)), { 2: "Two.", 8: text }));
      expect(others).toEqual(["Deleted footnote: “See Lamp 9.”"]);
      expect(brief(shown)).toEqual([["Other: See Lamp 9.", "Comment 1"]]);
    }
  }
});

test("the section doesn't quote words that a tracked change replaced together with the new ones", () => {
  const del = (text: string) => tracked("del", gone(text));
  const added = (text: string) => tracked("ins", del(text));
  const others = (body: string, note = "Gone.") => make(draftWith(body + p(t("Oil burns."), fn(2)), { 2: "Two.", 8: note })).others;
  const cut = p(t("Lamps glow."), tracked("del", on(1, fn(8))));
  const changed = "Deleted footnote, before its tracked changes: “See Lamp 8.”";
  expect(others(cut, p(NOTE, del(" See Lamp 8"), added("9"), del(".")))).toEqual([changed]);
  expect(others(p(t("Lamps glow."), tracked("del", fn(8))), p(NOTE, on(1, del(" See Lamp 8"), added("9"), del("."))))).toEqual([changed]);
  expect(others(cut, p(NOTE, tracked("moveFrom", t(" Also")), del(" see Lamp 8"), tracked("moveTo", del(" also")), del(".")))).toEqual(["Deleted footnote, before its tracked changes: “Also see Lamp 8.”"]);
  // If the text wasn't marked as deleted with its footnote, the last text is certain.
  expect(others(cut, p(NOTE, t(" See Lamp "), del("8"), tracked("ins", t("9")), t(".")))).toEqual(["Deleted footnote: “See Lamp 9.”"]);
  // None of these words were there before the changes.
  expect(others(cut, p(NOTE, added(" See Lamp 9.")))).toEqual(["Deleted footnote, words that tracked changes had added: “See Lamp 9.”"]);
  expect(others(p(t("Lamps glow."), tracked("del", fn(8))), p(NOTE, del(" See Lamp 8"), on(1, added("9")), del(".")))).toEqual(["Deleted footnote, words that tracked changes had added: “9”"]);

  const { shown, others: body } = make(draftWith(p(on(1, del("Lamps burn 8"), added("9"), del(" hours.")), tracked("del", fn(8)), t(" Oil burns."), fn(2)), { 2: "Two.", 8: "Gone." }));
  expect(body).toEqual(["Deleted in the article: “Lamps burn 8 hours.”"]);
  expect(shown[1]!.text).toEqual(['In the article, this comment was on "~~Lamps burn 89 hours.~~"', 'Tracked changes deleted "Lamps burn 8" and "hours." and inserted and then deleted "9".']);
});

test("a comment on the sentence of a deleted footnote is in the entry that has its words now", () => {
  const cut = tracked("del", fn(8));
  const cases: [body: string, places: string[]][] = [
    [p(t("Lamps "), on(1, t("glow")), cut, t(" at night."), fn(2)), ["FN 1 ATL: glow"]],
    [p(t("Lamps glow"), fn(1), t(" at "), on(1, t("night")), cut, t(" in town.")), ["FN 1 Full sentence: night"]],
    [p(t("Lamps glow"), fn(1), t(" at"), on(1, tracked("del", gone(" dark")), cut), t(" night.")), ["FN 1 Full sentence: night", "FN 1 Full sentence: night"]],
    [p(t("Lamps "), on(1, t("glow")), t("."), cut, t(" Oil burns."), fn(2)), ["Other: glow"]],
    [p(t("Lamps "), on(1, tracked("del", gone("never "))), t("glow."), cut, t(" Oil burns."), fn(2)), ["Other: never", "Other: never"]],
  ];
  for (const [body, places] of cases) expect(brief(make(draftWith(body, { 1: "One.", 2: "Two.", 8: "Gone." })).shown).map(([place]) => place)).toEqual(places);
});

test("a comment in a text box that was moved is there once, and isn't called deleted", () => {
  const box = (...content: string[]) => `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>${p(...content)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  const mind = t("Mind the oil.");
  const moved = (old: string, now: string) => p(move("moveFrom", "a", t("Oil burns."), box(old)), t(" Lamps glow."), fn(1)) + p(move("moveTo", "a", t("Oil burns."), box(now)), fn(2));
  for (const [body, comments] of [[moved(on(1, mind), on(2, mind)), cite(1, 2)], [moved(on(1, mind), mind), cite(1, 1)]] as const) {
    const { shown, others } = make(draftWith(body, undefined, [...comments]));
    expect(others).toEqual(["Text box: “Mind the oil.”"]);
    expect(shown.filter(({ text }) => text[0] === "Cite?")).toHaveLength(1);
    expect(JSON.stringify(shown)).not.toContain("deleted");
  }
  expect(make(draftWith(p(t("Lamps glow."), tracked("del", box(on(1, mind))), fn(1)))).others).toEqual(["Text box: Deleted in the article: “Mind the oil.”"]);
});

test("the tool's notes stay short when a comment is on a long part of the article", () => {
  const many = Array.from({ length: 60 }, (_, i) => t(`Lamp number ${i} glows. `) + tracked("del", gone(`Oil number ${i} burns. `))).join("");
  const { shown } = make(draftWith(p(on(1, many, t("Wax melts."), fn(1)))));
  const [article, changes] = shown[1]!.text;
  expect(article!.length).toBeLessThan(600);
  expect(article).toContain("Lamp number 0 glows. ~~Oil number 0 burns. ~~");
  expect(article).toContain(" … ");
  expect(article!.endsWith('Wax melts."')).toBe(true);
  expect(article).toMatch(/ … (Lamp|number|\d+|glows\.|~~|Oil|burns\.)/);
  expect(changes!.length).toBeLessThan(600);
  expect(changes).toContain("others");
});

test("a comment on the marks of two deleted footnotes quotes both", () => {
  const { others } = make(draftWith(p(t("Lamps glow."), fn(1)) + p(tracked("del", gone("Dim."), on(1, fn(2), fn(3))))));
  expect(others).toEqual(["Deleted footnote: “Two.”; Deleted footnote: “Three.”"]);
});

test("a comment in a text box, on an endnote or without a place in the text isn't lost", () => {
  const drawing = (content: string) => `<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><w:txbxContent>${content}</w:txbxContent></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><w:txbxContent>${content}</w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent>`;
  const box = `<w:r>${drawing(p(t("Mind the "), on(1, t("oil"))) + p(t("lamp.")))}</w:r>`;
  const comments = [comment(1, "Box?"), comment(2, "Lost?")];
  const boxed = make(draftWith(p(t("Lamps glow."), box, fn(1)), undefined, comments));
  expect(boxed.others).toEqual(["Text box: “oil”", "The tool couldn't find what this comment is on."]);
  expect(brief(boxed.shown).map(([, text]) => text)).toEqual(["Box?", "Lost?"]);
  expect(make(draftWith(p(t("Lamps glow."), tracked("del", box), fn(1)), undefined, comments.slice(0, 1))).others).toEqual(["Text box: Deleted in the article: “oil”"]);
  // A range without an end doesn't take in the rest of the article.
  const open = make(draftWith(p(t("Lamps "), commentStart(1), t("glow."), fn(1)) + p(t("Oil burns."), fn(2)), undefined, comments.slice(0, 1)));
  expect(brief(open.shown)).toEqual([["FN 1 ATL: glow", "Box?"]]);
});

test("later rounds make the section again, and don't take it for something people added", () => {
  const body = (word: string) => p(t("Lamps glow."), fn(1)) + p(on(1, t(`Nobody ${word} this.`)), t(" "), on(2, tracked("del", gone("Gone. ")))) + p(on(3, t(`Nobody ${word} this.`)));
  const [first, second] = [draftWith(body("cites")), draftWith(body("reads"))];
  const one = createSubDoc({ draft: first }).subDoc;
  const two = createSubDoc({ draft: second, previousSubDoc: one });
  const three = createSubDoc({ draft: second, previousSubDoc: two.subDoc });
  const lines = (word: string) => [`“Nobody ${word} this.”`, "Deleted in the article: “Gone.”", `“Nobody ${word} this.”`];
  expect(readLinesUnder(one, OTHERS).slice(1)).toEqual(lines("cites"));
  for (const { subDoc, warnings } of [two, three]) {
    expect(readLinesUnder(subDoc, OTHERS).slice(1)).toEqual(lines("reads"));
    expect(readLinesUnder(subDoc, "Unplaced")).toEqual([]);
    expect(readShownComments(subDoc)).toHaveLength(4);
    expect(strFromU8(unzipSync(subDoc)["word/document.xml"]!)).not.toContain("cites");
    expect(warnings.join()).not.toMatch(/Unplaced|Sub doc comments/);
  }
  // Nothing is left of it once the draft has no such comments.
  const none = createSubDoc({ draft: draftWith(p(t("Lamps glow."), fn(1))), previousSubDoc: two.subDoc });
  expect(readLinesUnder(none.subDoc, OTHERS)).toEqual([]);
  expect(readSubDoc(none.subDoc).record.otherCommentLines).toBeUndefined();
});

test("what people add in the section is kept under Unplaced for two more rounds", () => {
  const draft = draftWith(p(t("Lamps glow."), fn(1)) + p(on(1, t("Nobody cites this."))) + p(on(2, t("Nor this."))));
  const typed = editBody(createSubDoc({ draft }).subDoc, (xml) => xml.replace("Nor this.", "$&”</w:t></w:r><w:r><w:t> Ana will ask.").replace("<w:sectPr>", `${p(t("Call Doe."))}$&`));
  const two = createSubDoc({ draft, previousSubDoc: typed });
  const three = createSubDoc({ draft, previousSubDoc: two.subDoc });
  for (const { subDoc } of [two, three]) {
    expect(readLinesUnder(subDoc, OTHERS).slice(1)).toEqual(["“Nobody cites this.”", "“Nor this.”"]);
    expect(readLinesUnder(subDoc, "Unplaced").slice(1)).toEqual([expect.stringMatching(/^“Nor this\..* Ana will ask\./), "Call Doe."]);
    expect(readShownComments(subDoc)).toHaveLength(2);
  }
  expect(two.warnings.join()).toContain("under “Unplaced”");
});

test("comments leave the text, the stored record of the article and the labels of the next round alone", () => {
  const body = (...one: string[]) => p(t("Lamps "), ...one, tracked("ins", t(" often")), tracked("del", gone(" never")), fn(1), t(" at night."));
  const plain = createSubDoc({ draft: draftWith(body(t("glow"))) });
  const { subDoc } = make(draftWith(body(on(1, t("glow")))));
  expect(readBack(subDoc)).toEqual(readBack(plain.subDoc));
  expect(readBack(subDoc)[0]!.fields).toMatchObject({ ATL: ["Lamps glow often"], "Full sentence": ["Lamps glow often at night."] });
  const { comments, ...record } = readSubDoc(subDoc).record;
  expect(comments).toHaveLength(1);
  expect({ ...record, comments: [] }).toEqual(readSubDoc(plain.subDoc).record);

  const draft = draftWith(body(on(1, t("glow"))), undefined, [comment(1, "Comment 1"), comment(2, "New reply", { replyTo: "10000001" })]);
  const next = createSubDoc({ draft, previousSubDoc: subDoc });
  expect(next.labels).toEqual({ Unchanged: 1 });
  expect(brief(readShownComments(next.subDoc)).map(([, text]) => text)).toEqual(["Comment 1", "New reply"]);
});

test("every article comment in the invented drafts is in the entries it belongs to, or in the section at the end", () => {
  const { round1, round2, key } = buildPair(invented);
  for (const [draft, { comments }] of [[round1, key.round1], [round2, key.round2]] as const) {
    const { shown } = make(draft);
    expect(comments.length).toBeGreaterThan(0);
    for (const { durableId, author, date, text, resolved, words, footnotes } of comments) {
      const found = shown.filter((one) => one.author === author && one.date === date && one.text.join() === text);
      expect(found.map(({ entry }) => entry)).toEqual(footnotes.length > 0 ? footnotes.map((number) => `FN ${number}`) : [OTHERS]);
      expect(found.some((one) => one.durableId === durableId)).toBe(true);
      for (const one of found) {
        expect(one.resolved).toBe(resolved);
        if (words) expect(one.on).toBe(words);
      }
    }
  }
});

test("every article comment is in the sub doc, wherever it was made", () => {
  const places = [
    ...EDITED.map(([, body]) => body),
    p(t("Nobody."), on(1, HIDDEN), t(" Oil."), fn(1)),
    p(t("Lamps"), fn(1), t(" "), on(1, ENDNOTE), t(" glow "), on(2, FLOATING), t("now."), on(3, customFn(9))),
    p(on(1, t("Lamps")), fn(1), on(2, t(" ")), t("glow"), on(3, t(",")), t(" now")) + deletedRow(on(4, t("Gone"))) + p(on(5)),
    p(t("Lamps."), fn(1), tracked("moveFrom", on(1, t(" Oil.")))) + p(point(2)) + p(tracked("moveTo", t("Oil."))),
  ];
  for (const body of places) {
    for (const showFullSentence of [true, false]) {
      const written = [...body.matchAll(/commentReference w:id="(\d+)"/g)].map(([, id]) => `Comment ${id}`);
      const { subDoc } = createSubDoc({ draft: draftWith(body), showFullSentence });
      const shown = readShownComments(subDoc).filter(({ author }) => author !== "sub-doc-tool");
      expect(new Set(shown.map(({ text }) => text.join()))).toEqual(new Set(written));
      // Never twice in one entry.
      expect(new Set(shown.map(({ entry, text }) => `${entry} ${text}`)).size).toBe(shown.length);
    }
  }
});
