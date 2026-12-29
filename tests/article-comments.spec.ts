import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { gone, tracked } from "./fixtures/tracked-shapes";
import { addComments, commentEnd, commentStart } from "./known-answer/comments";
import { invented } from "./known-answer/invented";
import { buildPair } from "./known-answer/markup";
import { readBack } from "./support/read-back";

const comment = (id: number, text: string, replyTo?: string) => ({
  id,
  durableId: `1000000${id}`,
  author: "Editor A",
  date: "2026-01-05T10:00:00Z",
  text,
  ...(replyTo && { replyTo }),
  resolved: false,
});

test("article comments on the text, on a mark, on tracked changes and in a footnote stay out of the sub doc", () => {
  const words = ["Check the date.", "Checked it.", "Why this word?", "Which page?"];
  const body = p(
    t("Lamps "),
    commentStart(1) + commentStart(2),
    t("glow"),
    commentEnd(1) + commentEnd(2),
    commentStart(3),
    tracked("ins", t(" often")),
    tracked("del", gone(" never")),
    fn(1),
    commentEnd(3),
    t(" at night."),
  );
  const footnotes = { 1: p("<w:r><w:footnoteRef/></w:r>", t(" See "), commentStart(4), t("Lamp"), commentEnd(4), t(" 9.")) };
  const comments = words.map((text, i) => comment(i + 1, text, i === 1 ? "10000001" : undefined));
  const { subDoc } = createSubDoc({ draft: addComments(buildDraft({ body, footnotes }), comments) });
  expect(readBack(subDoc)[0]!.fields).toMatchObject({
    ATL: ["Lamps glow often"],
    BTL: ["See Lamp 9."],
    "Full sentence": ["Lamps glow often at night."],
  });
  const everything = Object.values(unzipSync(subDoc)).map((part) => strFromU8(part)).join();
  for (const text of words) expect(everything).not.toContain(text);
});

test("no article comment from the invented drafts is in their sub docs", () => {
  const { round1, round2, key } = buildPair(invented);
  for (const [draft, { comments }] of [[round1, key.round1], [round2, key.round2]] as const) {
    const seen = JSON.stringify(readBack(createSubDoc({ draft }).subDoc));
    expect(comments.length).toBeGreaterThan(0);
    for (const { text } of comments) expect(seen).not.toContain(text);
  }
});
