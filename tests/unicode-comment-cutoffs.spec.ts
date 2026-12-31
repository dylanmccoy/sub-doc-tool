import { expect, test } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { shorten } from "../src/sub-doc-comments";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { gone, tracked } from "./fixtures/tracked-shapes";
import { addComments, commentEnd, commentStart } from "./known-answer/comments";
import { readShownComments } from "./support/read-comments";

const comment = (text: string) => ({ id: 1, durableId: "10000001", author: "Editor A", date: "2026-01-05T10:00:00Z", text, resolved: false });
const xml = (file: Uint8Array, part: string) => strFromU8(unzipSync(file)[part]!);
const draft = (body: string, words: string) => addComments(buildDraft({ body, footnotes: { 1: "Lamp Act § 5." } }), [comment(words)]);

test("new article comment previews never split a Unicode character", () => {
  const body = p(commentStart(1) + t("Lamps") + commentEnd(1), t(" glow."), fn(1));
  const first = createSubDoc({ draft: buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: "Lamp Act § 5." } }) });
  const second = createSubDoc({ draft: draft(body, "x".repeat(199) + "🔥 check"), previousSubDoc: first.subDoc });
  expect(xml(second.subDoc, "word/document.xml")).toContain("x".repeat(199) + "…");
  expect(xml(second.subDoc, "word/comments.xml")).toContain("🔥 check");
  expect(xml(second.subDoc, "word/document.xml")).not.toContain("�");
});

test("deleted comment explanations never split a Unicode character", () => {
  const words = "x".repeat(199) + "🔥" + "y".repeat(240);
  const body = p(commentStart(1) + tracked("del", gone(words)) + commentEnd(1), t("Lamps glow."), fn(1));
  const { subDoc } = createSubDoc({ draft: draft(body, "Why?") });
  const comments = readShownComments(subDoc).flatMap(({ text }) => text).join(" ");
  expect(comments.replaceAll("~~", "")).toContain("x".repeat(199) + " … ");
  expect(xml(subDoc, "word/comments.xml")).not.toContain("�");
});

test("previews retain complete characters at either side of the cutoff", () => {
  expect(shorten("x".repeat(198) + "🔥 check")).toBe("x".repeat(198) + "🔥…");
  expect(shorten("x".repeat(200) + "🔥 check")).toBe("x".repeat(200) + "…");
});

test("long deleted text keeps the suffix whole when the middle is omitted", () => {
  const words = "x".repeat(307) + "🔥" + "y".repeat(132);
  const body = p(commentStart(1) + tracked("del", gone(words)) + commentEnd(1), t("Lamps glow."), fn(1));
  const { subDoc } = createSubDoc({ draft: draft(body, "Why?") });
  const comments = readShownComments(subDoc).flatMap(({ text }) => text).join(" ").replaceAll("~~", "");
  expect(comments).toContain("x".repeat(200) + " … " + "y".repeat(132));
  expect(xml(subDoc, "word/comments.xml")).not.toContain("�");
});
