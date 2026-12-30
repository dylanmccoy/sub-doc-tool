/** The invented draft that `round-1-from-0.15.0.docx`, `round-1-from-0.16.0.docx` and their twins without comment IDs were made from. */
import { addComments, commentEnd, commentStart, type CommentToWrite } from "../known-answer/comments";
import { editPart } from "../support/edit-word";
import { buildDraft, fn, p, t } from "./draft";
import { gone, tracked } from "./tracked-shapes";

const on = (id: number, ...content: string[]) => commentStart(id) + content.join("") + commentEnd(id);
const comment = (id: number, text: string, more: Partial<CommentToWrite> = {}): CommentToWrite => ({ id, durableId: `1000000${id}`, author: "Editor A", date: `2026-01-05T10:0${id}:00Z`, text, resolved: false, ...more });
const ALIKE = "2026-01-05T11:00:00Z";
const NOTES = { 1: "See Doe, Oils 5 (1803).", 2: "Moss, Tar 7 (1805).", 3: "Reed, Wax 8 (1806).", 4: "Hale, Ink 9 (1807).", 5: "Lark, Rope 10 (1808).", 6: "Finch, Salt 11 (1809)." };

/** A paragraph and its comments. */
type Part = [body: string, ...comments: CommentToWrite[]];
/** A tracked change is in the commented words, so the tool puts a note beside the comment. */
const LAMPS: Part = [p(t("Lamps "), on(1, tracked("del", gone("dim ")), t("glow")), t(" now."), fn(1)), comment(1, "Why?")];
/** The comment and its reply are in the entries of FN 2 and FN 3. */
const OIL: Part = [p(t("Oil "), on(2, on(3, t("burns"), fn(2), t(" and smokes"))), t(" at night."), fn(3)), comment(2, "Cite this"), comment(3, "See the note", { author: "Editor B", replyTo: "10000002" })];
const INK: Part = [p(on(4, t("Ink")), t(" dries."), fn(4)), comment(4, "Check")];
/** These two look the same. */
const ROPE: Part = [p(on(5, t("Rope")), t(" frays."), fn(5)), comment(5, "Same?", { date: ALIKE })];
const SALT: Part = [p(on(6, t("Salt")), t(" melts."), fn(6)), comment(6, "Same?", { date: ALIKE })];

export const OLDER = { lamps: LAMPS, oil: OIL, ink: INK, rope: ROPE, salt: SALT };
export const draftOf = (parts: Partial<Record<keyof typeof OLDER, Part>> = {}): Uint8Array => {
  const all = Object.values({ ...OLDER, ...parts });
  return addComments(buildDraft({ body: all.map(([body]) => body).join(""), footnotes: NOTES }), all.flatMap(([, ...comments]) => comments));
};
export const LAMPS_ACCEPTED: Part = [p(t("Lamps "), on(1, t("glow")), t(" now."), fn(1)), comment(1, "Why?")];
export const LAMPS_EDITED: Part = [LAMPS[0], comment(1, "Why now?")];
export const LAMPS_WITHOUT: Part = [p(t("Lamps glow now."), fn(1))];
export const ROPE_WITHOUT: Part = [p(t("Rope frays."), fn(5))];
/** Some programs write no IDs. */
export const withoutIds = (draft: Uint8Array) => editPart(draft, "word/commentsIds.xml", (xml) => xml.replace(/<w16cid:commentId .*?\/>/g, ""));
