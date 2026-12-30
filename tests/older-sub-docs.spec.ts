import { expect, test } from "@playwright/test";
import type { Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { readFileSync } from "node:fs";
import { createSubDoc } from "../src/create-sub-doc";
import { draftOf, LAMPS_ACCEPTED, LAMPS_EDITED, LAMPS_WITHOUT, ROPE_WITHOUT, withoutIds } from "./fixtures/older-drafts";
import { CommentedFile } from "./support/comment-in-word";
import { editPart } from "./support/edit-word";
import { readShownComments } from "./support/read-comments";
import { findDamage } from "./support/sourcing";

/** Each comment with what is under it. The tool's own notes are there too. */
function threads(subDoc: Uint8Array): string[] {
  const result: string[] = [];
  for (const { entry, author, text, replyTo } of readShownComments(subDoc)) {
    const says = `${author === "sub-doc-tool" ? "TOOL " : ""}${text.join(" / ")}`;
    if (replyTo === undefined) result.push(`${entry} | ${says}`);
    else result[result.length - 1] += ` -> ${says}`;
  }
  return result;
}
function listed(subDoc: Uint8Array): string[] {
  const xml = strFromU8(unzipSync(subDoc)["word/document.xml"]!);
  const rows = xml.slice(xml.indexOf(">New article comments<"), xml.indexOf(">All footnotes<")).match(/<w:tr>.*?<\/w:tr>/gs) ?? [];
  return rows.slice(1).map((row) => (row.match(/<w:tc>.*?<\/w:tc>/gs) ?? []).map((one) => one.replace(/<[^>]*>/g, "")).join(" | "));
}
const NOTE = 'TOOL In the article, this comment was on "~~dim ~~glow" / Tracked changes deleted "dim".';
const AS_MADE = ["FN 1 | Why?", `FN 1 | ${NOTE}`, "FN 2 | Cite this -> See the note", "FN 3 | Cite this -> See the note", "FN 4 | Check", "FN 5 | Same?", "FN 6 | Same?"];
/** The same with something else in the place of some of them. */
const madeWith = (more: Record<number, string>) => AS_MADE.map((one, i) => more[i] ?? one);
const answerTo = (file: CommentedFile, replyTo: string, text: string, footnote: number) => file.say({ text, replyTo, after: `FN ${footnote} ATL` });
/** The row that shows the ATL of a footnote. */
const rowOf = (file: CommentedFile, footnote: number) => file.find("tr", `FN ${footnote} ATL`);
const markOf = (file: CommentedFile, i: number) => file.document.getElementsByTagNameNS("*", "commentReference")[i] as Element;

for (const version of ["0.15.0", "0.16.0"]) {
  for (const hasIds of [true, false]) {
    test.describe(`a sub doc that version ${version} made, from a draft ${hasIds ? "with" : "without"} comment IDs`, () => {
      const made = new Uint8Array(readFileSync(`tests/fixtures/round-1-from-${version}${hasIds ? "" : "-without-ids"}.docx`));
      const draft = (parts?: Parameters<typeof draftOf>[0]) => (hasIds ? draftOf(parts) : withoutIds(draftOf(parts)));
      const next = (previousSubDoc: Uint8Array, parts?: Parameters<typeof draftOf>[0]) => createSubDoc({ draft: draft(parts), previousSubDoc });
      /** The next round, and the same two rounds later. */
      const staysAs = (subDoc: Uint8Array, expected: string[], parts?: Parameters<typeof draftOf>[0]) => {
        let previous = subDoc;
        for (let round = 2; round <= 4; round++) {
          previous = next(previous, parts).subDoc;
          expect([round, threads(previous)]).toEqual([round, expected]);
          expect(findDamage(previous).filter((one) => !one.includes("commentReference"))).toEqual([]);
        }
      };

      test("has nothing new when the draft is the same", () => {
        expect(listed(next(made).subDoc)).toEqual([]);
        staysAs(made, AS_MADE);
      });

      test("keeps each answer below the comment or the note that it is about", () => {
        const file = new CommentedFile(made);
        file.answer(markOf(file, 1), { text: "Good catch" });
        answerTo(file, "Cite this", "In 2", 2);
        answerTo(file, "Cite this", "In 3", 3);
        answerTo(file, "Same?", "To rope", 5);
        answerTo(file, "Same?", "To salt", 6);
        const answered = { 1: `FN 1 | ${NOTE} -> Good catch`, 2: "FN 2 | Cite this -> See the note -> In 2", 3: "FN 3 | Cite this -> See the note -> In 3", 5: "FN 5 | Same? -> To rope", 6: "FN 6 | Same? -> To salt" };
        staysAs(file.save(), madeWith(answered));
        const { subDoc } = next(file.save(), { rope: ROPE_WITHOUT });
        expect(threads(subDoc).filter((one) => /To (?:rope|salt)/.test(one)).sort()).toEqual([expect.stringMatching(/^FN 5 \| TOOL Someone answered an article comment that the tool didn't find .* -> To rope$/), "FN 6 | Same? -> To salt"]);
      });

      test("shows an article comment once when someone copied its row", () => {
        for (const isDeleted of [true, false]) {
          for (const footnote of [1, 2, 3, 5]) {
            const file = new CommentedFile(made);
            const row = rowOf(file, footnote);
            file.copy(row);
            if (isDeleted) file.remove(row);
            const { subDoc, warnings } = next(file.save());
            expect([isDeleted, footnote, threads(subDoc)]).toEqual([isDeleted, footnote, AS_MADE]);
            expect(listed(subDoc)).toEqual([]);
            expect(warnings.join()).not.toContain("comment");
          }
        }
      });

      test("keeps the answers in a copied row once, with their comments", () => {
        for (const isDeleted of [true, false]) {
          const file = new CommentedFile(made);
          file.answer(markOf(file, 1), { text: "Done" });
          answerTo(file, "Why?", "Done", 1);
          answerTo(file, "Same?", "To salt", 6);
          for (const footnote of [1, 6]) {
            const row = rowOf(file, footnote);
            file.copy(row);
            if (isDeleted) file.remove(row);
          }
          staysAs(file.save(), madeWith({ 0: "FN 1 | Why? -> Done", 1: `FN 1 | ${NOTE} -> Done`, 6: "FN 6 | Same? -> To salt" }));
        }
      });

      test("keeps what someone typed into the tool's note", () => {
        // Versions before 0.18.0 didn't store note text, so edits that still fit the note's quote grammar
        // (such as typing inside line 1's quotes or appending quoted text to line 1) can't be told apart.
        const edits: [name: string, change: (xml: string) => string, kept: string][] = [
          ["before line 1", (xml) => xml.replace(/(sub-doc-tool.*?<w:t[^>]*>)/s, "$1Page 12 is wrong. "), "Page 12 is wrong."],
          ["at the end of line 2", (xml) => xml.replace('deleted &quot;dim&quot;.', 'deleted &quot;dim&quot;. Page 12 is wrong.'), "Page 12 is wrong."],
          ["after line 1's quote with a period", (xml) => xml.replace("glow&quot;", "glow&quot; see p. 12."), "see p. 12."],
          ["in place of line 2", (xml) => xml.replace('Tracked changes deleted &quot;dim&quot;.', "CHECK."), "CHECK."],
          ["on a new line after line 1", (xml) => xml.replace("glow&quot;", 'glow&quot;</w:t><w:br/><w:t xml:space="preserve">See &quot;p. 12&quot;'), 'See "p. 12"'],
        ];
        for (const [name, change, kept] of edits) {
          const typed = editPart(made, "word/comments.xml", change);
          for (const [label, parts] of [["same draft", undefined], ["note gone", { lamps: LAMPS_ACCEPTED }]] as const) {
            const { subDoc } = next(typed, parts);
            const all = threads(subDoc).join("\n");
            expect(all, `${name} (${label})`).toContain("-> TOOL Edited in the sub doc in round 1: ");
            expect(all, `${name} (${label})`).toContain(kept);
            expect(all, `${name} (${label})`).not.toMatch(/which then said: \/ sub-doc-tool: (?:->|$)/);
            if (name === "after line 1's quote with a period" || name === "on a new line after line 1") {
              expect(all, `${name} (${label}, no blank or truncated quote)`).not.toContain("which then said:");
            }
            if (name === "at the end of line 2") {
              expect(all, `${name} (${label}, full quote)`).toContain('Tracked changes deleted "dim". ->');
            }
            expect(threads(next(next(subDoc, parts).subDoc, parts).subDoc), `${name} (${label}, stays)`).toEqual(threads(subDoc));
          }
        }
      });

      test("doesn't call an untouched three-line note edited when full sentences are off", () => {
        const current = draft();
        const first = createSubDoc({ draft: current, showFullSentence: false }).subDoc;
        // Strip stored comment fields down to what 0.15.0/0.16.0 wrote.
        const older = editPart(first, "customXml/item1.xml", (xml) =>
          xml.replace(/("comments":)(\[.*?\])(?=,"(?:newComments|otherCommentLines|carriedComments)"|\}<)/s, (_, key: string, all: string) => key + JSON.stringify((JSON.parse(all) as Record<string, unknown>[]).map(({ id, from, articleIds }) => ({ id, from, articleIds })))),
        );
        expect(threads(older).some((one) => one.includes("This entry doesn't show all of the part of the article that the comment was on."))).toBe(true);
        const { subDoc } = createSubDoc({ draft: current, previousSubDoc: older, showFullSentence: false });
        expect(threads(subDoc).join("\n")).not.toContain("Edited in the sub doc");
        expect(threads(subDoc)).toEqual(threads(older));
      });

      test("doesn't call an untouched note edited when tracked changes change in the next draft", () => {
        const file = new CommentedFile(made);
        file.answer(markOf(file, 1), { text: "Good catch" });
        const nextLamps = [
          LAMPS_ACCEPTED[0].replace(
            '<w:r><w:t xml:space="preserve">glow</w:t></w:r>',
            '<w:del w:id="99" w:author="Editor A" w:date="2026-01-05T09:00:00Z"><w:r><w:delText xml:space="preserve">old </w:delText></w:r></w:del><w:r><w:t xml:space="preserve">glow</w:t></w:r>',
          ),
          ...LAMPS_ACCEPTED.slice(1),
        ] as typeof LAMPS_ACCEPTED;
        const { subDoc } = next(file.save(), { lamps: nextLamps });
        const result = threads(subDoc);
        expect(result.join("\n")).not.toContain("Edited in the sub doc");
        expect(result[0]).toBe('FN 1 | Why? -> TOOL In round 1, someone answered this tool\'s note beside this comment, which then said: / sub-doc-tool: In the article, this comment was on "dim glow" / Tracked changes deleted "dim". -> Good catch');
        expect(result[1]).toBe('FN 1 | TOOL In the article, this comment was on "~~old ~~glow" / Tracked changes deleted "old".');
      });

      test("says that a comment may be edited, but not by whom", () => {
        expect(listed(next(made, { lamps: LAMPS_EDITED }).subDoc)).toEqual([hasIds ? "1 | Comment that may be edited | Editor A | Why now?" : "1 | New comment | Editor A | Why now?"]);
        const edited = editPart(made, "word/comments.xml", (xml) => xml.replace(">Why?<", ">Why now?<"));
        expect(listed(next(edited).subDoc)).toEqual([hasIds ? "1 | Comment that may be edited | Editor A | Why?" : "1 | New comment | Editor A | Why?"]);
      });

      test("doesn't bring back a comment that is gone from the article", () => {
        const { subDoc } = next(made, { lamps: LAMPS_WITHOUT });
        expect(threads(subDoc)).toEqual(AS_MADE.slice(2));
        const file = new CommentedFile(made);
        file.copy(rowOf(file, 1));
        expect(threads(next(file.save(), { lamps: LAMPS_WITHOUT }).subDoc)).toEqual(AS_MADE.slice(2));
      });

      test("keeps an answer to a note that isn't needed any more", () => {
        const file = new CommentedFile(made);
        file.answer(markOf(file, 1), { text: "Good catch" });
        const { subDoc } = next(file.save(), { lamps: LAMPS_ACCEPTED });
        expect(threads(subDoc)[0]).toMatch(/^FN 1 \| Why\? -> TOOL In round 1, someone answered this tool's note beside this comment, which then said: .* -> Good catch$/);
      });

      test("doesn't say that a comment is new when nothing shows whether it is", () => {
        const bare = editPart(
          editPart(made, "word/document.xml", (xml) => xml.replace(/<w:commentRange(?:Start|End)[^>]*>|<w:r><w:commentReference[^>]*><\/w:r>/g, "")),
          "word/comments.xml",
          (xml) => xml.replace(/<w:comment .*<\/w:comment>/s, ""),
        );
        expect(listed(next(bare, { lamps: LAMPS_EDITED }).subDoc)[0]).toBe(hasIds ? "1 | Comment that may be edited | Editor A | Why now?" : "1 | Comment that may be new | Editor A | Why now?");
      });
    });
  }
}
