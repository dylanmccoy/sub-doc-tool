import { DOMParser } from "@xmldom/xmldom";
import { oneSpace, type CommentPlace, type RowContent } from "./entry";
import { formattedRuns, run } from "./markup";
import { addMarks, clipRunContext, keepMark, type Mark } from "./marks";
import type { MatchedSource } from "./source-matcher";
import { W } from "./word-file";
import { findWords } from "./words";

interface Earlier {
  source: { id: string; text: string };
  content: RowContent;
  groupId?: number;
}

const uncertain = "The tool couldn't locate the original passage with certainty.";
const missing = "The tool couldn't match this source to the new BTL.";

function note(xml: string) {
  return new DOMParser().parseFromString(`<w:p xmlns:w="${W}">${xml}</w:p>`, "text/xml").documentElement!;
}

/** Only the first row shows the whole BTL. Its annotations belong to the sources at the original offsets. */
export function btlAnnotations(old: Earlier[], now: MatchedSource[], round: number) {
  const placedMarks: Mark[] = [];
  const placedComments: CommentPlace[] = [];
  const contents = old.map(({ content }) => ({
    ...content,
    aboveSignOffs: [...content.aboveSignOffs],
    marks: content.marks.filter(({ field }) => field !== "BTL"),
    comments: content.comments.filter(({ on }) => on?.field !== "BTL"),
  }));
  let offset = 0;
  const targets = new Map<number, { text: string; start: number }>();
  for (const { text, previous } of now) {
    if (previous !== undefined) targets.set(previous, { text, start: offset });
    offset += text.length;
  }
  // Combined footnotes each had their own BTL starting at zero.
  for (const group of new Set(old.map(({ groupId }) => groupId))) {
    const indices = old.flatMap(({ groupId }, i) => groupId === group ? [i] : []);
    const parts = indices.map((i) => old[i]!.source.text);
    const marks = indices.flatMap((i) => old[i]!.content.marks.filter(({ field }) => field === "BTL"));
    const comments = indices.flatMap((i) => old[i]!.content.comments.filter(({ on }) => on?.field === "BTL"));
    let from = 0;
    for (const [j, i] of indices.entries()) {
      const source = old[i]!.source;
      const content = contents[i]!;
      const target = targets.get(i);
      const end = from + source.text.length;
      const local = marksInPart(marks, parts, j);
      if (target) {
        const unplaced: Mark[] = [];
        for (const mark of local) {
          const { before, after } = mark.runContext ?? mark;
          const at = locate(source.text, target.text, mark.start - before.length, before + mark.words + after);
          // A space inserted inside a run separates unchanged pieces of that run.
          if (at === undefined && oneSpace(source.text) === oneSpace(target.text)) {
            const pieces = keepMark(mark, source.text, target.text);
            if (pieces.length === 0) unplaced.push(mark);
            else if (group !== undefined) content.marks.push(...pieces);
            else placedMarks.push(...pieces.map((piece) => ({ ...piece, field: "BTL" as const, start: target.start + piece.start })));
          } else if (at === undefined) unplaced.push(mark);
          else if (group !== undefined) content.marks.push({ ...mark, start: at + before.length - (target.text.length - target.text.trimStart().length) });
          else placedMarks.push({ ...mark, field: "BTL", start: target.start + at + before.length });
        }
        if (unplaced.length) {
          const original = addMarks({ text: source.text, formats: [] }, unplaced);
          content.aboveSignOffs.push(note(run(uncertain + " Marked in round " + round + ": ", {}) + formattedRuns(original)));
        }
      } else {
        content.marks.push(...local);
        if (local.length) content.aboveSignOffs.push(note(run(`Someone marked this source in round ${round}. ${missing}`, {})));
      }
      for (const place of comments) {
        const on = place.on!;
        if (on.start < from || on.start >= end) continue;
        const start = on.start - from;
        if (on.start + on.words.length > end) {
          content.comments.push({ id: place.id, explanation: `In round ${round}, this sub doc comment was on “${on.words}” across sources in “${parts.join("")}”. ${uncertain}` });
          continue;
        }
        const at = target && locate(source.text, target.text, start, on.words);
        if (at !== undefined && target) {
          placedComments.push({ ...place, on: { ...on, start: target.start + at } });
        } else {
          content.comments.push({ ...place, explanation: `In round ${round}, this sub doc comment was on “${on.words}” in “${source.text.trim()}”. ${target ? uncertain : missing}`,
            on: target ? undefined : { ...on, field: "BTL part", sourceId: source.id, start: start - (source.text.length - source.text.trimStart().length) } });
        }
      }
      from = end;
    }
  }
  return { contents, placedMarks, placedComments };
}

function locate(before: string, text: string, start: number, words: string) {
  if (!words || !before.startsWith(words, start)) return;
  if (before === text) return start;
  // Reordering can change whitespace and the final separator without changing the passage.
  const citation = (part: string) => part.trim().replace(/[.;]$/, "");
  const moved = start + (text.length - text.trimStart().length) - (before.length - before.trimStart().length);
  if (citation(before) === citation(text) && moved >= 0 && text.startsWith(words, moved)) return moved;
  // A surviving first page is not the deleted pinpoint, even if both were 5.
  if (findWords(before, words) !== start || findWords(before, words, start + 1) >= 0) return;
  const at = findWords(text, words);
  if (at < 0 || findWords(text, words, at + 1) >= 0) return;
  // A number can change roles within one source, for example from a page to a note number.
  const preceding = (part: string, pos: number) => part.slice(0, pos).trimEnd().split(/\s+/).at(-1);
  if (!/\p{N}/u.test(words) || preceding(before, start) === preceding(text, at)) return at;
}

/** Moves marks on a whole BTL to one of its parts. */
function marksInPart(marks: Mark[], parts: string[], i: number): Mark[] {
  const from = parts.slice(0, i).join("").length;
  const source = parts[i]!;
  const textStarts = from + source.length - source.trimStart().length;
  const textEnds = from + source.trimEnd().length;
  return marks.flatMap((mark) => {
    const { start, words, before, after, format } = mark;
    const [first, last] = [
      Math.max(start, mark.runContext ? textStarts : from),
      Math.min(start + words.length, mark.runContext ? textEnds : from + source.length),
    ];
    if (first >= last) return [];
    const text = words.slice(first - start, last - start);
    const context = clipRunContext(mark, textStarts, textEnds, first, last);
    const own = context?.after.trim() ? text : text.trimEnd();
    if (!own) return [];
    const runContext = clipRunContext(mark, textStarts, textEnds, first, first + own.length);
    return [{ field: "BTL part" as const, start: first - from, words: own, before: first === start ? before : "", after: last === start + words.length ? after : "", ...(runContext && { runContext }), format }];
  });
}

