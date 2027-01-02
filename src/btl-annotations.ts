import { DOMParser } from "@xmldom/xmldom";
import { oneSpace, type CommentPlace, type RowContent } from "./entry";
import { formattedRuns, run } from "./markup";
import { addMarks, clipRunContext, restOfWords, type Mark } from "./marks";
import type { MatchedSource } from "./source-matcher";
import { FIRST_SIGNAL } from "./sources";
import type { Span } from "./sentences";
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
  // The new row can be separate from the old one when proof needs confirmation.
  const placedMarks: Mark[][] = now.map(() => []);
  const placedComments: CommentPlace[] = [];
  const contents = old.map(({ content }) => ({
    ...content,
    aboveSignOffs: [...content.aboveSignOffs],
    marks: content.marks.filter(({ field }) => field !== "BTL"),
    comments: content.comments.filter(({ on }) => on?.field !== "BTL"),
  }));
  let offset = 0;
  const targets = new Map<number, { text: string; start: number; row: number }>();
  for (const [row, { text, previous }] of now.entries()) {
    if (previous !== undefined) targets.set(previous, { text, start: offset, row });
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
          const ranges = locate(source.text, target.text, mark.start, mark.words);
          if (!ranges.length) unplaced.push(mark);
          for (const { start, end } of ranges) {
            const piece = { ...mark, words: target.text.slice(start, end), located: true };
            if (group !== undefined) placedMarks[target.row]!.push({ ...piece, start: start - leading(target.text) });
            else placedMarks[0]!.push({ ...piece, field: "BTL", start: target.start + start });
          }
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
        // Word often includes the space before the selected word in the previous source.
        const original = place.on!;
        const on = { ...original, start: original.start + leading(original.words), words: original.words.trim() };
        if (on.start < from || on.start >= end) continue;
        const start = on.start - from;
        if (on.start + on.words.length > end) {
          content.comments.push({ id: place.id, explanation: `In round ${round}, this sub doc comment was on “${on.words}” across sources in “${parts.join("")}”. ${uncertain}` });
          continue;
        }
        const ranges = target && locate(source.text, target.text, start, on.words);
        if (target && ranges?.length) {
          const at = ranges[0]!.start;
          const words = target.text.slice(at, ranges.at(-1)!.end);
          placedComments.push({ ...place, on: { ...on, words, start: target.start + at } });
        } else {
          content.comments.push({ ...place, explanation: `In round ${round}, this sub doc comment was on “${on.words}” in “${source.text.trim()}”. ${target ? uncertain : missing}`,
            on: target ? undefined : { ...on, field: "BTL part", sourceId: source.id, start: start - leading(source.text) } });
        }
      }
      from = end;
    }
  }
  return { contents, placedMarks, placedComments };
}

const leading = (text: string) => text.length - text.trimStart().length;
const citation = (part: string) => oneSpace(part).replace(/[.;]$/, "");

/** Find an old selection only inside its matched source. An inserted space splits a highlight. */
function locate(before: string, text: string, start: number, words: string): Span[] {
  if (!words || start < 0 || !before.startsWith(words, start)) return [];
  const direct = withinSource(before, text, start, words);
  if (direct.length) return direct;
  // A signal such as "See" can stay at the front when its source moves.
  // Never move a selection on the signal itself to the source that inherited it.
  const bodyStart = (part: string) => leading(part) + (FIRST_SIGNAL.exec(part.trimStart())?.[0].length ?? 0);
  const was = bodyStart(before);
  const now = bodyStart(text);
  if (start < was || (!was && !now)) return [];
  return withinSource(before.slice(was), text.slice(now), start - was, words)
    .map((range) => ({ start: range.start + now, end: range.end + now }));
}

function withinSource(before: string, text: string, start: number, words: string): Span[] {
  const end = start + words.length;
  if (before === text) return [{ start, end }];
  if (citation(before) === citation(text)) return aligned(before, text, start, end);

  // A pinpoint can reappear verbatim in a new parenthetical. Require the same text
  // up to it as well as a unique occurrence of the complete word in both versions.
  const boundary = restOfWords(before, start, end);
  const whole = boundary.before + words + boundary.after;
  const prefix = before.slice(0, start - boundary.before.length);
  const collapse = (part: string) => part.replace(/\s+/g, " ");
  const original = collapse(before);
  const current = collapse(text);
  const passage = collapse(whole);
  const was = collapse(prefix).length;
  if (findWords(original, passage) !== was || findWords(original, passage, was + 1) >= 0) return [];
  const at = findWords(current, passage);
  if (at < 0 || findWords(current, passage, at + 1) >= 0 || oneSpace(prefix) !== oneSpace(current.slice(0, at))) return [];

  // A new gap right before the passage ("§5" to "§ 5") can change the token count.
  const raw = findWords(text, whole);
  if (raw >= 0) {
    const first = raw + boundary.before.length;
    return [{ start: first, end: first + words.length }];
  }
  return collapse(prefix).trimStart() === current.slice(0, at).trimStart() ? aligned(before, text, start, end) : [];
}

/** Corresponding words have the same ordinal, even in "Lamps and Lamps".
 * Keep the shared part of each gap. Inserted spaces were never highlighted.
 */
function aligned(before: string, text: string, start: number, end: number): Span[] {
  const now = Array.from(text.matchAll(/\S+\s*/g));
  const spans: Span[] = [];
  for (const [i, token] of Array.from(before.matchAll(/\S+\s*/g)).entries()) {
    const first = Math.max(start, token.index);
    const last = Math.min(end, token.index + token[0].length);
    if (first >= last) continue;
    const next = now[i];
    if (!next) return [];
    const offset = first - token.index;
    const old = before.slice(first, last);
    const shared = next[0].slice(offset, last - token.index);
    // A separator that changed from a period to a semicolon cannot inherit a mark.
    if (old.trimEnd() !== shared.trimEnd()) return [];
    if (!shared) continue;
    const at = next.index + offset;
    const prior = spans.at(-1);
    if (prior?.end === at) prior.end += shared.length;
    else spans.push({ start: at, end: at + shared.length });
  }
  return spans;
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
      Math.max(start, textStarts),
      Math.min(start + words.length, textEnds),
    ];
    if (first >= last) return [];
    const text = words.slice(first - start, last - start);
    const runContext = clipRunContext(mark, textStarts, textEnds, first, last);
    return [{ field: "BTL part" as const, start: first - from, words: text, before: first === start ? before : "", after: last === start + words.length ? after : "", ...(runContext && { runContext }), format }];
  });
}
