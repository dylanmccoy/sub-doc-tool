import { alignWords } from "./differences";
import type { Paragraph } from "./paragraphs";
import type { Span } from "./sentences";

export interface DraftLink extends Span {
  url: string;
}

/** Visible links in a slice of the draft. Word can split one hyperlink over many runs. */
export function linksIn(paragraphs: Paragraph[], targets: Map<string, string>, from: number, to: number): DraftLink[] {
  const links: DraftLink[] = [];
  let offset = 0;
  for (const paragraph of paragraphs) {
    for (const step of paragraph.steps) {
      if (step.kind !== "text" || step.isGone) continue;
      const target = step.link && targets.get(step.link);
      const url = step.fieldUrl ?? (target && step.fragment ? target.split("#")[0] + "#" + step.fragment : target);
      if (!url) continue;
      const at = offset + step.at;
      const start = Math.max(from, at) - from;
      const end = Math.min(to, at + step.text.length) - from;
      if (start >= end) continue;
      const last = links.at(-1);
      if (last?.url === url && last.end === start) last.end = end;
      else links.push({ start, end, url });
    }
    offset += paragraph.text.length + 1;
  }
  return links;
}

/** Destinations added or removed, counting repeated links separately. */
function missing(links: DraftLink[], other: DraftLink[]): DraftLink[] {
  const counts = new Map<string, number>();
  for (const { url } of other) counts.set(url, (counts.get(url) ?? 0) + 1);
  return links.filter(({ url }) => {
    const left = counts.get(url);
    if (!left) return true;
    counts.set(url, left - 1);
    return false;
  });
}

/** Identify the same passage on both sides of a wording edit. Aligned words
 * can belong to only one link on each side. The surrounding boundaries also
 * identify a link whose entire label was rewritten, including a whole ATL. */
function alignedLinks(before: DraftLink[], now: DraftLink[], [oldText, text]: [string, string]) {
  const pairs = new Map<DraftLink, DraftLink>();
  const byStart = new Map(now.map((link) => [link.start, link]));
  if (oldText === text) {
    for (const link of before) {
      const other = byStart.get(link.start);
      if (other?.end === link.end) pairs.set(link, other);
    }
    return pairs;
  }
  const following = new Map([[0, 0]]);
  const preceding = new Map([[oldText.length, text.length]]);
  const forward = new Map<DraftLink, DraftLink | undefined>();
  const backward = new Map<DraftLink, DraftLink | undefined>();
  const suggest = (from: DraftLink, to: DraftLink, candidates: typeof forward) =>
    candidates.set(from, candidates.has(from) && candidates.get(from) !== to ? undefined : to);
  alignWords(oldText, text, (left, right) => {
    const size = left.word.length;
    following.set(left.index + size, right.index + size);
    preceding.set(left.index, right.index);
    if (!left.word.trim()) return;
    for (const link of before) {
      const start = Math.max(left.index, link.start);
      const end = Math.min(left.index + size, link.end);
      if (start >= end) continue;
      const shift = right.index - left.index;
      for (const other of now) {
        if (other.start >= end + shift || other.end <= start + shift) continue;
        suggest(link, other, forward);
        suggest(other, link, backward);
      }
    }
  });
  for (const link of before) {
    const start = following.get(link.start);
    const bounded = start === undefined ? undefined : byStart.get(start);
    if (bounded && bounded.end === preceding.get(link.end)) pairs.set(link, bounded);
    else {
      const other = forward.get(link);
      if (other && backward.get(other) === link) pairs.set(link, other);
    }
  }
  // A phrase moved across the sentence may lie outside the ordered alignment.
  // Accept its label only if it is unique in both texts, even outside links.
  const taken = new Set(pairs.values());
  for (const link of before) {
    if (pairs.has(link)) continue;
    const words = oldText.slice(link.start, link.end);
    const start = text.indexOf(words);
    const other = byStart.get(start);
    if (!other || taken.has(other) || other.end !== start + words.length) continue;
    if (oldText.indexOf(words) !== oldText.lastIndexOf(words) || start !== text.lastIndexOf(words)) continue;
    pairs.set(link, other);
    taken.add(other);
  }
  return pairs;
}

interface LinkEdit {
  old?: string;
  url?: string;
}

/** When the wording is unchanged, each passage identifies its own link. In
 * particular a swap replaces two links even though both URLs are still present. */
export function linkEdits(before: DraftLink[], now: DraftLink[], words?: [string, string]): LinkEdit[] {
  if (!before.length && !now.length) return [];
  if (words) {
    const pairs = alignedLinks(before, now, words);
    const unused = new Set(now);
    const edits: LinkEdit[] = [];
    for (const link of before) {
      const right = pairs.get(link);
      if (right) unused.delete(right);
      if (link.url !== right?.url) edits.push({ old: link.url, url: right?.url });
    }
    for (const { url } of unused) edits.push({ url });
    return edits;
  }
  // Where no wording is aligned, count repeated destinations separately.
  const removed = missing(before, now);
  const added = missing(now, before);
  if (removed.length === 1 && added.length === 1) return [{ old: removed[0]!.url, url: added[0]!.url }];
  if (removed.length || added.length) return [
    ...removed.map(({ url }) => ({ old: url })),
    ...added.map(({ url }) => ({ url })),
  ];
  return before.flatMap(({ url }, i) => url === now[i]!.url ? [] : [{ old: url, url: now[i]!.url }]);
}

export function linkChanges(field: string, before: DraftLink[], now: DraftLink[], words?: [string, string]): string[] {
  return linkEdits(before, now, words).map(({ old, url }) =>
    !old ? `${field} link added: ${url}` : !url ? `${field} link removed: ${old}` : `${field} link changed from ${old} to ${url}`,
  );
}

/** A hyperlink across a source boundary applies to both sources. */
export function linksBySource(links: DraftLink[], sources: { text: string }[]): DraftLink[][] {
  let end = 0;
  return sources.map(({ text }) => {
    const start = end;
    end += text.length;
    return links.filter((link) => link.start < end && link.end > start)
      .map((link) => ({ url: link.url, start: Math.max(0, link.start - start), end: Math.min(text.length, link.end - start) }));
  });
}
