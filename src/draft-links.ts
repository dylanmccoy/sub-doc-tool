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
      const url = step.fieldUrl ?? (step.link && targets.get(step.link));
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

interface LinkEdit {
  old?: string;
  url?: string;
}

/** When the wording is unchanged, each passage identifies its own link. In
 * particular a swap replaces two links even though both URLs are still present. */
export function linkEdits(before: DraftLink[], now: DraftLink[], words?: [string, string]): LinkEdit[] {
  if (!before.length && !now.length) return [];
  if (words) {
    const [was, current] = words;
    // After a wording edit, only a unique stretch of unchanged linked text
    // identifies the same passage. Other links are shown as removed or added.
    const key = (text: string, { start, end }: DraftLink) => {
      if (was === current) return `${start}:${end}`;
      const label = text.slice(start, end);
      return words.every((one) => one.indexOf(label) === one.lastIndexOf(label)) ? label : undefined;
    };
    const byPassage = new Map(now.map((link) => [key(current, link), link]));
    const unused = new Set(now);
    const edits: LinkEdit[] = [];
    for (const link of before) {
      const passage = key(was, link);
      const right = passage === undefined ? undefined : byPassage.get(passage);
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
