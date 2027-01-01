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

export function destinationReplaced(before: DraftLink[], now: DraftLink[]): boolean {
  return before.length > 0 && now.length > 0 && missing(before, now).length > 0 && missing(now, before).length > 0;
}

export function linkChanges(field: string, before: DraftLink[], now: DraftLink[], sameText = false): string[] {
  if (sameText && before.length === now.length && before.every(({ url }, i) => url === now[i]!.url)) {
    return before.flatMap(({ start, end, url }, i) => start !== now[i]!.start || end !== now[i]!.end ? [`${field} link moved to different text: ${url}`] : []);
  }
  // Cancel unchanged destinations before listing edits. Position alone can't
  // establish a replacement when someone added links on both sides.
  const removed = missing(before, now);
  const added = missing(now, before);
  if (removed.length === 1 && added.length === 1) return [`${field} link changed from ${removed[0]!.url} to ${added[0]!.url}`];
  if (removed.length || added.length) return [
    ...removed.map(({ url }) => `${field} link removed: ${url}`),
    ...added.map(({ url }) => `${field} link added: ${url}`),
  ];
  return before.flatMap(({ url }, i) => url === now[i]!.url ? [] : [`${field} link changed from ${url} to ${now[i]!.url}`]);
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
