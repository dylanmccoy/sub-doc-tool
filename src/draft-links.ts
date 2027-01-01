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

export function linkChanges(field: string, before: DraftLink[], now: DraftLink[], sameText = false): string[] {
  if (sameText && before.length === now.length && before.every(({ url }, i) => url === now[i]!.url)) {
    return before.flatMap(({ start, end, url }, i) => start !== now[i]!.start || end !== now[i]!.end ? [`${field} link moved to different text: ${url}`] : []);
  }
  // Adding a link before another must not report the existing one as replaced.
  const reasons: string[] = [];
  let start = 0;
  let [a, b] = [before.length, now.length];
  while (start < a && start < b && before[start]!.url === now[start]!.url) start++;
  while (a > start && b > start && before[a - 1]!.url === now[b - 1]!.url) { a--; b--; }
  for (let i = start; i < Math.max(a, b); i++) {
    const old = i < a ? before[i]!.url : undefined;
    const url = i < b ? now[i]!.url : undefined;
    if (url === old) continue;
    reasons.push(!old ? `${field} link added: ${url}` : !url ? `${field} link removed: ${old}` : `${field} link changed from ${old} to ${url}`);
  }
  return reasons;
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
