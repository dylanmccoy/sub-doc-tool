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
      if (step.kind !== "text" || step.isGone || !step.link) continue;
      const url = targets.get(step.link);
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

export function linkChanges(field: string, before: DraftLink[], now: DraftLink[]): string[] {
  const reasons: string[] = [];
  for (let i = 0; i < Math.max(before.length, now.length); i++) {
    const old = before[i]?.url;
    const url = now[i]?.url;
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
    return links.filter((link) => link.start < end && link.end > start);
  });
}
