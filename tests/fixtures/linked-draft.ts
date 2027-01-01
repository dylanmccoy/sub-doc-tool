import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { buildDraft, fn, p, t } from "./draft";

/** External Word links in two independent relationship parts, which can reuse IDs. */
export function linkedDraft(atl: string, sources: string[], prefix = "web") {
  const linked = (words: string, url: string, i: number) => url ? `<w:hyperlink r:id="${prefix}${i}">${t(words)}</w:hyperlink>` : t(words);
  const body = p(linked("Lights glow", atl, 0), t("."), fn(1));
  const footnotes = { 1: p(...sources.flatMap((url, i) => [linked("Lamp Act § 5", url, i), t(i < sources.length - 1 ? "; " : ".")])) };
  const parts = unzipSync(buildDraft({ body, footnotes }));
  for (const [part, urls] of [["document", [atl]], ["footnotes", sources]] as const) {
    const path = `word/_rels/${part}.xml.rels`;
    const rels = parts[path] ? strFromU8(parts[path]) : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    const links = urls.map((url, i) => url ? `<Relationship Id="${prefix}${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" TargetMode="External" Target="${url.replaceAll("&", "&amp;")}"/>` : "").join("");
    parts[path] = strToU8(rels.replace("</Relationships>", () => links + "</Relationships>"));
  }
  return zipSync(parts);
}
