/** Which source a row holds, and which footnote's entry the tool put it in. */
export interface SourceIds {
  footnoteId: string;
  sourceId: string;
}

/** Makes the IDs, from a count that never goes back. Other IDs wouldn't be read back from a marker. */
export const footnoteId = (count: number) => `f${count}`;
export const sourceId = (count: number) => `s${count}`;

/** The names of a row's two markers. Word hides a bookmark that starts with an underscore. */
export const markerNames = ({ footnoteId, sourceId }: SourceIds) => ({
  tag: `sd:${footnoteId}.${sourceId}`,
  bookmark: `_sd_${footnoteId}_${sourceId}`,
});

/** The bookmark on an entry's heading. A copied heading doesn't have it. */
export const headingBookmark = (footnoteId: string) => `_sd_${footnoteId}`;
export const readHeadingBookmark = (name: string | null) => /^_sd_(f\d+)$/.exec(name ?? "")?.[1];

/** Reads either name, or returns nothing if it isn't one of the tool's markers. */
export function readMarkerName(name: string | null): SourceIds | undefined {
  const [, footnoteId, sourceId] = /^(?:sd:|_sd_)(f\d+)[._](s\d+)$/.exec(name ?? "") ?? [];
  return footnoteId && sourceId ? { footnoteId, sourceId } : undefined;
}
