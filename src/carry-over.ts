import type { Element } from "@xmldom/xmldom";
import { ENTRY_BOOKMARK } from "./bookmarks";
import { cutWords, explain, isBlank, trimWords, wordsOf } from "./edit-paragraph";
import { NO_CONTENT, type AddedRow, type Entry, type EntrySource, type PartOfBtl } from "./entry";
import { BACK_TO_INDEX, HEADING_GAP, headingParts, MISSING_PROOF, NOTES } from "./entry-fields";
import { NONE } from "./index-page";
import { currentSources, type RecordedFootnote, type RecordedSource } from "./record";
import { isDone, JOBS, toSignOff, type SignOff } from "./sign-offs";
import { splitAtSemicolons } from "./sources";
import { takeContent, trimBlanks } from "./sourcing";
import { DRAWING, type Content, type StoredRow, type SubDoc } from "./sub-doc-reader";
import { attr, childElements, elements, findW, isW, type WordFile } from "./word-file";
import { wordsIn } from "./words";

/** What people put in the previous sub doc outside its entries, and what it takes to copy anything from it. */
export interface Previous {
  file: WordFile;
  /** The footnotes that the links in it go to, by the number in the name of each entry's bookmark. */
  footnoteIds: string[];
  unplaced: Element[];
  unplacedScreenshots: string[];
  /** The footnote whose entry each of people's own bookmarks is in, by its name in small letters. */
  bookmarked: Map<string, string>;
}

type Around = Required<Pick<Entry, "added" | "above" | "below" | "screenshotsAround">>;

/** A part of the sub doc from one heading to the next. The index is the first one. */
interface Section {
  start?: Element;
  /** The footnote whose entry this is, or the one above it if nothing shows whose it is. */
  footnoteId?: string;
  /** Someone copied the whole entry of that footnote. */
  isCopy?: boolean;
  blocks: Element[];
}

/**
 * Finds where everything that people put in the previous sub doc belongs in the next one. A row with a marker goes with its
 * source. Every other row stays below the row it follows, and what is outside the rows stays in its entry.
 */
export class CarryOver {
  readonly previous: Previous;
  /** The one row of each source that is certainly its own. */
  private readonly own = new Map<string, [Element, StoredRow]>();
  /** What people put in each of those. */
  private readonly ownContent = new Map<string, AddedRow>();
  private readonly addedBelow = new Map<string, AddedRow[]>();
  private readonly around = new Map<string, Around>();
  private readonly unclear = new Set<string>();

  constructor(private readonly subDoc: SubDoc) {
    const { record, stored } = subDoc;
    this.previous = { file: stored.file, footnoteIds: record.footnotes.map(({ id }) => id), unplaced: [], unplacedScreenshots: [], bookmarked: new Map() };
    this.findOwnRows();
    for (const [id, one] of this.own) this.ownContent.set(id, this.take(one, true));
    for (const section of this.sections()) this.readSection(section);
    this.settleSplits();

    for (const [, { row, oddLines }] of stored.rows) if (oddLines.length > 0) this.addUnclear(row);
    for (const [id, [, stored]] of this.own) {
      const { fields } = this.ownContent.get(id)!.content;
      // When a field has lost its name, its words are kept, but they aren't in the field.
      const isMissing = [...record.settings.customFields, NOTES].some((name) => !fields.has(name));
      if (isMissing && stored.row.otherText.some((line) => line !== DRAWING)) this.addUnclear(stored.row);
    }
    for (const footnote of record.footnotes) {
      if (!footnote.sources.every(({ id, oldPart }) => oldPart || this.hasEveryJob(id))) this.unclear.add(headingParts(footnote)[0]);
    }
  }

  private findOwnRows(): void {
    const { record, stored } = this.subDoc;
    const isKnown = new Set(record.footnotes.flatMap(({ sources }) => sources.map(({ id }) => id)));
    const rowsOf = new Map<string, [Element, StoredRow][]>();
    for (const [element, one] of stored.rows) {
      // A copied line brings its marker with it, and the row is still the other marker's.
      const [marker, another] = one.row.markers.filter(({ isCopy }) => !isCopy);
      if (marker && !another && isKnown.has(marker.sourceId)) rowsOf.set(marker.sourceId, [...(rowsOf.get(marker.sourceId) ?? []), [element, one]]);
    }
    for (const [id, [one, another]] of rowsOf) if (!another) this.own.set(id, one!);
  }

  private sections(): Section[] {
    const { body, rows, starts } = this.subDoc.stored;
    const hasHeading = new Set([...starts.values()].map(({ footnoteId }) => footnoteId));
    const sections: Section[] = [{ blocks: [] }];
    const holdsParts = (el: Element) => /^(?:sdt|sdtContent|customXml)$/.test(el.localName!) && elements(el, "*").some((one) => rows.has(one) || starts.has(one));
    const visit = (el: Element): void => {
      if (holdsParts(el)) return childElements(el).forEach(visit);
      if (starts.has(el)) sections.push({ start: el, footnoteId: starts.get(el)!.footnoteId, blocks: [] });
      else if (!isW(el, "sectPr")) sections.at(-1)!.blocks.push(el);
    };
    childElements(body).forEach(visit);
    let above: string | undefined;
    for (const section of sections) {
      const isEntry = section.start && starts.get(section.start)!.heading !== undefined;
      if (isEntry && !section.footnoteId) {
        // Its heading was copied or typed over. The rows show whose it is, unless they were copied too.
        const sectionRows = section.blocks.flatMap((block) => this.rowsIn(block)).map(([, stored]) => stored);
        const [marked] = sectionRows.flatMap(({ row }) => row.markers.filter(({ isCopy }) => !isCopy));
        const [copied] = sectionRows.flatMap(({ row, shown }) => [...row.markers, ...shown]);
        section.footnoteId = marked && !hasHeading.has(marked.footnoteId) ? marked.footnoteId : above;
        if (!marked && copied) [section.footnoteId, section.isCopy] = [copied.footnoteId, true];
      }
      if (isEntry && !section.isCopy) above = section.footnoteId;
      for (const mark of [section.start, ...section.blocks].flatMap((block) => (block ? elements(block, "bookmarkStart") : []))) {
        if (section.footnoteId) this.previous.bookmarked.set((attr(mark, "name") ?? "").toLowerCase(), section.footnoteId);
      }
    }
    return sections;
  }

  private rowsIn = (block: Element) => (isW(block, "tbl") ? elements(block, "tr").flatMap((el): [Element, StoredRow][] => (this.subDoc.stored.rows.has(el) ? [[el, this.subDoc.stored.rows.get(el)!]] : [])) : []);

  private readSection({ start, footnoteId, isCopy, blocks }: Section): void {
    const { starts, added } = this.subDoc.stored;
    const hasHeading = new Set([...starts.values()].map((one) => one.footnoteId));
    const isSources = ([, { row, signOffTables, shown }]: [Element, StoredRow]) => row.markers.length + signOffTables.length + shown.length > 0;
    const tables = blocks.filter((block) => this.rowsIn(block).length > 0);
    const withSources = tables.filter((table) => this.rowsIn(table).some(isSources));
    // The first table is the entry's, even if everything in it was cleared. People can put more tables below it.
    const own = new Set(withSources.length > 0 || !footnoteId ? withSources : tables.slice(0, 1));

    let current = footnoteId;
    let sourceAbove = isCopy ? currentSources(this.subDoc.record.footnotes.find(({ id }) => id === footnoteId)?.sources ?? []).at(-1)?.id : undefined;
    let isBelow = isCopy ?? false;
    if (start && added.has(start)) this.place([this.headingWords(start)], current, isBelow, [start]);
    for (const block of blocks) {
      if (own.has(block)) {
        for (const [element, stored] of this.rowsIn(block)) {
          const marker = stored.row.markers.find(({ sourceId }) => this.own.get(sourceId)?.[0] === element);
          // When a heading was deleted, its rows are under the one above.
          const owner = marker && !hasHeading.has(marker.footnoteId) ? marker.footnoteId : footnoteId;
          if (marker) {
            if (owner !== current || !footnoteId) [current, sourceAbove] = [owner ?? marker.footnoteId, undefined];
            if (marker.footnoteId === current) sourceAbove = marker.sourceId;
          } else this.addRow(this.take([element, stored], false), current, sourceAbove, element);
        }
        isBelow = true;
      }
      if (footnoteId) {
        if (!own.has(block)) this.place([block], current, isBelow);
        continue;
      }
      const lines = elements(block, "p").filter((p) => !isBlank(p));
      const isPeoples = isW(block, "tbl") ? this.rowsIn(block).length > 0 || lines.every((p) => added.has(p)) : [block, ...lines].some((p) => added.has(p));
      if (isPeoples && !own.has(block)) this.place([block], undefined, false);
      else for (const p of lines.filter((one) => added.has(one))) this.placeFromIndex(p);
    }
  }

  private take([element, stored]: [Element, StoredRow], isOwnRow: boolean): AddedRow {
    const { content, changedFields } = takeContent(element, stored, this.subDoc.record.round, isOwnRow);
    const shown = new Map(stored.shown.map(({ sourceId, fields }) => [sourceId, fields]));
    for (const { sourceId, field } of changedFields) shown.set(sourceId, [...new Set([...(shown.get(sourceId) ?? []), field])]);
    return { content, signOffs: stored.row.signOffs, shown: [...shown].map(([sourceId, fields]) => ({ sourceId, fields })) };
  }

  private addRow(row: AddedRow, footnoteId: string | undefined, sourceAbove: string | undefined, element: Element): void {
    if (sourceAbove) this.addedBelow.set(sourceAbove, [...(this.addedBelow.get(sourceAbove) ?? []), row]);
    else if (footnoteId) this.aroundOf(footnoteId).added.push(row);
    else this.place(childElements(element).flatMap((cell) => childElements(cell)).filter((el) => !isW(el, "tcPr")), undefined, false);
  }

  private aroundOf(footnoteId: string): Around {
    const around = this.around.get(footnoteId) ?? { added: [], above: [], below: [], screenshotsAround: [] };
    this.around.set(footnoteId, around);
    return around;
  }

  /** Puts blocks in the entry of a footnote, or with the unplaced things. */
  private place(blocks: Element[], footnoteId: string | undefined, isBelow: boolean, storedIn = blocks): void {
    if (blocks.every(isBlank)) return;
    const screenshots = this.fingerprintsIn(storedIn);
    if (!footnoteId) {
      this.previous.unplaced.push(...blocks);
      this.previous.unplacedScreenshots.push(...screenshots);
      return;
    }
    const around = this.aroundOf(footnoteId);
    (isBelow ? around.below : around.above).push(...blocks);
    around.screenshotsAround.push(...screenshots);
  }

  private fingerprintsIn(blocks: Element[]): string[] {
    const { added, rows } = this.subDoc.stored;
    const found = blocks.flatMap((block) => [block, ...elements(block, "*")]).flatMap((el): Content[] => [added.get(el), rows.get(el)?.row].filter((one) => one !== undefined));
    return found.flatMap(({ screenshots }) => screenshots.map(({ fingerprint }) => fingerprint));
  }

  /** What someone put on the line of a heading, without the heading. */
  private headingWords(start: Element): Element {
    const { stored, record } = this.subDoc;
    const copy = withoutSettings(start);
    const cut = (words: string) => {
      const all = wordsOf(copy);
      const at = all.indexOf(words);
      // "FN 3" isn't in "FN 30".
      if (at < 0 || /^\w/.test(all.slice(at + words.length))) return false;
      cutWords(copy, at, at + words.length);
      return true;
    };
    cut(BACK_TO_INDEX);
    const { footnoteId } = stored.starts.get(start)!;
    const footnote = record.footnotes.find(({ id }) => id === footnoteId);
    const isFound = footnote && cut(headingParts(footnote).filter(Boolean).join(HEADING_GAP));
    trimWords(copy);
    return isFound || !wordsOf(copy) ? copy : explain(copy, `Someone changed this heading in round ${record.round}: `);
  }

  /** Something in a table of the index goes to the entry that its row links to. */
  private placeFromIndex(paragraph: Element): void {
    let row: Element | null = paragraph;
    while (row && !isW(row, "tr")) row = row.parentNode as Element | null;
    const linked = new Set(row ? elements(row, "hyperlink").flatMap((link) => ENTRY_BOOKMARK.exec(attr(link, "anchor") ?? "")?.[1] ?? []) : []);
    const footnoteId = linked.size === 1 ? this.previous.footnoteIds[Number([...linked][0]) - 1] : undefined;
    const copy = withoutSettings(paragraph);
    // What the tool shows in an empty cell of the index.
    if (wordsOf(copy).startsWith(NONE)) cutWords(copy, 0, wordsOf(copy).length - wordsOf(copy).slice(NONE.length).trimStart().length);
    this.place([explain(copy, `Someone put this in the index in round ${this.subDoc.record.round}: `)], footnoteId, false, [paragraph]);
  }

  private addUnclear = ({ heading }: Content) => this.unclear.add(nameIn(heading));
  private hasEveryJob = (id: string) => JOBS.every((job) => this.own.get(id)?.[1].row.signOffs.some((one) => one.job === job));

  /** Where a sign-off is missing, it has the one the tool wrote, so that nobody's assignment is lost. One that was moved isn't missing. */
  contentOf(source: RecordedSource): Required<Pick<EntrySource, "signOffs" | "content" | "added">> {
    const { signOffs, content } = this.ownContent.get(source.id) ?? { signOffs: [], content: { ...NO_CONTENT, prompt: MISSING_PROOF } };
    const missing = this.writtenIn(source).filter((one) => !signOffs.some(({ job }) => job === one.job) && !this.isMoved(source, one));
    return { signOffs: [...signOffs, ...missing], content, added: this.addedBelow.get(source.id) ?? [] };
  }

  private writtenIn = ({ cc, qc, signOffs }: RecordedSource): SignOff[] => signOffs ?? [...toSignOff(this.subDoc.record.round, "CC", cc), ...toSignOff(this.subDoc.record.round, "QC", qc)];

  /** Whether a finished sign-off of an old part is in another row of its entry now. People can have the same one in several rows, so it counts them. */
  private isMoved({ id, oldPart }: RecordedSource, signOff: SignOff): boolean {
    if (!oldPart || !isDone(signOff)) return false;
    const { round, job, name, date } = signOff;
    const countIn = (signOffs: SignOff[]) => signOffs.filter((one) => one.round === round && one.job === job && one.name === name && one.date === date).length;
    const { id: footnoteId, sources, added } = this.subDoc.record.footnotes.find((one) => one.sources.some((source) => source.id === id))!;
    const rows = [...(this.around.get(footnoteId)?.added ?? []), ...sources.flatMap((source) => [this.ownContent.get(source.id) ?? [], this.addedBelow.get(source.id) ?? []].flat())];
    const now = rows.reduce((sum, row) => sum + countIn(row.signOffs), 0);
    // As many as the tool wrote in all the rows: then this one is only somewhere else.
    return now >= sources.reduce((sum, source) => sum + countIn(this.writtenIn(source)), countIn(added?.signOffs ?? []));
  }

  /**
   * The rows of a source that people split, as if each were a source: what it has of the BTL part, and where that starts there. It gives
   * nothing if the rows don't have the whole part between them, cut only between citations, or if another row shows the source too.
   */
  splitRows(source: RecordedSource): (Pick<Required<EntrySource>, "signOffs" | "content" | "added"> & { start: number; end: number; isOwn: boolean })[] | undefined {
    const { signOffs, content, added } = this.contentOf(source);
    const partOf = (row: Pick<AddedRow, "content">) => row.content.parts.find(({ sourceId }) => sourceId === source.id);
    if (!partOf({ content })) return undefined;
    const everyRow = [...[...this.around.values()].flatMap((around) => around.added), ...[...this.addedBelow.values()].flat()];
    if (everyRow.some((row) => row.shown.some(({ sourceId }) => sourceId === source.id) && !(added.includes(row) && partOf(row)))) return undefined;

    const rows = [{ signOffs, content, added: [] as AddedRow[], isOwn: true }];
    for (const row of added) {
      if (partOf(row)) rows.push({ signOffs: row.signOffs, content: row.content, added: [], isOwn: false });
      else rows.at(-1)!.added.push(row);
    }
    let end = 0;
    const units = splitAtSemicolons(source.text).map((text) => ({ start: end, end: (end += text.length) }));
    const words = wordsIn(source.text);
    const found = rows.map((row) => {
      const { start, words: left } = partOf(row)!;
      const own = units.filter((unit) => words.some((word) => unit.start <= word.start && word.end <= unit.end && start <= word.start && word.end <= start + left.length));
      return { ...row, units: own, start: own[0]?.start ?? 0, end: own.at(-1)?.end ?? 0, from: start, to: start + left.length };
    });
    const isWhole = found.every(({ start, end, from, to, units: own }) => own.length > 0 && words.every((word) => word.start < start || word.end > end || (from <= word.start && word.end <= to)));
    if (!isWhole || found.flatMap((one) => one.units).length !== units.length || !units.every((unit) => found.filter((one) => one.units.includes(unit)).length === 1)) return undefined;
    return found
      .sort((a, b) => a.start - b.start)
      .map(({ signOffs, content, added, start, end, isOwn }) => ({
        signOffs,
        added,
        start,
        end,
        isOwn,
        content: {
          ...content,
          parts: content.parts.filter(({ sourceId }) => sourceId !== source.id),
          marks: content.marks.map((mark) => (mark.field === "BTL part" ? { ...mark, start: mark.start - start } : mark)),
        },
      }));
  }

  /** Whether a source has a row of its own. */
  hasRow = (id: string) => this.own.has(id);

  /** Whether another row shows a source, or follows its row. */
  isUsed(id: string): boolean {
    const added = [...[...this.around.values()].flatMap((around) => around.added), ...[...this.addedBelow.values()].flat()];
    return this.addedBelow.has(id) || added.some(({ shown }) => shown.some(({ sourceId }) => sourceId === id));
  }

  /** Where someone left only some of a part of the BTL, the row shows the whole part and their line, unless other rows have the rest. */
  private settleSplits(): void {
    const added = [...[...this.around.values()].flatMap((around) => around.added), ...[...this.addedBelow.values()].flat()];
    const rows = [...this.ownContent.values(), ...added];
    const decided = rows.map((row) => row.content.parts.map((part) => ({ part, isSplit: this.isSplit(part, row) })));
    rows.forEach(({ content }, i) => {
      content.parts = decided[i]!.flatMap(({ part, isSplit }) => (isSplit ? [part] : []));
      content.aboveSignOffs.unshift(...decided[i]!.flatMap(({ part, isSplit }) => (isSplit ? [] : part.lines)));
    });
  }

  /**
   * Whether the rows in the source's entry with only some of its part of the BTL have all of it together. One with the whole
   * part shows nothing: the shorter line in another can be someone's correction, which mustn't look like the draft's text.
   */
  private isSplit({ sourceId }: PartOfBtl, row: AddedRow): boolean {
    const { id, sources } = this.subDoc.record.footnotes.find((one) => one.sources.some((source) => source.id === sourceId))!;
    const own = this.ownContent.get(sourceId);
    const added = [...(this.around.get(id)?.added ?? []), ...sources.flatMap((source) => this.addedBelow.get(source.id) ?? [])];
    const all = wordsIn(sources.find((source) => source.id === sourceId)!.text.trim());
    const isCovered = all.map(() => false);
    /** Covers the first place with these words that no other row has. */
    const cover = (some: string) => {
      const looked = wordsIn(some);
      const at = all.findIndex((_, i) => looked.length > 0 && looked.every(({ word }, k) => all[i + k]?.word === word) && isCovered.slice(i, i + looked.length).includes(false));
      if (at >= 0) isCovered.fill(true, at, at + looked.length);
    };
    const typed: string[] = [];
    for (const one of new Set([own, row, ...added])) one?.content.parts.filter((part) => part.sourceId === sourceId).forEach(({ words }) => cover(words));
    for (const { content } of added) typed.push(...[...content.aboveSignOffs, ...content.belowSignOffs].flatMap((block) => (isW(block, "p") ? [block] : elements(block, "p"))).map(wordsOf));
    typed.forEach(cover);
    // Someone can also type more beside the rest of it. A single word could be there by chance.
    const lines = typed.map((line) => ` ${wordsIn(line).map(({ word }) => word).join(" ")} `);
    const gaps = all.map(({ word }, i) => (isCovered[i] ? "|" : word)).join(" ").split("|").map((gap) => gap.trim()).filter(Boolean);
    return gaps.every((gap) => gap.includes(" ") && lines.some((line) => line.includes(` ${gap} `)));
  }

  aroundRows(footnote: RecordedFootnote): Around {
    const { added, above, below, screenshotsAround } = this.aroundOf(footnote.id);
    return { added, above: trimBlanks(above), below: trimBlanks(below), screenshotsAround };
  }

  warnings(): string[] {
    const { record, stored } = this.subDoc;
    // In the order of the entries, then anything that isn't in one.
    const inOrder = (names: Set<string>) => {
      const known = record.footnotes.map((footnote) => headingParts(footnote)[0]).filter((name) => names.has(name));
      return [...new Set([...known, ...names])].join(", ");
    };
    const warnings: string[] = [];
    if (this.unclear.size > 0) {
      warnings.push(
        `The tool wasn't certain about every sign-off and custom field in the round ${record.round} sub doc. Compare these entries with it, because ` +
          `some may be missing or out of date: ${inOrder(this.unclear)}.`,
      );
    }
    if (this.previous.unplaced.length > 0) {
      warnings.push("Some things that people put outside the entries are under “Unplaced” at the end of the new sub doc. Someone has to move them to their entries.");
    }
    if (stored.pageWords.length > 0) {
      warnings.push(`Words in the header or footer of the round ${record.round} sub doc's pages aren't carried over: ${stored.pageWords.map((words) => `“${words}”`).join(", ")}.`);
    }
    if (stored.commentedHeadings.length > 0) {
      warnings.push(`Sub doc comments aren't carried over. Look at the ones in the round ${record.round} sub doc: ${inOrder(new Set(stored.commentedHeadings.map(nameIn)))}.`);
    }
    return warnings;
  }
}

const nameIn = (heading: string) => heading.split(HEADING_GAP)[0] || "text outside the entries";

/** A copy of a paragraph that looks like normal text, wherever it was. */
function withoutSettings(paragraph: Element): Element {
  const copy = paragraph.cloneNode(true) as Element;
  const settings = findW(copy, "pPr");
  if (settings) copy.removeChild(settings);
  return copy;
}
