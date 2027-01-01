import type { Element } from "@xmldom/xmldom";
import { unwrap } from "./accept-changes";
import { ENTRY_BOOKMARK } from "./bookmarks";
import { cutWords, explain, isBlank, trimWords, wordsOf } from "./edit-paragraph";
import { NO_CONTENT, oneSpace, type AddedRow, type Entry, type EntrySource, type PartOfBtl, type RowContent } from "./entry";
import { addDamage, describeDamage, missingScreenshots, type Damage } from "./damage";
import { BACK_TO_INDEX, EARLIER_WORDS, HEADING_GAP, headingParts, MISSING_PROOF, nameInHeading, NOTES, OLD_PROMPTS, SECTIONS, sourceName, UNPLACED } from "./entry-fields";
import { NONE } from "./index-page";
import { isDeleted } from "./labels";
import { readHeadingBookmark, type SourceIds } from "./markers";
import { currentSources, type RecordedFootnote, type RecordedSource } from "./record";
import { isDone, writtenSignOffs, type SignOff } from "./sign-offs";
import { findGoneSignOffs, type GoneSignOffs } from "./sign-off-lines";
import { cellsIn, closest } from "./nested-rows";
import { splitAtSemicolons } from "./sources";
import { blocksIn, isToolLink, takeContent, trimBlanks } from "./sourcing";
import { commentMarks, type PlacedComment, type SubDocComments } from "./sub-doc-comments";
import { DRAWING, type Content, type StoredRow, type SubDoc, type SubDocRow } from "./sub-doc-reader";
import { attr, childElements, elements, findW, isW, valOf, W, type WordFile } from "./word-file";
import { wordsIn } from "./words";

/** What people put in the previous sub doc outside its entries, and what it takes to copy anything from it. */
export interface Previous {
  file: WordFile;
  toolVersion: string;
  /** The footnotes that the links in it go to, by the number in the name of each entry's bookmark. */
  footnoteIds: string[];
  unplaced: Element[];
  unplacedScreenshots: string[];
  /** The footnote whose entry each of people's own bookmarks is in, by its name in small letters. */
  bookmarked: Map<string, string>;
  /** Only bookmarks on identified entry headings may be redirected to a new heading. */
  headingTargets: Map<Element, string>;
  comments: SubDocComments;
}

type Around = Required<Pick<Entry, "added" | "above" | "below" | "screenshotsAround">>;

/** A part of the sub doc from one heading to the next. The index is the first one. */
interface Section {
  start?: Element;
  /** The footnote whose entry this is, or the one above it if nothing shows whose it is. */
  footnoteId?: string;
  /** Someone copied the whole entry of that footnote. */
  isCopy?: boolean;
  /** The part for unplaced things of an earlier round. */
  isUnplaced?: boolean;
  blocks: Element[];
}

/** A row of an entry, or something outside the rows. */
interface Step {
  block: Element;
  /** The row, with the source it is certainly the own row of. */
  row?: { element: Element; stored: StoredRow; own?: SourceIds };
}

/** Where something without a marker belongs. When it can be for any of several footnotes, it is for none of them. */
type Owner = { footnoteId?: string; candidates?: string[] };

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
  /** One stable placeholder per source whose own row is missing, so later lookups match it. */
  private readonly missingContent = new Map<string, RowContent>();
  private readonly addedBelow = new Map<string, AddedRow[]>();
  private readonly around = new Map<string, Around>();
  private readonly unclear = new Set<string>();
  private readonly damage: Damage = {};
  /** What the lead knows each row by: the name of its entry, or of each that it can be for. */
  private readonly rowNames = new Map<SubDocRow, string>();
  /** Where each row goes in the new sub doc: to the entry of a footnote, as a row or as it is, or under "Unplaced". */
  private readonly placeOf = new Map<SubDocRow, { footnoteId?: string; isRow: boolean }>();
  private readonly gone?: GoneSignOffs;
  /** Old parts of a BTL without an own row that come back, because nobody shows that they were placed. */
  private readonly keptOldParts = new Set<string>();
  /** The names of the old parts whose rows someone deleted, by source. What is in them doesn't come back. */
  private readonly deletedOldParts = new Map<string, string>();
  /** The footnotes with a row that was an old part's, before someone emptied its left side. */
  private readonly emptiedOldParts = new Set<string>();
  /** The footnotes that a row without any marker can be for. */
  private readonly unidentified = new Set<string>();
  /** The footnotes that still have a heading, and whether there are rows below it. */
  private readonly headings = new Map<string, { hasRows: boolean }>();

  constructor(private readonly subDoc: SubDoc) {
    const { record, stored } = subDoc;
    this.previous = { file: stored.file, toolVersion: record.toolVersion, footnoteIds: record.footnotes.map(({ id }) => id), unplaced: [], unplacedScreenshots: [], bookmarked: new Map(), headingTargets: new Map(), comments: stored.comments };
    if (subDoc.isRecordLost) {
      this.keepEverything();
      return;
    }
    this.findHeadingTargets();
    this.findOwnRows();
    for (const [id, one] of this.own) this.ownContent.set(id, this.take(one, true));
    const sections = this.sections();
    for (const section of sections) this.readSection(section);
    this.settleSplits();
    this.findDamage();

    for (const [element, { row, oddLines, signOffTable }] of stored.rows) {
      const isInTable = signOffTable !== undefined && closest(signOffTable, "tr") !== element;
      if (oddLines.length > 0 || isInTable) this.addUnclear(row);
    }
    for (const element of stored.nestedRows) {
      const { row } = stored.rows.get(element) ?? {};
      if (row && this.placeOf.get(row)?.isRow) addDamage(this.damage, "nestedRows", this.nameOfRow(row));
    }
    for (const [id, [, stored]] of this.own) {
      const { fields } = this.ownContent.get(id)!.content;
      // When a field has lost its name, its words are kept, but they aren't in the field.
      const isMissing = [...record.settings.customFields, NOTES].some((name) => !fields.has(name));
      if (isMissing && stored.row.otherText.some((line) => line !== DRAWING)) this.addUnclear(stored.row);
    }
    this.gone = this.readGoneSignOffs();
    for (const footnote of record.footnotes) this.describeGoneSignOffs(footnote);
  }

  /**
   * Without the record, nothing shows what the tool wrote and what people did. So everything that was in the file stays
   * together, and none of it looks like a part of the new sub doc.
   */
  private keepEverything(): void {
    const { stored, record } = this.subDoc;
    const isAboutText = (block: Element) => isW(block, "p") && [...SECTIONS.map(({ about }) => about), ...EARLIER_WORDS].includes(wordsOf(block).trim());
    for (const block of childElements(stored.body)) {
      if (isW(block, "sectPr") || isAboutText(block)) continue;
      const copy = block.cloneNode(true) as Element;
      for (const link of elements(copy, "hyperlink")) if (isToolLink(link)) unwrap(link);
      for (const p of [copy, ...elements(copy, "p")].filter((el) => isW(el, "p") && /^Heading/.test(valOf(findW(el, "pPr"), "pStyle") ?? ""))) {
        p.removeChild(findW(p, "pPr")!);
        const at = wordsOf(p).lastIndexOf(BACK_TO_INDEX);
        if (at >= 0) cutWords(p, at, at + BACK_TO_INDEX.length);
        if (!isBlank(p)) explain(p, `Heading in round ${record.round}: `);
      }
      this.place([copy], undefined, false, [block]);
    }
  }

  /** Without the record, only the new draft shows which comments came from the article. It also says more about the ones that an older version recorded. */
  sortCommentsBy(placed: PlacedComment[]): void {
    const { isOlder, entryOf } = this.previous.comments;
    if (!isOlder && !this.subDoc.isRecordLost) return;
    this.previous.comments = { ...this.subDoc.stored.commentsByDraft({ placed, entryOf }), entryOf: this.subDoc.isRecordLost ? new Map() : entryOf };
  }

  private findDamage(): void {
    const { record, stored } = this.subDoc;
    const isSeen = new Set([...stored.rows.values()].flatMap(({ row }) => row.markers.map(({ sourceId }) => sourceId)));
    for (const { row, shown } of stored.rows.values()) if (row.markers.length === 0) shown.forEach(({ sourceId }) => isSeen.add(sourceId));
    for (const footnote of record.footnotes) {
      const name = headingParts(footnote)[0];
      if (!this.headings.has(footnote.id)) {
        const isGone = !this.unidentified.has(footnote.id) && !footnote.sources.some(({ id }) => this.own.has(id) || isSeen.has(id));
        addDamage(this.damage, isGone ? "entries" : "headings", name);
        if (isGone) {
          for (const { id, oldPart } of footnote.sources) if (oldPart) this.keptOldParts.add(id);
          continue;
        }
      }
      const isAllGone = !footnote.sources.some(({ id }) => this.own.has(id) || isSeen.has(id));
      footnote.sources.forEach(({ id, oldPart }, i) => {
        const part = sourceName(footnote, i);
        const own = this.own.get(id)?.[1];
        if (!own) {
          // Someone who placed what still fits of an old part deletes its row. Only what is nowhere else then is worth a word.
          if (oldPart && !isSeen.has(id) && !isAllGone && !this.emptiedOldParts.has(footnote.id)) return this.deletedOldParts.set(id, part);
          if (oldPart) this.keptOldParts.add(id);
          const isMissing = !isSeen.has(id) && !this.unidentified.has(footnote.id);
          return addDamage(this.damage, isMissing ? "missingRows" : "unclearRows", part + this.whereElse(id, name));
        }
        const isSplit = this.ownContent.get(id)!.content.parts.length > 0;
        if (own.missingLines.some(({ field, ids }) => ids.sourceId === id && (field !== "BTL part" || !isSplit))) addDamage(this.damage, "edits", name);
      });
    }
  }

  /** Where the rows of a source without an own row are, if that isn't its own entry. */
  private whereElse(sourceId: string, ownName: string): string {
    const rows = [...this.subDoc.stored.rows.values()].filter(({ row, shown }) => [...row.markers, ...shown].some((one) => one.sourceId === sourceId));
    const names = new Set(rows.map(({ row }) => this.placeOf.get(row)?.footnoteId).map((id) => (id ? this.nameOf(id) : "“Unplaced”")));
    return names.size > 0 && !names.has(ownName) ? ` (now in ${[...names].join(" and ")})` : "";
  }

  /** What was in a deleted row of an old part and is nowhere in the sub doc now, in words. */
  private goneWithOldPart({ id, notes }: RecordedSource, hasLostScreenshot: boolean): string[] {
    const lines = elements(this.subDoc.stored.body, "p").map((p) => oneSpace(wordsOf(p)));
    const signOffs = (this.gone!.notMoved.get(id) ?? []).map(({ signOff }) => inWords(signOff));
    const isGone = notes?.some((note) => !lines.some((line) => line.includes(note)));
    return [...(hasLostScreenshot ? ["a screenshot"] : []), ...(isGone ? ["notes"] : []), ...signOffs, ...(notes ? [] : ["notes, if there were any"])];
  }

  private writtenIn = (source: RecordedSource) => writtenSignOffs(source, this.subDoc.record.round);

  /** Only after every row has its place, because it can have moved. */
  private readGoneSignOffs(): GoneSignOffs {
    const { record, rows, stored } = this.subDoc;
    const lines = [...rows.flatMap((row) => row.signOffs.map((signOff) => ({ signOff, row }))), ...[...stored.rows.values()].flatMap(({ row, extraTables }) => extraTables.flatMap(({ signOffs }) => signOffs.map((signOff) => ({ signOff, row, isExtra: true })))), ...stored.looseSignOffs.map((signOff) => ({ signOff }))];
    return findGoneSignOffs(lines, {
      footnotes: record.footnotes,
      writtenIn: (source) => this.writtenIn(source),
      ownRow: (sourceId) => this.own.get(sourceId)?.[1].row,
      entryOf: (row) => this.placeOf.get(row)?.footnoteId,
    });
  }

  private describeGoneSignOffs(footnote: RecordedFootnote): void {
    const say = (kind: keyof Damage, name: string, some: { signOff: SignOff }[]) => {
      const words = some.map(({ signOff }) => inWords(signOff));
      if (some.length > 0) addDamage(this.damage, kind, `${name}: ${words.join(" and ")}`);
    };
    footnote.sources.forEach(({ id }, i) => {
      const restored = this.gone!.restored.get(id) ?? [];
      say("restored", sourceName(footnote, i), restored.filter(({ isElsewhere }) => !isElsewhere));
      say("pastedSignOffs", sourceName(footnote, i), this.gone!.pasted.get(id) ?? []);
      say("restoredMaybeMoved", sourceName(footnote, i), restored.filter(({ isElsewhere }) => isElsewhere));
    });
    const added = this.gone!.added.get(footnote.id) ?? [];
    for (const [kind, fate] of [["lostSignOffs", "gone"], ["lostCopies", "copyGone"], ["unsureSignOffs", "unsure"]] as const) {
      say(kind, headingParts(footnote)[0], added.filter((one) => one.fate === fate));
    }
  }

  /** Redirect only bookmarks that identify one heading. A range across entries is not a heading link. */
  private findHeadingTargets(): void {
    const { stored } = this.subDoc;
    const starts = new Map(elements(stored.body, "bookmarkStart").map((mark) => [attr(mark, "id"), mark]));
    for (const [heading, { footnoteId }] of stored.starts) {
      if (!footnoteId) continue;
      const parts = elements(heading, "*");
      const ends = parts.filter((el) => isW(el, "bookmarkEnd"));
      const candidates: Element[] = [];
      for (const end of ends) {
        const mark = starts.get(attr(end, "id"));
        if (!mark) continue;
        const name = attr(mark, "name");
        const id = readHeadingBookmark(name);
        if (id && id !== footnoteId) {
          // Two headings pasted into one paragraph do not identify a single entry.
          candidates.length = 0;
          break;
        }
        const at = parts.indexOf(mark);
        if (at >= 0 && at < parts.indexOf(end)) candidates.push(mark);
        else if (at < 0) {
          // Word can move an entry bookmark's start into a pasted row directly above the heading.
          const position = ENTRY_BOOKMARK.exec(name ?? "")?.[1];
          if (!position || this.previous.footnoteIds[Number(position) - 1] !== footnoteId || !closest(mark, "tr")) continue;
          let above = heading.previousSibling as Element | null;
          while (above && above.nodeType !== 1) above = above.previousSibling as Element | null;
          if (above && isW(above, "tbl") && elements(above, "bookmarkStart").includes(mark)) candidates.push(mark);
        }
      }
      for (const mark of candidates) this.previous.headingTargets.set(mark, footnoteId);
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
      if (starts.has(el)) sections.push({ start: el, footnoteId: starts.get(el)!.footnoteId, isUnplaced: starts.get(el)!.title === UNPLACED.title, blocks: [] });
      else if (!isW(el, "sectPr")) sections.at(-1)!.blocks.push(el);
    };
    childElements(body).forEach(visit);
    let above: string | undefined;
    for (const section of sections) {
      const isEntry = section.start && starts.get(section.start)!.heading !== undefined;
      if (isEntry && !section.footnoteId) {
        // Its heading was copied or typed over. The rows show whose it is, unless they were copied too.
        const sectionRows = section.blocks.flatMap((block) => this.rowsIn(block)).map(([, stored]) => stored);
        // Rows from another article's sub doc can have the IDs of other footnotes, or ones that this sub doc doesn't have.
        const known = new Map(this.subDoc.record.footnotes.map((footnote) => [footnote.id, headingParts(footnote)[0]]));
        const [marked] = sectionRows.flatMap(({ row }) => row.markers.filter(({ isCopy, footnoteId }) => !isCopy && known.has(footnoteId)));
        const heading = starts.get(section.start!)!.heading!;
        const [copied] = sectionRows.flatMap(({ row, shown }) => [...shown, ...row.markers.filter(({ footnoteId }) => known.get(footnoteId) === nameInHeading(heading))]);
        section.footnoteId = marked && !hasHeading.has(marked.footnoteId) ? marked.footnoteId : above;
        // A heading that only lost its hidden bookmark is still there.
        const expected = this.subDoc.record.footnotes.find(({ id }) => id === section.footnoteId);
        const isWhole = expected && headingParts(expected).filter(Boolean).join(HEADING_GAP) === heading;
        if (marked && isWhole) this.headings.set(expected.id, { hasRows: true });
        if (!marked && copied) {
          [section.footnoteId, section.isCopy] = [copied.footnoteId, true];
          addDamage(this.damage, "copies", this.nameOf(copied.footnoteId));
        } else if (!marked && sectionRows.length > 0) {
          // Nothing shows which entry this is, or was.
          section.footnoteId = undefined;
          sectionRows.forEach(({ row }) => addDamage(this.damage, "unplacedRows", nameIn(row.heading)));
        }
      } else if (isEntry && !starts.get(section.start!)!.isEmptied) this.headings.set(section.footnoteId!, { hasRows: section.blocks.some((block) => this.rowsIn(block).length > 0) });
      if (isEntry && !section.isCopy) above = section.footnoteId ?? above;
      for (const mark of [section.start, ...section.blocks].flatMap((block) => (block ? elements(block, "bookmarkStart") : []))) {
        if (section.footnoteId) this.previous.bookmarked.set((attr(mark, "name") ?? "").toLowerCase(), section.footnoteId);
      }
    }
    return sections;
  }

  private rowsIn = (block: Element) => (isW(block, "tbl") ? elements(block, "tr").flatMap((el): [Element, StoredRow][] => (this.subDoc.stored.rows.has(el) ? [[el, this.subDoc.stored.rows.get(el)!]] : [])) : []);

  private readSection(section: Section): void {
    const { start, footnoteId, isCopy, isUnplaced, blocks } = section;
    const { added } = this.subDoc.stored;
    const ownOf = (element: Element, { row }: StoredRow) => row.markers.find(({ sourceId }) => this.own.get(sourceId)?.[0] === element);
    const isSources = ([element, stored]: [Element, StoredRow]) =>
      isUnplaced ? ownOf(element, stored) !== undefined : stored.row.markers.length + +(stored.signOffTable !== undefined) + stored.extraTables.length + stored.shown.length > 0;
    const tables = blocks.filter((block) => this.rowsIn(block).length > 0);
    const withSources = tables.filter((table) => this.rowsIn(table).some(isSources));
    // The first table is the entry's, even if everything in it was cleared. People can put more tables below it.
    const own = new Set(withSources.length > 0 || !footnoteId ? withSources : tables.slice(0, 1));

    for (const block of [start, ...blocks]) if (block) this.locateComments(block, footnoteId);
    if (start && added.has(start)) this.place([this.headingWords(start)], footnoteId, isCopy ?? false, [start]);
    const steps = blocks.flatMap((block): Step[] => (own.has(block) ? this.rowsIn(block).map(([element, stored]) => ({ block, row: { element, stored, own: ownOf(element, stored) } })) : [{ block }]));
    // Word joins the index's last table to the first entry's when nothing is left between them.
    for (const table of own) {
      const lines = elements(table, "p").filter((p) => added.has(p) && !this.rowsIn(table).some(([row]) => elements(row, "p").includes(p)));
      lines.forEach((p) => this.placeFromIndex(p));
    }
    let above: SourceIds | undefined;
    let copiedFrom = isCopy ? currentSources(this.subDoc.record.footnotes.find(({ id }) => id === footnoteId)?.sources ?? []).at(-1)?.id : undefined;
    const isBelow = (at: number) => isCopy || steps.slice(0, at).some(({ row }) => row);
    steps.forEach(({ block, row }, at) => {
      if (row?.own) {
        above = row.own;
        this.locateComments(row.element, above.footnoteId);
        copiedFrom = undefined;
        this.rowNames.set(row.stored.row, this.nameOf(above.footnoteId));
        this.placeOf.set(row.stored.row, { footnoteId: above.footnoteId, isRow: true });
        if (above.footnoteId !== footnoteId && this.headings.has(above.footnoteId)) addDamage(this.damage, "movedRows", this.nameOf(above.footnoteId));
        return;
      }
      const owner = this.ownerOf(steps, at, above?.footnoteId, section);
      if (row) {
        const taken = this.take([row.element, row.stored], false);
        const isUnknown = taken.shown.length === 0 && row.stored.row.markers.length === 0;
        if (isUnknown) for (const id of owner.candidates ?? [owner.footnoteId]) if (id) {
          this.unidentified.add(id);
          const words = elements(row.element, "p").map((p) => wordsOf(p).trim());
          if (OLD_PROMPTS.some((prompt) => words.includes(prompt))) this.emptiedOldParts.add(id);
        }
        const shown = owner.candidates?.find((id) => taken.shown.some(({ sourceId }) => this.footnoteOf(sourceId)?.id === id));
        const belongsTo = shown ?? owner.footnoteId;
        const names = belongsTo ? [this.nameOf(belongsTo)] : (owner.candidates ?? []).map((id) => this.nameOf(id));
        if (names.length > 0) this.rowNames.set(row.stored.row, names.join(" or "));
        if (belongsTo) this.placeOf.set(row.stored.row, { footnoteId: belongsTo, isRow: true });
        if (belongsTo) this.locateComments(row.element, belongsTo);
        if (belongsTo) this.addRow(taken, belongsTo, copiedFrom ?? (above?.footnoteId === belongsTo ? above.sourceId : undefined));
        else {
          const inCells = childElements(row.element).flatMap(cellsIn).flatMap(blocksIn);
          if (names.length > 0) addDamage(this.damage, "unplacedRows", names.join(" or "));
          this.placeBetween(inCells, owner, [row.element]);
        }
      } else if (footnoteId || above) {
        if (owner.footnoteId) this.place([block], owner.footnoteId, isBelow(at));
        else this.placeBetween([block], owner);
      } else {
        const lines = elements(block, "p").filter((p) => !isBlank(p));
        const isPeoples = isW(block, "tbl") ? this.rowsIn(block).length > 0 || lines.every((p) => added.has(p)) : [block, ...lines].some((p) => added.has(p));
        // A table here can also be what is left of the first entry.
        if (isPeoples && isW(block, "tbl") && !isUnplaced) this.vanishedFrom(0).forEach((id) => this.unidentified.add(id));
        if (isPeoples) this.place([block], undefined, false);
        else for (const p of lines.filter((one) => added.has(one))) this.placeFromIndex(p);
      }
    });
  }

  /** Someone moved a row to the entry of another footnote, and its own entry is still there. */
  private isGuest = (footnoteId: string, host: string | undefined) => footnoteId !== host && (this.headings.get(footnoteId)?.hasRows ?? false);

  /**
   * Whose something without a marker is: what is above and below it shows that, unless a heading is missing there. The
   * one above is the last source's row, or else the heading.
   */
  private ownerOf(steps: Step[], at: number, above: string | undefined, { footnoteId: host, isCopy }: Section): Owner {
    if (isCopy) return { footnoteId: host };
    const isRow = steps[at]!.row !== undefined;
    const idsBelow = steps.slice(at + 1).flatMap(({ row }) => row?.own?.footnoteId ?? []);
    const isAboveGuest = above !== undefined && this.isGuest(above, host);
    const from = above === undefined || (isAboveGuest && !isRow) ? host : above;
    if (from !== undefined && idsBelow[0] === from) return { footnoteId: from };
    const base = isAboveGuest || (from !== undefined && from !== host && this.headings.has(from)) ? host : from;
    const next = idsBelow.find((id) => !this.isGuest(id, host));
    const place = this.subDoc.record.footnotes.findIndex(({ id }) => id === base);
    const vanished = next !== undefined && next === base ? [] : this.vanishedFrom(place + 1);
    const candidates = new Set([from, ...vanished, next ?? (vanished.length > 0 ? undefined : base)].flatMap((id) => id ?? []));
    return candidates.size === 1 && candidates.has(from!) ? { footnoteId: from } : { candidates: [...candidates] };
  }

  /** The footnotes from this place on that have neither a heading nor a row of their own, so that what is left of them can be here. */
  private vanishedFrom(at: number): string[] {
    const { footnotes } = this.subDoc.record;
    const isAfterTitle = at > 0 && footnotes[at] && isDeleted(footnotes[at]) !== isDeleted(footnotes[at - 1]!);
    const rest = isAfterTitle ? [] : footnotes.slice(at);
    const end = rest.findIndex((one) => isDeleted(one) !== isDeleted(rest[0]!) || this.headings.has(one.id) || one.sources.some(({ id }) => this.own.has(id)));
    return rest.slice(0, end < 0 ? undefined : end).map(({ id }) => id);
  }

  private placeBetween(blocks: Element[], { candidates = [] }: Owner, storedIn = blocks): void {
    if (blocks.every(isBlank)) return;
    if (candidates.length > 0) {
      const paragraph = this.subDoc.stored.body.ownerDocument!.createElementNS(W, "w:p");
      const names = candidates.map((id) => this.nameOf(id)).join(" or ");
      this.previous.unplaced.push(explain(paragraph, `This can be from ${names}, because a heading was missing or a row was moved in round ${this.subDoc.record.round}:`));
    }
    this.place(blocks, undefined, false, storedIn);
  }

  private footnoteOf = (sourceId: string) => this.subDoc.record.footnotes.find(({ sources }) => sources.some(({ id }) => id === sourceId));
  private nameOf(footnoteId: string | undefined): string {
    const footnote = this.subDoc.record.footnotes.find(({ id }) => id === footnoteId);
    return footnote ? headingParts(footnote)[0] : "text outside the entries";
  }

  private take([element, stored]: [Element, StoredRow], isOwnRow: boolean): AddedRow {
    const { content, changedFields } = takeContent(element, stored, this.subDoc.record.round, isOwnRow);
    const shown = new Map(stored.shown.map(({ sourceId, fields }) => [sourceId, fields]));
    for (const { sourceId, field } of changedFields) shown.set(sourceId, [...new Set([...(shown.get(sourceId) ?? []), field])]);
    return { content, signOffs: stored.row.signOffs, shown: [...shown].map(([sourceId, fields]) => ({ sourceId, fields })) };
  }

  private addRow(row: AddedRow, footnoteId: string, sourceAbove: string | undefined): void {
    if (sourceAbove) this.addedBelow.set(sourceAbove, [...(this.addedBelow.get(sourceAbove) ?? []), row]);
    else this.aroundOf(footnoteId).added.push(row);
  }

  private aroundOf(footnoteId: string): Around {
    const around = this.around.get(footnoteId) ?? { added: [], above: [], below: [], screenshotsAround: [] };
    this.around.set(footnoteId, around);
    return around;
  }

  /** Notes whose entry the comments on something are in. One in a table of the index is for the footnote on its line. */
  private locateComments(root: Element, footnoteId: string | undefined): void {
    for (const { el, id } of commentMarks(root)) {
      const owner = footnoteId ?? this.linkedFrom(el);
      if (owner) this.previous.comments.entryOf.set(id, owner);
      else this.previous.comments.entryOf.delete(id);
    }
  }

  /** Puts blocks in the entry of a footnote, or with the unplaced things. */
  private place(blocks: Element[], footnoteId: string | undefined, isBelow: boolean, storedIn = blocks): void {
    storedIn.forEach((block) => this.locateComments(block, footnoteId));
    if (blocks.every(isBlank)) return;
    const { rows } = this.subDoc.stored;
    for (const el of storedIn.flatMap((block) => [block, ...elements(block, "tr")])) if (rows.has(el)) this.placeOf.set(rows.get(el)!.row, { footnoteId, isRow: false });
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

  /** The one footnote that the row of something in a table of the index links to. */
  private linkedFrom(el: Element): string | undefined {
    let row: Element | null = el;
    while (row && !isW(row, "tr")) row = row.parentNode as Element | null;
    const linked = new Set(row ? elements(row, "hyperlink").flatMap((link) => ENTRY_BOOKMARK.exec(attr(link, "anchor") ?? "")?.[1] ?? []) : []);
    return linked.size === 1 ? this.previous.footnoteIds[Number([...linked][0]) - 1] : undefined;
  }

  /** Something in a table of the index goes to the entry that its row links to. */
  private placeFromIndex(paragraph: Element): void {
    const footnoteId = this.linkedFrom(paragraph);
    const copy = withoutSettings(paragraph);
    // What the tool shows in an empty cell of the index.
    if (wordsOf(copy).startsWith(NONE)) cutWords(copy, 0, wordsOf(copy).length - wordsOf(copy).slice(NONE.length).trimStart().length);
    this.place([explain(copy, `Someone put this in the index in round ${this.subDoc.record.round}: `)], footnoteId, false, [paragraph]);
  }

  private nameOfRow = (row: SubDocRow) => this.rowNames.get(row) ?? nameInHeading(row.heading);
  private addUnclear = (row: SubDocRow) => this.unclear.add(this.nameOfRow(row) || nameIn(row.heading));

  /** Where a sign-off is gone, it has the one the tool wrote, so that no finished work, assignment or new check is lost. */
  contentOf(source: RecordedSource): Required<Pick<EntrySource, "signOffs" | "content" | "added">> {
    // Without a row of its own, it starts again with all of them.
    const gone = this.gone?.restored.get(source.id)?.map(({ signOff }) => signOff) ?? this.writtenIn(source);
    const own = this.ownContent.get(source.id);
    let content = own?.content;
    if (!content) {
      content = this.missingContent.get(source.id) ?? { ...NO_CONTENT, prompt: MISSING_PROOF };
      this.missingContent.set(source.id, content);
    }
    return { signOffs: [...gone.filter(isDone), ...(own?.signOffs ?? []), ...gone.filter((one) => !isDone(one))], content, added: this.addedBelow.get(source.id) ?? [] };
  }

  /**
   * The rows of a source that people split, as if each were a source: what it has of the BTL part, and where that starts there. It gives
   * nothing if the rows don't have the whole part between them, cut only between citations, or if another row shows the source too.
   */
  splitRows(source: RecordedSource): (Pick<Required<EntrySource>, "signOffs" | "content" | "added"> & { rowContent: RowContent; start: number; end: number; isOwn: boolean })[] | undefined {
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
        rowContent: content,
        content: {
          ...content,
          parts: content.parts.filter(({ sourceId }) => sourceId !== source.id),
          marks: content.marks.map((mark) => (mark.field === "BTL part" ? { ...mark, start: mark.start - start } : mark)),
          comments: content.comments.map((one) => (one.on?.field === "BTL part" && one.on.sourceId === source.id ? { ...one, on: { ...one.on, start: one.on.start - start } } : one)),
        },
      }));
  }

  /** Whether an old part of a BTL still has a row of its own, or gets it back. */
  keepsRow = (id: string) => this.own.has(id) || this.keptOldParts.has(id);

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
    const { inRows, inDeletedOldParts } = missingScreenshots(this.subDoc, this.deletedOldParts);
    for (const source of record.footnotes.flatMap(({ sources }) => sources)) {
      const name = this.deletedOldParts.get(source.id);
      const gone = name ? this.goneWithOldPart(source, inDeletedOldParts.has(source.id)) : [];
      if (gone.length > 0) addDamage(this.damage, "lostOldParts", `${name}: ${inList(gone)}`);
    }
    const warnings = describeDamage(this.subDoc, this.damage, inRows, this.nameOfRow, (row) => this.placeOf.get(row)?.isRow === true);
    if (this.unclear.size > 0) {
      warnings.push(
        `The tool wasn't certain about every sign-off and custom field in the round ${record.round} sub doc. Compare these entries with it, because ` +
          `some may be missing or out of date: ${inOrder(this.unclear)}.`,
      );
    }
    const { started, answers, entryOf } = this.previous.comments;
    if (this.previous.unplaced.length > 0 || [...started.keys()].some((id) => !entryOf.has(id))) {
      warnings.push("The tool can't tell where some things belong. They go under “Unplaced” at the end of the new sub doc, and someone has to move them to their entries.");
    }
    if (stored.pageWords.length > 0) {
      warnings.push(`Words in the header or footer of the round ${record.round} sub doc's pages aren't carried over: ${stored.pageWords.map((words) => `“${words}”`).join(", ")}.`);
    }
    if (this.subDoc.isRecordLost && (answers.length > 0 || [...started.values()].some(({ isExplained }) => !isExplained))) {
      warnings.push(
        `The tool can't tell which comments in the round ${record.round} sub doc came from the article. It leaves out the ones that it recognizes in the new draft. The others ` +
          "are kept, also if they were edited or deleted in the article since then. Look for them under “Unplaced” and below the article comments.",
      );
    }
    const written = [...[...started.values()].flatMap(({ thread }) => thread), ...answers.flatMap((one) => one.answers)];
    if (written.some(({ hasPicture }) => hasPicture)) {
      warnings.push(`A picture in a sub doc comment from round ${record.round} isn't carried over. The comment says “[image]” there.`);
    }
    return warnings;
  }
}

const inWords = ({ job, round, name }: SignOff) => `${job} of round ${round} by ${name || "nobody yet"}`;
const inList = (some: string[]) => [some.slice(0, -1).join(", "), some.at(-1)!].filter(Boolean).join(" and ");
const nameIn = (heading: string) => nameInHeading(heading) || "text outside the entries";

/** A copy of a paragraph that looks like normal text, wherever it was. */
function withoutSettings(paragraph: Element): Element {
  const copy = paragraph.cloneNode(true) as Element;
  const settings = findW(copy, "pPr");
  if (settings) copy.removeChild(settings);
  return copy;
}
