import type { Element } from "@xmldom/xmldom";
import { cutWords, explain, isBlank, trimWords, wordsOf } from "./edit-paragraph";
import { FROM_OLD_FN, MEANT, NAME_STYLE, OLD_PART, type ToolField } from "./entry-fields";
import type { PartOfBtl } from "./entry";
import { readMarks, type Mark } from "./marks";
import { fieldNameOf, type StoredRow, type ToolLine } from "./sub-doc-reader";
import { elements, findW, valOf } from "./word-file";
import { findWords, wordsIn } from "./words";

/** Some of a source's part of the BTL that is still in a row. */
interface Piece extends Omit<PartOfBtl, "lines" | "words"> {
  end: number;
  content: ToolLine["content"];
  block: Element;
  /** The whole line is as the tool wrote it. */
  isLine?: boolean;
}

/** Works out what people did to the lines that the tool wrote in a row, and what is left of them. */
export class EditedLines {
  /** The fields that someone changed, so that the row shows them again as they are in the draft. */
  readonly fields: { sourceId: string; field: ToolField["key"] }[] = [];
  readonly marks: Mark[] = [];
  /** The tool's words that were taken out of each paragraph. */
  private readonly taken = new Map<Element, ToolLine[]>();
  private readonly missing: ToolLine[];
  private readonly pieces: Piece[] = [];
  private readonly reworded = new Set<string>();

  constructor({ foundLines, missingLines }: StoredRow, private readonly round: number) {
    this.missing = missingLines;
    for (const [line, block] of foundLines) {
      this.addPiece(line, block);
      if (wordsOf(block) === line.text) this.collectMarks(block, line, line.nameLength);
    }
  }

  /**
   * Takes the tool's words out of a copy of a paragraph that someone changed. Words before or after a line are kept alone.
   * When the change is inside it, they would mean nothing alone, so the whole line is kept.
   */
  take(block: Element, copy: Element): Element[] {
    const isNamed = startsWithName(block);
    let field: string | undefined;
    for (let found = this.findLine(wordsOf(copy), !isNamed); found; found = this.findLine(wordsOf(copy), !isNamed || field !== undefined)) {
      const { line, at } = found;
      this.addField(line);
      this.addPiece(line, block);
      this.noteTaken(block, line);
      this.collectMarks(block, line, wordsOf(block).indexOf(line.text) + line.nameLength);
      cutWords(copy, at, at + line.text.length);
      field ??= line.field;
    }
    if (field) {
      trimWords(copy);
      // It can mean nothing without the line it was on, such as "(check the year)".
      return isBlank(copy) ? [] : [wordsOf(copy) ? explain(copy, `Someone added this to the ${field} in round ${this.round}: `) : copy];
    }
    const words = wordsOf(copy);
    const line = isNamed ? this.missing.find((one) => one.nameLength > 0 && one.field === keyOf(words)) : undefined;
    if (line) this.addField(line);
    const isEmptied = line && words.trim() === fieldNameOf(line);
    if (!this.takePiece(words, block, line) && !isEmptied) {
      // It can also be the name of a custom field, from a row that was merged into this one.
      if (!isNamed || (this.missing.length === 0 && !keyOf(words))) return [copy];
      if (line?.field === "BTL part") this.reworded.add(line.ids.sourceId);
      return [explain(copy, `Someone changed this line in round ${this.round}: `)];
    }
    cutWords(copy, 0, words.length);
    return isBlank(copy) ? [] : [copy];
  }

  private noteTaken = (block: Element, line: ToolLine) => this.taken.set(block, [...(this.taken.get(block) ?? []), line]);

  /** The place in a field from the draft of something in a paragraph that someone changed, by how many characters are before it. */
  placeOf(block: Element, offset: number): { line: ToolLine; start: number } | undefined {
    const words = wordsOf(block);
    const places = (this.taken.get(block) ?? []).map((line) => ({ line, at: Math.max(findWords(words, line.text), 0) }));
    const { line, at } = places.filter((one) => one.at <= offset).sort((a, b) => b.at - a.at)[0] ?? places[0] ?? {};
    return line && { line, start: line.start + Math.max(offset - at! - line.nameLength, 0) };
  }

  /** The kind of field that a paragraph is from, if people changed it. */
  fieldOf = (block: Element) => this.missing.find((line) => line.nameLength > 0 && wordsOf(block).includes(fieldNameOf(line)))?.field;

  /**
   * The parts of the BTL that people left only some of. They can be from a split, which only the other rows can show. When
   * no word is left out, someone corrected the part, and their lines are kept beside it.
   */
  parts(): { parts: PartOfBtl[]; otherLines: Element[] } {
    const parts: PartOfBtl[] = [];
    const otherLines: Element[] = [];
    for (const sourceId of new Set(this.pieces.map((piece) => piece.sourceId))) {
      const pieces = this.pieces.filter((piece) => piece.sourceId === sourceId).sort((a, b) => a.start - b.start);
      const [first, last] = [pieces[0]!, pieces.at(-1)!];
      const { text } = first.content;
      const isBlankBetween = (from: number, to: number) => !text.slice(from, to).trim();
      const isTogether = pieces.slice(1).every((piece, i) => isBlankBetween(pieces[i]!.end, piece.start) && !piece.first && !pieces[i]!.after);
      const isExact = isTogether && !first.first && !last.after && isBlankBetween(0, first.start) && isBlankBetween(last.end, text.length);
      const isShorter = wordsIn(text).some((word) => !pieces.some(({ start, end }) => start <= word.start && word.end <= end));
      const linesOf = (some: Piece[]) =>
        some.map(({ block }, i) => {
          const line = block.cloneNode(true) as Element;
          return i === 0 ? explain(line, `Someone changed this line in round ${this.round}: `) : line;
        });
      if (this.reworded.has(sourceId) || !isShorter) otherLines.push(...(isExact ? [] : linesOf(pieces.filter(({ isLine }) => !isLine))));
      else if (isTogether) parts.push({ sourceId, start: first.start, words: text.slice(first.start, last.end), first: first.first, after: last.after, lines: linesOf(pieces) });
      else otherLines.push(...linesOf(pieces));
    }
    return { parts, otherLines };
  }

  /** A line with the words of a tool's line in it, and where those start. "Tar 10" isn't in "Tar 100". */
  private findLine(words: string, withoutName: boolean): { line: ToolLine; at: number } | undefined {
    for (const line of this.missing) {
      if (!line.nameLength && !(withoutName && isLong(line.text))) continue;
      const at = findWords(words, line.text);
      if (at >= 0) return { line, at };
    }
    return undefined;
  }

  /** Whether a line has nothing but some of a part of the BTL, as when someone split the row. */
  private takePiece(words: string, block: Element, named: ToolLine | undefined): boolean {
    const lines = this.missing.filter(({ field, nameLength }) => field === "BTL part" && (named || !nameLength));
    const line = named ? lines.find((one) => one === named) : lines[0];
    const left = words.slice(named ? fieldNameOf(named).length : 0).trim();
    if (!line || !/[\p{L}\p{N}]/u.test(left) || (!named && !isLong(left)) || (named && !words.startsWith(fieldNameOf(named)))) return false;
    const found = findLeft(line.content.text, left);
    if (!found) return false;
    this.pieces.push({ ...found, sourceId: line.ids.sourceId, content: line.content, block });
    this.addField(line);
    this.noteTaken(block, line);
    this.marks.push(...readMarks(block, line, wordsOf(block).lastIndexOf(left), found.start, found.end));
    return true;
  }

  private addPiece({ field, content, start, text, nameLength, ids }: ToolLine, block: Element): void {
    if (field === "BTL part") this.pieces.push({ sourceId: ids.sourceId, start, end: start + text.length - nameLength, content, block, isLine: true });
  }

  private addField = ({ ids, field }: ToolLine) => this.fields.push({ sourceId: ids.sourceId, field });
  private collectMarks = (block: Element, line: ToolLine, at: number) => this.marks.push(...readMarks(block, line, at, line.start));
}

/**
 * Finds the words that someone left of a citation. When they split one, they can put a mark at the end of the first half, or
 * a capital at the start of the second. Where nothing was cut off, those are corrections.
 */
function findLeft(text: string, left: string): Pick<Piece, "start" | "end" | "first" | "after"> | undefined {
  const other = (letter: string) => (letter === letter.toLowerCase() ? letter.toUpperCase() : letter.toLowerCase());
  const [, words, after] = /^(.*?)([.,;:]*)$/s.exec(left)!;
  for (const [some, mark] of [[left, ""], [words!, after!]] as const) {
    for (const first of ["", some.slice(0, 1)]) {
      const draft = first ? other(first) + some.slice(1) : some;
      const start = some ? findWords(text, draft) : -1;
      const isCut = (rest: string) => wordsIn(rest).length > 0;
      if (start >= 0 && (!first || isCut(text.slice(0, start))) && (!mark || isCut(text.slice(start + draft.length)))) return { start, end: start + draft.length, ...(first && { first }), ...(mark && { after: mark }) };
    }
  }
  return undefined;
}

/** Without the name of its field, a line can be as short as a word, which could be anyone's. */
const isLong = (words: string) => wordsIn(words).length > 2;
const startsWithName = (p: Element) => valOf(findW(elements(p, "r").find((run) => run.textContent), "rPr"), "rStyle") === NAME_STYLE;

/** Which field a line is from, by its name. Someone can have changed the number in it. */
function keyOf(words: string): ToolField["key"] | undefined {
  if (/^(?:Old )?FN\b.{0,12}\bATL\b/.test(words)) return "ATL";
  if (words.startsWith(OLD_PART)) return "BTL part";
  if (words.startsWith(MEANT)) return "Meant";
  if (words.startsWith(FROM_OLD_FN)) return "From";
  return (["BTL part", "BTL", "Previous ATL", "Previous BTL", "Full sentence"] as const).find((name) => words.startsWith(name));
}
