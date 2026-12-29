/** An invented sub doc for desktop Word to edit. See tests/worked-in/edit-in-word.ps1 for the edits. */
import { strToU8, zlibSync } from "fflate";
import type { Screenshot } from "../../src/screenshots";
import type { Entry } from "../../src/entry";
import { writeSubDoc } from "../../src/sub-doc-writer";

/** A made-up picture of colored stripes, with far more dots than its size needs, which tempts Word to compress it. */
export function stripes(seed: number, inches = 3): Screenshot {
  const [width, height] = [1800, 900];
  const rows = new Uint8Array(height * (1 + width * 3));
  for (let y = 0, at = 0; y < height; y++) {
    at++; // No filter
    for (let x = 0; x < width; x++) for (const color of [1, 2, 3]) rows[at++] = ((x >> 5) * seed * color + (y >> 4) * 7) & 255;
  }
  const number = (value: number) => new Uint8Array([value >>> 24, value >>> 16, value >>> 8, value]);
  const join = (...parts: Uint8Array[]) => new Uint8Array(parts.flatMap((part) => [...part]));
  const checksum = (bytes: Uint8Array) => {
    let crc = -1;
    for (const byte of bytes) {
      crc ^= byte;
      for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
    return number(~crc);
  };
  const chunk = (type: string, data: Uint8Array) => {
    const content = join(strToU8(type), data);
    return join(number(data.length), content, checksum(content));
  };
  const header = join(number(width), number(height), new Uint8Array([8, 2, 0, 0, 0]));
  const signature = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const bytes = join(signature, chunk("IHDR", header), chunk("IDAT", zlibSync(rows, { level: 9 })), chunk("IEND", new Uint8Array()));
  return { bytes, type: "png", width: inches * 914400, height: (inches * 914400) / 2 };
}

const NONE = { atl: [], fullSentence: [], btl: [] };
const entry = (number: number, atl: string, sources: Entry["sources"], people: Pick<Entry, "cc" | "qc">): Entry => ({
  id: `f${number}`,
  number,
  atl,
  fullSentence: `${atl} (all of it).`,
  btl: sources.map(({ text }) => text).join(""),
  formats: NONE,
  sources,
  ...people,
});
const source = (id: string, text: string, ...screenshots: Screenshot[]) => ({ id, text, formats: [], screenshots });

export const entries: Entry[] = [
  entry(1, "Lamps glow", [source("s1", "See Doe, Oils 5 (1803); ", stripes(3)), source("s2", "Roe, Wicks 6 (1804).")], { cc: ["Ana Lark"], qc: ["Ben Moss"] }),
  entry(2, "Oils burn", [source("s3", "Id. at 7\u201312 \u201cwax\u201d & <tallow>.")], { cc: [], qc: [] }),
  entry(3, "Wicks smoke", [source("s4", "Lamp 4; ", stripes(5), stripes(7)), source("s5", "Wick 5; "), source("s6", "Oil 6.", stripes(11))], { cc: ["Ana Lark"], qc: ["Cy Fenn"] }),
  entry(4, "Tallow drips", [source("s7", "Moss, supra note 1, at 8.")], { cc: ["Ana Lark"], qc: ["Cy Fenn"] }),
  entry(5, "Resin cracks", [source("s8", "Reed, Resin 9 (1806).", stripes(17))], { cc: ["Ana Lark"], qc: ["Cy Fenn"] }),
  entry(6, "Beeswax bends", [source("s9", "Hale, Wax 1 (1807); "), source("s10", "Hale, Wax 2 (1808).")], { cc: ["Ana Lark"], qc: ["Cy Fenn"] }),
];

export const subDoc = () => writeSubDoc(entries, { customFields: ["Topic"] });
