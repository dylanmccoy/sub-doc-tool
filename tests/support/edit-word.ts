/** Changes the text of a part in a Word file, to act out what people and Word do to it. */
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

export function editPart(file: Uint8Array, name: string, edit: (xml: string) => string): Uint8Array {
  const parts = unzipSync(file);
  const before = strFromU8(parts[name]!);
  const after = edit(before);
  if (after === before) throw new Error(`The edit changed nothing in ${name}`);
  return zipSync({ ...parts, [name]: strToU8(after) });
}

export const editBody = (file: Uint8Array, edit: (xml: string) => string) => editPart(file, "word/document.xml", edit);
