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

/** Changes a sub doc below its index. */
export const editEntries = (file: Uint8Array, edit: (xml: string) => string) =>
  editBody(file, (xml) => {
    const heading = '<w:p><w:pPr><w:pStyle w:val="Heading2"/>';
    const start = xml.indexOf(heading, xml.indexOf(heading) + 1);
    return xml.slice(0, start) + edit(xml.slice(start));
  });
