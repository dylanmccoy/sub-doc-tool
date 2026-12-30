/** Acts out what people do to the rows of a sub doc. */
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { t } from "../fixtures/draft";
import { stripes } from "../worked-in/sub-doc";
import { editEntries } from "./edit-word";

export const ROW = /<w:tr><w:trPr><w:cantSplit\/><\/w:trPr>.*?(?=<w:tr><w:trPr><w:cantSplit\/>|<\/w:tbl><w:p><w:pPr><w:pStyle w:val="Heading2"\/>|<\/w:tbl><w:sectPr|<\/w:tbl><w:p><w:r><w:t>below)/gs;
/** Changes one row of the entries. */
export const editRow = (subDoc: Uint8Array, nth: number, edit: (row: string) => string) =>
  editEntries(subDoc, (xml) => {
    let at = -1;
    return xml.replace(ROW, (row) => (++at === nth ? edit(row) : row));
  });
/** Puts XML in the place of the line that asks for a screenshot. */
export const prove = (xml: string) => (row: string) => row.replace(/<w:p><w:pPr><w:pStyle w:val="NoProof"\/><\/w:pPr>.*?<\/w:p>/s, () => xml);
/** Types right after the name of a field. */
export const type = (field: string, runs: string, more = "") => (row: string) =>
  row.replace(new RegExp(`(>${field}</w:t></w:r><w:r><w:t xml:space="preserve"> {2}</w:t></w:r>)</w:p>`), (_, start: string) => `${start}${runs}</w:p>${more}`);
/** Fills in every name and date of a row. */
export const sign = (name: string, date: string) => (row: string) =>
  row.replace(/<w:sdt><w:sdtPr><w:id w:val="\d+"\/>(?:<w:showingPlcHdr\/>)?(<w:text\/>|<w:date>).*?<\/w:sdt>/gs, (_, kind: string) => t(kind === "<w:text/>" ? name : date));
export const both = (...edits: ((row: string) => string)[]) => (row: string) => edits.reduce((left, edit) => edit(left), row);

interface Shown {
  crop?: string;
  turn?: number;
}
export const picture = (linkId: string, width: number, height: number, { crop = "", turn = 0 }: Shown = {}) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${width}" cy="${height}"/><wp:docPr id="1" name="Picture 1"/><a:graphic>` +
  `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="${linkId}"/>${crop && `<a:srcRect ${crop}/>`}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm${turn ? ` rot="${turn}"` : ""}><a:off x="0" y="0"/>` +
  `<a:ext cx="${width}" cy="${height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/** Adds files with links to them from the document. A link to the web has no contents. */
export function addFiles(subDoc: Uint8Array, added: Record<string, { type: string; target: string; contents?: Uint8Array; contentType?: string }>): Uint8Array {
  const parts = unzipSync(subDoc);
  const insert = (name: string, end: string, xml: string) => (parts[name] = new Uint8Array(strToU8(strFromU8(parts[name]!).replace(end, () => xml + end))));
  for (const [id, { type: kind, target, contents, contentType }] of Object.entries(added)) {
    insert("word/_rels/document.xml.rels", "</Relationships>", `<Relationship Id="${id}" Type="${REL}/${kind}" Target="${target}"${contents ? "" : ' TargetMode="External"'}/>`);
    if (!contents) continue;
    parts[`word/${target}`] = new Uint8Array(contents);
    if (contentType) insert("[Content_Types].xml", "</Types>", `<Override PartName="/word/${target}" ContentType="${contentType}"/>`);
  }
  return zipSync(parts);
}
export const screenshots = (subDoc: Uint8Array, ...seeds: number[]) =>
  addFiles(subDoc, Object.fromEntries(seeds.map((seed) => [`rIdShot${seed}`, { type: "image", target: `media/shot${seed}.png`, contents: stripes(seed).bytes, contentType: "image/png" }])));
