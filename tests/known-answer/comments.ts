/** Adds Word comments, with replies and resolved status, to a finished Word file. */
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

export interface CommentToWrite {
  /** The w:id its range in the text uses. */
  id: number;
  durableId: string;
  author: string;
  date: string;
  text: string;
  replyTo?: string;
  resolved: boolean;
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const W16CID = 'xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"';
const TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

/** The start of a commented range, then its end with the mark Word shows. */
export const commentStart = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
export const commentEnd = (id: number) =>
  `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
/** Word ties replies and resolved status to a comment's paragraph. */
const paraId = (durableId: string) => (parseInt(durableId, 16) ^ 0x01000000).toString(16).toUpperCase().padStart(8, "0");

export function addComments(docx: Uint8Array, comments: CommentToWrite[]): Uint8Array {
  if (comments.length === 0) return docx;
  const each = (write: (comment: CommentToWrite) => string) => comments.map(write).join("");
  const parts = [
    {
      name: "comments",
      relationship: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
      xml: `<w:comments ${W} ${W14}>${each(
        (c) =>
          `<w:comment w:id="${c.id}" w:author="${esc(c.author)}" w:date="${c.date}" w:initials="${esc(c.author.replace(/[^A-Z]/g, ""))}">` +
          `<w:p w14:paraId="${paraId(c.durableId)}" w14:textId="77777777"><w:r><w:annotationRef/></w:r>` +
          `<w:r><w:t xml:space="preserve">${esc(c.text)}</w:t></w:r></w:p></w:comment>`,
      )}</w:comments>`,
    },
    {
      name: "commentsExtended",
      relationship: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
      xml: `<w15:commentsEx ${W15}>${each(
        (c) =>
          `<w15:commentEx w15:paraId="${paraId(c.durableId)}"` +
          (c.replyTo ? ` w15:paraIdParent="${paraId(c.replyTo)}"` : "") +
          ` w15:done="${c.resolved ? 1 : 0}"/>`,
      )}</w15:commentsEx>`,
    },
    {
      name: "commentsIds",
      relationship: "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
      xml: `<w16cid:commentsIds ${W16CID}>${each(
        (c) => `<w16cid:commentId w16cid:paraId="${paraId(c.durableId)}" w16cid:durableId="${c.durableId}"/>`,
      )}</w16cid:commentsIds>`,
    },
  ];
  const overrides = parts.map((p) => `<Override PartName="/word/${p.name}.xml" ContentType="${TYPE}${p.name}+xml"/>`);
  const links = parts.map((p) => `<Relationship Id="known-${p.name}" Type="${p.relationship}" Target="${p.name}.xml"/>`);
  return editParts(docx, {
    "[Content_Types].xml": (xml) => xml.replace("</Types>", `${overrides.join("")}</Types>`),
    "word/_rels/document.xml.rels": (xml) => xml.replace("</Relationships>", `${links.join("")}</Relationships>`),
    ...Object.fromEntries(
      parts.map((p) => [`word/${p.name}.xml`, () => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${p.xml}`]),
    ),
  });
}

/** Changes or adds parts of a Word file, and leaves every other part as it was. */
export function editParts(docx: Uint8Array, edits: Record<string, (xml: string) => string>): Uint8Array {
  const files = unzipSync(docx);
  for (const [name, edit] of Object.entries(edits)) {
    files[name] = strToU8(edit(files[name] ? strFromU8(files[name]) : ""));
  }
  // A fixed date, so that the same drafts always give the same file.
  return zipSync(files, { mtime: "2026-01-01T00:00:00" });
}
