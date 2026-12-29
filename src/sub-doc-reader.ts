import { RECORD, type SubDocRecord } from "./record";
import { WordFile } from "./word-file";

export interface SubDoc {
  /** What the tool stored when it made the sub doc. */
  record: SubDocRecord;
}

/** Reads a sub doc that the tool made, after people have worked in it. */
export function readSubDoc(bytes: Uint8Array): SubDoc {
  const file = WordFile.open(bytes);
  const stored = file.allRelated("customXml").find((part) => part.documentElement?.namespaceURI === RECORD);
  return { record: JSON.parse(stored!.documentElement!.textContent!) as SubDocRecord };
}
