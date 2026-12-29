import { mkdirSync, writeFileSync } from "node:fs";
import type { KnownAnswerPair } from "./answer-key";
import { findLocalArticle, makeFullLengthPair, privateFolder } from "./full-length";
import { invented } from "./invented";
import { buildPair } from "./markup";

function write(folder: string, { round1, round2, key }: KnownAnswerPair) {
  mkdirSync(folder, { recursive: true });
  writeFileSync(`${folder}/round-1.docx`, round1);
  writeFileSync(`${folder}/round-2.docx`, round2);
  writeFileSync(`${folder}/answer-key.json`, JSON.stringify(key, null, 2) + "\n");
  console.log(`Wrote ${folder}: ${key.round1.footnotes.length} footnotes, then ${key.round2.footnotes.length}`);
}

write("tests/fixtures/known-answer", buildPair(invented));

const article = findLocalArticle();
if (article) write(`${privateFolder()}/known-answer`, makeFullLengthPair(article));
else console.log("Skipped the full-length pair: its article isn't on this computer");
