import { sha256 } from "@noble/hashes/sha2";
import { bytesToHex } from "@noble/hashes/utils";

/** A picture for a source's row, with the size it is shown at in English Metric Units, 914400 to an inch. */
export interface Screenshot {
  bytes: Uint8Array;
  type: "png" | "jpeg" | "gif" | "bmp" | "tiff";
  width: number;
  height: number;
}

/** Tells whether a picture is still the same one. It depends only on the picture's bytes, which Word keeps. */
export const fingerprint = (bytes: Uint8Array) => bytesToHex(sha256(bytes));
