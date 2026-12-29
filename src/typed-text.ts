/** Text the lead typed, without extra spaces or characters that a Word file can't hold. */
export const tidy = (text: string) =>
  text.normalize("NFC").replace(/[\s\p{Cc}\u200b\ufffe\uffff]+/gu, " ").trim();
