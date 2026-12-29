/** Text the lead typed, without extra spaces, invisible marks or characters that a Word file can't hold. */
export const tidy = (text: string) =>
  text
    .normalize("NFC")
    .replace(/[\u00ad\u200b\u200e\u200f\u2060-\u2064]/g, "")
    .replace(/[\s\p{Cc}\ufffe\uffff]+/gu, " ")
    .trim();
