/** Characters nobody can see, except the two that some scripts need inside words. */
const INVISIBLE = /(?![\u200c\u200d])\p{Cf}/gu;

/** Leaves out extra spaces and characters that a Word file can't hold. */
const tidy = (text: string) => text.replace(/[\s\p{Cc}\ufffe\uffff]+/gu, " ").trim();

/** A name the lead typed or pasted. */
export const tidyName = (text: string) => tidy(text.normalize("NFC").replace(INVISIBLE, ""));

/** Numbers the lead typed or pasted. An invisible character becomes a space, so that it never joins two numbers. */
export const tidyNumbers = (text: string) => tidy(text.replace(INVISIBLE, " "));
