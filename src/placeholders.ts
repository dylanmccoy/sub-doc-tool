/** The words that show where a draft has something that the tool doesn't read. */
export const PLACEHOLDERS = {
  symbol: "[symbol]",
  object: "[object]",
  equation: "[equation]",
  picture: "[image]",
  other: "[content not copied]",
};

/** Whether a text has any of them. The same words can stand for two different things, so such texts can't be compared. */
export const hasPlaceholder = (text: string) => Object.values(PLACEHOLDERS).some((words) => text.includes(words));
