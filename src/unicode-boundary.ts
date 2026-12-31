/** Move a UTF-16 offset back if it falls inside a surrogate pair. */
export function beforeCharacter(text: string, offset: number): number {
  const previous = text.charCodeAt(offset - 1);
  const next = text.charCodeAt(offset);
  return previous >= 0xd800 && previous <= 0xdbff && next >= 0xdc00 && next <= 0xdfff ? offset - 1 : offset;
}
