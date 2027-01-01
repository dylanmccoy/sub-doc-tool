import type { Element } from "@xmldom/xmldom";
import { attr, elements, isW, W } from "./word-file";

/** Word splits field instructions across runs, including in the middle of a bookmark name. */
export function pointReferences(holder: Element, targetOf: (name: string) => string | undefined): void {
  const rewrite = (code: string) => code.replace(/^(\s*(?:PAGE)?REF\s+"?)([^\s"\\]+)/i, (all, start, name) => {
    const target = targetOf(name.toLowerCase());
    return target ? start + target : all;
  });

  const stack: Element[][] = [];
  for (const el of elements(holder, "*")) {
    if (isW(el, "fldSimple")) {
      const code = attr(el, "instr");
      if (code) el.setAttributeNS(W, "w:instr", rewrite(code));
    } else if (isW(el, "instrText")) stack.at(-1)?.push(el);
    else if (isW(el, "fldChar")) {
      const part = attr(el, "fldCharType");
      if (part === "begin") stack.push([]);
      if (part !== "end") continue;
      const pieces = stack.pop();
      if (!pieces?.length) continue;
      const code = pieces.map((one) => one.textContent).join("");
      const updated = rewrite(code);
      if (updated === code) continue;
      pieces[0]!.textContent = updated;
      pieces[0]!.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      for (const extra of pieces.slice(1)) extra.parentNode!.removeChild(extra);
    }
  }
}
