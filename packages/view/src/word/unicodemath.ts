/**
 * An equation's linear form (35.5): OMML written back as Word's UnicodeMath for the equation box,
 * and drawn as MathML. Reading the linear form into OMML is core's (`unicodeMathToOmml`), which
 * needs no DOM.
 */

import { CLOSE, OPEN } from "@folijs/core/internal";
import { parseOpaque } from "./blocks.js";
import { isMath, mathElement } from "./math.js";

export { LinearFormError, unicodeMathToOmml } from "@folijs/core";

// ---------- writing UnicodeMath ----------

const kid = (element: Element, name: string) =>
  [...element.children].find((child) => child.localName === name) ?? null;
function prop(element: Element, pr: string, name: string): string | null {
  const props = kid(element, pr);
  const found = props && kid(props, name);
  if (!found) return null;
  for (const attribute of found.attributes)
    if (attribute.localName === "val") return attribute.value;
  return "";
}
const on = (element: Element, pr: string, name: string) => {
  const value = prop(element, pr, name);
  return value !== null && !["0", "off", "false"].includes(value);
};

/** Whether `text` stands as one operand without brackets. */
const simple = (text: string) =>
  // A run, its postfix marks with it (`1!`).
  /^[\p{L}\p{N}.]+[!′″]*$/u.test(text)
    ? true
    : [...text].length === 1 || (/^[([{|〖├].*[)\]}|〗┤]$/u.test(text) && balanced(text));
function balanced(text: string): boolean {
  let depth = 0;
  const chars = [...text];
  for (let i = 0; i < chars.length; i++) {
    const c = chars[i] as string;
    if (c in OPEN) depth++;
    else if (CLOSE.has(c)) depth--;
    if (depth === 0 && i < chars.length - 1) return false;
  }
  return depth === 0;
}
/** What binds tighter than a fraction's `/` in the linear form. */
const TIGHT = new Set(["sSup", "sSub", "sSubSup", "rad", "m"]);
const wrap = (text: string) => (simple(text) ? text : `(${text})`);

/**
 * An equation's OMML (`m:oMath` or `m:oMathPara`, as an `equation` node's `xml`) as Word's linear
 * format, for its box; "" for XML that is not an equation.
 */
export function ommlToUnicodeMath(xml: string, doc: Document = document): string {
  const omml = parseOpaque(xml, doc);
  return isMath(omml) ? writeLinear(omml) : "";
}

/** An equation's OMML drawn as MathML (as the pages draw it), or null for other XML. */
export function equationElement(xml: string, doc: Document = document): Element | null {
  const omml = parseOpaque(xml, doc);
  return isMath(omml) ? mathElement(omml, doc) : null;
}

function writeLinear(omml: Element): string {
  /**
   * An operator's argument (a script, a fraction's side, a root's or function's argument): its
   * form, in brackets where it needs them; brackets of its own when it is only a bracketed
   * group, since the reader takes one pair as the argument's.
   */
  const argument = (element: Element, name: string): string => {
    const part = kid(element, name);
    const text = content(part);
    const kids = [...(part?.children ?? [])].filter((c) => !c.localName.endsWith("Pr"));
    const only = kids.length === 1 ? (kids[0] as Element) : null;
    const binomial = only && /^\(.*¦.*\)$/s.test(text);
    if (only?.localName === "d" && (prop(only, "dPr", "begChr") ?? "(") === "(" && !binomial)
      return `(${text})`;
    return wrap(text);
  };
  /** Its children's forms, a space where two would read as one operand (`x^k a`, `a_n cos`). */
  const content = (element: Element | null): string => {
    let out = "";
    let last: Element | null = null;
    for (const child of element ? element.children : []) {
      const piece = write(child);
      if (!piece) continue;
      const structural = (e: Element | null) => !!e && e.localName !== "r";
      if (
        /[\p{L}\p{N}.)\]}]$/u.test(out) &&
        /^[\p{L}\p{N}.]/u.test(piece) &&
        // After a script or other structure; before one, its base is the run's last letter.
        structural(last)
      )
        out += " ";
      out += piece;
      last = child;
    }
    return out;
  };
  function write(element: Element): string {
    switch (element.localName) {
      case "r": {
        let text = "";
        for (const t of element.children) if (t.localName === "t") text += t.textContent ?? "";
        return text;
      }
      case "f": {
        const num = content(kid(element, "num"));
        const den = content(kid(element, "den"));
        const type = prop(element, "fPr", "type");
        if (type === "noBar") return `${num}¦${den}`;
        // A lone script, root or bracket binds tighter than `/`: no brackets around it.
        const side = (part: string, name: string) => {
          const kids = [...(kid(element, name)?.children ?? [])].filter(
            (c) => !c.localName.endsWith("Pr"),
          );
          const lone = kids.length === 1 && TIGHT.has((kids[0] as Element).localName);
          return lone ? part : argument(element, name);
        };
        if (type === "lin") return `${side(num, "num")}∕${side(den, "den")}`;
        return `${side(num, "num")}/${side(den, "den")}`;
      }
      case "sSup":
        return `${wrap(content(kid(element, "e")))}^${argument(element, "sup")}`;
      case "sSub":
        return `${wrap(content(kid(element, "e")))}_${argument(element, "sub")}`;
      case "sSubSup":
        return `${wrap(content(kid(element, "e")))}_${argument(element, "sub")}^${argument(element, "sup")}`;
      case "sPre":
        return `〖_${wrap(content(kid(element, "sub")))}^${wrap(content(kid(element, "sup")))}〗${wrap(content(kid(element, "e")))}`;
      case "rad": {
        const deg = content(kid(element, "deg"));
        const e = content(kid(element, "e"));
        return deg && !on(element, "radPr", "degHide")
          ? `√(${deg}&${e})`
          : `√${argument(element, "e")}`;
      }
      case "nary": {
        const chr = prop(element, "naryPr", "chr") ?? "∫";
        const sub = on(element, "naryPr", "subHide") ? "" : content(kid(element, "sub"));
        const sup = on(element, "naryPr", "supHide") ? "" : content(kid(element, "sup"));
        return `${chr}${sub ? `_${argument(element, "sub")}` : ""}${sup ? `^${argument(element, "sup")}` : ""}▒${argument(element, "e")}`;
      }
      case "d": {
        const begin = prop(element, "dPr", "begChr") ?? "(";
        const end = prop(element, "dPr", "endChr") ?? ")";
        // Word's linear format separates a delimiter's parts with `│`, whatever it draws.
        const separator = "│";
        const parts = [...element.children]
          .filter((c) => c.localName === "e")
          .map((e) => content(e));
        return `${begin || "├"}${parts.join(separator)}${end || "┤"}`;
      }
      case "func":
        return `${content(kid(element, "fName"))}⁡${argument(element, "e")}`;
      case "limLow":
        return `${content(kid(element, "e"))}_${wrap(content(kid(element, "lim")))}`;
      case "limUpp":
        return `${content(kid(element, "e"))}^${wrap(content(kid(element, "lim")))}`;
      case "m":
        return `■(${[...element.children]
          .filter((c) => c.localName === "mr")
          .map((mr) =>
            [...mr.children]
              .filter((c) => c.localName === "e")
              .map((e) => content(e))
              .join("&"),
          )
          .join("@")})`;
      case "eqArr":
        return `█(${[...element.children]
          .filter((c) => c.localName === "e")
          .map((e) => content(e))
          .join("@")})`;
      case "acc":
        return `${wrap(content(kid(element, "e")))}${prop(element, "accPr", "chr") ?? "̂"}`;
      case "bar":
        return `${wrap(content(kid(element, "e")))}̅`;
      case "oMath":
        return content(element);
      default:
        return element.localName.endsWith("Pr") ? "" : content(element);
    }
  }
  if (omml.localName === "oMathPara")
    return [...omml.children]
      .filter((c) => c.localName === "oMath")
      .map(write)
      .join("\n");
  return write(omml);
}
