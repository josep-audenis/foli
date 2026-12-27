/**
 * What Word knows of its own styles (Phase 50, ADR-0026): the names of its built-in paragraph and
 * character styles, and each one's place in the gallery and the Styles pane. A style is built-in
 * by its name, as for Word: a file's `w:customStyle` is not trusted.
 */
import type { StyleJSON } from "./document.js";

/** The built-in styles of the gallery, and their priorities. */
const QUICK: Readonly<Record<string, number>> = {
  normal: 0,
  "no spacing": 1,
  title: 10,
  subtitle: 11,
  "subtle emphasis": 19,
  emphasis: 20,
  "intense emphasis": 21,
  strong: 22,
  quote: 29,
  "intense quote": 30,
  "subtle reference": 31,
  "intense reference": 32,
  "book title": 33,
  "list paragraph": 34,
  caption: 35,
  "toc heading": 39,
};

/** The others: numbered families, then single names. */
const FAMILIES =
  /^(?:(?:index|toc) [1-9]|(?:list(?: bullet| number| continue)?|body text(?: indent| first indent)?) [2-5])$/;
const OTHERS = new Set(
  (
    "normal indent|footnote text|annotation text|header|footer|index heading|table of figures|" +
    "envelope address|envelope return|footnote reference|annotation reference|line number|" +
    "page number|endnote reference|endnote text|table of authorities|macro|toa heading|list|" +
    "list bullet|list number|list continue|closing|signature|default paragraph font|body text|" +
    "body text indent|body text first indent|message header|salutation|date|note heading|" +
    "block text|hyperlink|followedhyperlink|document map|plain text|e-mail signature|" +
    "html top of form|html bottom of form|normal (web)|html acronym|html address|html cite|" +
    "html code|html definition|html keyboard|html preformatted|html sample|html typewriter|" +
    "html variable|annotation subject|balloon text|placeholder text|revision|bibliography|" +
    "mention|smart hyperlink|hashtag|unresolved mention|smart link"
  ).split("|"),
);

/**
 * Word's built-in paragraph or character style named `name`, whatever its case: its priority
 * (its place in the gallery and the pane, lowest first) and whether the gallery shows it; null
 * for any other name.
 */
export function wordStyle(name: string): { priority: number; quick: boolean } | null {
  const lower = name.toLowerCase();
  if (/^heading [1-9]$/.test(lower)) return { priority: 9, quick: true };
  const priority = Object.hasOwn(QUICK, lower) ? QUICK[lower] : undefined;
  if (priority !== undefined) return { priority, quick: true };
  if (/^toc [1-9]$/.test(lower)) return { priority: 39, quick: false };
  if (lower === "bibliography") return { priority: 37, quick: false };
  if (lower === "default paragraph font") return { priority: 1, quick: false };
  return FAMILIES.test(lower) || OTHERS.has(lower) ? { priority: 99, quick: false } : null;
}

/** What `name` (`qFormat`…) says in a kept `w:style`: on unless its value turns it off. */
const flag = (ext: string, name: string): boolean => {
  const element = new RegExp(`<(?:[\\w.-]+:)?${name}\\b[^>]*>`).exec(ext)?.[0];
  return !!element && !/\bval=["'](?:0|false|off)["']/.test(element);
};

/**
 * How Word lists `style`: whether its gallery shows it, its priority and whether it is hidden. A
 * style read from a file says so in its kept XML (a missing priority is 0); of one without it, Word's
 * own are as Word says and any other is in the gallery, but for the half of a linked style that is
 * its text's. `quick` (schema 19), once changed here, goes over all that.
 */
export function styleListing(style: StyleJSON): {
  quick: boolean;
  priority: number;
  hidden: boolean;
} {
  const { ext } = style;
  if (ext === undefined) {
    const word = wordStyle(style.name ?? style.id);
    return {
      quick:
        style.quick ??
        (word
          ? word.quick
          : style.type === "paragraph" || (style.type === "character" && !style.link)),
      priority: word?.priority ?? 0,
      hidden: false,
    };
  }
  const priority = /<(?:[\w.-]+:)?uiPriority\b[^>]*?\bval=["'](\d{1,3})["']/.exec(ext)?.[1];
  return {
    quick: style.quick ?? flag(ext, "qFormat"),
    priority: Number(priority ?? 0),
    hidden: flag(ext, "semiHidden") || flag(ext, "hidden"),
  };
}
