import {
  type Alignment,
  type DocJSON,
  Fragment,
  type InlineJSON,
  isSafeHref,
  type MarkJSON,
  type Node as ModelNode,
  type ParagraphJSON,
  type PasteMode,
  type ResourceJSON,
  type SimpleMarkName,
} from "@folijs/core";
import {
  copiedDefinitions,
  type FittedPaste,
  type WordContext,
  type WordEnvelope,
} from "@folijs/core/internal";
import { type PastedPicture, pictureOf, pictureSize, rtfPictures } from "./clipboard-pictures.js";
import { type BlockNode, inlineSheet, lengthOf, readTable } from "./clipboard-table.js";
import { PAGE_BREAK_ATTR } from "./render.js";
import { opaqueParagraphsText, parseOpaque } from "./word/blocks.js";
import { clipboardBlocks } from "./word/edit.js";

/**
 * Clipboard type for Foli content, read back first on paste: `{ open, content, word? }`, the
 * copied blocks as `DocJSON`, whether they were cut out of one block (see `Pasted.open`), and
 * from a schema v3 document the definitions they reference (`copiedDefinitions`).
 */
export const FOLI_MIME = "application/x-foli+json";

/**
 * The attribute on the clipboard HTML's wrapper that holds the Foli JSON when the copy has custom
 * nodes or marks (ADR-0008): some browsers (Firefox) give a paste only `text/html` and
 * `text/plain`, and HTML alone cannot say what a custom type is.
 */
const JSON_ATTR = "data-foli-clipboard";

/** Whether `content` holds a custom or foreign node or mark. */
function hasCustom(content: ModelNode): boolean {
  let found = false;
  content.descendants((node) => {
    found ||=
      !!node.type.spec.text ||
      // Pictures too: an HTML-only paste (Firefox) would lose their images; charts and SmartArt
      // (Phase 40) have no HTML at all.
      node.type.name === "picture" ||
      node.type.name === "graphic" ||
      node.marks.some((m) => m.type.name.includes(":") || m.type.name === "foreign");
    return !found;
  });
  return found;
}

/** The Foli JSON of the clipboard (`FOLI_MIME`'s), as a format to try. */
function foliJSON(json: string): Found | null {
  const value: unknown = JSON.parse(json);
  if (typeof value !== "object" || value === null) return null;
  const { open, content, word } = value as { open?: unknown; content?: unknown; word?: unknown };
  return { content, open: open === true, word };
}

/**
 * One clipboard format's content, before validation.
 * @internal
 */
export interface Found {
  content: unknown;
  open: boolean;
  /**
   * Read from HTML: schema v2 content as `htmlToDoc` reads it, with tables and pictures in the
   * document's own form (`fitPastedV2`), and the images those pictures name.
   */
  html?: boolean;
  /** Plain text: nothing to look one way or another. */
  plain?: boolean;
  pictures?: PastedPicture[];
  /** The definitions (styles, numbering, comments) a copy carries. */
  word?: unknown;
}

/**
 * Validated clipboard content.
 * @internal
 */
export interface Pasted {
  doc: ModelNode;
  /** The target's envelope with what the content needs (styles, lists...), when it changed. */
  envelope?: WordEnvelope;
  /** New notes for the references in `doc`: added with it. */
  notes?: FittedPaste["notes"];
  /**
   * True when no block boundary was copied (text from inside one block, plain text, inline
   * HTML): the content always joins the block it is pasted into, which keeps its type. Closed
   * content (whole blocks) replaces an empty block instead.
   */
  open: boolean;
  /** Read from plain text. */
  plain?: boolean;
}

/** @internal */
export interface ClipboardContent {
  text: string;
  html: string;
  json: string;
}

/**
 * Serializes `from..to` of `doc` for the clipboard. Hard breaks and block ends become "\n". The
 * HTML is the document as its Word renderer draws it (`word`: its context and the fonts' line
 * height ratios): resolved formatting as inline CSS, list numbers as Word's HTML has them.
 * @internal
 */
export function serializeRange(
  doc: ModelNode,
  from: number,
  to: number,
  ownerDocument: Document,
  word: {
    context: WordContext;
    ratio: (family: string) => number;
    /** A copied picture's image as another document can show it (the view's own source). */
    portable?: (key: string, resource: ResourceJSON) => ResourceJSON;
    /** Copied from a story (a header, a note…): its charts and SmartArt go nowhere else. */
    story?: boolean;
  },
): ClipboardContent {
  // A slice inside one textblock holds only inline content: wrap it back in its ancestors.
  const $from = doc.resolve(from);
  let content = doc.slice(from, to).content;
  for (let depth = $from.sharedDepth(to); depth > 0; depth--)
    content = Fragment.from($from.node(depth).copy(content));
  // Not validated: the JSON is validated when pasted; the HTML is only markup.
  const blocks = doc.type.createOpen(null, content);
  const container = ownerDocument.createElement("div");
  // Built with createElement/textContent (word/edit.ts); reading innerHTML only serializes it.
  // A range inside one paragraph is that paragraph's text: its list number stays out of the HTML
  // (a word copied from a list item must not paste as a one-item list); the JSON keeps it.
  const $to = doc.resolve(to);
  const inline = $from.parent.isTextblock && $from.sameParent($to);
  const htmlBlocks = inline
    ? [$from.parent.copy(doc.slice(from, to).content)]
    : blocks.content.content;
  const first = inline ? -1 : $from.index(0);
  container.append(
    ...clipboardBlocks(word.context, doc, htmlBlocks, first, ownerDocument, word.ratio),
  );
  // How other apps (and print) recognize a page break; the editor itself does not need it.
  for (const br of container.querySelectorAll(`br[${PAGE_BREAK_ATTR}]`))
    (br as HTMLElement).style.cssText = "page-break-before: always; break-before: page";
  const definitions = copiedDefinitions(word.context, blocks, word.story === true);
  const { portable } = word;
  if (definitions.resources && portable)
    definitions.resources = Object.fromEntries(
      Object.entries(definitions.resources).map(([key, r]) => [key, portable(key, r)]),
    );
  const json = JSON.stringify({
    open: $from.sharedDepth(to) > 0,
    content: blocks.toJSON(),
    word: definitions,
  });
  let html = container.innerHTML;
  if (hasCustom(blocks)) {
    // An attribute (escaped by the DOM) on the wrapper, read back by `docFromClipboard`.
    container.setAttribute(JSON_ATTR, json);
    html = container.outerHTML;
  }
  return {
    text: doc.textBetween(from, to, "\n", (leaf) => leafText(leaf, ownerDocument)),
    html,
    json,
  };
}

/**
 * A leaf as plain text: breaks and rules as line feeds, a tab as a tab, opaque content as the
 * text it shows (a field's result, a table's paragraphs on their lines), markers as nothing.
 */
function leafText(leaf: ModelNode, doc: Document): string {
  const name = leaf.type.name;
  if (name === "tab") return "\t";
  const stands = leaf.type.spec.text;
  if (stands) return leaf.isBlock ? `\n${stands(leaf.attrs)}` : stands(leaf.attrs);
  if (name === "opaqueInline" || name === "opaqueBlock" || name === "equation") {
    const xml = parseOpaque(String(leaf.attrs.xml ?? ""), doc);
    const text = xml ? opaqueParagraphsText(xml) : "";
    return leaf.isBlock ? `\n${text}` : text;
  }
  return leaf.isBlock || name === "hardBreak" || name === "pageBreak" || name === "columnBreak"
    ? "\n"
    : "";
}

/**
 * The content of clipboard data, validated, or null. Priority: Foli JSON, then HTML, then plain
 * text. Every format is validated and fitted to the document by `parse` (`fitPaste`,
 * `fitPastedV2`); a format that fails falls through to the next. `marks` are given to plain text
 * (the marks typing would get at the insertion point).
 * @internal
 */
export function docFromClipboard(
  data: Pick<DataTransfer, "getData">,
  marks: readonly MarkJSON[],
  parse: (found: Found) => Omit<Pasted, "open">,
  /** The width of the text where it goes, in twips: what tables and pictures fit in. */
  textWidth = 9360,
  /** How it is to look: `"text"` reads the text alone, `"source"` HTML's fonts and sizes too. */
  mode: PasteMode = "styles",
): Pasted | null {
  const json = mode === "text" ? "" : data.getData(FOLI_MIME);
  const html = mode === "text" ? "" : data.getData("text/html");
  const text = data.getData("text/plain");
  const candidates: (() => Found | null)[] = [
    () => (json ? foliJSON(json) : null),
    () => {
      // Foli's HTML with custom content carries its JSON (parsed inert, never inserted).
      if (!html.includes(JSON_ATTR)) return null;
      const { body } = new DOMParser().parseFromString(html, "text/html");
      // Only when the wrapper is all there is: a Foli copy inside other content (an email
      // quoting it) is read as HTML, so the text around it is kept.
      const alone = [...body.childNodes].every(
        (n) =>
          n.nodeType === 8 ||
          (n.nodeType === 3 && !n.textContent?.trim()) ||
          n === body.firstElementChild,
      );
      const carried =
        alone && body.childElementCount === 1
          ? body.firstElementChild?.getAttribute(JSON_ATTR)
          : null;
      return carried ? foliJSON(carried) : null;
    },
    () => {
      const read = html ? readHTML(html, { width: textWidth, look: mode === "source" }) : null;
      if (!read) return null;
      // Word's HTML names its pictures as files; the RTF beside it has them, in the same order.
      const files = read.pictures.filter((picture) => picture.file);
      const held = files.length ? rtfPictures(data.getData("text/rtf")) : [];
      if (held.length === files.length)
        for (const [i, picture] of files.entries()) if (held[i]) picture.src = held[i];
      return { ...read, html: true };
    },
    () => (text ? { content: textToDoc(text, marks), open: true, plain: true } : null),
  ];
  for (const candidate of candidates) {
    try {
      const found = candidate();
      if (!found) continue;
      return { ...parse(found), open: found.open, ...(found.plain ? { plain: true } : {}) };
    } catch {
      // Invalid or unreadable in this format: try the next one.
    }
  }
  return null;
}

/**
 * `text` without what XML 1.0, so a `.docx`, cannot hold: control characters but tab and line
 * ends, lone surrogates, U+FFFE and U+FFFF. Pasted, they would make the document unexportable.
 */
const writable = (text: string) =>
  text.replace(/[^\P{Cc}\t\n\r\u007F-\u009F]|[\uFFFE\uFFFF]|\p{Cs}/gu, "");

/** `text` without the spaces at its end (a loop: a `+$` pattern is quadratic on a long run). */
function trimSpaces(text: string): string {
  let end = text.length;
  while (end && text[end - 1] === " ") end--;
  return text.slice(0, end);
}

/** Plain text: one paragraph per line (a vertical tab, Word's line break in plain text, ends one). */
export function textToDoc(text: string, marks: readonly MarkJSON[] = []): DocJSON {
  const lines = writable(text.replace(/\r\n?|\v|\f/g, "\n")).split("\n");
  return {
    type: "doc",
    content: lines.map((line) => ({
      type: "paragraph",
      ...(line
        ? {
            content: [{ type: "text", text: line, ...(marks.length ? { marks: [...marks] } : {}) }],
          }
        : {}),
    })) as ParagraphJSON[],
  };
}

const BLOCK_TAGS = new Set([
  "address",
  "article",
  "aside",
  "blockquote",
  "caption",
  "center",
  "details",
  "fieldset",
  "form",
  "legend",
  "summary",
  "dd",
  "div",
  "dl",
  "dt",
  "figcaption",
  "figure",
  "footer",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "header",
  "hr",
  "li",
  "main",
  "nav",
  "ol",
  "p",
  "pre",
  "section",
  "table",
  "tbody",
  "td",
  "tfoot",
  "th",
  "thead",
  "tr",
  "ul",
]);

/** Elements whose content is never document text. */
const SKIPPED_TAGS = new Set([
  "audio",
  "button",
  "canvas",
  "embed",
  "head",
  "iframe",
  "img",
  "input",
  "link",
  "meta",
  "noscript",
  "object",
  "script",
  "select",
  "style",
  "svg",
  "template",
  "textarea",
  "title",
  "video",
]);

const TAG_MARKS: ReadonlyMap<string, SimpleMarkName> = new Map([
  ["b", "bold"],
  ["strong", "bold"],
  ["i", "italic"],
  ["em", "italic"],
  ["u", "underline"],
  ["ins", "underline"],
  ["s", "strike"],
  ["strike", "strike"],
  ["del", "strike"],
]);

/** Marks by type: one of each (a link, a text color and a highlight carry attributes). */
type Marks = ReadonlyMap<string, MarkJSON>;

/** CSS's named colors: Word and spreadsheets write a color that has a name by it. */
const NAMED_COLORS: ReadonlyMap<string, string> = new Map(
  `aliceblue:f0f8ff antiquewhite:faebd7 aqua:00ffff aquamarine:7fffd4 azure:f0ffff beige:f5f5dc
    bisque:ffe4c4 black:000000 blanchedalmond:ffebcd blue:0000ff blueviolet:8a2be2 brown:a52a2a
    burlywood:deb887 cadetblue:5f9ea0 chartreuse:7fff00 chocolate:d2691e coral:ff7f50
    cornflowerblue:6495ed cornsilk:fff8dc crimson:dc143c cyan:00ffff darkblue:00008b
    darkcyan:008b8b darkgoldenrod:b8860b darkgray:a9a9a9 darkgreen:006400 darkgrey:a9a9a9
    darkkhaki:bdb76b darkmagenta:8b008b darkolivegreen:556b2f darkorange:ff8c00
    darkorchid:9932cc darkred:8b0000 darksalmon:e9967a darkseagreen:8fbc8f darkslateblue:483d8b
    darkslategray:2f4f4f darkslategrey:2f4f4f darkturquoise:00ced1 darkviolet:9400d3
    deeppink:ff1493 deepskyblue:00bfff dimgray:696969 dimgrey:696969 dodgerblue:1e90ff
    firebrick:b22222 floralwhite:fffaf0 forestgreen:228b22 fuchsia:ff00ff gainsboro:dcdcdc
    ghostwhite:f8f8ff gold:ffd700 goldenrod:daa520 gray:808080 green:008000 greenyellow:adff2f
    grey:808080 honeydew:f0fff0 hotpink:ff69b4 indianred:cd5c5c indigo:4b0082 ivory:fffff0
    khaki:f0e68c lavender:e6e6fa lavenderblush:fff0f5 lawngreen:7cfc00 lemonchiffon:fffacd
    lightblue:add8e6 lightcoral:f08080 lightcyan:e0ffff lightgoldenrodyellow:fafad2
    lightgray:d3d3d3 lightgreen:90ee90 lightgrey:d3d3d3 lightpink:ffb6c1 lightsalmon:ffa07a
    lightseagreen:20b2aa lightskyblue:87cefa lightslategray:778899 lightslategrey:778899
    lightsteelblue:b0c4de lightyellow:ffffe0 lime:00ff00 limegreen:32cd32 linen:faf0e6
    magenta:ff00ff maroon:800000 mediumaquamarine:66cdaa mediumblue:0000cd mediumorchid:ba55d3
    mediumpurple:9370db mediumseagreen:3cb371 mediumslateblue:7b68ee mediumspringgreen:00fa9a
    mediumturquoise:48d1cc mediumvioletred:c71585 midnightblue:191970 mintcream:f5fffa
    mistyrose:ffe4e1 moccasin:ffe4b5 navajowhite:ffdead navy:000080 oldlace:fdf5e6 olive:808000
    olivedrab:6b8e23 orange:ffa500 orangered:ff4500 orchid:da70d6 palegoldenrod:eee8aa
    palegreen:98fb98 paleturquoise:afeeee palevioletred:db7093 papayawhip:ffefd5
    peachpuff:ffdab9 peru:cd853f pink:ffc0cb plum:dda0dd powderblue:b0e0e6 purple:800080
    rebeccapurple:663399 red:ff0000 rosybrown:bc8f8f royalblue:4169e1 saddlebrown:8b4513
    salmon:fa8072 sandybrown:f4a460 seagreen:2e8b57 seashell:fff5ee sienna:a0522d silver:c0c0c0
    skyblue:87ceeb slateblue:6a5acd slategray:708090 slategrey:708090 snow:fffafa
    springgreen:00ff7f steelblue:4682b4 tan:d2b48c teal:008080 thistle:d8bfd8 tomato:ff6347
    turquoise:40e0d0 violet:ee82ee wheat:f5deb3 white:ffffff whitesmoke:f5f5f5 yellow:ffff00
    yellowgreen:9acd32`
    .split(/\s+/)
    .map((color) => color.split(":") as [string, string]),
);

const hex2 = (n: number) =>
  Math.max(0, Math.min(255, Math.round(n)))
    .toString(16)
    .padStart(2, "0");

/**
 * A CSS color as the schema stores it (lowercase `#rrggbb`), or null: transparent, unknown
 * (system colors such as Word's `windowtext`) or empty. Hex (3 or 6 digits), `rgb()`/`rgba()`
 * and CSS's named colors.
 * @internal
 */
export function parseColor(value: string): string | null {
  const color = value.trim().toLowerCase();
  const named = NAMED_COLORS.get(color);
  if (named) return `#${named}`;
  const short = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(color);
  if (short) return `#${short[1]}${short[1]}${short[2]}${short[2]}${short[3]}${short[3]}`;
  if (/^#[0-9a-f]{6}$/.test(color)) return color;
  // rgb(r, g, b), rgb(r g b), rgba(r, g, b, a), rgb(r g b / a): split, no backtracking regex.
  const body = /^rgba?\(([^()]*)\)$/.exec(color)?.[1];
  if (body === undefined) return null;
  const parts = body.trim().split(/\s*[,/]\s*|\s+/);
  if (parts.length < 3 || parts.length > 4) return null;
  if (!parts.every((part) => /^\d+(?:\.\d+)?%?$/.test(part))) return null;
  const numbers = parts.map((part) => Number.parseFloat(part));
  if (numbers[3] === 0) return null; // fully transparent
  const hex = `#${hex2(numbers[0] as number)}${hex2(numbers[1] as number)}${hex2(numbers[2] as number)}`;
  return hex;
}

/**
 * Marks of an element on top of the inherited ones: tags first, then inline styles; a link
 * from `a[href]` when the href is safe (`isSafeHref`; links inside the source page, `#…`, are
 * dropped); text color and highlight from inline elements only (a page's colored containers
 * are layout, not formatting) and a table's cells, black text and white highlight being the
 * defaults. In a `shaded` cell white text is read on its color. With `look`, the font and size
 * too (as the document's own marks), and a paragraph's color.
 */
function marksOf(
  element: Element,
  inherited: Marks,
  shaded = false,
  look = false,
): Map<string, MarkJSON> {
  const marks = new Map(inherited);
  const tag = element.localName;
  const tagMark = TAG_MARKS.get(tag);
  if (tagMark) marks.set(tagMark, { type: tagMark });
  if (tag === "a") {
    const href = element.getAttribute("href")?.trim().replace(/ /g, "%20");
    if (href && !href.startsWith("#") && isSafeHref(href)) {
      marks.set("link", { type: "link", attrs: { href } } as MarkJSON);
    }
  }
  const style = (element as HTMLElement).style;
  if (!style) return marks;
  const weight = style.fontWeight;
  // Google Docs wraps everything in <b style="font-weight:normal">.
  if (/^(bold|bolder|[6-9]00)$/.test(weight)) marks.set("bold", { type: "bold" });
  else if (/^(normal|lighter|[1-5]00)$/.test(weight)) marks.delete("bold");
  if (/^(italic|oblique)/.test(style.fontStyle)) marks.set("italic", { type: "italic" });
  else if (style.fontStyle === "normal") marks.delete("italic");
  const decoration = `${style.textDecorationLine} ${style.textDecoration}`;
  if (decoration.includes("underline")) marks.set("underline", { type: "underline" });
  if (decoration.includes("line-through")) marks.set("strike", { type: "strike" });
  // `text-decoration: none` on a child does not remove a parent's line in CSS: keep it.
  if (look) {
    const font = fontOf(style.fontFamily || (tag === "font" ? element.getAttribute("face") : ""));
    if (font) marks.set("font", { type: "font", attrs: { ascii: font, hAnsi: font, cs: font } });
    const size = /^[\d.]+(?:pt|px)$/i.test(style.fontSize)
      ? Math.round((lengthOf(style.fontSize)?.value ?? 0) / 10)
      : tag === "font"
        ? FONT_SIZES[Number(element.getAttribute("size"))]
        : 0;
    if (size && size > 1 && size <= 3276)
      marks.set("fontSize", { type: "fontSize", attrs: { value: size, complexScript: size } });
  }
  const cell =
    (shaded && (tag === "td" || tag === "th" || tag === "tr")) ||
    (look && /^(?:p|li|h[1-6])$/.test(tag));
  if (!BLOCK_TAGS.has(tag) || cell) {
    const color = parseColor(
      style.color || (tag === "font" ? (element.getAttribute("color") ?? "") : ""),
    );
    // Black is the default; white text comes from dark pages and would be invisible.
    if (color === "#000000" || (color === "#ffffff" && !shaded)) marks.delete("textColor");
    else if (color) marks.set("textColor", { type: "textColor", attrs: { color } } as MarkJSON);
    const background = cell ? null : parseColor(style.backgroundColor);
    if (background === "#ffffff") marks.delete("highlight");
    else if (background) {
      marks.set("highlight", { type: "highlight", attrs: { color: background } } as MarkJSON);
    }
  }
  return marks;
}

/** `<font size>`'s 1 to 7, in half-points. */
const FONT_SIZES = [0, 15, 20, 24, 27, 36, 48, 72];
/** The first font a CSS `font-family` names, but not a generic one (`serif`, `system-ui`…). */
function fontOf(family: string | null): string | null {
  const name =
    (family ?? "")
      .split(",")[0]
      ?.trim()
      .replace(/^["']|["']$/g, "") ?? "";
  const generic =
    /^(?:serif|sans-serif|monospace|cursive|fantasy|inherit|initial|unset|-.*|ui-.*|system-ui)$/i;
  return name && name.length <= 60 && !generic.test(name) ? writable(name) : null;
}

/** A block's own alignment (`text-align`, or the old `align` attribute), or undefined. */
function alignOf(element: Element): Alignment | undefined {
  const value = (
    (element as HTMLElement).style?.textAlign ||
    element.getAttribute("align") ||
    ""
  ).toLowerCase();
  if (value === "left" || value === "start") return "start";
  if (value === "center" || value === "-webkit-center") return "center";
  if (value === "right" || value === "end") return "end";
  if (value === "justify") return "justify";
  return undefined;
}

/**
 * A page break in pasted HTML: Foli's own `<br data-page-break>`, or a `<br>` or `<hr>` styled
 * to break the page (Word writes `<br clear=all style='page-break-before:always'>`, Google Docs
 * `<hr style="page-break-before:always;display:none">`).
 *
 * shortcut: a block styled to break before or after it (`<p style="page-break-before:always">`) loses the break; map it when a real capture needs it.
 */
function isPageBreak(element: Element): boolean {
  if (element.localName !== "br" && element.localName !== "hr") return false;
  if (element.hasAttribute(PAGE_BREAK_ATTR)) return true;
  const style = element.getAttribute("style") ?? "";
  // Anchored on a property start, so Word's `mso-column-break-before` (a column break) is not one.
  return /(?:^|[;\s])(?:page-)?break-(?:before|after)\s*:\s*(?:always|page)/i.test(style);
}

/** Hidden text, Word's list bullets and empty-paragraph fillers. */
function isNoise(element: Element): boolean {
  const style = element.getAttribute("style") ?? "";
  if (/mso-list:\s*ignore|mso-hide:\s*all/i.test(style)) return true;
  if ((element as HTMLElement).style?.display === "none" || element.hasAttribute("hidden")) {
    return true;
  }
  return element.localName === "o:p" && !element.textContent?.replace(/[\s ]/g, "");
}

/**
 * A Word list paragraph (`style="mso-list:l0 level2 lfo1"`): its list and level, and from its
 * marker (the `mso-list:Ignore` span Word adds for other apps) whether it is numbered and
 * where the numbering starts. Best effort: a marker ending in "." or ")" is a number or
 * letter (numbered); anything else ("·", "o", "§") a bullet.
 */
function wordListItem(
  element: Element,
): { list: string; level: number; ordered: boolean; start: number } | null {
  const match = /mso-list:\s*(l\d+)\s+level(\d+)/i.exec(element.getAttribute("style") ?? "");
  if (!match) return null;
  let marker = "";
  for (const child of element.querySelectorAll("[style]")) {
    if (/mso-list:\s*ignore/i.test(child.getAttribute("style") ?? "")) {
      marker = (child.textContent ?? "").replace(/[\s ]+/g, "");
      break;
    }
  }
  // "1.", "a)", "(iv)", and multi-level "1.2." or "1.2": numbered; its last part is its number.
  const ordered = /^\(?[0-9a-zA-Z]{1,6}(?:\.[0-9]{1,6})*[.)]$|^\d{1,6}(?:\.\d{1,6})+$/.test(marker);
  const number = /(\d+)[.)]?$/.exec(marker);
  return {
    list: match[1] as string,
    level: Number(match[2]),
    ordered,
    start: ordered && number ? Number(number[1]) : 1,
  };
}

interface Container {
  node: BlockNode;
  kind: "doc" | "list" | "item";
  /** An item the reader opened itself (text directly in a list, a list nested in a list). */
  implicit?: boolean;
  /** Where a list goes when it closes (lists with no items are dropped). */
  parent?: BlockNode[];
  /** A Word list paragraph's list and level (Word lists are flat paragraphs). */
  word?: { list: string; level: number; ordered: boolean };
}

/** A list item must start with a paragraph: a heading becomes one, else one is added. */
function finishItem(item: BlockNode): void {
  if (!item.content) item.content = [];
  const content = item.content as BlockNode[];
  const first = content[0];
  if (first?.type === "heading") {
    first.type = "paragraph";
    const align = first.attrs?.align;
    if (align) first.attrs = { align };
    else delete first.attrs;
  } else if (first?.type !== "paragraph") {
    content.unshift({ type: "paragraph" });
  }
}

/**
 * Own HTML reader: maps known tags and inline styles to the schema (paragraphs, headings,
 * lists, rules; bold, italic, underline, strike, links, colors; alignment), drops everything
 * else. The HTML is parsed into an inert document and never inserted. Schema v2 has no tables
 * nor pictures: here a table's cells are paragraphs and images are left out (a paste into an
 * editor keeps both).
 */
export function htmlToDoc(html: string): DocJSON | null {
  return readHTML(html)?.content ?? null;
}

/** Tables inside tables past this are read as their cells' paragraphs. */
const MAX_NESTING = 8;

/**
 * `htmlToDoc`, plus whether the HTML had no block elements (`Pasted.open`). With `rich`, its
 * tables as tables and its images as pictures, in the document's own form, `width` twips wide at
 * most, and what is known of those images.
 */
function readHTML(
  html: string,
  rich?: { width: number; look: boolean },
): { content: DocJSON; open: boolean; pictures: PastedPicture[] } | null {
  const parsed = new DOMParser().parseFromString(html, "text/html");
  if (rich) inlineSheet(parsed, rich.look);
  const pictures: PastedPicture[] = [];
  let nesting = 0;
  const doc: BlockNode = { type: "doc", content: [] };
  const stack: Container[] = [{ node: doc, kind: "doc" }];
  let inline: InlineJSON[] | null = null;
  let blockType: "paragraph" | "heading" = "paragraph";
  let level = 1;
  let blockAlign: Alignment | undefined;
  let blockPre = false;
  let sawBlock = false;
  let afterSpace = true; // collapse leading and repeated whitespace like HTML layout does

  const top = () => stack[stack.length - 1] as Container;
  /** Where blocks go now: the open item or the document (text directly in a list gets an item). */
  const container = (): BlockNode[] => {
    if (top().kind === "list") {
      const item: BlockNode = { type: "listItem", content: [] };
      (top().node.content as BlockNode[]).push(item);
      stack.push({ node: item, kind: "item", implicit: true });
    }
    return top().node.content as BlockNode[];
  };
  const lastBlock = (): BlockNode | undefined => {
    const blocks = top().node.content as BlockNode[];
    return blocks[blocks.length - 1];
  };

  const open = (
    type: "paragraph" | "heading",
    headingLevel = 1,
    pre = false,
    align: Alignment | undefined = undefined,
  ) => {
    inline = [];
    blockType = type;
    level = headingLevel;
    blockAlign = align;
    blockPre = pre;
    afterSpace = true;
  };
  const close = (keepEmpty: boolean) => {
    if (!inline) return;
    const last = inline[inline.length - 1];
    if (last?.type === "hardBreak") inline.pop(); // a trailing <br> adds no line in HTML
    const tail = inline[inline.length - 1];
    if (tail?.type === "text" && !blockPre) tail.text = trimSpaces(tail.text);
    // `<p>&nbsp;</p>` is how Outlook and some web editors write an empty line: no text.
    if (keepEmpty && inline.length === 1 && tail?.type === "text" && /^ $/.test(tail.text))
      inline = [];
    // Non-breaking spaces survive the trimming above, then become ordinary spaces.
    for (const node of inline) {
      if (node.type === "text") node.text = node.text.replace(/ /g, " ");
    }
    const content = inline.filter((node) => node.type !== "text" || node.text);
    inline = null;
    if (!content.length && !keepEmpty) return;
    const attrs: Record<string, unknown> = {};
    if (blockType === "heading") attrs.level = level;
    if (blockAlign && blockAlign !== "start") attrs.align = blockAlign;
    container().push({
      type: blockType,
      ...(Object.keys(attrs).length ? { attrs } : {}),
      ...(content.length ? { content } : {}),
    });
  };
  const addText = (given: string, marks: Marks, pre: boolean) => {
    // A form feed or vertical tab is white space in HTML, not a character to drop.
    const raw = writable(given.replace(/[\v\f]/g, " "));
    // Source formatting between blocks ("</p>\n<br>\n<p>") is not content.
    if (!inline && !pre && !/[^ \t\n\r\f]/.test(raw)) return;
    if (!inline) {
      // Text of its own after Word list paragraphs ends them (it is not part of an item).
      if (stack.some((entry) => entry.word)) closeWordLists();
      open("paragraph", 1, pre);
    }
    const lines = pre ? raw.replace(/\r\n?/g, "\n").split("\n") : [raw];
    lines.forEach((line, i) => {
      if (i > 0) addBreak();
      let text = pre ? line : line.replace(/[ \t\n\r\f]+/g, " ");
      if (!pre && afterSpace) text = text.replace(/^ /, "");
      if (!text) return;
      afterSpace = !pre && text.endsWith(" ");
      // A link's own look (Google Docs' blue underline) is the link's, not formatting.
      const markJSON = [...marks.values()].filter(
        (mark) => !marks.has("link") || (mark.type !== "underline" && mark.type !== "textColor"),
      );
      (inline as InlineJSON[]).push({
        type: "text",
        text,
        ...(markJSON.length ? { marks: markJSON } : {}),
      } as InlineJSON);
    });
  };
  /** An explicit page break: in the open block, else at the end of the previous textblock. */
  const addPageBreak = () => {
    const previous = lastBlock();
    if (inline) inline.push({ type: "pageBreak" });
    else if (previous && (previous.type === "paragraph" || previous.type === "heading")) {
      previous.content = [...(previous.content ?? []), { type: "pageBreak" }];
    } else {
      open("paragraph");
      (inline as InlineJSON[] | null)?.push({ type: "pageBreak" });
    }
    afterSpace = true;
  };
  const addBreak = () => {
    // A <br> between blocks is an empty line (Google Docs writes empty paragraphs this way).
    if (!inline) {
      container().push({ type: "paragraph" });
      return;
    }
    const list = inline as InlineJSON[];
    const tail = list[list.length - 1];
    if (tail?.type === "text") tail.text = trimSpaces(tail.text);
    list.push({ type: "hardBreak" });
    afterSpace = true;
  };

  /** Closes the top container: an item gets its first paragraph, a list goes to its parent. */
  const pop = () => {
    const container = stack.pop() as Container;
    if (container.kind === "item" && container.implicit && !container.node.content?.length) {
      // An item opened for content that never came (`<ul><ul></ul></ul>`): not an empty bullet.
      const items = top().node.content as BlockNode[];
      items.splice(items.indexOf(container.node), 1);
      return;
    }
    if (container.kind === "item") finishItem(container.node);
    if (container.kind === "list" && container.node.content?.length) {
      container.parent?.push(container.node);
    }
  };
  /** Opens a list; one directly inside a list (sloppy HTML, Google Docs) nests in its last item. */
  const openList = (ordered: boolean, start: number, word?: Container["word"]) => {
    close(false);
    if (top().kind === "list") {
      const items = top().node.content as BlockNode[];
      let item = items[items.length - 1];
      if (!item) {
        item = { type: "listItem", content: [] };
        items.push(item);
      }
      stack.push({ node: item, kind: "item", implicit: true });
    }
    const node: BlockNode = {
      type: ordered ? "orderedList" : "bulletList",
      ...(ordered && start !== 1 && Number.isInteger(start) && start >= 0 && start <= 99_999
        ? { attrs: { start } }
        : {}),
      content: [],
    };
    stack.push({
      node,
      kind: "list",
      parent: top().node.content as BlockNode[],
      ...(word && { word }),
    });
  };
  const openItem = (word?: Container["word"]) => {
    close(false);
    while (top().kind === "item" && (top().implicit || word)) pop();
    const item: BlockNode = { type: "listItem", content: [] };
    (top().node.content as BlockNode[]).push(item);
    stack.push({ node: item, kind: "item", ...(word && { word }) });
  };

  /** Word lists are flat paragraphs with levels: open and close lists to nest them. */
  const wordItem = (item: NonNullable<ReturnType<typeof wordListItem>>) => {
    close(false);
    const wordList = () => {
      for (let i = stack.length - 1; i > 0; i--) {
        const entry = stack[i] as Container;
        if (entry.kind === "list" && entry.word) return { entry, index: i };
      }
      return null;
    };
    for (let found = wordList(); found; found = wordList()) {
      const { word } = found.entry;
      if (!word) break;
      const same =
        word.level === item.level && word.list === item.list && word.ordered === item.ordered;
      if (word.level < item.level || (same && word.level === item.level)) break;
      while (stack.length > found.index) pop();
    }
    const current = wordList();
    const word = { list: item.list, level: item.level, ordered: item.ordered };
    if (!current || current.entry.word?.level !== item.level) {
      openList(item.ordered, item.start, word);
    } else {
      // A sibling item: close the previous one (and anything nested in it).
      while (stack.length > current.index + 1) pop();
    }
    openItem(word);
  };
  const closeWordLists = () => {
    close(false);
    while (stack.some((entry) => entry.word)) pop();
  };

  /** An `<img>`: a picture in the line, its image to be found by the view. */
  const addPicture = (element: Element, marks: Marks) => {
    if (!rich) return;
    // A name of its own wherever it goes: another editor's paste of the same moment, or one
    // undone here, must not have it (its image comes later, and is given by this name).
    const picture = pictureOf(element, `pasted-${Math.random().toString(36).slice(2, 12)}`);
    if (!picture) return;
    pictures.push(picture);
    if (!inline) {
      if (stack.some((entry) => entry.word)) closeWordLists();
      open("paragraph");
    }
    const link = marks.get("link");
    (inline as unknown as BlockNode[]).push({
      type: "picture",
      attrs: {
        resource: picture.key,
        ...pictureSize(picture, rich.width),
        ...(picture.alt ? { alt: picture.alt } : picture.alt === "" ? { decorative: true } : {}),
      },
      ...(link ? { marks: [link] } : {}),
    });
    afterSpace = false;
  };
  /** A table's cell, read apart: nothing opened in it is seen outside, nor what is outside in it. */
  const readCell = (cell: Element, row: Element, shaded: boolean, context: Context) => {
    const read: BlockNode = { type: "tableCell", content: [] };
    const outer = stack.splice(0, stack.length, { node: read, kind: "doc" });
    const outside = marksOf(row, context.marks, shaded, rich?.look);
    const marks = marksOf(cell, outside, shaded, rich?.look);
    const bold = /^(normal|[1-5]00)$/.test((cell as HTMLElement).style?.fontWeight ?? "");
    const header = cell.localName === "th";
    if (header && !bold) marks.set("bold", { type: "bold" });
    const child: Context = {
      marks,
      pre: /^pre/.test((cell as HTMLElement).style?.whiteSpace ?? ""),
      align: alignOf(cell) ?? alignOf(row) ?? (header ? "center" : undefined),
      shaded,
    };
    open("paragraph", 1, child.pre, child.align);
    let hasBlock = false;
    for (const node of cell.childNodes) hasBlock = walk(node, child) || hasBlock;
    close(!hasBlock);
    while (stack.length > 1) pop();
    stack.splice(0, stack.length, ...outer);
    return read.content as BlockNode[];
  };

  interface Context {
    marks: Marks;
    /** In a table's cell with a color of its own. */
    shaded?: boolean | undefined;
    pre: boolean;
    align: Alignment | undefined;
  }

  /** Walks `node`; returns whether it contained a block element. */
  const walk = (node: Node, context: Context): boolean => {
    if (node.nodeType === 3) {
      addText((node as Text).data, context.marks, context.pre);
      return false;
    }
    if (node.nodeType !== 1) return false; // comments (Word's conditional comments), etc.
    const element = node as Element;
    const tag = element.localName;
    // Before the noise check: Google Docs hides its page-break <hr> (display: none).
    if (isPageBreak(element)) {
      // Word has no page break in a table's cell.
      if (!nesting) addPageBreak();
      return false;
    }
    if (tag === "img" && !isNoise(element)) addPicture(element, context.marks);
    if (SKIPPED_TAGS.has(tag) || isNoise(element)) return false;
    if (tag === "br") {
      // Chrome marks "the copied range ended with a line break" this way; it is not content.
      if (!element.classList.contains("Apple-interchange-newline")) addBreak();
      return false;
    }
    const whiteSpace = (element as HTMLElement).style?.whiteSpace ?? "";
    const child: Context = {
      marks: marksOf(element, context.marks, context.shaded, rich?.look),
      pre: context.pre || tag === "pre" || whiteSpace.startsWith("pre"),
      align: BLOCK_TAGS.has(tag) ? (alignOf(element) ?? context.align) : context.align,
      shaded: context.shaded,
    };
    const children = () => {
      let hasBlock = false;
      for (const node of element.childNodes) hasBlock = walk(node, child) || hasBlock;
      return hasBlock;
    };
    if (!BLOCK_TAGS.has(tag)) return children();
    sawBlock = true;
    // Word list paragraphs: <p> only (a numbered Word heading stays a heading), and not inside an
    // HTML list (Outlook writes `<li style="mso-list:…">` in real lists).
    const word =
      tag === "p" && !stack.some((entry) => entry.kind === "list" && !entry.word)
        ? wordListItem(element)
        : null;
    if (word) {
      wordItem(word);
      open("paragraph", 1, child.pre, child.align);
      children();
      close(true);
      return true;
    }
    // Word wraps its content in a <div>: only a block of its own content ends Word lists.
    if (!/^(div|body|section|article|main)$/.test(tag)) closeWordLists();
    // A list or item closes everything opened inside it, so unbalanced input cannot leak.
    const base = stack.length;
    const closeTo = (height: number) => {
      close(false);
      while (stack.length > height) pop();
    };
    if (tag === "ul" || tag === "ol") {
      const start = Number.parseInt(element.getAttribute("start") ?? "", 10);
      openList(tag === "ol", Number.isNaN(start) ? 1 : start);
      children();
      closeTo(base);
      return true;
    }
    if (tag === "li" && stack.some((entry) => entry.kind === "list")) {
      // Inside a list item that is itself still open, an <li> is a sibling: close down to a list.
      while (top().kind === "item") closeTo(stack.length - 1);
      const height = stack.length;
      openItem();
      children();
      closeTo(height);
      return true;
    }
    if (tag === "table" && rich && nesting < MAX_NESTING) {
      close(false);
      nesting++;
      const table = readTable(element, rich.width, isNoise, (cell, { row, shaded }) =>
        readCell(cell, row, shaded, child),
      );
      nesting--;
      if (table) {
        for (const caption of element.children)
          if (caption.localName === "caption") walk(caption, child);
        container().push(table);
        return true;
      }
    }
    if (tag === "hr") {
      close(false);
      container().push({ type: "horizontalRule" });
      return true;
    }
    close(false);
    const heading = /^h([1-6])$/.exec(tag);
    open(
      heading ? "heading" : "paragraph",
      heading ? Number(heading[1]) : 1,
      child.pre,
      child.align,
    );
    const hasBlock = children();
    // <p></p> is an empty line; a container such as <div><p>…</p></div> adds none.
    close(!hasBlock && !/^(ol|ul|dl|table|tbody|thead|tfoot|tr|li)$/.test(tag));
    return true;
  };

  walk(parsed.body, { marks: new Map(), pre: false, align: undefined });
  close(false);
  while (stack.length > 1) pop();
  const content = doc.content as BlockNode[];
  return content.length
    ? { content: { type: "doc", content } as unknown as DocJSON, open: !sawBlock, pictures }
    : null;
}
