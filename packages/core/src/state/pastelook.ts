/**
 * How pasted content looks (52.4, ADR-0028): Word's Keep Source Formatting and Merge Formatting,
 * done to the content's JSON as `fitPaste` fits it. The document's own styles are the default and
 * need nothing here; plain text has no look.
 */

import { deepEqual } from "../model/attrs.js";
import type { MarkJSON, NodeJSON } from "../model/index.js";
import type { ParagraphPropertiesJSON } from "../v3/document.js";
import type { ParagraphFormat, Resolver, RunFormat } from "../v3/resolve.js";
import { PARAGRAPH_PROPERTY_KEYS, RUN_PROPERTY_MARKS } from "../v3/schema.js";
import { withPlainColors } from "../v3/themecolor.js";

/**
 * How a paste looks: as where it was copied (`"source"`), its styles as this document has them
 * (`"styles"`, Word's Use Destination Styles), as the text around it with its bold, italic and
 * underlined words (`"merge"`), or its text alone (`"text"`).
 */
export type PasteMode = "source" | "styles" | "merge" | "text";
export const PASTE_MODES: readonly PasteMode[] = ["source", "styles", "merge", "text"];

type Json = Record<string, unknown>;
const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);

/** Where something is taken away: text shown plain on a style that has it. */
const TOGGLES = ["caps", "smallCaps", "strike", "doubleStrike", "hidden"] as const;

/** The marks that make text of `to` look as `from`. */
function runDifference(from: RunFormat, to: RunFormat): MarkJSON[] {
  const out: MarkJSON[] = [];
  const add = (type: string, attrs: Json) => out.push({ type, attrs } as MarkJSON);
  if (from.bold !== to.bold || from.boldCs !== to.boldCs)
    add("bold", { value: from.bold, complexScript: from.boldCs });
  if (from.italic !== to.italic || from.italicCs !== to.italicCs)
    add("italic", { value: from.italic, complexScript: from.italicCs });
  for (const type of TOGGLES) if (from[type] !== to[type]) add(type, { value: from[type] });
  if (from.underline !== to.underline || from.underlineColor !== to.underlineColor)
    add("underline", {
      style: from.underline ?? "none",
      ...(from.underlineColor ? { color: from.underlineColor } : {}),
    });
  if (!same(from.font, to.font))
    add("font", Object.fromEntries(Object.entries(from.font).filter(([, name]) => name)));
  if (from.size !== to.size || from.sizeCs !== to.sizeCs)
    add("fontSize", { value: from.size, complexScript: from.sizeCs });
  if (from.color !== to.color) add("color", { value: from.color ?? "auto" });
  if (from.highlight !== to.highlight) add("highlight", { value: from.highlight ?? "none" });
  if (from.shading !== to.shading)
    add("shading", { pattern: "clear", fill: from.shading ?? "auto" });
  if (from.verticalAlign !== to.verticalAlign) add("verticalAlign", { value: from.verticalAlign });
  if (from.characterSpacing !== to.characterSpacing)
    add("characterSpacing", { value: from.characterSpacing });
  if (from.position !== to.position) add("position", { value: from.position });
  return out;
}

/** The paragraph properties that make a paragraph of `to` look as `from`. */
function paragraphDifference(from: ParagraphFormat, to: ParagraphFormat): ParagraphPropertiesJSON {
  const out: ParagraphPropertiesJSON = {};
  if (from.justification !== to.justification) out.justification = from.justification ?? "left";
  if (!same(from.indent, to.indent)) {
    const { left, right, firstLine, hanging } = from.indent;
    out.indent = { left, right, ...(hanging ? { hanging } : { firstLine }) };
  }
  if (!same(from.spacing, to.spacing))
    out.spacing = { ...from.spacing, line: from.spacing.line ?? 240 };
  for (const key of ["keepNext", "keepLines", "widowControl", "contextualSpacing"] as const)
    if (from[key] !== to[key]) out[key] = from[key];
  if (!same(from.shading, to.shading))
    out.shading = from.shading ?? { pattern: "clear", fill: "auto" };
  if (!same(from.borders, to.borders)) {
    const none = Object.keys(to.borders ?? {}).map((side) => [side, { style: "nil" }]);
    out.borders = { ...Object.fromEntries(none), ...from.borders };
  }
  if (!same(from.tabs, to.tabs))
    out.tabs = [
      ...to.tabs
        .filter((stop) => !from.tabs.some((t) => t.position === stop.position))
        .map(({ position }) => ({ position, kind: "clear" })),
      ...from.tabs.map(({ leader, ...stop }) => ({ ...stop, ...(leader ? { leader } : {}) })),
    ].sort((a, b) => a.position - b.position);
  return out;
}

const withMarks = (marks: readonly MarkJSON[] | undefined, more: readonly MarkJSON[]) => [
  ...(marks ?? []).filter((mark) => !more.some((other) => other.type === mark.type)),
  ...more,
];

/**
 * Gives `fitted` (changed in place) direct formatting where this document's styles and defaults
 * show it another way than the document it was copied from did. `origin` is what each node was;
 * `joined`, the attributes of the paragraph the first one's text goes into, if it does.
 *
 * shortcut: a table style of the same name is this document's, and what its text takes from it;
 * compare the cells' formats too when a pasted table is seen to look other.
 * @internal
 */
export function keepLook(
  fitted: NodeJSON,
  origin: ReadonlyMap<NodeJSON, NodeJSON>,
  source: Resolver,
  target: Resolver,
  joined: Json | null = null,
): void {
  if (fitted.type !== "paragraph") {
    for (const [i, child] of (fitted.content ?? []).entries())
      keepLook(child, origin, source, target, i ? null : joined);
    return;
  }
  const was = source.paragraph((origin.get(fitted)?.attrs ?? {}) as Json);
  const attrs = { ...(fitted.attrs as Json | undefined) };
  const is = target.paragraph(joined ?? attrs);
  const mark = origin.get(fitted)?.attrs?.markFormat as MarkJSON[] | null | undefined;
  const own = attrs.markFormat as MarkJSON[] | null | undefined;
  const ends = runDifference(source.run(was.run, mark ?? []), target.run(is.run, own ?? []));
  if (ends.length) attrs.markFormat = withMarks(own ?? [], ends);
  // A color of another theme comes as it was drawn: its link would take this one's.
  const look = deepEqual(source.theme, target.theme)
    ? was.paragraph
    : withPlainColors(was.paragraph, source.theme);
  Object.assign(attrs, paragraphDifference(look, is.paragraph));
  if (Object.keys(attrs).length) fitted.attrs = attrs;
  for (const child of fitted.content ?? []) {
    if (child.type !== "text") continue;
    const from = source.run(was.run, origin.get(child)?.marks ?? []);
    const more = runDifference(from, target.run(is.run, child.marks ?? []));
    if (more.length) child.marks = withMarks(child.marks, more);
  }
}

const EMPHASIS = new Set(["bold", "italic", "underline"]);
/** What a merged paragraph keeps of its own: its number, and what is not a look. */
const KEPT = new Set(["numbering", "section", "controls", "attributes", "revision"]);

/**
 * `json` without its look, for Merge Formatting: styles, fonts, colors and paragraph formatting go
 * (before their definitions are asked for), its lists stay lists. Bold, italic and underline stay
 * where only a part of the text has them, as Word takes them for emphasis.
 * @internal
 */
export function withoutLook(json: NodeJSON): NodeJSON {
  const all = new Set(EMPHASIS);
  const whole = (node: NodeJSON): void => {
    if (node.type === "text")
      for (const type of all)
        if (!node.marks?.some((m) => m.type === type && isOn(m))) all.delete(type);
    node.content?.forEach(whole);
  };
  whole(json);
  const strip = (node: NodeJSON): NodeJSON => {
    // A link still looks like one.
    const linked = node.marks?.some((m) => m.type === "link");
    const marks = node.marks?.filter(
      (m) =>
        !RUN_PROPERTY_MARKS.includes(m.type) ||
        (linked && m.type === "characterStyle") ||
        (EMPHASIS.has(m.type) && !all.has(m.type) && isOn(m)),
    );
    const attrs =
      node.type === "paragraph"
        ? Object.fromEntries(Object.entries(node.attrs ?? {}).filter(([key]) => KEPT.has(key)))
        : node.attrs;
    const { marks: _marks, attrs: _attrs, content, ...rest } = node;
    return {
      ...rest,
      ...(attrs && Object.keys(attrs).length ? { attrs } : {}),
      ...(marks?.length ? { marks } : {}),
      ...(content ? { content: content.map(strip) } : {}),
    };
  };
  return strip(json);
}

const isOn = (mark: MarkJSON) => mark.attrs?.value !== false && mark.attrs?.style !== "none";

/**
 * Gives content without a look of its own that of where it goes: the paragraph's formatting
 * (`around`: its attributes; its list too, for what is in none), and `marks`, what typing there
 * gets, under the emphasis it kept. A table's paragraphs take the text's look only.
 * @internal
 */
export function takeLook(json: NodeJSON, around: Json, marks: readonly MarkJSON[]): NodeJSON {
  const given = Object.fromEntries(
    PARAGRAPH_PROPERTY_KEYS.flatMap((key) => (around[key] == null ? [] : [[key, around[key]]])),
  );
  const give = (node: NodeJSON, top: boolean): NodeJSON => {
    if (node.type === "text") return { ...node, marks: withMarks(marks, node.marks ?? []) };
    const attrs = top && node.type === "paragraph" ? { ...given, ...node.attrs } : node.attrs;
    return {
      ...node,
      ...(attrs ? { attrs } : {}),
      ...(node.content ? { content: node.content.map((child) => give(child, node === json)) } : {}),
    };
  };
  return give(json, false);
}
