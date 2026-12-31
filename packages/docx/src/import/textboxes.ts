/**
 * Text boxes (Phase 33, ADR-0016): a run's `mc:AlternateContent` whose Choice is a DrawingML
 * text box (`wps:wsp` holding `wps:txbx`, a rectangle), a bare such `w:drawing`, or a VML one
 * (`w:pict` with a `v:shape` or `v:rect` holding `v:textbox`). Its `w:txbxContent` becomes a story
 * of kind `textBox`, read with the body's reader; the node keeps what it is drawn with (size,
 * position, wrapping, fill, outline, insets) and the run content verbatim. Anything else (a
 * shape that is not a rectangle, a rotated or linked box, a group, a box in a note or comment or
 * in another box) stays opaque.
 */
import type { NodeJSON, StoryJSON } from "@folijs/core";
import {
  COLOR_CHANGES,
  type ColorChangeJSON,
  type ColorLinkJSON,
  changedColor,
  LINK_NAMES,
  STANDARD_COLORS,
  themeSlot,
} from "@folijs/core/internal";
import type { DocxPackage } from "../package.js";
import type { XmlElement } from "../xml.js";
import { A, elements, integer, isW, REL } from "./ooxml.js";
import { theme } from "./parts.js";
import { floatOf, WP } from "./pictures.js";
import { type Context, sourceOf } from "./properties.js";

/** @internal */
export const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
/** @internal */
export const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
/** @internal */
export const V = "urn:schemas-microsoft-com:vml";
const W10 = "urn:schemas-microsoft-com:office:word";
const MAX_EMU = 2_147_483_647;

/**
 * Word's insets when none are given: 0.1" left and right, 0.05" top and bottom.
 * @internal
 */
export const DEFAULT_INSET = { left: 91_440, top: 45_720, right: 91_440, bottom: 45_720 };

/**
 * What reading a text box needs beyond a part's context.
 * @internal
 */
export interface TextBoxContext extends Context {
  readonly pkg?: DocxPackage | undefined;
  /** The theme's colors, when known without the package (export). */
  readonly colors?: Readonly<Record<string, string>> | undefined;
  /** The part has colors of its own (a chart's override of the theme): what it says is no link. */
  readonly ownColors?: boolean | undefined;
  /**
   * Colors as the reader gave them before schema 20 (Phase 55), to tell what a document saved
   * then did not change: no links, four of the changes, no colors without a theme part.
   */
  readonly before20?: boolean | undefined;
  /** What the box is in: a box in a note, a comment or a box stays opaque. */
  readonly story?: string | undefined;
  /** Where the part's text boxes go, and the prefix of their ids (`textbox:`, `textbox:rId7/`). */
  readonly textBoxes?: { readonly stories: Map<string, StoryJSON>; readonly prefix: string };
}

/** @internal */
export const kid = (el: XmlElement | undefined, ns: string, local: string) =>
  el?.children.find(
    (c): c is XmlElement => c.kind === "element" && c.ns === ns && c.local === local,
  );

/** @internal */
export function descendant(
  el: XmlElement | undefined,
  ns: string,
  local: string,
): XmlElement | undefined {
  if (!el) return undefined;
  for (const c of el.children) {
    if (c.kind !== "element") continue;
    if (c.ns === ns && c.local === local) return c;
    const found = descendant(c, ns, local);
    if (found) return found;
  }
  return undefined;
}

/** @internal */
export const plain = (el: XmlElement | undefined, local: string) =>
  el?.attributes.find((a) => a.local === local && !a.prefix)?.value;

/** @internal */
export const emu = (value: string | undefined) => {
  const n = integer(value);
  return n !== undefined && n >= 0 && n <= MAX_EMU ? n : undefined;
};

/** The theme's colors of a package, read once. */
const themes = new WeakMap<DocxPackage, Readonly<Record<string, string>>>();
/** @internal */
export function themeColors(context: TextBoxContext): Readonly<Record<string, string>> {
  if (context.colors || !context.pkg) return context.colors ?? {};
  let found = themes.get(context.pkg);
  if (!found) {
    found = {};
    try {
      const rel = context.pkg
        .relationships(context.pkg.mainDocument)
        .find((r) => r.type === REL.theme && !r.external);
      // Without a theme part Word takes Office's colors.
      if (!rel) found = STANDARD_COLORS;
      const root = rel?.partName ? context.pkg.xml(rel.partName).root : undefined;
      if (root) found = theme(root, context)?.colors ?? {};
    } catch {}
    themes.set(context.pkg, found);
  }
  return context.before20 && found === STANDARD_COLORS ? {} : found;
}

const mapped = new WeakMap<DocxPackage, boolean>();
/** The slots Word's names mean unless the settings say otherwise (`w:clrSchemeMapping`). */
const MAPPING: Readonly<Record<string, string>> = {
  bg1: "light1",
  t1: "dark1",
  bg2: "light2",
  t2: "dark2",
};
/** Whether the package's settings give its theme's slots other meanings than Word's own. */
function remapped(pkg: DocxPackage): boolean {
  let found = mapped.get(pkg);
  if (found === undefined) {
    found = false;
    try {
      const rel = pkg
        .relationships(pkg.mainDocument)
        .find((r) => /\/settings$/.test(r.type) && !r.external);
      const map = rel?.partName
        ? elements(pkg.xml(rel.partName).root).find((e) => isW(e, "clrSchemeMapping"))
        : undefined;
      found = !!map?.attributes.some(
        (a) => a.ns && a.prefix !== "xmlns" && a.value !== (MAPPING[a.local] ?? a.local),
      );
    } catch {}
    mapped.set(pkg, found);
  }
  return found;
}

/** Whether colors read here follow the document's theme: they get a link to it. @internal */
export const followsTheme = (context: TextBoxContext): boolean =>
  !context.ownColors && !context.before20 && !(context.pkg && remapped(context.pkg));

const PRESET: Record<string, string> = { black: "000000", white: "FFFFFF" };
const CHANGES: ReadonlySet<string> = new Set(COLOR_CHANGES);
/** The changes read before schema 20, in the order they were made in, whatever the file's. */
const CHANGES_BEFORE_20 = ["shade", "tint", "lumMod", "lumOff"] as const;

/**
 * A color as a drawing has it: what it gives in the theme, and its link to it, if it follows it.
 * @internal
 */
export interface Paint {
  readonly color: string;
  readonly theme?: ColorLinkJSON;
}

/** `paint`'s link under `key`, when it has one. @internal */
export const linkUnder = (
  key: string,
  paint: Paint | null | undefined,
): Record<string, ColorLinkJSON> => (paint?.theme ? { [key]: paint.theme } : {});

/**
 * A DrawingML color element (`a:srgbClr`, `a:schemeClr`…) with its changes in their order;
 * `placeholder` is what a theme style's `phClr` stands for.
 * @internal
 */
export function paintOf(
  el: XmlElement | undefined,
  context: TextBoxContext,
  placeholder?: Paint,
): Paint | undefined {
  if (!el || el.ns !== A) return undefined;
  const val = plain(el, "val");
  let hex: string | undefined;
  let link: ColorLinkJSON | undefined;
  if (el.local === "srgbClr") hex = val;
  else if (el.local === "sysClr") hex = plain(el, "lastClr");
  else if (el.local === "prstClr") hex = val ? PRESET[val] : undefined;
  else if (el.local === "schemeClr" && val === "phClr") {
    hex = placeholder?.color;
    link = placeholder?.theme;
  } else if (el.local === "schemeClr" && val) {
    const slot = themeSlot(val);
    hex = slot ? themeColors(context)[slot] : undefined;
    if (LINK_NAMES.includes(val) && followsTheme(context)) link = { color: val };
  }
  if (!hex || !/^[0-9A-Fa-f]{6}$/.test(hex)) return undefined;
  if (context.before20) {
    const changes = CHANGES_BEFORE_20.flatMap((type) => {
      const value = integer(plain(kid(el, A, type), "val"));
      return value === undefined ? [] : [{ type, value }];
    });
    return { color: changedColor(hex, changes) };
  }
  const mods: ColorChangeJSON[] = [];
  let whole = true;
  for (const change of elements(el)) {
    const value = integer(plain(change, "val"));
    // SmartArt's colors have every offset, most of them 0 (`a:alphaOff` too): no change.
    if (value === 0 && change.local.endsWith("Off")) continue;
    if (CHANGES.has(change.local) && value !== undefined && Math.abs(value) <= MAX_EMU)
      mods.push({ type: change.local as ColorChangeJSON["type"], value });
    else whole = false;
  }
  if (link?.mods) {
    // The placeholder's own changes first, from the theme's color: no rounding in between.
    const base = themeColors(context)[themeSlot(link.color) ?? ""];
    const all = [...link.mods, ...mods];
    if (base && whole && all.length <= 16)
      return { color: changedColor(base, all), theme: { color: link.color, mods: all } };
  }
  const color = changedColor(hex, mods);
  // Changed in a way Foli does not compute (`a:gray`, `a:comp`…): a color, no link.
  if (!link || !whole || link.mods || mods.length > 16) return { color };
  return { color, theme: mods.length ? { ...link, mods } : link };
}

/** The RRGGBB of `paintOf`. @internal */
export const colorOf = (
  el: XmlElement | undefined,
  context: TextBoxContext,
  placeholder?: Paint,
): string | undefined => paintOf(el, context, placeholder)?.color;

/** @internal */
export const firstColor = (el: XmlElement | undefined) =>
  el?.children.find((c) => c.kind === "element") as XmlElement | undefined;

/** A fill (`a:noFill`, `a:solidFill`, `a:gradFill`'s first stop) as its color, null for none. */
function fillOf(parent: XmlElement | undefined, context: TextBoxContext): Paint | null | undefined {
  if (kid(parent, A, "noFill")) return null;
  const solid = kid(parent, A, "solidFill");
  if (solid) return paintOf(firstColor(solid), context) ?? null;
  const gradient = kid(parent, A, "gradFill");
  if (gradient) return paintOf(firstColor(descendant(gradient, A, "gs")), context) ?? null;
  return undefined;
}

/** The text box's (or shape's) story read from `txbx` (`w:txbxContent`), added; its id. */
/** @internal */
export function addStory(
  txbx: XmlElement,
  context: TextBoxContext,
  read: (children: XmlElement["children"]) => NodeJSON[],
): string | undefined {
  const boxes = context.textBoxes;
  if (!boxes) return undefined;
  let n = 1;
  while (boxes.stories.has(`${boxes.prefix}${n}`)) n++;
  const id = `${boxes.prefix}${n}`;
  // Taken first: boxes in it (kept opaque) cannot take the id.
  const content = read(txbx.children);
  boxes.stories.set(id, {
    kind: "textBox",
    content: { type: "doc", content: content.length ? content : [{ type: "paragraph" }] },
  });
  return id;
}

/** Where text boxes may be: the body, headers and footers. */
/** @internal */
export const holdsBoxes = (context: TextBoxContext) =>
  !!context.textBoxes &&
  (context.story === undefined || context.story === "header" || context.story === "footer");

/**
 * The `textBox` node attributes of a run's child `el`, its story read and added; undefined for
 * anything Foli keeps opaque. `read` reads a text box's blocks (as a story of kind `textBox`).
 * @internal
 */
export function textBoxOf(
  el: XmlElement,
  context: TextBoxContext,
  read: (children: XmlElement["children"]) => NodeJSON[],
): Record<string, unknown> | undefined {
  if (!holdsBoxes(context)) return undefined;
  const found = boxOf(el, context);
  if (!found) return undefined;
  const story = addStory(found.txbx, context, read);
  if (!story) return undefined;
  return { story, ...found.attrs, ext: sourceOf(context, el) };
}

/**
 * What a text box's run content `el` says (its node's attributes but `story` and `ext`), and
 * the `w:txbxContent` Word reads; undefined for content Foli keeps opaque.
 * @internal
 */
export function boxOf(
  el: XmlElement,
  context: TextBoxContext,
): { attrs: Record<string, unknown>; txbx: XmlElement } | undefined {
  let found: { attrs: Record<string, unknown>; txbx: XmlElement } | undefined;
  if (el.ns === MC && el.local === "AlternateContent") {
    const choice = elements(el).find((c) => c.ns === MC && c.local === "Choice");
    const fallback = kid(el, MC, "Fallback");
    const drawing = choice && elements(choice).length === 1 ? elements(choice)[0] : undefined;
    if (drawing && isW(drawing, "drawing")) found = drawingBox(drawing, context);
    else if (!choice && fallback) {
      const pict = elements(fallback).length === 1 ? elements(fallback)[0] : undefined;
      if (pict && isW(pict, "pict")) found = vmlBox(pict);
    }
  } else if (isW(el, "drawing")) found = drawingBox(el, context);
  else if (isW(el, "pict")) found = vmlBox(el);
  return found;
}

/** A `w:drawing` holding one DrawingML text box. */
function drawingBox(
  drawing: XmlElement,
  context: TextBoxContext,
): { attrs: Record<string, unknown>; txbx: XmlElement } | undefined {
  const children = elements(drawing);
  const frame = kid(drawing, WP, "inline") ?? kid(drawing, WP, "anchor");
  if (!frame || children.length !== 1) return undefined;
  const float = frame.local === "anchor" ? floatOf(frame) : null;
  if (float === undefined) return undefined;
  const data = descendant(frame, A, "graphicData");
  if (plain(data, "uri") !== WPS) return undefined;
  const shape = data ? kid(data, WPS, "wsp") : undefined;
  const txbx = kid(
    kid(shape, WPS, "txbx"),
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "txbxContent",
  );
  const spPr = kid(shape, WPS, "spPr");
  const geometry = plain(kid(spPr, A, "prstGeom"), "prst");
  const xfrm = kid(spPr, A, "xfrm");
  const rotation = integer(plain(xfrm, "rot")) ?? 0;
  // A rectangle, upright: what Word's text box is. Shapes with text are Phase 34's.
  if (!txbx || !spPr || geometry !== "rect" || rotation % 21_600_000 !== 0) return undefined;
  const extent = kid(frame, WP, "extent");
  const width = emu(plain(extent, "cx"));
  const height = emu(plain(extent, "cy"));
  if (width === undefined || height === undefined) return undefined;
  const style = kid(shape, WPS, "style");
  const fill =
    fillOf(spPr, context) ?? paintOf(firstColor(kid(style, A, "fillRef")), context) ?? null;
  const ln = kid(spPr, A, "ln");
  const lnFill = ln ? fillOf(ln, context) : undefined;
  const lnColor =
    lnFill === undefined ? paintOf(firstColor(kid(style, A, "lnRef")), context) : lnFill;
  // A line with no width given is DrawingML's default, 0.75 pt (Word draws it so).
  const outline =
    lnColor && (ln || style) ? { ...lnColor, width: emu(plain(ln, "w")) ?? 9525 } : null;
  const body = kid(shape, WPS, "bodyPr");
  const inset = {
    left: emu(plain(body, "lIns")) ?? DEFAULT_INSET.left,
    top: emu(plain(body, "tIns")) ?? DEFAULT_INSET.top,
    right: emu(plain(body, "rIns")) ?? DEFAULT_INSET.right,
    bottom: emu(plain(body, "bIns")) ?? DEFAULT_INSET.bottom,
  };
  const anchor = plain(body, "anchor");
  const docPr = kid(frame, WP, "docPr");
  const alt = plain(docPr, "descr");
  const title = plain(docPr, "title");
  return {
    txbx,
    attrs: {
      width,
      height,
      ...(float ? { float } : {}),
      fill: fill?.color ?? null,
      ...linkUnder("fillTheme", fill),
      outline,
      ...(sameInset(inset) ? {} : { inset }),
      ...(anchor === "ctr"
        ? { verticalAlign: "center" }
        : anchor === "b"
          ? { verticalAlign: "bottom" }
          : {}),
      ...(kid(body, A, "spAutoFit") ? { autoFit: true } : {}),
      ...(alt !== undefined ? { alt } : {}),
      ...(title !== undefined ? { title } : {}),
    },
  };
}

/** @internal */
export const sameInset = (inset: Record<string, number>) =>
  inset.left === DEFAULT_INSET.left &&
  inset.top === DEFAULT_INSET.top &&
  inset.right === DEFAULT_INSET.right &&
  inset.bottom === DEFAULT_INSET.bottom;

/** A VML `style` as its properties. */
function styleOf(value: string | undefined): Map<string, string> {
  const out = new Map<string, string>();
  for (const part of (value ?? "").split(";")) {
    const at = part.indexOf(":");
    if (at > 0) out.set(part.slice(0, at).trim().toLowerCase(), part.slice(at + 1).trim());
  }
  return out;
}

const UNITS: Record<string, number> = {
  pt: 12_700,
  in: 914_400,
  cm: 360_000,
  mm: 36_000,
  px: 9525,
  pc: 152_400,
  "": 9525,
  emu: 1,
};

/** A VML length (`170pt`, `0.1in`, `12`) in EMU. */
function lengthOf(value: string | undefined): number | undefined {
  const match = /^(-?\d*\.?\d+)\s*([a-z]*)$/i.exec((value ?? "").trim());
  const unit = match ? UNITS[(match[2] ?? "").toLowerCase()] : undefined;
  if (!match || unit === undefined) return undefined;
  const n = Math.round(Number(match[1]) * unit);
  return Math.abs(n) <= MAX_EMU ? n : undefined;
}

const NAMED: Record<string, string> = {
  black: "000000",
  white: "FFFFFF",
  silver: "C0C0C0",
  gray: "808080",
  red: "FF0000",
  maroon: "800000",
  yellow: "FFFF00",
  olive: "808000",
  lime: "00FF00",
  green: "008000",
  aqua: "00FFFF",
  teal: "008080",
  blue: "0000FF",
  navy: "000080",
  fuchsia: "FF00FF",
  purple: "800080",
};

/** A VML color (`#f2f2f2`, `#fff`, `white [3212]`) as RRGGBB. */
function vmlColor(value: string | undefined, fallback: string): string | undefined {
  const v = (value ?? "").trim().split(/\s+/)[0]?.toLowerCase() ?? "";
  if (!v) return fallback;
  if (/^#[0-9a-f]{6}$/.test(v)) return v.slice(1).toUpperCase();
  if (/^#[0-9a-f]{3}$/.test(v))
    return [...v.slice(1)]
      .map((c) => c + c)
      .join("")
      .toUpperCase();
  return NAMED[v];
}

const off = (value: string | undefined) => value === "f" || value === "false";

/** VML's `mso-position-*-relative` to DrawingML's `relativeFrom`. */
const RELATIVE_H: Record<string, string> = {
  margin: "margin",
  page: "page",
  text: "column",
  char: "character",
  "left-margin-area": "leftMargin",
  "right-margin-area": "rightMargin",
  "inner-margin-area": "insideMargin",
  "outer-margin-area": "outsideMargin",
};
const RELATIVE_V: Record<string, string> = {
  margin: "margin",
  page: "page",
  text: "paragraph",
  line: "line",
  "top-margin-area": "topMargin",
  "bottom-margin-area": "bottomMargin",
  "inner-margin-area": "insideMargin",
  "outer-margin-area": "outsideMargin",
};
const ALIGNS = new Set(["left", "right", "center", "inside", "outside", "top", "bottom"]);
const VML_WRAPS: Record<string, string> = {
  square: "square",
  tight: "tight",
  through: "through",
  topAndBottom: "topAndBottom",
};

/** A VML text box: `w:pict` holding a text box shape (and its shape type) only. */
function vmlBox(
  pict: XmlElement,
): { attrs: Record<string, unknown>; txbx: XmlElement } | undefined {
  const shapes = elements(pict).filter((c) => !(c.ns === V && c.local === "shapetype"));
  const shape = shapes.length === 1 ? shapes[0] : undefined;
  if (!shape || shape.ns !== V || (shape.local !== "shape" && shape.local !== "rect"))
    return undefined;
  const type = plain(shape, "type");
  if (shape.local === "shape" && type !== "#_x0000_t202") return undefined;
  const textbox = kid(shape, V, "textbox");
  const txbx = kid(
    textbox,
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "txbxContent",
  );
  // Pictures and WordArt in the shape, or a linked box: kept opaque.
  if (!txbx || kid(shape, V, "imagedata") || kid(shape, V, "textpath")) return undefined;
  const style = styleOf(plain(shape, "style"));
  if (style.has("rotation") && Number.parseFloat(style.get("rotation") ?? "0") % 360 !== 0)
    return undefined;
  const width = lengthOf(style.get("width"));
  const height = lengthOf(style.get("height"));
  if (width === undefined || height === undefined || width < 0 || height < 0) return undefined;
  let float: Record<string, unknown> | null = null;
  if (style.get("position") === "absolute") {
    const axis = (
      relative: Record<string, string>,
      fallback: string,
      side: "horizontal" | "vertical",
      offsetKey: string,
    ) => {
      const relativeTo = relative[style.get(`mso-position-${side}-relative`) ?? "text"] ?? fallback;
      const align = style.get(`mso-position-${side}`);
      if (align && align !== "absolute" && ALIGNS.has(align)) return { relativeTo, align };
      const offset = lengthOf(style.get(`margin-${offsetKey}`) ?? style.get(offsetKey) ?? "0");
      return offset === undefined ? undefined : { relativeTo, offset };
    };
    const horizontal = axis(RELATIVE_H, "column", "horizontal", "left");
    const vertical = axis(RELATIVE_V, "paragraph", "vertical", "top");
    if (!horizontal || !vertical) return undefined;
    const wrapEl = kid(shape, W10, "wrap");
    const wrapType = plain(wrapEl, "type");
    const behind = Number.parseInt(style.get("z-index") ?? "0", 10) < 0;
    const wrap = wrapType ? VML_WRAPS[wrapType] : undefined;
    if (wrapType && wrapType !== "none" && !wrap) return undefined;
    const sideOf: Record<string, string> = {
      both: "bothSides",
      left: "left",
      right: "right",
      largest: "largest",
    };
    const side = sideOf[plain(wrapEl, "side") ?? ""];
    const distance = (key: string) =>
      Math.max(lengthOf(style.get(`mso-wrap-distance-${key}`)) ?? 0, 0);
    float = {
      horizontal,
      vertical,
      wrap: wrap ?? (behind ? "behind" : "inFront"),
      ...(side ? { side } : {}),
      distance: {
        top: distance("top"),
        bottom: distance("bottom"),
        left: distance("left"),
        right: distance("right"),
      },
    };
  }
  const fill = off(plain(shape, "filled"))
    ? null
    : (vmlColor(plain(shape, "fillcolor"), "FFFFFF") ?? null);
  const stroke = off(plain(shape, "stroked"))
    ? null
    : vmlColor(plain(shape, "strokecolor"), "000000");
  const outline = stroke
    ? {
        color: stroke,
        width: Math.max(lengthOf(plain(shape, "strokeweight") ?? "0.75pt") ?? 9525, 0),
      }
    : null;
  const insets = (plain(textbox, "inset") ?? "").split(",");
  const inset = {
    left: lengthOf(insets[0]) ?? DEFAULT_INSET.left,
    top: lengthOf(insets[1]) ?? DEFAULT_INSET.top,
    right: lengthOf(insets[2]) ?? DEFAULT_INSET.right,
    bottom: lengthOf(insets[3]) ?? DEFAULT_INSET.bottom,
  };
  const valid = Object.values(inset).every((n) => n >= 0);
  const boxStyle = styleOf(plain(textbox, "style"));
  const anchor = style.get("v-text-anchor");
  const alt = plain(shape, "alt");
  return {
    txbx,
    attrs: {
      width,
      height,
      ...(float ? { float } : {}),
      fill,
      outline,
      ...(valid && !sameInset(inset) ? { inset } : {}),
      ...(anchor === "middle"
        ? { verticalAlign: "center" }
        : anchor === "bottom"
          ? { verticalAlign: "bottom" }
          : {}),
      ...(boxStyle.get("mso-fit-shape-to-text") === "t" ? { autoFit: true } : {}),
      ...(alt !== undefined ? { alt } : {}),
    },
  };
}
