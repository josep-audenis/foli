/**
 * Schema v3 blocks as DOM, formatted as Word formats them (8.6b): every paragraph's and run's
 * effective formatting from `Resolver` as inline CSS, list markers, tracked changes, comment
 * anchors, and content the model keeps opaque shown as text. Read-only: built with
 * createElement/textContent only (never innerHTML); the page layout is in `pages.ts`.
 */
import {
  type CommentJSON,
  type EditorState,
  type FieldDisplay,
  type FoliDocument,
  fieldDisplay,
  type MarkJSON,
  type NodeJSON,
  type ResourceJSON,
  type SectionJSON,
  type ThemeJSON,
} from "@folijs/core";
import {
  CUSTOM_TYPE,
  foreignTextOf,
  htmlLang,
  type ListMarker,
  type ParagraphFormat,
  Resolver,
  type ReviewLook,
  type RunFormat,
  resolvedCommentIds,
  SYMBOL_BULLETS,
  shownAs,
  themedBorders,
  themedColor,
  themedDrawing,
  wordContext,
} from "@folijs/core/internal";
import { applyAttrs, type DecorationAttrs } from "../extension.js";
import { FIT_ATTR, type FitCell, fitAttr } from "./fit.js";
import { fontStack } from "./fonts.js";
import { effectMargins, GRAPHIC_ATTR, graphicElement } from "./graphics.js";
import { isMath, MATH_FONT, mathElement } from "./math.js";
import { shapeSvg, shapeTextRect } from "./shapes.js";
import { STOPS_ATTR, stopsAttr, TAB_ATTR } from "./tabs.js";

/**
 * Custom nodes and marks drawn by extensions' node and mark views outside the editor
 * (`renderDocument`, `exportPdf`, the pages' headers, footers and notes; 19.3): a node's DOM, or
 * null when no view draws it (it is then drawn as without extensions); a mark's attributes.
 * @internal
 */
export interface CustomDrawing {
  node(json: NodeJSON, doc: Document): Node | null;
  mark(json: MarkJSON): DecorationAttrs | null;
}

/**
 * The drawing of the `renderBlocks` call running now. shortcut: module state rather than a
 * parameter of every helper (cells, opaque blocks); fine while drawing stays synchronous.
 */
let drawing: CustomDrawing | undefined;
/** That call's `unshadedComments` (same shortcut). */
let resolved: ReadonlySet<number> = new Set();

/**
 * The comments whose text is not shaded: resolved, or left out by Show Markup.
 * @internal
 */
export function unshadedComments(
  comments: readonly CommentJSON[],
  markup: ShownMarkup | undefined,
): Set<number> {
  const ids = resolvedCommentIds(comments);
  for (const c of comments)
    if (markup?.comments === false || markup?.hiddenAuthors?.includes(c.author)) ids.add(c.id);
  return ids;
}
/** That call's document and options: what a text box draws its story with (same shortcut). */
let rendering: { document: FoliDocument; options: BlockOptions } | null = null;

/**
 * Marks the <br> of an explicit page break (the page flow ends the page after its line).
 * @internal
 */
export const WORD_PAGE_BREAK_ATTR = "data-page-break";
/**
 * Marks the <br> of an explicit column break (the flow ends the column after its line).
 * @internal
 */
export const WORD_COLUMN_BREAK_ATTR = "data-column-break";

/**
 * CSS px per twip (1/1440 inch; CSS: 96 px per inch).
 * @internal
 */
export const PX_PER_TWIP = 96 / 1440;
/** EMU (DrawingML's unit: 914 400 per inch) per CSS px. */
export const EMU_PER_PX = 914_400 / 96;

/**
 * The URL to show a picture's image from (its resource key), if one is known.
 * @internal
 */
export type ImageSource = (key: string) => string | undefined;

/**
 * Marks a picture's element (its resource key).
 * @internal
 */
export const PICTURE_ATTR = "data-foli-picture";

/**
 * The accessible name of a picture with no alt text that is not decorative.
 * @internal
 */
export const NO_ALT_LABEL = "Picture without alt text";

/**
 * The URL a resource gives on its own: an image `data:` URL, or a web or `blob:` URL; none for
 * an image in a package part (the app's resolver gives one) or anything else.
 * @internal
 */
export function ownImageUrl(resource: ResourceJSON | undefined): string | undefined {
  const data = resource?.data;
  if (data && /^data:image\//i.test(data)) return data;
  const url = resource?.url;
  return url && /^(https?|blob):/i.test(url) ? url : undefined;
}

/** Word's words in a picture whose image cannot be shown, in the editor's six languages. */
const BROKEN_TEXT: Record<string, string> = {
  en: "This image cannot be displayed",
  ca: "No es pot mostrar aquesta imatge",
  de: "Dieses Bild kann nicht angezeigt werden",
  es: "No se puede mostrar esta imagen",
  fr: "Impossible d'afficher cette image",
  it: "Impossibile visualizzare l'immagine",
  pt: "Não é possível apresentar esta imagem",
  "pt-br": "Não é possível exibir esta imagem",
};

/**
 * On a broken picture's box and the parts the view swapped in for it (44.5).
 * @internal
 */
export const BROKEN_ATTR = "data-foli-broken";

/** The images already warned of (a resource key with its URL): once each. */
const warned = new Set<string>();

/**
 * Draws `element` (a picture's box, its size and place already set) as Word's broken picture:
 * an outline, a small icon and "This image cannot be displayed" in the page's language, named
 * for screen readers by `alt`; warns once per resource in the console.
 */
function drawBroken(element: HTMLElement, alt: string, key: string, url = ""): void {
  const doc = element.ownerDocument;
  if (!warned.has(`${key} ${url}`)) {
    warned.add(`${key} ${url}`);
    console.warn(
      `Foli: the image of picture resource "${key}" cannot be displayed (${url ? "it did not load" : "no image is known for it"}).`,
    );
  }
  // shortcut: the page's language (`<html lang>`, else the browser's), not an app's own locale;
  // a locale option on the view when an app asks.
  const lang = (
    doc.documentElement.lang ||
    doc.defaultView?.navigator.language ||
    "en"
  ).toLowerCase();
  const text =
    BROKEN_TEXT[lang.slice(0, 5)] ??
    BROKEN_TEXT[lang.slice(0, 2)] ??
    "This image cannot be displayed";
  element.setAttribute(BROKEN_ATTR, "");
  element.setAttribute("role", "img");
  if (alt) element.setAttribute("aria-label", alt);
  else element.setAttribute("aria-hidden", "true");
  Object.assign(element.style, {
    boxSizing: "border-box",
    border: "1px solid GrayText",
    overflow: "hidden",
    padding: "2px",
    font: "9pt/1.2 sans-serif",
    color: "GrayText",
    textAlign: "start",
    textIndent: "0",
    whiteSpace: "normal",
    userSelect: "none",
  });
  // Word's icon: a small framed picture with a red cross.
  const icon = doc.createElement("span");
  icon.setAttribute("aria-hidden", "true");
  icon.textContent = "\u2715";
  Object.assign(icon.style, {
    display: "inline-block",
    width: "12px",
    height: "12px",
    marginInlineEnd: "4px",
    border: "1px solid GrayText",
    color: "#c00",
    font: "bold 9px/12px sans-serif",
    textAlign: "center",
    verticalAlign: "top",
  });
  const words = doc.createElement("span");
  words.setAttribute("aria-hidden", "true");
  words.textContent = text;
  // In its shadow: not the paragraph's text, not selectable, not the view's to read back;
  // clonable, as headers, footers, notes and repeated rows are drawn from clones.
  const init = { mode: "open", clonable: true } as ShadowRootInit;
  (element.shadowRoot ?? element.attachShadow(init)).replaceChildren(icon, words);
}

/**
 * Swaps a picture's image that failed to load (an address that fails, a format the browser
 * cannot draw) for the broken picture's box: the image itself when it is the picture's element,
 * else (cropped) its box emptied. Its resource key and alt text are read from the image.
 * @internal
 */
export function imageFailed(img: HTMLImageElement): void {
  if (!img.parentElement) return;
  const own = img.hasAttribute(PICTURE_ATTR);
  const key = img.getAttribute(own ? PICTURE_ATTR : PICTURE_IMAGE_ATTR) ?? "";
  const url = img.getAttribute("src") || "(none)";
  img.setAttribute(BROKEN_ATTR, "");
  if (!own) {
    const box = img.parentElement;
    img.remove();
    drawBroken(box, img.alt, key, url);
    return;
  }
  const box = img.ownerDocument.createElement("span");
  for (const { name, value } of img.attributes)
    if (!["src", "alt", "draggable", "referrerpolicy", BROKEN_ATTR].includes(name))
      box.setAttribute(name, value);
  // In a line it becomes a box (a float's `block` stays).
  if (box.style.display === "inline") box.style.display = "inline-block";
  drawBroken(box, img.alt, key, url);
  img.replaceWith(box);
}

/** The documents listening for pictures' images that fail. */
const listening = new WeakSet<Document>();

/**
 * A picture's image that fails becomes the broken picture: its own listener, and one on its
 * document for the clones a header, footer, note or repeated row is drawn from (a listener is
 * not cloned; `error` does not bubble, so the document's captures it).
 * shortcut: a clone in a shadow root has only its own (none): an editor in a shadow root shows
 * a failed header picture as the browser's broken image; a listener on the root if asked.
 */
function listenForFailures(img: HTMLImageElement): void {
  img.addEventListener("error", () => imageFailed(img), { once: true });
  const doc = img.ownerDocument;
  if (listening.has(doc)) return;
  listening.add(doc);
  doc.addEventListener(
    "error",
    (event) => {
      const target = event.target;
      if (
        target instanceof HTMLImageElement &&
        (target.hasAttribute(PICTURE_ATTR) || target.hasAttribute(PICTURE_IMAGE_ATTR))
      )
        imageFailed(target);
    },
    true,
  );
}

/**
 * A picture as shown: its image at its size, or, when no URL is known for it or its image does
 * not load, Word's broken picture: a box of that size with an icon and its words, named by its
 * alt text (44.5). A picture with no alt text that is not decorative is marked (`data-foli-
 * no-alt`); a decorative one has an empty alt.
 * @internal
 */
export function pictureElement(
  attrs: Record<string, unknown>,
  doc: Document,
  image?: ImageSource,
): HTMLElement {
  const key = String(attrs.resource ?? "");
  const width = `${Number(attrs.width) / EMU_PER_PX}px`;
  const height = `${Number(attrs.height) / EMU_PER_PX}px`;
  const decorative = attrs.decorative === true;
  const own = String(attrs.alt ?? "");
  // Only a decorative picture is silent; one missing its alt text says so.
  const alt = decorative ? "" : own || NO_ALT_LABEL;
  const src = image?.(key);
  const crop = cropOf(attrs.crop);
  let element: HTMLElement;
  if (src && crop) {
    // Cropped (19.5): a box of the picture's size showing its part of the image, scaled so the
    // cut edges fall outside (percentages: a resize scales the box and the image with it).
    element = doc.createElement("span");
    element.setAttribute("role", "img");
    if (alt) element.setAttribute("aria-label", alt);
    else element.setAttribute("aria-hidden", "true");
    element.style.overflow = "hidden";
    element.style.position = "relative";
    const img = doc.createElement("img");
    img.src = src;
    // Its box is the image to assistive technology (its children are not read); the alt text
    // stays here for a copy's HTML.
    img.alt = alt;
    img.draggable = false;
    img.referrerPolicy = "no-referrer";
    img.setAttribute(PICTURE_IMAGE_ATTR, key);
    listenForFailures(img);
    const across = 100_000 - crop.left - crop.right;
    const down = 100_000 - crop.top - crop.bottom;
    Object.assign(img.style, {
      position: "absolute",
      display: "block",
      maxWidth: "none",
      maxHeight: "none",
      width: `${(100_000 / across) * 100}%`,
      height: `${(100_000 / down) * 100}%`,
      left: `${(-crop.left / across) * 100}%`,
      top: `${(-crop.top / down) * 100}%`,
    });
    element.append(img);
  } else if (src) {
    const img = doc.createElement("img");
    img.src = src;
    img.alt = alt;
    img.draggable = false;
    // A web URL in a document is fetched as it is shown: no referrer to go with it.
    img.referrerPolicy = "no-referrer";
    listenForFailures(img);
    element = img;
  } else {
    element = doc.createElement("span");
    drawBroken(element, alt, key);
  }
  element.setAttribute(PICTURE_ATTR, key);
  if (!own && !decorative) element.dataset.foliNoAlt = "";
  if (attrs.title) element.title = String(attrs.title);
  // In the line at its size, whatever the app's CSS says of images (`display: block`…).
  const style = element.style;
  style.display = src && !crop ? "inline" : "inline-block";
  style.verticalAlign = "baseline";
  style.maxWidth = "none";
  style.maxHeight = "none";
  style.width = width;
  style.height = height;
  effectMargins(style, attrs);
  // shortcut: rotated in place: its line keeps the unrotated width (only the effect extent's top
  // and bottom are read), a float's wrapping the unrotated size.
  const rotation = Number(attrs.rotation);
  if (rotation) style.transform = `rotate(${rotation / 60_000}deg)`;
  return element;
}

/**
 * On a cropped picture's image, inside the element marked `PICTURE_ATTR`: its resource key.
 * @internal
 */
export const PICTURE_IMAGE_ATTR = "data-foli-picture-image";

/** A picture's `crop` with every side, or null for none. */
function cropOf(
  value: unknown,
): { left: number; top: number; right: number; bottom: number } | null {
  if (!value || typeof value !== "object") return null;
  const c = value as Record<string, unknown>;
  const side = (key: string) => (typeof c[key] === "number" ? (c[key] as number) : 0);
  const crop = {
    left: side("left"),
    top: side("top"),
    right: side("right"),
    bottom: side("bottom"),
  };
  return crop.left || crop.top || crop.right || crop.bottom ? crop : null;
}

/**
 * On a drawn text box (33.2): its story's id.
 * @internal
 */
export const TEXT_BOX_ATTR = "data-foli-text-box";

/**
 * A text box (33.2, ADR-0016) as shown: a box of its size with its fill and line, its story's
 * blocks inside, read-only, laid out in the box's width less its insets, cut off at its height
 * unless it grows to fit its text. `document` holds the story, `options` how to draw it.
 * @internal
 */
export function textBoxElement(
  attrs: Record<string, unknown>,
  document: Omit<FoliDocument, "content">,
  doc: Document,
  options: BlockOptions,
): HTMLElement {
  attrs = themedDrawing(attrs, document.theme);
  const id = String(attrs.story ?? "");
  const box = doc.createElement("span");
  box.setAttribute(TEXT_BOX_ATTR, id);
  box.setAttribute("role", "group");
  const alt = typeof attrs.alt === "string" && attrs.alt ? attrs.alt : "Text box";
  box.setAttribute("aria-label", alt);
  if (attrs.title) box.title = String(attrs.title);
  const { style } = box;
  style.display = "inline-block";
  // Its bottom on the line's baseline, as Word sets a shape in line with text.
  style.verticalAlign = "baseline";
  style.position = "relative";
  style.boxSizing = "border-box";
  style.width = `${Number(attrs.width) / EMU_PER_PX}px`;
  const height = `${Number(attrs.height) / EMU_PER_PX}px`;
  if (attrs.autoFit === true) style.minHeight = height;
  else style.height = height;
  // Cut off at its height; and so its baseline is its bottom edge, in line as Word sets it.
  style.overflow = "hidden";
  style.textIndent = "0";
  style.textAlign = "left";
  style.whiteSpace = "normal";
  if (typeof attrs.fill === "string") style.backgroundColor = `#${attrs.fill}`;
  const outline = attrs.outline as { color?: string; width?: number } | null | undefined;
  if (outline?.color) {
    // Word draws the line on the box's edge, half of it outside.
    const width = Math.max((outline.width ?? 9525) / EMU_PER_PX, 0.5);
    style.outline = `${width}px solid #${outline.color}`;
    style.outlineOffset = `${-width / 2}px`;
  }
  const inset = (attrs.inset ?? {}) as Record<string, number | undefined>;
  const pad = (side: string, fallback: number) => `${(inset[side] ?? fallback) / EMU_PER_PX}px`;
  const inner = doc.createElement("span");
  const own = inner.style;
  own.display = "flex";
  own.flexDirection = "column";
  own.boxSizing = "border-box";
  own.minHeight = "100%";
  own.height = attrs.autoFit === true ? "auto" : "100%";
  own.padding = `${pad("top", 45_720)} ${pad("right", 91_440)} ${pad("bottom", 45_720)} ${pad("left", 91_440)}`;
  own.justifyContent =
    attrs.verticalAlign === "center"
      ? "center"
      : attrs.verticalAlign === "bottom"
        ? "flex-end"
        : "flex-start";
  box.append(inner);
  const stories = document.stories;
  const story = stories && Object.hasOwn(stories, id) ? stories[id] : undefined;
  if (story?.kind === "textBox") {
    const content = doc.createElement("span");
    content.style.display = "block";
    content.className = TEXT_BOX_CONTENT_CLASS;
    const { notes: _notes, ...rest } = options;
    const blocks = renderBlocks({ ...document, content: story.content } as FoliDocument, doc, rest);
    stack(blocks, content, !!options.resolver?.addsParagraphSpacing);
    inner.append(content);
  }
  return box;
}

/**
 * Marks a drawn shape (Phase 34); its value the geometry.
 * @internal
 */
export const SHAPE_ATTR = "data-foli-shape";

/**
 * A shape drawn (Phase 34, ADR-0017): its geometry as SVG in a box of its size, turned about its
 * middle, and its text (a story of kind `textBox`) in the geometry's text rectangle, laid out as
 * a text box's (insets, vertical alignment), in the style's font color.
 * @internal
 */
export function shapeElement(
  attrs: Record<string, unknown>,
  document: Omit<FoliDocument, "content">,
  doc: Document,
  options: BlockOptions,
): HTMLElement {
  attrs = themedDrawing(attrs, document.theme);
  const box = doc.createElement("span");
  box.setAttribute(SHAPE_ATTR, String(attrs.geometry ?? "rect"));
  const alt = typeof attrs.alt === "string" && attrs.alt ? attrs.alt : "";
  if (attrs.decorative === true) box.setAttribute("aria-hidden", "true");
  else {
    box.setAttribute("role", attrs.story ? "group" : "img");
    box.setAttribute("aria-label", alt || "Shape");
  }
  if (attrs.title) box.title = String(attrs.title);
  const { style } = box;
  style.display = "inline-block";
  style.verticalAlign = "baseline";
  style.position = "relative";
  style.width = `${Number(attrs.width) / EMU_PER_PX}px`;
  style.height = `${Number(attrs.height) / EMU_PER_PX}px`;
  style.textIndent = "0";
  style.textAlign = "left";
  style.whiteSpace = "normal";
  const turn = typeof attrs.rotation === "number" ? attrs.rotation / 60_000 : 0;
  if (turn) style.transform = `rotate(${turn}deg)`;
  box.append(shapeSvg(attrs, doc));
  const id = typeof attrs.story === "string" ? attrs.story : "";
  const stories = document.stories;
  const story = id && stories && Object.hasOwn(stories, id) ? stories[id] : undefined;
  if (story?.kind === "textBox") {
    const [left, top, width, height] = shapeTextRect(attrs);
    const text = doc.createElement("span");
    text.setAttribute(TEXT_BOX_ATTR, id);
    const own = text.style;
    own.position = "absolute";
    own.left = `${left}px`;
    own.top = `${top}px`;
    own.width = `${width}px`;
    own.height = `${height}px`;
    if (typeof attrs.textColor === "string") own.color = `#${attrs.textColor}`;
    // As a text box's: the laid-out span in it, the story's content in that (an open story goes
    // there, `openTextBox`).
    const inner = doc.createElement("span");
    const lay = inner.style;
    lay.display = "flex";
    lay.flexDirection = "column";
    lay.boxSizing = "border-box";
    lay.height = "100%";
    const inset = (attrs.inset ?? {}) as Record<string, number | undefined>;
    const pad = (side: string, fallback: number) => `${(inset[side] ?? fallback) / EMU_PER_PX}px`;
    lay.padding = `${pad("top", 45_720)} ${pad("right", 91_440)} ${pad("bottom", 45_720)} ${pad("left", 91_440)}`;
    lay.justifyContent =
      attrs.verticalAlign === "center"
        ? "center"
        : attrs.verticalAlign === "bottom"
          ? "flex-end"
          : "flex-start";
    const content = doc.createElement("span");
    content.style.display = "block";
    content.className = TEXT_BOX_CONTENT_CLASS;
    const { notes: _notes, ...rest } = options;
    const blocks = renderBlocks({ ...document, content: story.content } as FoliDocument, doc, rest);
    stack(blocks, content, !!options.resolver?.addsParagraphSpacing);
    inner.append(content);
    text.append(inner);
    box.append(text);
  }
  return box;
}

/**
 * The element holding a drawn text box's blocks (what a story opened in it replaces).
 * @internal
 */
export const TEXT_BOX_CONTENT_CLASS = "foli-text-box-content";

/**
 * Lays `blocks` out as a story: spacing as between the paragraphs of a page.
 * @internal
 */
export function stack(blocks: readonly WordBlock[], parent: HTMLElement, adds: boolean): number {
  let previous = 0;
  blocks.forEach((block, i) => {
    const gap = !i
      ? block.before
      : adds
        ? previous + block.before
        : Math.max(previous, block.before);
    block.element.style.marginTop = `${gap}px`;
    block.element.style.marginBottom = "0";
    previous = block.after;
    parent.append(block.element);
  });
  return previous;
}

/**
 * Marks the element holding a floating picture (its wrapping), drawn at its paragraph's start.
 * @internal
 */
export const FLOAT_ATTR = "data-foli-float";

/**
 * A section's page, in CSS px: what a floating picture is positioned against.
 * @internal
 */
export interface FloatGeometry {
  readonly pageWidth: number;
  readonly pageHeight: number;
  readonly marginLeft: number;
  readonly marginTop: number;
  readonly textWidth: number;
  readonly textHeight: number;
}

/**
 * The page geometry of `section` (Word's Letter page and margins where it does not say).
 * @internal
 */
export function floatGeometry(section: SectionJSON | undefined): FloatGeometry {
  const m = section?.margins ?? {};
  const width = section?.pageSize?.width ?? 12_240;
  const height = section?.pageSize?.height ?? 15_840;
  const left = (m.left ?? 1440) + (m.gutter ?? 0);
  const top = Math.abs(m.top ?? 1440);
  return {
    pageWidth: width * PX_PER_TWIP,
    pageHeight: height * PX_PER_TWIP,
    marginLeft: left * PX_PER_TWIP,
    marginTop: top * PX_PER_TWIP,
    textWidth: (width - left - (m.right ?? 1440)) * PX_PER_TWIP,
    textHeight: (height - top - Math.abs(m.bottom ?? 1440)) * PX_PER_TWIP,
  };
}

type FloatPosition = { relativeTo: string; offset?: number; align?: string };

/** Where a float's position is measured from, and the box its alignment is in (px). */
function horizontalBox(relativeTo: string, g: FloatGeometry): [start: number, size: number] {
  const right = g.pageWidth - g.marginLeft - g.textWidth;
  switch (relativeTo) {
    case "page":
      return [0, g.pageWidth];
    case "leftMargin":
    case "insideMargin":
      return [0, g.marginLeft];
    case "rightMargin":
    case "outsideMargin":
      return [g.marginLeft + g.textWidth, right];
    default:
      // margin, column, character (shortcut: the column).
      return [g.marginLeft, g.textWidth];
  }
}

function verticalBox(relativeTo: string, g: FloatGeometry): [start: number, size: number] {
  const bottom = g.pageHeight - g.marginTop - g.textHeight;
  switch (relativeTo) {
    case "page":
      return [0, g.pageHeight];
    case "topMargin":
    case "insideMargin":
      return [0, g.marginTop];
    case "bottomMargin":
    case "outsideMargin":
      return [g.pageHeight - bottom, bottom];
    default:
      return [g.marginTop, g.textHeight];
  }
}

/** Where `size` px goes in `[start, start + box)` by offset (EMU) or alignment. */
function placed(position: FloatPosition, [start, box]: [number, number], size: number): number {
  if (typeof position.offset === "number") return start + position.offset / EMU_PER_PX;
  const { align } = position;
  if (align === "right" || align === "bottom" || align === "outside") return start + box - size;
  if (align === "center") return start + (box - size) / 2;
  return start;
}

/** Where a float's left edge is, in px from the column's left edge. */
function floatLeft(h: FloatPosition, width: number, g: FloatGeometry): number {
  return placed(h, horizontalBox(h.relativeTo, g), width) - g.marginLeft;
}

/**
 * Where a float's top edge is: from its paragraph's top (`paragraph`), or from the page's top
 * (`page`) for a position against the page or its margins.
 */
function floatTop(
  v: FloatPosition,
  height: number,
  g: FloatGeometry,
): { paragraph?: number; page?: number } {
  if (v.relativeTo === "paragraph" || v.relativeTo === "line")
    return { paragraph: typeof v.offset === "number" ? v.offset / EMU_PER_PX : 0 };
  return { page: placed(v, verticalBox(v.relativeTo, g), height) };
}

/**
 * A floating picture (10.9, ADR-0006) as CSS floats lay it out, put first in its anchor
 * paragraph: `holder` holds the picture (`FLOAT_ATTR`), `nodes` go in the paragraph (a
 * zero-width spacer float before it gives its offset from the paragraph's top).
 * - Square (tight and through shown as square): a float on the side the picture is on, its
 *   distance from the text as its margin; text goes on the other side only.
 * - Top and bottom: a float as wide as the paragraph, the picture in it at its position.
 * - Behind and in front of text: absolutely positioned on the page (z-index -1 or 1; the page is
 *   the containing block and its own stacking context).
 * shortcut: a wrapping picture placed against the page or its margins vertically is drawn at
 * its paragraph's top; horizontal positions are against the paragraph's box (its indents in);
 * all against `geometry` (one section's page), not each page's. A float's top is never above an
 * earlier float's (CSS), and `clear` stacks it below earlier floats on its side: several floats
 * in a paragraph, or one above a float of an earlier paragraph, add their offsets down and do
 * not sit side by side.
 * @internal
 */
export function floatElements(
  attrs: Record<string, unknown>,
  doc: Document,
  image: ImageSource | undefined,
  geometry: FloatGeometry,
  /** What floats (a text box's drawing); the picture by default. */
  drawn?: HTMLElement,
): { nodes: HTMLElement[]; holder: HTMLElement } {
  const float = attrs.float as {
    horizontal: FloatPosition;
    vertical: FloatPosition;
    wrap: string;
    side?: string;
    distance?: { top?: number; bottom?: number; left?: number; right?: number };
    zOrder?: number;
  };
  const width = Number(attrs.width) / EMU_PER_PX;
  const height = Number(attrs.height) / EMU_PER_PX;
  const distance = (side: "top" | "bottom" | "left" | "right") =>
    (float.distance?.[side] ?? 0) / EMU_PER_PX;
  const picture = drawn ?? pictureElement(attrs, doc, image);
  picture.style.display = "block";
  const holder = doc.createElement("span");
  holder.setAttribute(FLOAT_ATTR, float.wrap);
  holder.append(picture);
  const style = holder.style;
  style.display = "block";
  const x = floatLeft(float.horizontal, width, geometry);
  const top = floatTop(float.vertical, height, geometry);
  // Its place front to back (33.6): Bring Forward and Send Backward give every float its rank in
  // Word's `relativeHeight` steps (1024 from 251 658 240), which is its z-index here; behind text
  // below 0. A float none has ranked is under those (document order among themselves).
  const z =
    typeof float.zOrder === "number"
      ? Math.min(Math.max(Math.round((float.zOrder - 251_658_240) / 1024) + 2, 2), 1_000_000)
      : null;
  if (float.wrap === "behind" || float.wrap === "inFront") {
    style.position = "absolute";
    style.zIndex =
      float.wrap === "behind"
        ? z === null
          ? "-1"
          : String(z - 1_000_001)
        : z === null
          ? "1"
          : String(z);
    style.left = `${geometry.marginLeft + x}px`;
    // Against the paragraph: where it would be (its static position), moved by its offset.
    if (top.page !== undefined) style.top = `${top.page}px`;
    else style.marginTop = `${top.paragraph}px`;
    return { nodes: [holder], holder };
  }
  if (z !== null) {
    style.position = "relative";
    style.zIndex = String(z);
  }
  // Its distance from the text above and below as its margins: lines there go around it too.
  const above = distance("top");
  const down = (top.paragraph ?? 0) - above;
  const spacer = doc.createElement("span");
  spacer.setAttribute("aria-hidden", "true");
  spacer.style.width = "0";
  spacer.style.height = `${Math.max(0, down)}px`;
  style.marginTop = `${above + Math.min(0, down)}px`;
  style.marginBottom = `${distance("bottom")}px`;
  if (float.wrap === "topAndBottom") {
    spacer.style.float = "left";
    style.float = "left";
    style.clear = "both";
    style.width = "100%";
    picture.style.marginLeft = `${x}px`;
    return { nodes: [spacer, holder], holder };
  }
  // Text on the side with more room (or the side `side` names): the picture floats on the other.
  const right =
    float.side === "left" || (float.side !== "right" && x + width / 2 > geometry.textWidth / 2);
  const side = right ? "right" : "left";
  spacer.style.float = side;
  style.float = side;
  style.clear = side;
  if (right) {
    style.marginRight = `${geometry.textWidth - x - width}px`;
    style.marginLeft = `${distance("left")}px`;
  } else {
    style.marginLeft = `${x}px`;
    style.marginRight = `${distance("right")}px`;
  }
  return { nodes: [spacer, holder], holder };
}

/** Which version of tracked changes to show. */
/** How tracked changes show (`@folijs/core`'s, for `renderDocument` too). */
export type { ReviewView } from "@folijs/core";

import type { ReviewView, ShownMarkup } from "@folijs/core";

/** Colors for the authors of changes (contrast 4.5:1 or more on white), picked by name. */
const AUTHOR_COLORS = [
  "#B5082E",
  "#1F5FAD",
  "#2E7D32",
  "#8E24AA",
  "#A64B00",
  "#00737F",
  "#AD1457",
  "#5D4037",
];

/**
 * The color of `author`'s changes: always the same for a name.
 * @internal
 */
export function authorColor(author: string): string {
  let hash = 0;
  for (const c of author) hash = (hash * 31 + (c.codePointAt(0) ?? 0)) >>> 0;
  return AUTHOR_COLORS[hash % AUTHOR_COLORS.length] as string;
}

/**
 * The bar beside a paragraph with changes (`markup` and `simple`), drawn in the margin.
 * @internal
 */
export const CHANGE_BAR = "-4px 0 0 0 #6B6B6B";

/**
 * The element around an inserted or deleted run: `ins` or `del` (named for screen readers by
 * its title), styled for `review`. Deleted text not shown is hidden, not left out: the editable
 * view maps positions through it.
 * @internal
 */
export function changeElement(
  doc: Document,
  inserted: boolean,
  author: string,
  date: string | null,
  review: ReviewView,
): HTMLElement {
  const element = doc.createElement(inserted ? "ins" : "del");
  const when = date ? `, ${date.slice(0, 10)}` : "";
  element.title = `${inserted ? "Inserted" : "Deleted"} by ${author || "an unknown author"}${when}`;
  if (review === "markup") {
    element.style.color = authorColor(author);
    element.style.textDecorationLine = inserted ? "underline" : "line-through";
  } else {
    element.style.textDecorationLine = "none";
    if (!inserted) element.style.display = "none";
  }
  return element;
}

/**
 * A tracked equation's look in markup (43.4): MathML draws no text decoration and its run's
 * own color would hide the author's, so the span takes the author's color and a line under it
 * (an insertion) or through it (a deletion) drawn as its background. A deletion wins.
 * @internal
 */
export function markEquation(
  span: HTMLElement,
  marks: readonly { type: string; attrs?: Record<string, unknown> | null }[],
  review: ReviewView,
): void {
  const change =
    marks.find((m) => m.type === "deletion") ?? marks.find((m) => m.type === "insertion");
  if (!change || review !== "markup") return;
  span.style.color = authorColor(String(change.attrs?.author ?? ""));
  span.style.backgroundImage = "linear-gradient(currentColor, currentColor)";
  span.style.backgroundRepeat = "no-repeat";
  span.style.backgroundSize = "100% 1px";
  span.style.backgroundPosition = change.type === "insertion" ? "0 100%" : "0 55%";
  span.dataset.foliChange = change.type;
}

/** @internal */
export interface BlockOptions {
  /** `markup` (the default): insertions underlined, deletions struck through; `simple`, `final`: as if accepted. */
  review?: ReviewView | undefined;
  /** What is left out of `markup` and `simple` (Word's Show Markup); never in balloons here. */
  markup?: ShownMarkup | undefined;
  /** Fields show their codes instead of their results (Word's Alt+F9). */
  fieldCodes?: boolean;
  /**
   * The ratio of a font's normal line height to its size (`fontFamily`: a CSS font-family
   * list). Word's single line spacing is the font's own line height; multiples scale it.
   * Measured by the page layout; 1.2 when nothing measures (no layout engine).
   */
  lineRatio?: (fontFamily: string) => number;
  /**
   * The URL to show a picture's image from (`key` in `resources`): the app's (a package part's
   * object URL…); `null` (or "") shows the picture's box. Left out, or undefined for a key: the
   * resource's own image `data:` URL or web URL (fetched as it is shown).
   */
  resource?: (key: string, resource: ResourceJSON) => string | null | undefined;
  /** The document's resolver, when the caller has one (a story of it, drawn per page). */
  resolver?: Resolver;
  /** What note references show, by story, and what a note's own mark shows (never stored). */
  notes?: { references?: ReadonlyMap<string, string>; mark?: string };
  /** Custom nodes and marks drawn by extensions (19.3). */
  custom?: CustomDrawing | undefined;
  /** Where pictures' images come from, when the caller has it already (`resource` unused). */
  image?: ImageSource | undefined;
}

/**
 * On the element showing a note reference's number: the note's story.
 * @internal
 */
export const NOTE_REF_ATTR = "data-foli-note-ref";
/**
 * On a number drawn for a note, at its reference or its mark: not text of the document.
 * @internal
 */
export const NOTE_NUMBER_ATTR = "data-foli-note-number";

/** Word's footnote separator is two inches long; its continuation line here is the same. */
const SEPARATOR_WIDTH = 192;

/**
 * The line a separator run draws, when `xml` is one (`w:separator`, `w:continuationSeparator`).
 * @internal
 */
export function separatorElement(xml: Element | null, doc: Document): HTMLElement | null {
  if (!xml) return null;
  const found = [xml, ...xml.getElementsByTagName("*")].some(
    (e) => e.localName === "separator" || e.localName === "continuationSeparator",
  );
  if (!found) return null;
  const line = doc.createElement("span");
  line.dataset.foliSeparator = "";
  const { style } = line;
  style.display = "inline-block";
  style.width = `${SEPARATOR_WIDTH}px`;
  style.maxWidth = "100%";
  style.height = "0";
  style.borderTop = "1px solid #000";
  style.verticalAlign = "middle";
  return line;
}

/**
 * The source for a document's pictures: the app's URL, else the resource's own.
 * @internal
 */
export function imageSource(
  resources: Readonly<Record<string, ResourceJSON>> | undefined,
  resolve?: (key: string, resource: ResourceJSON) => string | null | undefined,
): ImageSource {
  return (key) => {
    const resource = resources && Object.hasOwn(resources, key) ? resources[key] : undefined;
    if (!resource) return undefined;
    const url = resolve?.(key, resource);
    // The app's answer stands, a refusal (null, "") included.
    return url === undefined ? ownImageUrl(resource) : url || undefined;
  };
}

/**
 * A rendered block and what the page flow needs to know about it.
 * @internal
 */
export interface WordBlock {
  element: HTMLElement;
  /** Indices in the document's content of the nodes it shows (several when paragraphs merged). */
  nodes: number[];
  /** Space before and after, in CSS px (Word adds them: the flow places them). */
  before: number;
  after: number;
  keepNext: boolean;
  keepLines: boolean;
  /** `w:widowControl`: false splits it at any line, as Word does. */
  widowControl?: boolean;
  pageBreakBefore: boolean;
  /** The page setup of the section this block ends (null: the section goes on). */
  section: SectionJSON | null;
}

/** Word's highlight colors (`w:highlight`). */
const HIGHLIGHTS: Record<string, string> = {
  black: "#000000",
  blue: "#0000FF",
  cyan: "#00FFFF",
  green: "#00FF00",
  magenta: "#FF00FF",
  red: "#FF0000",
  yellow: "#FFFF00",
  white: "#FFFFFF",
  darkBlue: "#000080",
  darkCyan: "#008080",
  darkGreen: "#008000",
  darkMagenta: "#800080",
  darkRed: "#800000",
  darkYellow: "#808000",
  darkGray: "#808080",
  lightGray: "#C0C0C0",
};

const UNDERLINES: Record<string, string> = {
  double: "double",
  dotted: "dotted",
  dottedHeavy: "dotted",
  dash: "dashed",
  dashedHeavy: "dashed",
  dashLong: "dashed",
  wave: "wavy",
  wavyHeavy: "wavy",
  wavyDouble: "wavy",
};

const ALIGN: Record<string, string> = {
  left: "left",
  start: "left",
  right: "right",
  end: "right",
  center: "center",
  both: "justify",
  distribute: "justify",
};

const BORDER_STYLES: Record<string, string> = {
  double: "double",
  dotted: "dotted",
  dashed: "dashed",
  dashSmallGap: "dashed",
  none: "none",
  nil: "none",
};

/**
 * The one font name a run shows for Latin text.
 * @internal
 */
export const latin = (run: RunFormat) => run.font.ascii ?? run.font.hAnsi;

/**
 * A line height in CSS for text in `run` (`ratio`: its font's normal line height ratio).
 * @internal
 */
export function lineHeight(paragraph: ParagraphFormat, run: RunFormat, ratio: number): string {
  const sizePx = (run.size / 2) * (96 / 72);
  const { line, lineRule } = paragraph.spacing;
  if (line === null) return String(ratio);
  if (lineRule === "exact") return `${line * PX_PER_TWIP}px`;
  if (lineRule === "atLeast") return `${Math.max(line * PX_PER_TWIP, ratio * sizePx)}px`;
  return String((ratio * line) / 240);
}

/**
 * Run formatting as inline CSS on `element`.
 * @internal
 */
export function styleRun(element: HTMLElement, run: RunFormat, line: string, text?: string): void {
  const { style } = element;
  style.fontFamily = fontStack(latin(run));
  style.fontSize = `${run.size / 2}pt`;
  style.lineHeight = line;
  style.fontWeight = run.bold ? "700" : "400";
  style.fontStyle = run.italic ? "italic" : "normal";
  const decorations = [];
  if (run.underline) decorations.push("underline");
  if (run.strike || run.doubleStrike) decorations.push("line-through");
  if (decorations.length) {
    style.textDecorationLine = decorations.join(" ");
    if (run.doubleStrike || run.underline === "double") style.textDecorationStyle = "double";
    else if (run.underline && UNDERLINES[run.underline])
      style.textDecorationStyle = UNDERLINES[run.underline] as string;
    if (run.underlineColor && run.underlineColor !== "auto")
      style.textDecorationColor = `#${run.underlineColor}`;
  }
  if (run.caps) style.textTransform = "uppercase";
  if (run.smallCaps) style.fontVariant = "small-caps";
  if (run.color) style.color = `#${run.color}`;
  const background = run.highlight ? HIGHLIGHTS[run.highlight] : run.shading && `#${run.shading}`;
  if (background) style.backgroundColor = background;
  if (run.verticalAlign !== "baseline") {
    // Word raises or lowers a smaller copy without growing the line.
    style.verticalAlign = run.verticalAlign === "superscript" ? "super" : "sub";
    style.fontSize = `${(run.size / 2) * (2 / 3)}pt`;
    style.lineHeight = "0";
  }
  if (run.characterSpacing) style.letterSpacing = `${run.characterSpacing * PX_PER_TWIP}px`;
  if (run.position) {
    // Raised or lowered by half-points, its size kept; the line grows to hold it, as in Word.
    // With superscript or subscript, as far again as `super` (a third of the parent's size: half
    // the smaller copy's em) or `sub` (a fifth: 0.3 of its em) raise or lower it in Chromium.
    const shift = { baseline: "", superscript: " + 0.5em", subscript: " - 0.3em" }[
      run.verticalAlign
    ];
    style.verticalAlign = shift ? `calc(${run.position / 2}pt${shift})` : `${run.position / 2}pt`;
    // Positioned, a superscript or subscript grows the line too (Word's does).
    style.lineHeight = line;
  }
  if (run.hidden) style.display = "none";
  styleLanguage(element, run, text);
}

/**
 * Words hyphenated at line ends (Layout ▸ Hyphenation ▸ Automatic, 38.4): CSS `hyphens`,
 * inherited, in each paragraph's `lang` (WebKit's prefixed too), or not.
 * @internal
 */
export function hyphenate(element: HTMLElement, on: boolean): void {
  // Written only when it changes (the editing host is styled at every render).
  for (const property of ["hyphens", "-webkit-hyphens"]) {
    const value = element.style.getPropertyValue(property);
    // A paragraph's Don't hyphenate (`styleParagraph`) stays.
    if ((value === "auto") === on || value === "manual") continue;
    if (on) element.style.setProperty(property, "auto");
    else element.style.removeProperty(property);
  }
}

/**
 * The language of `element`'s text (`lang`, 38.1), so the browser spell-checks and hyphenates
 * it and a screen reader speaks it in it, and `spellcheck="false"` for text not checked. A
 * paragraph takes its style's, not its mark's: the pilcrow's alone are Word's paragraph mark's.
 * A run's `text` wholly East Asian or complex script takes that script's language (42.8,
 * `htmlLang`): the editor judges each piece of a run (cut at decorations), `renderBlocks` the
 * whole run, so the two can differ on a mixed run.
 * @internal
 */
export function styleLanguage(element: HTMLElement, run: RunFormat, text?: string): void {
  const lang = htmlLang(run.lang, text);
  if (lang) element.lang = lang;
  else element.removeAttribute("lang");
  if (run.noProof) element.setAttribute("spellcheck", "false");
  else element.removeAttribute("spellcheck");
}

/**
 * Paragraph properties as inline CSS on `element` (spacing is the flow's).
 * @internal
 */
export function styleParagraph(element: HTMLElement, paragraph: ParagraphFormat): void {
  const { style } = element;
  style.margin = "0";
  style.whiteSpace = "pre-wrap";
  style.overflowWrap = "break-word";
  // Tabs reach their stops once laid out (`layoutTabs`); until then, and a tab in content kept
  // opaque, Word's default stops of every half inch.
  style.tabSize = `${720 * PX_PER_TWIP}px`;
  const { left, right, firstLine, hanging } = paragraph.indent;
  element.setAttribute(STOPS_ATTR, stopsAttr(paragraph.tabs, hanging > 0 ? left : null));
  // Bar tabs: a vertical line at each, down the paragraph (no stop for text).
  const bars = paragraph.tabs.filter((t) => t.kind === "bar");
  if (bars.length) {
    style.backgroundImage = bars.map(() => "linear-gradient(currentColor, currentColor)").join();
    style.backgroundSize = bars.map(() => "1px 100%").join();
    style.backgroundPosition = bars.map((t) => `${t.position * PX_PER_TWIP}px 0`).join();
    style.backgroundRepeat = "no-repeat";
    style.backgroundOrigin = "border-box";
    style.setProperty("print-color-adjust", "exact");
    style.setProperty("-webkit-print-color-adjust", "exact");
  }
  style.paddingLeft = `${left * PX_PER_TWIP}px`;
  style.paddingRight = `${right * PX_PER_TWIP}px`;
  style.textIndent = `${(firstLine - hanging) * PX_PER_TWIP}px`;
  const align = paragraph.justification && ALIGN[paragraph.justification];
  if (align) style.textAlign = align;
  // Don't hyphenate (`w:suppressAutoHyphens`): not hyphenated when the document is.
  if (paragraph.suppressAutoHyphens)
    for (const property of ["hyphens", "-webkit-hyphens"]) style.setProperty(property, "manual");
  if (paragraph.shading?.fill && paragraph.shading.fill !== "auto")
    style.backgroundColor = `#${paragraph.shading.fill}`;
  for (const [side, border] of Object.entries(paragraph.borders ?? {})) {
    if (!border || side === "between" || side === "bar") continue;
    const kind = BORDER_STYLES[border.style] ?? "solid";
    // Sizes in eighths of a point; the space between text and border in points.
    const width = kind === "none" ? 0 : Math.max(((border.size ?? 4) / 8) * (96 / 72), 1);
    const color = border.color && border.color !== "auto" ? `#${border.color}` : "currentColor";
    style.setProperty(`border-${side}`, `${width}px ${kind} ${color}`);
    style.setProperty(`padding-${side}`, `${((border.space ?? 0) * 96) / 72}px`);
  }
}

/**
 * Opaque XML not shown in the line: a text box's content (it floats; shortcut: not shown until
 * Phase 11 lays out drawings) and the fallback copy of alternate content (`mc:Fallback`, the
 * same drawing again for older readers).
 */
const NOT_INLINE = new Set(["txbxContent", "Fallback"]);

/**
 * Text a run of opaque XML shows: its `w:t` elements (field results, content controls).
 * @internal
 */
export function opaqueText(element: Element): string {
  let text = "";
  for (const node of element.children) {
    if (NOT_INLINE.has(node.localName)) continue;
    if (node.localName === "t") text += node.textContent;
    else if (node.localName === "tab") text += "\t";
    else text += opaqueText(node);
  }
  return text;
}

/**
 * Opaque XML's text, a line per paragraph (`w:p`), or its runs' text when it has none.
 * @internal
 */
export function opaqueParagraphsText(element: Element): string {
  const paragraphs = [...element.getElementsByTagName("*")].filter((e) => e.localName === "p");
  if (element.localName === "p") paragraphs.unshift(element);
  return paragraphs.length ? paragraphs.map(opaqueText).join("\n") : opaqueText(element);
}

/**
 * The outermost descendants of opaque XML with one of `names` (local names), in order: not those
 * inside a match (a run's text box, a cell's nested table) or content not shown in the line.
 */
function outermost(element: Element, names: ReadonlySet<string>): Element[] {
  const found: Element[] = [];
  for (const node of element.children) {
    if (names.has(node.localName)) found.push(node);
    else if (!NOT_INLINE.has(node.localName)) found.push(...outermost(node, names));
  }
  return found;
}
const PARAGRAPHS = new Set(["p"]);
const RUNS = new Set(["r"]);
const ROWS = new Set(["tr"]);
const CELLS = new Set(["tc"]);
const CELL_CONTENT = new Set(["p", "tbl"]);

/**
 * Parses verbatim WordprocessingML (opaque content) into an inert XML document, declaring the
 * prefixes it uses; null when it is not well-formed.
 * @internal
 */
export function parseOpaque(xml: string, doc: Document): Element | null {
  const view = doc.defaultView;
  if (!view?.DOMParser) return null;
  const prefixes = new Set<string>();
  for (const match of xml.matchAll(/<\/?([A-Za-z_][\w.-]*):|\s([A-Za-z_][\w.-]*):[\w.-]+\s*=/g)) {
    const prefix = match[1] ?? match[2];
    if (prefix && prefix !== "xml" && prefix !== "xmlns") prefixes.add(prefix);
  }
  const declarations = [...prefixes].map((p) => ` xmlns:${p}="urn:foli:${p}"`).join("");
  const parsed = new view.DOMParser().parseFromString(
    `<foli${declarations}>${xml}</foli>`,
    "application/xml",
  );
  const root = parsed.documentElement;
  if (root.localName !== "foli" || parsed.getElementsByTagName("parsererror").length) return null;
  return root.firstElementChild;
}

/**
 * Renders a document's blocks. `final` review merges a paragraph whose mark was deleted into
 * the next one, as accepting the deletion does.
 * @internal
 */
export function renderBlocks(
  document: FoliDocument,
  doc: Document,
  options: BlockOptions = {},
): WordBlock[] {
  const outer = drawing;
  const outerResolved = resolved;
  const outerRendering = rendering;
  drawing = options.custom;
  resolved = unshadedComments(document.comments ?? [], options.markup);
  try {
    return renderBlocksNow(document, doc, options);
  } finally {
    drawing = outer;
    resolved = outerResolved;
    rendering = outerRendering;
  }
}

function renderBlocksNow(
  document: FoliDocument,
  doc: Document,
  options: BlockOptions,
): WordBlock[] {
  const review: ReviewLook = { view: options.review, markup: options.markup };
  const codes = options.fieldCodes === true;
  const ratios = new Map<string, number>();
  const ratio = (family: string) => {
    let value = ratios.get(family);
    if (value === undefined) {
      value = options.lineRatio?.(family) ?? 1.2;
      ratios.set(family, value);
    }
    return value;
  };
  const resolver = options.resolver ?? new Resolver(document);
  const image = options.image ?? imageSource(document.resources, options.resource);
  rendering = { document, options: { ...options, resolver, image } };
  // shortcut: floating pictures are placed against the last section's page.
  const geometry = floatGeometry(document.section);
  const content = document.content.content ?? [];
  const attrsOf = (node: NodeJSON) => (node.attrs ?? {}) as Record<string, unknown>;
  // In the final and simple views a paragraph whose mark was deleted joins the next paragraph
  // (not a table, and the document's last mark cannot be deleted).
  const joins = (index: number) => {
    const node = content[index];
    const revision =
      node && (attrsOf(node).revision as { deletion?: { author?: unknown } } | null | undefined);
    return (
      node?.type === "paragraph" &&
      !!revision?.deletion &&
      shownAs(review, revision.deletion.author) !== "markup" &&
      content[index + 1]?.type === "paragraph"
    );
  };
  // A joined paragraph is numbered once, with the first paragraph's marker.
  // Cell paragraphs are numbered with the rest, in document order, as Word does.
  // By place, not by object: an app may use one paragraph object several times.
  const listed: Record<string, unknown>[] = [];
  /** Where in `listed` each top-level block is, and the cell paragraphs in the order drawn. */
  const topSlots: number[] = [];
  const cellSlots: number[] = [];
  const listCells = (table: NodeJSON) => {
    for (const row of table.content ?? [])
      for (const cell of row.content ?? []) {
        // A cell a merge covers is not drawn (`modelTable`).
        if ((cell.attrs as Record<string, unknown> | undefined)?.vMerge === "continue") continue;
        for (const block of cell.content ?? []) {
          if (block.type === "table") listCells(block);
          else if (block.type === "paragraph") cellSlots.push(listed.push(attrsOf(block)) - 1);
        }
      }
  };
  content.forEach((node, index) => {
    if (node.type === "paragraph")
      topSlots[index] =
        listed.push(joins(index - 1) ? { numbering: { id: 0 } } : attrsOf(node)) - 1;
    else if (node.type === "table") listCells(node);
  });
  const numbered = resolver.markers(listed);
  const markerAt = (index: number) => numbered[topSlots[index] ?? -1] ?? null;
  let cellsDrawn = 0;
  const cellMarker = () => numbered[cellSlots[cellsDrawn++] ?? -1] ?? null;
  const blocks: WordBlock[] = [];
  const displays = fieldDisplay(content.map(inlineTypes), codes);
  let carried: { nodes: number[]; inline: NodeJSON[]; display: FieldDisplay } | null = null;
  /** Comment ranges open at this point of the document. */
  const comments = new Set<number>();

  content.forEach((node, index) => {
    if (node.type !== "paragraph") {
      blocks.push(
        opaqueBlock(
          node,
          index,
          resolver,
          doc,
          ratio,
          image,
          geometry,
          codes,
          options.notes,
          review,
          cellMarker,
        ),
      );
      return;
    }
    const attrs = attrsOf(node);
    const own = displays[index] as FieldDisplay;
    if (joins(index)) {
      const previous = carried ?? { nodes: [], inline: [], display: NO_DISPLAY };
      carried = {
        nodes: [...previous.nodes, index],
        inline: [...previous.inline, ...(node.content ?? [])],
        display: joinDisplays(previous.display, previous.inline.length, own),
      };
      return;
    }
    const merged = carried ?? { nodes: [], inline: [] as NodeJSON[], display: NO_DISPLAY };
    carried = null;
    const display = joinDisplays(merged.display, merged.inline.length, own);
    const { paragraph, run } = resolver.paragraph(attrs);
    const element = doc.createElement(tagOf(paragraph));
    styleParagraph(element, paragraph);
    // The line's own height is the paragraph mark's (Word has none but its runs' and the mark's).
    const mark = resolver.run(run, (attrs.markFormat ?? []) as MarkJSON[]);
    styleRun(element, mark, lineHeight(paragraph, mark, ratio(fontStack(latin(mark)))));
    styleLanguage(element, run);
    const marker = markerAt(index);
    const firstMerged = merged.nodes[0];
    const shownMarker = firstMerged !== undefined ? markerAt(firstMerged) : marker;
    if (shownMarker) element.append(markerElement(shownMarker, paragraph, doc, ratio));
    const inline = [...merged.inline, ...(node.content ?? [])];
    renderInline(element, inline, run, paragraph, {
      resolver,
      doc,
      review,
      comments,
      ratio,
      image,
      geometry,
      codes,
      display,
      notes: options.notes,
    });
    if (display.gone) element.style.display = "none";
    const alone = onlyPictures(
      inline,
      (node) => node.type,
      (node) => node.text ?? "",
      (node) => !!node.attrs?.float,
      !!shownMarker,
    );
    if (alone.length) setInLine([element], alone, paragraph, mark, ratio(fontStack(latin(mark))));
    // An empty paragraph, or one ending in a line break, shows its last (empty) line; after a
    // page break the paragraph mark stays on the break's line, as in Word.
    const last = element.lastChild as Element | null;
    const endsInBreak = last?.nodeName === "BR";
    if (
      (endsInBreak && !last?.hasAttribute(WORD_PAGE_BREAK_ATTR)) ||
      (!endsInBreak && !element.textContent)
    )
      element.append(doc.createElement("br"));
    const pt = (twips: number) => twips * PX_PER_TWIP;
    const { before, after } = paragraph.spacing;
    // Word's automatic spacing (HTML): 14 pt.
    const spaceBefore = paragraph.spacing.beforeAutospacing ? 280 : before;
    const spaceAfter = paragraph.spacing.afterAutospacing ? 280 : after;
    blocks.push({
      element,
      nodes: [...merged.nodes, index],
      before: display.gone ? 0 : pt(spaceBefore),
      after: display.gone ? 0 : pt(spaceAfter),
      keepNext: paragraph.keepNext,
      keepLines: paragraph.keepLines,
      widowControl: paragraph.widowControl,
      pageBreakBefore: paragraph.pageBreakBefore,
      section: (attrs.section as SectionJSON | null | undefined) ?? null,
    });
    element.dataset.style = paragraph.style ?? "";
    if (paragraph.contextualSpacing) element.dataset.contextual = "";
  });
  applyContextualSpacing(blocks, resolver.addsParagraphSpacing);
  return blocks;
}

const NO_DISPLAY = fieldDisplay([[]], false)[0] as FieldDisplay;
const inlineTypes = (node: NodeJSON) =>
  node.type === "paragraph" ? (node.content ?? []).map((child) => child.type) : [];

/** `after`, whose nodes follow `length` others, added to `before` (paragraphs drawn as one). */
function joinDisplays(before: FieldDisplay, length: number, after: FieldDisplay): FieldDisplay {
  if (!length) return after;
  return {
    hidden: new Set([...before.hidden, ...[...after.hidden].map((i) => i + length)]),
    braces: new Map([
      ...before.braces,
      ...[...after.braces].map(([i, b]) => [i + length, b] as const),
    ]),
    gone: before.gone && after.gone,
  };
}

/**
 * For each inline picture (chart, SmartArt) of a paragraph, in order: whether nothing that draws
 * a glyph shares its stretch between line breaks (spaces, tabs and marks do not; a list number
 * does, on the first). Empty without an inline picture.
 * @internal
 */
export function onlyPictures<T>(
  inline: Iterable<T>,
  type: (node: T) => string,
  text: (node: T) => string,
  floats: (node: T) => boolean,
  marker = false,
): boolean[] {
  const alone: boolean[] = [];
  let stretch: number[] = [];
  let glyphs = marker;
  const close = () => {
    for (const i of stretch) alone[i] = !glyphs;
    stretch = [];
    glyphs = false;
  };
  for (const node of inline) {
    const name = type(node);
    // A chart or SmartArt (Phase 40) is laid out as a picture.
    if (name === "picture" || name === "graphic") {
      if (!floats(node)) {
        stretch.push(alone.length);
        alone.push(false);
      }
    } else if (BREAKS.has(name)) close();
    else if (name === "text") glyphs ||= /\S/.test(text(node));
    else if (name !== "tab" && !INVISIBLE.has(name)) glyphs = true;
  }
  close();
  return alone;
}

const BREAKS = new Set(["hardBreak", "columnBreak", "pageBreak"]);

/**
 * On an inline picture set beside text (`setInLine`): its vertical alignment there, which
 * `settleInLine` gives back before it looks again.
 * @internal
 */
export const IN_LINE_ATTR = "data-foli-in-line";

/**
 * A paragraph's inline pictures (charts, SmartArt) set in their lines as Word sets them (42.14,
 * measured with Word 16): the picture's foot on the baseline, the line as tall as the picture
 * plus the text's descent, and with Multiple spacing plus the font's line times (multiple - 1),
 * above the picture; a line without text (`alone`, per picture: spaces are none) has no descent;
 * At least keeps its least; Exactly keeps the line's height and cuts the picture off above it.
 * Beside text the picture is lowered by the strut's leading below the baseline, which Word's
 * line does not have. `run` is the paragraph mark's, whose line is the strut; `elements` the
 * paragraph's (its fragments), in order.
 * @internal
 */
export function setInLine(
  elements: Iterable<HTMLElement>,
  alone: readonly boolean[],
  paragraph: ParagraphFormat,
  run: RunFormat,
  ratio: number,
): void {
  const normal = ratio * (run.size / 2) * (96 / 72);
  const { line, lineRule } = paragraph.spacing;
  const multiple = line !== null && lineRule !== "exact" && lineRule !== "atLeast";
  // What Multiple adds to the line.
  const extra = multiple ? ((line ?? 240) / 240 - 1) * normal : 0;
  const css = line === null || multiple ? 0 : line * PX_PER_TWIP;
  // The strut's leading below the baseline: half of Multiple's extra, or of At least's.
  const leading = multiple
    ? extra / 2
    : lineRule === "atLeast"
      ? (Math.max(css, normal) - normal) / 2
      : 0;
  let i = 0;
  for (const element of elements)
    for (const picture of element.querySelectorAll<HTMLElement>(
      `[${PICTURE_ATTR}], [${GRAPHIC_ATTR}]`,
    )) {
      // Not a floating one, nor one in a text box or shape of the line.
      const owner = picture.parentElement?.closest(
        `[${FLOAT_ATTR}], [${TEXT_BOX_ATTR}], [${SHAPE_ATTR}]`,
      );
      if (owner && element.contains(owner)) continue;
      const lone = alone[i++] ?? false;
      const { style } = picture;
      // Its effect extent's (`effectMargins`), Word's room above and below it.
      const top = Number.parseFloat(style.marginTop) || 0;
      if (lineRule === "exact" && line !== null) {
        // At the line's foot, taking no room: the line keeps its height, the rest is cut off.
        const height = Number.parseFloat(style.height) || 0;
        style.verticalAlign = "bottom";
        style.marginTop = `${-(height + (Number.parseFloat(style.marginBottom) || 0))}px`;
        style.clipPath = `inset(${Math.max(0, height - css)}px -4px -4px -4px)`;
        continue;
      }
      if (extra) style.marginTop = `${top + extra}px`;
      if (lone) {
        // The foot at the line's: no strut below it (Word's line has no text to descend).
        style.verticalAlign = "bottom";
        continue;
      }
      const align = leading ? `${-leading}px` : "baseline";
      style.verticalAlign = align;
      picture.setAttribute(IN_LINE_ATTR, align);
    }
}

/**
 * Once laid out: a picture set beside text whose line holds no glyph after all (wrapped to a line
 * of its own, beside hidden text) goes to its line's foot, as `alone` (42.14). Only the vertical
 * alignment changes: never where the lines break. Again after a relayout (it looks afresh).
 * @internal
 */
export function settleInLine(element: HTMLElement): void {
  const pictures = element.querySelectorAll<HTMLElement>(`[${IN_LINE_ATTR}]`);
  if (!pictures.length) return;
  for (const picture of pictures)
    picture.style.verticalAlign = picture.getAttribute(IN_LINE_ATTR) ?? "baseline";
  const range = element.ownerDocument.createRange();
  const glyphs = new Map<Element, DOMRect[]>();
  const glyphsOf = (paragraph: Element) => {
    let found = glyphs.get(paragraph);
    if (found) return found;
    found = [];
    const walker = element.ownerDocument.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!/\S/.test(node.nodeValue ?? "")) continue;
      if (node.parentElement?.closest(`[${GRAPHIC_ATTR}], [${TEXT_BOX_ATTR}], [${FLOAT_ATTR}]`))
        continue;
      range.selectNodeContents(node);
      found.push(...(range.getClientRects?.() ?? []));
    }
    glyphs.set(paragraph, found);
    return found;
  };
  const lone: HTMLElement[] = [];
  for (const picture of pictures) {
    const box = picture.getBoundingClientRect();
    const paragraph = picture.parentElement?.closest("p, h1, h2, h3, h4, h5, h6");
    // Not laid out (no layout engine): left beside its text.
    if (!box.height || !paragraph) continue;
    const beside = glyphsOf(paragraph).some(
      (g) => g.height > 0 && g.bottom > box.top + 2 && g.top < box.bottom - 2,
    );
    if (!beside) lone.push(picture);
  }
  for (const picture of lone) picture.style.verticalAlign = "bottom";
}

const INVISIBLE = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "commentReference",
  "controlStart",
  "controlEnd",
  "fieldStart",
  "fieldCode",
  "fieldSeparator",
  "fieldEnd",
]);

/**
 * The top margin of a paragraph after another (whose space after is `above`) in a box the page
 * flow does not lay out (a table cell). Adjacent margins collapse to the larger: Word's rule. In
 * a document where the two spaces add up this margin holds both, so the collapse gives the sum
 * and no paragraph's shading or border grows.
 * @internal
 */
export function marginAbove(before: number, above: number, resolver: Resolver): number {
  return resolver.addsParagraphSpacing ? before + above : before;
}

/**
 * A paragraph's element: a heading of its outline level (1-6), else a paragraph.
 * @internal
 */
export function tagOf(paragraph: ParagraphFormat): string {
  const level = paragraph.outlineLevel;
  return level !== null && level >= 0 && level < 6 ? `h${level + 1}` : "p";
}

/**
 * Word ignores the space between paragraphs of the same style that ask for it. When only the
 * first asks, its space after still eats into the second's space before, unless the document
 * adds the two (`adds`).
 */
function applyContextualSpacing(blocks: WordBlock[], adds: boolean): void {
  for (let i = 1; i < blocks.length; i++) {
    const a = blocks[i - 1] as WordBlock;
    const b = blocks[i] as WordBlock;
    const style = a.element.dataset.style;
    if (style === undefined || style !== b.element.dataset.style) continue;
    const first = "contextual" in a.element.dataset;
    const second = "contextual" in b.element.dataset;
    if (second) b.before = 0;
    else if (first && !adds) b.before = Math.max(0, b.before - a.after);
    if (first) a.after = 0;
  }
}

/**
 * A list marker: its text, then what follows it (a tab to the text's indent, a space).
 * @internal
 */
export function markerElement(
  marker: ListMarker,
  paragraph: ParagraphFormat,
  doc: Document,
  ratio: (family: string) => number,
): HTMLElement {
  const span = doc.createElement("span");
  span.dataset.foliMarker = "";
  span.setAttribute("aria-hidden", "true");
  styleRun(
    span,
    marker.run,
    lineHeight(paragraph, marker.run, ratio(fontStack(latin(marker.run)))),
  );
  span.textContent = marker.text;
  // Bullets in Symbol and Wingdings are private-use code points: shown as the Unicode
  // character they draw, in a font that has it.
  const font = latin(marker.run)?.toLowerCase();
  const glyph =
    font === "symbol" || font?.startsWith("wingdings") ? SYMBOL_BULLETS[marker.text] : undefined;
  if (glyph) {
    span.textContent = glyph;
    span.style.fontFamily = "sans-serif";
  }
  // Word sets a number against its position: left of it, or centered on it.
  const right = marker.justification === "right" || marker.justification === "end";
  if (right || marker.justification === "center") {
    const number = doc.createElement("span");
    number.textContent = span.textContent;
    if (right) {
      // No width: the number ends where it would start, and what follows it starts there.
      const box = doc.createElement("span");
      box.style.cssText = "display:inline-flex;width:0;justify-content:flex-end;white-space:pre";
      box.append(number);
      span.replaceChildren(box);
    } else {
      // shortcut: what follows a centered number starts half its width too far right when it is a
      // space; measure the number if a document has one (Word's centered numbers have a tab).
      number.style.cssText = "display:inline-block;transform:translateX(-50%)";
      span.replaceChildren(number);
    }
  }
  if (marker.suffix === "tab") {
    // A tab to the next stop: the hanging indent's, or past a wider number the next one.
    const tab = doc.createElement("span");
    tab.setAttribute(TAB_ATTR, "");
    tab.textContent = "\t";
    span.append(tab);
  } else if (marker.suffix === "space") span.append(" ");
  return span;
}

interface InlineContext {
  resolver: Resolver;
  doc: Document;
  review: ReviewLook;
  comments: Set<number>;
  ratio: (family: string) => number;
  image?: ImageSource | undefined;
  /** The page floating pictures are positioned against. */
  geometry: FloatGeometry;
  /** Whether fields show their codes. */
  codes: boolean;
  /** What these nodes show of their fields. */
  display: FieldDisplay;
  notes: BlockOptions["notes"] | undefined;
}

/** A paragraph's inline content: runs as spans, breaks, comment anchors, opaque inline content. */
function renderInline(
  parent: HTMLElement,
  inline: readonly NodeJSON[],
  paragraphRun: RunFormat,
  paragraph: ParagraphFormat,
  context: InlineContext,
): void {
  const { resolver, doc, review, comments, ratio, image, codes, display } = context;
  const floats: HTMLElement[] = [];
  for (const [index, node] of inline.entries()) {
    if (display.hidden.has(index)) continue;
    const marks = (node.marks ?? []) as MarkJSON[];
    const inserted = marks.some((m) => m.type === "insertion");
    const deleted = marks.some((m) => m.type === "deletion");
    // Inserted, then deleted: shown as deleted, in the deleting author's color.
    const change = marks.find((m) => m.type === (deleted ? "deletion" : "insertion"))?.attrs;
    const view = shownAs(review, change?.author);
    if (deleted && view !== "markup") continue;
    const attrs = (node.attrs ?? {}) as Record<string, unknown>;
    /** `element` in its tracked change's `ins` or `del`, in markup. */
    const tracked = (element: HTMLElement): HTMLElement => {
      if (view !== "markup" || !(inserted || deleted)) return element;
      const author = String(change?.author ?? "");
      const date = (change?.date as string | null | undefined) ?? null;
      const wrapper = changeElement(doc, !deleted, author, date, view);
      wrapper.append(element);
      return wrapper;
    };
    switch (node.type) {
      case "commentStart":
        comments.add(attrs.id as number);
        continue;
      case "commentEnd":
        comments.delete(attrs.id as number);
        continue;
      case "commentReference": {
        const anchor = doc.createElement("span");
        anchor.dataset.foliCommentReference = String(attrs.id);
        parent.append(anchor);
        continue;
      }
      case "bookmarkStart": {
        // Where a link to it goes (`@folijs/pdf`); out of the flow, so no line changes.
        const mark = doc.createElement("span");
        mark.dataset.foliBookmark = String(attrs.name ?? "");
        mark.style.position = "absolute";
        parent.append(mark);
        continue;
      }
      case "bookmarkEnd":
      case "controlStart":
      case "controlEnd":
        continue;
      case "picture":
        if (attrs.float) floats.push(...floatElements(attrs, doc, image, context.geometry).nodes);
        else parent.append(pictureElement(attrs, doc, image));
        continue;
      case "graphic": {
        const box = graphicElement(themedDrawing(attrs, rendering?.document.theme), doc);
        if (attrs.float)
          floats.push(...floatElements(attrs, doc, image, context.geometry, box).nodes);
        else parent.append(box);
        continue;
      }
      case "textBox":
      case "shape": {
        const now = rendering;
        if (!now) continue;
        const box =
          node.type === "shape"
            ? shapeElement(attrs, now.document, doc, now.options)
            : textBoxElement(attrs, now.document, doc, now.options);
        if (attrs.float)
          floats.push(...floatElements(attrs, doc, image, context.geometry, box).nodes);
        else parent.append(box);
        continue;
      }
      case "hardBreak":
        parent.append(doc.createElement("br"));
        continue;
      case "columnBreak": {
        const br = doc.createElement("br");
        br.setAttribute(WORD_COLUMN_BREAK_ATTR, "");
        parent.append(br);
        continue;
      }
      case "pageBreak": {
        const br = doc.createElement("br");
        br.setAttribute(WORD_PAGE_BREAK_ATTR, "");
        parent.append(br);
        continue;
      }
      default:
    }
    const code =
      display.braces.get(index) ?? (codes && node.type === "fieldCode" ? String(attrs.text) : "");
    let text: string;
    let drawn: Node | null = null;
    if (code) text = code;
    else if (node.type === "text") text = node.text ?? "";
    else if (node.type === "tab") text = "\t";
    else if (node.type === "noteReference")
      text = context.notes?.references?.get(String(attrs.story)) ?? "";
    else if (node.type === "noteMark") text = context.notes?.mark ?? "";
    // A custom node without its extension here (ADR-0008): its `.docx` text, else its type.
    else if (CUSTOM_TYPE.test(node.type)) {
      drawn = drawing?.node(node, doc) ?? null;
      text = drawn ? "" : (foreignTextOf(node) ?? `[${node.type}]`);
    } else if (node.type === "opaqueInline" || node.type === "equation") {
      const xml = parseOpaque(String(attrs.xml ?? ""), doc);
      const separator = separatorElement(xml, doc);
      if (separator) {
        parent.append(separator);
        continue;
      }
      // Word's equation (35.4): drawn as MathML, in the run's color and size.
      const math = isMath(xml) ? mathElement(xml, doc) : null;
      if (math) {
        const span = doc.createElement("span");
        const run = resolver.run(paragraphRun, marks);
        styleRun(span, run, lineHeight(paragraph, run, ratio(fontStack(latin(run)))));
        // Word's math font, else the platform's.
        span.style.fontFamily = MATH_FONT;
        span.dataset.foliMath = xml?.localName === "oMathPara" ? "display" : "inline";
        span.append(math);
        markEquation(span, marks, view);
        parent.append(tracked(span));
        continue;
      }
      // A run's content (a drawing, a field character) shows as nothing; a content control or
      // simple field as its text.
      text = xml ? opaqueText(xml) : "";
      if (!text) {
        const placeholder = doc.createElement("span");
        placeholder.dataset.foliOpaque = String(attrs.label ?? "");
        parent.append(placeholder);
        continue;
      }
    } else continue;
    const run = resolver.run(paragraphRun, marks);
    const element: HTMLElement = doc.createElement("span");
    styleRun(element, run, lineHeight(paragraph, run, ratio(fontStack(latin(run)))), text);
    if (drawn) {
      element.dataset.foliCustom = node.type;
      element.append(drawn);
    } else element.textContent = text;
    if (node.type === "tab" && !code) element.setAttribute(TAB_ATTR, "");
    for (const mark of marks) {
      const custom = CUSTOM_TYPE.test(mark.type) ? drawing?.mark(mark) : null;
      if (custom) applyAttrs(element, custom);
    }
    if (node.type === "noteReference") element.setAttribute(NOTE_REF_ATTR, String(attrs.story));
    if (node.type === "noteReference" || node.type === "noteMark")
      element.setAttribute(NOTE_NUMBER_ATTR, "");
    const link = marks.find((m) => m.type === "link");
    if (link) element.dataset.href = String(link.attrs?.href ?? `#${String(link.attrs?.anchor)}`);
    if (comments.size) {
      element.dataset.foliComments = [...comments].join(" ");
      if (!run.highlight && !run.shading && [...comments].some((id) => !resolved.has(id)))
        element.style.backgroundColor = "rgba(255, 213, 79, 0.35)";
    }
    parent.append(tracked(element));
  }
  // Floating pictures first in the paragraph, in order: lines from its top go around them.
  parent.prepend(...floats);
}

/**
 * A block the model keeps opaque (tables until Phase 10, block content controls), shown from
 * its XML: a table as a table of its cells' paragraphs, anything else as its paragraphs. Only
 * text is read: no formatting beyond the paragraph styles.
 * @internal
 */
export function opaqueBlock(
  node: NodeJSON,
  index: number,
  resolver: Resolver,
  doc: Document,
  ratio: (family: string) => number,
  image?: ImageSource,
  /** The page floating pictures in its cells are placed against. */
  geometry: FloatGeometry = floatGeometry(undefined),
  codes = false,
  notes?: BlockOptions["notes"],
  review: ReviewLook = {},
  /** The list marker of the next cell paragraph drawn (lists are numbered through tables). */
  markerOf: () => ListMarker | null = () => null,
): WordBlock {
  const drawn = CUSTOM_TYPE.test(node.type) ? drawing?.node(node, doc) : null;
  if (drawn) {
    // A custom block drawn by its node view: kept whole on one page (as in a table cell).
    const box = doc.createElement("div");
    box.dataset.foliCustom = node.type;
    box.style.display = "flow-root";
    box.append(drawn);
    const keep = { keepNext: false, keepLines: true, pageBreakBefore: false, section: null };
    return { element: box, nodes: [index], before: 0, after: 0, ...keep };
  }
  const attrs = (node.attrs ?? {}) as Record<string, unknown>;
  const element = doc.createElement("div");
  element.dataset.foliOpaque = String(attrs.label ?? "");
  element.style.margin = "0";
  element.style.display = "flow-root";
  const xml = node.type === "table" ? null : parseOpaque(String(attrs.xml ?? ""), doc);
  let after = 0;
  if (node.type === "table")
    element.append(
      modelTable(node, resolver, doc, ratio, image, geometry, codes, notes, review, markerOf),
    );
  else if (xml?.localName === "tbl")
    element.append(opaqueTable(xml, resolver, doc, ratio, geometry.textHeight));
  else if (xml) {
    const paragraphs = outermost(xml, PARAGRAPHS);
    let above = 0;
    paragraphs.forEach((p, i) => {
      const rendered = opaqueParagraph(p, resolver, doc, ratio, above);
      if (i < paragraphs.length - 1) rendered.element.style.marginBottom = `${rendered.after}px`;
      else after = rendered.after;
      above = rendered.after;
      element.append(rendered.element);
    });
  }
  if (!element.firstChild) {
    // Nothing to show: a placeholder line.
    element.style.minHeight = "1em";
    element.style.outline = "1px dashed #999";
  }
  return {
    element,
    nodes: [index],
    before: 0,
    after,
    keepNext: false,
    keepLines: false,
    pageBreakBefore: false,
    section: null,
  };
}

/**
 * How the browser lays a table's columns out (19.4). A fixed table keeps its grid. An autofit
 * one (Word's default) keeps the widths Word saved as long as its content fits or wraps, and
 * widens a column for what cannot break (a long word, a picture), taking from the others, as
 * Word does: the browsers' automatic layout with the grid as the columns' widths and the table's
 * width kept. A table that comes out wider than the page is fitted to it (`fitTables`). The editor
 * draws a split table's parts at the columns its whole table drew (`drawnColumns`), so every page
 * has the same; read-only pages clip one whole table.
 * @internal
 */
export const tableLayout = (layout: unknown): "fixed" | "auto" =>
  layout === "fixed" ? "fixed" : "auto";

/** The value of a WordprocessingML child's `w:val` (by local names). */
function childValue(element: Element | null | undefined, name: string, attribute = "val") {
  for (const child of element?.children ?? []) {
    if (child.localName !== name) continue;
    for (const a of child.attributes) if (a.localName === attribute) return a.value;
  }
  return undefined;
}
function child(element: Element | null | undefined, name: string): Element | undefined {
  for (const c of element?.children ?? []) if (c.localName === name) return c;
  return undefined;
}

/** A paragraph of opaque XML: its style's formatting and its text. */
function opaqueParagraph(
  p: Element,
  resolver: Resolver,
  doc: Document,
  ratio: (family: string) => number,
  /** The space after the paragraph before it in its box. */
  above = 0,
): { element: HTMLElement; after: number } {
  const pPr = child(p, "pPr");
  const style = childValue(pPr, "pStyle");
  const justification = childValue(pPr, "jc");
  const { paragraph, run } = resolver.paragraph({
    ...(style ? { style } : {}),
    ...(justification ? { justification } : {}),
  });
  const element = doc.createElement(tagOf(paragraph));
  styleParagraph(element, paragraph);
  styleRun(element, run, lineHeight(paragraph, run, ratio(fontStack(latin(run)))));
  for (const r of outermost(p, RUNS)) {
    // Deleted text is `w:delText`: not read, in markup too (shortcut: shown as accepted).
    const text = opaqueText(r);
    const formatted = resolver.run(run, runMarks(child(r, "rPr")));
    const span = doc.createElement("span");
    styleRun(
      span,
      formatted,
      lineHeight(paragraph, formatted, ratio(fontStack(latin(formatted)))),
      text,
    );
    span.textContent = text;
    element.append(span);
  }
  if (!element.textContent) element.append(doc.createElement("br"));
  const top = marginAbove(paragraph.spacing.before * PX_PER_TWIP, above, resolver);
  if (top) element.style.marginTop = `${top}px`;
  return { element, after: paragraph.spacing.after * PX_PER_TWIP };
}

/** The run properties of verbatim XML Foli reads for showing it (`w:rPr`) as marks. */
function runMarks(rPr: Element | undefined): MarkJSON[] {
  const marks: MarkJSON[] = [];
  const on = (name: string) => {
    const value = childValue(rPr, name);
    return value === undefined || !["0", "false", "off"].includes(value);
  };
  const style = childValue(rPr, "rStyle");
  if (style) marks.push({ type: "characterStyle", attrs: { id: style } });
  for (const [name, type] of [
    ["b", "bold"],
    ["i", "italic"],
    ["caps", "caps"],
    ["smallCaps", "smallCaps"],
    ["strike", "strike"],
  ] as const)
    if (child(rPr, name)) marks.push({ type, attrs: { value: on(name) } });
  const underline = childValue(rPr, "u");
  if (underline) marks.push({ type: "underline", attrs: { style: underline } });
  const color = childValue(rPr, "color");
  if (color) {
    const attrs: Record<string, string> = { value: color };
    for (const name of ["themeColor", "themeTint", "themeShade"]) {
      const value = childValue(rPr, "color", name);
      if (value) attrs[name] = value;
    }
    marks.push({ type: "color", attrs });
  }
  const size = Number(childValue(rPr, "sz"));
  if (size > 0) marks.push({ type: "fontSize", attrs: { value: size } });
  const highlight = childValue(rPr, "highlight");
  if (highlight) marks.push({ type: "highlight", attrs: { value: highlight } });
  // Each script's language, for the run's `lang` (42.8).
  const lang: Record<string, string> = {};
  for (const [slot, attribute] of [
    ["value", "val"],
    ["eastAsia", "eastAsia"],
    ["bidi", "bidi"],
  ] as const) {
    const tag = childValue(rPr, "lang", attribute);
    if (tag) lang[slot] = tag;
  }
  if (Object.keys(lang).length) marks.push({ type: "lang", attrs: lang });
  return marks;
}

/**
 * The color element `el` names in `name` (`w:color`, `w:fill`), as `theme` gives it where the
 * attributes `prefix`Color or Fill, Tint and Shade take it from the theme.
 */
function drawnColor(
  el: Element,
  name: "color" | "fill",
  prefix: "theme" | "themeFill",
  theme: ThemeJSON | undefined,
): string | undefined {
  const link = {
    color: childValueOf(el, prefix === "theme" ? "themeColor" : prefix),
    tint: childValueOf(el, `${prefix}Tint`),
    shade: childValueOf(el, `${prefix}Shade`),
  };
  return themedColor(childValueOf(el, name), link, theme);
}

/** A WordprocessingML border (`w:top`, `w:insideH`…) as CSS; undefined when it says none. */
function borderCss(border: Element | undefined, theme: ThemeJSON | undefined): string | undefined {
  if (!border) return undefined;
  const value = childValueOf(border, "val") ?? "single";
  if (value === "nil" || value === "none") return "none";
  const size = Number(childValueOf(border, "sz") ?? 4);
  const color = drawnColor(border, "color", "theme", theme);
  const kind = BORDER_STYLES[value] ?? "solid";
  // Sizes in eighths of a point.
  const width = Math.max((size / 8) * (96 / 72), 0.5);
  return `${width}px ${kind} ${color && color !== "auto" ? `#${color}` : "#000"}`;
}

/** Cell margins (`w:tblCellMar`, `w:tcMar`) in px by side, over `base`. */
function margins(element: Element | undefined, base: Record<string, number>) {
  const out = { ...base };
  for (const side of element?.children ?? []) {
    const name =
      side.localName === "start" ? "left" : side.localName === "end" ? "right" : side.localName;
    const width = Number(childValueOf(side, "w"));
    if (name in out && Number.isFinite(width)) out[name] = width * PX_PER_TWIP;
  }
  return out;
}

/** A table of opaque XML: rows, cells (spans, widths, margins, borders, shading) and their paragraphs. */
function opaqueTable(
  tbl: Element,
  resolver: Resolver,
  doc: Document,
  ratio: (family: string) => number,
  /** The page's text height (px): how long a vertical cell's text may be. */
  length: number,
): HTMLElement {
  const table = doc.createElement("table");
  const { style } = table;
  style.borderCollapse = "collapse";
  style.tableLayout = "fixed";
  const tblPr = child(tbl, "tblPr");
  const borders = child(tblPr, "tblBorders");
  for (const side of ["top", "left", "bottom", "right"]) {
    const css = borderCss(child(borders, side), resolver.theme);
    if (css) style.setProperty(`border-${side}`, css);
  }
  // Word's default cell margins: 0.08 inch left and right.
  const tableMargins = margins(child(tblPr, "tblCellMar"), {
    top: 0,
    bottom: 0,
    left: 108 * PX_PER_TWIP,
    right: 108 * PX_PER_TWIP,
  });
  const grid = [...(child(tbl, "tblGrid")?.children ?? [])]
    .filter((c) => c.localName === "gridCol")
    .map((c) => Number(childValueOf(c, "w")) || 0);
  const total = grid.reduce((a, b) => a + b, 0);
  if (total) style.width = `${total * PX_PER_TWIP}px`;
  const colgroup = doc.createElement("colgroup");
  for (const width of grid) {
    const col = doc.createElement("col");
    col.style.width = `${width * PX_PER_TWIP}px`;
    colgroup.append(col);
  }
  table.append(colgroup);
  const inside = {
    horizontal: borderCss(child(borders, "insideH"), resolver.theme),
    vertical: borderCss(child(borders, "insideV"), resolver.theme),
  };
  const body = doc.createElement("tbody");
  for (const tr of outermost(tbl, ROWS)) {
    const row = doc.createElement("tr");
    const trPr = child(tr, "trPr");
    // A header row, repeated at the top of each page the table continues on.
    const header = childValue(trPr, "tblHeader");
    if (child(trPr, "tblHeader") && header !== "0" && header !== "false")
      row.dataset.foliHeader = "";
    const rowMargins = margins(child(child(tr, "tblPrEx"), "tblCellMar"), tableMargins);
    for (const tc of outermost(tr, CELLS)) {
      const tcPr = child(tc, "tcPr");
      const cell = doc.createElement("td");
      const span = Number(childValue(tcPr, "gridSpan"));
      if (span > 1) cell.colSpan = span;
      const shd = child(tcPr, "shd");
      const fill = shd && drawnColor(shd, "fill", "themeFill", resolver.theme);
      if (fill && fill !== "auto") cell.style.backgroundColor = `#${fill}`;
      const m = margins(child(tcPr, "tcMar"), rowMargins);
      cell.style.padding = `${m.top}px ${m.right}px ${m.bottom}px ${m.left}px`;
      cell.style.verticalAlign = "top";
      if (inside.horizontal) cell.style.borderTop = cell.style.borderBottom = inside.horizontal;
      if (inside.vertical) cell.style.borderLeft = cell.style.borderRight = inside.vertical;
      const own = child(tcPr, "tcBorders");
      for (const side of ["top", "left", "bottom", "right"]) {
        const css = borderCss(child(own, side), resolver.theme);
        if (css) cell.style.setProperty(`border-${side}`, css);
      }
      // A cell merged into the one above shows nothing of its own.
      if (child(tcPr, "vMerge") && childValue(tcPr, "vMerge") !== "restart") {
        row.append(cell);
        continue;
      }
      const box = cellBox(cell, childValue(tcPr, "textDirection"), "top", length, doc);
      if (box !== cell) row.dataset.foliCantSplit = "";
      let above = 0;
      for (const p of outermost(tc, CELL_CONTENT)) {
        if (p.localName === "tbl") {
          box.append(opaqueTable(p, resolver, doc, ratio, length));
          above = 0;
          continue;
        }
        // Word counts the space after a cell's last paragraph in the row's height too.
        const rendered = opaqueParagraph(p, resolver, doc, ratio, above);
        rendered.element.style.marginBottom = `${rendered.after}px`;
        above = rendered.after;
        box.append(rendered.element);
      }
      spaceVertically(box);
      row.append(cell);
    }
    body.append(row);
  }
  table.append(body);
  return table;
}

/**
 * A border of the model (`BorderJSON`) as CSS; undefined when it says none.
 * @internal
 */
export function borderJsonCss(
  border: { style?: string; size?: number; color?: string } | undefined,
) {
  if (!border) return undefined;
  if (border.style === "nil" || border.style === "none") return "none";
  const width = Math.max(((border.size ?? 4) / 8) * (96 / 72), 0.5);
  const color = border.color && border.color !== "auto" ? `#${border.color}` : "#000";
  return `${width}px ${BORDER_STYLES[border.style ?? "single"] ?? "solid"} ${color}`;
}

/**
 * A cell's diagonal borders (`w:tl2br`, `w:tr2bl`, its own) as a CSS background image: a line
 * corner to corner in the border's color and width; undefined for none (36.5).
 * @internal
 */
export function diagonalCss(borders: unknown): string | undefined {
  const own = (borders ?? {}) as Record<string, { style?: string; size?: number; color?: string }>;
  const lines: string[] = [];
  for (const [side, path] of [
    ["tl2br", "M0 0L100 100"],
    ["tr2bl", "M100 0L0 100"],
  ] as const) {
    const border = own[side];
    if (!border || border.style === "nil" || border.style === "none") continue;
    const width = Math.max(((border.size ?? 4) / 8) * (96 / 72), 0.5);
    const color =
      border.color && /^[0-9A-Fa-f]{6}$/.test(border.color) ? `#${border.color}` : "#000";
    lines.push(
      `<path d="${path}" stroke="${color}" stroke-width="${width}" vector-effect="non-scaling-stroke"/>`,
    );
  }
  if (!lines.length) return undefined;
  // An image (not a gradient): forced colors keep it, and the cell's own colors stay forced.
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none">${lines.join("")}</svg>`;
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
}

/** A cell's diagonals drawn (`diagonalCss`), kept in print (a browser leaves backgrounds out). @internal */
export function diagonalStyle(style: CSSStyleDeclaration, diagonals: string): void {
  style.backgroundImage = diagonals;
  style.backgroundSize = "100% 100%";
  style.setProperty("print-color-adjust", "exact");
  style.setProperty("-webkit-print-color-adjust", "exact");
}

/**
 * Word's vertical cell text directions (`w:textDirection`, transitional and strict names) as
 * CSS writing modes. The others are drawn horizontal: `lrTb`, and `lrTbV`/`tbLrV` (East Asian
 * text rotated, which Word's dialog does not set).
 */
const WRITING_MODES = new Map<string, "vertical-rl" | "sideways-lr">([
  ["tbRl", "vertical-rl"],
  ["tbRlV", "vertical-rl"],
  ["rl", "vertical-rl"],
  ["rlV", "vertical-rl"],
  ["btLr", "sideways-lr"],
  ["lr", "sideways-lr"],
]);

/** A cell's text direction as the writing mode it is drawn in; undefined for horizontal. @internal */
export const writingMode = (direction: unknown) =>
  typeof direction === "string" ? WRITING_MODES.get(direction) : undefined;

/**
 * Marks a vertical cell's box (`cellBox`).
 * @internal
 */
export const VERTICAL_ATTR = "data-foli-vertical";

/**
 * Where a cell's blocks go: `td` itself, or for vertical text (42.10) a box in it written top to
 * bottom (`tbRl`) or bottom to top (`btLr`), as long as its text so the row grows to it as
 * Word's does, up to `length` (px: the page's text height, where Word wraps it into more lines).
 * Not on the cell: WebKit lays a vertical cell out wrong beside horizontal ones.
 * @internal
 */
export function cellBox(
  td: HTMLElement,
  direction: unknown,
  verticalAlign: string,
  length: number,
  doc: Document,
): HTMLElement {
  const mode = writingMode(direction);
  if (!mode) return td;
  const box = doc.createElement("div");
  box.setAttribute(VERTICAL_ATTR, "");
  const s = box.style;
  s.writingMode = "vertical-rl";
  s.writingMode = mode;
  // shortcut: an engine without `sideways-lr` (Chromium before 132) turns the box instead.
  if (s.writingMode !== mode) s.transform = "rotate(180deg)";
  s.inlineSize = "max-content";
  // The row no taller than the page's text: the cell's padding and borders (2px) in it too.
  const padding =
    (Number.parseFloat(td.style.paddingTop) || 0) +
    (Number.parseFloat(td.style.paddingBottom) || 0);
  s.maxInlineSize = `${Math.max(length - padding - 2, 0)}px`;
  // The cell's alignment turns with its text: top is the right edge for tbRl, the left for btLr.
  const top = mode === "vertical-rl" ? "marginLeft" : "marginRight";
  const bottom = mode === "vertical-rl" ? "marginRight" : "marginLeft";
  if (verticalAlign === "center" || verticalAlign === "middle") s.margin = "0 auto";
  else s[verticalAlign === "bottom" ? bottom : top] = "auto";
  // Its lines start at the top (tbRl) or the bottom (btLr) of a row taller than they are.
  td.style.verticalAlign = mode === "vertical-rl" ? "top" : "bottom";
  td.append(box);
  return box;
}

/**
 * A vertical cell box's blocks (`cellBox`) spaced before and after along its lines' columns:
 * their top and bottom margins made logical (the same in horizontal text). Others: nothing.
 * @internal
 */
export function spaceVertically(box: HTMLElement): void {
  if (!box.hasAttribute(VERTICAL_ATTR)) return;
  for (const block of box.children) {
    const s = (block as HTMLElement).style;
    if (!s || (!s.marginTop && !s.marginBottom)) continue;
    const [before, after] = [s.marginTop, s.marginBottom];
    s.marginTop = s.marginBottom = "";
    s.marginBlockStart = before;
    s.marginBlockEnd = after;
  }
}

/**
 * A table of the model (schema v4), read-only, as opaque tables are shown: rows, cells with
 * their table style's formatting (`Resolver.cell`), their paragraphs and nested tables.
 *
 * shortcut: `renderDocument`'s tables (the editing view draws its own, `table.ts`): one block,
 * split across pages as clips; a cell merged into the one above is shown empty, as opaque
 * tables are.
 */
function modelTable(
  node: NodeJSON,
  resolver: Resolver,
  doc: Document,
  ratio: (family: string) => number,
  image: ImageSource | undefined,
  geometry: FloatGeometry,
  codes: boolean,
  notes: BlockOptions["notes"],
  review: ReviewLook,
  markerOf: () => ListMarker | null,
): HTMLElement {
  const attrs = (node.attrs ?? {}) as Record<string, unknown>;
  const table = doc.createElement("table");
  table.style.borderCollapse = "collapse";
  table.style.tableLayout = tableLayout(attrs.layout);
  const grid = (attrs.grid as number[] | undefined) ?? [];
  const fit: FitCell[][] = [];
  const total = grid.reduce((a, b) => a + b, 0);
  if (total) table.style.width = `${total * PX_PER_TWIP}px`;
  const colgroup = doc.createElement("colgroup");
  for (const width of grid) {
    const col = doc.createElement("col");
    col.style.width = `${width * PX_PER_TWIP}px`;
    colgroup.append(col);
  }
  table.append(colgroup);
  const body = doc.createElement("tbody");
  const rows = node.content ?? [];
  const context = {
    resolver,
    doc,
    review,
    comments: new Set<number>(),
    ratio,
    image,
    // shortcut: a floating picture in a cell is placed against the page, not its cell.
    geometry,
    codes,
  };
  rows.forEach((rowNode, r) => {
    const rowAttrs = (rowNode.attrs ?? {}) as Record<string, unknown>;
    const row = doc.createElement("tr");
    if (rowAttrs.header) row.dataset.foliHeader = "";
    if (rowAttrs.cantSplit) row.dataset.foliCantSplit = "";
    const cells = rowNode.content ?? [];
    let column = (rowAttrs.gridBefore as number | undefined) ?? 0;
    const fitRow: FitCell[] = [];
    fit.push(fitRow);
    cells.forEach((cellNode, c) => {
      const cellAttrs = (cellNode.attrs ?? {}) as Record<string, unknown>;
      const format = resolver.cell(attrs, rowAttrs, cellAttrs, {
        row: r,
        rows: rows.length,
        cell: c,
        cells: cells.length,
      });
      const cell = doc.createElement("td");
      const span = cellAttrs.gridSpan as number | undefined;
      if (span && span > 1) cell.colSpan = span;
      const { margins, borders } = format;
      fitRow.push({ column, span: span ?? 1, width: cellAttrs.width, margins, borders });
      column += span ?? 1;
      if (format.shading) cell.style.backgroundColor = `#${format.shading}`;
      const m = format.margins;
      cell.style.padding = `${m.top * PX_PER_TWIP}px ${m.right * PX_PER_TWIP}px ${m.bottom * PX_PER_TWIP}px ${m.left * PX_PER_TWIP}px`;
      cell.style.verticalAlign =
        format.verticalAlign === "center" ? "middle" : format.verticalAlign;
      for (const side of ["top", "left", "bottom", "right"] as const) {
        const css = borderJsonCss(format.borders[side]);
        if (css) cell.style.setProperty(`border-${side}`, css);
      }
      const diagonals = diagonalCss(themedBorders(cellAttrs.borders ?? {}, resolver.theme));
      if (diagonals) diagonalStyle(cell.style, diagonals);
      row.append(cell);
      if (cellAttrs.vMerge === "continue") return;
      const box = cellBox(
        cell,
        cellAttrs.textDirection,
        format.verticalAlign,
        geometry.textHeight,
        doc,
      );
      // A row of vertical text is not split across pages (`keepRows`).
      if (box !== cell) row.dataset.foliCantSplit = "";
      let above = 0;
      const blocks = cellNode.content ?? [];
      const displays = fieldDisplay(blocks.map(inlineTypes), codes);
      for (const [b, block] of blocks.entries()) {
        if (block.type === "table") {
          box.append(
            modelTable(
              block,
              resolver,
              doc,
              ratio,
              image,
              geometry,
              codes,
              notes,
              review,
              markerOf,
            ),
          );
          above = 0;
          continue;
        }
        if (block.type !== "paragraph") {
          box.append(
            opaqueBlock(
              block,
              0,
              resolver,
              doc,
              ratio,
              image,
              geometry,
              codes,
              notes,
              review,
              markerOf,
            ).element,
          );
          above = 0;
          continue;
        }
        const { paragraph, run } = resolver.paragraph(block.attrs ?? {}, format);
        const element = doc.createElement(tagOf(paragraph));
        // A cell's paragraph: where it is on pages is measured too (`cellParagraphs`).
        element.dataset.foliCell = "";
        styleParagraph(element, paragraph);
        styleRun(element, run, lineHeight(paragraph, run, ratio(fontStack(latin(run)))));
        const display = displays[b] as FieldDisplay;
        const marker = markerOf();
        if (marker) element.append(markerElement(marker, paragraph, doc, ratio));
        renderInline(element, block.content ?? [], run, paragraph, {
          ...context,
          display,
          notes,
        });
        if (display.gone) element.style.display = "none";
        if (!element.textContent) element.append(doc.createElement("br"));
        const before = paragraph.spacing.before * PX_PER_TWIP;
        element.style.marginTop = `${marginAbove(before, above, resolver)}px`;
        // Word counts the space after a cell's last paragraph in the row's height too.
        above = paragraph.spacing.after * PX_PER_TWIP;
        element.style.marginBottom = `${above}px`;
        box.append(element);
      }
      spaceVertically(box);
    });
    body.append(row);
  });
  table.append(body);
  table.setAttribute(FIT_ATTR, fitAttr(grid, resolver.table(attrs), fit));
  return table;
}

function childValueOf(element: Element, attribute: string): string | undefined {
  for (const a of element.attributes) if (a.localName === attribute) return a.value;
  return undefined;
}

/**
 * The first paragraph of `state` as the pages draw it, with `text` in it (a style's preview,
 * 50.4): its style's formatting and its own, on an element of the caller's to place.
 */
export function paragraphPreview(state: EditorState, text: string): HTMLElement | null {
  const context = wordContext(state);
  const node = state.doc.firstChild;
  if (!context || node?.type.name !== "paragraph") return null;
  const { paragraph, run: base } = context.resolver.paragraph(node.attrs);
  const marks = node.firstChild?.marks.map((m) => m.toJSON() as MarkJSON) ?? [];
  const run = context.resolver.run(base, marks);
  const element = document.createElement("p");
  styleParagraph(element, paragraph);
  element.style.marginTop = `${paragraph.spacing.before * PX_PER_TWIP}px`;
  element.style.marginBottom = `${paragraph.spacing.after * PX_PER_TWIP}px`;
  const piece = document.createElement("span");
  piece.textContent = text;
  // The usual ratio of a font's own line height: near enough for a preview.
  styleRun(piece, run, lineHeight(paragraph, run, 1.2), text);
  element.style.lineHeight = piece.style.lineHeight;
  element.append(piece);
  return element;
}
