/**
 * Word's Alignment Guides (44.3): the lines a dragged or resized object lines up with on its page
 * (the margins and the center, the paragraphs' edges, the other floating objects' edges and
 * centers), the snap to the nearest within a few pixels, and the lines drawn while it holds.
 * Everything in layout px from the page's top left corner.
 */

/** How near (screen px) an edge snaps to a line, as Word's. @internal */
export const SNAP_PX = 6;

/** The page's lines across (x) and down (y). @internal */
export interface GuideLines {
  x: number[];
  y: number[];
  /** The page's paragraphs: only the one nearest the object gives lines (`linesNear`). */
  paragraphs: GuideBox[];
}

/** An object's box on its page. @internal */
export interface GuideBox {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

/**
 * How far to move `edges` (one axis) so that the nearest of them within `within` lies on one of
 * `lines`, and that line (null and 0: none near).
 * @internal
 */
export function snapTo(
  edges: readonly number[],
  lines: readonly number[],
  within: number,
): { by: number; line: number | null } {
  let best: { by: number; line: number | null } = { by: 0, line: null };
  let gap = within;
  for (const edge of edges)
    for (const line of lines) {
      const d = Math.abs(line - edge);
      if (d <= gap) {
        gap = d;
        best = { by: line - edge, line };
      }
    }
  return best;
}

const PARAGRAPHS = ":is(p, h1, h2, h3, h4, h5, h6)";
const OBJECTS =
  "[data-foli-float] > :is([data-foli-picture], [data-foli-graphic], [data-foli-shape], [data-foli-text-box])";

/** `rect` on `page` (its box `at`), in layout px. @internal */
export function onPage(rect: DOMRect, at: DOMRect, scale: number): GuideBox {
  return {
    left: (rect.left - at.left) / scale,
    top: (rect.top - at.top) / scale,
    right: (rect.right - at.left) / scale,
    bottom: (rect.bottom - at.top) / scale,
  };
}

/** The lines of `page` an object may line up with, `self` (the object moved) left out. @internal */
export function guideLines(page: HTMLElement, self: Element, scale: number): GuideLines {
  const at = page.getBoundingClientRect();
  const css = getComputedStyle(page);
  const width = page.offsetWidth;
  const height = page.offsetHeight;
  const pad = (side: string) => Number.parseFloat(css.getPropertyValue(`padding-${side}`)) || 0;
  const x = [pad("left"), width - pad("right"), width / 2];
  const y = [pad("top"), height - pad("bottom"), height / 2];
  const paragraphs = [
    ...page.querySelectorAll(`:scope > ${PARAGRAPHS}, :scope > .foli-column > ${PARAGRAPHS}`),
  ].map((p) => onPage(p.getBoundingClientRect(), at, scale));
  for (const o of page.querySelectorAll(OBJECTS)) {
    if (o === self || self.contains(o) || o.contains(self)) continue;
    const box = onPage(o.getBoundingClientRect(), at, scale);
    x.push(box.left, box.right, (box.left + box.right) / 2);
    y.push(box.top, box.bottom, (box.top + box.bottom) / 2);
  }
  return { x, y, paragraphs };
}

/**
 * The lines an object whose top is at `top` lines up with: the page's, and the edges of the
 * paragraph nearest that top (as Word's, which offers the paragraph beside the object).
 * @internal
 */
export function linesNear(lines: GuideLines, top: number): { x: number[]; y: number[] } {
  let near: GuideBox | undefined;
  let gap = Number.POSITIVE_INFINITY;
  for (const p of lines.paragraphs) {
    const d = top < p.top ? p.top - top : top > p.bottom ? top - p.bottom : 0;
    if (d < gap) {
      gap = d;
      near = p;
    }
  }
  return near
    ? { x: [...lines.x, near.left, near.right], y: [...lines.y, near.top] }
    : { x: lines.x, y: lines.y };
}

/** Draws the guides at `x` (a line down the page) and `y` (across it) on `page`. @internal */
export function drawGuides(page: HTMLElement, x: number | null, y: number | null): HTMLElement[] {
  const doc = page.ownerDocument;
  const lines: HTMLElement[] = [];
  for (const [at, down] of [
    [x, true],
    [y, false],
  ] as const) {
    if (at === null) continue;
    const line = doc.createElement("div");
    line.setAttribute("data-foli-guide", down ? "x" : "y");
    line.setAttribute("aria-hidden", "true");
    line.style[down ? "left" : "top"] = `${at}px`;
    page.append(line);
    lines.push(line);
  }
  return lines;
}

/** The guides' look: Word's thin green lines over everything, not printed. @internal */
export const GUIDE_STYLES =
  "[data-foli-guide]{position:absolute;pointer-events:none;z-index:2147483647;border:0 solid #00b050;forced-color-adjust:none}[data-foli-guide=x]{top:0;bottom:0;width:0;border-left-width:1px}[data-foli-guide=y]{left:0;right:0;height:0;border-top-width:1px}@media (forced-colors:active){[data-foli-guide]{border-color:Highlight}}@media print{[data-foli-guide]{display:none}}";
