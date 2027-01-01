/**
 * Word's balloons (56.1): deletions and formatting changes beside the page they are on, each with
 * a line to its place. Drawn as the formatting marks are (`marks.ts`): in a layer of its own over
 * the window, for the pages near the screen, again after each render, scroll or resize. Nothing
 * of it is in the document, and screen readers meet the changes in the Reviewing Pane
 * (`aria-hidden`). Presses are the view's to read (`at`), so a wheel over it scrolls the pages.
 */

/** @internal The column beside a page that holds them, in CSS px at 100%. */
export const BALLOON_COLUMN = 232;
/** @internal On the host: balloons stand beside its pages. */
export const BALLOONS_ATTR = "data-foli-balloons";
/** @internal The host keeps the column free, and a page wider than the window can be scrolled to it. */
export const BALLOON_STYLES = `[${BALLOONS_ATTR}]{padding-right:${BALLOON_COLUMN}px}[${BALLOONS_ATTR}]>.foli-page::after{content:"";position:absolute;left:100%;top:0;width:${BALLOON_COLUMN}px;height:1px;pointer-events:none}.foli-canvas-side-by-side [${BALLOONS_ATTR}]{padding-right:0}.foli-canvas-side-by-side [${BALLOONS_ATTR}]>.foli-page{margin-right:${BALLOON_COLUMN}px!important}@media print{[${BALLOONS_ATTR}]{padding-right:0!important}[${BALLOONS_ATTR}]>.foli-page{margin-right:auto!important}[${BALLOONS_ATTR}]>.foli-page::after{display:none}.foli-balloons{display:none!important}}`;

/** @internal One balloon, and where its change is on the screen (viewport coordinates). */
export interface Balloon {
  readonly text: string;
  readonly color: string;
  /** The end of its line in the text: the foot of the line of text it is at. */
  readonly x: number;
  readonly y: number;
  /** The page it stands beside. */
  readonly page: number;
  /** What a press on it selects. */
  readonly from: number;
  readonly to: number;
}

interface Box {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

const SVG = "http://www.w3.org/2000/svg";
/** Between two balloons, and from the page to them, at 100%. */
const GAP = 4;
const MARGIN = 16;

/** @internal The balloons of one view. */
export class Balloons {
  private layer: HTMLElement | null = null;
  private placed: { box: Box; balloon: Balloon }[] = [];

  constructor(private readonly doc: Document) {}

  /**
   * Draws `balloons` (in document order) beside `pages`, one under the other from where each
   * change is; those past the page's foot are counted in its last line.
   */
  draw(
    balloons: readonly Balloon[],
    pages: ReadonlyMap<number, DOMRect>,
    scale: number,
    clip: Box,
  ): void {
    const layer = this.layer ?? this.create();
    const win = this.doc.defaultView;
    const width = win?.innerWidth ?? 0;
    const height = win?.innerHeight ?? 0;
    layer.style.clipPath = `inset(${Math.max(0, clip.top)}px ${Math.max(0, width - clip.right)}px ${Math.max(0, height - clip.bottom)}px ${Math.max(0, clip.left)}px)`;
    const lines = this.doc.createElementNS(SVG, "svg");
    Object.assign(lines.style, { position: "absolute", inset: "0", width: "100%", height: "100%" });
    const by = new Map<number, Balloon[]>();
    for (const balloon of balloons) {
      const list = by.get(balloon.page);
      if (list) list.push(balloon);
      else by.set(balloon.page, [balloon]);
    }
    const drawn: { balloon: Balloon; element: HTMLElement; page: DOMRect; more: number }[] = [];
    for (const [index, list] of by) {
      const page = pages.get(index);
      if (!page) continue;
      // No more of them than could stand there, however short.
      const most = Math.max(1, Math.floor(page.height / ((14 + GAP) * scale)));
      list.sort((a, b) => a.y - b.y || a.x - b.x || a.from - b.from);
      for (const [i, balloon] of list.slice(0, most).entries())
        drawn.push({
          balloon,
          element: this.element(balloon.text, balloon.color, scale),
          page,
          more: list.length - i,
        });
    }
    layer.replaceChildren(lines, ...drawn.map((d) => d.element));
    const heights = drawn.map((d) => d.element.offsetHeight);
    this.placed = [];
    let last: DOMRect | null = null;
    let foot = 0;
    let full = false;
    for (const [i, { balloon, element, page, more }] of drawn.entries()) {
      if (page !== last) {
        last = page;
        foot = page.top;
        full = false;
      }
      if (full) {
        element.remove();
        continue;
      }
      const tall = heights[i] as number;
      const left = page.right + MARGIN * scale;
      const top = Math.max(foot, balloon.y - Math.min(tall, 14 * scale));
      // The next one would not fit: this one stands for the rest.
      const next = drawn[i + 1];
      const fits =
        !next ||
        next.page !== page ||
        top + tall + GAP * scale + (heights[i + 1] as number) <= page.bottom;
      if (!fits && more > 1) {
        element.textContent = `… +${more}`;
        full = true;
      }
      Object.assign(element.style, { left: `${left}px`, top: `${top}px` });
      foot = top + (full ? 20 * scale : tall) + GAP * scale;
      const line = this.doc.createElementNS(SVG, "polyline");
      const edge = page.right;
      const middle = top + Math.min(tall / 2, 10 * scale);
      line.setAttribute(
        "points",
        `${balloon.x},${balloon.y} ${edge},${balloon.y} ${left},${middle}`,
      );
      line.setAttribute("fill", "none");
      line.setAttribute("stroke", balloon.color);
      line.setAttribute("stroke-dasharray", "2 2");
      lines.append(line);
      if (!full)
        this.placed.push({
          box: {
            left,
            top,
            right: left + (BALLOON_COLUMN - 2 * MARGIN) * scale,
            bottom: top + tall,
          },
          balloon,
        });
    }
  }

  /** The balloon at a point of the window. */
  at(x: number, y: number): Balloon | null {
    const found = this.placed.find(
      ({ box }) => x >= box.left && x <= box.right && y >= box.top && y <= box.bottom,
    );
    return found?.balloon ?? null;
  }

  clear(): void {
    this.layer?.remove();
    this.layer = null;
    this.placed = [];
  }

  private element(text: string, color: string, scale: number): HTMLElement {
    const element = this.doc.createElement("div");
    element.dir = "auto";
    element.textContent = text;
    Object.assign(element.style, {
      position: "absolute",
      boxSizing: "border-box",
      width: `${(BALLOON_COLUMN - 2 * MARGIN) * scale}px`,
      padding: `${2 * scale}px ${6 * scale}px`,
      border: `1px solid ${color}`,
      borderInlineStart: `${3 * scale}px solid ${color}`,
      borderRadius: `${3 * scale}px`,
      background: "#fff",
      color: "#1f1f1f",
      font: `${11 * scale}px/1.3 system-ui, sans-serif`,
      overflow: "hidden",
      overflowWrap: "anywhere",
      display: "-webkit-box",
      webkitBoxOrient: "vertical",
      webkitLineClamp: "3",
    });
    return element;
  }

  private create(): HTMLElement {
    const layer = this.doc.createElement("div");
    layer.className = "foli-balloons";
    layer.setAttribute("aria-hidden", "true");
    Object.assign(layer.style, {
      position: "fixed",
      inset: "0",
      pointerEvents: "none",
      userSelect: "none",
      zIndex: "1",
    });
    this.doc.body.append(layer);
    this.layer = layer;
    return layer;
  }
}
