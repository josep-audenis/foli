/**
 * What the editable view draws around tables while one works on them (53.1, 53.6, 53.7): the
 * gridlines of borders not drawn, a "+" where a row or a column can go in, the handle that
 * selects or moves the table, and Draw Table's pencil and eraser. All of it is the view's own, on
 * the screen only: never in the document, a print or a copy. The pointer's chrome listens to the
 * whole page only while a table is under the pointer, and shows for a mouse, not for touch; what it does
 * has commands (Insert Rows and Columns, Move Up and Down, Split Cells, Merge Cells).
 */
import type { Box } from "./controls.js";

// ---- Gridlines (53.1) -----------------------------------------------------------------------------

/** On the host while gridlines show. @internal */
export const GRIDLINES_ATTR = "data-foli-gridlines";
/** A table that was marked; a cell's edges that no border is drawn on. */
const RULED_ATTR = "data-foli-ruled";
const BARE_ATTR = "data-foli-bare";

const dashes = (angle: number) =>
  `repeating-linear-gradient(${angle}deg,#8a8886 0 3px,transparent 3px 6px)`;
const bareSide = (side: string, angle: number) =>
  `[${GRIDLINES_ATTR}] td[${BARE_ATTR}~=${side}]{--foli-${side}:${dashes(angle)}}`;

/** Backgrounds, not borders: a line shown moves no text. @internal */
export const TABLE_CHROME_STYLES =
  `@media screen{[${GRIDLINES_ATTR}] td[${BARE_ATTR}]{--foli-top:none;--foli-bottom:none;--foli-left:none;--foli-right:none;` +
  `background-image:var(--foli-top),var(--foli-bottom),var(--foli-left),var(--foli-right);background-size:100% 1px,100% 1px,1px 100%,1px 100%;background-position:top,bottom,left,right;background-repeat:no-repeat}` +
  `${bareSide("top", 90)}${bareSide("bottom", 90)}${bareSide("left", 0)}${bareSide("right", 0)}}` +
  `[data-foli-table-mode=draw] :is(.foli-page,.foli-story-flow,.foli-page *,.foli-story-flow *){cursor:crosshair}` +
  `[data-foli-table-mode=erase] :is(.foli-page,.foli-story-flow,.foli-page *,.foli-story-flow *){cursor:cell}` +
  `[data-foli-table-mode] :is(.foli-page,.foli-story-flow){touch-action:none}`;

const SIDES = ["Top", "Left", "Bottom", "Right"] as const;
const drawn = (cell: HTMLElement | undefined, side: (typeof SIDES)[number]) => {
  const style = cell?.style[`border${side}Style`];
  return !!style && style !== "none";
};

/**
 * Marks the edges of the tables in `root` that no border is drawn on. From the cells' own styles:
 * nothing is laid out.
 * @internal
 */
export const ruleTables = (root: Element): void => rule(root.querySelectorAll("table"));

/**
 * Marks what `records` say was drawn: tables, and rows of a table that stays (a key draws only its
 * own row again, and rows go from page to page), whose edges depend on the rows they meet there.
 * @internal
 */
export function ruleChanged(records: readonly MutationRecord[]): void {
  const tables = new Set<HTMLTableElement>();
  for (const { target, addedNodes } of records) {
    if (!target.isConnected) continue;
    if (target.nodeName === "TBODY" || target.nodeName === "TABLE")
      tables.add((target as Element).closest("table") as HTMLTableElement);
    // (A table marked before that only went to another page stays as it is.)
    for (const node of addedNodes)
      if (node.nodeType === Node.ELEMENT_NODE && node.isConnected)
        for (const table of [node as Element, ...(node as Element).querySelectorAll("table")])
          if (table.matches(`table:not([${RULED_ATTR}])`)) tables.add(table as HTMLTableElement);
  }
  rule(tables);
}

function rule(tables: Iterable<HTMLTableElement>): void {
  for (const table of tables) {
    table.setAttribute(RULED_ATTR, "");
    /** The cell at each row and column, a merged one at all it covers. */
    const at: HTMLTableCellElement[][] = [...(table.tBodies[0]?.rows ?? [])].map(() => []);
    const cells: { cell: HTMLTableCellElement; row: number; column: number }[] = [];
    [...(table.tBodies[0]?.rows ?? [])].forEach((tr, row) => {
      let column = 0;
      for (const cell of tr.cells) {
        if (cell.style.display === "none") continue;
        while (at[row]?.[column]) column++;
        cells.push({ cell, row, column });
        for (let r = row; r < Math.min(row + cell.rowSpan, at.length); r++)
          for (let c = column; c < column + cell.colSpan; c++) (at[r] as (typeof cell)[])[c] = cell;
      }
    });
    for (const { cell, row, column } of cells) {
      const next = {
        Top: at[row - 1]?.[column],
        Left: at[row]?.[column - 1],
        Bottom: at[row + cell.rowSpan]?.[column],
        Right: at[row]?.[column + cell.colSpan],
      };
      const bare = SIDES.filter((side) => {
        const facing = ({ Top: "Bottom", Left: "Right", Bottom: "Top", Right: "Left" } as const)[
          side
        ];
        // An edge two cells share is the lower's and the right one's to show.
        if (next[side] && (side === "Bottom" || side === "Right")) return false;
        return !drawn(cell, side) && !drawn(next[side], facing);
      });
      const sides = bare.join(" ").toLowerCase();
      if (sides === (cell.getAttribute(BARE_ATTR) ?? "")) continue;
      if (sides) cell.setAttribute(BARE_ATTR, sides);
      else cell.removeAttribute(BARE_ATTR);
    }
  }
}

// ---- The "+" and the table's handle (53.7) ----------------------------------------------------------

/** A top-level table as it is drawn on one page. @internal */
export interface DrawnTable<T> {
  readonly table: T;
  readonly rect: DOMRect;
  /** Each column's right edge, and the bottom of each row drawn, on the screen. */
  readonly edges: readonly number[];
  readonly rows: readonly { index: number; bottom: number }[];
}

/** What the chrome needs of its view. @internal */
export interface TableChromeHost<T> {
  readonly host: HTMLElement;
  /** Whether anything may show: editable, nothing else under way. */
  ready(): boolean;
  /** The table around an element, if any. */
  at(target: Element): DrawnTable<T> | null;
  /** Whether columns can go in now (not while tracking). */
  columns(): boolean;
  /** Whether the table can be moved (not in a header or a note). */
  movable(): boolean;
  visible(): { left: number; top: number; right: number; bottom: number };
  insert(table: T, axis: "row" | "column", after: number): void;
  select(table: T): void;
  /** Where the table would go let go at a point: the line there, and the position. */
  place(table: T, x: number, y: number): { line: Box; pos: number } | null;
  move(table: T, pos: number): void;
}

/** How far from the table the chrome stays, px. */
const REACH = 26;
/** The "+" and the handle, px. */
const PLUS = 14;
const HANDLE = 16;

/** @internal */
export class TableChrome<T> {
  private shown: DrawnTable<T> | null = null;
  private handle: HTMLElement | null = null;
  private plus: HTMLElement | null = null;
  private dragging: (() => void) | null = null;

  constructor(private readonly view: TableChromeHost<T>) {}

  private get doc(): Document {
    return this.view.host.ownerDocument;
  }

  /** The pointer came over something in the host. */
  over(event: PointerEvent): void {
    if (event.pointerType !== "mouse" || event.buttons || this.dragging) return;
    const target = event.target as Element | null;
    if (!target?.closest?.("td, table") || !this.view.ready()) return;
    const table = this.view.at(target);
    if (!table) return;
    const first = !this.shown;
    this.shown = table;
    if (first) {
      this.doc.addEventListener("pointermove", this.onMove, { passive: true });
      this.doc.addEventListener("scroll", this.hide, { capture: true, passive: true });
      this.doc.addEventListener("keydown", this.hide, true);
      this.doc.defaultView?.addEventListener("blur", this.hide);
    }
    this.draw();
  }

  /** Nothing shows: the pointer left, the document changed, something else began. */
  readonly hide = (): void => {
    this.dragging?.();
    if (!this.shown) return;
    this.shown = null;
    this.handle?.remove();
    this.plus?.remove();
    this.handle = null;
    this.plus = null;
    this.doc.removeEventListener("pointermove", this.onMove);
    this.doc.removeEventListener("scroll", this.hide, true);
    this.doc.removeEventListener("keydown", this.hide, true);
    this.doc.defaultView?.removeEventListener("blur", this.hide);
  };

  private element(name: string, left: number, top: number, size: number): HTMLElement {
    const element = this.doc.createElement("div");
    element.setAttribute(`data-foli-table-${name}`, "");
    // A shortcut for the pointer: the keyboard and assistive technology have the commands.
    element.setAttribute("aria-hidden", "true");
    element.setAttribute("contenteditable", "false");
    Object.assign(element.style, {
      position: "fixed",
      left: `${left}px`,
      top: `${top}px`,
      width: `${size}px`,
      height: `${size}px`,
      boxSizing: "border-box",
      border: "1px solid GrayText",
      borderRadius: name === "plus" ? "50%" : "2px",
      background: "Canvas",
      color: "CanvasText",
      font: `${size - 2}px/${size - 3}px system-ui,sans-serif`,
      textAlign: "center",
      userSelect: "none",
      zIndex: "2147483000",
      cursor: name === "plus" ? "pointer" : "move",
    });
    this.doc.body.append(element);
    return element;
  }

  /** Whether a box is where the editor shows (not over the app's own bars). */
  private fits(left: number, top: number, size: number): boolean {
    const box = this.view.visible();
    return (
      left >= box.left && top >= box.top && left + size <= box.right && top + size <= box.bottom
    );
  }

  private draw(): void {
    this.handle?.remove();
    this.handle = null;
    const { shown } = this;
    if (!shown || !this.view.movable()) return;
    const [left, top] = [shown.rect.left - HANDLE - 2, shown.rect.top - HANDLE + 2];
    if (!this.fits(left, top, HANDLE)) return;
    const handle = this.element("move", left, top, HANDLE);
    handle.textContent = "✥";
    handle.addEventListener("pointerdown", (event) => this.press(event, shown));
    this.handle = handle;
  }

  private readonly onMove = (event: PointerEvent): void => {
    const { shown } = this;
    if (!shown || this.dragging) return;
    const { clientX: x, clientY: y } = event;
    const { rect } = shown;
    const near =
      x > rect.left - REACH &&
      x < rect.right + REACH &&
      y > rect.top - REACH &&
      y < rect.bottom + REACH;
    if (!near || !this.view.ready()) {
      this.hide();
      return;
    }
    if (event.target === this.plus && !event.buttons) return;
    this.plus?.remove();
    this.plus = null;
    // Not while text is being selected.
    if (event.buttons) return;
    // Beside a line between rows, or right at the top of one between columns: a narrow strip, so
    // that the text above the table is still the pointer's.
    if (x <= rect.left + 3 && x >= rect.left - REACH + 4) {
      const row = shown.rows.find(({ bottom }) => Math.abs(bottom - y) <= PLUS / 2);
      if (row) this.offer("row", row.index, rect.left - PLUS - 1, row.bottom - PLUS / 2);
    } else if (y <= rect.top + 3 && y >= rect.top - PLUS / 2 && this.view.columns()) {
      const column = shown.edges.findIndex((edge) => Math.abs(edge - x) <= PLUS / 2);
      if (column >= 0)
        this.offer(
          "column",
          column,
          (shown.edges[column] as number) - PLUS / 2,
          rect.top - PLUS + 3,
        );
    }
  };

  private offer(axis: "row" | "column", after: number, left: number, top: number): void {
    const { shown } = this;
    if (!shown || !this.fits(left, top, PLUS)) return;
    const plus = this.element("plus", left, top, PLUS);
    plus.dataset.axis = axis;
    plus.textContent = "+";
    plus.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      this.hide();
      this.view.insert(shown.table, axis, after);
    });
    this.plus = plus;
  }

  /** The handle pressed: let go in place it selects the table, moved it drags it. */
  private press(event: PointerEvent, { table }: DrawnTable<T>): void {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    const { doc } = this;
    const [x, y] = [event.clientX, event.clientY];
    let moved = false;
    let found: ReturnType<TableChromeHost<T>["place"]> = null;
    const line = doc.createElement("div");
    line.setAttribute("aria-hidden", "true");
    line.setAttribute("data-foli-table-place", "");
    Object.assign(line.style, {
      position: "fixed",
      display: "none",
      height: "0",
      borderTop: "2px solid Highlight",
      pointerEvents: "none",
      zIndex: "2147483000",
    });
    doc.body.append(line);
    const stop = () => {
      this.dragging = null;
      line.remove();
      doc.removeEventListener("pointermove", onMove);
      doc.removeEventListener("pointerup", onUp);
      doc.removeEventListener("pointercancel", stop);
      doc.removeEventListener("keydown", onKey, true);
      doc.defaultView?.removeEventListener("blur", stop);
    };
    const onMove = (e: PointerEvent) => {
      // Let go where no pointerup reached the page.
      if (!(e.buttons & 1)) return stop();
      moved ||= Math.hypot(e.clientX - x, e.clientY - y) > 4;
      if (!moved) return;
      found = this.view.place(table, e.clientX, e.clientY);
      line.style.display = found ? "block" : "none";
      if (!found) return;
      const { left, top, width } = found.line;
      Object.assign(line.style, { left: `${left}px`, top: `${top - 1}px`, width: `${width}px` });
    };
    const onUp = () => {
      const to = found;
      const was = moved;
      this.hide();
      stop();
      if (!was) this.view.select(table);
      else if (to) this.view.move(table, to.pos);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== "Escape") return;
      e.preventDefault();
      e.stopPropagation();
      stop();
    };
    doc.addEventListener("pointermove", onMove);
    doc.addEventListener("pointerup", onUp);
    doc.addEventListener("pointercancel", stop);
    doc.addEventListener("keydown", onKey, true);
    doc.defaultView?.addEventListener("blur", stop);
    this.dragging = stop;
  }
}
