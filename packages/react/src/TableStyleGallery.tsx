import {
  type BorderJSON,
  type EditorState,
  named,
  setTableStyle,
  tableStyleAt,
  tableStyleGallery,
  tableStyleOptions,
  tableStyles,
} from "@folijs/core";
import { galleryStyle, Resolver, wordContext } from "@folijs/core/internal";
import { type CSSProperties, type KeyboardEvent, useEffect, useId, useRef, useState } from "react";
import { useEditorState } from "./editor.js";
import type { ToolbarCustomProps } from "./FoliToolbar.js";
import { type ToolbarMessage, type Translate, useT } from "./messages.js";

/** A preview's size: Word's thumbnails show five columns of five rows. */
const SIZE = 5;

/** One cell of a preview: its fill, edges, and its text's color and weight. */
interface Square {
  style: CSSProperties;
  text: CSSProperties;
}

/** A style as the gallery shows it: its name (the file's), whether it is Word's, its preview. */
interface Tile {
  name: string;
  gallery: boolean;
  cells: Square[][];
}

/**
 * Word's name for a gallery style, in the reader's language (39.1): "Grid Table 4 - Accent 1"
 * for the file's "Grid Table 4 Accent 1".
 */
function shown(t: Translate, name: string): string {
  const [, style = name, accent] = /^(.*?)(?: Accent (\d))?$/.exec(name) ?? [];
  const named = t(style as ToolbarMessage);
  return accent ? t("{style} - Accent {accent}", { style: named, accent }) : named;
}

const css = (border: BorderJSON | undefined): string => {
  if (!border || border.style === "none" || border.style === "nil") return "none";
  const color = !border.color || border.color === "auto" ? "#000000" : `#${border.color}`;
  if (border.style === "double") return `3px double ${color}`;
  // Eighths of a point: anything over a point is drawn two pixels wide.
  return `${(border.size ?? 4) > 8 ? 2 : 1}px solid ${color}`;
};

/** Tiles by envelope and look: a new one comes with new styles or options, not each keystroke. */
const cache = new WeakMap<object, Map<string, Tile[]>>();

/**
 * The document's own table styles (Word's "Custom", but Normal Table) and Word's gallery, each
 * drawn on a five by five sample with the table's Table Style Options, for the document's theme.
 */
function tiles(state: EditorState): Tile[] {
  const context = wordContext(state);
  if (!context) return [];
  const options = tableStyleOptions(state);
  const look = options
    ? {
        firstRow: options.headerRow,
        lastRow: options.totalRow,
        firstColumn: options.firstColumn,
        lastColumn: options.lastColumn,
        noHBand: !options.bandedRows,
        noVBand: !options.bandedColumns,
      }
    : { firstRow: true, firstColumn: true, noVBand: true };
  const lookKey = JSON.stringify(look);
  const { envelope } = context;
  let known = cache.get(envelope);
  if (!known) {
    known = new Map();
    cache.set(envelope, known);
  }
  const hit = known.get(lookKey);
  if (hit) return hit;
  const gallery = tableStyleGallery().map((s) => s.name);
  // Names match without case, as Word's (and `setTableStyle`) do.
  const key = (name: string) => name.toLowerCase();
  const inGallery = new Set(gallery.map(key));
  const own = tableStyles(state).filter((n) => !inGallery.has(key(n)) && key(n) !== "normal table");
  const tables = envelope.styles.filter((s) => s.type === "table" && s.name);
  const present = new Set(tables.map((s) => key(s.name as string)));
  const plain = envelope.styles.find((s) => s.type === "table" && s.isDefault)?.id;
  // The gallery's styles the document lacks, as `setTableStyle` would add them.
  const added = gallery
    .filter((name) => !present.has(key(name)))
    .map((name) => galleryStyle(name, envelope.theme?.colors))
    .filter((s) => s !== null)
    .map((s) => ({ ...s, id: `foli-gallery-${s.id}`, ...(plain ? { basedOn: plain } : {}) }));
  const resolver = new Resolver({ ...envelope, styles: [...envelope.styles, ...added] });
  const idOf = new Map<string, string>();
  for (const s of tables)
    if (!idOf.has(key(s.name as string))) idOf.set(key(s.name as string), s.id);
  for (const s of added) idOf.set(key(s.name as string), s.id);
  const made = [...own, ...gallery].map((name) => {
    const table = { style: idOf.get(key(name)) ?? null, look };
    const cells = Array.from({ length: SIZE }, (_, row) =>
      Array.from({ length: SIZE }, (_, cell) => {
        const format = resolver.cell(table, {}, {}, { row, rows: SIZE, cell, cells: SIZE });
        const { run } = resolver.paragraph({}, format);
        return {
          style: {
            background: format.shading ? `#${format.shading}` : undefined,
            borderTop: css(format.borders.top),
            borderLeft: css(format.borders.left),
            borderBottom: css(format.borders.bottom),
            borderRight: css(format.borders.right),
          },
          text: {
            background: run.color ? `#${run.color}` : "#000000",
            height: run.bold ? 2 : 1,
          },
        };
      }),
    );
    return { name, gallery: inGallery.has(key(name)), cells };
  });
  known.set(lookKey, made);
  return made;
}

const sameTiles = (a: Tile[], b: Tile[]) => a === b;

/**
 * Word's Table Styles gallery (36.2): a listbox of the table styles, each drawn on a sample with
 * the table's Table Style Options; Up and Down (and Home, End) move through them, Enter and a
 * click apply one, Alt+Down or the arrow at its end shows them all. Left and Right stay the
 * toolbar's.
 * @internal `toolbarItems.tableStyleGallery` is how apps use it.
 */
export function TableStyleGallery({
  editor,
  disabled,
  tabIndex,
  ref,
  onFocus,
}: ToolbarCustomProps) {
  const t = useT();
  const id = useId();
  const all = useEditorState(tiles, { editor, isEqual: sameTiles });
  const current = useEditorState(tableStyleAt, { editor });
  const [open, setOpen] = useState(false);
  const list = useRef<HTMLDivElement | null>(null);
  const box = useRef<HTMLDivElement>(null);
  const [active, setActive] = useState<string | null>(null);
  const at = all.findIndex((s) => s.name.toLowerCase() === (active ?? current)?.toLowerCase());
  // The active style stays in view: the list scrolls, never the page.
  useEffect(() => {
    const element = list.current;
    const item = element?.children[at] as HTMLElement | undefined;
    if (!element || !item) return;
    if (item.offsetTop < element.scrollTop) element.scrollTop = item.offsetTop;
    else if (item.offsetTop + item.offsetHeight > element.scrollTop + element.clientHeight)
      element.scrollTop = item.offsetTop + item.offsetHeight - element.clientHeight;
  }, [at]);
  useEffect(() => {
    if (!open) return;
    const doc = box.current?.ownerDocument ?? document;
    const away = (event: PointerEvent) => {
      if (!box.current?.contains(event.target as Node)) setOpen(false);
    };
    doc.addEventListener("pointerdown", away, true);
    return () => doc.removeEventListener("pointerdown", away, true);
  }, [open]);
  const apply = (name: string) => {
    if (disabled) return;
    editor.run(named("Table style", setTableStyle(name)));
    setOpen(false);
  };
  const onKeyDown = (event: KeyboardEvent) => {
    const moves: Record<string, number> = {
      ArrowDown: Math.min(all.length - 1, at + 1),
      ArrowUp: Math.max(0, at - 1),
      Home: 0,
      End: all.length - 1,
    };
    if (event.key === "ArrowDown" && event.altKey) {
      event.preventDefault();
      setOpen(true);
    } else if (event.key in moves) {
      event.preventDefault();
      event.stopPropagation();
      setActive(all[moves[event.key] as number]?.name ?? null);
    } else if ((event.key === "Enter" || event.key === " ") && all[at]) {
      event.preventDefault();
      apply((all[at] as Tile).name);
    } else if (event.key === "Escape" && open) {
      event.preventDefault();
      event.stopPropagation();
      setOpen(false);
    }
  };
  return (
    <div
      ref={box}
      className={`foli-style-gallery foli-table-gallery${open ? " foli-style-gallery-open" : ""}`}
    >
      <div
        ref={(element) => {
          ref(element);
          list.current = element;
        }}
        role="listbox"
        aria-label={t("Table Styles" as ToolbarMessage)}
        aria-disabled={disabled || undefined}
        aria-activedescendant={at >= 0 ? `${id}-${at}` : undefined}
        tabIndex={tabIndex}
        className="foli-style-gallery-list"
        onFocus={onFocus}
        onBlur={() => {
          setActive(null);
          setOpen(false);
        }}
        onKeyDown={onKeyDown}
      >
        {all.map((tile, i) => (
          // biome-ignore lint/a11y/useFocusableInteractive: options of an aria-activedescendant listbox: the listbox has the focus.
          // biome-ignore lint/a11y/useKeyWithClickEvents: the listbox's keys pick them (Enter, Space).
          <div
            key={tile.name}
            id={`${id}-${i}`}
            role="option"
            aria-selected={tile.name.toLowerCase() === current?.toLowerCase()}
            aria-label={tile.gallery ? shown(t, tile.name) : tile.name}
            title={tile.gallery ? shown(t, tile.name) : tile.name}
            className={`foli-style-gallery-item foli-table-gallery-item${i === at ? " foli-style-gallery-active" : ""}`}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => apply(tile.name)}
          >
            <span className="foli-table-preview" aria-hidden="true">
              {tile.cells.map((row, r) =>
                row.map((square, c) => (
                  // biome-ignore lint/suspicious/noArrayIndexKey: a fixed grid.
                  <span key={`${r}-${c}`} style={square.style}>
                    <span style={square.text} />
                  </span>
                )),
              )}
            </span>
          </div>
        ))}
      </div>
      <span
        aria-hidden="true"
        className="foli-style-gallery-more"
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => {
          if (disabled) return;
          setOpen(!open);
          if (!open) list.current?.focus();
        }}
      >
        ▾
      </span>
    </div>
  );
}
