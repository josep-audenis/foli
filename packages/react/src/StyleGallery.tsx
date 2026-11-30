import {
  type EditorState,
  paragraphStyleAt,
  paragraphStyles,
  setParagraphStyle,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { type CSSProperties, type KeyboardEvent, useEffect, useId, useRef, useState } from "react";
import { useEditorState } from "./editor.js";
import type { ToolbarCustomProps } from "./FoliToolbar.js";
import { type ToolbarMessage, type Translate, useT } from "./messages.js";

/**
 * Word's built-in paragraph styles: Word shows their names in its own language (Normal is
 * "Normal", Heading 1 "Título 1" in Spanish), and so does a locale (39.1). Other names are the
 * document's own.
 */
const BUILT_IN_STYLES = new Set<string>([
  "Normal",
  "No Spacing",
  "Heading 1",
  "Heading 2",
  "Heading 3",
  "Heading 4",
  "Heading 5",
  "Heading 6",
  "Heading 7",
  "Heading 8",
  "Heading 9",
  "Title",
  "Subtitle",
  "Subtle Emphasis",
  "Emphasis",
  "Intense Emphasis",
  "Strong",
  "Quote",
  "Intense Quote",
  "Subtle Reference",
  "Intense Reference",
  "Book Title",
  "List Paragraph",
  "Caption",
  "TOC Heading",
  "Table of Figures",
  "Footnote Text",
  "Endnote Text",
  "Header",
  "Footer",
]);

/** A paragraph style's name as shown: a built-in's in the reader's language (39.1). @internal */
export const styleName = (t: Translate, name: string): string =>
  BUILT_IN.get(name.toLowerCase()) === undefined
    ? name
    : t(BUILT_IN.get(name.toLowerCase()) as ToolbarMessage);

/** The built-in names by their lowercase form: Word's files name some so ("footnote text"). */
const BUILT_IN = new Map([...BUILT_IN_STYLES].map((name) => [name.toLowerCase(), name]));

/** One style as the gallery draws it: its name, in its own look. */
interface Look {
  id: string;
  name: string;
  /** Word's Quick Styles (`w:qFormat`), and the ones Foli adds: the gallery's first row. */
  quick: boolean;
  /** Its place in Word's gallery (`w:uiPriority`; 99 without one). */
  priority: number;
  style: CSSProperties;
}

const capitalized = (name: string) => name.charAt(0).toUpperCase() + name.slice(1);

/** Looks by resolver: a new one comes with new styles, not with each keystroke. */
const cache = new WeakMap<object, Look[]>();

/** The document's paragraph styles, each in its font, size (capped), color, weight and slant. */
function looks(state: EditorState): Look[] {
  const context = wordContext(state);
  if (!context) return [];
  const known = cache.get(context.resolver);
  if (known) return known;
  const made = drawLooks(state, context);
  cache.set(context.resolver, made);
  return made;
}

function drawLooks(
  state: EditorState,
  context: NonNullable<ReturnType<typeof wordContext>>,
): Look[] {
  const own = new Map(context.envelope.styles.map((s) => [s.id, s]));
  const drawn = paragraphStyles(state).map(({ id, name }) => {
    const run = context.resolver.run(context.resolver.paragraph({ style: id }).run, []);
    const ext = own.get(id)?.ext;
    return {
      id,
      name: capitalized(name),
      quick: !ext || /<w:qFormat\b/.test(ext),
      // A style Foli added (no `ext`): Word's heading priority, else last.
      priority: ext
        ? Number(ext.match(/<w:uiPriority\b[^>]*\bw:val=["'](\d+)/)?.[1] ?? 99)
        : /^Heading\d$/.test(id)
          ? 9
          : 99,
      style: {
        fontFamily: run.font.ascii ?? run.font.hAnsi ?? undefined,
        // Half points; a gallery tile shows 9 to 16 pt.
        fontSize: `${Math.min(16, Math.max(9, run.size / 2))}pt`,
        color: run.color ? `#${run.color}` : undefined,
        fontWeight: run.bold ? 700 : 400,
        fontStyle: run.italic ? "italic" : "normal",
        textDecoration: run.underline ? "underline" : undefined,
        textTransform: run.caps ? "uppercase" : undefined,
      },
    };
  });
  // Word's order: the default style, the Quick Styles by their priority, then the others.
  const isDefault = (look: { id: string }) =>
    own.get(look.id)?.isDefault === true && own.get(look.id)?.type === "paragraph";
  const rest = drawn.filter((look) => !isDefault(look));
  return [
    ...drawn.filter(isDefault),
    ...rest.filter((s) => s.quick).sort((a, b) => a.priority - b.priority),
    ...rest.filter((s) => !s.quick),
  ];
}

const sameLooks = (a: Look[], b: Look[]) =>
  a === b ||
  (a.length === b.length && a.every((look, i) => JSON.stringify(look) === JSON.stringify(b[i])));

/**
 * Word's Styles gallery (29.10): a listbox of the paragraph styles, each drawn in its own look;
 * Up and Down (and Home, End) move through them, Enter and a click apply one, Alt+Down or the
 * arrow at its end shows them all. Left and Right stay the toolbar's.
 * @internal `toolbarItems.styleGallery` is how apps use it.
 */
export function StyleGallery({ editor, disabled, tabIndex, ref, onFocus }: ToolbarCustomProps) {
  const t = useT();
  const id = useId();
  const all = useEditorState(looks, { editor, isEqual: sameLooks });
  const current = useEditorState(paragraphStyleAt, { editor });
  const [open, setOpen] = useState(false);
  // In Word's order, open or not (the row shows the first few).
  const shown = all;
  const list = useRef<HTMLDivElement | null>(null);
  const box = useRef<HTMLDivElement>(null);
  const [active, setActive] = useState<string | null>(null);
  const at = shown.findIndex((s) => s.id === (active ?? current));
  // The active style stays in view: the list scrolls, never the page.
  useEffect(() => {
    const element = list.current;
    const item = element?.children[at] as HTMLElement | undefined;
    if (!element || !item) return;
    if (item.offsetTop < element.scrollTop) element.scrollTop = item.offsetTop;
    else if (item.offsetTop + item.offsetHeight > element.scrollTop + element.clientHeight)
      element.scrollTop = item.offsetTop + item.offsetHeight - element.clientHeight;
  }, [at]);
  // Open, a press anywhere else folds it.
  useEffect(() => {
    if (!open) return;
    const doc = box.current?.ownerDocument ?? document;
    const away = (event: PointerEvent) => {
      if (!box.current?.contains(event.target as Node)) setOpen(false);
    };
    doc.addEventListener("pointerdown", away, true);
    return () => doc.removeEventListener("pointerdown", away, true);
  }, [open]);
  const apply = (style: string) => {
    if (disabled) return;
    editor.run(setParagraphStyle(style));
    setOpen(false);
  };
  const onKeyDown = (event: KeyboardEvent) => {
    const moves: Record<string, number> = {
      ArrowDown: Math.min(shown.length - 1, at + 1),
      ArrowUp: Math.max(0, at - 1),
      Home: 0,
      End: shown.length - 1,
    };
    if (event.key === "ArrowDown" && event.altKey) {
      event.preventDefault();
      setOpen(true);
    } else if (event.key in moves) {
      event.preventDefault();
      event.stopPropagation();
      setActive(shown[moves[event.key] as number]?.id ?? null);
    } else if ((event.key === "Enter" || event.key === " ") && shown[at]) {
      event.preventDefault();
      apply((shown[at] as Look).id);
    } else if (event.key === "Escape" && open) {
      event.preventDefault();
      event.stopPropagation();
      setOpen(false);
    }
  };
  return (
    <div ref={box} className={`foli-style-gallery${open ? " foli-style-gallery-open" : ""}`}>
      <div
        ref={(element) => {
          ref(element);
          list.current = element;
        }}
        role="listbox"
        aria-label={t("Styles" as ToolbarMessage)}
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
        {shown.map((look, i) => (
          // biome-ignore lint/a11y/useFocusableInteractive: options of an aria-activedescendant listbox: the listbox has the focus.
          // biome-ignore lint/a11y/useKeyWithClickEvents: the listbox's keys pick them (Enter, Space).
          <div
            key={look.id}
            id={`${id}-${i}`}
            role="option"
            aria-selected={look.id === current}
            className={`foli-style-gallery-item${i === at ? " foli-style-gallery-active" : ""}`}
            // The focus and the selection stay in the document.
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => apply(look.id)}
          >
            <span style={look.style}>{styleName(t, look.name)}</span>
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
          // The keys go to the list now open, as Word's gallery takes them.
          if (!open) list.current?.focus();
        }}
      >
        ▾
      </span>
    </div>
  );
}
