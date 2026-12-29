import {
  applyStyle,
  changeStyle,
  characterStyleAt,
  deleteStyle,
  documentStyles,
  type Editor,
  type EditorState,
  named,
  openStyleDialog,
  paragraphStyleAt,
  type StyleInfo,
  updateStyleToSelection,
} from "@folijs/core";
import { styleLook, wordContext } from "@folijs/core/internal";
import { type CSSProperties, type KeyboardEvent, useEffect, useId, useRef, useState } from "react";
import { useEditorState } from "./editor.js";
import { type ContextMenuItem, FoliContextMenu } from "./FoliContextMenu.js";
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

const capitalized = (name: string) => name.charAt(0).toUpperCase() + name.slice(1);

/** One style as the gallery draws it: its name, in its own look. */
interface Look {
  info: StyleInfo;
  name: string;
  style: CSSProperties;
}

/** Text in style `id` as a list shows it: its font, size (9 to 16 pt), color, weight, slant. @internal */
export function lookCss(state: EditorState, id: string): CSSProperties {
  const run = styleLook(state, id);
  if (!run) return {};
  return {
    fontFamily: run.font.ascii ?? run.font.hAnsi ?? undefined,
    // Half points.
    fontSize: `${Math.min(16, Math.max(9, run.size / 2))}pt`,
    color: run.color ? `#${run.color}` : undefined,
    fontWeight: run.bold ? 700 : 400,
    fontStyle: run.italic ? "italic" : "normal",
    textDecoration: run.underline ? "underline" : undefined,
    textTransform: run.caps ? "uppercase" : undefined,
    fontVariant: run.smallCaps ? "small-caps" : undefined,
  };
}

/** Looks by resolver: a new one comes with new styles, not with each keystroke. */
const cache = new WeakMap<object, Look[]>();

/** The styles in the document's gallery (Word's Quick Styles), in Word's order. */
function looks(state: EditorState): Look[] {
  const context = wordContext(state);
  if (!context) return [];
  let made = cache.get(context.resolver);
  if (!made) {
    const shown = documentStyles(state).filter(
      (s) => s.isDefault || (s.quick && (s.inDocument || !s.hidden)),
    );
    // The default style first.
    made = [...shown.filter((s) => s.isDefault), ...shown.filter((s) => !s.isDefault)].map(
      (info) => ({ info, name: capitalized(info.name), style: lookCss(state, info.id) }),
    );
    cache.set(context.resolver, made);
  }
  return made;
}

/** The ids of the selection's paragraph style and of its text's (a linked style's either half). @internal */
export const stylesAt = (state: EditorState): (string | null)[] => [
  characterStyleAt(state),
  paragraphStyleAt(state),
];

/** Whether the selection is in `style`: its text's style, else its paragraphs'. @internal */
export const isCurrent = (style: StyleInfo, [text, paragraph]: readonly (string | null)[]) =>
  text ? style.id === text || style.linked === text : style.id === paragraph;

/**
 * What a style's own menu offers (50.5), in the reader's words: updated to match the selection,
 * modified (only `dialogs`: where a toolbar opens them), in the gallery or not, deleted.
 * @internal
 */
export const styleMenu = (t: Translate, style: StyleInfo, dialogs = true): ContextMenuItem[] => {
  const name = styleName(t, capitalized(style.name));
  return [
    {
      key: "updateStyle",
      label: t("Update {name} to match the selection", { name }),
      run: (editor) =>
        editor.run(named("Modify style", updateStyleToSelection(style.id), { repeat: false })),
      enabled: updateStyleToSelection(style.id),
    },
    ...(dialogs
      ? [
          {
            key: "modifyStyle",
            label: t("Modify…"),
            run: (editor: Editor) => editor.run(openStyleDialog(style.id)),
          },
        ]
      : []),
    {
      key: "quickStyle",
      label: style.quick ? t("Remove from the Styles gallery") : t("Add to the Styles gallery"),
      run: (editor) =>
        editor.run(
          named("Modify style", changeStyle(style.id, { quick: !style.quick }), { repeat: false }),
        ),
      separator: true,
    },
    {
      key: "deleteStyle",
      label: t("Delete {name}", { name }),
      run: (editor) => editor.run(named("Delete style", deleteStyle(style.id), { repeat: false })),
      enabled: deleteStyle(style.id),
    },
  ];
};

const sameLooks = (a: Look[], b: Look[]) =>
  a === b ||
  (a.length === b.length && a.every((look, i) => JSON.stringify(look) === JSON.stringify(b[i])));

/**
 * Word's Styles gallery (29.10): a listbox of the Quick Styles, each drawn in its own look;
 * Up and Down (and Home, End) move through them, Enter and a click apply one, Alt+Down or the
 * arrow at its end shows them all, a right click (Shift+F10) one's menu. Left and Right stay the toolbar's.
 * @internal `toolbarItems.styleGallery` is how apps use it.
 */
export function StyleGallery({ editor, disabled, tabIndex, ref, onFocus }: ToolbarCustomProps) {
  const t = useT();
  const id = useId();
  const all = useEditorState(looks, { editor, isEqual: sameLooks });
  const current = useEditorState(stylesAt, {
    editor,
    isEqual: (a, b) => a.every((id, i) => id === b[i]),
  });
  const [menu, setMenu] = useState<{ style: StyleInfo; at: { x: number; y: number } } | null>(null);
  const [open, setOpen] = useState(false);
  // In Word's order, open or not (the row shows the first few).
  const shown = all;
  const list = useRef<HTMLDivElement | null>(null);
  const box = useRef<HTMLDivElement>(null);
  const [active, setActive] = useState<string | null>(null);
  const at = shown.findIndex(({ info }) =>
    active ? info.id === active : isCurrent(info, current),
  );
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
    editor.run(named("Style", applyStyle(style)));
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
      setActive(shown[moves[event.key] as number]?.info.id ?? null);
    } else if ((event.key === "Enter" || event.key === " ") && shown[at]) {
      event.preventDefault();
      apply((shown[at] as Look).info.id);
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
        onContextMenu={(event) => {
          const items = [...event.currentTarget.children] as HTMLElement[];
          const pressed = items.findIndex((item) => item.contains(event.target as Node));
          // From the keyboard: the active style's, under it.
          const i = pressed < 0 ? at : pressed;
          const look = shown[i];
          if (disabled || !look) return;
          event.preventDefault();
          const box = items[i]?.getBoundingClientRect();
          const pointer = pressed >= 0 && (event.clientX !== 0 || event.clientY !== 0);
          setMenu({
            style: look.info,
            at: pointer
              ? { x: event.clientX, y: event.clientY }
              : { x: box?.left ?? 0, y: box?.bottom ?? 0 },
          });
        }}
      >
        {shown.map((look, i) => (
          // biome-ignore lint/a11y/useFocusableInteractive: options of an aria-activedescendant listbox: the listbox has the focus.
          // biome-ignore lint/a11y/useKeyWithClickEvents: the listbox's keys pick them (Enter, Space).
          <div
            key={look.info.id}
            id={`${id}-${i}`}
            role="option"
            aria-selected={isCurrent(look.info, current)}
            className={`foli-style-gallery-item${i === at ? " foli-style-gallery-active" : ""}`}
            // The focus and the selection stay in the document.
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => apply(look.info.id)}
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
      {menu && !disabled && all.some(({ info }) => info.id === menu.style.id) && (
        <FoliContextMenu
          editor={editor}
          label={t("Style options")}
          items={styleMenu(t, menu.style)}
          at={menu.at}
          onFocusDocument={() => list.current?.focus()}
          onClose={() => setMenu(null)}
        />
      )}
    </div>
  );
}
