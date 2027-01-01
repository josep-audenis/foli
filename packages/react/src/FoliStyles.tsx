/**
 * Word's Styles pane and Style Inspector (Phase 50), beside the pages: the document's styles,
 * each applied with a press and changed from its menu; and what is applied where the selection
 * is, the styles' part and its own, each cleared alone.
 */
import {
  type AppliedFormatting,
  applyStyle,
  clearFormattingOf,
  documentStyles,
  type Editor,
  type EditorState,
  type FormattingLevel,
  formattingAt,
  formattingPaneShown,
  named,
  openDialog,
  type StyleInfo,
  stylesPaneShown,
  toggleFormattingPane,
  toggleStylesPane,
  usedStyles,
} from "@folijs/core";
import {
  type KeyboardEvent,
  type ReactNode,
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
} from "react";
import { useActiveEditor, useEditorOrContext, useEditorState } from "./editor.js";
import { FoliContextMenu } from "./FoliContextMenu.js";
import {
  type ToolbarMessage,
  type ToolbarMessages,
  type Translate,
  translator,
  useLang,
  useMessages,
} from "./messages.js";
import { isCurrent, lookCss, styleMenu, styleName, stylesAt } from "./StyleGallery.js";

export interface FoliStylesProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** The document cannot change (or only its comments): nothing shows. */
  readOnly?: boolean | undefined;
  /** Whether a toolbar opens the New Style and Modify Style dialogs (default true). */
  dialogs?: boolean | undefined;
  /** The toolbar's translations (`FoliToolbarProps.messages`). */
  messages?: ToolbarMessages | undefined;
  /** After a press applied something: the document takes the focus back. */
  onClickCommand?: (() => void) | undefined;
}

type Shown = "recommended" | "used" | "all";
const SHOWN: readonly (readonly [Shown, ToolbarMessage])[] = [
  ["recommended", "Recommended"],
  ["used", "In use"],
  ["all", "All styles"],
];

const sameSet = (a: ReadonlySet<string>, b: ReadonlySet<string>) =>
  a.size === b.size && [...a].every((id) => b.has(id));
const sameJson = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);
const NONE: ReadonlySet<string> = new Set();

/**
 * The styles pane and the applied formatting, each while its switch is on (`stylesPaneShown`,
 * `formattingPaneShown`: Ctrl+Alt+Shift+S and Shift+F1). `FoliEditor` has it beside the pages.
 */
export function FoliStyles({ readOnly = false, ...props }: FoliStylesProps) {
  const body = useEditorOrContext(props.editor, "FoliStyles");
  const styles = useEditorState(stylesPaneShown, { editor: body });
  const applied = useEditorState(formattingPaneShown, { editor: body });
  const editor = useActiveEditor(body);
  const messages = useMessages(props.messages);
  const t = useMemo(() => translator(messages), [messages]);
  const lang = useLang();
  if (readOnly || (!styles && !applied)) return null;
  const close = (command: typeof toggleStylesPane) => {
    body.run(command);
    props.onClickCommand?.();
  };
  return (
    <div className="foli-styles" lang={lang}>
      {applied && (
        <Pane t={t} label="Applied formatting" onClose={() => close(toggleFormattingPane)}>
          <Applied t={t} editor={editor} onClickCommand={props.onClickCommand} />
        </Pane>
      )}
      {styles && (
        <Pane t={t} label="Styles" onClose={() => close(toggleStylesPane)}>
          <StyleList
            t={t}
            editor={editor}
            dialogs={props.dialogs ?? true}
            onClickCommand={props.onClickCommand}
          />
        </Pane>
      )}
    </div>
  );
}

/** A pane beside the pages: its name, a button and Escape to put it away. @internal */
export function Pane({
  t,
  label,
  onClose,
  children,
}: {
  t: Translate;
  label: ToolbarMessage;
  onClose: () => void;
  children: ReactNode;
}) {
  return (
    <section
      aria-label={t(label)}
      className="foli-styles-pane"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose();
      }}
    >
      <div className="foli-styles-header">
        <h2>{t(label)}</h2>
        <button type="button" aria-label={t("Close")} onClick={onClose}>
          ×
        </button>
      </div>
      {children}
    </section>
  );
}

function StyleList({
  t,
  editor,
  dialogs,
  onClickCommand,
}: {
  t: Translate;
  editor: Editor;
  dialogs: boolean;
  onClickCommand: (() => void) | undefined;
}) {
  const id = useId();
  const [which, setWhich] = useState<Shown>("recommended");
  const [looks, setLooks] = useState(true);
  const all = useEditorState(documentStyles, { editor });
  const current = useEditorState(stylesAt, { editor, isEqual: sameJson });
  // Asked of the text only while it is what shows.
  const used = useEditorState((state) => (which === "used" ? usedStyles(state) : NONE), {
    editor,
    isEqual: sameSet,
  });
  const shown = useMemo(
    () =>
      all.filter((s) =>
        which === "all" ? true : which === "used" ? used.has(s.id) : !s.hidden && s.priority < 99,
      ),
    [all, which, used],
  );
  const [active, setActive] = useState<string | null>(null);
  const [menu, setMenu] = useState<{ style: StyleInfo; at: { x: number; y: number } } | null>(null);
  const list = useRef<HTMLUListElement>(null);
  // The list is one tab stop: the arrows move in it.
  const at = Math.max(
    0,
    shown.findIndex((s) => (active ? s.id === active : isCurrent(s, current))),
  );
  const rowAt = (i: number) => list.current?.children[i] as HTMLElement | undefined;
  /** The style whose menu was opened last, and its row. */
  const asked = useRef<{ id: string; row: number } | null>(null);
  // Deleted from its menu, its row goes with the focus: the next one has it.
  useEffect(() => {
    if (!asked.current || shown.some((s) => s.id === asked.current?.id)) return;
    const row = Math.min(asked.current.row, shown.length - 1);
    asked.current = null;
    if (document.activeElement !== document.body) return;
    setActive(shown[row]?.id ?? null);
    (list.current?.children[row] as HTMLElement | undefined)?.querySelector("button")?.focus();
  }, [shown]);
  const openMenu = (style: StyleInfo, i: number, point?: { x: number; y: number }) => {
    const box = rowAt(i)?.getBoundingClientRect();
    asked.current = { id: style.id, row: i };
    setActive(style.id);
    setMenu({ style, at: point ?? { x: box?.left ?? 0, y: box?.bottom ?? 0 } });
  };
  const onKeyDown = (event: KeyboardEvent) => {
    const moves: Record<string, number> = {
      ArrowDown: Math.min(shown.length - 1, at + 1),
      ArrowUp: Math.max(0, at - 1),
      Home: 0,
      End: shown.length - 1,
    };
    const to = Object.hasOwn(moves, event.key) ? moves[event.key] : undefined;
    const inRow = event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? 0 : -1;
    if (to === undefined && inRow < 0) return;
    event.preventDefault();
    if (to !== undefined) setActive(shown[to]?.id ?? null);
    rowAt(to ?? at)
      ?.querySelectorAll("button")
      [to === undefined ? inRow : 0]?.focus();
  };
  return (
    <>
      <div className="foli-styles-options">
        <label htmlFor={`${id}-shown`}>{t("Show")}</label>
        <select
          id={`${id}-shown`}
          value={which}
          onChange={(event) => setWhich(event.target.value as Shown)}
        >
          {SHOWN.map(([value, label]) => (
            <option key={value} value={value}>
              {t(label)}
            </option>
          ))}
        </select>
        <label>
          <input
            type="checkbox"
            checked={looks}
            onChange={(event) => setLooks(event.target.checked)}
          />
          {t("Show each style's look")}
        </label>
      </div>
      <ul ref={list} className="foli-styles-list" aria-label={t("Styles")} onKeyDown={onKeyDown}>
        {shown.map((style, i) => (
          <StyleRow
            key={style.id}
            t={t}
            style={style}
            state={editor.state}
            look={looks}
            tab={i === at}
            current={isCurrent(style, current)}
            onApply={() => {
              setActive(null);
              if (editor.run(named("Style", applyStyle(style.id)))) onClickCommand?.();
            }}
            onMenu={(point) => openMenu(style, i, point)}
          />
        ))}
      </ul>
      {!shown.length && <p>{t("No styles.")}</p>}
      {dialogs && (
        <button
          type="button"
          className="foli-styles-new"
          onClick={() => editor.run(openDialog("style"))}
        >
          {t("New Style…")}
        </button>
      )}
      {menu && all.some((s) => s.id === menu.style.id && s.name === menu.style.name) && (
        <FoliContextMenu
          editor={editor}
          label={t("Style options")}
          items={styleMenu(t, menu.style, dialogs)}
          at={menu.at}
          onFocusDocument={() => rowAt(at)?.querySelector("button")?.focus()}
          onClose={() => setMenu(null)}
        />
      )}
    </>
  );
}

function StyleRow({
  t,
  style,
  state,
  look,
  tab,
  current,
  onApply,
  onMenu,
}: {
  t: Translate;
  style: StyleInfo;
  state: EditorState;
  look: boolean;
  /** The list's tab stop. */
  tab: boolean;
  current: boolean;
  onApply: () => void;
  onMenu: (point?: { x: number; y: number }) => void;
}) {
  const name = styleName(t, style.name);
  return (
    <li
      className="foli-styles-row"
      onContextMenu={(event) => {
        event.preventDefault();
        const pointer = event.clientX !== 0 || event.clientY !== 0;
        onMenu(pointer ? { x: event.clientX, y: event.clientY } : undefined);
      }}
    >
      <button
        type="button"
        className="foli-styles-item"
        aria-current={current || undefined}
        tabIndex={tab ? 0 : -1}
        // The selection stays in the document.
        onMouseDown={(event) => event.preventDefault()}
        onClick={onApply}
      >
        <span style={look ? lookCss(state, style.id) : undefined}>{name}</span>
        <span aria-hidden="true" className="foli-styles-kind">
          {style.type === "character" ? "a" : style.linked ? "¶a" : "¶"}
        </span>
      </button>
      <button
        type="button"
        className="foli-styles-more"
        aria-haspopup="menu"
        aria-label={t("{name}, more options", { name })}
        tabIndex={-1}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => onMenu()}
      >
        ▾
      </button>
    </li>
  );
}

/** A paragraph's own formatting by name; what has none here is "Other formatting". */
const PARAGRAPH_NAMES = new Map<string, ToolbarMessage>([
  ["justification", "Alignment"],
  ["indent", "Indentation"],
  ["spacing", "Spacing"],
  ["tabs", "Tab stops"],
  ["borders", "Borders"],
  ["shading", "Shading"],
  ["numbering", "Numbering"],
  ["outlineLevel", "Outline level"],
  ["keepNext", "Keep with next"],
  ["keepLines", "Keep lines together"],
  ["pageBreakBefore", "Page break before"],
  ["widowControl", "Widow/Orphan control"],
]);
const TEXT_NAMES = new Map<string, ToolbarMessage>([
  ["font", "Font"],
  ["fontSize", "Size"],
  ["bold", "Bold"],
  ["italic", "Italic"],
  ["underline", "Underline"],
  ["strike", "Strikethrough"],
  ["color", "Font color"],
  ["highlight", "Highlight"],
  ["smallCaps", "Small caps"],
  ["caps", "All caps"],
  ["hidden", "Hidden"],
  ["characterSpacing", "Character Spacing"],
  ["position", "Position"],
  ["lang", "Language"],
]);

/** What is direct, in words (`Bold, Size: 14 pt`), and what only some of the selection has. */
function words(
  t: Translate,
  names: ReadonlyMap<string, ToolbarMessage>,
  entries: readonly (readonly [string, string | undefined])[],
  several: readonly string[],
): string {
  const all = [...entries, ...several.map((key) => [key, t("(several)")] as const)];
  const said = all.map(([key, value]) => {
    const known = names.get(key);
    const name = known ? t(known) : t("Other formatting");
    return value ? `${name}: ${value}` : name;
  });
  return [...new Set(said)].join(", ") || t("None");
}

/** Whether a property says that there is none of it: over a style's, that is formatting too. */
const isOff = (key: string, value: unknown): boolean => {
  if (value === false) return true;
  if (!value || typeof value !== "object") return false;
  const parts = value as Record<string, unknown>;
  if (key === "numbering") return parts.id === 0;
  if (key === "borders")
    return Object.values(value).every((side) => ["none", "nil"].includes(side?.style));
  return key === "shading" && parts.pattern === "clear" && (parts.fill ?? "auto") === "auto";
};

const paragraphWords = (t: Translate, { direct, several }: AppliedFormatting["paragraph"]) =>
  words(
    t,
    PARAGRAPH_NAMES,
    Object.entries(direct).map(([key, value]) => [key, isOff(key, value) ? t("Off") : undefined]),
    several,
  );

const textWords = (t: Translate, { direct, several }: AppliedFormatting["text"]) =>
  words(
    t,
    TEXT_NAMES,
    direct.map(({ type, attrs = {} }) => {
      if (attrs.value === false || attrs.value === "none" || attrs.style === "none")
        return [type, t("Off")];
      // For complex scripts or East Asian text only: the text here shows none of it.
      const other = ["", undefined] as const;
      if (type === "font") {
        const name = attrs.ascii ?? attrs.hAnsi;
        if (name) return [type, String(name)];
        return attrs.asciiTheme || attrs.hAnsiTheme ? [type, undefined] : other;
      }
      if (type === "fontSize") return attrs.value ? [type, `${Number(attrs.value) / 2} pt`] : other;
      return attrs.value === null ? other : [type, undefined];
    }),
    several.filter((type) => type !== "characterStyle"),
  );

function Applied({
  t,
  editor,
  onClickCommand,
}: {
  t: Translate;
  editor: Editor;
  onClickCommand: (() => void) | undefined;
}) {
  const at = useEditorState(formattingAt, { editor, isEqual: sameJson });
  const styles = useEditorState(documentStyles, { editor });
  const [inside, setInside] = useState(false);
  const nameOf = (id: string) => {
    const style = styles.find((s) => s.id === id || s.linked === id);
    return style ? styleName(t, style.name) : id;
  };
  if (!at) return <p>{t("Nothing here has formatting.")}</p>;
  const isDefault = styles.some((s) => s.isDefault && s.id === at.paragraph.style);
  const row = (title: string, value: string, label: string, level: FormattingLevel) => {
    const applies =
      !(level === "paragraphStyle" && isDefault) && editor.can(clearFormattingOf(level));
    return (
      <div className={`foli-styles-level foli-styles-${level}`}>
        <dt>{title}</dt>
        <dd>{value}</dd>
        <dd>
          <button
            type="button"
            aria-label={label}
            aria-disabled={!applies || undefined}
            onFocus={() => setInside(true)}
            onBlur={() => setInside(false)}
            onMouseDown={(event) => event.preventDefault()}
            onClick={(event) => {
              if (!applies || !editor.run(named("Clear all formatting", clearFormattingOf(level))))
                return;
              // From the keyboard the focus stays, to clear the next.
              if (event.detail) onClickCommand?.();
            }}
          >
            {t("Clear")}
          </button>
        </dd>
      </div>
    );
  };
  const { paragraph, text } = at;
  return (
    <div
      className="foli-styles-applied"
      // What a Clear button here changed is said; what each move of the caret shows is not.
      aria-live={inside ? "polite" : "off"}
    >
      <h3>{t("Paragraph")}</h3>
      <dl>
        {row(
          t("Style"),
          paragraph.style ? nameOf(paragraph.style) : t("(several)"),
          t("Clear the paragraph style"),
          "paragraphStyle",
        )}
        {row(
          t("Its own formatting"),
          paragraphWords(t, paragraph),
          t("Clear the paragraph formatting"),
          "paragraph",
        )}
      </dl>
      <h3>{t("Text")}</h3>
      <dl>
        {row(
          t("Style"),
          text.style
            ? nameOf(text.style)
            : t(text.several.includes("characterStyle") ? "(several)" : "None"),
          t("Clear the character style"),
          "characterStyle",
        )}
        {row(t("Its own formatting"), textWords(t, text), t("Clear the text formatting"), "text")}
      </dl>
    </div>
  );
}
