import type { Editor } from "@folijs/core";
import { Fragment, useEffect, useId, useRef, useState } from "react";
import { type ToolbarMessage, useT } from "./messages.js";

/**
 * A shortcut: what it does, and its keys (Windows' names, `+` in a chord, `, ` between keys
 * pressed one after the other, ` | ` between alternatives).
 */
interface Shortcut {
  readonly label: string;
  readonly keys: string;
  /** The toolbar's command it is the key of (its own key there), for the search for a command. */
  readonly command?: string;
  /** A key `wordKeymap()` gives another meaning: not listed with Word's keys. */
  readonly notWord?: boolean;
  /** Apple's keyboards type a letter with it: not theirs. */
  readonly notApple?: boolean;
}

/** Shortcuts under a heading; `word`: only with `wordKeymap()` in the editor's plugins. */
interface Section {
  readonly name: string;
  readonly word?: boolean;
  readonly items: readonly Shortcut[];
}

/**
 * Every key the editor handles, as `docs/keyboard.md` lists them (39.2; a test checks the two
 * agree), in the words a user reads.
 * @internal
 */
export const SHORTCUTS: readonly Section[] = [
  {
    name: "Format text",
    items: [
      { label: "Bold", keys: "Ctrl+B", command: "bold" },
      { label: "Italic", keys: "Ctrl+I", command: "italic" },
      { label: "Underline", keys: "Ctrl+U", command: "underline" },
      { label: "Superscript", keys: "Ctrl+Shift+=", command: "superscript" },
      { label: "Subscript", keys: "Ctrl+=", command: "subscript" },
      { label: "Clear character formatting", keys: "Ctrl+Space" },
      { label: "Grow font", keys: "Ctrl+Shift+>", command: "growFont" },
      { label: "Shrink font", keys: "Ctrl+Shift+<", command: "shrinkFont" },
      { label: "Numbered list", keys: "Ctrl+Shift+7", command: "orderedList" },
      { label: "Bulleted list", keys: "Ctrl+Shift+8", command: "bulletList", notWord: true },
      { label: "Increase list level", keys: "Tab" },
      { label: "Decrease list level", keys: "Shift+Tab" },
    ],
  },
  {
    name: "Edit",
    items: [
      { label: "Undo", keys: "Ctrl+Z", command: "undo" },
      { label: "Redo", keys: "Ctrl+Y | Ctrl+Shift+Z", command: "redo" },
      { label: "Repeat", keys: "Ctrl+Y" },
      { label: "Select all", keys: "Ctrl+A", command: "selectAll" },
      { label: "Line break", keys: "Shift+Enter" },
      { label: "Page break", keys: "Ctrl+Enter", command: "pageBreak" },
      { label: "Insert a link", keys: "Ctrl+K", command: "link" },
      { label: "Em dash", keys: "Ctrl+Alt+Num -" },
      { label: "Nonbreaking hyphen", keys: "Ctrl+Shift+_" },
      { label: "Nonbreaking space", keys: "Ctrl+Shift+Space" },
      { label: "Copyright symbol", keys: "Ctrl+Alt+C" },
      { label: "Registered symbol", keys: "Ctrl+Alt+R" },
      { label: "Trademark symbol", keys: "Ctrl+Alt+T" },
      { label: "Ellipsis", keys: "Ctrl+Alt+." },
      { label: "Paste as plain text", keys: "Ctrl+Shift+V", command: "pasteText" },
      { label: "Paste or AutoFormat options", keys: "Alt+Shift+F10" },
    ],
  },
  {
    name: "Tables",
    items: [
      { label: "Next cell", keys: "Tab" },
      { label: "Previous cell", keys: "Shift+Tab" },
      { label: "Select cells", keys: "Shift+Up | Shift+Down | Shift+Left | Shift+Right" },
      { label: "Split table", keys: "Ctrl+Shift+Enter", command: "splitTable" },
      { label: "Move the selected table", keys: "Alt+Shift+Up | Alt+Shift+Down" },
    ],
  },
  {
    name: "Go to and find",
    items: [
      { label: "Start of the document", keys: "Ctrl+Home" },
      { label: "End of the document", keys: "Ctrl+End" },
      { label: "Find", keys: "Ctrl+F", command: "find" },
      { label: "Replace", keys: "Ctrl+H", command: "replace" },
      { label: "Go to", keys: "Ctrl+G", command: "goTo" },
      { label: "Next result", keys: "F3" },
      { label: "Previous result", keys: "Shift+F3", notWord: true },
      { label: "Bookmarks", keys: "Ctrl+Shift+F5", command: "bookmark" },
      { label: "Leave the document", keys: "Esc, Tab" },
    ],
  },
  {
    name: "References and fields",
    items: [
      { label: "Insert footnote", keys: "Ctrl+Alt+F", command: "footnote" },
      { label: "Insert endnote", keys: "Ctrl+Alt+D", command: "endnote" },
      { label: "Between a note and its reference", keys: "Shift+Alt+N", command: "goToNote" },
      { label: "Update fields", keys: "F9", command: "updateSelected" },
      { label: "Show field codes", keys: "Alt+F9", command: "fieldCodes" },
      { label: "Open a content control's list", keys: "Alt+Down" },
    ],
  },
  {
    name: "Ribbon and help",
    items: [
      { label: "Search for a command", keys: "Alt+Q", notApple: true },
      { label: "Show KeyTips", keys: "Alt" },
      { label: "Collapse or pin the ribbon", keys: "Ctrl+F1" },
      { label: "Keyboard shortcuts", keys: "Ctrl+/ | Ctrl+Num /", command: "keyboardShortcuts" },
      { label: "Styles pane", keys: "Ctrl+Alt+Shift+S", command: "stylesPane" },
      { label: "Applied formatting", keys: "Shift+F1" },
    ],
  },
  {
    name: "Word's keys",
    word: true,
    items: [
      { label: "Keyboard shortcuts", keys: "F1", command: "keyboardShortcuts" },
      { label: "Change case", keys: "Shift+F3", command: "changeCase" },
      { label: "Bulleted list", keys: "Ctrl+Shift+L", command: "bulletList" },
      { label: "Copy formatting", keys: "Ctrl+Shift+C", command: "formatPainter" },
      { label: "Paste formatting", keys: "Ctrl+Shift+V" },
      { label: "Show formatting marks", keys: "Ctrl+Shift+8", command: "formattingMarks" },
      { label: "Font dialog", keys: "Ctrl+D", command: "fontSettings" },
      { label: "Repeat", keys: "F4" },
      { label: "Paste Special", keys: "Ctrl+Alt+V", command: "pasteSpecial" },
    ],
  },
];

/**
 * Keys with a name of their own, translated (Word's German says Strg, Umschalt…). Home, Left and
 * Right are messages of their own ("Home key"…): the words are the Home tab's and alignments'.
 */
const KEY_NAMES = new Map<string, string>([
  ["Ctrl", "Ctrl"],
  ["Shift", "Shift"],
  ["Alt", "Alt"],
  ["Cmd", "Cmd"],
  ["Option", "Option"],
  ["Enter", "Enter"],
  ["Return", "Return"],
  ["Space", "Space"],
  ["Tab", "Tab"],
  ["Esc", "Esc"],
  ["Home", "Home key"],
  ["End", "End"],
  ["Up", "Up"],
  ["Down", "Down"],
  ["Left", "Left arrow"],
  ["Right", "Right arrow"],
  ["Num -", "Num -"],
]);

/** @internal */
export const IS_APPLE =
  typeof navigator !== "undefined" && /Mac|iP(hone|[oa]d)/.test(navigator.platform);
/** A key's name on Apple platforms: Cmd for Ctrl, Option for Alt, Return for Enter. */
const APPLE: Readonly<Record<string, string>> = { Ctrl: "Cmd", Alt: "Option", Enter: "Return" };
/** Chords that are Ctrl on every platform (docs/keyboard.md). */
const CTRL_EVERYWHERE = new Set("Ctrl+Space Ctrl+F1".split(" "));

/** Whether `editor` has Word's keys (`wordKeymap()`): its F1 and Ctrl+Shift+L. */
const hasWordKeys = (editor: Editor) =>
  editor.state.plugins.some(
    (plugin) =>
      plugin.spec.keymap?.F1 !== undefined && plugin.spec.keymap["Mod-Shift-l"] !== undefined,
  );

const listed = (item: Shortcut, word: boolean) =>
  !(word && item.notWord) && !(IS_APPLE && item.notApple);

type T = ReturnType<typeof useT>;

/** `keys` (one of a shortcut's alternatives) with its keys' names in the locale's words. @internal */
export const keyText = (t: T, keys: string): string =>
  keys
    .split(", ")
    .map((chord) =>
      chord
        .split(/\+(?=.)/)
        .map((key) => {
          const name =
            IS_APPLE && APPLE[key] && !CTRL_EVERYWHERE.has(chord) ? (APPLE[key] as string) : key;
          const known = KEY_NAMES.get(name);
          if (!known) return name;
          // In English the key's own short name ("Home", not "Home key").
          const translated = t(known as ToolbarMessage);
          return translated === known ? name : translated;
        })
        .join("+"),
    )
    .join(", ");

/** The key of each of the toolbar's commands that has one, for `editor`'s keys. @internal */
export function shortcutsOf(editor: Editor, t: T): ReadonlyMap<string, string> {
  const word = hasWordKeys(editor);
  return new Map(
    SHORTCUTS.filter((section) => !section.word || word)
      .flatMap((section) => section.items.filter((item) => listed(item, word)))
      .flatMap(({ command, keys }) =>
        command ? [[command, keyText(t, keys.split(" | ")[0] as string)]] : [],
      ),
  );
}

/**
 * The keyboard shortcuts' help (39.2): every key the editor handles by what it does, searchable
 * by its name or its keys. Opened by Ctrl+/ (F1 with `wordKeymap()`) through `openDialog`.
 * @internal
 */
export function ShortcutsDialog({ editor, onClose }: { editor: Editor; onClose: () => void }) {
  const t = useT();
  const id = useId();
  const [query, setQuery] = useState("");
  const field = useRef<HTMLInputElement>(null);
  useEffect(() => field.current?.focus(), []);
  const words = query.trim().toLocaleLowerCase().split(/\s+/).filter(Boolean);
  const word = hasWordKeys(editor);
  const shown = SHORTCUTS.filter((section) => !section.word || word)
    .map((section) => ({
      name: t(section.name as ToolbarMessage),
      items: section.items
        .filter((item) => listed(item, word))
        .map((item) => ({
          label: t(item.label as ToolbarMessage),
          keys: item.keys.split(" | ").map((keys) => keyText(t, keys)),
        }))
        .filter((item) => {
          const text = `${item.label} ${item.keys.join(" ")}`.toLocaleLowerCase();
          return words.every((word) => text.includes(word));
        }),
    }))
    .filter((section) => section.items.length > 0);
  const count = shown.reduce((n, section) => n + section.items.length, 0);
  return (
    <div
      role="dialog"
      aria-label={t("Keyboard shortcuts")}
      className="foli-link-dialog foli-word-dialog foli-shortcuts-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose();
      }}
    >
      <label htmlFor={`${id}-search`}>{t("Search shortcuts")}</label>
      <input
        ref={field}
        id={`${id}-search`}
        type="search"
        value={query}
        aria-describedby={`${id}-count`}
        onChange={(event) => setQuery(event.target.value)}
      />
      <p id={`${id}-count`} role="status" className="foli-shortcuts-count">
        {count ? t("Shortcuts found: {count}", { count }) : t("No shortcut matches.")}
      </p>
      {/* biome-ignore lint/a11y/noNoninteractiveTabindex: it scrolls: a stop of the Tab key so the keyboard scrolls it (axe's scrollable-region-focusable). */}
      <section className="foli-shortcuts-list" tabIndex={0}>
        {shown.map((section) => (
          <Fragment key={section.name}>
            <h2>{section.name}</h2>
            <table>
              <thead>
                <tr>
                  <th scope="col">{t("Action")}</th>
                  <th scope="col">{t("Keys")}</th>
                </tr>
              </thead>
              <tbody>
                {section.items.map((item) => (
                  <tr key={`${item.label} ${item.keys.join()}`}>
                    <th scope="row">{item.label}</th>
                    <td>
                      {item.keys.map((keys, i) => (
                        <Fragment key={keys}>
                          {i > 0 && " "}
                          <kbd>{keys}</kbd>
                        </Fragment>
                      ))}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </Fragment>
        ))}
      </section>
      <div className="foli-dialog-buttons">
        <button type="button" onClick={onClose}>
          {t("Close")}
        </button>
      </div>
    </div>
  );
}
