import type { Editor } from "@folijs/core";
import { keyName } from "@folijs/view";
import { type KeyboardEvent, useEffect, useId, useMemo, useRef, useState } from "react";
import { useActiveEditor, useEditorOrContext, useEditorState } from "./editor.js";
import { commandsOf, onToolbarChange, type ToolbarCommand } from "./FoliToolbar.js";
import { type ToolbarMessages, translator, useLang, useMessages } from "./messages.js";
import { IS_APPLE, keyText, shortcutsOf } from "./ShortcutsDialog.js";

export interface FoliCommandSearchProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** Its strings in another language, by their English text (`toolbarMessages`). */
  messages?: ToolbarMessages | undefined;
  /** Gives the document the focus back (default: the view's). */
  onClickCommand?: (() => void) | undefined;
}

/** How many it shows, and how many of the last used it keeps. */
const SHOWN = 10;
const KEPT = 5;

/** As typed without its accents and capitals. */
const plain = (text: string) => text.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();

/**
 * The commands `query` names, the best first: by the whole name, its start, a word's start, inside
 * it, or where they are ("table delete"); among equals the ones in `recent`, the last used first.
 * With nothing typed, those. @internal
 */
export function findCommands<C extends Pick<ToolbarCommand, "key" | "label" | "text" | "where">>(
  commands: readonly C[],
  query: string,
  recent: readonly string[],
): C[] {
  const used = (command: C) => {
    const at = recent.indexOf(command.key);
    return at < 0 ? recent.length : at;
  };
  const words = plain(query).split(/\s+/).filter(Boolean);
  if (!words.length)
    return commands.filter((c) => recent.includes(c.key)).sort((a, b) => used(a) - used(b));
  const typed = words.join(" ");
  const scored: { command: C; score: number; at: number }[] = [];
  commands.forEach((command, at) => {
    const names = [command.label, command.text ?? ""].map(plain);
    const starts = (word: string) =>
      names.some((name) => name.split(/[\s(/:]+/).some((part) => part.startsWith(word)));
    const place = plain(command.where.join(" "));
    const score = names.includes(typed)
      ? 0
      : names.some((name) => name.startsWith(typed))
        ? 1
        : words.every(starts)
          ? 2
          : words.every((word) => names.some((name) => name.includes(word)))
            ? 3
            : words.every((word) => names.some((n) => n.includes(word)) || place.includes(word))
              ? 4
              : null;
    if (score !== null) scored.push({ command, score, at });
  });
  return scored
    .sort((a, b) => a.score - b.score || used(a.command) - used(b.command) || a.at - b.at)
    .map(({ command }) => command);
}

/** The mounted ones' boxes: Alt+Q goes to the nearest one to the focus. */
const boxes: HTMLElement[] = [];

/** The search box beside what has the focus: another editor on the page has its own. */
function nearest(from: Element | null): HTMLElement | undefined {
  for (let node = from; node; node = node.parentElement) {
    const found = boxes.find((box) => node.contains(box));
    if (found) return found;
  }
  return boxes[0];
}

/**
 * Word's search for a command (52.1), in the title bar: type what you want to do and Enter does it.
 * It finds what the editor's toolbar has, the app's own items too, by the names shown, and does
 * what a press there would; its last answer looks for the words in the document. A combobox: Alt+Q
 * (not on Apple's keyboards, which type a letter with it), the arrow keys and Enter; Escape goes
 * back to the document. The toolbar is asked only once it opens.
 */
export function FoliCommandSearch({
  editor: given,
  messages: ownMessages,
  onClickCommand,
}: FoliCommandSearchProps) {
  const messages = useMessages(ownMessages);
  const t = useMemo(() => translator(messages), [messages]);
  const lang = useLang();
  const id = useId();
  const body = useEditorOrContext(given, "FoliCommandSearch");
  const editor = useActiveEditor(body);
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [active, setActive] = useState(0);
  const [recent, setRecent] = useState<readonly string[]>([]);
  const box = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLInputElement>(null);
  // What applies, as the document changes under it; only while it is open.
  useEditorState((state) => (open ? state : null), { editor });
  // Asked again when the toolbar comes, or what it allows changes, while this is open.
  const [asked, setAsked] = useState(0);
  useEffect(() => (open ? onToolbarChange(() => setAsked((n) => n + 1)) : undefined), [open]);
  // biome-ignore lint/correctness/useExhaustiveDependencies: named again in another language.
  const commands = useMemo(() => (open ? commandsOf(editor) : []), [open, editor, messages, asked]);
  const keys = useMemo(
    () => (open ? shortcutsOf(body, t) : new Map<string, string>()),
    [open, body, t],
  );
  const found = useMemo(
    () => findCommands(commands, query, recent).slice(0, SHOWN),
    [commands, query, recent],
  );
  const words = query.trim();
  const finds = words !== "" && body.navigation !== null;
  const count = found.length + (finds ? 1 : 0);
  const shown = open && (count > 0 || words !== "");

  useEffect(() => {
    const element = input.current;
    if (!element) return;
    boxes.push(element);
    const doc = element.ownerDocument;
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      // By its place on a layout without a Q (Cyrillic), as the document's keys.
      if (IS_APPLE || event.defaultPrevented || keyName(event) !== "Alt-q") return;
      const from = doc.activeElement;
      // Not from a dialog over the page (the backstage), nor to a bar that is not shown (Focus).
      if (from?.closest('[aria-modal="true"]') || element.closest("[hidden], [inert]")) return;
      if (nearest(from) !== element) return;
      event.preventDefault();
      element.focus();
      element.select();
    };
    doc.addEventListener("keydown", onKeyDown);
    return () => {
      boxes.splice(boxes.indexOf(element), 1);
      doc.removeEventListener("keydown", onKeyDown);
    };
  }, []);

  const close = () => {
    setOpen(false);
    setQuery("");
    setActive(0);
  };
  const toDocument = () => (onClickCommand ? onClickCommand() : body.storyView?.focus());
  const use = (index: number) => {
    const command = found[index];
    if (command) {
      if (!command.enabled()) return;
      setRecent([command.key, ...recent.filter((key) => key !== command.key)].slice(0, KEPT));
    } else if (!finds || index !== found.length) return;
    close();
    // First: what a command opens gives the focus back there, or takes it.
    toDocument();
    if (command) command.run();
    else body.navigation?.("find", words);
  };
  const onKeyDown = (event: KeyboardEvent) => {
    // 229: Safari's Enter that ends a composition comes after it.
    if (event.nativeEvent.isComposing || event.keyCode === 229) return;
    const move = { ArrowDown: 1, ArrowUp: -1 }[event.key];
    if (move !== undefined) {
      event.preventDefault();
      if (!open) setOpen(true);
      else if (count) setActive((active + move + count) % count);
    } else if (event.key === "Enter") {
      event.preventDefault();
      if (shown) use(active);
    } else if (event.key === "Escape") {
      event.preventDefault();
      close();
      toDocument();
    }
  };
  const key = IS_APPLE ? null : keyText(t, "Alt+Q");
  const option = (index: number) => `${id}-${index}`;
  return (
    // biome-ignore lint/a11y/noStaticElementInteractions: closed when the focus leaves it.
    <div
      ref={box}
      className="foli-search"
      lang={lang}
      onBlur={(event) => {
        if (!box.current?.contains(event.relatedTarget as Node | null)) close();
      }}
    >
      <input
        ref={input}
        type="text"
        role="combobox"
        className="foli-search-box"
        autoComplete="off"
        spellCheck={false}
        aria-label={t("Search for a command")}
        aria-keyshortcuts={key ? "Alt+Q" : undefined}
        aria-autocomplete="list"
        aria-expanded={shown}
        aria-controls={shown ? `${id}-list` : undefined}
        aria-activedescendant={shown && active < count ? option(active) : undefined}
        placeholder={key ? t("Search ({key})", { key }) : t("Search")}
        value={query}
        onFocus={() => setOpen(true)}
        onChange={(event) => {
          setQuery(event.target.value);
          setActive(0);
          setOpen(true);
        }}
        onKeyDown={onKeyDown}
      />
      {shown && (
        <div className="foli-search-list">
          <div id={`${id}-list`} role="listbox" aria-label={t("Commands")}>
            {found.map((command, i) => {
              const enabled = command.enabled();
              const shortcut = keys.get(command.key.slice(command.key.lastIndexOf("/") + 1));
              return (
                // biome-ignore lint/a11y/useKeyWithClickEvents: the box has the keys (aria-activedescendant).
                <div
                  key={command.key}
                  id={option(i)}
                  role="option"
                  tabIndex={-1}
                  aria-selected={i === active}
                  aria-disabled={enabled ? undefined : true}
                  aria-checked={command.on?.()}
                  className="foli-search-option"
                  onMouseDown={(event) => event.preventDefault()}
                  onClick={() => use(i)}
                >
                  <span className="foli-search-name">{command.label}</span>{" "}
                  <span className="foli-search-where">{command.where.join(" › ")}</span>{" "}
                  {enabled ? shortcut && <kbd>{shortcut}</kbd> : <em>{t("Not available now")}</em>}
                </div>
              );
            })}
            {finds && (
              // biome-ignore lint/a11y/useKeyWithClickEvents: as the commands.
              <div
                id={option(found.length)}
                role="option"
                tabIndex={-1}
                aria-selected={active === found.length}
                className="foli-search-option foli-search-find"
                onMouseDown={(event) => event.preventDefault()}
                onClick={() => use(found.length)}
              >
                {t("Find “{text}” in the document", { text: words })}
              </div>
            )}
          </div>
          {words !== "" && !found.length && (
            <p role="status" className="foli-search-none">
              {t("No command matches.")}
            </p>
          )}
        </div>
      )}
    </div>
  );
}
