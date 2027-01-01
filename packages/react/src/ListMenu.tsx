/**
 * Word's Bullets, Numbering and Multilevel List menus (Phase 51): the library and the lists the
 * document uses as tiles, each drawn as it numbers, the nine levels of the selection's list, then
 * the menu's own entries (its dialogs).
 */
import {
  BULLET_LIBRARY,
  type Command,
  documentLists,
  documentStyles,
  type Editor,
  type EditorState,
  type ListLook,
  listAt,
  MULTILEVEL_LIBRARY,
  NUMBER_LIBRARY,
  type NumberingLevelJSON,
  removeList,
  setListLevel,
  setListLook,
  setMultilevelList,
  type ThemeJSON,
} from "@folijs/core";
import {
  formatNumber,
  lookOf,
  SYMBOL_BULLETS,
  sameLevels,
  sameLook,
  selectedLists,
  themedColor,
  wordContext,
} from "@folijs/core/internal";
import {
  type CSSProperties,
  type KeyboardEvent,
  type MouseEvent,
  type ReactNode,
  useEffect,
  useState,
} from "react";
import { rightStep } from "./direction.js";
import type { ToolbarAction } from "./FoliToolbar.js";
import { useMenuInWindow } from "./menu-in-window.js";
import { type ToolbarMessage, useT } from "./messages.js";
import { styleName } from "./StyleGallery.js";

/** Which of the three menus. @internal */
export type ListMenuKind = "bullets" | "numbers" | "multilevel";

type Marks = NumberingLevelJSON["run"];

/** A symbol font's bullets are its own codes: shown as the character they draw. @internal */
export const symbolFont = (run: Marks): boolean => {
  const font = run?.find((m) => m.type === "font")?.attrs?.ascii;
  return typeof font === "string" && /^(symbol|wingdings)/i.test(font);
};

/**
 * What level `level` shows: `value` (default its start) in its own place, the levels above at
 * their start. @internal
 */
export function numberText(
  levels: readonly NumberingLevelJSON[],
  level: number,
  value?: number,
): string {
  const at = (i: number) => levels.find((l) => l.level === i);
  const own = at(level);
  const text = own?.text ?? "";
  if (own?.format === "bullet")
    return symbolFont(own.run) ? [...text].map((c) => SYMBOL_BULLETS[c] ?? c).join("") : text;
  return text.replace(/%([1-9])/g, (_, digit: string) => {
    const i = Number(digit) - 1;
    const n = i === level && value !== undefined ? value : (at(i)?.start ?? 0);
    return formatNumber(n, own?.legal ? "decimal" : at(i)?.format);
  });
}

/** A number's own formatting in the document's `theme`, for a tile or a preview. @internal */
export function numberCss(run: Marks, theme: ThemeJSON | undefined): CSSProperties {
  const attrs = (type: string) => run?.find((m) => m.type === type)?.attrs;
  const on = (type: string) => {
    const mark = run?.find((m) => m.type === type);
    return mark !== undefined && mark.attrs?.value !== false;
  };
  const font = attrs("font")?.ascii;
  const { value, themeColor, themeTint, themeShade } = attrs("color") ?? {};
  const link = { color: themeColor, tint: themeTint, shade: themeShade };
  const color = themedColor(typeof value === "string" ? value : undefined, link, theme);
  const underline = attrs("underline")?.style;
  return {
    fontFamily: typeof font === "string" && !symbolFont(run) ? `"${font}"` : undefined,
    color: color && /^[0-9a-f]{6}$/i.test(color) ? `#${color}` : undefined,
    fontWeight: on("bold") ? 700 : undefined,
    fontStyle: on("italic") ? "italic" : undefined,
    textDecoration: underline && underline !== "none" ? "underline" : undefined,
  };
}

/** The names of the library's bullets; any other is named by its character. */
const BULLET_NAMES = new Map<string, ToolbarMessage>([
  ["•", "Round bullet"],
  ["o", "Hollow round bullet"],
  ["▪", "Square bullet"],
  ["◆", "Diamond bullet"],
  ["❖", "Four diamonds bullet"],
  ["➢", "Arrow bullet"],
  ["✓", "Check mark bullet"],
]);

interface Tile {
  key: string;
  name: string;
  command: Command;
  checked: boolean;
  content: ReactNode;
}
interface Section {
  key: string;
  heading: ToolbarMessage;
  columns: number;
  tiles: Tile[];
}

const oneLevel = (look: ListLook): NumberingLevelJSON[] => [{ level: 0, start: 1, ...look }];

/** A line of a tile: its number, then the text it stands before. */
const Line = ({
  number,
  run,
  theme,
  indent = 0,
  text,
}: {
  number: string;
  run: Marks;
  theme: ThemeJSON | undefined;
  indent?: number;
  text?: string | undefined;
}) => (
  <span className="foli-list-line" style={{ paddingInlineStart: `${indent}em` }}>
    <span style={numberCss(run, theme)}>{number}</span>
    {text ? <span className="foli-list-style">{text}</span> : <span className="foli-list-rule" />}
  </span>
);

/** The most lists of the document's own a menu shows. */
const MOST = 24;
/** Those a menu shows of `all`: the selection's own, then the first in the document. */
const some = <T,>(all: readonly T[], own: (one: T) => boolean): T[] =>
  [...all.filter(own), ...all.filter((one) => !own(one))].slice(0, MOST);

/** The menu's tiles, from the state it opened on. */
function sections(kind: ListMenuKind, state: EditorState, t: ReturnType<typeof useT>): Section[] {
  const at = listAt(state);
  const theme = wordContext(state)?.envelope.theme;
  // A tile is checked when all that is selected is as it says.
  const selected = selectedLists(state);
  const looksNow = selected.map((item) => {
    const own = item && wordContext(state)?.resolver.list(item.id)?.levels;
    const now = own && own.find((l) => l.level === item.level);
    return now ? lookOf(now) : null;
  });
  const isNow = (look: ListLook) => looksNow.some((now) => sameLook(now, look));
  const oneList = at !== null && selected.every((item) => item?.id === at.id);
  const used = documentLists(state);
  const names = new Map(documentStyles(state).map((s) => [s.id, s.name]));
  const none: Tile = {
    key: "none",
    name: t("None"),
    command: removeList,
    checked: selected.every((item) => item === null),
    content: t("None"),
  };
  const looks = (key: string, all: readonly ListLook[]): Tile[] =>
    all.map((one, i) => {
      const levels = oneLevel(one);
      const lines = [1, 2, 3].map((n) => numberText(levels, 0, n));
      const bullet = one.format === "bullet";
      const known = BULLET_NAMES.get(lines[0] as string);
      return {
        key: `${key}${i}`,
        name: !bullet
          ? lines.join(" ")
          : known
            ? t(known)
            : t("Bullet {character}", { character: lines[0] as string }),
        command: setListLook(one),
        checked: looksNow.length > 0 && looksNow.every((look) => sameLook(look, one)),
        content: bullet ? (
          <span className="foli-list-bullet" style={numberCss(one.run, theme)}>
            {lines[0]}
          </span>
        ) : (
          lines.map((line) => <Line key={line} number={line} run={one.run} theme={theme} />)
        ),
      };
    });
  const lists = (key: string, all: readonly (readonly NumberingLevelJSON[])[]): Tile[] =>
    all.map((levels, i) => {
      const shown = levels.slice(0, 4);
      const styleOf = (l: NumberingLevelJSON) =>
        l.style &&
        styleName(t, names.get(l.style) ?? l.style.replace(/^Heading(\d)$/, "Heading $1"));
      return {
        key: `${key}${i}`,
        name: shown
          .map((l) => [numberText(levels, l.level), styleOf(l)].filter(Boolean).join(" "))
          .join(", "),
        command: setMultilevelList(levels),
        checked: oneList && sameLevels(at.levels, levels),
        content: shown.map((l) => (
          <Line
            key={l.level}
            number={numberText(levels, l.level)}
            run={l.run}
            theme={theme}
            indent={l.level * 0.6}
            text={styleOf(l)}
          />
        )),
      };
    });
  const own: Section[] =
    kind === "multilevel"
      ? [
          {
            key: "library",
            heading: "List library",
            columns: 3,
            tiles: [none, ...lists("list", MULTILEVEL_LIBRARY)],
          },
          {
            key: "document",
            heading: "Lists in this document",
            columns: 3,
            tiles: lists(
              "used",
              some(used.multilevel, (l) => at !== null && sameLevels(at.levels, l)),
            ),
          },
        ]
      : kind === "bullets"
        ? [
            {
              key: "library",
              heading: "Bullet library",
              columns: 4,
              tiles: [none, ...looks("bullet", BULLET_LIBRARY)],
            },
            {
              key: "document",
              heading: "Document bullets",
              columns: 4,
              tiles: looks("used", some(used.bullets, isNow)),
            },
          ]
        : [
            {
              key: "library",
              heading: "Numbering library",
              columns: 4,
              tiles: [none, ...looks("number", NUMBER_LIBRARY)],
            },
            {
              key: "document",
              heading: "Document number formats",
              columns: 4,
              tiles: looks("used", some(used.numbers, isNow)),
            },
          ];
  if (at)
    own.push({
      key: "level",
      heading: "Change list level",
      columns: 9,
      tiles: at.levels.map((l) => {
        const number = numberText(at.levels, l.level);
        return {
          key: `level${l.level}`,
          name: `${t("Level {level}", { level: l.level + 1 })}: ${number}`,
          command: setListLevel(l.level),
          checked: selected.every((item) => item?.level === l.level),
          content: <span style={numberCss(l.run, theme)}>{number || "–"}</span>,
        };
      }),
    });
  return own.filter((section) => section.tiles.length);
}

/**
 * One of the three menus (WAI-ARIA menu: a tile is a `menuitemradio`, the list the selection is
 * in checked). The arrow keys move over the tiles as they stand, Home and End to the ends; Enter,
 * Space and a click pick; Escape and Tab close it back to its button.
 * @internal
 */
export function ListMenu<A extends ToolbarAction>({
  kind,
  label,
  actions,
  editor,
  onPick,
  onClose,
}: {
  kind: ListMenuKind;
  label: string;
  /** The entries under the tiles. */
  actions: readonly A[];
  editor: Editor;
  onPick: (action: A | ToolbarAction, pointer: boolean) => void;
  onClose: (refocus: boolean) => void;
}) {
  const t = useT();
  // Once, when it opens: the tiles and the dry runs read the document.
  const [{ parts, can, enabled }] = useState(() => {
    const { state } = editor;
    const parts = sections(kind, state, t);
    const tiles = parts[0]?.tiles.slice(1) ?? [];
    return {
      parts,
      // Every list applies where one does.
      can: tiles.some((tile) => tile.command(state)),
      enabled: actions.map((action) => action.command(state)),
    };
  });
  const menu = useMenuInWindow();
  const entries = () => [...(menu.current?.querySelectorAll<HTMLElement>("button") ?? [])];
  // biome-ignore lint/correctness/useExhaustiveDependencies: focus once, on open.
  useEffect(() => {
    entries()[0]?.focus();
  }, []);
  /** The entries as rows: each section's tiles, then an action a row. */
  const rows: number[][] = [];
  let count = 0;
  for (const { tiles, columns } of parts)
    for (let i = 0; i < tiles.length; i += columns)
      rows.push(tiles.slice(i, i + columns).map(() => count++));
  for (const _ of actions) rows.push([count++]);

  const onKeyDown = (event: KeyboardEvent) => {
    const all = entries();
    const at = all.indexOf(event.target as HTMLElement);
    const right = rightStep(event.currentTarget);
    const row = rows.findIndex((r) => r.includes(at));
    const column = rows[row]?.indexOf(at) ?? 0;
    const beside = (by: number) => {
      const to = rows[(row + by + rows.length) % rows.length] as number[];
      return to[Math.min(column, to.length - 1)] as number;
    };
    const moves: Record<string, number> = {
      ArrowDown: beside(1),
      ArrowUp: beside(-1),
      ArrowRight: (at + right + count) % count,
      ArrowLeft: (at - right + count) % count,
      Home: 0,
      End: count - 1,
    };
    const next = moves[event.key];
    event.stopPropagation();
    if (next !== undefined) {
      event.preventDefault();
      all[next]?.focus();
    } else if (event.key === "Escape") {
      event.preventDefault();
      onClose(true);
    } else if (event.key === "Tab") onClose(true);
  };
  const entry = (action: ToolbarAction | A, on: boolean) => ({
    type: "button" as const,
    tabIndex: -1,
    "aria-disabled": on ? undefined : true,
    onMouseDown: (event: MouseEvent) => event.preventDefault(),
    onClick: (event: MouseEvent) => {
      if (on) onPick(action, event.detail > 0);
    },
  });
  return (
    <div
      ref={menu}
      role="menu"
      aria-label={label}
      className={`foli-menu foli-list-menu foli-list-menu-${kind}`}
      onKeyDown={onKeyDown}
      onBlur={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) onClose(false);
      }}
    >
      {parts.map((section) => (
        // biome-ignore lint/a11y/useSemanticElements: a fieldset is no part of a menu.
        <div key={section.key} role="group" aria-label={t(section.heading)}>
          <div className="foli-menu-heading" aria-hidden="true">
            {t(section.heading)}
          </div>
          <div
            role="none"
            className="foli-list-tiles"
            style={{ gridTemplateColumns: `repeat(${section.columns}, 1fr)` }}
          >
            {section.tiles.map((tile) => (
              <button
                key={tile.key}
                {...entry(
                  { key: tile.key, label: tile.name, command: tile.command },
                  // None: where there is a list to leave.
                  tile.key === "none" ? !tile.checked : can || tile.checked,
                )}
                role="menuitemradio"
                aria-checked={tile.checked}
                aria-label={tile.name}
                title={tile.name}
                className={`foli-list-tile foli-list-tile-${section.key}`}
              >
                {tile.content}
              </button>
            ))}
          </div>
        </div>
      ))}
      {actions.map((action, i) => (
        <button
          key={action.key}
          {...entry(action, enabled[i] === true)}
          role="menuitem"
          className="foli-menu-item"
        >
          {t(action.label as ToolbarMessage)}
        </button>
      ))}
    </div>
  );
}
