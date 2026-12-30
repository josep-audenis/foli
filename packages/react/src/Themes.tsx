/**
 * Design ▸ Document Formatting (Phase 55): the menus of themes, style sets, theme colors, theme
 * fonts and paragraph spacing, whose entries the pages show while the pointer or the keys rest on
 * one, and the dialogs of colors and fonts of one's own.
 */

import {
  applyStyleSet,
  type Command,
  DOCUMENT_SPACINGS,
  documentSpacingAt,
  documentTheme,
  type Editor,
  type EditorState,
  isThemeChange,
  type NamedTheme,
  named,
  STYLE_SETS,
  type StyleSetId,
  setDocumentSpacing,
  setTheme,
  styleSetAt,
  THEMES,
  type ThemeColors,
  type ThemeSlot,
} from "@folijs/core";
import { isTheme, wordContext } from "@folijs/core/internal";
import {
  type CSSProperties,
  type FormEvent,
  type ReactNode,
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
} from "react";
import type { Action } from "./FoliToolbar.js";
import { type ToolbarMessage, useT } from "./messages.js";
import { lookCss } from "./StyleGallery.js";

/** How long the pointer or the focus rests on an entry before the pages show it. */
const REST = 120;

/**
 * Shows a command's result on the pages of `editor` (the body's) for as long as its menu or dialog
 * is there, once it was asked for `REST` ms; null ends it. The document does not change.
 * @internal
 */
export function usePreview(editor: Editor): (command: Command | null) => void {
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  const end = () => {
    clearTimeout(timer.current);
    editor.storyView?.preview?.(null);
  };
  // biome-ignore lint/correctness/useExhaustiveDependencies: `end` reads only the editor.
  useEffect(() => end, [editor]);
  return (command) => {
    if (!command) return end();
    clearTimeout(timer.current);
    timer.current = setTimeout(() => editor.storyView?.preview?.(command), REST);
  };
}

/** A font's name as CSS takes it: always a string, whatever the file calls it. */
const family = (name: string) => `${JSON.stringify(name)}, sans-serif`;

const SWATCHES: readonly ThemeSlot[] = [
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
];
function Swatches({ colors }: { colors: ThemeColors }) {
  return (
    <span className="foli-theme-swatches" aria-hidden="true">
      {SWATCHES.map((slot) => (
        <span key={slot} style={{ background: `#${colors[slot]}` }} />
      ))}
    </span>
  );
}
function Fonts({ fonts }: { fonts: NamedTheme["fonts"] }) {
  return (
    <span className="foli-theme-fonts">
      <span style={{ fontFamily: family(fonts.major.latin) }}>{fonts.major.latin}</span>
      <span style={{ fontFamily: family(fonts.minor.latin) }}>{fonts.minor.latin}</span>
    </span>
  );
}

type Kind = "themes" | "themeColors" | "themeFonts";
const PARTS: Readonly<Record<Kind, readonly ("colors" | "fonts")[]>> = {
  themes: ["colors", "fonts"],
  themeColors: ["colors"],
  themeFonts: ["fonts"],
};
/** The last entries: colors and fonts of one's own. */
const CUSTOM: Readonly<Partial<Record<Kind, Action>>> = {
  themeColors: {
    key: "customizeColors",
    label: "Customize Colors…",
    command: (state) => documentTheme(state) !== null,
    dialog: "themeColors",
  },
  themeFonts: {
    key: "customizeFonts",
    label: "Customize Fonts…",
    command: (state) => documentTheme(state) !== null,
    dialog: "themeFonts",
  },
};

/** An entry already chosen can be picked again: nothing changes. */
const choice = (
  checked: (state: EditorState) => boolean,
  command: Command,
): Pick<Action, "checked" | "command" | "previews"> => ({
  checked,
  command: (state, dispatch) => checked(state) || command(state, dispatch),
  previews: true,
});

/**
 * The entries of Themes, Colors or Fonts: the app's `own` first, by their names as they are, then
 * Foli's.
 * @internal
 */
export const themeActions = (kind: Kind, own: readonly NamedTheme[] = []): readonly Action[] => {
  const parts = PARTS[kind];
  const entry = (theme: NamedTheme, key: string, verbatim: boolean): Action => ({
    key,
    label: theme.name,
    verbatim,
    sample: () => (
      <>
        {parts.includes("colors") && <Swatches colors={theme.colors} />}
        {parts.includes("fonts") && <Fonts fonts={theme.fonts} />}
      </>
    ),
    ...choice(
      (state) => {
        const now = documentTheme(state);
        return !!now && isTheme(now, theme, parts);
      },
      setTheme(Object.fromEntries(parts.map((part) => [part, theme[part]]))),
    ),
  });
  const custom = CUSTOM[kind];
  return [
    ...own.map((theme, i) => entry(theme, `${kind}-own-${i}`, true)),
    ...THEMES.map((theme) => entry(theme, `${kind}-${theme.id}`, false)),
    ...(custom ? [custom] : []),
  ];
};

/** The names of what `StyleSetSample` shows, by the styles' names in a file. */
const SAMPLED: readonly (readonly [style: string, shown: ToolbarMessage])[] = [
  ["title", "Title"],
  ["heading 1", "Heading 1"],
  ["normal", "Normal"],
];
/** A style set as it would make this document: its title, a heading and its text. */
function StyleSetSample({ id, state }: { id: StyleSetId; state: EditorState }) {
  const t = useT();
  const envelope = wordContext(state)?.envelope;
  // biome-ignore lint/correctness/useExhaustiveDependencies: what a set makes depends on the envelope only.
  const lines = useMemo(() => {
    let next = state;
    applyStyleSet(id)(state, (tr) => {
      next = state.apply(tr);
    });
    const context = wordContext(next);
    return SAMPLED.map(([name, shown]) => {
      const style = context?.envelope.styles.find(
        (s) => s.type === "paragraph" && s.name?.toLowerCase() === name,
      )?.id;
      const look = style ? context?.resolver.paragraph({ style }) : undefined;
      const line = look?.paragraph.borders?.bottom;
      const fill = look?.paragraph.shading?.fill;
      const css: CSSProperties = {
        ...(style ? lookCss(next, style) : {}),
        ...(fill && fill !== "auto" ? { background: `#${fill}` } : {}),
        ...(line && line.style !== "none" && line.style !== "nil"
          ? {
              borderBottom: `1px solid ${line.color && line.color !== "auto" ? `#${line.color}` : "currentColor"}`,
            }
          : {}),
      };
      return { shown, css };
    });
  }, [id, envelope]);
  return (
    <span className="foli-style-set-sample" aria-hidden="true">
      {lines.map(({ shown, css }) => (
        <span key={shown} style={css}>
          {t(shown)}
        </span>
      ))}
    </span>
  );
}

/** Design ▸ Style Set. @internal */
export const STYLE_SET_ACTIONS: readonly Action[] = STYLE_SETS.map(({ id, name }) => ({
  key: `styleSet-${id}`,
  label: name,
  sample: (state) => <StyleSetSample id={id} state={state} />,
  ...choice((state) => styleSetAt(state) === id, applyStyleSet(id)),
}));

function SpacingSample({ before, after, lines }: { before: number; after: number; lines: number }) {
  const t = useT();
  return (
    <span className="foli-spacing-sample">
      {t("Before {before} pt, after {after} pt, line {lines}", { before, after, lines })}
    </span>
  );
}
/** Design ▸ Paragraph Spacing. @internal */
export const SPACING_ACTIONS: readonly Action[] = DOCUMENT_SPACINGS.map(
  ({ id, name, before, after, lines }) => ({
    key: `spacing-${id}`,
    label: name,
    sample: () => <SpacingSample before={before} after={after} lines={lines} />,
    ...choice((state) => {
      const now = documentSpacingAt(state);
      return !!now && now.before === before && now.after === after && now.lines === lines;
    }, setDocumentSpacing({ before, after, lines })),
  }),
);

const SLOT_NAMES = [
  ["dk1", "Text, dark 1"],
  ["lt1", "Background, light 1"],
  ["dk2", "Text, dark 2"],
  ["lt2", "Background, light 2"],
  ["accent1", "Accent 1"],
  ["accent2", "Accent 2"],
  ["accent3", "Accent 3"],
  ["accent4", "Accent 4"],
  ["accent5", "Accent 5"],
  ["accent6", "Accent 6"],
  ["hlink", "Hyperlink"],
  ["folHlink", "Followed hyperlink"],
] as const satisfies readonly (readonly [ThemeSlot, ToolbarMessage])[];
/** What is read on what: each pair needs 4.5:1. */
const READ: readonly (readonly [ThemeSlot, ThemeSlot])[] = [
  ["dk1", "lt1"],
  ["dk2", "lt1"],
  ["dk1", "lt2"],
  ["hlink", "lt1"],
  ["folHlink", "lt1"],
];
/** The contrast of two colors (WCAG's), RRGGBB. */
function contrast(a: string, b: string): number {
  const light = (color: string) => {
    const [r, g, b] = [0, 2, 4].map((i) => {
      const c = Number.parseInt(color.slice(i, i + 2), 16) / 255;
      return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
    }) as [number, number, number];
    return 0.2126 * r + 0.7152 * g + 0.0722 * b + 0.05;
  };
  const [x, y] = [light(a), light(b)];
  return Math.max(x, y) / Math.min(x, y);
}

const FONT_NAMES = [
  ["major", "Heading font"],
  ["minor", "Body font"],
] as const satisfies readonly (readonly [keyof NamedTheme["fonts"], ToolbarMessage])[];

function ThemeDialog({
  label,
  name,
  onSubmit,
  onClose,
  children,
}: {
  label: string;
  name: string;
  onSubmit: () => void;
  onClose: (applied: boolean) => void;
  children: ReactNode;
}) {
  const t = useT();
  return (
    <div
      role="dialog"
      aria-label={label}
      className={`foli-link-dialog foli-word-dialog foli-${name}-dialog`}
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form
        onSubmit={(event: FormEvent) => {
          event.preventDefault();
          onSubmit();
        }}
        noValidate
      >
        {children}
        <div className="foli-dialog-buttons">
          <button type="submit">{t("OK")}</button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
      </form>
    </div>
  );
}

interface ThemeDialogProps {
  editor: Editor;
  /** The body's editor, whose pages show what is chosen. */
  body: Editor;
  /** `applied`: the document changed. */
  onClose: (applied: boolean) => void;
}

/**
 * Colors ▸ Customize Colors…: the theme's twelve colors, the pages showing them as they change. OK
 * sets the ones changed here, in one undo step.
 * @internal
 */
export function ThemeColorsDialog({ editor, body, onClose }: ThemeDialogProps) {
  const t = useT();
  const id = useId();
  const [initial] = useState(() => (documentTheme(editor.state)?.colors ?? {}) as ThemeColors);
  // Only what is changed here: someone else may change the others while this is open.
  const [changed, setChanged] = useState<Partial<ThemeColors>>({});
  const now = { ...initial, ...changed };
  const first = useRef<HTMLInputElement>(null);
  useEffect(() => first.current?.focus(), []);
  const preview = usePreview(body);
  const hard = READ.some(([text, page]) => contrast(now[text], now[page]) < 4.5);
  return (
    <ThemeDialog
      label={t("Theme Colors")}
      name="theme-colors"
      onSubmit={() =>
        onClose(editor.run(named("Theme Colors", setTheme({ colors: changed }), { repeat: false })))
      }
      onClose={onClose}
    >
      <div className="foli-theme-fields">
        {SLOT_NAMES.map(([slot, name], i) => (
          <div key={slot} className="foli-setup-field">
            <label htmlFor={`${id}-${slot}`}>{t(name)}</label>
            <input
              ref={i ? undefined : first}
              id={`${id}-${slot}`}
              type="color"
              value={`#${now[slot].toLowerCase()}`}
              onChange={(event) => {
                const next = { ...changed, [slot]: event.target.value.slice(1).toUpperCase() };
                setChanged(next);
                preview(setTheme({ colors: next }));
              }}
            />
          </div>
        ))}
      </div>
      <p role="status" className="foli-theme-note">
        {hard ? t("Some text would be hard to read on its background in these colors.") : ""}
      </p>
    </ThemeDialog>
  );
}

/**
 * Fonts ▸ Customize Fonts…: the headings' and the text's font, the pages showing them. OK sets what
 * changed, in one undo step.
 * @internal
 */
export function ThemeFontsDialog({
  editor,
  body,
  fonts,
  onClose,
}: ThemeDialogProps & { fonts: readonly string[] }) {
  const t = useT();
  const id = useId();
  const [initial] = useState(() => {
    const now = documentTheme(editor.state)?.fonts;
    return { major: now?.major.latin ?? "", minor: now?.minor.latin ?? "" };
  });
  const [names, setNames] = useState(initial);
  const [error, setError] = useState<"major" | "minor" | null>(null);
  const boxes = { major: useRef<HTMLInputElement>(null), minor: useRef<HTMLInputElement>(null) };
  // biome-ignore lint/correctness/useExhaustiveDependencies: focus once, on open.
  useEffect(() => boxes.major.current?.focus(), []);
  const preview = usePreview(body);
  /** What changed here; null while a name is one no file can hold. */
  const change = (names: { major: string; minor: string }) => ({
    fonts: Object.fromEntries(
      (["major", "minor"] as const)
        .filter((which) => names[which].trim() !== initial[which])
        .map((which) => [which, { latin: names[which] }]),
    ),
  });
  const fields = FONT_NAMES.map(([which, label]) => (
    <div key={which} className="foli-setup-field">
      <label htmlFor={`${id}-${which}`}>{t(label)}</label>
      <input
        ref={boxes[which]}
        id={`${id}-${which}`}
        type="text"
        list={`${id}-fonts`}
        value={names[which]}
        aria-invalid={error === which || undefined}
        aria-describedby={error === which ? `${id}-error` : undefined}
        onChange={(event) => {
          const next = { ...names, [which]: event.target.value };
          setNames(next);
          setError(null);
          preview(isThemeChange(change(next)) ? setTheme(change(next)) : null);
        }}
      />
    </div>
  ));
  return (
    <ThemeDialog
      label={t("Theme Fonts")}
      name="theme-fonts"
      onSubmit={() => {
        const wrong = (["major", "minor"] as const).find(
          (which) => !isThemeChange({ fonts: { [which]: change(names).fonts[which] } }),
        );
        if (wrong) {
          setError(wrong);
          boxes[wrong].current?.focus();
          return;
        }
        onClose(editor.run(named("Theme Fonts", setTheme(change(names)), { repeat: false })));
      }}
      onClose={onClose}
    >
      <div className="foli-theme-fields">{fields}</div>
      <datalist id={`${id}-fonts`}>
        {fonts.map((name) => (
          <option key={name} value={name} />
        ))}
      </datalist>
      <p className="foli-theme-font-sample" aria-hidden="true">
        <span style={{ fontFamily: family(names.major) }}>{t("Heading")}</span>
        <span style={{ fontFamily: family(names.minor) }}>{t("Body text")}</span>
      </p>
      {error && (
        <p id={`${id}-error`} className="foli-link-error" role="alert">
          {t("Check this value: {field}.", {
            field: t(FONT_NAMES[error === "major" ? 0 : 1][1]),
          })}
        </p>
      )}
    </ThemeDialog>
  );
}
