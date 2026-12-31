/**
 * The document's theme changed (phase 55, ADR-0031): its colors and its two fonts, as one step of
 * the envelope. What takes a color or a font from the theme keeps its link and is drawn again;
 * nothing in the text changes. Word records no change of a theme, nor does Foli.
 */
import { deepEqual } from "../model/attrs.js";
import type { MarkJSON } from "../model/index.js";
import type { StyleJSON, ThemeJSON } from "../v3/document.js";
import { STANDARD_COLORS, THEME_SLOTS } from "../v3/themecolor.js";
import { attempt } from "./attempt.js";
import { closeHistory } from "./history.js";
import { isShared } from "./ids.js";
import type { Command, EditorState, Transaction } from "./state.js";
import { untracked } from "./track.js";
import {
  afterEnvelopeSteps,
  EnvelopeStep,
  storyBody,
  type WordEnvelope,
  wordContext,
} from "./word.js";

/** A color slot of a theme, by its name in the file. */
export type ThemeSlot = (typeof THEME_SLOTS)[number];
/** A theme's twelve colors, RRGGBB. */
export type ThemeColors = Record<ThemeSlot, string>;

/** One of a theme's two fonts: for Latin text, East Asian text and complex scripts. */
export interface ThemeFont {
  latin: string;
  eastAsia?: string;
  cs?: string;
}

/** A theme with a name, as a menu offers it. */
export interface NamedTheme {
  id: string;
  /** Its name in English; an app shows it in its reader's language. */
  name: string;
  colors: ThemeColors;
  fonts: { major: ThemeFont; minor: ThemeFont };
}

const theme = (
  name: string,
  [major, minor]: readonly [string, string],
  colors: string,
): NamedTheme => ({
  id: name.toLowerCase(),
  name,
  colors: Object.fromEntries(
    colors.split(" ").map((color, i) => [THEME_SLOTS[i], color]),
  ) as ThemeColors,
  fonts: { major: { latin: major }, minor: { latin: minor } },
});

/**
 * Foli's own themes. Text, links and followed links are readable (4.5:1) on both backgrounds, and
 * every accent stands out from white (3:1). Their fonts are those Foli has a free stand-in for, so a document
 * breaks its lines alike where they are not installed.
 */
export const THEMES: readonly NamedTheme[] = [
  // dk1 lt1 dk2 lt2, six accents, link, followed link.
  theme(
    "Harbor",
    ["Georgia", "Calibri"],
    "000000 FFFFFF 16324F EAF1F6 1F6E9C D2602A 2E8B6F A97C1F 6B5CA5 5F7486 1A5F8A 6A4C8C",
  ),
  theme(
    "Orchard",
    ["Cambria", "Arial"],
    "000000 FFFFFF 2F3B1F F1F4E8 4F7A28 B8442F A87610 2F7F79 7A4E7E 7C6A4F 2B6A3C 7A4B6B",
  ),
  theme(
    "Clay",
    ["Georgia", "Aptos"],
    "000000 FFFFFF 4A2A1E F7EFE9 A8502E 3F6F79 8B7A2E 7B4B6A 5E7D4A 8A6A55 8A3F1F 6B4A73",
  ),
  theme(
    "Plum",
    ["Calibri", "Georgia"],
    "000000 FFFFFF 3A1F45 F4EEF6 7A3E8E C2476B 3F73A8 2F8577 B87414 75697C 6B2F86 8A3A55",
  ),
  theme(
    "Granite",
    ["Arial", "Cambria"],
    "000000 FFFFFF 2B3440 EEF0F3 4A5D73 8C5A3C 4F7A6A 7A5C86 9A7A2A 6E7681 2F5C86 6F4F78",
  ),
  theme(
    "Fjord",
    ["Aptos Display", "Georgia"],
    "000000 FFFFFF 0F3D3E E8F3F2 12726F C4572E 3D6CB0 8A7A1C A0427A 5C7A77 0B6462 6C4A8A",
  ),
  theme(
    "Ember",
    ["Times New Roman", "Calibri"],
    "000000 FFFFFF 4A1616 F9EEEC B3322B B86A18 5B6B7A 2F7D6B 7C4A8C 8F6B52 9A2A24 70467C",
  ),
  theme(
    "Ink",
    ["Courier New", "Calibri"],
    "000000 FFFFFF 333333 F0F0F0 2B2B2B 555555 6E6E6E 858585 404040 777777 1F4E79 5A3F73",
  ),
];

/**
 * Whether `theme` has the colors, the fonts or both of `named`, which says nothing of the scripts it
 * names no font for: a document keeps its own for those.
 */
export function isTheme(
  theme: ThemeJSON,
  named: Pick<NamedTheme, "colors" | "fonts">,
  what: readonly ("colors" | "fonts")[] = ["colors", "fonts"],
): boolean {
  const font = (a: ThemeFont, b: ThemeFont) =>
    a.latin === b.latin && (!b.eastAsia || a.eastAsia === b.eastAsia) && (!b.cs || a.cs === b.cs);
  return what.every((key) =>
    key === "colors"
      ? THEME_SLOTS.every(
          (slot) => named.colors[slot].toUpperCase() === theme.colors[slot]?.toUpperCase(),
        )
      : font(theme.fonts.major, named.fonts.major) && font(theme.fonts.minor, named.fonts.minor),
  );
}

/** The one of `THEMES` that `theme` is (`isTheme`); undefined for a file's own, or the reader's. */
export const namedTheme = (theme: ThemeJSON, what?: readonly ("colors" | "fonts")[]) =>
  THEMES.find((named) => isTheme(theme, named, what));

/** What to change of a theme; what is left out stays as it is. */
export interface ThemeChange {
  /** Colors by slot, RRGGBB. */
  colors?: Partial<ThemeColors>;
  /** The headings' font (`major`) and the text's (`minor`). An empty East Asian or complex-script font takes it away. */
  fonts?: { major?: Partial<ThemeFont>; minor?: Partial<ThemeFont> };
}

/** A font's name that a file and a style sheet can hold. */
const isFontName = (name: unknown): name is string =>
  typeof name === "string" && name.length <= 100 && !/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(name);

/** Whether `change`, from anywhere, is one that `setTheme` can make: known slots, colors, fonts. */
export function isThemeChange(change: ThemeChange): boolean {
  const colors = Object.entries(change.colors ?? {});
  const fonts = Object.entries(change.fonts ?? {});
  return (
    colors.every(
      ([slot, color]) =>
        (THEME_SLOTS as readonly string[]).includes(slot) &&
        (color === undefined || (typeof color === "string" && /^[0-9A-Fa-f]{6}$/.test(color))),
    ) &&
    fonts.every(
      ([which, font]) =>
        (which === "major" || which === "minor") &&
        Object.entries(font ?? {}).every(
          ([script, name]) =>
            ["latin", "eastAsia", "cs"].includes(script) &&
            (name === undefined || (isFontName(name) && (script !== "latin" || !!name.trim()))),
        ),
    )
  );
}

const fontOf = (marks: readonly MarkJSON[] | undefined) => marks?.find((m) => m.type === "font");

/** @internal The font mark that takes the theme's headings' (`major`) or text's font for every script. */
export const themeFontMark = (which: "major" | "minor"): MarkJSON => ({
  type: "font",
  attrs: {
    asciiTheme: `${which}HAnsi`,
    eastAsiaTheme: `${which}EastAsia`,
    hAnsiTheme: `${which}HAnsi`,
    csTheme: `${which}Bidi`,
  },
});

/**
 * What a document without a theme shows: the standard colors, links in the color their style has,
 * and its own font for both fonts.
 */
export function ownTheme({
  defaults,
  styles,
}: Pick<WordEnvelope, "defaults" | "styles">): ThemeJSON {
  const { ascii, eastAsia, cs } = (fontOf(defaults.run)?.attrs ?? {}) as Record<string, string>;
  const font: ThemeFont = {
    // Word's, for a file that names none.
    latin: ascii || "Times New Roman",
    ...(eastAsia ? { eastAsia } : {}),
    ...(cs && cs !== ascii ? { cs } : {}),
  };
  const link = styles
    .flatMap((style) => style.run ?? [])
    .find((m) => m.type === "color" && m.attrs?.themeColor === "hyperlink")?.attrs?.value;
  return {
    fonts: { major: font, minor: { ...font } },
    colors: {
      ...STANDARD_COLORS,
      ...(typeof link === "string" && /^[0-9A-Fa-f]{6}$/.test(link) ? { hlink: link } : {}),
    },
  };
}

/** The document's theme; for one without, the standard colors and the document's own font. */
export function documentTheme(state: EditorState): ThemeJSON | null {
  const envelope = wordContext(state)?.envelope;
  if (!envelope) return null;
  const theme = envelope.theme ?? ownTheme(envelope);
  // A file may leave a slot out: it draws the standard one.
  return { fonts: theme.fonts, colors: { ...STANDARD_COLORS, ...theme.colors } };
}

const HEADING = /^(heading [1-9]|title)$/i;

/**
 * `envelope` with a theme: one without gets the theme it looks like, and takes its fonts from it
 * from then on, the text by its defaults and headings by their styles, so that a theme chosen
 * later shows. It looks as before. One with a theme is as it was.
 * @internal
 */
export function onTheme(envelope: WordEnvelope): WordEnvelope {
  if (envelope.theme) return envelope;
  const run = envelope.defaults.run ?? [];
  const own = fontOf(run);
  // The names stay beside the links, for a script the theme has no font for.
  const minor = {
    type: "font",
    attrs: { ...own?.attrs, ...themeFontMark("minor").attrs },
  } satisfies MarkJSON;
  const linked = (style: StyleJSON): StyleJSON =>
    style.type === "paragraph" && HEADING.test(style.name ?? "") && !fontOf(style.run)
      ? { ...style, run: [themeFontMark("major"), ...(style.run ?? [])] }
      : style;
  return {
    ...envelope,
    theme: ownTheme(envelope),
    defaults: {
      ...envelope.defaults,
      run: own ? run.map((m) => (m === own ? minor : m)) : [minor, ...run],
    },
    styles: envelope.styles.map(linked),
  };
}

function changed(theme: ThemeJSON, { colors, fonts }: ThemeChange): ThemeJSON {
  const font = (was: ThemeFont, change: Partial<ThemeFont> = {}): ThemeFont => {
    const next = { ...was };
    for (const script of ["latin", "eastAsia", "cs"] as const) {
      const name = change[script]?.trim();
      if (name) next[script] = name;
      else if (name === "" && script !== "latin") delete next[script];
    }
    return next;
  };
  const next = { ...theme.colors };
  for (const [slot, color] of Object.entries(colors ?? {}))
    if (color && color.toUpperCase() !== next[slot]?.toUpperCase())
      next[slot] = color.toUpperCase();
  return {
    fonts: {
      major: font(theme.fonts.major, fonts?.major),
      minor: font(theme.fonts.minor, fonts?.minor),
    },
    colors: next,
  };
}

/**
 * Makes `tr` give the document `envelope`'s theme, defaults and styles as one choice: over what
 * someone else chooses at the same moment, the later one holds whole. `styles`: the ids of those
 * the choice sets, the same as before or not.
 * @internal
 */
export function stepChoice(
  state: EditorState,
  tr: Transaction,
  envelope: WordEnvelope,
  { theme, defaults, styles = [] }: { theme?: boolean; defaults?: boolean; styles?: string[] },
): void {
  const from = wordContext(state)?.envelope;
  if (!from) return;
  const now = afterEnvelopeSteps(from, tr.steps);
  const shared = isShared(state);
  const of = {};
  const step = (
    key: "theme" | "defaults" | "styles",
    before: unknown,
    after: unknown,
    whole: boolean,
    path: string[] = [],
  ) => {
    // What the choice leaves as it is, it sets too: someone else may be changing it.
    if ((whole && shared) || !deepEqual(before, after))
      tr.step(new EnvelopeStep(key, before, after, path, undefined, { whole, undone: false, of }));
  };
  step("theme", now.theme, envelope.theme, !!theme);
  step("defaults", now.defaults, envelope.defaults, !!defaults);
  const chosen = new Set(styles);
  const was = new Map(now.styles.map((s) => [s.id, s]));
  const seen = new Set<string>();
  for (const style of envelope.styles) {
    if (seen.has(style.id)) continue;
    seen.add(style.id);
    step("styles", was.get(style.id), style, chosen.has(style.id), [style.id]);
  }
}

/**
 * Changes the document's theme: its colors, its fonts, or both (one of `THEMES`: a whole theme).
 * One undo step, not tracked. What takes its color or font from the theme follows; what was given
 * a color or a font of its own keeps it. A document without a theme gets one, and its text and
 * headings take their fonts from it. Refused when `change` is not a theme's (`isThemeChange`) or
 * changes nothing.
 */
export function setTheme(change: ThemeChange): Command {
  const command: Command = (state, dispatch) => {
    const body = storyBody(state);
    if (body) return dispatch ? body.run(command) : body.can(command);
    const envelope = wordContext(state)?.envelope;
    if (!envelope || !isThemeChange(change)) return false;
    const based = onTheme(envelope);
    const theme = changed(based.theme as ThemeJSON, change);
    // Colors as a file without a theme shows them are none chosen.
    if (deepEqual(theme, based.theme)) return false;
    const whole = !!change.colors && !!change.fonts;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(untracked, true).setMeta(closeHistory, true);
      stepChoice(state, tr, { ...based, theme }, { theme: whole });
    });
  };
  return command;
}
