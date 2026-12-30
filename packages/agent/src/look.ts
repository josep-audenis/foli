/**
 * The look of the whole document (55.5): its theme's colors and fonts, its style set and the
 * spacing of its paragraphs. Word tracks none of it (ADR-0024). Each through the core command the
 * UI's Design tab runs.
 */
import {
  applyStyleSet,
  DOCUMENT_SPACINGS,
  type DocumentSpacing,
  documentSpacingAt,
  documentTheme,
  isThemeChange,
  type NamedTheme,
  STYLE_SETS,
  setDocumentSpacing,
  setTheme,
  styleSetAt,
  THEMES,
  type ThemeChange,
} from "@folijs/core";
import { namedTheme } from "@folijs/core/internal";
import type { Changed, Context } from "./operations.js";
import { type Result, refuse } from "./result.js";
import { runUntracked, untrackedRefusal, withUntracked } from "./untracked.js";

/** What `setLook` changes; what is left out stays. Names as `lookNames` lists them. */
export interface LookChange {
  /** A theme of Foli's: its colors and its fonts. */
  theme?: string;
  /** The theme's colors: those of a theme, or some of the slots (accent1, dk1, hlink…), RRGGBB. */
  colors?: string | Record<string, string>;
  /** The theme's fonts: those of a theme, or the headings' and the text's. */
  fonts?: string | { heading?: string; body?: string };
  /** The look of the title, the headings and the text's styles. */
  styleSet?: string;
  /** The space of the document's plain text: a name, or points and lines. */
  spacing?: string | DocumentSpacing;
}

/** @internal The names `setLook` takes. */
export const lookNames = {
  themes: THEMES.map((theme) => theme.id),
  styleSets: STYLE_SETS.map((set) => set.id as string),
  spacings: DOCUMENT_SPACINGS.map((spacing) => spacing.id as string),
};

/** @internal The document's look, in a few lines for the model. */
export function look(context: Context): string {
  const { state } = context.editor;
  const theme = documentTheme(state);
  if (!theme) return "";
  const name = (part: "colors" | "fonts") => namedTheme(theme, [part])?.id ?? "its own";
  const spacing = documentSpacingAt(state);
  return [
    `colors: ${name("colors")} (${Object.entries(theme.colors)
      .map(([slot, color]) => `${slot} ${color}`)
      .join(", ")})`,
    // A font's name is the file's: on one line, in quotes.
    `fonts: ${name("fonts")} (headings ${JSON.stringify(theme.fonts.major.latin)}, text ${JSON.stringify(theme.fonts.minor.latin)})`,
    `styleSet: ${styleSetAt(state) ?? "none of them"}`,
    `spacing: ${spacing ? `before ${spacing.before} pt, after ${spacing.after} pt, ${+spacing.lines.toFixed(2)} lines` : "exact lines"}`,
  ].join("\n");
}

/** The theme called `id`, or why there is none. */
function called(what: "theme" | "colors" | "fonts", id: string): NamedTheme | { why: string } {
  return (
    THEMES.find((theme) => theme.id === id.toLowerCase()) ?? {
      why: `${what} is one of ${lookNames.themes.join(", ")}.`,
    }
  );
}

/** Changes the document's look; every part or none. @internal */
export function setLook(context: Context, change: LookChange): Result<Changed> {
  const { editor } = context;
  const bad = (why: string) => refuse("invalid", `${why} Nothing was changed.`);
  const theme: ThemeChange = {};
  const what: string[] = [];
  if (change.theme !== undefined) {
    const found = called("theme", String(change.theme));
    if ("why" in found) return bad(found.why);
    theme.colors = found.colors;
    theme.fonts = found.fonts;
    what.push("the theme");
  }
  if (typeof change.colors === "string") {
    const found = called("colors", change.colors);
    if ("why" in found) return bad(found.why);
    theme.colors = found.colors;
  } else if (change.colors !== undefined)
    theme.colors = { ...theme.colors, ...change.colors } as NonNullable<ThemeChange["colors"]>;
  if (typeof change.fonts === "string") {
    const found = called("fonts", change.fonts);
    if ("why" in found) return bad(found.why);
    theme.fonts = found.fonts;
  } else if (change.fonts !== undefined) {
    const { heading, body, ...rest } = change.fonts ?? {};
    if (Object.keys(rest).length) return bad("fonts is { heading, body }.");
    theme.fonts = {
      ...theme.fonts,
      ...(heading === undefined ? {} : { major: { latin: heading } }),
      ...(body === undefined ? {} : { minor: { latin: body } }),
    };
  }
  if (change.colors !== undefined) what.push("the theme's colors");
  if (change.fonts !== undefined) what.push("the theme's fonts");
  if (!isThemeChange(theme))
    return bad(
      "colors are { dk1, lt1, dk2, lt2, accent1 to accent6, hlink, folHlink } in RRGGBB; a font is its name.",
    );
  const set = STYLE_SETS.find((s) => s.id === String(change.styleSet).toLowerCase());
  if (change.styleSet !== undefined) {
    if (!set) return bad(`styleSet is one of ${lookNames.styleSets.join(", ")}.`);
    what.push("the style set");
  }
  let spacing: DocumentSpacing | undefined;
  if (change.spacing !== undefined) {
    const { spacing: given } = change;
    spacing =
      typeof given === "string"
        ? DOCUMENT_SPACINGS.find((s) => s.id === given.toLowerCase())
        : given;
    const fits = (n: unknown, least: number, most: number) =>
      typeof n === "number" && n >= least && n <= most;
    if (
      !spacing ||
      !fits(spacing.before, 0, 1584) ||
      !fits(spacing.after, 0, 1584) ||
      !fits(spacing.lines, 0.25, 132)
    )
      return bad(
        `spacing is one of ${lookNames.spacings.join(", ")}, or { before, after, lines } in points and lines.`,
      );
    what.push("the paragraph spacing");
  }
  if (!what.length) return bad("Say what to change: theme, colors, fonts, styleSet or spacing.");
  if (!context.untracked) return untrackedRefusal(what);
  // The set last but one: it brings a spacing of its own.
  const ran = [
    Object.keys(theme).length > 0 && runUntracked(context, setTheme(theme)),
    set !== undefined && runUntracked(context, applyStyleSet(set.id)),
    spacing !== undefined && runUntracked(context, setDocumentSpacing(spacing)),
  ];
  if (!ran.some(Boolean))
    return { ok: true, blocks: [], text: `Nothing changed: the document already is so.` };
  return withUntracked(
    { ok: true as const, blocks: [], text: `The document's look is now:\n${look(context)}` },
    what,
  );
}
