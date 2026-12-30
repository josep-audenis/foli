/** Word's color grid: the shades under each theme color, and what is given one of them. */
import type { ThemeColorJSON } from "@folijs/core";
import { themeAttrs, themeFill, tinted } from "@folijs/core/internal";
import type { ToolbarMessage } from "./messages.js";

/** `#rrggbb` as hue (0–1), saturation (0–1), luminance (0–1). */
function hsl(hex: string): [number, number, number] {
  const [r, g, b] = [1, 3, 5].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255) as [
    number,
    number,
    number,
  ];
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h =
    max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}

/**
 * `color` made lighter (`percent` above 0) or darker (below 0), as Word's theme shades: the
 * luminance moved that far towards white or black.
 * @internal
 */
export function shade(color: string, percent: number): string {
  const { tint, shade } = shadeLink(percent);
  return `#${tinted(color.slice(1), tint, shade).toLowerCase()}`;
}

/** The tint or shade `percent` is, as a color's link to the theme has it (80% lighter: `33`). @internal */
export function shadeLink(percent: number): { tint?: string; shade?: string } {
  const byte = Math.round((255 * (100 - Math.abs(percent))) / 100)
    .toString(16)
    .toUpperCase()
    .padStart(2, "0");
  return percent > 0 ? { tint: byte } : { shade: byte };
}

/** Whether two colors (`#rrggbb`) are one but for a level of rounding. @internal */
export const sameColor = (a: string | null, b: string | null): boolean =>
  a === b ||
  (!!a &&
    !!b &&
    [1, 3, 5].every(
      (i) =>
        Math.abs(Number.parseInt(a.slice(i, i + 2), 16) - Number.parseInt(b.slice(i, i + 2), 16)) <=
        1,
    ));

/** A color a dialog lists: `#rrggbb`, and its link when it is one of the theme's. @internal */
export interface DialogColor {
  name: ToolbarMessage;
  color: string;
  theme?: ThemeColorJSON | undefined;
}

/** The link to the theme of the color `value` (`#rrggbb`) of `colors`. @internal */
export const linkOf = (colors: readonly DialogColor[], value: string | null) =>
  colors.find((c) => c.color === value)?.theme;

const rgb = (value: string) => (value === "auto" ? "auto" : value.slice(1).toUpperCase());
type Link = Record<string, unknown>;
/** The entries of `was` named `keys`. */
const kept = (was: object, keys: readonly string[]) =>
  Object.fromEntries(keys.flatMap((key) => (key in was ? [[key, (was as Link)[key]]] : [])));

/**
 * A line's color as a border has it: `value` (`#rrggbb` or "auto") with its link when it is the
 * theme's; the color and link of `was` when `value` is the one shown for it (`shown`).
 * @internal
 */
export const lineColor = (
  colors: readonly DialogColor[],
  value: string,
  shown: string,
  was: object | null | undefined,
): { color: string } => {
  if (was && value === shown)
    return {
      color: rgb(value),
      ...kept(was, ["color", "themeColor", "themeTint", "themeShade"]),
    };
  const link = linkOf(colors, value);
  return { color: rgb(value), ...(link ? themeAttrs(link) : {}) };
};

/** The same of a shading's fill. @internal */
export const fillColor = (
  colors: readonly DialogColor[],
  value: string,
  shown: string,
  was: object | null | undefined,
): { fill: string } => {
  if (was && value === shown)
    return {
      fill: rgb(value),
      ...kept(was, ["fill", "themeFill", "themeFillTint", "themeFillShade"]),
    };
  const link = linkOf(colors, value);
  return { fill: rgb(value), ...(link ? themeFill(link) : {}) };
};

/** The five shades Word lists under `color`, top to bottom (by how light it is). @internal */
export function shadesOf(color: string): readonly number[] {
  const l = hsl(color)[2];
  if (l === 0) return [50, 35, 25, 15, 5];
  if (l === 1) return [-5, -15, -25, -35, -50];
  if (l < 0.2) return [90, 75, 50, 25, 10];
  if (l > 0.8) return [-10, -25, -50, -75, -90];
  return [80, 60, 40, -25, -50];
}
