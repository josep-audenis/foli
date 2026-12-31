/**
 * The colors a document takes from its theme (phase 55, ADR-0031): a theme color's name with
 * Word's tint or shade (`w:themeColor`, `w:themeTint`…), or DrawingML's name with its changes in
 * the file's order (`a:schemeClr`). The one place these are computed: drawing, the readers and
 * writers and the toolbar's palettes use it. Checked against what Word 16 drew
 * (`themecolor.test.ts`).
 */
import type { ThemeJSON } from "./document.js";

/** The theme's color slots, in the file's order. */
export const THEME_SLOTS = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;

/** What Word takes for a file without a theme part: Office's colors (2023). */
export const STANDARD_COLORS: Readonly<Record<string, string>> = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "0E2841",
  lt2: "E8E8E8",
  accent1: "156082",
  accent2: "E97132",
  accent3: "196B24",
  accent4: "0F9ED5",
  accent5: "A02B93",
  accent6: "4EA72E",
  hlink: "467886",
  folHlink: "96607D",
};

/** Other names of the slots: `w:themeColor`'s and `a:schemeClr`'s. */
const NAMES: Readonly<Record<string, string>> = {
  text1: "dk1",
  background1: "lt1",
  text2: "dk2",
  background2: "lt2",
  dark1: "dk1",
  light1: "lt1",
  dark2: "dk2",
  light2: "lt2",
  hyperlink: "hlink",
  followedHyperlink: "folHlink",
  tx1: "dk1",
  bg1: "lt1",
  tx2: "dk2",
  bg2: "lt2",
};

/** The slot a theme color's name means ("text1" is `dk1`); null for a name that is none. */
export function themeSlot(name: string): string | null {
  const slot = Object.hasOwn(NAMES, name) ? (NAMES[name] as string) : name;
  return Object.hasOwn(STANDARD_COLORS, slot) ? slot : null;
}

/** DrawingML's changes of a color that a link may hold. */
export const COLOR_CHANGES = [
  "tint",
  "shade",
  "lumMod",
  "lumOff",
  "satMod",
  "satOff",
  "hueMod",
  "hueOff",
  "alpha",
] as const;

/** The names a drawing's color may take a slot by (`a:schemeClr`). */
export const LINK_NAMES: readonly string[] = [...THEME_SLOTS, "tx1", "bg1", "tx2", "bg2"];

/** One change of a color, as DrawingML has it: 1000ths of a percent (`hueOff`: 60000ths of a degree). */
export interface ColorChangeJSON {
  type: (typeof COLOR_CHANGES)[number];
  value: number;
}

/** A color taken from the theme in a drawing: the slot's name and its changes, in order. */
export interface ColorLinkJSON {
  /** `a:schemeClr`'s name: `accent1`…, `tx1`, `bg1`, `dk1`, `hlink`… */
  color: string;
  mods?: ColorChangeJSON[];
}

/**
 * A color taken from the theme as text, borders and shading have it: Word's name of the slot
 * (`accent1`, `text1`, `background2`, `hyperlink`…) with its tint (towards white) or shade
 * (towards black), a hex byte: `99` keeps 60% of the color.
 */
export interface ThemeColorJSON {
  color: string;
  tint?: string;
  shade?: string;
}

/** @internal Whether `link` names a color of a theme, with a tint and a shade Word reads. */
export const isThemeColor = (link: ThemeColorJSON): boolean =>
  themeSlot(link.color) !== null &&
  [link.tint, link.shade].every((byte) => byte === undefined || /^[0-9A-Fa-f]{2}$/.test(byte));

/** A color of the theme as the attributes of a mark, a border or the page color. */
export const themeAttrs = ({ color, tint, shade }: ThemeColorJSON) => ({
  themeColor: color,
  ...(tint ? { themeTint: tint } : {}),
  ...(shade ? { themeShade: shade } : {}),
});

/** A color of the theme as the attributes of a shading's fill. */
export const themeFill = ({ color, tint, shade }: ThemeColorJSON) => ({
  themeFill: color,
  ...(tint ? { themeFillTint: tint } : {}),
  ...(shade ? { themeFillShade: shade } : {}),
});

/** DrawingML's names of the slots that Word's text names otherwise. */
const DRAWING_NAMES: Readonly<Record<string, string>> = {
  dk1: "tx1",
  lt1: "bg1",
  dk2: "tx2",
  lt2: "bg2",
};

/** `link` as a drawing has it: the tint or shade as a change of luminance, as Word writes it. */
export function drawingLink({ color, tint, shade }: ThemeColorJSON): ColorLinkJSON {
  const slot = themeSlot(color) ?? color;
  // To a whole percent: a byte is not (`BF`, 75%).
  const by =
    tint || shade ? Math.round((Number.parseInt((tint || shade) as string, 16) / 255) * 100) : 100;
  return {
    color: DRAWING_NAMES[slot] ?? slot,
    ...(by === 100
      ? {}
      : {
          mods: [
            { type: "lumMod" as const, value: by * 1000 },
            ...(tint ? [{ type: "lumOff" as const, value: 100_000 - by * 1000 }] : []),
          ],
        }),
  };
}

type Rgb = [number, number, number];

const parse = (hex: string): Rgb =>
  [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255) as Rgb;

const write = (color: Rgb, whole: (n: number) => number): string =>
  color
    // A hair up, so what is a whole level but for the arithmetic stays that level.
    .map((c) => whole(Math.min(1, Math.max(0, c)) * 255 + 1e-6))
    .map((n) => n.toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();

/** Hue, saturation and luminance (0 to 1). */
function toHsl([r, g, b]: Rgb): Rgb {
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

function fromHsl([h, s, l]: Rgb): Rgb {
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channel = (t: number) => {
    const u = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
    if (u < 1 / 6) return p + (q - p) * 6 * u;
    if (u < 1 / 2) return q;
    return u < 2 / 3 ? p + (q - p) * (2 / 3 - u) * 6 : p;
  };
  return [channel(h + 1 / 3), channel(h), channel(h - 1 / 3)];
}

/**
 * The color a theme color gives with Word's `w:themeTint` or `w:themeShade` (hex bytes): its
 * luminance scaled towards white by the tint, towards black by the shade (HSL). Of both, Word
 * draws the tint.
 * shortcut: Word's own rounding is not public; this is within one level per channel of every
 * color Word 16 drew or wrote (the tests), invisible, but not byte for byte.
 */
export function tinted(color: string, tint?: string | null, shade?: string | null): string {
  if (!tint && !shade) return color.toUpperCase();
  const [h, s, l] = toHsl(parse(color));
  const by = Number.parseInt((tint || shade) as string, 16) / 255;
  return write(fromHsl([h, s, tint ? l * by + (1 - by) : l * by]), Math.floor);
}

const linear = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
const gamma = (c: number) => (c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055);
const unit = (n: number) => Math.min(1, Math.max(0, n));

/** `color` after DrawingML's `changes`, in their order as Word applies them; `alpha` is no color. */
export function changedColor(color: string, changes: readonly ColorChangeJSON[]): string {
  let rgb = parse(color);
  for (const { type, value } of changes) {
    const by = value / 100_000;
    if (type === "alpha") continue;
    // Tint and shade in linear light, the others in HSL.
    if (type === "tint") rgb = rgb.map((c) => gamma(unit(1 - (1 - linear(c)) * by))) as Rgb;
    else if (type === "shade") rgb = rgb.map((c) => gamma(unit(linear(c) * by))) as Rgb;
    else {
      let [h, s, l] = toHsl(rgb);
      if (type === "lumMod") l = unit(l * by);
      else if (type === "lumOff") l = unit(l + by);
      // Not held to full saturation: Word lets the channels run over, then cuts them.
      else if (type === "satMod") s = Math.max(0, s * by);
      else if (type === "satOff") s = Math.max(0, s + by);
      else if (type === "hueMod") h *= by;
      else h += value / 21_600_000;
      rgb = fromHsl([h - Math.floor(h), s, l]).map(unit) as Rgb;
    }
  }
  return write(rgb, Math.round);
}

/** Whether two colors are the same but for a level per channel (rounding). */
function near(a: string, b: string): boolean {
  return [0, 2, 4].every(
    (i) =>
      Math.abs(Number.parseInt(a.slice(i, i + 2), 16) - Number.parseInt(b.slice(i, i + 2), 16)) <=
      1,
  );
}

/**
 * The color drawn: the one computed from the theme, or `stored` (written beside the link) where
 * the two differ by rounding only, so a file looks as it was written to the last level.
 */
const drawn = (stored: string | undefined, computed: string): string =>
  stored && /^[0-9a-f]{6}$/i.test(stored) && near(stored, computed) ? stored : computed;

/**
 * The theme's color under `name`; undefined without a theme, for a name it does not have, or where
 * a file has something else than a color.
 */
export function themeColor(theme: ThemeJSON | undefined, name: string): string | undefined {
  const slot = theme && themeSlot(name);
  const color = slot && Object.hasOwn(theme.colors, slot) ? theme.colors[slot] : undefined;
  return color && /^[0-9a-f]{6}$/i.test(color) ? color : undefined;
}

/**
 * What a color with Word's theme attributes draws in `theme`: `stored` (the file's `w:val`)
 * without a theme or a link.
 */
export function themedColor<T extends string | null | undefined>(
  stored: T,
  link: { color?: unknown; tint?: unknown; shade?: unknown },
  theme: ThemeJSON | undefined,
): T | string {
  if (!theme || typeof link.color !== "string") return stored;
  const base = themeColor(theme, link.color);
  if (!base) return stored;
  const tint = typeof link.tint === "string" ? link.tint : null;
  const shade = typeof link.shade === "string" ? link.shade : null;
  if (!tint && !shade) return base;
  return drawn(stored ?? undefined, tinted(base, tint, shade));
}

/** What a color with a drawing's link draws in `theme`; `stored` without a theme or a link. */
export function linkedColor<T extends string | null | undefined>(
  stored: T,
  link: ColorLinkJSON | null | undefined,
  theme: ThemeJSON | undefined,
): T | string {
  const base = link && themeColor(theme, link.color);
  if (!base) return stored;
  return drawn(stored ?? undefined, changedColor(base, link.mods ?? []));
}

type Json = Record<string, unknown>;
const isObject = (v: unknown): v is Json => !!v && typeof v === "object";

/** The key of the color (or font, or list of colors) that the link under `key` is of. */
const linkedKey = (key: string): string | null =>
  key === "theme" ? "color" : key.endsWith("Theme") ? key.slice(0, -5) : null;

/** Parts of a drawing without colors, which may be long (a custom geometry's paths). */
const PLAIN = new Set(["custom", "float", "values", "x", "categories", "categoryValues"]);

/** Whether `value` (a drawing's attributes, or a part of them) holds a link to the theme. */
export function hasLinks(value: unknown): boolean {
  if (!isObject(value)) return false;
  return Object.entries(value).some(
    ([key, v]) =>
      v != null && (!!linkedKey(key) || (isObject(v) && !PLAIN.has(key) && hasLinks(v))),
  );
}

/** `value` (a drawing's attributes, or a part of them) without its links to the theme. */
export function withoutLinks<T>(value: T): T {
  if (Array.isArray(value)) return value.map(withoutLinks) as T;
  if (!isObject(value)) return value;
  return Object.fromEntries(
    Object.entries(value)
      .filter(([key]) => !linkedKey(key))
      .map(([key, v]) => [key, PLAIN.has(key) ? v : withoutLinks(v)]),
  ) as T;
}

const TEXT_LINK = /^theme(?:Color|Tint|Shade|Fill|FillTint|FillShade)$/;

/**
 * `value` (properties, marks, or a style: whatever has borders, fills or colors of text in it)
 * with each color its links give in `theme`, and without them.
 * @internal
 */
export function withPlainColors<T>(value: T, theme: ThemeJSON | undefined): T {
  if (Array.isArray(value)) return value.map((v) => withPlainColors(v, theme)) as T;
  if (!isObject(value)) return value;
  const from = value as Json;
  const out: Json = {};
  for (const [key, v] of Object.entries(from))
    if (!TEXT_LINK.test(key)) out[key] = withPlainColors(v, theme);
  if (from.themeColor) {
    // A text's color is its mark's `value`.
    const key = "value" in from ? "value" : "color";
    const { themeColor: color, themeTint: tint, themeShade: shade } = from;
    out[key] = themedColor(from[key] as string | undefined, { color, tint, shade }, theme);
  }
  if (from.themeFill) out.fill = themedShading(from as { fill?: string }, theme).fill;
  return out as T;
}

/** What each drawing's part drew in the theme it was last drawn in. */
const drawings = new WeakMap<object, { theme: ThemeJSON; drawn: object }>();

/**
 * A drawing's attributes (a shape's, a text box's, a chart's or a SmartArt drawing's) with the
 * colors and fonts its links give in `theme`: the same object when none differs. Its keys say
 * which: `theme` is `color`'s link, `fillTheme` is `fill`'s…
 */
export function themedDrawing<T extends object>(attrs: T, theme: ThemeJSON | undefined): T {
  if (!theme) return attrs;
  if (Array.isArray(attrs)) {
    const drawn = attrs.map((v) => (isObject(v) ? themedDrawing(v, theme) : v));
    return drawn.some((v, i) => v !== attrs[i]) ? (drawn as unknown as T) : attrs;
  }
  const known = drawings.get(attrs);
  if (known?.theme === theme) return known.drawn as T;
  const from = attrs as Json;
  let out = from;
  const set = (key: string, value: unknown) => {
    if (value === from[key]) return;
    if (out === from) out = { ...from };
    out[key] = value;
  };
  for (const [key, value] of Object.entries(from)) {
    if (value == null || typeof value !== "object") {
      if (key === "fontTheme" && value) {
        const { latin } = value === "major" ? theme.fonts.major : theme.fonts.minor;
        if (latin) set("font", latin);
      }
      continue;
    }
    const of = linkedKey(key);
    if (PLAIN.has(key)) continue;
    if (!of) set(key, themedDrawing(value, theme));
    else if (Array.isArray(value)) {
      const colors = from[of] as (string | null)[] | undefined;
      const drawn = colors?.map((color, i) => linkedColor(color, value[i], theme));
      if (drawn?.some((color, i) => color !== colors?.[i])) set(of, drawn);
    } else set(of, linkedColor(from[of] as string | null, value as ColorLinkJSON, theme));
  }
  drawings.set(attrs, { theme, drawn: out });
  return out as T;
}

/** A border (or a page's background) with the color it draws in `theme`. */
export function themedBorder<
  T extends { color?: string; themeColor?: string; themeTint?: string; themeShade?: string },
>(border: T, theme: ThemeJSON | undefined): T {
  if (!theme || !border.themeColor) return border;
  const { themeColor: color, themeTint: tint, themeShade: shade } = border;
  const drawn = themedColor(border.color, { color, tint, shade }, theme);
  return drawn === border.color ? border : { ...border, color: drawn as string };
}

/** Each side's border with the color it draws in `theme`. */
export function themedBorders<T extends object>(borders: T, theme: ThemeJSON | undefined): T {
  if (!theme) return borders;
  let out = borders;
  for (const [side, border] of Object.entries(borders)) {
    if (!border || typeof border !== "object") continue;
    const drawn = themedBorder(border, theme);
    if (drawn === border) continue;
    if (out === borders) out = { ...borders };
    (out as Record<string, unknown>)[side] = drawn;
  }
  return out;
}

/** A shading with the fill it draws in `theme`. */
export function themedShading<
  T extends {
    fill?: string;
    themeFill?: string;
    themeFillTint?: string;
    themeFillShade?: string;
  },
>(shading: T, theme: ThemeJSON | undefined): T {
  if (!theme || !shading.themeFill) return shading;
  const { themeFill: color, themeFillTint: tint, themeFillShade: shade } = shading;
  const drawn = themedColor(shading.fill, { color, tint, shade }, theme);
  return drawn === shading.fill ? shading : { ...shading, fill: drawn as string };
}
