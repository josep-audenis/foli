/**
 * Word's table style gallery (36.2, ADR-0019): its 105 built-in styles, each made from its
 * family's template over its color for the document's theme, as Word adds one to a document.
 */
import type { StyleJSON } from "../v3/document.js";
import { TABLE_GALLERY, TABLE_TEMPLATES } from "./tablegallery.js";

/** Office's theme (2023), for a document without one: what Word's definitions were made with. */
const OFFICE: Readonly<Record<string, string>> = {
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
};
/** `w:themeColor` names and the theme's entries they use. */
const SLOTS: Readonly<Record<string, string>> = {
  text1: "dk1",
  background1: "lt1",
  text2: "dk2",
  background2: "lt2",
  dark1: "dk1",
  light1: "lt1",
  dark2: "dk2",
  light2: "lt2",
};

/** `RRGGBB` as hue, saturation and luminance (0–1). */
function hsl(hex: string): [number, number, number] {
  const [r, g, b] = [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255) as [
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

function rgb(h: number, s: number, l: number): string {
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channel = (t: number) => {
    const u = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
    const v =
      u < 1 / 6
        ? p + (q - p) * 6 * u
        : u < 1 / 2
          ? q
          : u < 2 / 3
            ? p + (q - p) * (2 / 3 - u) * 6
            : p;
    return Math.round(v * 255)
      .toString(16)
      .padStart(2, "0");
  };
  return `${channel(h + 1 / 3)}${channel(h)}${channel(h - 1 / 3)}`.toUpperCase();
}

/**
 * The color a theme color gives with Word's `w:themeTint` or `w:themeShade` (hex bytes): its
 * luminance scaled towards white by the tint, towards black by the shade (HSL).
 * shortcut: Word's own rounding is not public; this is within one level per channel of every
 * color Word 16 wrote for its gallery (`tablestyles.test.ts`), invisible, but not byte for byte.
 */
export function tinted(color: string, tint?: string | null, shade?: string | null): string {
  if (!tint && !shade) return color.toUpperCase();
  const [h, s, l] = hsl(color);
  const t = tint ? Number.parseInt(tint, 16) / 255 : 1;
  const d = shade ? Number.parseInt(shade, 16) / 255 : 1;
  return rgb(h, s, (l * t + (1 - t)) * d);
}

type Json = Record<string, unknown>;

/** A template with its colors: `c` the style's, every theme color computed for `theme`. */
function made(value: unknown, slot: string, theme: Readonly<Record<string, string>>): unknown {
  if (Array.isArray(value)) return value.map((v) => made(v, slot, theme));
  if (!value || typeof value !== "object") return value;
  const out: Json = {};
  for (const [key, v] of Object.entries(value)) out[key] = made(v, slot, theme);
  const color = (name: string, tint: unknown, shade: unknown) => {
    const entry = theme[SLOTS[name] ?? name] ?? OFFICE[SLOTS[name] ?? name] ?? "000000";
    return tinted(entry, tint as string | null, shade as string | null);
  };
  if (typeof out.themeColor === "string") {
    if (out.themeColor === "c") out.themeColor = slot;
    const computed = color(out.themeColor as string, out.themeTint, out.themeShade);
    // A border's `color`; a run color's `value` (its attributes have no `style`).
    if (typeof out.style === "string") out.color = computed;
    else out.value = computed;
  }
  if (typeof out.themeFill === "string") {
    if (out.themeFill === "c") out.themeFill = slot;
    out.fill = color(out.themeFill as string, out.themeFillTint, out.themeFillShade);
  }
  return out;
}

/**
 * Word's table style gallery in its order: each style's name as `styles.xml` gives it ("Grid
 * Table 4 Accent 1"; Word shows "Grid Table 4 - Accent 1"), its family ("Grid Table 4") and
 * accent (0: none).
 */
export function tableStyleGallery(): readonly { name: string; family: string; accent: number }[] {
  return TABLE_GALLERY.map(([name, , , accent]) => ({
    name,
    family: accent ? name.slice(0, -" Accent 1".length) : name,
    accent,
  }));
}

/**
 * The gallery's style named `name` for a document of `theme` (its colors, `RRGGBB` by the
 * theme's entries), without its `basedOn`; null for a name the gallery does not have.
 */
export function galleryStyle(
  name: string,
  theme: Readonly<Record<string, string>> | undefined,
): StyleJSON | null {
  // Word matches style names without case, as `styleNamed` does.
  const entry = TABLE_GALLERY.find((e) => e[0].toLowerCase() === name.toLowerCase());
  if (!entry) return null;
  const [own, id, index, accent] = entry;
  const body = made(TABLE_TEMPLATES[index], accent ? `accent${accent}` : "text1", theme ?? OFFICE);
  return { id, type: "table", name: own, ...(body as Omit<StyleJSON, "id" | "type">) };
}
