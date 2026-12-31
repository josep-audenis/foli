/**
 * Word's table style gallery (36.2, ADR-0019): its 105 built-in styles, each made from its
 * family's template over its color for the document's theme, as Word adds one to a document.
 */
import type { StyleJSON } from "../v3/document.js";
import { STANDARD_COLORS, themeSlot, tinted } from "../v3/themecolor.js";
import { TABLE_GALLERY, TABLE_TEMPLATES } from "./tablegallery.js";

type Json = Record<string, unknown>;

/** A template with its colors: `c` the style's, every theme color computed for `theme`. */
function made(value: unknown, slot: string, theme: Readonly<Record<string, string>>): unknown {
  if (Array.isArray(value)) return value.map((v) => made(v, slot, theme));
  if (!value || typeof value !== "object") return value;
  const out: Json = {};
  for (const [key, v] of Object.entries(value)) out[key] = made(v, slot, theme);
  const color = (name: string, tint: unknown, shade: unknown) => {
    const slot = themeSlot(name) ?? "dk1";
    const entry = theme[slot] ?? STANDARD_COLORS[slot] ?? "000000";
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
  const body = made(
    TABLE_TEMPLATES[index],
    accent ? `accent${accent}` : "text1",
    theme ?? STANDARD_COLORS,
  );
  return { id, type: "table", name: own, ...(body as Omit<StyleJSON, "id" | "type">) };
}
