/**
 * Theme tints a document saved before schema 13 (ADR-0019) holds only in its elements' `ext`:
 * an earlier release read a border's `w:themeTint` or a shading's `w:themeFillTint` without
 * keeping it in the model. Before export they are taken from the `ext` into the model where the
 * model's border or shading is still the one the element has (same style, color and theme color),
 * so the element is written as it was read and an edited one keeps its theme's shade.
 */
import type { FoliDocument } from "@folijs/core";

type Json = Record<string, unknown>;

const TINTS = ["themeTint", "themeShade"] as const;
const FILL_TINTS = ["themeFillTint", "themeFillShade"] as const;

/** An element's attributes by local name (`w:val` → `val`). */
function attributes(source: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of source.matchAll(/(?:[\w.-]+:)?([\w.-]+)\s*=\s*(["'])(.*?)\2/g))
    out[m[1] as string] = m[3] as string;
  return out;
}

/** The first `<local …>…</local>` (or empty element) in `xml`, its content and attributes. */
function element(xml: string, local: string): { attrs: string; body: string } | undefined {
  const m = new RegExp(
    `<(?:[\\w.-]+:)?${local}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</(?:[\\w.-]+:)?${local}>)`,
  ).exec(xml);
  return m ? { attrs: m[1] ?? "", body: m[2] ?? "" } : undefined;
}

/** `xml` without the elements named `locals` (a paragraph mark's run properties, a style's parts). */
const without = (xml: string, locals: readonly string[]) =>
  locals.reduce(
    (out, local) =>
      out.replace(
        new RegExp(
          `<(?:[\\w.-]+:)?${local}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:[\\w.-]+:)?${local}>)`,
          "g",
        ),
        "",
      ),
    xml,
  );

const hex = (value: string | undefined) =>
  value !== undefined && /^[0-9A-Fa-f]{2}$/.test(value) ? value : undefined;

/** `props`' borders and shading with the tints `xml` (the properties' element) gives them. */
function adopt(props: Json, xml: string, borders: string, key = "borders"): Json {
  let out = props;
  const own = without(xml, ["rPr", "pPrChange", "tblPrChange", "tcPrChange", "sectPrChange"]);
  const sides = props[key] as Record<string, Json> | undefined;
  const container = sides ? element(own, borders) : undefined;
  if (sides && container) {
    const next: Record<string, Json> = { ...sides };
    let changed = false;
    for (const [side, border] of Object.entries(sides)) {
      if (!border || TINTS.some((k) => border[k] != null)) continue;
      const found = element(container.body, side);
      if (!found) continue;
      const a = attributes(found.attrs);
      if (a.val !== border.style || a.color !== border.color || a.themeColor !== border.themeColor)
        continue;
      const tints = Object.fromEntries(
        TINTS.map((k) => [k, hex(a[k])]).filter(([, v]) => v !== undefined),
      );
      if (!Object.keys(tints).length) continue;
      next[side] = { ...border, ...tints };
      changed = true;
    }
    if (changed) out = { ...out, [key]: next };
  }
  const shading = props.shading as Json | undefined;
  const shd =
    shading && !FILL_TINTS.some((k) => shading[k] != null) ? element(own, "shd") : undefined;
  if (shading && shd) {
    const a = attributes(shd.attrs);
    const tints = Object.fromEntries(
      FILL_TINTS.map((k) => [k, hex(a[k])]).filter(([, v]) => v !== undefined),
    );
    if (
      Object.keys(tints).length &&
      a.fill === shading.fill &&
      a.themeFill === shading.themeFill &&
      a.val === shading.pattern
    )
      out = { ...out, shading: { ...shading, ...tints } };
  }
  return out;
}

/** The properties' element in a style's `w:style` (its own, not a conditional format's). */
const part = (style: string, local: string) => element(without(style, ["tblStylePr"]), local)?.body;

/**
 * `doc` with its kept tints in its model (the same object when it has none to take).
 * @internal
 */
export function adoptKeptTints(doc: FoliDocument): FoliDocument {
  // Nothing kept from before schema 13 holds a tint the model lacks when no `ext` names one.
  if (!JSON.stringify(doc).includes("Tint") && !JSON.stringify(doc).includes("Shade")) return doc;
  const node = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(node);
    if (!value || typeof value !== "object") return value;
    const n = value as Json;
    let attrs = n.attrs as Json | undefined;
    const ext = attrs?.ext;
    if (attrs && typeof ext === "string") {
      const kind = n.type as string;
      const borders = kind === "paragraph" ? "pBdr" : kind === "table" ? "tblBorders" : "tcBorders";
      if (kind === "paragraph" || kind === "table" || kind === "tableCell") {
        attrs = adopt(attrs, ext, borders);
        // The properties a tracked change recorded, from its element (`w:pPrChange`…).
        const change = attrs.formatChange as Json | undefined;
        const local = kind === "paragraph" ? "pPr" : kind === "table" ? "tblPr" : "tcPr";
        const recorded = element(element(ext, `${local}Change`)?.body ?? "", local)?.body;
        if (change?.previous && recorded !== undefined)
          attrs = {
            ...attrs,
            formatChange: {
              ...change,
              previous: adopt(change.previous as Json, recorded, borders),
            },
          };
      }
    }
    // A section's page borders (its `w:sectPr` in `ext`), on the paragraph ending it.
    const section = attrs?.section as Json | undefined;
    if (attrs && section && typeof section.ext === "string")
      attrs = { ...attrs, section: adopt(section, section.ext, "pgBorders", "pageBorders") };
    const exceptions = attrs?.exceptions as Json | undefined;
    if (attrs && exceptions && typeof exceptions.ext === "string")
      attrs = { ...attrs, exceptions: adopt(exceptions, exceptions.ext, "tblBorders") };
    const content = Array.isArray(n.content) ? n.content.map(node) : n.content;
    return { ...n, ...(attrs ? { attrs } : {}), ...(content ? { content } : {}) };
  };
  const styles = doc.styles.map((style) => {
    const ext = style.ext;
    if (!ext) return style;
    const out = { ...style } as Json;
    const pPr = part(ext, "pPr");
    if (style.paragraph && pPr !== undefined)
      out.paragraph = adopt(style.paragraph as Json, pPr, "pBdr");
    const tblPr = part(ext, "tblPr");
    if (style.table && tblPr !== undefined)
      out.table = adopt(style.table as Json, tblPr, "tblBorders");
    const tcPr = part(ext, "tcPr");
    if (style.cell && tcPr !== undefined) out.cell = adopt(style.cell as Json, tcPr, "tcBorders");
    if (style.conditions)
      out.conditions = style.conditions.map((c) => {
        if (!c.ext) return c;
        const o = { ...c } as Json;
        const inner = (local: string) => element(c.ext as string, local)?.body;
        if (c.paragraph && inner("pPr") !== undefined)
          o.paragraph = adopt(c.paragraph as Json, inner("pPr") as string, "pBdr");
        if (c.table && inner("tblPr") !== undefined)
          o.table = adopt(c.table as Json, inner("tblPr") as string, "tblBorders");
        if (c.cell && inner("tcPr") !== undefined)
          o.cell = adopt(c.cell as Json, inner("tcPr") as string, "tcBorders");
        return o;
      });
    return out as unknown as typeof style;
  });
  const stories = doc.stories
    ? Object.fromEntries(
        Object.entries(doc.stories).map(([id, s]) => [id, { ...s, content: node(s.content) }]),
      )
    : undefined;
  const section = doc.section as Json;
  const out: FoliDocument = {
    ...doc,
    section: (typeof section.ext === "string"
      ? adopt(section, section.ext, "pgBorders", "pageBorders")
      : section) as FoliDocument["section"],
    styles,
    content: node(doc.content) as FoliDocument["content"],
    comments: doc.comments.map((c) => ({ ...c, content: node(c.content) as typeof c.content })),
  };
  if (stories) out.stories = stories as NonNullable<FoliDocument["stories"]>;
  return out;
}
