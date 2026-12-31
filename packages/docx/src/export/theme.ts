/**
 * The theme on export (phase 55, ADR-0031): the package's theme part edited in place, only what
 * changed of it, or a new one; and the plain values files keep beside a link to the theme.
 */

import type { FoliDocument, ThemeJSON } from "@folijs/core";
import {
  namedTheme,
  ownTheme,
  STANDARD_COLORS,
  THEME_SLOTS,
  themedColor,
} from "@folijs/core/internal";
import { A } from "../import/ooxml.js";
import { theme as readTheme } from "../import/parts.js";
import { Recorder } from "../import/report.js";
import type { DocxPackage } from "../package.js";
import type { XmlElement } from "../xml.js";
import { applyEdits, type Edit, setAttr } from "./frames.js";
import { same } from "./properties.js";
import { escapeAttribute } from "./xmlout.js";

type Font = ThemeJSON["fonts"]["major"];

const kid = (el: XmlElement | undefined, local: string) =>
  el?.children.find(
    (c): c is XmlElement => c.kind === "element" && c.ns === A && c.local === local,
  );

/** The name of the theme of Foli's own that `theme` has the colors, the fonts or both of. */
const nameOf = (theme: ThemeJSON, what: readonly ("colors" | "fonts")[]) =>
  namedTheme(theme, what)?.name ?? "Custom";

/** The faces of a font for Latin text, East Asian text and complex scripts, by their elements. */
const FACES = [
  ["latin", "latin"],
  ["ea", "eastAsia"],
  ["cs", "cs"],
] as const;

const faceXml = (p: string, local: string, name: string | undefined) =>
  `<${p}${local} typeface="${escapeAttribute(name ?? "")}"/>`;

/**
 * The theme part `root` with `theme`'s colors and fonts: what did not change keeps its element (a
 * system color, a face's `panose`), and the format scheme, the fonts by script and the extensions
 * stay. The part itself when nothing changed; a new one for a part whose theme cannot be read.
 * @internal
 */
export function editedThemeXml(source: string, root: XmlElement, theme: ThemeJSON): string {
  const was = readTheme(root, { source, report: new Recorder() });
  if (was && same(was, theme)) return source;
  const parts = kid(root, "themeElements");
  const colors = kid(parts, "clrScheme");
  const fonts = kid(parts, "fontScheme");
  if (!was || !fonts || !colors || colors.openEnd === colors.end) return newThemeXml(theme);
  const edits: Edit[] = [];
  const p = root.prefix ? `${root.prefix}:` : "";
  const newColors = THEME_SLOTS.some((slot) => theme.colors[slot] !== was.colors[slot]);
  if (newColors) {
    let at = colors.openEnd;
    for (const slot of THEME_SLOTS) {
      const el = kid(colors, slot);
      const color = theme.colors[slot];
      if (color && color !== was.colors[slot]) {
        const text = `<${p}${slot}><${p}srgbClr val="${escapeAttribute(color)}"/></${p}${slot}>`;
        edits.push({ from: el?.start ?? at, to: el?.end ?? at, text });
      }
      at = el?.end ?? at;
    }
    setAttr(source, colors, "name", nameOf(theme, ["colors"]), edits);
  }
  const newFonts = !same(theme.fonts, was.fonts);
  if (newFonts) {
    for (const which of ["major", "minor"] as const) {
      const font = kid(fonts, `${which}Font`);
      if (!font) continue;
      let at = font.openEnd;
      for (const [local, key] of FACES) {
        const el = kid(font, local);
        const name = theme.fonts[which][key] ?? "";
        if (!el || name !== (was.fonts[which][key] ?? ""))
          edits.push({ from: el?.start ?? at, to: el?.end ?? at, text: faceXml(p, local, name) });
        at = el?.end ?? at;
      }
    }
    setAttr(source, fonts, "name", nameOf(theme, ["fonts"]), edits);
  }
  // A whole theme chosen gives its name; its colors or its fonts alone leave the file's.
  if (newColors && newFonts)
    setAttr(source, root, "name", nameOf(theme, ["colors", "fonts"]), edits);
  return applyEdits(source, edits);
}

/**
 * A theme part of Foli's own: `theme`'s colors and fonts, with a plain format scheme.
 * @internal
 */
export function newThemeXml(theme: ThemeJSON): string {
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const line = (width: number) =>
    `<a:ln w="${width}" cap="flat" cmpd="sng" algn="ctr">${fill}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`;
  const effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
  const font = (local: string, font: Font) =>
    `<a:${local}>${FACES.map(([el, key]) => faceXml("a:", el, font[key])).join("")}</a:${local}>`;
  const colors = THEME_SLOTS.map(
    (slot) =>
      `<a:${slot}><a:srgbClr val="${escapeAttribute(theme.colors[slot] ?? (STANDARD_COLORS[slot] as string))}"/></a:${slot}>`,
  ).join("");
  const name = nameOf(theme, ["colors", "fonts"]);
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    `<a:theme xmlns:a="${A}" name="${name}"><a:themeElements>` +
    `<a:clrScheme name="${nameOf(theme, ["colors"])}">${colors}</a:clrScheme>` +
    `<a:fontScheme name="${nameOf(theme, ["fonts"])}">${font("majorFont", theme.fonts.major)}${font("minorFont", theme.fonts.minor)}</a:fontScheme>` +
    `<a:fmtScheme name="Foli"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst>` +
    `<a:lnStyleLst>${[6350, 12700, 19050].map(line).join("")}</a:lnStyleLst>` +
    `<a:effectStyleLst>${effect.repeat(3)}</a:effectStyleLst>` +
    `<a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme>` +
    "</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>"
  );
}

/**
 * The theme a new package gets: the document's; for one without that takes a color or a font from
 * the theme somewhere, the standard one those are drawn in, so that every version of Word shows
 * the same. None for a document that takes nothing from a theme.
 * @internal
 */
export function themeOfNew(doc: FoliDocument): ThemeJSON | undefined {
  if (doc.theme) return doc.theme;
  // The color of links alone is no reason: every new document's Hyperlink style has it.
  const link = /"(?:\w*[tT]heme|themeColor|themeFill)":(?:[{[]|"(?!hyperlink"))/;
  return link.test(JSON.stringify(doc)) ? ownTheme(doc) : undefined;
}

/**
 * Whether `theme` is another than the one `pkg`'s part named `name` has.
 * @internal
 */
export function themeChanged(
  pkg: DocxPackage,
  name: string | undefined,
  theme: ThemeJSON,
): boolean {
  const part = name ? pkg.part(name) : undefined;
  if (!part) return true;
  const { root, source } = pkg.xml(part.name);
  return !same(readTheme(root, { source, report: new Recorder() }), theme);
}

/**
 * A part's text with the plain color beside each link to the theme (`w:val`, `w:color`,
 * `w:fill`) as it is in `theme`: Word reads the link, others only the color.
 * @internal
 */
export function refreshedColors(text: string, theme: ThemeJSON): string {
  return text.replace(/<w:(\w+)\s[^<>]*?w:theme(?:Color|Fill)=[^<>]*>/g, (tag, local: string) => {
    const get = (name: string) =>
      new RegExp(`\\sw:${name}\\s*=\\s*["']([^"']*)["']`).exec(tag)?.[1];
    let out = tag;
    for (const [value, link] of [
      [local === "color" ? "val" : "color", "themeColor"],
      ["fill", "themeFill"],
    ] as const) {
      const stored = get(value);
      const color = get(link);
      // "auto" beside a link is Word's own way to say black or white: left as it is.
      if (!color || !stored || !/^[0-9A-Fa-f]{6}$/.test(stored)) continue;
      const names =
        link === "themeFill" ? ["themeFillTint", "themeFillShade"] : ["themeTint", "themeShade"];
      const [tint, shade] = names.map(get);
      const now = themedColor(stored, { color, tint, shade }, theme);
      if (now !== stored)
        out = out.replace(
          new RegExp(`(\\sw:${value}\\s*=\\s*["'])[^"']*`),
          (_, start: string) => start + now,
        );
    }
    return out;
  });
}
