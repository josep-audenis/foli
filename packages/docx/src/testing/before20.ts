/**
 * Files with colors from their theme, for what a document saved before schema 20 (Phase 55) comes
 * out as. `before20.json` is what the reader of Foli 1.12 made of each of them, by name: it kept no
 * link, knew four of a color's changes and gave a package without a theme part no theme colors.
 */
import { docx } from "./package.js";

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const COLORS = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "44546A",
  lt2: "E7E6E6",
  accent1: "B8433A",
  accent2: "ED7D31",
  accent3: "A5A5A5",
  accent4: "FFC000",
  accent5: "5B9BD5",
  accent6: "70AD47",
  hlink: "0563C1",
  folHlink: "954F72",
};
const scheme = (name: string, changes: Record<string, number> = {}) =>
  `<a:schemeClr val="${name}">${Object.entries(changes)
    .map(([change, value]) => `<a:${change} val="${value}"/>`)
    .join("")}</a:schemeClr>`;
const solid = (color: string) => `<a:solidFill>${color}</a:solidFill>`;
const gradient = (...stops: string[]) =>
  `<a:gradFill><a:gsLst>${stops
    .map((color, i) => `<a:gs pos="${(i * 100_000) / (stops.length - 1)}">${color}</a:gs>`)
    .join("")}</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`;
const ph = (changes?: Record<string, number>) => scheme("phClr", changes);
const THEME =
  `<a:theme xmlns:a="${A}" name="T"><a:themeElements><a:clrScheme name="T">` +
  Object.entries(COLORS)
    .map(([name, hex]) => `<a:${name}><a:srgbClr val="${hex}"/></a:${name}>`)
    .join("") +
  `</a:clrScheme><a:fontScheme name="T"><a:majorFont><a:latin typeface="Georgia"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
  `<a:minorFont><a:latin typeface="Verdana"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  `<a:fmtScheme name="T"><a:fillStyleLst>${solid(ph())}` +
  gradient(
    ph({ lumMod: 110_000, satMod: 105_000, tint: 67_000 }),
    ph({ lumMod: 105_000, satMod: 109_000, tint: 81_000 }),
  ) +
  gradient(
    ph({ satMod: 103_000, lumMod: 102_000, tint: 94_000 }),
    ph({ lumMod: 99_000, satMod: 120_000, shade: 78_000 }),
  ) +
  `</a:fillStyleLst><a:lnStyleLst>${[6350, 12_700, 19_050]
    .map((w) => `<a:ln w="${w}">${solid(ph())}</a:ln>`)
    .join("")}</a:lnStyleLst>` +
  `<a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst>` +
  `<a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>`;

const drawing = (id: number, look: string, style = "", box = "") =>
  `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="900000" cy="600000"/>` +
  `<wp:docPr id="${id}" name="S${id}"/><wp:cNvGraphicFramePr/><a:graphic>` +
  `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr${box ? ' txBox="1"' : ""}/>` +
  `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${look}</wps:spPr>` +
  `${style}${box ? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${box}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` : ""}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const styled = (fill: number, color: string) =>
  `<wps:style><a:lnRef idx="1">${scheme(color)}</a:lnRef><a:fillRef idx="${fill}">${scheme(color)}</a:fillRef>` +
  `<a:effectRef idx="0">${scheme(color)}</a:effectRef><a:fontRef idx="minor">${scheme("lt1")}</a:fontRef></wps:style>`;

const BODY =
  drawing(1, "", styled(3, "accent1")) +
  drawing(2, "", styled(2, "accent2")) +
  drawing(3, `<a:ln w="9525"><a:noFill/></a:ln>`, styled(1, "accent1")) +
  drawing(4, solid(scheme("accent1", { satMod: 120_000 }))) +
  drawing(
    5,
    gradient(
      scheme("accent1", { tint: 66_000, satMod: 160_000 }),
      scheme("accent1", { tint: 23_500, satMod: 160_000 }),
    ),
  ) +
  drawing(6, solid(scheme("accent1", { lumMod: 40_000, lumOff: 60_000 }))) +
  drawing(7, solid(scheme("accent1", { tint: 50_000, satMod: 160_000 })), "", "in a box") +
  `<w:p><w:r><w:rPr><w:u w:val="single" w:color="B8433A" w:themeColor="accent1"/><w:shd w:val="clear" w:color="auto" w:fill="F8CBAD" w:themeFill="accent2" w:themeFillTint="66"/></w:rPr><w:t>run</w:t></w:r></w:p>`;

const root =
  `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="${A}"` +
  ` xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"` +
  ` xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>${BODY}</w:body></w:document>`;

/** The files, by the names `before20.json` has them under. */
export const filesBefore20 = {
  themed: () =>
    docx("", {
      root,
      rels: `<Relationship Id="rId1" Type="${REL}/theme" Target="theme/theme1.xml"/>`,
      parts: { "word/theme/theme1.xml": THEME },
    }),
  themeless: () => docx("", { root }),
} as const;
