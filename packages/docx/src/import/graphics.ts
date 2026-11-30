/**
 * Charts and SmartArt (Phase 40, ADR-0022): a `w:drawing` whose graphic is a chart (`c:chart`
 * pointing to a chart part) or a diagram (`dgm:relIds`) becomes a `graphic` node, read-only: the
 * drawing kept verbatim (`ext`) and, read from the parts, what Foli draws it from: a chart's
 * cached values (`chart`) or SmartArt's cached drawing (`drawing`, Word's `dsp:drawing`). A chart
 * or diagram whose part cannot be read stays opaque.
 */
import type { DocxPackage } from "../package.js";
import type { XmlElement } from "../xml.js";
import { A, elements, integer, R, textOf } from "./ooxml.js";
import { theme } from "./parts.js";
import { floatOf, WP } from "./pictures.js";
import { sourceOf } from "./properties.js";
import { adjustOf, customOf, shapeFill, shapeLine } from "./shapes.js";
import {
  colorOf,
  descendant,
  emu,
  firstColor,
  kid,
  plain,
  type TextBoxContext,
  themeColors,
} from "./textboxes.js";

type Json = Record<string, unknown>;

/** @internal */
export const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
/** @internal */
export const DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const ADEC = "http://schemas.microsoft.com/office/drawing/2017/decorative";
const MAX_POINTS = 4096;
const MAX_SERIES = 255;

/**
 * What reading a graphic needs: the part's relationships (charts and diagrams are other parts)
 * and the package (their XML, the theme).
 * @internal
 */
export interface GraphicContext extends TextBoxContext {
  readonly pkg: DocxPackage;
  readonly relationship: (
    id: string,
  ) => { type: string; external: boolean; partName?: string } | undefined;
}

/** The root element of the part relationship `id` points to, if it is of `type` and readable. */
function partRoot(id: string | undefined, type: RegExp, context: GraphicContext) {
  const rel = id === undefined ? undefined : context.relationship(id);
  if (!rel || rel.external || !rel.partName || !type.test(rel.type)) return undefined;
  try {
    return context.pkg.xml(rel.partName).root;
  } catch {
    return undefined;
  }
}

/** The theme's minor (body) font, read once per package. */
const fonts = new WeakMap<DocxPackage, { minor?: string; major?: string }>();
function themeFont(context: GraphicContext, face: string | undefined): string | undefined {
  if (face && !face.startsWith("+")) return face.length <= 255 ? face : undefined;
  let found = fonts.get(context.pkg);
  if (!found) {
    found = {};
    try {
      const rel = context.pkg
        .relationships(context.pkg.mainDocument)
        .find((r) => /\/theme$/.test(r.type) && !r.external);
      const root = rel?.partName ? context.pkg.xml(rel.partName).root : undefined;
      const read = root ? theme(root, context) : undefined;
      if (read) found = { minor: read.fonts.minor.latin, major: read.fonts.major.latin };
    } catch {}
    fonts.set(context.pkg, found);
  }
  return face?.startsWith("+mj") ? found.major : found.minor;
}

/**
 * The `graphic` node's attributes for `drawing`; undefined for a drawing that is not a chart or
 * a diagram Foli reads (kept opaque).
 * @internal
 */
export function graphicAttrs(drawing: XmlElement, context: GraphicContext): Json | undefined {
  const frame = kid(drawing, WP, "inline") ?? kid(drawing, WP, "anchor");
  if (!frame || elements(drawing).length !== 1) return undefined;
  const float = frame.local === "anchor" ? floatOf(frame) : null;
  if (float === undefined) return undefined;
  const data = descendant(frame, A, "graphicData");
  const uri = plain(data, "uri");
  const extent = kid(frame, WP, "extent");
  const width = emu(plain(extent, "cx"));
  const height = emu(plain(extent, "cy"));
  if (width === undefined || height === undefined) return undefined;
  let drawn: Json;
  if (uri === CHART) {
    const ref = kid(data, CHART, "chart");
    const root = partRoot(ref && plainR(ref, "id"), /\/chart$/, context);
    if (!root || root.ns !== CHART || root.local !== "chartSpace") return undefined;
    drawn = { kind: "chart", chart: chartOf(root, context) };
  } else if (uri === DIAGRAM) {
    const ids = kid(data, DIAGRAM, "relIds");
    const dataRoot = partRoot(ids && plainR(ids, "dm"), /\/diagramData$/, context);
    if (!dataRoot) return undefined;
    // Word's cached drawing: named by the data part's `dsp:dataModelExt`, related to this part.
    const ext = descendant(dataRoot, DSP, "dataModelExt");
    const root = partRoot(plain(ext, "relId"), /\/diagramDrawing$/, context);
    const shapes = root && root.ns === DSP ? diagramShapes(root, context) : undefined;
    drawn = {
      kind: "smartArt",
      drawing: shapes ? { width, height, shapes } : null,
    };
  } else return undefined;
  const docPr = kid(frame, WP, "docPr");
  const alt = plain(docPr, "descr");
  const title = plain(docPr, "title");
  const decorative = plain(descendant(docPr, ADEC, "decorative"), "val");
  return {
    ...drawn,
    width,
    height,
    ...(float ? { float } : {}),
    ...(alt !== undefined ? { alt } : {}),
    ...(title !== undefined ? { title } : {}),
    ...(decorative === "1" || decorative === "true" ? { decorative: true } : {}),
    ext: sourceOf(context, drawing),
  };
}

/** The text of an element that may be missing. */
const textIn = (el: XmlElement | undefined) => (el ? textOf(el) : "");

const plainR = (el: XmlElement, local: string) =>
  el.attributes.find((a) => a.ns === R && a.local === local)?.value;

// ---------------------------------------------------------------- charts

const c = (el: XmlElement | undefined, local: string) => kid(el, CHART, local);
const val = (el: XmlElement | undefined) => plain(el, "val");
const on = (el: XmlElement | undefined, missing = false) => {
  if (!el) return missing;
  const v = val(el);
  return v === undefined || v === "1" || v === "true";
};

/** A cache's points (`c:pt idx`) as a list of `ptCount` values. */
function points<T>(cache: XmlElement | undefined, read: (v: string) => T): (T | null)[] {
  if (!cache) return [];
  const count = Math.min(integer(val(c(cache, "ptCount"))) ?? 0, MAX_POINTS);
  const out: (T | null)[] = Array.from({ length: count }, () => null);
  for (const pt of elements(cache).filter((e) => e.local === "pt")) {
    const idx = integer(plain(pt, "idx"));
    const v = c(pt, "v");
    if (idx === undefined || idx < 0 || idx >= MAX_POINTS || !v) continue;
    while (out.length <= idx) out.push(null);
    out[idx] = read(textOf(v));
  }
  return out;
}

const number = (v: string) => {
  const n = Number(v.trim());
  return Number.isFinite(n) ? n : null;
};

/** A data source's (`c:cat`, `c:val`, `c:xVal`…) numbers, cached or literal. */
function numbersOf(source: XmlElement | undefined): (number | null)[] {
  const ref = c(source, "numRef");
  return points(ref ? c(ref, "numCache") : c(source, "numLit"), number);
}

/** A data source's values as text (categories): strings, or numbers in their format. */
function labelsOf(source: XmlElement | undefined, lang: string | undefined): string[] {
  const str = c(source, "strRef") ?? c(source, "strLit");
  if (str) {
    const cache = c(str, "strCache") ?? str;
    return points(cache, (v) => v.slice(0, 1024)).map((v) => v ?? "");
  }
  const multi = c(source, "multiLvlStrRef");
  if (multi) {
    // Several levels of categories: the innermost, as Word's labels nearest the axis.
    const level = elements(c(multi, "multiLvlStrCache") ?? multi).find((e) => e.local === "lvl");
    return points(level, (v) => v.slice(0, 1024)).map((v) => v ?? "");
  }
  const ref = c(source, "numRef");
  const cache = ref ? c(ref, "numCache") : c(source, "numLit");
  const code = textIn(c(cache, "formatCode")) || "General";
  return points(cache, number).map((v) => (v === null ? "" : formatNumber(v, code, lang)));
}

/** A shape's properties' (`c:spPr`) fill: RRGGBB, null for none, undefined when not said. */
function fillColor(spPr: XmlElement | undefined, context: GraphicContext) {
  if (!spPr) return undefined;
  if (kid(spPr, A, "noFill")) return null;
  const solid = kid(spPr, A, "solidFill");
  if (solid) return colorOf(firstColor(solid), context) ?? undefined;
  const grad = kid(spPr, A, "gradFill");
  if (grad) return colorOf(firstColor(descendant(grad, A, "gs")), context) ?? undefined;
  return undefined;
}

/** A shape's properties' line (`a:ln`): its color and width, null for none. */
function lineOf(spPr: XmlElement | undefined, context: GraphicContext) {
  const ln = kid(spPr, A, "ln");
  if (!ln) return undefined;
  const color = fillColor(ln, context);
  if (color === null) return null;
  if (!color) return undefined;
  return { color, width: emu(plain(ln, "w")) ?? 9525 };
}

/** Text properties (`c:txPr` or `c:rich`'s first run) as a look: size, color, bold, italic. */
function lookOf(text: XmlElement | undefined, context: GraphicContext): Json {
  const p = kid(text, A, "p");
  const props = [kid(kid(p, A, "pPr"), A, "defRPr"), kid(kid(p, A, "r"), A, "rPr")];
  const out: Json = {};
  for (const rPr of props) {
    if (!rPr) continue;
    const size = integer(plain(rPr, "sz"));
    if (size !== undefined && size >= 100 && size <= 400_000) out.size = size;
    const color = fillColor(rPr, context);
    if (color) out.color = color;
    const b = plain(rPr, "b");
    if (b !== undefined) out.bold = b === "1" || b === "true";
    const i = plain(rPr, "i");
    if (i !== undefined) out.italic = i === "1" || i === "true";
  }
  // Defaults are left out.
  if (out.bold === false) delete out.bold;
  if (out.italic === false) delete out.italic;
  return out;
}

const DRAWN: Record<string, string> = {
  lineChart: "line",
  pieChart: "pie",
  doughnutChart: "doughnut",
  areaChart: "area",
  scatterChart: "scatter",
};
const SYMBOLS = new Set([
  "none",
  "circle",
  "square",
  "diamond",
  "triangle",
  "x",
  "star",
  "dash",
  "dot",
]);
/** Word's series colors when a chart part says none: the theme's accents in turn. */
const accent = (index: number, context: GraphicContext) =>
  themeColors(context)[`accent${(index % 6) + 1}`]?.toUpperCase();

/**
 * What a chart part (`c:chartSpace`) is drawn from: its kind, title, legend, categories, series
 * and axes, as cached, colors and fonts resolved.
 * @internal
 */
export function chartOf(space: XmlElement, context: GraphicContext): Json {
  const chart = c(space, "chart");
  const plot = c(chart, "plotArea");
  const lang = val(c(space, "lang"));
  const language =
    lang && /^[A-Za-z0-9]{1,8}(?:-[A-Za-z0-9]{1,8}){0,7}$/.test(lang) ? lang : undefined;
  const groups = plot
    ? elements(plot).filter((e) => e.ns === CHART && e.local.endsWith("Chart"))
    : [];
  const group = groups.length === 1 ? groups[0] : undefined;
  let type = "other";
  if (group?.local === "barChart") type = val(c(group, "barDir")) === "bar" ? "bar" : "column";
  else if (group && DRAWN[group.local]) type = DRAWN[group.local] as string;
  const serElements = group
    ? elements(group)
        .filter((e) => e.ns === CHART && e.local === "ser")
        .sort((a, b) => (integer(val(c(a, "order"))) ?? 0) - (integer(val(c(b, "order"))) ?? 0))
        .slice(0, MAX_SERIES)
    : [];
  const pie = type === "pie" || type === "doughnut";
  const vary = on(c(group, "varyColors"));
  const series = serElements.map((ser, i) => {
    const tx = c(ser, "tx");
    const strRef = c(tx, "strRef");
    const name = strRef
      ? (points(c(strRef, "strCache"), (v) => v)[0] ?? undefined)
      : c(tx, "v")
        ? textIn(c(tx, "v"))
        : undefined;
    const spPr = c(ser, "spPr");
    const index = integer(val(c(ser, "idx"))) ?? i;
    const values = numbersOf(c(ser, type === "scatter" ? "yVal" : "val"));
    const out: Json = {
      ...(name !== undefined ? { name: name.slice(0, 1024) } : {}),
      values,
    };
    if (type === "scatter") {
      const x = numbersOf(c(ser, "xVal"));
      // Text x values: Excel plots them at 1, 2, 3…
      out.x = x.length ? x : values.map((_, k) => k + 1);
    }
    const fill = fillColor(spPr, context);
    const line = lineOf(spPr, context);
    if (type === "line" || type === "scatter") {
      out.line =
        line === undefined ? { color: accent(index, context) ?? "4472C4", width: 28575 } : line;
      const marker = c(ser, "marker");
      const symbol = val(c(marker, "symbol"));
      out.marker =
        symbol && SYMBOLS.has(symbol)
          ? symbol
          : marker
            ? "circle"
            : type === "scatter"
              ? "circle"
              : "none";
      const size = integer(val(c(marker, "size")));
      if (size !== undefined && size >= 2 && size <= 72) out.markerSize = size;
      const markerFill = fillColor(c(marker, "spPr"), context);
      out.color =
        markerFill === undefined
          ? line
            ? line.color
            : (accent(index, context) ?? null)
          : markerFill;
      if (on(c(ser, "smooth"))) out.smooth = true;
    } else {
      out.color = fill === undefined ? (accent(index, context) ?? null) : fill;
      if (line) out.line = line;
    }
    if (pie) {
      const colors: (string | null)[] = values.map((_, k) =>
        vary ? (accent(k, context) ?? null) : (out.color as string | null),
      );
      for (const dPt of elements(ser).filter((e) => e.local === "dPt")) {
        const k = integer(val(c(dPt, "idx")));
        const color = fillColor(c(dPt, "spPr"), context);
        if (k !== undefined && k >= 0 && k < colors.length && color !== undefined)
          colors[k] = color;
      }
      out.colors = colors;
    }
    return out;
  });
  const result: Json = { type, series: type === "other" ? [] : series };
  if (group && type !== "other" && type !== "scatter" && !pie) {
    const grouping = val(c(group, "grouping"));
    if (grouping === "stacked" || grouping === "percentStacked") result.grouping = grouping;
    else if (type === "column" || type === "bar") result.grouping = "clustered";
  }
  const categories = serElements.length ? labelsOf(c(serElements[0], "cat"), language) : [];
  if (categories.length && type !== "scatter" && type !== "other") result.categories = categories;
  // The title: its text, else (shown, not deleted) the only series' name or Word's "Chart Title".
  const titleEl = c(chart, "title");
  if (titleEl) {
    const rich = c(c(titleEl, "tx"), "rich");
    const text = rich
      ? elements(rich)
          .filter((p) => p.local === "p")
          .map((p) => descendantsText(p))
          .join("\n")
      : serElements.length === 1 && series[0]?.name !== undefined
        ? String(series[0].name)
        : "Chart Title";
    result.title = {
      text: text.slice(0, 4096),
      ...lookOf(c(titleEl, "txPr"), context),
      ...lookOf(rich, context),
    };
  } else if (
    !on(c(chart, "autoTitleDeleted")) &&
    serElements.length === 1 &&
    pie &&
    series[0]?.name
  )
    result.title = { text: String(series[0].name) };
  const legend = c(chart, "legend");
  if (legend) {
    const position = val(c(legend, "legendPos")) ?? "r";
    result.legend = {
      position: ["r", "l", "t", "b", "tr"].includes(position) ? position : "r",
      ...lookOf(c(legend, "txPr"), context),
    };
  }
  // Axes: the value axis's scale and format, the category axis's format; their text and lines.
  const axes = plot
    ? elements(plot).filter((e) => e.ns === CHART && /^(cat|val|date|ser)Ax$/.test(e.local))
    : [];
  if (axes.length && !pie && type !== "other") {
    const vertical = (ax: XmlElement) => ["l", "r"].includes(val(c(ax, "axPos")) ?? "");
    // The value axis: a scatter's y (on the left or right), a bar chart's horizontal one.
    const valueAxis =
      type === "scatter"
        ? axes.find((ax) => ax.local === "valAx" && vertical(ax))
        : axes.find((ax) => ax.local === "valAx");
    const categoryAxis = axes.find((ax) => ax !== valueAxis);
    const out: Json = { ...lookOf(c(valueAxis ?? categoryAxis, "txPr"), context) };
    const axisLine = lineOf(c(categoryAxis, "spPr"), context);
    out.line = axisLine ? axisLine.color : null;
    const grid = lineOf(c(c(valueAxis, "majorGridlines"), "spPr"), context);
    out.grid = !c(valueAxis, "majorGridlines") ? null : grid ? grid.color : "D9D9D9";
    const format = plain(c(valueAxis, "numFmt"), "formatCode");
    if (format && format !== "General") out.format = format.slice(0, 255);
    const categoryFormat = plain(c(categoryAxis, "numFmt"), "formatCode");
    if (categoryFormat && categoryFormat !== "General" && type === "scatter")
      out.categoryFormat = categoryFormat.slice(0, 255);
    const scaling = c(valueAxis, "scaling");
    for (const key of ["min", "max"] as const) {
      const n = number(val(c(scaling, key)) ?? "");
      if (n !== null && val(c(scaling, key)) !== undefined) out[key] = n;
    }
    const unit = number(val(c(valueAxis, "majorUnit")) ?? "");
    if (unit !== null && unit > 0 && val(c(valueAxis, "majorUnit")) !== undefined) out.unit = unit;
    if (valueAxis && on(c(valueAxis, "delete"))) out.hidden = true;
    result.axes = out;
  }
  // Data labels: values shown on a series (or the whole group).
  const labelled = [group, ...serElements]
    .map((e) => c(e, "dLbls"))
    .find((d) => on(c(d, "showVal")));
  if (labelled) {
    const format = plain(c(labelled, "numFmt"), "formatCode");
    result.labels = {
      ...lookOf(c(labelled, "txPr"), context),
      ...(format && format !== "General" ? { format: format.slice(0, 255) } : {}),
    };
  }
  const gap = integer(val(c(group, "gapWidth")));
  if (gap !== undefined && gap >= 0 && gap <= 500 && (type === "column" || type === "bar"))
    result.gap = gap;
  const overlap = integer(val(c(group, "overlap")));
  if (
    overlap !== undefined &&
    overlap >= -100 &&
    overlap <= 100 &&
    (type === "column" || type === "bar")
  )
    result.overlap = overlap;
  const angle = integer(val(c(group, "firstSliceAng")));
  if (angle !== undefined && angle >= 0 && angle <= 360 && pie) result.angle = angle;
  const hole = integer(val(c(group, "holeSize")));
  if (hole !== undefined && hole >= 1 && hole <= 90 && type === "doughnut") result.hole = hole;
  const spPr = c(space, "spPr");
  const fill = fillColor(spPr, context);
  if (fill !== undefined) result.fill = fill;
  const border = lineOf(spPr, context);
  if (border !== undefined) result.border = border ? border.color : null;
  const face = plain(descendant(c(space, "txPr"), A, "latin"), "typeface");
  const font = themeFont(context, face);
  if (font) result.font = font;
  if (language) result.lang = language;
  return result;
}

/** The text of an `a:p`: its runs' and fields' `a:t`, line breaks as new lines. */
function descendantsText(p: XmlElement): string {
  let out = "";
  for (const e of elements(p)) {
    if (e.local === "r" || e.local === "fld") out += textIn(kid(e, A, "t"));
    else if (e.local === "br") out += "\n";
  }
  return out;
}

/**
 * `value` as a number format code (Excel's) shows it, for the codes charts use: General, fixed
 * decimals (`0.0`), thousands (`#,##0`), percent (`0%`), and dates (`m/d/yyyy`, `mmm-yy`…).
 * Others as General. `lang` gives the decimal and group separators.
 * @internal
 */
export function formatNumber(value: number, code: string, lang?: string): string {
  const section = (code.split(";")[value < 0 && code.includes(";") ? 1 : 0] ?? "General").replace(
    /\[[^\]]*\]|"[^"]*"|\\./g,
    (m) => (m.startsWith('"') ? m.slice(1, -1) : m.startsWith("\\") ? m.slice(1) : ""),
  );
  const abs = value < 0 && code.includes(";") ? -value : value;
  if (/[dmy]/i.test(section) && !/^[#0.,%\s]*$/.test(section)) return formatDate(abs, section);
  const locale = lang ?? "en-US";
  const fixed = /0(?:\.(0+))?/.exec(section);
  if (!fixed || /General/i.test(section)) return general(value, locale);
  const decimals = fixed[1]?.length ?? 0;
  const percent = section.includes("%");
  const grouped = /#,##|0,0/.test(section);
  const text = new Intl.NumberFormat(locale, {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
    useGrouping: grouped,
  }).format(percent ? abs * 100 : abs);
  return section.replace(/[#0,.]+/, text);
}

/** General: up to eleven significant digits, no grouping, as Excel shows a number. */
function general(value: number, locale: string): string {
  if (value !== 0 && (Math.abs(value) >= 1e11 || Math.abs(value) < 1e-9)) {
    const [mantissa, exponent = "0"] = value.toExponential(5).split("e");
    const sign = exponent.startsWith("-") ? "-" : "+";
    return `${Number(mantissa)}E${sign}${exponent.replace(/^[+-]/, "").padStart(2, "0")}`;
  }
  return new Intl.NumberFormat(locale, { maximumSignificantDigits: 11, useGrouping: false }).format(
    value,
  );
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const FULL = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];

/** An Excel date serial (1900 system) in a date code's tokens. */
function formatDate(serial: number, code: string): string {
  const date = new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86_400_000));
  const y = date.getUTCFullYear();
  const m = date.getUTCMonth();
  const d = date.getUTCDate();
  return code.replace(/yyyy|yy|mmmm|mmm|mm|m|dd|d/gi, (t) => {
    switch (t.toLowerCase()) {
      case "yyyy":
        return String(y);
      case "yy":
        return String(y % 100).padStart(2, "0");
      case "mmmm":
        return FULL[m] as string;
      case "mmm":
        return MONTHS[m] as string;
      case "mm":
        return String(m + 1).padStart(2, "0");
      case "m":
        return String(m + 1);
      case "dd":
        return String(d).padStart(2, "0");
      default:
        return String(d);
    }
  });
}

// ---------------------------------------------------------------- SmartArt

const ALIGN: Record<string, string> = { l: "left", ctr: "center", r: "right", just: "justify" };
const ANCHOR: Record<string, string> = { t: "top", ctr: "center", b: "bottom" };

/** SmartArt's cached shapes (`dsp:drawing/dsp:spTree`), groups flattened. */
function diagramShapes(root: XmlElement, context: GraphicContext): Json[] | undefined {
  const tree = kid(root, DSP, "spTree");
  if (!tree) return undefined;
  const out: Json[] = [];
  const visit = (parent: XmlElement) => {
    for (const e of elements(parent)) {
      if (out.length >= 1000) return;
      if (e.ns === DSP && e.local === "grpSp") visit(e);
      else if (e.ns === DSP && e.local === "sp") {
        const shape = diagramShape(e, context);
        if (shape) out.push(shape);
      }
    }
  };
  visit(tree);
  return out;
}

/** A `dsp:sp` as the shape it draws: undefined when Foli cannot draw it (left out). */
function diagramShape(sp: XmlElement, context: GraphicContext): Json | undefined {
  const spPr = kid(sp, DSP, "spPr");
  const xfrm = kid(spPr, A, "xfrm");
  const off = kid(xfrm, A, "off");
  const ext = kid(xfrm, A, "ext");
  const x = integer(plain(off, "x"));
  const y = integer(plain(off, "y"));
  const width = emu(plain(ext, "cx"));
  const height = emu(plain(ext, "cy"));
  if (!spPr || x === undefined || y === undefined || width === undefined || height === undefined)
    return undefined;
  const prst = kid(spPr, A, "prstGeom");
  const cust = kid(spPr, A, "custGeom");
  const geometry = prst ? plain(prst, "prst") : cust ? "custom" : "rect";
  if (!geometry) return undefined;
  const adjust = prst ? adjustOf(prst) : null;
  const custom = cust ? customOf(cust) : null;
  if (adjust === undefined || custom === undefined) return undefined;
  const style = kid(sp, DSP, "style");
  const fill = shapeFill(spPr, style, context);
  const outline = shapeLine(spPr, style, context);
  const rot = integer(plain(xfrm, "rot")) ?? 0;
  const rotation = ((rot % 21_600_000) + 21_600_000) % 21_600_000;
  const flag = (local: string) => ["1", "true"].includes(plain(xfrm, local) ?? "");
  const shape: Json = {
    x,
    y,
    width,
    height,
    geometry,
    ...(adjust ? { adjust } : {}),
    ...(custom ? { custom } : {}),
    ...(rotation ? { rotation } : {}),
    ...(flag("flipH") ? { flipH: true } : {}),
    ...(flag("flipV") ? { flipV: true } : {}),
    fill: fill === "unknown" ? null : fill.fill,
    ...(fill !== "unknown" && fill.gradient ? { gradient: fill.gradient } : {}),
    outline: outline === "unknown" ? null : outline,
  };
  const body = kid(sp, DSP, "txBody");
  const fontRef = kid(style, A, "fontRef");
  const textColor = colorOf(firstColor(fontRef), context);
  const face = plain(fontRef, "idx") === "major" ? "+mj-lt" : "+mn-lt";
  const paragraphs: Json[] = [];
  for (const p of elements(body ?? sp).filter((e) => body && e.local === "p")) {
    const pPr = kid(p, A, "pPr");
    const runs: Json[] = [];
    for (const r of elements(p)) {
      if (r.local === "br") {
        runs.push({ text: "\n" });
        continue;
      }
      if (r.local !== "r" && r.local !== "fld") continue;
      const rPr = kid(r, A, "rPr");
      const text = textIn(kid(r, A, "t"));
      const size = integer(plain(rPr, "sz"));
      const color = fillColor(rPr, context) ?? textColor;
      runs.push({
        text: text.slice(0, 65_535),
        ...(size !== undefined && size >= 100 && size <= 400_000 ? { size } : {}),
        ...(["1", "true"].includes(plain(rPr, "b") ?? "") ? { bold: true } : {}),
        ...(["1", "true"].includes(plain(rPr, "i") ?? "") ? { italic: true } : {}),
        ...(color ? { color } : {}),
      });
    }
    if (!runs.some((r) => r.text)) continue;
    const align = ALIGN[plain(pPr, "algn") ?? "l"];
    const spacing = integer(plain(kid(kid(pPr, A, "lnSpc"), A, "spcPct"), "val"));
    const indent = emu(plain(pPr, "marL"));
    const bullet = plain(kid(pPr, A, "buChar"), "char");
    paragraphs.push({
      ...(align && align !== "left" ? { align } : {}),
      ...(spacing !== undefined && spacing >= 0 && spacing <= 13_200_000 ? { spacing } : {}),
      ...(indent ? { indent } : {}),
      ...(bullet && bullet.length <= 8 ? { bullet } : {}),
      runs,
    });
  }
  // A shape with nothing to show (a layout's spacer) is left out.
  if (shape.fill === null && shape.outline === null && !paragraphs.length) return undefined;
  if (paragraphs.length) {
    shape.text = paragraphs.slice(0, 1000);
    const bodyPr = kid(body, A, "bodyPr");
    const inset = {
      left: emu(plain(bodyPr, "lIns")) ?? 91_440,
      top: emu(plain(bodyPr, "tIns")) ?? 45_720,
      right: emu(plain(bodyPr, "rIns")) ?? 91_440,
      bottom: emu(plain(bodyPr, "bIns")) ?? 45_720,
    };
    shape.inset = inset;
    const anchor = ANCHOR[plain(bodyPr, "anchor") ?? "t"];
    if (anchor && anchor !== "top") shape.verticalAlign = anchor;
    const box = kid(sp, DSP, "txXfrm");
    const bx = integer(plain(kid(box, A, "off"), "x"));
    const by = integer(plain(kid(box, A, "off"), "y"));
    const bw = emu(plain(kid(box, A, "ext"), "cx"));
    const bh = emu(plain(kid(box, A, "ext"), "cy"));
    if (bx !== undefined && by !== undefined && bw !== undefined && bh !== undefined) {
      const turn = (((integer(plain(box, "rot")) ?? 0) % 21_600_000) + 21_600_000) % 21_600_000;
      shape.textBox = { x: bx, y: by, width: bw, height: bh, ...(turn ? { rotation: turn } : {}) };
    }
    const font = themeFont(context, plain(descendant(body, A, "latin"), "typeface") ?? face);
    if (font) shape.font = font;
  }
  return shape;
}
