/**
 * Charts and SmartArt (Phase 40, ADR-0022): a `w:drawing` whose graphic is a chart (`c:chart`
 * pointing to a chart part) or a diagram (`dgm:relIds`) becomes a `graphic` node, read-only: the
 * drawing kept verbatim (`ext`) and, read from the parts, what Foli draws it from: a chart's
 * cached values (`chart`) or SmartArt's cached drawing (`drawing`, Word's `dsp:drawing`). A chart
 * or diagram whose part cannot be read stays opaque.
 */
import { formatChartNumber, GEOMETRIES, themeSlot } from "@folijs/core/internal";
import { chartSource, groupOf, seriesOf } from "../chartsource.js";
import type { DocxPackage } from "../package.js";
import type { XmlElement } from "../xml.js";
import { A, elements, integer, R, textOf } from "./ooxml.js";
import { theme } from "./parts.js";
import { floatOf, WP } from "./pictures.js";
import { sourceOf } from "./properties.js";
import { Recorder } from "./report.js";
import { adjustOf, customOf, shapeFill, shapeLine } from "./shapes.js";
import {
  descendant,
  emu,
  firstColor,
  followsTheme,
  kid,
  linkUnder,
  type Paint,
  paintOf,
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

/** The part relationship `id` points to, if it is of `type` and readable: its name and root. */
function partOf(id: string | undefined, type: RegExp, context: GraphicContext) {
  const rel = id === undefined ? undefined : context.relationship(id);
  if (!rel || rel.external || !rel.partName || !type.test(rel.type)) return undefined;
  try {
    return { name: rel.partName, root: context.pkg.xml(rel.partName).root };
  } catch {
    return undefined;
  }
}

/**
 * What a package's chart and diagram parts were read as, once per part (several drawings may
 * name one), and how many chart values its graphics hold so far: a package may not make a
 * document of more than `PACKAGE_CELLS` (a hostile file repeating one big chart).
 */
// shortcut: the count is per package object, so reading one package's stories again (export)
// counts its charts again; 262 144 leaves room for that, a budget per import when one matters.
const read = new WeakMap<DocxPackage, { parts: Map<string, unknown>; cells: number }>();
const PACKAGE_CELLS = 262_144;
/** What one chart may hold (core's check says the same). */
const CHART_CELLS = 32_768;
function memo<T>(context: GraphicContext, name: string, make: () => T): T {
  let known = read.get(context.pkg);
  if (!known) {
    known = { parts: new Map(), cells: 0 };
    read.set(context.pkg, known);
  }
  if (!known.parts.has(name)) known.parts.set(name, make());
  return known.parts.get(name) as T;
}

/** A chart's values all told (series' values, x and colors, and categories). */
function cellsOf(chart: Json): number {
  let cells = (chart.categories as unknown[] | undefined)?.length ?? 0;
  cells += (chart.categoryValues as unknown[] | undefined)?.length ?? 0;
  for (const s of chart.series as Record<string, unknown[] | undefined>[])
    cells += (s.values?.length ?? 0) + (s.x?.length ?? 0) + (s.colors?.length ?? 0);
  return cells;
}

/** The theme's minor (body) font, read once per package. */
const fonts = new WeakMap<DocxPackage, { minor?: string; major?: string }>();
function themeFont(context: GraphicContext, face: string | undefined): string | undefined {
  if (face && !face.startsWith("+")) return face.length <= 255 ? face : undefined;
  if (!context.pkg) return undefined;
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

/** The link of a font a part takes from the theme (`+mj-lt`, or its body font where it names none). */
const fontLink = (context: GraphicContext, face: string | undefined): Json =>
  (face && !face.startsWith("+")) || context.ownColors
    ? {}
    : { fontTheme: face?.startsWith("+mj") ? "major" : "minor" };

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
    const part = partOf(ref && plainR(ref, "id"), /\/chart$/, context);
    const root = part?.root;
    if (!part || !root || root.ns !== CHART || root.local !== "chartSpace") return undefined;
    const placeholder = (from: Json): Json => ({
      type: "other",
      series: [],
      ...(from.title ? { title: from.title } : {}),
    });
    // Past what a chart may hold: its placeholder (its title), kept instead of what was read.
    let chart = memo(context, part.name, () => {
      // An override of the theme, or a color mapping, of the part's own: its colors are not the
      // document's theme's, whose changes it does not follow.
      const own =
        !!c(root, "clrMapOvr")?.attributes.some(
          (a) => !a.prefix && a.value !== a.local && themeSlot(a.local) !== a.value,
        ) || context.pkg.relationships(part.name).some((r) => /\/themeOverride$/.test(r.type));
      const got = chartOf(root, own ? { ...context, ownColors: true } : context);
      if (got.type !== "other") Object.assign(got, dataOf(root, part.name, context));
      return cellsOf(got) > CHART_CELLS ? placeholder(got) : got;
    });
    // Past what the package's charts may hold together: placeholders too.
    const budget = read.get(context.pkg) as { cells: number };
    const cells = cellsOf(chart);
    if (budget.cells + cells > PACKAGE_CELLS) chart = placeholder(chart);
    else budget.cells += cells;
    drawn = { kind: "chart", chart };
  } else if (uri === DIAGRAM) {
    const ids = kid(data, DIAGRAM, "relIds");
    const dataPart = partOf(ids && plainR(ids, "dm"), /\/diagramData$/, context);
    if (!dataPart) return undefined;
    // Word's cached drawing: named by the data part's `dsp:dataModelExt`, related to this part.
    const ext = descendant(dataPart.root, DSP, "dataModelExt");
    const part = partOf(plain(ext, "relId"), /\/diagramDrawing$/, context);
    const root = part?.root;
    const shapes =
      part && root && root.ns === DSP
        ? memo(context, part.name, () => diagramShapes(root, context))
        : undefined;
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

/**
 * Where a chart's data is (ADR-0025): `data` (whether Foli edits it), the values' number format
 * and, for categories that are numbers or dates, their numbers and format.
 */
function dataOf(space: XmlElement, name: string, context: GraphicContext): Json {
  const { pkg } = context;
  const { kind } = chartSource(space, pkg.relationships(name), (n) => !!pkg.part(n));
  const group = groupOf(space);
  const first = group ? seriesOf(group)[0] : undefined;
  const scatter = group?.local === "scatterChart";
  const code = (source: XmlElement | undefined) =>
    textIn(c(c(c(source, "numRef"), "numCache"), "formatCode")).slice(0, 255) || "General";
  const out: Json = { data: kind, format: code(c(first, scatter ? "yVal" : "val")) };
  const cat = c(first, "cat");
  if (!scatter && c(cat, "numRef")) {
    out.categoryValues = numbersOf(cat);
    out.categoryFormat = code(cat);
  }
  return out;
}

/**
 * A chart part's data and title as import reads them: export writes a chart back only when its
 * model says other than this (its colors and fonts are left out of the comparison).
 * @internal
 */
export function chartAsRead(space: XmlElement, pkg: DocxPackage | undefined): Json {
  const context = {
    source: "",
    report: new Recorder(),
    pkg,
    colors: pkg ? undefined : {},
    relationship: () => undefined,
  } as unknown as GraphicContext;
  const out = chartOf(space, context);
  const group = groupOf(space);
  const cat = c(group ? seriesOf(group)[0] : undefined, "cat");
  if (out.type !== "scatter" && c(cat, "numRef")) out.categoryValues = numbersOf(cat);
  return out;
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
  const pts = cache ? elements(cache).filter((e) => e.local === "pt") : [];
  // No point at all: nothing (a count alone makes no values).
  if (!cache || !pts.length) return [];
  const count = Math.min(integer(val(c(cache, "ptCount"))) ?? 0, MAX_POINTS);
  const out: (T | null)[] = Array.from({ length: count }, () => null);
  // Up to the last point the cache holds (a count past it adds nothing drawn).
  let last = -1;
  for (const pt of pts) {
    const idx = integer(plain(pt, "idx"));
    if (idx !== undefined && idx < MAX_POINTS && idx > last) last = idx;
  }
  out.length = Math.min(out.length, last + 1);
  for (const pt of pts) {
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
function labelsOf(
  source: XmlElement | undefined,
  lang: string | undefined,
  axisFormat?: string,
): string[] {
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
  const code = axisFormat ?? (textIn(c(cache, "formatCode")) || "General");
  return points(cache, number).map((v) => (v === null ? "" : formatChartNumber(v, code, lang)));
}

/** A shape's properties' (`c:spPr`) fill: its color, null for none, undefined when not said. */
function fillColor(spPr: XmlElement | undefined, context: GraphicContext) {
  if (!spPr) return undefined;
  if (kid(spPr, A, "noFill")) return null;
  const solid = kid(spPr, A, "solidFill");
  if (solid) return paintOf(firstColor(solid), context);
  const grad = kid(spPr, A, "gradFill");
  if (grad) return paintOf(firstColor(descendant(grad, A, "gs")), context);
  return undefined;
}

/** A shape's properties' line (`a:ln`): its color and width, null for none. */
function lineOf(spPr: XmlElement | undefined, context: GraphicContext) {
  const ln = kid(spPr, A, "ln");
  if (!ln) return undefined;
  const color = fillColor(ln, context);
  if (color === null) return null;
  if (!color) return undefined;
  return { ...color, width: emu(plain(ln, "w")) ?? 9525 };
}

/** Text properties (`c:txPr` or `c:rich`'s first run) as a look: size, color, bold, italic. */
function lookOf(
  text: XmlElement | undefined,
  context: GraphicContext,
  /** Text whose own look comes over `text`'s. */
  over?: XmlElement,
): Json {
  const props = [text, over].flatMap((from) => {
    const p = kid(from, A, "p");
    return [kid(kid(p, A, "pPr"), A, "defRPr"), kid(kid(p, A, "r"), A, "rPr")];
  });
  const out: Json = {};
  for (const rPr of props) {
    if (!rPr) continue;
    const size = integer(plain(rPr, "sz"));
    if (size !== undefined && size >= 100 && size <= 400_000) out.size = size;
    const color = fillColor(rPr, context);
    if (color) {
      delete out.theme;
      Object.assign(out, color);
    }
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
function accent(index: number, context: GraphicContext): Paint | undefined {
  const name = `accent${(index % 6) + 1}`;
  const color = themeColors(context)[name]?.toUpperCase();
  return color
    ? { color, ...(followsTheme(context) ? { theme: { color: name } } : {}) }
    : undefined;
}

/**
 * What a chart part (`c:chartSpace`) is drawn from: its kind, title, legend, categories, series
 * and axes, as cached, colors and fonts resolved.
 * @internal
 */
export function chartOf(space: XmlElement, context: GraphicContext): Json {
  const chart = c(space, "chart");
  const plot = c(chart, "plotArea");
  const lang = val(c(space, "lang"));
  // A tag `Intl` takes (it throws on others, `a` or `root`), as core's check wants it.
  let language: string | undefined;
  try {
    if (lang && /^[A-Za-z0-9]{1,8}(?:-[A-Za-z0-9]{1,8}){0,7}$/.test(lang))
      language = Intl.getCanonicalLocales(lang)[0];
  } catch {}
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
  // Read until the chart holds what one may (`CHART_CELLS`): past it, its placeholder.
  let cells = 0;
  let over = false;
  const series = serElements.map((ser, i) => {
    if (over) return { values: [] };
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
    const paint = (color: Paint | null | undefined) =>
      Object.assign(out, { color: color?.color ?? null }, linkUnder("theme", color));
    if (type === "line" || type === "scatter") {
      out.line =
        line === undefined
          ? { ...(accent(index, context) ?? { color: "4472C4" }), width: 28575 }
          : line;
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
      paint(markerFill === undefined ? (line ? line : accent(index, context)) : markerFill);
      if (on(c(ser, "smooth"))) out.smooth = true;
    } else {
      paint(fill === undefined ? accent(index, context) : fill);
      if (line) out.line = line;
    }
    if (pie) {
      const own = out.color == null ? null : (out as unknown as Paint);
      const colors: (Paint | null)[] = values.map((_, k) =>
        vary ? (accent(k, context) ?? null) : own,
      );
      for (const dPt of elements(ser).filter((e) => e.local === "dPt")) {
        const k = integer(val(c(dPt, "idx")));
        const color = fillColor(c(dPt, "spPr"), context);
        if (k !== undefined && k >= 0 && k < colors.length && color !== undefined)
          colors[k] = color;
      }
      out.colors = colors.map((color) => color?.color ?? null);
      if (colors.some((color) => color?.theme))
        out.colorsTheme = colors.map((color) => color?.theme ?? null);
    }
    cells += cellsOf({ series: [out] });
    if (cells > CHART_CELLS) over = true;
    return out;
  });
  if (over) type = "other";
  const result: Json = { type, series: type === "other" ? [] : series };
  if (group && type !== "other" && type !== "scatter" && !pie) {
    const grouping = val(c(group, "grouping"));
    if (grouping === "stacked" || grouping === "percentStacked") result.grouping = grouping;
    else if (type === "column" || type === "bar") result.grouping = "clustered";
  }
  const axes = plot
    ? elements(plot).filter((e) => e.ns === CHART && /^(cat|val|date|ser)Ax$/.test(e.local))
    : [];
  // A category axis's own number format (not linked to the data's) is what its labels show.
  const ownFormat = axes
    .filter((ax) => ax.local === "catAx" || ax.local === "dateAx")
    .map((ax) => c(ax, "numFmt"))
    .find((f) => f && ["0", "false"].includes(plain(f, "sourceLinked") ?? ""));
  const categories = serElements.length
    ? labelsOf(c(serElements[0], "cat"), language, plain(ownFormat, "formatCode")?.slice(0, 255))
    : [];
  if (categories.length && type !== "scatter" && type !== "other") result.categories = categories;
  // The title: its text (typed, or a cell's), else Word's own (`auto`): the only series' name,
  // or "Chart Title" for an empty title over several; none when not shown or deleted.
  const titleEl = c(chart, "title");
  const only = serElements.length === 1 ? series[0]?.name : undefined;
  if (titleEl) {
    const tx = c(titleEl, "tx");
    const rich = c(tx, "rich");
    const linked = c(c(tx, "strRef"), "strCache");
    const own = rich
      ? elements(rich)
          .filter((p) => p.local === "p")
          .map((p) => descendantsText(p))
          .join("\n")
      : linked
        ? (points(linked, (v) => v)[0] ?? "")
        : undefined;
    result.title = {
      text: (own ?? (only !== undefined ? String(only) : "Chart Title")).slice(0, 4096),
      ...(own === undefined ? { auto: true } : {}),
      ...lookOf(c(titleEl, "txPr"), context, rich),
    };
  } else if (!on(c(chart, "autoTitleDeleted")) && only)
    result.title = { text: String(only).slice(0, 4096), auto: true };
  const legend = c(chart, "legend");
  if (legend) {
    const position = val(c(legend, "legendPos")) ?? "r";
    result.legend = {
      position: ["r", "l", "t", "b", "tr"].includes(position) ? position : "r",
      ...lookOf(c(legend, "txPr"), context),
    };
  }
  // Axes: the value axis's scale and format, the category axis's format; their text and lines.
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
    Object.assign(out, linkUnder("lineTheme", axisLine));
    const grid = lineOf(c(c(valueAxis, "majorGridlines"), "spPr"), context);
    // Gridlines: none without the element or with a line of no fill; Word's gray when unsaid.
    out.grid = !c(valueAxis, "majorGridlines") || grid === null ? null : (grid?.color ?? "D9D9D9");
    if (out.grid) Object.assign(out, linkUnder("gridTheme", grid));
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
    if (categoryAxis && on(c(categoryAxis, "delete"))) out.categoryHidden = true;
    result.axes = out;
  }
  // Data labels: values shown on a series, by its own labels or else its group's.
  const groupLabels = c(group, "dLbls");
  const labelled = serElements
    .map((ser) => c(ser, "dLbls") ?? groupLabels)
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
  if (fill !== undefined) result.fill = fill?.color ?? null;
  Object.assign(result, linkUnder("fillTheme", fill));
  const border = lineOf(spPr, context);
  if (border !== undefined) result.border = border ? border.color : null;
  Object.assign(result, linkUnder("borderTheme", border));
  const face = plain(descendant(c(space, "txPr"), A, "latin"), "typeface");
  const font = themeFont(context, face);
  if (font) Object.assign(result, { font }, fontLink(context, face));
  if (language) result.lang = language;
  if (over) return { type: "other", series: [], ...(result.title ? { title: result.title } : {}) };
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
  const named = prst ? plain(prst, "prst") : cust ? "custom" : "rect";
  // A preset DrawingML does not name: its box (as Phase 34 draws a preset it lacks).
  const geometry = named && GEOMETRIES.includes(named) ? named : "rect";
  const adjust = prst && geometry === named ? adjustOf(prst) : null;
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
    ...(fill !== "unknown" && fill.fillTheme ? { fillTheme: fill.fillTheme } : {}),
    ...(fill !== "unknown" && fill.gradient ? { gradient: fill.gradient } : {}),
    outline: outline === "unknown" ? null : outline,
  };
  const body = kid(sp, DSP, "txBody");
  const fontRef = kid(style, A, "fontRef");
  const textColor = paintOf(firstColor(fontRef), context);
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
      if (runs.length >= 1000) break;
      runs.push({
        text: text.slice(0, 65_535),
        ...(size !== undefined && size >= 100 && size <= 400_000 ? { size } : {}),
        ...(["1", "true"].includes(plain(rPr, "b") ?? "") ? { bold: true } : {}),
        ...(["1", "true"].includes(plain(rPr, "i") ?? "") ? { italic: true } : {}),
        ...color,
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
    const typeface = plain(descendant(body, A, "latin"), "typeface") ?? face;
    const font = themeFont(context, typeface);
    if (font) Object.assign(shape, { font }, fontLink(context, typeface));
  }
  return shape;
}
