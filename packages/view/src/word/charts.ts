/**
 * Charts drawn (40.2, ADR-0022): a `graphic`'s `chart` (its cached values, as `@folijs/docx` read
 * them) as SVG in its box, laid out as Word's default chart style lays it out: the title at the
 * top, the legend at its side, the plot area the rest; an axis scaled as Excel scales it. Column,
 * bar, line, area (clustered, stacked, 100% stacked), pie, doughnut and scatter; the rest is a
 * placeholder (`graphics.ts`).
 */

import { formatChartNumber } from "@folijs/core/internal";

const SVG = "http://www.w3.org/2000/svg";
const PX_PER_PT = 96 / 72;
/** Word's default chart text and lines (its style 201): dark gray text, light gray lines. */
const TEXT = "595959";
const LINE = "D9D9D9";
/** The chart area's inner margin, in px (Word's 5 pt or so). */
const PAD = 7;

interface Look {
  size?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
}
interface Series {
  name?: string;
  values: (number | null)[];
  x?: (number | null)[];
  color?: string | null;
  colors?: (string | null)[];
  line?: { color: string; width: number } | null;
  marker?: string;
  markerSize?: number;
  smooth?: boolean;
}
/**
 * A chart as the model holds it (core's `checkChart`).
 * @internal
 */
export interface Chart {
  type: string;
  grouping?: string;
  title?: Look & { text: string };
  legend?: Look & { position: string };
  categories?: string[];
  series: Series[];
  axes?: Look & {
    line?: string | null;
    grid?: string | null;
    format?: string;
    categoryFormat?: string;
    min?: number;
    max?: number;
    unit?: number;
    hidden?: boolean;
    categoryHidden?: boolean;
  };
  labels?: Look & { format?: string };
  gap?: number;
  overlap?: number;
  angle?: number;
  hole?: number;
  fill?: string | null;
  border?: string | null;
  font?: string;
  lang?: string;
}

/**
 * The kinds Foli draws.
 * @internal
 */
export const DRAWN_CHARTS = new Set([
  "column",
  "bar",
  "line",
  "pie",
  "doughnut",
  "area",
  "scatter",
]);

const el = (doc: Document, name: string, attrs: Record<string, string | number> = {}) => {
  const e = doc.createElementNS(SVG, name);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  return e;
};

/** A text's size in px from DrawingML's hundredths of a point (Word's chart default: 9 pt). */
const px = (look: Look | undefined, fallback = 900) => ((look?.size ?? fallback) / 100) * PX_PER_PT;

let context: CanvasRenderingContext2D | null | undefined;
/**
 * A text's width in px in `font`, measured by a canvas (estimated where there is none).
 * @internal
 */
export function measure(
  text: string,
  size: number,
  font: string | undefined,
  bold = false,
): number {
  if (context === undefined) {
    try {
      context = globalThis.document?.createElement("canvas").getContext("2d") ?? null;
    } catch {
      context = null;
    }
  }
  if (!context) return text.length * size * 0.5;
  const face = font?.replace(/["\\;]/g, "");
  context.font = `${bold ? "bold " : ""}${size}px ${face ? `"${face}", ` : ""}sans-serif`;
  return context.measureText(text).width;
}

/** `text` cut to `width` px with an ellipsis, as Word cuts a label too long for its room. */
function fit(text: string, width: number, size: number, font: string | undefined): string {
  if (measure(text, size, font) <= width) return text;
  let cut = [...text];
  // Halving, then one by one: a 1024-character label is cut in a few measures.
  while (cut.length > 1 && measure(`${cut.join("")}…`, size, font) > width * 2)
    cut = cut.slice(0, Math.ceil(cut.length / 2));
  while (cut.length > 1 && measure(`${cut.join("")}…`, size, font) > width) cut.pop();
  return `${cut.join("")}…`;
}

/** An SVG text: `anchor` start, middle or end at x; `y` its middle. */
function text(
  doc: Document,
  value: string,
  x: number,
  y: number,
  look: Look | undefined,
  chart: Chart,
  size: number,
  anchor = "middle",
  turn = 0,
): SVGElement {
  const t = el(doc, "text", {
    x,
    y,
    "text-anchor": anchor,
    "dominant-baseline": "central",
    "font-size": size,
    fill: `#${look?.color ?? TEXT}`,
    ...(look?.bold ? { "font-weight": "bold" } : {}),
    ...(look?.italic ? { "font-style": "italic" } : {}),
    ...(chart.font ? { "font-family": chart.font } : {}),
    ...(turn ? { transform: `rotate(${turn} ${x} ${y})` } : {}),
  });
  t.textContent = value;
  return t;
}

/** A number a chart can scale and subtract: finite, within ±1e300. */
const bounded = (v: number) => (Number.isFinite(v) ? Math.min(Math.max(v, -1e300), 1e300) : 0);

/**
 * A nice axis: from `min` to `max` by `unit`, Excel's automatic scale for the data's range: from
 * zero, unless the data sits far from it (its range under a sixth of its largest value), up to the
 * first unit of 1, 2 or 5 times a power of ten above the data and a twentieth of its range, in ten
 * intervals at most, each `spacing` px at least. A file's own `min`, `max` and `unit` are taken
 * when they make an axis (a range, a thousand units at most).
 * @internal
 */
export function scale(
  low: number,
  high: number,
  length: number,
  spacing: number,
  fixed: { min?: number; max?: number; unit?: number } = {},
): { min: number; max: number; unit: number } {
  low = bounded(low);
  high = bounded(high);
  const own = (v: number | undefined) =>
    v !== undefined && Number.isFinite(v) ? bounded(v) : undefined;
  let fmin = own(fixed.min);
  let fmax = own(fixed.max);
  const wide = (a: number, b: number) => b - a > Math.max(Math.abs(a), Math.abs(b)) * 1e-12;
  if (fmin !== undefined && fmax !== undefined && !wide(fmin, fmax)) {
    fmin = undefined;
    fmax = undefined;
  }
  // Excel's automatic ends: zero, unless all the data is far from it.
  const near = (a: number, b: number) => Math.abs(b - a) < Math.max(Math.abs(a), Math.abs(b)) / 6;
  const autoLo = low >= 0 ? (high > low && near(low, high) ? low : 0) : low;
  const autoHi = high <= 0 ? (low < high && near(low, high) ? high : 0) : high;
  const lo = fmin ?? autoLo;
  let hi = fmax ?? autoHi;
  if (!wide(lo, hi)) hi = lo + (Math.abs(lo) || 1);
  const range = hi - lo;
  if (!Number.isFinite(range) || range <= 0) return { min: 0, max: 1, unit: 1 };
  const funit = own(fixed.unit);
  const unitOk = funit !== undefined && funit > 0 && range / funit <= 1000;
  const first = Math.min(Math.max(Math.floor(Math.log10(range)) - 2, -300), 300);
  for (let exp = first; exp < first + 30; exp++) {
    for (const step of [1, 2, 5]) {
      const unit = unitOk ? (funit as number) : step * 10 ** exp;
      // Excel leaves a twentieth of the range beyond the data (none at a zero end).
      const max = fmax ?? (autoHi === 0 ? 0 : Math.ceil((hi + range * 0.05) / unit - 1e-9) * unit);
      const min = fmin ?? (autoLo === 0 ? 0 : Math.floor((lo - range * 0.05) / unit + 1e-9) * unit);
      const count = Math.floor((max - min) / unit + 1e-9);
      if (unitOk || (count > 0 && length / count >= spacing && count <= 10)) {
        const top = Math.max(max, min + unit);
        return Number.isFinite(top) ? { min, max: top, unit } : { min: 0, max: 1, unit: 1 };
      }
    }
  }
  return { min: lo, max: hi, unit: range };
}

/** An axis's marks from `min` to `max` by `unit`: a thousand at most. */
const ticks = (s: { min: number; max: number; unit: number }) =>
  Array.from(
    { length: Math.min(Math.floor((s.max - s.min) / s.unit + 1e-9) + 1, 1001) },
    (_, i) => s.min + i * s.unit,
  );

/** The series' values as drawn: stacked ones summed, 100% ones as fractions of their sums. */
function stacked(chart: Chart): { base: number[][]; top: number[][]; low: number; high: number } {
  const count = Math.max(...chart.series.map((s) => s.values.length), 0);
  const stack = chart.grouping === "stacked" || chart.grouping === "percentStacked";
  const sums = Array.from({ length: count }, (_, i) =>
    chart.series.reduce((sum, s) => sum + Math.abs(bounded(s.values[i] ?? 0)), 0),
  );
  const base: number[][] = [];
  const top: number[][] = [];
  const positive = Array(count).fill(0);
  const negative = Array(count).fill(0);
  // From the values there are (an empty cell is none): Excel's zoom looks at them.
  let low = Number.POSITIVE_INFINITY;
  let high = Number.NEGATIVE_INFINITY;
  for (const s of chart.series) {
    const b: number[] = [];
    const t: number[] = [];
    for (let i = 0; i < count; i++) {
      let v = bounded(s.values[i] ?? 0);
      if (chart.grouping === "percentStacked") v = sums[i] ? v / (sums[i] as number) : 0;
      if (stack) {
        const from = v >= 0 ? positive[i] : negative[i];
        b.push(from);
        t.push(from + v);
        if (v >= 0) positive[i] += v;
        else negative[i] += v;
      } else {
        b.push(0);
        t.push(v);
      }
      if (s.values[i] != null) {
        low = Math.min(low, t[i] as number, stack ? (b[i] as number) : (t[i] as number));
        high = Math.max(high, t[i] as number, stack ? (b[i] as number) : (t[i] as number));
      }
    }
    base.push(b);
    top.push(t);
  }
  return Number.isFinite(low) && Number.isFinite(high)
    ? { base, top, low, high }
    : { base, top, low: 0, high: 0 };
}

/** A series' color: its fill, else its line's. */
const colorOf = (s: Series, fallback = "4472C4") => s.color ?? s.line?.color ?? fallback;

/** A marker (`c:symbol`) at x, y. */
function marker(doc: Document, s: Series, x: number, y: number): SVGElement | null {
  const kind = s.marker ?? "none";
  if (kind === "none") return null;
  const r = ((s.markerSize ?? 5) * PX_PER_PT) / 2;
  const fill = `#${colorOf(s)}`;
  const stroke = { stroke: `#${s.line?.color ?? colorOf(s)}`, "stroke-width": 0.75 * PX_PER_PT };
  switch (kind) {
    case "square":
      return el(doc, "rect", { x: x - r, y: y - r, width: 2 * r, height: 2 * r, fill, ...stroke });
    case "diamond":
      return el(doc, "path", {
        d: `M${x} ${y - r}L${x + r} ${y}L${x} ${y + r}L${x - r} ${y}Z`,
        fill,
        ...stroke,
      });
    case "triangle":
      return el(doc, "path", {
        d: `M${x} ${y - r}L${x + r} ${y + r}L${x - r} ${y + r}Z`,
        fill,
        ...stroke,
      });
    case "x":
    case "star":
    case "dash":
    case "dot":
      return el(doc, "circle", { cx: x, cy: y, r: kind === "dot" ? r / 2 : r, fill, ...stroke });
    default:
      return el(doc, "circle", { cx: x, cy: y, r, fill, ...stroke });
  }
}

/** A polyline's path, smoothed (Catmull-Rom as Bézier curves) when `smooth`. */
function linePath(points: [number, number][], smooth: boolean): string {
  if (!points.length) return "";
  const [first, ...rest] = points;
  let d = `M${first?.[0]} ${first?.[1]}`;
  if (!smooth || points.length < 3) return d + rest.map(([x, y]) => `L${x} ${y}`).join("");
  for (let i = 0; i < points.length - 1; i++) {
    const p0 = points[Math.max(i - 1, 0)] as [number, number];
    const p1 = points[i] as [number, number];
    const p2 = points[i + 1] as [number, number];
    const p3 = points[Math.min(i + 2, points.length - 1)] as [number, number];
    const c1 = [p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6];
    const c2 = [p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6];
    d += `C${c1[0]} ${c1[1]} ${c2[0]} ${c2[1]} ${p2[0]} ${p2[1]}`;
  }
  return d;
}

/** Category labels in `band` px each: on lines of their words, else turned 45° when too wide. */
function categoryLines(labels: string[], band: number, size: number, font?: string) {
  const fits = labels.every((l) => measure(l, size, font) <= band - 2);
  if (fits) return { lines: labels.map((l) => [l]), turn: false };
  const wrapped = labels.map((label) => {
    const out: string[] = [];
    for (const word of label.split(/\s+/)) {
      const last = out[out.length - 1];
      if (last !== undefined && measure(`${last} ${word}`, size, font) <= band - 2)
        out[out.length - 1] = `${last} ${word}`;
      else out.push(word);
    }
    return out;
  });
  // A word may fill its band (Word wraps "Category 1" in a narrow chart rather than turn it);
  // a label of one word too wide (a date) is turned.
  const wraps = wrapped.every(
    (lines) =>
      (lines.length > 1 && lines.every((l) => measure(l, size, font) <= band * 1.1)) ||
      lines.every((l) => measure(l, size, font) <= band - 2),
  );
  return wraps ? { lines: wrapped, turn: false } : { lines: labels.map((l) => [l]), turn: true };
}

/**
 * The SVG drawing of `chart` in a `w` by `h` px box.
 * @internal
 */
export function chartSvg(chart: Chart, w: number, h: number, doc: Document): SVGSVGElement {
  const svg = el(doc, "svg", {
    width: w,
    height: h,
    "aria-hidden": "true",
    focusable: "false",
  }) as SVGSVGElement;
  const fill = chart.fill === undefined ? "FFFFFF" : chart.fill;
  const border = chart.border === undefined ? LINE : chart.border;
  svg.append(
    el(doc, "rect", {
      x: 0.5,
      y: 0.5,
      width: Math.max(w - 1, 0),
      height: Math.max(h - 1, 0),
      fill: fill ? `#${fill}` : "none",
      stroke: border ? `#${border}` : "none",
      "stroke-width": 0.75 * PX_PER_PT,
    }),
  );
  let top = PAD;
  let bottom = h - PAD;
  let left = PAD;
  let right = w - PAD;
  // The title, at the top in the middle.
  if (chart.title?.text) {
    const size = px(chart.title, 1400);
    const lines = chart.title.text.split("\n");
    lines.forEach((line, i) => {
      svg.append(text(doc, line, w / 2, top + size * (0.7 + i * 1.2), chart.title, chart, size));
    });
    // Word's title block: its lines and about a line's worth below them.
    top += size * (1.2 * lines.length + 0.35);
  }
  const pie = chart.type === "pie" || chart.type === "doughnut";
  const bar = chart.type === "bar";
  // Legend entries: the series (a pie's: its categories), a bar chart's last first as Word does.
  if (chart.legend) {
    const size = px(chart.legend);
    const key = size * 0.6;
    const lineKey = chart.type === "line" || chart.type === "scatter";
    const keyWidth = lineKey ? size * 2 : key;
    const entries = pie
      ? (chart.categories ?? []).map((name, i) => ({
          name,
          color: chart.series[0]?.colors?.[i] ?? colorOf(chart.series[0] ?? { values: [] }),
          series: undefined as Series | undefined,
        }))
      : chart.series.map((s, i) => ({
          name: s.name ?? `Series${i + 1}`,
          color: colorOf(s),
          series: s,
        }));
    if (bar) entries.reverse();
    const position = chart.legend.position;
    // A name no longer than its room: a third of the chart beside it, its width above or below.
    const side = position === "r" || position === "l" || position === "tr";
    const room = Math.max((side ? w / 3 : w - 2 * PAD) - keyWidth - size * 0.3, size);
    for (const e of entries) e.name = fit(e.name, room, size, chart.font);
    const widths = entries.map((e) => keyWidth + size * 0.3 + measure(e.name, size, chart.font));
    const gap = size * 0.8;
    const drawEntry = (e: (typeof entries)[number], x: number, y: number) => {
      if (lineKey && e.series) {
        svg.append(
          el(doc, "line", {
            x1: x,
            y1: y,
            x2: x + keyWidth,
            y2: y,
            stroke: `#${e.series.line?.color ?? e.color}`,
            "stroke-width": ((e.series.line?.width ?? 28575) / 12700) * PX_PER_PT,
          }),
        );
        const m = marker(doc, e.series, x + keyWidth / 2, y);
        if (m) svg.append(m);
      } else
        svg.append(
          el(doc, "rect", { x, y: y - key / 2, width: key, height: key, fill: `#${e.color}` }),
        );
      svg.append(
        text(doc, e.name, x + keyWidth + size * 0.3, y, chart.legend, chart, size, "start"),
      );
    };
    if (side) {
      const width = Math.max(...widths, 0);
      const height = entries.length * size * 1.4;
      const x = position === "l" ? left : right - width;
      let y = position === "tr" ? top : top + (bottom - top - height) / 2;
      for (const e of entries) {
        drawEntry(e, x, y + size * 0.7);
        y += size * 1.4;
      }
      if (position === "l") left += width + gap;
      else right -= width + gap;
    } else {
      const total = widths.reduce((a, b) => a + b, 0) + gap * Math.max(entries.length - 1, 0);
      let x = (w - total) / 2;
      // Measured on Word's: the legend's middle 1.15 lines above the chart's inner bottom, the
      // plot area 1.5 lines above that.
      const y = position === "t" ? top + size * 1.15 : bottom - size * 1.15;
      entries.forEach((e, i) => {
        drawEntry(e, x, y);
        x += (widths[i] as number) + gap;
      });
      if (position === "t") top += size * 2.65;
      else bottom -= size * 2.65;
    }
  }
  if (pie) drawPie(svg, chart, left, top, right, bottom, doc);
  else drawAxes(svg, chart, left, top, right, bottom, doc);
  return svg;
}

/** A pie or doughnut in the plot area: slices clockwise from `angle` (from 12 o'clock). */
function drawPie(
  svg: SVGElement,
  chart: Chart,
  left: number,
  top: number,
  right: number,
  bottom: number,
  doc: Document,
) {
  const series = chart.series[0];
  if (!series) return;
  const values = series.values.map((v) => Math.abs(v ?? 0));
  const total = values.reduce((a, b) => a + b, 0);
  if (!total) return;
  const labelSize = px(chart.labels);
  const cx = (left + right) / 2;
  const cy = (top + bottom) / 2 + (chart.labels ? labelSize * 0.25 : 0);
  // Word's pie fills four fifths of the plot's shorter side, two thirds with data labels.
  const r = Math.max(Math.min(right - left, bottom - top) * (chart.labels ? 0.33 : 0.4), 1);
  const inner = chart.type === "doughnut" ? (r * (chart.hole ?? 50)) / 100 : 0;
  let angle = ((chart.angle ?? 0) * Math.PI) / 180;
  const at = (a: number, radius: number) => [cx + radius * Math.sin(a), cy - radius * Math.cos(a)];
  values.forEach((v, i) => {
    const sweep = (v / total) * 2 * Math.PI;
    const end = angle + sweep;
    const large = sweep > Math.PI ? 1 : 0;
    const [x1, y1] = at(angle, r);
    const [x2, y2] = at(end, r);
    let d: string;
    if (sweep >= 2 * Math.PI - 1e-9) {
      d = `M${cx - r} ${cy}A${r} ${r} 0 1 1 ${cx + r} ${cy}A${r} ${r} 0 1 1 ${cx - r} ${cy}Z`;
      if (inner)
        d += `M${cx - inner} ${cy}A${inner} ${inner} 0 1 0 ${cx + inner} ${cy}A${inner} ${inner} 0 1 0 ${cx - inner} ${cy}Z`;
    } else if (inner) {
      const [x3, y3] = at(end, inner);
      const [x4, y4] = at(angle, inner);
      d = `M${x1} ${y1}A${r} ${r} 0 ${large} 1 ${x2} ${y2}L${x3} ${y3}A${inner} ${inner} 0 ${large} 0 ${x4} ${y4}Z`;
    } else d = `M${cx} ${cy}L${x1} ${y1}A${r} ${r} 0 ${large} 1 ${x2} ${y2}Z`;
    svg.append(
      el(doc, "path", {
        d,
        fill: `#${series.colors?.[i] ?? colorOf(series)}`,
        stroke: "#FFFFFF",
        "stroke-width": 1.5 * PX_PER_PT,
        "fill-rule": "evenodd",
      }),
    );
    if (chart.labels && series.values[i] != null) {
      const middle = angle + sweep / 2;
      // A doughnut's on its ring; a pie's inside a slice wide enough, else just outside it
      // (Word's best fit, roughly).
      const outside = !inner && sweep < Math.PI / 6;
      const [lx, ly] = at(
        middle,
        inner ? (r + inner) / 2 : outside ? r + labelSize * 0.9 : r * 0.62,
      );
      svg.append(
        text(
          doc,
          formatChartNumber(
            series.values[i] as number,
            chart.labels.format ?? "General",
            chart.lang,
          ),
          lx as number,
          ly as number,
          chart.labels,
          chart,
          labelSize,
        ),
      );
    }
    angle = end;
  });
}

/**
 * A series' line through `points` and its markers: an empty cell (null) breaks the line, as
 * Word's default for blank cells (`c:dispBlanksAs` gap).
 */
function drawLine(
  svg: SVGElement,
  s: Series,
  points: ([number, number] | null)[],
  doc: Document,
): void {
  if (s.line) {
    const parts: [number, number][][] = [[]];
    for (const p of points) {
      if (p) (parts[parts.length - 1] as [number, number][]).push(p);
      else if ((parts[parts.length - 1] as [number, number][]).length) parts.push([]);
    }
    const d = parts.map((part) => linePath(part, !!s.smooth)).join("");
    if (d)
      svg.append(
        el(doc, "path", {
          d,
          fill: "none",
          stroke: `#${s.line.color}`,
          "stroke-width": (s.line.width / 12700) * PX_PER_PT,
          "stroke-linejoin": "round",
          "stroke-linecap": "round",
        }),
      );
  }
  for (const p of points) {
    const m = p && marker(doc, s, p[0], p[1]);
    if (m) svg.append(m);
  }
}

/** Column, bar, line, area and scatter charts: axes, gridlines, labels and the series. */
function drawAxes(
  svg: SVGElement,
  chart: Chart,
  left: number,
  top: number,
  right: number,
  bottom: number,
  doc: Document,
) {
  const axes = chart.axes ?? {};
  const size = px(axes);
  const bar = chart.type === "bar";
  const scatter = chart.type === "scatter";
  const percent = chart.grouping === "percentStacked";
  const { base, top: tops, low, high } = stacked(chart);
  const categories = scatter ? [] : (chart.categories ?? []);
  const count = scatter
    ? 0
    : Math.max(categories.length, ...chart.series.map((s) => s.values.length));
  // A deleted category axis (`c:delete`) shows no labels.
  const labels = axes.categoryHidden ? categories.map(() => "") : categories;
  const valueFormat = axes.format ?? (percent ? "0%" : "General");
  const label = (v: number, format = valueFormat) => formatChartNumber(v, format, chart.lang);
  const spacing = size * 1.6;
  const lineHeight = size * 1.25;
  const valueLabels = ticks;
  const widthOf = (vs: number[], format?: string) =>
    Math.max(...vs.map((v) => measure(label(v, format), size, chart.font)), 0);
  // Word's plot area, measured on its charts: 1.1 lines below the title, 0.65 in from the right,
  // the labels below it centered 0.6 lines above what is left under it, 1.3 lines below it.
  const area = left;
  top += size * 1.1;
  right -= size * 0.65;
  const labelRow = bottom - size * 0.6;
  let valueScale = scale(low, high, Math.max(labelRow - size * 1.3 - top, 1), spacing, axes);
  let xScale: ReturnType<typeof scale> | undefined;
  let turn = false;
  let lines = 1;
  if (bar) {
    // Values along the bottom, categories up the left.
    // At most a third of the chart for the categories' labels (cut to it).
    const labelWidth = Math.min(
      Math.max(...labels.map((c) => measure(c, size, chart.font)), 0),
      (right - area) / 3,
    );
    left = area + labelWidth + size * 1.1;
    bottom = labelRow - size * 1.3;
    valueScale = scale(low, high, Math.max(right - left, 1), size * 4, axes);
  } else {
    if (scatter) {
      const xs = chart.series.flatMap((s) => (s.x ?? []).filter((v): v is number => v != null));
      let lowest = Number.POSITIVE_INFINITY;
      let highest = Number.NEGATIVE_INFINITY;
      for (const x of xs) {
        lowest = Math.min(lowest, x);
        highest = Math.max(highest, x);
      }
      if (!xs.length) lowest = highest = 0;
      xScale = scale(lowest, highest, right - left, size * 4);
    }
    // The value axis's labels' width, then the categories' lines in the room left, then the
    // value axis's scale for the plot's height (and its labels' width again).
    const leftOf = () =>
      axes.hidden ? area : area + widthOf(valueLabels(valueScale)) + size * 1.1;
    left = leftOf();
    if (!scatter && count) {
      const laid = categoryLines(labels, (right - left) / count, size, chart.font);
      lines = Math.max(...laid.lines.map((l) => l.length), 1);
      turn = laid.turn;
    }
    // Turned labels take a third of the chart's height at most (cut to it).
    const longest = Math.min(
      Math.max(...labels.map((c) => measure(c, size, chart.font)), 0),
      (bottom - top) / 3 / Math.SQRT1_2,
    );
    bottom = turn
      ? bottom - longest * Math.SQRT1_2 - size * 1.2
      : labelRow - (lines - 1) * lineHeight - size * 1.3;
    valueScale = scale(low, high, Math.max(bottom - top, 1), spacing, axes);
    left = leftOf();
  }
  const plotW = Math.max(right - left, 1);
  const plotH = Math.max(bottom - top, 1);
  const grid = axes.grid === undefined ? LINE : axes.grid;
  const span = valueScale.max - valueScale.min || 1;
  // Where a value is: across for a bar chart, up for the rest; one beyond the axis's ends at the
  // end (Word clips what a file's own minimum or maximum leaves out).
  const valueAt = (v: number) => {
    const shown = Math.min(Math.max(bounded(v), valueScale.min), valueScale.max);
    return bar
      ? left + ((shown - valueScale.min) / span) * plotW
      : bottom - ((shown - valueScale.min) / span) * plotH;
  };
  // Values' labels (`c:dLbls` showing values): beside each point or bar.
  const labelSize = px(chart.labels);
  // Drawn over the series (appended last), each in its own format: a 100% chart's are values.
  const later: SVGElement[] = [];
  const valueLabel = (v: number, x: number, y: number, anchor = "middle") => {
    if (chart.labels)
      later.push(
        text(
          doc,
          formatChartNumber(
            v,
            chart.labels.format ?? (percent ? "General" : valueFormat),
            chart.lang,
          ),
          x,
          y,
          chart.labels,
          chart,
          labelSize,
          anchor,
        ),
      );
  };
  const lineWidth = 0.75 * PX_PER_PT;
  // Gridlines and the value axis's labels.
  for (const v of valueLabels(valueScale)) {
    const at = valueAt(v);
    if (grid)
      svg.append(
        bar
          ? el(doc, "line", {
              x1: at,
              y1: top,
              x2: at,
              y2: bottom,
              stroke: `#${grid}`,
              "stroke-width": lineWidth,
            })
          : el(doc, "line", {
              x1: left,
              y1: at,
              x2: right,
              y2: at,
              stroke: `#${grid}`,
              "stroke-width": lineWidth,
            }),
      );
    if (!axes.hidden)
      svg.append(
        bar
          ? text(doc, label(v), at, bottom + size * 1.3, axes, chart, size)
          : text(doc, label(v), left - size * 1.1, at, axes, chart, size, "end"),
      );
  }
  if (scatter && xScale) {
    const xs = xScale;
    const xAt = (v: number) =>
      left +
      ((Math.min(Math.max(bounded(v), xs.min), xs.max) - xs.min) / (xs.max - xs.min || 1)) * plotW;
    for (const v of ticks(xs)) {
      const at = xAt(v);
      if (grid)
        svg.append(
          el(doc, "line", {
            x1: at,
            y1: top,
            x2: at,
            y2: bottom,
            stroke: `#${grid}`,
            "stroke-width": lineWidth,
          }),
        );
      if (!axes.categoryHidden)
        svg.append(
          text(
            doc,
            label(v, axes.categoryFormat ?? "General"),
            at,
            bottom + size * 1.3,
            axes,
            chart,
            size,
          ),
        );
    }
    for (const s of chart.series) {
      const points: ([number, number] | null)[] = s.values.map((v, i) => {
        const x = s.x?.[i];
        return v != null && x != null ? [xAt(x), valueAt(v)] : null;
      });
      drawLine(svg, s, points, doc);
      s.values.forEach((v, i) => {
        const p = points[i];
        if (v != null && p) valueLabel(v, p[0] + labelSize * 0.5, p[1], "start");
      });
    }
    svg.append(...later);
    return;
  }
  // Categories: bands across (up for a bar chart, the first at the bottom).
  const length = bar ? plotH : plotW;
  const band = count ? length / count : length;
  const bandStart = (i: number) => (bar ? bottom - (i + 1) * band : left + i * band);
  // Labels too close to read are skipped (Excel shows every n-th).
  const every = Math.max(1, Math.ceil((size * 1.2) / band));
  if (!bar && count) {
    const laid = categoryLines(labels, band, size, chart.font);
    const longest = (bottom - top) / 3 / Math.SQRT1_2;
    labels.forEach((c, i) => {
      const x = bandStart(i) + band / 2;
      if (laid.turn) {
        if (i % every === 0)
          svg.append(
            text(
              doc,
              fit(c, longest, size, chart.font),
              x,
              bottom + size * 0.6,
              axes,
              chart,
              size,
              "end",
              -45,
            ),
          );
      } else
        laid.lines[i]?.forEach((line, k) => {
          svg.append(text(doc, line, x, bottom + size * 1.3 + lineHeight * k, axes, chart, size));
        });
    });
  } else if (bar)
    labels.forEach((c, i) => {
      if (i % every === 0)
        svg.append(
          text(
            doc,
            fit(c, left - PAD - size * 1.1, size, chart.font),
            left - size * 1.1,
            bandStart(i) + band / 2,
            axes,
            chart,
            size,
            "end",
          ),
        );
    });
  // The series.
  const n = chart.series.length;
  const stack = chart.grouping === "stacked" || percent;
  if (chart.type === "column" || bar) {
    const gap = (chart.gap ?? 150) / 100;
    const overlap = stack ? 1 : (chart.overlap ?? 0) / 100;
    const width = band / (stack ? 1 + gap : n - (n - 1) * overlap + gap);
    chart.series.forEach((s, k) => {
      for (let i = 0; i < count; i++) {
        if (s.values[i] == null) continue;
        const from = valueAt(base[k]?.[i] ?? 0);
        const to = valueAt(tops[k]?.[i] ?? 0);
        // From the band's start: half the gap, then the series before it.
        const inner = (width * gap) / 2 + (stack ? 0 : k * width * (1 - overlap));
        const rect = bar
          ? {
              x: Math.min(from, to),
              // A bar chart's first series at the bottom of its band.
              y: bandStart(i) + band - inner - width,
              width: Math.abs(to - from),
              height: width,
            }
          : { x: bandStart(i) + inner, y: Math.min(from, to), width, height: Math.abs(to - from) };
        const value = s.values[i] as number;
        // Outside the bar's end, or in a stacked bar's middle.
        if (bar)
          valueLabel(
            value,
            stack ? rect.x + rect.width / 2 : Math.max(from, to) + labelSize * 0.3,
            rect.y + rect.height / 2,
            stack ? "middle" : "start",
          );
        else
          valueLabel(
            value,
            rect.x + rect.width / 2,
            stack ? rect.y + rect.height / 2 : rect.y - labelSize * 0.7,
          );
        svg.append(
          el(doc, "rect", {
            ...rect,
            fill: `#${s.color ?? colorOf(s)}`,
            ...(s.line
              ? { stroke: `#${s.line.color}`, "stroke-width": (s.line.width / 12700) * PX_PER_PT }
              : {}),
          }),
        );
      }
    });
  } else if (chart.type === "area") {
    // From the first category's edge to the last's (Word's area charts fill the plot's width).
    const xAt = (i: number) => (count > 1 ? left + (i * plotW) / (count - 1) : left + plotW / 2);
    chart.series.forEach((s, k) => {
      const upper = Array.from(
        { length: count },
        (_, i) => `${xAt(i)} ${valueAt(tops[k]?.[i] ?? 0)}`,
      );
      const lower = Array.from(
        { length: count },
        (_, i) => `${xAt(i)} ${valueAt(base[k]?.[i] ?? 0)}`,
      ).reverse();
      svg.append(
        el(doc, "path", {
          d: `M${[...upper, ...lower].join("L")}Z`,
          fill: `#${colorOf(s)}`,
          ...(s.line
            ? { stroke: `#${s.line.color}`, "stroke-width": (s.line.width / 12700) * PX_PER_PT }
            : {}),
        }),
      );
    });
  } else if (chart.type === "line") {
    chart.series.forEach((s, k) => {
      const points = Array.from({ length: count }, (_, i): [number, number] | null =>
        s.values[i] != null ? [bandStart(i) + band / 2, valueAt(tops[k]?.[i] ?? 0)] : null,
      );
      drawLine(svg, s, points, doc);
      points.forEach((p, i) => {
        if (p) valueLabel(s.values[i] as number, p[0] + labelSize * 0.5, p[1], "start");
      });
    });
  }
  // The category axis's line, at zero (or the scale's end nearest it).
  const line = axes.line === undefined ? LINE : axes.line;
  if (line) {
    const zero = valueAt(Math.min(Math.max(0, valueScale.min), valueScale.max));
    svg.append(
      bar
        ? el(doc, "line", {
            x1: zero,
            y1: top,
            x2: zero,
            y2: bottom,
            stroke: `#${line}`,
            "stroke-width": lineWidth,
          })
        : el(doc, "line", {
            x1: left,
            y1: zero,
            x2: right,
            y2: zero,
            stroke: `#${line}`,
            "stroke-width": lineWidth,
          }),
    );
  }
  svg.append(...later);
}
