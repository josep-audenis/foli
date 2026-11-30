/**
 * Charts and SmartArt drawn (Phase 40, ADR-0022): a `graphic` node's box, `role="img"` named by
 * its alt text (else a chart's title), holding the SVG drawn from what it was read with: a
 * chart's by `charts.ts` (40.2), SmartArt's cached shapes by `diagrams.ts` (40.3). For the kinds
 * it never draws, a placeholder: the box, a light border, the chart's title.
 */

import { type Chart, chartSvg, DRAWN_CHARTS } from "./charts.js";
import { type Diagram, diagramSvg } from "./diagrams.js";

const SVG = "http://www.w3.org/2000/svg";
const EMU_PER_PX = 9525;
/** Word's default chart text: dark gray, the title 14 pt. */
const TEXT = "595959";
const BORDER = "D9D9D9";

type Attrs = Record<string, unknown>;
interface ChartLook {
  title?: { text?: string; auto?: boolean; size?: number; color?: string; bold?: boolean };
  fill?: string | null;
  border?: string | null;
  font?: string;
}

/**
 * Marks a chart's or SmartArt graphic's element: its kind (`chart`, `smartArt`).
 * @internal
 */
export const GRAPHIC_ATTR = "data-foli-graphic";

/**
 * A drawing in line takes its effect extent above and below it in its line, as Word does (42.14:
 * a chart's 1 pt below): `wp:effectExtent` of its kept XML, as margins.
 * @internal
 */
export function effectMargins(style: CSSStyleDeclaration, attrs: Attrs): void {
  if (attrs.float || typeof attrs.ext !== "string") return;
  const extent = /<wp:effectExtent\b([^>]*)>/.exec(attrs.ext)?.[1] ?? "";
  const side = (name: string) =>
    Math.max(0, Number(new RegExp(`\\b${name}="(-?\\d+)"`).exec(extent)?.[1] ?? 0) / EMU_PER_PX);
  if (side("t")) style.marginTop = `${side("t")}px`;
  if (side("b")) style.marginBottom = `${side("b")}px`;
}

const el = (doc: Document, name: string, attrs: Record<string, string | number> = {}) => {
  const e = doc.createElementNS(SVG, name);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  return e;
};

/** What names a graphic for assistive technology: its alt text, else a chart's title. */
function nameOf(attrs: Attrs): string {
  const chart = attrs.chart as ChartLook | null | undefined;
  // Word's own title ("Chart Title", a series' name) names nothing: the file's does.
  const title = chart?.title?.auto ? undefined : chart?.title?.text;
  const label = [attrs.alt, title, diagramText(attrs)].find(
    (t) => typeof t === "string" && t.trim(),
  );
  return typeof label === "string" ? label : attrs.kind === "chart" ? "Chart" : "SmartArt";
}

/** SmartArt's words, in its shapes' order (what a screen reader reads of it): 200 at most. */
function diagramText(attrs: Attrs): string | undefined {
  const drawing = attrs.drawing as
    | { shapes?: { text?: { runs: { text: string }[] }[] }[] }
    | null
    | undefined;
  let out = "";
  // Looked at: 4000 characters of runs at most (an untrusted drawing may hold millions of spaces).
  let looked = 0;
  for (const shape of drawing?.shapes ?? [])
    for (const paragraph of shape.text ?? []) {
      let text = "";
      for (const run of paragraph.runs) {
        const part = run.text.slice(0, 200);
        text += part;
        looked += part.length + 1;
        if (text.length >= 200 || looked > 4000) break;
      }
      text = text.replace(/\s+/g, " ").trim();
      if (text) out += `${out ? ", " : ""}${text}`;
      if (out.length >= 200) return `${out.slice(0, 199)}…`;
      if (looked > 4000) return out || undefined;
    }
  return out || undefined;
}

/** A placeholder's drawing: the box, filled and bordered as the chart says, its title on top. */
function placeholderSvg(attrs: Attrs, doc: Document, w: number, h: number): SVGSVGElement {
  const chart = (attrs.chart ?? {}) as ChartLook;
  const svg = el(doc, "svg", {
    width: w,
    height: h,
    "aria-hidden": "true",
    focusable: "false",
  }) as SVGSVGElement;
  const fill = chart.fill === undefined ? "FFFFFF" : chart.fill;
  const border = chart.border === undefined ? BORDER : chart.border;
  svg.append(
    el(doc, "rect", {
      x: 0.5,
      y: 0.5,
      width: Math.max(w - 1, 0),
      height: Math.max(h - 1, 0),
      fill: fill ? `#${fill}` : "none",
      stroke: border ? `#${border}` : "none",
    }),
  );
  const title = chart.title?.text;
  if (title) {
    const size = (chart.title?.size ?? 1400) / 100 / 0.75;
    const text = el(doc, "text", {
      x: w / 2,
      y: Math.min(size * 1.4, h / 2),
      "text-anchor": "middle",
      "font-size": size,
      fill: `#${chart.title?.color ?? TEXT}`,
      ...(chart.title?.bold ? { "font-weight": "bold" } : {}),
      ...(chart.font ? { "font-family": chart.font } : {}),
    });
    text.textContent = title;
    svg.append(text);
  }
  return svg;
}

/**
 * The element of graphic `attrs`: a box of its size holding its drawing.
 * @internal
 */
export function graphicElement(attrs: Attrs, doc: Document): HTMLElement {
  const box = doc.createElement("span");
  box.setAttribute(GRAPHIC_ATTR, String(attrs.kind));
  if (attrs.decorative === true) box.setAttribute("aria-hidden", "true");
  else {
    box.setAttribute("role", "img");
    box.setAttribute("aria-label", nameOf(attrs));
  }
  if (typeof attrs.title === "string" && attrs.title) box.title = attrs.title;
  const w = Number(attrs.width) / EMU_PER_PX;
  const h = Number(attrs.height) / EMU_PER_PX;
  const { style } = box;
  style.display = "inline-block";
  style.verticalAlign = "baseline";
  style.position = "relative";
  style.width = `${w}px`;
  style.height = `${h}px`;
  style.textIndent = "0";
  style.lineHeight = "normal";
  effectMargins(style, attrs);
  const chart = attrs.kind === "chart" ? (attrs.chart as Chart | null | undefined) : undefined;
  const diagram =
    attrs.kind === "smartArt" ? (attrs.drawing as Diagram | null | undefined) : undefined;
  const drawn = (!!chart && DRAWN_CHARTS.has(chart.type)) || !!diagram;
  const svg =
    chart && drawn
      ? chartSvg(chart, w, h, doc)
      : diagram
        ? diagramSvg(diagram, w, h, doc)
        : placeholderSvg(attrs, doc, w, h);
  // What Foli does not draw (a radar chart, SmartArt without its cached drawing): its box.
  if (!drawn) box.setAttribute("data-foli-placeholder", "");
  svg.style.position = "absolute";
  svg.style.left = "0";
  svg.style.top = "0";
  box.append(svg);
  return box;
}
