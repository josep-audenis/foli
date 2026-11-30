/**
 * Charts and SmartArt drawn (Phase 40, ADR-0022): a `graphic` node's box, `role="img"` named by
 * its alt text (else a chart's title), holding the SVG drawn from what it was read with. Until
 * Foli draws a kind (40.2 charts, 40.3 SmartArt), and for the kinds it never draws, a
 * placeholder: the box, a light border, the chart's title.
 */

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
  const label = [attrs.alt, title].find((t) => typeof t === "string" && t.trim());
  return typeof label === "string" ? label : attrs.kind === "chart" ? "Chart" : "SmartArt";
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
  const svg = placeholderSvg(attrs, doc, w, h);
  svg.style.position = "absolute";
  svg.style.left = "0";
  svg.style.top = "0";
  box.append(svg);
  return box;
}
