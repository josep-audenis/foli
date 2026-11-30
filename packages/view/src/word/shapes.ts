/**
 * Shapes drawn (Phase 34, ADR-0017): a `shape` node's geometry as SVG paths in its box, filled
 * with its color or gradient, stroked with its line (width, dash, ends), flipped as it says, with
 * its outer shadow (42.12).
 * The box itself (size, turn, text) is `shapeElement`'s (`blocks.ts`).
 */

import { definitionOf, drawPaths, textRect } from "./geometry.js";

const SVG = "http://www.w3.org/2000/svg";
const EMU_PER_PX = 9525;

type Attrs = Record<string, unknown>;
interface Outline {
  color?: string;
  width?: number;
  dash?: string;
  head?: { type?: string; width?: string; length?: string };
  tail?: { type?: string; width?: string; length?: string };
}
interface Gradient {
  stops?: { position: number; color: string }[];
  angle?: number;
  scaled?: boolean;
  path?: string;
}
interface Shadow {
  color?: string;
  alpha?: number;
  blur?: number;
  distance?: number;
  direction?: number;
  align?: string;
  scaleX?: number;
  scaleY?: number;
}

/** `prstDash` as SVG dashes, in line widths (Word's patterns). */
const DASHES: Record<string, number[]> = {
  dot: [1, 1],
  dash: [4, 3],
  lgDash: [8, 3],
  dashDot: [4, 3, 1, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDash: [3, 1],
  sysDot: [1, 1],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};
/** A line end's size, in line widths. */
const END_SIZE: Record<string, number> = { sm: 2, med: 3, lg: 5 };

/** Ids of SVG definitions: unique in the page, whatever bundles share it. */
let unique = 0;
const PREFIX = `foli-shape-${Math.random().toString(36).slice(2, 8)}-`;

/**
 * `copy` (a drawing cloned for another page: a header's) with its shapes' SVG ids made its own,
 * and what points at them: a gradient or line end otherwise names the first copy's, which may be
 * hidden (a header open on its page).
 * @internal
 */
export function withOwnIds<T extends Node>(copy: T): T {
  if (!(copy instanceof Element || copy instanceof DocumentFragment)) return copy;
  const renamed = new Map<string, string>();
  for (const element of copy.querySelectorAll(`[id^="${PREFIX}"]`)) {
    const id = `${PREFIX}${++unique}`;
    renamed.set(element.id, id);
    element.id = id;
  }
  if (!renamed.size) return copy;
  for (const element of copy.querySelectorAll(
    "[fill^='url(#'], [marker-start], [marker-end], [filter]",
  ))
    for (const name of ["fill", "marker-start", "marker-end", "filter"]) {
      const value = element.getAttribute(name);
      const id = value?.match(/^url\(#(.+)\)$/)?.[1];
      const to = id && renamed.get(id);
      if (to) element.setAttribute(name, `url(#${to})`);
    }
  return copy;
}

const el = (doc: Document, name: string, attrs: Record<string, string | number> = {}) => {
  const e = doc.createElementNS(SVG, name);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  return e;
};

/** A gradient's SVG element in a `w` by `h` box; its id. */
function gradientElement(doc: Document, gradient: Gradient, w: number, h: number, id: string) {
  const stops = [...(gradient.stops ?? [])].sort((a, b) => a.position - b.position);
  let g: SVGElement;
  if (gradient.path) {
    // From the center out (`a:path` with its fill-to rectangle at the middle).
    g = el(doc, "radialGradient", {
      id,
      gradientUnits: "userSpaceOnUse",
      cx: w / 2,
      cy: h / 2,
      r: Math.hypot(w, h) / 2,
    });
  } else {
    // Clockwise from left to right: in the box as it is (`a:lin scaled="0"`), or in a unit
    // square stretched to the box (`scaled="1"`: a diagonal runs corner to corner).
    const scaled = gradient.scaled === true;
    const [bw, bh] = scaled ? [1, 1] : [w, h];
    const a = (((gradient.angle ?? 0) / 60_000) * Math.PI) / 180;
    const half = (Math.abs(bw * Math.cos(a)) + Math.abs(bh * Math.sin(a))) / 2;
    const dx = Math.cos(a) * half;
    const dy = Math.sin(a) * half;
    g = el(doc, "linearGradient", {
      id,
      gradientUnits: "userSpaceOnUse",
      x1: bw / 2 - dx,
      y1: bh / 2 - dy,
      x2: bw / 2 + dx,
      y2: bh / 2 + dy,
      ...(scaled ? { gradientTransform: `scale(${w} ${h})` } : {}),
    });
  }
  for (const stop of stops)
    g.append(el(doc, "stop", { offset: stop.position / 100_000, "stop-color": `#${stop.color}` }));
  return g;
}

/** A line end as an SVG marker (sized in line widths); its id. */
function markerElement(
  doc: Document,
  end: NonNullable<Outline["head"]>,
  color: string,
  id: string,
  start: boolean,
  lineWidth: number,
) {
  // In px: Word sizes an end from the line's width, but not below a thin line's (about 1.5 pt).
  const unit = Math.max(lineWidth, 2);
  const length = (END_SIZE[end.length ?? "med"] ?? 3) * unit;
  const width = (END_SIZE[end.width ?? "med"] ?? 3) * unit;
  const center = end.type === "oval" || end.type === "diamond";
  const marker = el(doc, "marker", {
    id,
    viewBox: "0 0 10 10",
    refX: center ? 5 : 10,
    refY: 5,
    markerWidth: length,
    markerHeight: width,
    markerUnits: "userSpaceOnUse",
    orient: start ? "auto-start-reverse" : "auto",
    preserveAspectRatio: "none",
  });
  const fill = { fill: `#${color}`, stroke: "none" };
  switch (end.type) {
    case "stealth":
      marker.append(el(doc, "path", { d: "M0 0L10 5L0 10L3 5Z", ...fill }));
      break;
    case "diamond":
      marker.append(el(doc, "path", { d: "M0 5L5 0L10 5L5 10Z", ...fill }));
      break;
    case "oval":
      marker.append(el(doc, "ellipse", { cx: 5, cy: 5, rx: 5, ry: 5, ...fill }));
      break;
    case "arrow":
      // Open: two strokes of the line's width.
      marker.append(
        el(doc, "path", {
          d: "M1 1L10 5L1 9",
          fill: "none",
          stroke: `#${color}`,
          "stroke-width": (10 * lineWidth) / Math.max(width, length),
          "stroke-linecap": "round",
          "stroke-linejoin": "round",
        }),
      );
      break;
    default:
      marker.append(el(doc, "path", { d: "M0 0L10 5L0 10Z", ...fill }));
  }
  return marker;
}

/** What a path's `fill` mode lays over its paint: shade or light, and how much. */
const OVERLAY: Record<string, [string, number]> = {
  darken: ["#000", 0.4],
  darkenLess: ["#000", 0.2],
  lighten: ["#fff", 0.4],
  lightenLess: ["#fff", 0.2],
};

/**
 * The SVG drawing of shape `attrs` in its box (`width` by `height`, EMU): its geometry's paths
 * (a preset Foli does not draw, or a custom geometry it cannot read: the box), filled and
 * stroked, flipped. Strokes and ends drawn over the box's edge.
 * @internal
 */
export function shapeSvg(attrs: Attrs, doc: Document): SVGSVGElement {
  const w = Number(attrs.width) / EMU_PER_PX;
  const h = Number(attrs.height) / EMU_PER_PX;
  const svg = el(doc, "svg", {
    // In px, no viewBox; a line's box may have no height (or width), which SVG would not draw.
    width: Math.max(w, 1),
    height: Math.max(h, 1),
    "aria-hidden": "true",
    focusable: "false",
  }) as SVGSVGElement;
  svg.style.position = "absolute";
  svg.style.left = "0";
  svg.style.top = "0";
  svg.style.overflow = "visible";
  svg.style.pointerEvents = "none";
  const def = definitionOf(attrs) ?? definitionOf({ geometry: "rect" });
  const adjust = attrs.adjust as Record<string, number> | null | undefined;
  // A custom path without a size of its own is in the shape's EMU (`a:path` w and h).
  const space =
    attrs.geometry === "custom"
      ? ([Number(attrs.width), Number(attrs.height)] as [number, number])
      : undefined;
  const paths = def ? drawPaths(def, w, h, adjust, space) : [];
  const defs = el(doc, "defs");
  const id = `${PREFIX}${++unique}`;
  const gradient = attrs.gradient as Gradient | null | undefined;
  let paint = typeof attrs.fill === "string" ? `#${attrs.fill}` : "none";
  if (gradient?.stops?.length) {
    defs.append(gradientElement(doc, gradient, w, h, `${id}-g`));
    paint = `url(#${id}-g)`;
  }
  const outline = attrs.outline as Outline | null | undefined;
  const line = outline?.color ? outline : null;
  const lineWidth = line ? Math.max((line.width ?? 9525) / EMU_PER_PX, 0.5) : 0;
  const ends: Record<string, string> = {};
  if (line?.head?.type && line.color) {
    defs.append(markerElement(doc, line.head, line.color, `${id}-h`, true, lineWidth));
    ends["marker-start"] = `url(#${id}-h)`;
  }
  if (line?.tail?.type && line.color) {
    defs.append(markerElement(doc, line.tail, line.color, `${id}-t`, false, lineWidth));
    ends["marker-end"] = `url(#${id}-t)`;
  }
  const shadow = attrs.shadow as Shadow | null | undefined;
  if (shadow?.color) defs.append(shadowFilter(doc, shadow, w, h, lineWidth, `${id}-s`));
  if (defs.childNodes.length) svg.append(defs);
  const group = el(doc, "g");
  // Flipped about the box's middle (the turn is the box's own, `shapeElement`).
  if (attrs.flipH === true || attrs.flipV === true)
    group.setAttribute(
      "transform",
      `translate(${attrs.flipH === true ? w : 0} ${attrs.flipV === true ? h : 0}) scale(${attrs.flipH === true ? -1 : 1} ${attrs.flipV === true ? -1 : 1})`,
    );
  for (const path of paths) {
    if (path.fill !== "none" && paint !== "none") {
      group.append(
        el(doc, "path", {
          d: path.d,
          fill: paint,
          stroke: "none",
          ...(attrs.geometry === "custom" ? { "fill-rule": "evenodd" } : {}),
        }),
      );
      const overlay = OVERLAY[path.fill];
      if (overlay)
        group.append(
          el(doc, "path", {
            d: path.d,
            fill: overlay[0],
            "fill-opacity": overlay[1],
            stroke: "none",
            ...(attrs.geometry === "custom" ? { "fill-rule": "evenodd" } : {}),
          }),
        );
    }
    if (path.stroke && line?.color) {
      const dash = line.dash ? DASHES[line.dash] : undefined;
      const open = !/Z\s*$/i.test(path.d);
      group.append(
        el(doc, "path", {
          d: path.d,
          fill: "none",
          stroke: `#${line.color}`,
          "stroke-width": lineWidth,
          "stroke-linejoin": "miter",
          "stroke-miterlimit": 8,
          ...(dash ? { "stroke-dasharray": dash.map((d) => d * lineWidth).join(" ") } : {}),
          // Line ends on an open path (lines, connectors, arcs).
          ...(open ? ends : {}),
        }),
      );
    }
  }
  if (shadow?.color) {
    // The shape's silhouette (fill and line), blurred, sized about its alignment point and
    // offset; not turned with the shape (Word's presets), so its turn is taken off the offset.
    const distance = (shadow.distance ?? 0) / EMU_PER_PX;
    const turn = typeof attrs.rotation === "number" ? attrs.rotation : 0;
    const angle = ((((shadow.direction ?? 0) - turn) / 60_000) * Math.PI) / 180;
    const [ax, ay] = ALIGN[shadow.align ?? "b"] ?? [0.5, 1];
    const sx = (shadow.scaleX ?? 100_000) / 100_000;
    const sy = (shadow.scaleY ?? 100_000) / 100_000;
    const round = (n: number) => Math.round(n * 1000) / 1000;
    const dx = round(distance * Math.cos(angle) + ax * w * (1 - sx));
    const dy = round(distance * Math.sin(angle) + ay * h * (1 - sy));
    const cast = el(doc, "g", {
      transform: `translate(${dx} ${dy}) scale(${sx} ${sy})`,
      filter: `url(#${id}-s)`,
    });
    cast.append(group.cloneNode(true));
    svg.append(cast);
  }
  svg.append(group);
  return svg;
}

/** Where a shadow is aligned (`algn`), as fractions of the box. */
const ALIGN: Record<string, [number, number]> = {
  tl: [0, 0],
  t: [0.5, 0],
  tr: [1, 0],
  l: [0, 0.5],
  ctr: [0.5, 0.5],
  r: [1, 0.5],
  bl: [0, 1],
  b: [0.5, 1],
  br: [1, 1],
};

/** An outer shadow's filter: what it is drawn on, in its color and opacity, blurred; its id. */
function shadowFilter(
  doc: Document,
  shadow: Shadow,
  w: number,
  h: number,
  lineWidth: number,
  id: string,
) {
  // DrawingML's blur is a radius: a Gaussian of half of it, as CSS's box-shadow.
  const blur = (shadow.blur ?? 0) / EMU_PER_PX;
  const pad = blur * 2 + lineWidth + 2;
  const filter = el(doc, "filter", {
    id,
    filterUnits: "userSpaceOnUse",
    x: -pad,
    y: -pad,
    width: Math.max(w, 1) + 2 * pad,
    height: Math.max(h, 1) + 2 * pad,
    "color-interpolation-filters": "sRGB",
  });
  filter.append(
    el(doc, "feFlood", {
      "flood-color": `#${shadow.color}`,
      "flood-opacity": (shadow.alpha ?? 100_000) / 100_000,
    }),
    el(doc, "feComposite", { in2: "SourceAlpha", operator: "in" }),
  );
  if (blur) filter.append(el(doc, "feGaussianBlur", { stdDeviation: blur / 2 }));
  return filter;
}

/**
 * The text rectangle of shape `attrs` in px: left, top, width, height.
 * @internal
 */
export function shapeTextRect(attrs: Attrs): [number, number, number, number] {
  const w = Number(attrs.width) / EMU_PER_PX;
  const h = Number(attrs.height) / EMU_PER_PX;
  const def = definitionOf(attrs);
  // A custom geometry's numbers are the shape's EMU (as its paths'); a preset's guides scale.
  const custom = attrs.geometry === "custom";
  const scale = custom ? EMU_PER_PX : 1;
  const [l, t, r, b] = (
    def
      ? textRect(def, w * scale, h * scale, attrs.adjust as Record<string, number> | null)
      : [0, 0, w * scale, h * scale]
  ).map((v) => v / scale) as [number, number, number, number];
  const left = attrs.flipH === true ? w - r : l;
  const top = attrs.flipV === true ? h - b : t;
  return [left, top, Math.max(r - l, 0), Math.max(b - t, 0)];
}

/** A group of Word's Shapes gallery: its name and its shapes (DrawingML preset, Word's name). */
export interface ShapeGalleryGroup {
  readonly name: string;
  readonly shapes: readonly { readonly geometry: string; readonly name: string }[];
}

/** Word's Insert ▸ Shapes gallery, as far as Foli draws it (34.3), in Word's order. */
export const SHAPE_GALLERY: readonly ShapeGalleryGroup[] = [
  {
    name: "Lines",
    shapes: [
      { geometry: "line", name: "Line" },
      { geometry: "straightConnector1", name: "Line Arrow" },
      { geometry: "bentConnector3", name: "Connector: Elbow" },
      { geometry: "curvedConnector3", name: "Connector: Curved" },
    ],
  },
  {
    name: "Rectangles",
    shapes: [
      { geometry: "rect", name: "Rectangle" },
      { geometry: "roundRect", name: "Rectangle: Rounded Corners" },
      { geometry: "snip1Rect", name: "Rectangle: Single Corner Snipped" },
      { geometry: "snip2SameRect", name: "Rectangle: Top Corners Snipped" },
      { geometry: "round1Rect", name: "Rectangle: Single Corner Rounded" },
      { geometry: "round2SameRect", name: "Rectangle: Top Corners Rounded" },
    ],
  },
  {
    name: "Basic Shapes",
    shapes: [
      { geometry: "ellipse", name: "Oval" },
      { geometry: "triangle", name: "Isosceles Triangle" },
      { geometry: "rtTriangle", name: "Right Triangle" },
      { geometry: "parallelogram", name: "Parallelogram" },
      { geometry: "trapezoid", name: "Trapezoid" },
      { geometry: "diamond", name: "Diamond" },
      { geometry: "pentagon", name: "Regular Pentagon" },
      { geometry: "hexagon", name: "Hexagon" },
      { geometry: "octagon", name: "Octagon" },
      { geometry: "plus", name: "Cross" },
      { geometry: "frame", name: "Frame" },
      { geometry: "can", name: "Cylinder" },
      { geometry: "cube", name: "Cube" },
      { geometry: "donut", name: "Circle: Hollow" },
      { geometry: "plaque", name: "Plaque" },
      { geometry: "foldedCorner", name: "Rectangle: Folded Corner" },
      { geometry: "smileyFace", name: "Smiley Face" },
      { geometry: "heart", name: "Heart" },
      { geometry: "lightningBolt", name: "Lightning Bolt" },
    ],
  },
  {
    name: "Block Arrows",
    shapes: [
      { geometry: "rightArrow", name: "Arrow: Right" },
      { geometry: "leftArrow", name: "Arrow: Left" },
      { geometry: "upArrow", name: "Arrow: Up" },
      { geometry: "downArrow", name: "Arrow: Down" },
      { geometry: "leftRightArrow", name: "Arrow: Left-Right" },
      { geometry: "upDownArrow", name: "Arrow: Up-Down" },
      { geometry: "quadArrow", name: "Arrow: Quad" },
      { geometry: "stripedRightArrow", name: "Arrow: Striped Right" },
      { geometry: "notchedRightArrow", name: "Arrow: Notched Right" },
      { geometry: "homePlate", name: "Arrow: Pentagon" },
      { geometry: "chevron", name: "Arrow: Chevron" },
    ],
  },
  {
    name: "Flowchart",
    shapes: [
      { geometry: "flowChartProcess", name: "Flowchart: Process" },
      { geometry: "flowChartAlternateProcess", name: "Flowchart: Alternate Process" },
      { geometry: "flowChartDecision", name: "Flowchart: Decision" },
      { geometry: "flowChartTerminator", name: "Flowchart: Terminator" },
      { geometry: "flowChartConnector", name: "Flowchart: Connector" },
    ],
  },
  {
    name: "Stars and Banners",
    shapes: [
      { geometry: "star4", name: "Star: 4 Points" },
      { geometry: "star5", name: "Star: 5 Points" },
      { geometry: "star6", name: "Star: 6 Points" },
    ],
  },
  {
    name: "Callouts",
    shapes: [
      { geometry: "wedgeRectCallout", name: "Speech Bubble: Rectangle" },
      { geometry: "wedgeRoundRectCallout", name: "Speech Bubble: Rectangle with Corners Rounded" },
      { geometry: "wedgeEllipseCallout", name: "Speech Bubble: Oval" },
    ],
  },
];

/**
 * The SVG path data of preset `geometry` drawn in a `size` px square (a gallery's icon): each
 * path's `d`, whether it is filled. A line's box is the square's diagonal.
 */
export function shapePreview(
  geometry: string,
  size = 20,
): { readonly d: string; readonly filled: boolean }[] {
  const def = definitionOf({ geometry });
  if (!def) return [];
  return drawPaths(def, size, size).map(({ d, fill }) => ({ d, filled: fill !== "none" }));
}
