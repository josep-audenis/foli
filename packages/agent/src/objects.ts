/**
 * Pictures, shapes, text boxes, charts and equations (43.7): `read` names each in the body
 * (`[picture o1: Logo]`), and `object` changes it as Picture Format, Shape Format and Layout
 * Options do, with the commands the UI runs. Deleting it and changing a picture are tracked; the
 * rest Word cannot track (ADR-0024): refused unless the session allows it, then made untracked.
 */
import {
  addShapeText,
  alignObject,
  type ChartLock,
  type Command,
  chartData,
  chartDataProblem,
  gradientVariation,
  insertPicture,
  type Node,
  NodeSelection,
  OBJECT_POSITIONS,
  OBJECT_WRAPS,
  type ObjectAlign,
  type ObjectOrder,
  type ObjectPosition,
  type ObjectWrap,
  objectMovesWithText,
  objectPosition,
  objectWrap,
  type ShapeLook,
  setChartData,
  setChartTitle,
  setObjectLayout,
  setObjectMovesWithText,
  setObjectOrder,
  setObjectPosition,
  setObjectSize,
  setObjectWrap,
  setPictureAlt,
  setPictureCrop,
  setShapeAdjust,
  setShapeLook,
  shapeAdjustNames,
  untracked as untrackedMeta,
} from "@folijs/core";
import { base64, imageInfo } from "./inserts.js";
import { type Changed, type Context, changed, inline, MAX_WRITTEN, quote } from "./operations.js";
import { oneLine } from "./read.js";
import { type Refusal, type Result, refuse } from "./result.js";
import { runUntracked, untrackedRefusal, withUntracked } from "./untracked.js";

/** What `object` changes; what is left out stays. Lengths in points, angles in degrees. */
export interface ObjectChange {
  /** Delete it, as a tracked deletion. Alone. */
  delete?: boolean;
  /** A picture's new image (Change Picture), its size and layout kept: tracked. Alone. */
  picture?: { data: Uint8Array; contentType?: string };
  /** What it shows, for a reader who cannot see it (not decorative then). */
  alt?: string;
  /** Marked decorative: no alt text. */
  decorative?: boolean;
  /** One alone keeps its proportions. */
  width?: number;
  height?: number;
  /** A picture's: each side a percentage of its image cut off; `{}` none. */
  crop?: { left?: number; top?: number; right?: number; bottom?: number };
  /** A picture's or a shape's, clockwise. */
  rotation?: number;
  wrap?: ObjectWrap;
  /**
   * One of Word's presets in the margins (wraps it square), or where it is: `x` from the left
   * margin, `y` from the top margin or, when it moves with text, its paragraph's top.
   */
  position?: ObjectPosition | { x?: number; y?: number };
  /** Moves with its paragraph; false: fixed on the page. */
  movesWithText?: boolean;
  /** Its distance from the text around it. */
  distance?: { top?: number; bottom?: number; left?: number; right?: number };
  /** Among the floating objects, front to back. */
  order?: ObjectOrder;
  /** In the margins. */
  align?: ObjectAlign;
  /** A shape's or a text box's: RRGGBB, null for none. */
  fill?: string | null;
  /** A shape's or a text box's line: null for none (a text box's: color and width only). */
  outline?: { color?: string; width?: number; dash?: string } | null;
  /** A shape's: Word's gradient of its fill color, linear at `angle` or (none) from the center. */
  gradient?: { variation: "light" | "dark"; angle?: number } | null;
  /** A shape's outer shadow (Word's Offset: black at 40%; default 4 pt blur, 3 pt at 45°). */
  shadow?: { color?: string; blur?: number; distance?: number; direction?: number } | null;
  /** A shape's adjust values (its yellow handles): `{ adj: 25000 }`. */
  adjust?: Record<string, number>;
  /** A shape without text given this text (its box untracked, the text a tracked insertion). */
  addText?: string;
  /**
   * A chart's data and title, as Edit Data and Chart Title change them (45.5): its
   * `categories` (a scatter's x values; numbers or dates `yyyy-mm-dd` where the chart's are),
   * its `series` (each a name and a value per category, null for an empty cell) and its
   * `title` (null: none). What is left out stays.
   */
  chart?: {
    categories?: (string | number)[];
    series?: { name: string; values: (number | null)[] }[];
    title?: string | null;
  };
}

/** EMU per point; DrawingML's angle unit per degree. */
const EMU = 12_700;
const DEGREE = 60_000;
/** Word's largest object and distance, in points (22 inches). */
const MOST = 1584;
const COLOR = /^[0-9A-Fa-f]{6}$/;
/** DrawingML's largest coordinate, which an adjust value is. */
const MOST_ADJUST = 27_273_042_316_900;
const DASHES = ["solid", "dot", "dash", "lgDash", "dashDot", "lgDashDot", "lgDashDotDot"];
const DASH_NAMES = [...DASHES, "sysDash", "sysDot", "sysDashDot", "sysDashDotDot"];
const ORDERS = ["forward", "front", "backward", "back"];
const ALIGNS = ["left", "center", "right", "top", "middle", "bottom"];
const ALL = ["picture", "textBox", "shape", "graphic"];

/** What each option is, as an answer names it; who takes it. */
const OPTIONS: Record<string, { what: string; kinds: readonly string[]; floating?: true }> = {
  alt: { what: "alt text", kinds: ALL },
  decorative: { what: "alt text", kinds: ALL },
  width: { what: "size", kinds: ALL },
  height: { what: "size", kinds: ALL },
  crop: { what: "crop", kinds: ["picture"] },
  rotation: { what: "rotation", kinds: ["picture", "shape"] },
  wrap: { what: "wrapping", kinds: ALL },
  position: { what: "position", kinds: ALL },
  movesWithText: { what: "position", kinds: ALL, floating: true },
  distance: { what: "distance from text", kinds: ALL, floating: true },
  order: { what: "order", kinds: ALL, floating: true },
  align: { what: "position", kinds: ALL, floating: true },
  fill: { what: "look", kinds: ["shape", "textBox"] },
  outline: { what: "look", kinds: ["shape", "textBox"] },
  gradient: { what: "look", kinds: ["shape"] },
  shadow: { what: "look", kinds: ["shape"] },
  adjust: { what: "shape", kinds: ["shape"] },
  addText: { what: "text box", kinds: ["shape"] },
  chart: { what: "data and title", kinds: ["graphic"] },
};
const KIND_NAMES: Record<string, string> = {
  picture: "a picture",
  textBox: "a text box",
  shape: "a shape",
  graphic: "a chart or SmartArt",
  equation: "an equation",
};

const points = (v: unknown, least = 0) =>
  typeof v === "number" && Number.isFinite(v) && v >= least && v <= MOST;
const pt = (emu: unknown) => Math.round((Number(emu) / EMU) * 10) / 10;

/** The object `handle` names (the body read once: every object named), or why none. */
function resolveObject(context: Context, handle: unknown): Refusal | { pos: number; node: Node } {
  if (typeof handle !== "string" || !/^o[1-9]\d*$/.test(handle))
    return refuse("invalid", "An object is named by its handle in read: o3, of [picture o3].");
  const found = context.handles.resolve(handle);
  if (found?.node.marks.some((m) => m.type.name === "deletion"))
    return refuse("gone", `Object ${handle} was deleted as a tracked change.`);
  if (found) return found;
  return context.handles.issued(handle)
    ? refuse("gone", `Object ${handle} is no longer in the document. Read again.`)
    : refuse("unknown-handle", `There is no object ${handle}: read names them ([picture o1]).`);
}

/** The object at `pos` in words: `o1: picture, 144 × 72 pt, wrap square, alt "Logo"`. */
function described(context: Context, handle: string, pos: number): string {
  const node = context.editor.state.doc.nodeAt(pos) as Node;
  const a = node.attrs;
  const name = node.type.name;
  if (name === "equation") return `${handle}: equation`;
  const out = [
    name === "shape"
      ? `shape ${a.geometry as string}`
      : name === "graphic"
        ? a.kind === "chart"
          ? "chart"
          : "SmartArt"
        : (KIND_NAMES[name] ?? name).slice(2),
    `${pt(a.width)} × ${pt(a.height)} pt`,
    `wrap ${objectWrap(node)}`,
  ];
  if (a.float) {
    const preset = objectPosition(node);
    if (preset) out.push(`position ${preset}`);
    if (!objectMovesWithText(node)) out.push("fixed on the page");
  }
  if (a.rotation) out.push(`rotation ${Math.round(Number(a.rotation) / DEGREE)}°`);
  if (a.crop && Object.keys(a.crop).length) out.push("cropped");
  if (name === "shape" || name === "textBox") {
    out.push(a.fill ? `fill ${a.fill as string}` : "no fill");
    const line = a.outline as { color?: string; width?: number } | null;
    out.push(line ? `outline ${line.color} ${pt(line.width)} pt` : "no outline");
    if (a.gradient) out.push("gradient");
    if (a.shadow) out.push("shadow");
  }
  if (a.decorative) out.push("decorative");
  else if (typeof a.alt === "string" && a.alt) out.push(`alt ${quote(a.alt)}`);
  const data = name === "graphic" ? chartText(node, handle) : "";
  return `${handle}: ${out.join(", ")}${data ? `\n${data}` : ""}`;
}

/** @internal The rows of a chart's data `read` lists; `object` with its handle alone, all. */
export const CHART_ROWS = 50;
/** The values a chart's data in `read` shows at most. */
const CHART_CELLS = 500;

/** Why a chart's data is not edited, in words. */
const LOCKS: Record<ChartLock, string> = {
  linked: "it is in a linked workbook",
  cache: "the chart has no workbook of its own",
  ranges: "it is laid out other than Word lays out a chart's data",
  kind: "Foli does not draw this kind of chart",
  imported: "the document was read before Foli read charts' data: open the file again",
};

/**
 * @internal A chart's data in words, under its handle: its title, then a line per row, tab
 * separated: the series' names, then each category and its values (empty: no value). At
 * most `rows` rows.
 */
export function chartText(node: Node, handle: string, rows = Number.POSITIVE_INFINITY): string {
  const data = chartData(node);
  if (!data) return "";
  const cell = (v: string) => oneLine(v).replace(/\t/g, " ");
  const head = [
    `chart ${handle}`,
    data.title === null
      ? "no title"
      : `title ${quote(data.title)}${data.autoTitle ? " (Word's own)" : ""}`,
    ...(data.locked ? [`data not edited: ${LOCKS[data.locked]}`] : []),
  ].join(", ");
  if (!data.series.length) return head;
  // A big chart in `read`: its size only (each read would carry it all).
  const shown = Math.min(rows, data.categories.length);
  if (rows !== Number.POSITIVE_INFINITY && shown * data.series.length > CHART_CELLS)
    return `${head}: ${data.series.length} series × ${data.categories.length} rows: object ${handle} lists them.`;
  const lines = [
    [data.scatter ? "x" : "categories", ...data.series.map((s) => cell(s.name))].join("\t"),
    ...data.categories
      .slice(0, rows)
      .map((category, k) =>
        [
          cell(category),
          ...data.series.map((s) => (s.values[k] == null ? "" : String(s.values[k]))),
        ].join("\t"),
      ),
  ];
  const more = data.categories.length - rows;
  if (more > 0) lines.push(`… ${more} more rows: object ${handle} lists them all.`);
  return `${head}:\n${lines.join("\n")}`;
}

/** The paragraph holding the object at `pos`, by its handle. */
function holder(context: Context, pos: number): string {
  const $pos = context.editor.state.doc.resolve(pos);
  return context.handles.at($pos.before(), $pos.parent);
}

/** Alt text on an object but a picture (whose own command checks its own), as Word: untracked. */
const setAlt =
  (pos: number, alt: string | null, decorative: boolean): Command =>
  (state, dispatch) => {
    const node = state.doc.nodeAt(pos) as Node;
    const attrs = {
      ...node.attrs,
      alt: decorative ? null : alt,
      ...("decorative" in node.attrs ? { decorative: decorative || null } : {}),
    };
    if (JSON.stringify(attrs) === JSON.stringify(node.attrs)) return false;
    dispatch?.(state.tr.setNodeMarkup(pos, node.type, attrs).setMeta(untrackedMeta, true));
    return true;
  };

/** Why `change` cannot be made as given, or null. */
function checked(change: ObjectChange): string | null {
  const c = change;
  if (c.alt !== undefined && (typeof c.alt !== "string" || c.alt.length > 65_535))
    return "alt is text.";
  for (const key of ["width", "height"] as const)
    if (c[key] !== undefined && !points(c[key], 0.1))
      return `${key} is in points, above 0 and at most ${MOST}.`;
  if (c.crop !== undefined) {
    if (!c.crop || typeof c.crop !== "object") return "crop is { left, top, right, bottom }.";
    const sides = Object.entries(c.crop);
    if (
      sides.some(
        ([k, v]) =>
          !["left", "top", "right", "bottom"].includes(k) ||
          !(typeof v === "number" && v >= 0 && v < 100),
      )
    )
      return "crop's sides are left, top, right, bottom, each a percentage from 0 to below 100.";
    const cut = (a: "left" | "top", b: "right" | "bottom") =>
      (c.crop?.[a] ?? 0) + (c.crop?.[b] ?? 0) >= 100;
    if (cut("left", "right") || cut("top", "bottom"))
      return "crop would leave nothing: left and right, and top and bottom, add up to below 100.";
  }
  if (c.rotation !== undefined && !(typeof c.rotation === "number" && Number.isFinite(c.rotation)))
    return "rotation is in degrees.";
  if (c.wrap !== undefined && !OBJECT_WRAPS.includes(c.wrap))
    return `wrap is one of ${OBJECT_WRAPS.join(", ")}.`;
  if (c.position !== undefined) {
    const p = c.position;
    const fine =
      typeof p === "string"
        ? Object.hasOwn(OBJECT_POSITIONS, p)
        : !!p &&
          typeof p === "object" &&
          Object.entries(p).every(
            ([k, v]) => (k === "x" || k === "y") && typeof v === "number" && Math.abs(v) <= MOST,
          ) &&
          Object.keys(p).length > 0;
    if (!fine)
      return `position is one of ${Object.keys(OBJECT_POSITIONS).join(", ")}, or { x, y } in points.`;
  }
  if (c.movesWithText !== undefined && typeof c.movesWithText !== "boolean")
    return "movesWithText is true or false.";
  if (c.distance !== undefined) {
    const d = c.distance;
    if (
      !d ||
      typeof d !== "object" ||
      Object.entries(d).some(
        ([k, v]) => !["top", "bottom", "left", "right"].includes(k) || !points(v),
      )
    )
      return "distance is { top, bottom, left, right } in points.";
  }
  if (c.order !== undefined && !ORDERS.includes(c.order))
    return `order is one of ${ORDERS.join(", ")}.`;
  if (c.align !== undefined && !ALIGNS.includes(c.align))
    return `align is one of ${ALIGNS.join(", ")}.`;
  if (
    c.fill !== undefined &&
    c.fill !== null &&
    !(typeof c.fill === "string" && COLOR.test(c.fill))
  )
    return "fill is RRGGBB, or null for none.";
  if (c.outline !== undefined && c.outline !== null) {
    const o = c.outline;
    if (typeof o !== "object") return "outline is { color, width, dash }, or null for none.";
    if (Object.keys(o).some((k) => !["color", "width", "dash"].includes(k)))
      return "outline is { color, width, dash }, or null for none.";
    if (o.color !== undefined && !(typeof o.color === "string" && COLOR.test(o.color)))
      return "outline's color is RRGGBB.";
    if (o.width !== undefined && !(points(o.width, 0.25) && o.width <= 1584))
      return "outline's width is in points, from 0.25.";
    if (o.dash !== undefined && !DASH_NAMES.includes(o.dash))
      return `outline's dash is one of ${DASH_NAMES.join(", ")}.`;
  }
  if (c.gradient !== undefined && c.gradient !== null) {
    const g = c.gradient;
    if (
      typeof g !== "object" ||
      (g.variation !== "light" && g.variation !== "dark") ||
      (g.angle !== undefined && !(typeof g.angle === "number" && Number.isFinite(g.angle)))
    )
      return "gradient is { variation: light or dark, angle? in degrees }, or null for none.";
  }
  if (c.shadow !== undefined && c.shadow !== null) {
    const s = c.shadow;
    if (typeof s !== "object") return "shadow is { color, blur, distance, direction }, or null.";
    if (s.color !== undefined && !(typeof s.color === "string" && COLOR.test(s.color)))
      return "shadow's color is RRGGBB.";
    if (
      (s.blur !== undefined && !points(s.blur)) ||
      (s.distance !== undefined && !points(s.distance))
    )
      return "shadow's blur and distance are in points.";
    if (
      s.direction !== undefined &&
      !(typeof s.direction === "number" && Number.isFinite(s.direction))
    )
      return "shadow's direction is in degrees.";
  }
  if (c.adjust !== undefined) {
    const a = c.adjust;
    if (
      !a ||
      typeof a !== "object" ||
      !Object.values(a).every((v) => typeof v === "number" && Math.abs(v) <= MOST_ADJUST)
    )
      return `adjust is { name: value }, its handles' values numbers of at most ${MOST_ADJUST} either way.`;
  }
  if (c.addText !== undefined && (typeof c.addText !== "string" || c.addText.length > MAX_WRITTEN))
    return "addText is text.";
  if (c.chart !== undefined) {
    const d = c.chart;
    const shape = "chart is { categories, series: [{ name, values }], title }.";
    if (!d || typeof d !== "object") return shape;
    const keys = Object.keys(d).filter((k) => d[k as keyof typeof d] !== undefined);
    if (!keys.length || keys.some((k) => !["categories", "series", "title"].includes(k)))
      return shape;
    if (
      d.categories !== undefined &&
      !(
        Array.isArray(d.categories) &&
        d.categories.every(
          (x) => typeof x === "string" || (typeof x === "number" && Number.isFinite(x)),
        )
      )
    )
      return "chart's categories are text, one per row (a scatter's x values as numbers).";
    if (
      d.series !== undefined &&
      !(
        Array.isArray(d.series) &&
        d.series.every(
          (s) =>
            !!s && typeof s === "object" && typeof s.name === "string" && Array.isArray(s.values),
        )
      )
    )
      return "chart's series are [{ name, values }], a value (or null) per category.";
    if (
      d.title !== undefined &&
      d.title !== null &&
      !(typeof d.title === "string" && d.title.trim() && d.title.length <= 4096)
    )
      return "chart's title is text (at most 4096 characters), or null for none.";
  }
  return null;
}

/**
 * @internal Changes the object `handle` names as `change` says, or (nothing asked) says what it
 * is. All or nothing: the caller runs it whole.
 */
export function changeObject(
  context: Context,
  handle: string,
  change: ObjectChange = {},
): Result<Changed> {
  if (context.story) return refuse("invalid", "Objects are named in the body only.");
  const found = resolveObject(context, handle);
  if ("ok" in found) return found;
  const { pos, node } = found;
  const { editor } = context;
  const kind = node.type.name;
  if (!change || typeof change !== "object") return refuse("invalid", "change is an object.");
  const keys = Object.keys(change).filter((k) => change[k as keyof ObjectChange] !== undefined);
  const unknown = keys.find((k) => k !== "delete" && k !== "picture" && !Object.hasOwn(OPTIONS, k));
  if (unknown) return refuse("invalid", `object has no ${unknown}.`);
  const answer = (text: string, made: string[] = []): Result<Changed> => {
    const block = changed(context, [holder(context, pos)]);
    return {
      ok: true,
      ...withUntracked(
        { blocks: block.blocks, text: [text, block.text].filter(Boolean).join("\n") },
        made,
      ),
    };
  };
  if (!keys.length) return answer(described(context, handle, pos));

  // Tracked, alone: what they leave is another object.
  if (change.delete !== undefined || change.picture !== undefined) {
    if (keys.length > 1) return refuse("invalid", "delete and picture go alone: one call each.");
    if (change.delete === true) {
      const at = holder(context, pos);
      editor.dispatch(editor.state.tr.delete(pos, pos + node.nodeSize));
      const block = changed(context, [at]);
      return {
        ok: true,
        ...block,
        text: `Deleted ${handle}, as a tracked deletion.\n${block.text}`,
      };
    }
    if (change.delete !== undefined) return refuse("invalid", "delete is true.");
    return replacePicture(context, handle, pos, node, change.picture);
  }

  const error = checked(change);
  if (error) return refuse("invalid", error);
  for (const key of keys) {
    const option = OPTIONS[key] as (typeof OPTIONS)[string];
    if (!option.kinds.includes(kind) || (key === "chart" && node.attrs.kind !== "chart"))
      return refuse(
        "invalid",
        `${handle} is ${key === "chart" ? "SmartArt" : (KIND_NAMES[kind] ?? kind)}: it takes no ${key}.`,
      );
  }
  const whats = [...new Set(keys.map((k) => (OPTIONS[k] as (typeof OPTIONS)[string]).what))];
  if (!context.untracked) return untrackedRefusal(whats.map((w) => `the ${w} of ${handle}`));
  if (change.decorative === false && change.alt === undefined && !node.attrs.alt)
    return refuse("invalid", "decorative: false needs alt: what it shows.");
  if (change.gradient && (change.fill === null || !(change.fill ?? node.attrs.fill)))
    return refuse("invalid", "A gradient varies the shape's fill color: give fill too.");
  if (change.adjust) {
    // Word cannot open a file whose shape names an adjust value its geometry has not.
    const names = shapeAdjustNames(node);
    const wrong = Object.keys(change.adjust).find((name) => !names.includes(name));
    if (wrong !== undefined)
      return refuse(
        "invalid",
        `${handle} (${node.attrs.geometry as string}) has no adjust value ${quote(wrong)}: ${
          names.length ? `it takes ${names.join(", ")}` : "it takes none"
        }.`,
      );
  }
  // The size as asked, the side left out keeping the proportions: within Word's 22 inches.
  let size: { width: number; height: number } | null = null;
  if (change.width !== undefined || change.height !== undefined) {
    const ratio = Number(node.attrs.height) / Number(node.attrs.width);
    const width = change.width ?? (change.height as number) / ratio;
    const height = change.height ?? (change.width as number) * ratio;
    if (!points(width, 0.1) || !points(height, 0.1))
      return refuse(
        "invalid",
        `Keeping its proportions, ${handle} would be ${pt(width * EMU)} × ${pt(height * EMU)} pt: each side from 0.1 to ${MOST} pt. Give both width and height.`,
      );
    size = { width: Math.round(width * EMU), height: Math.round(height * EMU) };
  }

  const attrs = () => (editor.state.doc.nodeAt(pos) as Node).attrs;
  /** Each change, in the order Word's dialogs make them, with what it is. */
  const steps: [string, () => Command | string][] = [];
  if (change.alt !== undefined || change.decorative !== undefined) {
    const decorative =
      change.decorative ?? (change.alt === undefined && attrs().decorative === true);
    const alt = change.alt ?? (attrs().alt as string | null) ?? "";
    steps.push([
      "alt text",
      () =>
        kind === "picture"
          ? setPictureAlt(pos, alt, decorative)
          : setAlt(pos, alt.trim() || null, decorative),
    ]);
  }
  if (size) {
    const { width, height } = size;
    steps.push(["size", () => setObjectSize(pos, width, height)]);
  }
  if (change.crop !== undefined) {
    const crop = Object.fromEntries(
      Object.entries(change.crop).map(([k, v]) => [k, Math.round(v * 1000)]),
    );
    steps.push(["crop", () => setPictureCrop(pos, crop)]);
  }
  if (change.rotation !== undefined)
    steps.push([
      "rotation",
      () =>
        setObjectSize(
          pos,
          Number(attrs().width),
          Number(attrs().height),
          Math.round((change.rotation as number) * DEGREE),
        ),
    ]);
  if (change.wrap !== undefined)
    steps.push(["wrapping", () => setObjectWrap(pos, change.wrap as ObjectWrap)]);
  const floating = (command: () => Command) => () =>
    attrs().float
      ? command()
      : `${handle} is in line with text: give it a wrap (square…) first, in the same call or before.`;
  if (change.movesWithText !== undefined)
    steps.push([
      "position",
      floating(() => setObjectMovesWithText(pos, change.movesWithText as boolean)),
    ]);
  const p = change.position;
  if (typeof p === "string") steps.push(["position", () => setObjectPosition(pos, p)]);
  else if (p)
    steps.push([
      "position",
      floating(() => {
        const moves = objectMovesWithText(editor.state.doc.nodeAt(pos) as Node);
        return setObjectLayout(pos, {
          ...(p.x !== undefined ? { horizontal: { relativeTo: "margin", offset: p.x * EMU } } : {}),
          ...(p.y !== undefined
            ? { vertical: { relativeTo: moves ? "paragraph" : "margin", offset: p.y * EMU } }
            : {}),
        });
      }),
    ]);
  if (change.distance !== undefined) {
    const distance = Object.fromEntries(
      Object.entries(change.distance).map(([k, v]) => [k, v * EMU]),
    );
    steps.push(["distance from text", floating(() => setObjectLayout(pos, { distance }))]);
  }
  if (change.align !== undefined)
    steps.push(["position", floating(() => alignObject(pos, change.align as ObjectAlign))]);
  if (change.order !== undefined)
    steps.push(["order", floating(() => setObjectOrder(pos, change.order as ObjectOrder))]);
  const look: ShapeLook = {};
  if (change.fill !== undefined) look.fill = change.fill?.toUpperCase() ?? null;
  if (change.outline !== undefined) {
    const o = change.outline;
    look.outline = o && {
      ...(o.color ? { color: o.color.toUpperCase() } : {}),
      ...(o.width !== undefined ? { width: Math.round(o.width * EMU) } : {}),
      ...(o.dash ? { dash: o.dash } : {}),
    };
  }
  if (change.shadow !== undefined) {
    const s = change.shadow;
    look.shadow = s && {
      color: s.color?.toUpperCase() ?? "000000",
      alpha: 40_000,
      blur: Math.round((s.blur ?? 4) * EMU),
      distance: Math.round((s.distance ?? 3) * EMU),
      direction: Math.round(((((s.direction ?? 45) % 360) + 360) % 360) * DEGREE),
    };
  }
  if (Object.keys(look).length || change.gradient !== undefined)
    steps.push([
      "look",
      () => {
        // Of the fill as it is once this call's fill is set.
        const g = change.gradient;
        const fill = (look.fill === undefined ? attrs().fill : look.fill) as string;
        return setShapeLook(pos, {
          ...look,
          ...(g === undefined
            ? {}
            : {
                gradient:
                  g &&
                  gradientVariation(
                    fill,
                    g.variation,
                    g.angle === undefined ? null : Math.round(g.angle * DEGREE),
                  ),
              }),
        });
      },
    ]);
  if (change.adjust !== undefined)
    steps.push(["shape", () => setShapeAdjust(pos, change.adjust as Record<string, number>)]);
  const wanted = change.chart;
  if (wanted && (wanted.categories !== undefined || wanted.series !== undefined))
    steps.push([
      "data",
      () => {
        const now = editor.state.doc.nodeAt(pos) as Node;
        const data = chartData(now);
        if (!data) return `${handle} is SmartArt: it has no data.`;
        if (data.locked)
          return `${handle}'s data is not edited: ${LOCKS[data.locked]}. Its title is.`;
        const categories = wanted.categories?.map(String) ?? data.categories;
        const next = {
          categories,
          // Series kept as they are: a value per category still (fewer categories, fewer values).
          series:
            wanted.series ??
            data.series.map((s) => ({ ...s, values: s.values.slice(0, categories.length) })),
        };
        // As the chart is: nothing to change (no untracked edit to tell of).
        const padded = (values: readonly (number | null)[]) =>
          categories.map((_, k) => values[k] ?? null);
        const same = (a: typeof next, b: typeof next) =>
          JSON.stringify([a.categories, a.series.map((x) => [x.name, padded(x.values)])]) ===
          JSON.stringify([b.categories, b.series.map((x) => [x.name, padded(x.values)])]);
        if (same(next, data)) return () => false;
        const problem = chartDataProblem(now, next);
        return problem ? `${handle}'s data ${problem}.` : setChartData(pos, next);
      },
    ]);
  if (wanted && wanted.title !== undefined)
    steps.push([
      "title",
      () =>
        chartData(editor.state.doc.nodeAt(pos) as Node)
          ? setChartTitle(pos, wanted.title as string | null)
          : `${handle} is SmartArt: it has no title.`,
    ]);
  if (change.addText !== undefined)
    steps.push([
      "text box",
      () =>
        attrs().story
          ? `${handle} has text: edit it by its blocks' handles ([t1]…).`
          : addShapeText(pos),
    ]);

  const made = new Set<string>();
  const same = new Set<string>();
  for (const [what, step] of steps) {
    const command = step();
    if (typeof command === "string") return refuse("invalid", command);
    if (runUntracked(context, command)) made.add(what);
    else same.add(what);
  }
  // The shape's new text, a tracked insertion in its new story.
  if (change.addText && made.has("text box")) {
    const story = editor.story(String(attrs().story));
    const first = story?.state.doc.firstChild;
    if (!story || !first)
      return refuse("refused", "The shape's text could not be added. Nothing was changed.");
    story.dispatch(story.state.tr.insert(1, inline(editor, change.addText)));
  }
  for (const what of made) same.delete(what);
  if (!made.size)
    return refuse(
      "invalid",
      `Nothing was changed: ${handle} is so already, or does not take it (read it: object with handle alone).`,
    );
  const said = [
    described(context, handle, pos),
    ...(same.size ? [`Already so, not changed: ${[...same].join(", ")}.`] : []),
  ];
  return answer(
    said.join("\n"),
    [...made].map((w) => `the ${w} of ${handle}`),
  );
}

/** Change Picture: the new image tracked in place of the old, its width, layout and alt kept. */
function replacePicture(
  context: Context,
  handle: string,
  pos: number,
  node: Node,
  picture: ObjectChange["picture"],
): Result<Changed> {
  if (node.type.name !== "picture")
    return refuse(
      "invalid",
      `${handle} is ${KIND_NAMES[node.type.name]}: only a picture takes picture.`,
    );
  if (!picture || !(picture.data instanceof Uint8Array))
    return refuse("invalid", "picture needs the image's bytes.");
  const info = imageInfo(picture.data);
  const contentType = picture.contentType ?? info?.contentType;
  if (!contentType)
    return refuse(
      "invalid",
      "The image's type could not be told from its bytes: give its contentType.",
    );
  const { editor } = context;
  const a = node.attrs;
  // The old width, the height from the new image; fitted within Word's 22 inches.
  let width = Number(a.width);
  let height =
    info && info.width > 0 && info.height > 0
      ? (width * info.height) / info.width
      : Number(a.height);
  const most = MOST * EMU;
  if (height > most) {
    width = (width * most) / height;
    height = most;
  }
  width = Math.max(1, Math.round(width));
  height = Math.max(1, Math.round(height));
  const at = holder(context, pos);
  editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)));
  const done = editor.run(
    insertPicture(
      {
        contentType,
        data: `data:${contentType};base64,${base64(picture.data)}`,
        width,
        height,
        ...(a.alt ? { alt: a.alt as string } : {}),
        ...(a.title ? { title: a.title as string } : {}),
        decorative: a.decorative === true,
      },
      { requireAlt: false },
    ),
  );
  if (!done)
    return refuse(
      "refused",
      "The picture could not be changed: its bytes are not an image the document holds. Nothing was changed.",
    );
  // The new one is before the caret; its layout and the drawing it was read from (a border,
  // effects) as the old one's, uncropped, part of its tracked insertion.
  const made = editor.state.selection.from - 1;
  const fresh = editor.state.doc.nodeAt(made);
  if (fresh?.type.name === "picture")
    editor.dispatch(
      editor.state.tr
        .setNodeMarkup(made, fresh.type, {
          ...fresh.attrs,
          float: a.float,
          rotation: a.rotation,
          ext: a.ext,
          ...(a.ext ? { crop: {} } : {}),
        })
        .setMeta(untrackedMeta, true),
    );
  const block = changed(context, [at]);
  return {
    ok: true,
    ...block,
    text: `Changed the picture of ${handle}, as a tracked deletion and insertion.\n${block.text}`,
  };
}
