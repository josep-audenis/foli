/**
 * Shapes (Phase 34, ADR-0017): Insert ▸ Shapes. A new shape is a `shape` node floating in front
 * of the text, placed from its paragraph and column, filled and lined as Word's default style
 * draws one (the theme's first accent), selected.
 */

import { deepEqual } from "../model/attrs.js";
import type { Node } from "../model/index.js";
import { parseContent } from "../v3/document.js";
import {
  type ColorChangeJSON,
  type ColorLinkJSON,
  changedColor,
  STANDARD_COLORS,
  themeColor,
} from "../v3/themecolor.js";
import { attempt } from "./attempt.js";
import { closeHistory } from "./history.js";
import { NodeSelection, Selection } from "./selection.js";
import type { Command, EditorState } from "./state.js";
import { freshTextBoxId } from "./textboxes.js";
import { trackState } from "./track.js";
import { StoryStep, storyBody, wordContext } from "./word.js";

/** Lines Word draws without a fill, from corner to corner. */
const LINES = new Set(["line", "straightConnector1", "bentConnector3", "curvedConnector3"]);

/** What `insertShape` makes. */
export interface InsertShapeOptions {
  /** In EMU (default an inch square: Word's size for a click without dragging). */
  width?: number;
  height?: number;
  /** From its paragraph's column (`horizontal`) and top (`vertical`), in EMU (default 0). */
  horizontal?: number;
  vertical?: number;
  /** A line drawn right to left or bottom to top: mirrored (a line goes from corner to corner). */
  flipH?: boolean;
  flipV?: boolean;
  /** Where its anchor goes (a paragraph's inline position; default: the selection's end). */
  pos?: number;
}

const INCH = 914_400;

/** A shape's gradient fill: its stops, linear at `angle` or from the center (`path`). */
export interface ShapeGradient {
  /** Position in 1000ths of a percent (0 to 100 000) and RRGGBB (of the theme: `theme`); two at least. */
  stops: { position: number; color: string; theme?: ColorLinkJSON }[];
  /** Clockwise from left to right, in 60 000ths of a degree. */
  angle?: number;
  /** The angle in the shape's box made square (`a:lin scaled="1"`): a diagonal corner to corner. */
  scaled?: boolean;
  path?: "circle" | "rect" | "shape";
}

/**
 * Word's Shape Fill ▸ Gradient of `color` (RRGGBB): a Light Variation (the color's tints, 66%,
 * 44.5% and 23.5%, saturated 160%) or a Dark Variation (its shades, 30%, 67.5% and 100%, saturated
 * 115%), linear at `angle` (60 000ths of a degree; Linear Down is 5 400 000) or, null, From Center.
 * With `theme`, `color`'s link to the theme, its stops follow the theme.
 */
export function gradientVariation(
  color: string,
  variation: "light" | "dark",
  angle: number | null,
  theme?: ColorLinkJSON | null,
): ShapeGradient {
  const type = variation === "light" ? "tint" : "shade";
  const satMod = { type: "satMod" as const, value: variation === "light" ? 160_000 : 115_000 };
  const steps = variation === "light" ? [66_000, 44_500, 23_500] : [30_000, 67_500, 100_000];
  return {
    stops: steps.map((value, i) => {
      const mods: ColorChangeJSON[] = [{ type, value }, satMod];
      return {
        position: i * 50_000,
        color: changedColor(color, mods),
        ...(theme ? { theme: { color: theme.color, mods: [...(theme.mods ?? []), ...mods] } } : {}),
      };
    }),
    // Word's gallery scales a linear one with the shape (`a:lin scaled="1"`).
    ...(angle === null ? { path: "circle" as const } : { angle, scaled: true }),
  };
}

/** A shape's outer shadow (DrawingML's `a:outerShdw`). */
export interface ShapeShadow {
  /** RRGGBB, at `alpha` opacity (1000ths of a percent; missing: opaque). */
  color: string;
  /** Its link to the theme, when it follows it. */
  theme?: ColorLinkJSON;
  alpha?: number;
  /** In EMU. */
  blur?: number;
  distance?: number;
  /** Where it falls, clockwise from the right, in 60 000ths of a degree. */
  direction?: number;
  /** The point it is aligned to (`tl`…`br`; missing: `b`) and its size (1000ths of a percent). */
  align?: string;
  scaleX?: number;
  scaleY?: number;
}

/**
 * Inserts a shape of DrawingML preset `geometry` (Insert ▸ Shapes, 34.3): floating in front of
 * the text, placed from its paragraph's column and top, filled with the theme's first accent and
 * lined with its dark shade (a line: the accent, 0.5 pt; an arrow with its end), one undo step.
 * Selects it. Not in a story (shortcut: Word also puts shapes in headers; as `insertTextBox`).
 */
export function insertShape(geometry: string, options: InsertShapeOptions = {}): Command {
  return (state, dispatch) => {
    if (!wordContext(state) || storyBody(state)) return false;
    const pos = options.pos ?? state.selection.to;
    if (pos < 0 || pos > state.doc.content.size) return false;
    // Not in a paragraph (a cell selection's end): the nearest one.
    const $at = state.doc.resolve(pos);
    const $pos = $at.parent.inlineContent ? $at : Selection.near($at).$to;
    if (!$pos.parent.inlineContent) return false;
    const width = Math.max(0, Math.round(options.width ?? INCH));
    const height = Math.max(0, Math.round(options.height ?? INCH));
    const accent = accentOf(state);
    const dark: ColorChangeJSON[] = [{ type: "shade", value: 15_000 }];
    const line = LINES.has(geometry);
    let node: ReturnType<typeof state.schema.node>;
    try {
      node = state.schema.node("shape", {
        geometry,
        width,
        height,
        float: {
          horizontal: { relativeTo: "column", offset: Math.round(options.horizontal ?? 0) },
          vertical: { relativeTo: "paragraph", offset: Math.round(options.vertical ?? 0) },
          wrap: "inFront",
          distance: { top: 0, bottom: 0, left: 114_300, right: 114_300 },
        },
        ...(options.flipH ? { flipH: true } : {}),
        ...(options.flipV ? { flipV: true } : {}),
        ...(line ? { fill: null } : { fill: accent.color, fillTheme: accent.theme }),
        outline: line
          ? {
              ...accent,
              width: 6350,
              ...(geometry === "straightConnector1" ? { tail: { type: "triangle" } } : {}),
            }
          : {
              color: changedColor(accent.color, dark),
              theme: { ...accent.theme, mods: dark },
              width: 12_700,
            },
      });
      node.check();
    } catch {
      return false;
    }
    if (!dispatch) return true;
    const tr = state.tr.setMeta(closeHistory, true);
    tr.insert($pos.pos, node);
    tr.setSelection(NodeSelection.create(tr.doc, $pos.pos));
    dispatch(tr);
    return true;
  };
}

/** The theme's first accent (Office's without a theme) and its link. */
const accentOf = (state: EditorState): { color: string; theme: ColorLinkJSON } => ({
  color: (
    themeColor(wordContext(state)?.envelope.theme, "accent1") ?? (STANDARD_COLORS.accent1 as string)
  ).toUpperCase(),
  theme: { color: "accent1" },
});

/** The shape at `pos`, or null. */
const shapeAt = (state: EditorState, pos: number) => {
  const node = pos >= 0 && pos < state.doc.content.size ? state.doc.nodeAt(pos) : null;
  return node?.type.name === "shape" ? node : null;
};

/**
 * The adjust values (`a:avLst`) of the presets Foli draws and their defaults, as ECMA-376's
 * `presetShapeDefinitions.xml` defines them (the view draws with the same: a test keeps the two
 * the same). Word cannot open a file whose shape names another, or gives some of a preset's
 * values and not all.
 */
export const PRESET_ADJUSTS: Readonly<Record<string, Readonly<Record<string, number>>>> = {
  roundRect: { adj: 16667 },
  snip1Rect: { adj: 16667 },
  snip2SameRect: { adj1: 16667, adj2: 0 },
  round1Rect: { adj: 16667 },
  round2SameRect: { adj1: 16667, adj2: 0 },
  triangle: { adj: 50000 },
  parallelogram: { adj: 25000 },
  trapezoid: { adj: 25000 },
  pentagon: { hf: 105146, vf: 110557 },
  hexagon: { adj: 25000, vf: 115470 },
  octagon: { adj: 29289 },
  plus: { adj: 25000 },
  can: { adj: 25000 },
  cube: { adj: 25000 },
  donut: { adj: 25000 },
  frame: { adj1: 12500 },
  plaque: { adj: 16667 },
  foldedCorner: { adj: 16667 },
  smileyFace: { adj: 4653 },
  rightArrow: { adj1: 50000, adj2: 50000 },
  leftArrow: { adj1: 50000, adj2: 50000 },
  upArrow: { adj1: 50000, adj2: 50000 },
  downArrow: { adj1: 50000, adj2: 50000 },
  leftRightArrow: { adj1: 50000, adj2: 50000 },
  upDownArrow: { adj1: 50000, adj2: 50000 },
  quadArrow: { adj1: 22500, adj2: 22500, adj3: 22500 },
  stripedRightArrow: { adj1: 50000, adj2: 50000 },
  notchedRightArrow: { adj1: 50000, adj2: 50000 },
  homePlate: { adj: 50000 },
  chevron: { adj: 50000 },
  star4: { adj: 12500 },
  star5: { adj: 19098, hf: 105146, vf: 110557 },
  star6: { adj: 28868, hf: 115470 },
  wedgeRectCallout: { adj1: -20833, adj2: 62500 },
  wedgeRoundRectCallout: { adj1: -20833, adj2: 62500, adj3: 16667 },
  wedgeEllipseCallout: { adj1: -20833, adj2: 62500 },
  bentConnector3: { adj1: 50000 },
  curvedConnector3: { adj1: 50000 },
};

/**
 * The adjust values `node` (a shape) takes: its preset's when Foli draws it (none: `rect`,
 * `ellipse`…), else those its file gave it.
 */
export function shapeAdjustNames(node: Node): string[] {
  const own = Object.keys((node.attrs.adjust ?? {}) as object);
  const preset = PRESET_ADJUSTS[String(node.attrs.geometry)];
  return preset ? [...new Set([...Object.keys(preset), ...own])] : own;
}

/**
 * Sets adjust values of the shape at `pos` (34.4: its yellow handles; `{ adj: 25000 }`, merged
 * with those it has, a preset's others at their defaults: Word wants all or none), one undo
 * step, kept selected. Not while tracking, nor with a name its geometry does not take
 * (`shapeAdjustNames`).
 */
export function setShapeAdjust(pos: number, adjust: Readonly<Record<string, number>>): Command {
  return (state, dispatch) => {
    const node = shapeAt(state, pos);
    if (!node || trackState(state)?.on === true) return false;
    const names = shapeAdjustNames(node);
    if (Object.keys(adjust).some((name) => !names.includes(name))) return false;
    const now = (node.attrs.adjust ?? {}) as Record<string, number>;
    const next = { ...PRESET_ADJUSTS[String(node.attrs.geometry)], ...now };
    for (const [name, value] of Object.entries(adjust))
      if (Number.isFinite(value)) next[name] = Math.round(value);
    if (Object.entries(next).every(([name, value]) => now[name] === value)) return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(closeHistory, true);
      tr.setNodeMarkup(pos, node.type, { ...node.attrs, adjust: next });
      if (state.selection instanceof NodeSelection && state.selection.from === pos)
        tr.setSelection(NodeSelection.create(tr.doc, pos));
    });
  };
}

/**
 * Gives the shape at `pos` text (34.4: typing on a selected shape, as Word does): a story of kind
 * `textBox` with an empty paragraph, the text centered in the shape as Word's new shapes have it,
 * white on its fill (black without one). One undo step; false when it has text, is a line, is in
 * a story, or while tracking.
 */
export function addShapeText(pos: number): Command {
  return (state, dispatch) => {
    const node = shapeAt(state, pos);
    if (
      !node ||
      node.attrs.story ||
      LINES.has(String(node.attrs.geometry)) ||
      storyBody(state) ||
      trackState(state)?.on === true
    )
      return false;
    if (!dispatch) return true;
    const id = freshTextBoxId(state);
    const tr = state.tr.setMeta(closeHistory, true);
    tr.setNodeMarkup(pos, node.type, {
      ...node.attrs,
      story: id,
      verticalAlign: node.attrs.verticalAlign ?? "center",
      // Light on its fill, as Word's style has it; dark on none.
      ...(node.attrs.textColor
        ? {}
        : node.attrs.fillTheme
          ? {
              // On a color of the theme, the theme's own light, as Word's shape style.
              textColor: themeColor(wordContext(state)?.envelope.theme, "lt1") ?? "FFFFFF",
              textColorTheme: { color: "lt1" },
            }
          : { textColor: node.attrs.fill ? "FFFFFF" : "000000" }),
    });
    if (state.selection instanceof NodeSelection && state.selection.from === pos)
      tr.setSelection(NodeSelection.create(tr.doc, pos));
    tr.step(
      new StoryStep(id, null, {
        kind: "textBox",
        doc: parseContent(
          {
            type: "doc",
            content: [{ type: "paragraph", attrs: { justification: "center" } }],
          },
          { schema: state.schema },
        ),
      }),
    );
    dispatch(tr);
    return true;
  };
}

/** What `setShapeLook` sets of a shape or a text box; what is left out stays. */
export interface ShapeLook {
  /** RRGGBB, or null for no fill (a gradient goes). */
  fill?: string | null;
  /** The fill's link to the theme, given with `fill`: without it the fill is a color of its own. */
  fillTheme?: ColorLinkJSON | null;
  /**
   * The line: null for none, else what changes of it (a line made where there was none is
   * black, ¾ pt, unless said). A text box's line has a color and a width only.
   */
  outline?: {
    color?: string;
    /** The color's link to the theme, given with `color`: without it, a color of its own. */
    theme?: ColorLinkJSON | null;
    width?: number;
    dash?: string | null;
    head?: { type: string; width?: string; length?: string } | null;
    tail?: { type: string; width?: string; length?: string } | null;
  } | null;
  /** A shape's text color where its text sets none (a style's). */
  textColor?: string | null;
  /** Its link to the theme, given with `textColor`. */
  textColorTheme?: ColorLinkJSON | null;
  /** A shape's gradient fill (Shape Fill ▸ Gradient, 42.12), or null for its color alone. */
  gradient?: ShapeGradient | null;
  /** A shape's outer shadow (Shape Effects ▸ Shadow, 42.12), or null for none. */
  shadow?: ShapeShadow | null;
}

/**
 * Sets the fill, gradient, line, shadow and text color of the shape or text box at `pos` (34.5,
 * 42.12: Shape Format's Shape Fill, Shape Outline, Shape Effects and Shape Styles; a text box takes
 * a fill and a line), one undo step, kept selected. Not while tracking (Word records no change of
 * a shape's look).
 */
export function setShapeLook(pos: number, look: ShapeLook): Command {
  return (state, dispatch) => {
    const node = pos >= 0 && pos < state.doc.content.size ? state.doc.nodeAt(pos) : null;
    const name = node?.type.name;
    if (!node || (name !== "shape" && name !== "textBox") || trackState(state)?.on === true)
      return false;
    const attrs: Record<string, unknown> = { ...node.attrs };
    if (look.fill !== undefined) {
      attrs.fill = look.fill;
      attrs.fillTheme = (look.fill && look.fillTheme) || null;
      if (name === "shape") attrs.gradient = null;
    }
    if (look.outline !== undefined) {
      if (look.outline === null) attrs.outline = null;
      else {
        const was = (node.attrs.outline ?? { color: "000000", width: 9525 }) as Record<
          string,
          unknown
        >;
        const next: Record<string, unknown> = { ...was };
        if (look.outline.color !== undefined) delete next.theme;
        for (const [key, value] of Object.entries(look.outline)) {
          // Solid is no dash.
          if (value === null || (key === "dash" && value === "solid")) delete next[key];
          else if (value !== undefined) next[key] = value;
        }
        const { color, theme, width } = next;
        attrs.outline = name === "textBox" ? { color, ...(theme ? { theme } : {}), width } : next;
      }
    }
    if (look.textColor !== undefined && name === "shape") {
      attrs.textColor = look.textColor;
      attrs.textColorTheme = (look.textColor && look.textColorTheme) || null;
    }
    if (look.gradient !== undefined && name === "shape") attrs.gradient = look.gradient;
    if (look.shadow !== undefined && name === "shape") attrs.shadow = look.shadow;
    if (deepEqual(attrs, node.attrs)) return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(closeHistory, true);
      tr.setNodeMarkup(pos, node.type, attrs);
      if (state.selection instanceof NodeSelection && state.selection.from === pos)
        tr.setSelection(NodeSelection.create(tr.doc, pos));
    });
  };
}
