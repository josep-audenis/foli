/**
 * Word's Layout Options for pictures and text boxes (33.4): how text wraps around an object, in
 * line with it or floating, whether it moves with its paragraph or stays fixed on the page, and
 * where it is (Position's presets, the Layout dialog's values). One undo step each; not while
 * tracking (Foli does not record an object's layout change, as it does not its size).
 */

import type { Node } from "../model/index.js";
import { attempt } from "./attempt.js";
import { closeHistory } from "./history.js";
import { NodeSelection, type Selection, TextSelection } from "./selection.js";
import { type Command, type EditorState, Plugin, PluginKey } from "./state.js";
import { trackedMove, trackState } from "./track.js";

/** How text goes around an object: `inline` is in line with text (no `float`). */
export type ObjectWrap =
  | "inline"
  | "square"
  | "tight"
  | "through"
  | "topAndBottom"
  | "behind"
  | "inFront";

/** Word's wrapping options, in its menu's order. */
export const OBJECT_WRAPS: readonly ObjectWrap[] = [
  "inline",
  "square",
  "tight",
  "through",
  "topAndBottom",
  "behind",
  "inFront",
];

/** Where an object's float says it is on one axis: from what, by an offset (EMU) or aligned. */
export interface ObjectAxis {
  relativeTo: string;
  offset?: number;
  align?: string;
}

/**
 * Where an object is drawn, in CSS px from its page's top left corner, with its paragraph's top
 * and its column's left edge: what a change of layout keeps it at (`view.objectPlacement`).
 */
export interface ObjectPlacement {
  left: number;
  top: number;
  paragraphTop: number;
  columnLeft: number;
}

/** EMU per CSS px. */
const EMU_PER_PX = 9525;
/**
 * What Layout Options, Size and Arrange work on: pictures, text boxes, shapes (Phase 34), charts
 * and SmartArt (Phase 40).
 */
const OBJECTS = new Set(["picture", "textBox", "shape", "graphic"]);
/** Those that turn (a text box that turns is a shape, ADR-0017). */
const ROTATES = new Set(["picture", "shape"]);
const emu = (px: number) => Math.round(px * EMU_PER_PX);

/**
 * The selected picture, text box, shape, chart or SmartArt graphic (a node selection of one) and
 * its position, if any.
 */
export function selectedObject(state: EditorState): { node: Node; pos: number } | null {
  const { selection } = state;
  const name = selection instanceof NodeSelection ? selection.node.type.name : "";
  return OBJECTS.has(name)
    ? { node: (selection as NodeSelection).node, pos: selection.from }
    : null;
}

/**
 * What going to `from..to` of `doc` selects: the one picture or other object that is there, or the
 * text. For `@folijs/core/internal`.
 */
export function rangeSelection(doc: Node, from: number, to: number): Selection {
  const node = to - from === 1 ? doc.nodeAt(from) : null;
  return node && OBJECTS.has(node.type.name)
    ? NodeSelection.create(doc, from)
    : TextSelection.create(doc, from, to);
}

/** How text goes around `node` (a picture or a text box). */
export function objectWrap(node: Node): ObjectWrap {
  const float = node.attrs.float as { wrap?: ObjectWrap } | null;
  return float?.wrap ?? "inline";
}

/** Whether `node` moves with its paragraph (false: fixed on the page; in line: true). */
export function objectMovesWithText(node: Node): boolean {
  const float = node.attrs.float as { vertical?: ObjectAxis } | null;
  const from = float?.vertical?.relativeTo;
  return !float || from === "paragraph" || from === "line";
}

const objectAt = (state: EditorState, pos: number) => {
  const node = pos >= 0 && pos < state.doc.content.size ? state.doc.nodeAt(pos) : null;
  return node && OBJECTS.has(node.type.name) ? node : null;
};

/** The object at `pos` with `float` (null: in line), kept selected if it was. */
function setFloat(
  pos: number,
  float: (node: Node) => Record<string, unknown> | null,
  /** Other attributes set in the same step (a size, a rotation: the Layout dialog's OK). */
  more: (node: Node) => Record<string, unknown> = () => ({}),
): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node || trackState(state)?.on === true) return false;
    const next = float(node);
    const extra = more(node);
    const changes = Object.entries(extra).some(([key, value]) => node.attrs[key] !== value);
    if (!changes && JSON.stringify(next) === JSON.stringify(node.attrs.float ?? null)) return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(closeHistory, true);
      tr.setNodeMarkup(pos, node.type, { ...node.attrs, ...extra, float: next });
      if (state.selection instanceof NodeSelection && state.selection.from === pos)
        tr.setSelection(NodeSelection.create(tr.doc, pos));
    });
  };
}

/** Word's distance from text for a new floating object: 0.125" left and right. */
const DISTANCE = { top: 0, bottom: 0, left: 114_300, right: 114_300 };

/**
 * Wraps the object at `pos` as `wrap`. Floating from in line, it stays where `placement` says it
 * is drawn (else at its paragraph's top left), moving with its paragraph; in line, it loses its
 * position. Between floating kinds only the wrapping changes.
 */
export function setObjectWrap(pos: number, wrap: ObjectWrap, placement?: ObjectPlacement): Command {
  return setFloat(pos, (node) => {
    if (wrap === "inline") return null;
    const float = node.attrs.float as Record<string, unknown> | null;
    if (float) return { ...float, wrap };
    return {
      horizontal: {
        relativeTo: "column",
        offset: placement ? emu(placement.left - placement.columnLeft) : 0,
      },
      vertical: {
        relativeTo: "paragraph",
        offset: placement ? emu(placement.top - placement.paragraphTop) : 0,
      },
      wrap,
      side: "bothSides",
      distance: DISTANCE,
      allowOverlap: true,
      layoutInCell: true,
    };
  });
}

/**
 * Word's "Move with text" (`moves`) or "Fix position on page": the object's vertical position
 * against its paragraph or the page, kept where `placement` says it is drawn. In line: nothing.
 */
export function setObjectMovesWithText(
  pos: number,
  moves: boolean,
  placement?: ObjectPlacement,
): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node?.attrs.float || objectMovesWithText(node) === moves) return false;
    return setFloat(pos, (n) => {
      const float = n.attrs.float as Record<string, unknown>;
      const vertical = float.vertical as ObjectAxis;
      // Not drawn (no placement): its offset as it is, only what it is from changes.
      const top = placement
        ? emu(moves ? placement.top - placement.paragraphTop : placement.top)
        : (vertical.offset ?? 0);
      return { ...float, vertical: { relativeTo: moves ? "paragraph" : "page", offset: top } };
    })(state, dispatch);
  };
}

/** What the Layout dialog sets of a floating object (33.4); what is left out stays. */
export interface ObjectLayout {
  horizontal?: ObjectAxis;
  vertical?: ObjectAxis;
  side?: "bothSides" | "left" | "right" | "largest";
  /** In EMU. */
  distance?: { top?: number; bottom?: number; left?: number; right?: number };
  allowOverlap?: boolean;
  layoutInCell?: boolean;
}

/**
 * Sets what `layout` gives of the floating object at `pos`: its position, the sides text goes on,
 * its distance from text, overlap and layout in a table cell. In line: nothing (wrap it first).
 */
export function setObjectLayout(pos: number, layout: ObjectLayout): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node?.attrs.float) return false;
    return setFloat(pos, (n) => {
      const float = n.attrs.float as Record<string, unknown>;
      const axis = (a: ObjectAxis | undefined, start: string) =>
        a &&
        (typeof a.offset === "number"
          ? { relativeTo: a.relativeTo, offset: Math.round(a.offset) }
          : { relativeTo: a.relativeTo, align: a.align ?? start });
      return {
        ...float,
        ...(layout.horizontal ? { horizontal: axis(layout.horizontal, "left") } : {}),
        ...(layout.vertical ? { vertical: axis(layout.vertical, "top") } : {}),
        ...(layout.side ? { side: layout.side } : {}),
        ...(layout.distance
          ? {
              distance: {
                ...DISTANCE,
                ...(float.distance as object),
                ...Object.fromEntries(
                  Object.entries(layout.distance)
                    .filter(([, v]) => typeof v === "number")
                    .map(([k, v]) => [k, Math.max(0, Math.round(v as number))]),
                ),
              },
            }
          : {}),
        ...(layout.allowOverlap !== undefined ? { allowOverlap: layout.allowOverlap } : {}),
        ...(layout.layoutInCell !== undefined ? { layoutInCell: layout.layoutInCell } : {}),
      };
    })(state, dispatch);
  };
}

/** Word's Position presets ("With Text Wrapping"): against the margins, aligned. */
export const OBJECT_POSITIONS = {
  topLeft: ["left", "top"],
  topCenter: ["center", "top"],
  topRight: ["right", "top"],
  middleLeft: ["left", "center"],
  middleCenter: ["center", "center"],
  middleRight: ["right", "center"],
  bottomLeft: ["left", "bottom"],
  bottomCenter: ["center", "bottom"],
  bottomRight: ["right", "bottom"],
} as const;

export type ObjectPosition = keyof typeof OBJECT_POSITIONS;

/**
 * Puts the object at `pos` at one of Word's Position presets: aligned in the margins, fixed on
 * the page, wrapped square (as Word's menu does; one behind or in front of text keeps that).
 */
export function setObjectPosition(pos: number, position: ObjectPosition): Command {
  const [h, v] = OBJECT_POSITIONS[position];
  return setFloat(pos, (node) => {
    const float = node.attrs.float as Record<string, unknown> | null;
    const keeps = float?.wrap === "behind" || float?.wrap === "inFront";
    return {
      ...(float ?? {
        side: "bothSides",
        distance: DISTANCE,
        allowOverlap: true,
        layoutInCell: true,
      }),
      wrap: keeps ? float?.wrap : "square",
      horizontal: { relativeTo: "margin", align: h },
      vertical: { relativeTo: "margin", align: v },
    };
  });
}

/** The preset the object at `node` is at, if any. */
export function objectPosition(node: Node): ObjectPosition | null {
  const float = node.attrs.float as { horizontal?: ObjectAxis; vertical?: ObjectAxis } | null;
  if (!float) return null;
  for (const [key, [h, v]] of Object.entries(OBJECT_POSITIONS))
    if (
      float.horizontal?.relativeTo === "margin" &&
      float.horizontal.align === h &&
      float.vertical?.relativeTo === "margin" &&
      float.vertical.align === v
    )
      return key as ObjectPosition;
  return null;
}

/** A floating object's layout as the Layout dialog sets it whole (33.4): `checkFloat`'s shape. */
export interface ObjectFloat {
  horizontal: ObjectAxis;
  vertical: ObjectAxis;
  wrap: Exclude<ObjectWrap, "inline">;
  side?: "bothSides" | "left" | "right" | "largest";
  /** In EMU. */
  distance?: { top?: number; bottom?: number; left?: number; right?: number };
  allowOverlap?: boolean;
  layoutInCell?: boolean;
}

/**
 * Sets the whole layout of the object at `pos` (the Layout dialog's OK): `float`, or null for in
 * line with text. One undo step; not while tracking.
 */
export function setObjectFloat(
  pos: number,
  float: ObjectFloat | null,
  /** Its size in EMU and, for a picture, its rotation (60 000ths of a degree), set with it. */
  size?: { width: number; height: number; rotation?: number },
): Command {
  const more = (node: Node): Record<string, unknown> => {
    if (!size || !validSize(size.width) || !validSize(size.height)) return {};
    const rotation =
      size.rotation === undefined || !ROTATES.has(node.type.name) || !Number.isFinite(size.rotation)
        ? undefined
        : ((Math.round(size.rotation) % TURN) + TURN) % TURN;
    return {
      width: size.width,
      height: size.height,
      ...(rotation === undefined ? {} : { rotation }),
    };
  };
  return setFloat(
    pos,
    (node) => {
      if (!float) return null;
      const own = (node.attrs.float ?? {}) as Record<string, unknown>;
      const axis = (a: ObjectAxis, start: string) =>
        typeof a.offset === "number"
          ? { relativeTo: a.relativeTo, offset: Math.round(a.offset) }
          : { relativeTo: a.relativeTo, align: a.align ?? start };
      const distance = { ...DISTANCE, ...(own.distance as object), ...float.distance };
      return {
        ...own,
        horizontal: axis(float.horizontal, "left"),
        vertical: axis(float.vertical, "top"),
        wrap: float.wrap,
        side: float.side ?? (own.side as string | undefined) ?? "bothSides",
        distance: Object.fromEntries(
          Object.entries(distance).map(([k, v]) => [k, Math.max(0, Math.round(Number(v) || 0))]),
        ),
        allowOverlap: float.allowOverlap ?? (own.allowOverlap as boolean | undefined) ?? true,
        layoutInCell: float.layoutInCell ?? (own.layoutInCell as boolean | undefined) ?? true,
      };
    },
    more,
  );
}

const MAX_EMU = 2_147_483_647;
const validSize = (n: number) => Number.isInteger(n) && n >= 1 && n <= MAX_EMU;
/** A turn, in DrawingML's 60 000ths of a degree. */
const TURN = 21_600_000;

/**
 * Sets the size (EMU) of the picture or text box at `pos` and, for a picture, its rotation
 * (clockwise, 60 000ths of a degree; left out: as it is): Word's Size dialog and a resize by its
 * handle (33.5). One undo step, the object kept selected; not while tracking.
 */
export function setObjectSize(
  pos: number,
  width: number,
  height: number,
  rotation?: number,
): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node || trackState(state)?.on === true) return false;
    if (!validSize(width) || !validSize(height)) return false;
    const turn =
      rotation === undefined || !ROTATES.has(node.type.name) || !Number.isFinite(rotation)
        ? undefined
        : ((Math.round(rotation) % TURN) + TURN) % TURN;
    const same =
      node.attrs.width === width &&
      node.attrs.height === height &&
      (turn === undefined || (node.attrs.rotation ?? 0) === turn);
    if (same) return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(closeHistory, true);
      tr.setNodeMarkup(pos, node.type, {
        ...node.attrs,
        width,
        height,
        ...(turn === undefined ? {} : { rotation: turn }),
      });
      if (state.selection instanceof NodeSelection && state.selection.from === pos)
        tr.setSelection(NodeSelection.create(tr.doc, pos));
    });
  };
}

const cropKey = new PluginKey<number | null>("crop");

/** The picture being cropped on the page (Picture Format ▸ Crop, 33.5): its position, or null. */
export function croppingAt(state: EditorState): number | null {
  return cropKey.getState(state) ?? null;
}

/**
 * Word's Crop button: crop handles on the selected picture's edges, or off again. Not while
 * tracking (a crop is not recorded).
 */
export const toggleCrop: Command = (state, dispatch) => {
  const picture = selectedObject(state);
  if (picture?.node.type.name !== "picture" || trackState(state)?.on === true) return false;
  // shortcut: a rotated picture is cropped by the picture dialog only (handles would need the
  // drag turned with it).
  if (Number(picture.node.attrs.rotation ?? 0) % TURN !== 0) return false;
  if (cropKey.getState(state) === undefined) return false;
  dispatch?.(state.tr.setMeta(cropKey, croppingAt(state) === null ? picture.pos : null));
  return true;
};

/**
 * Keeps crop mode on its picture while it stays selected (its position mapped through edits).
 * @internal
 */
export function cropPlugin(): Plugin {
  return new Plugin({
    key: cropKey,
    state: {
      init: () => null,
      apply(tr, value: number | null, _old, next) {
        const meta = tr.getMeta(cropKey) as number | null | undefined;
        let pos = meta !== undefined ? meta : value;
        if (pos !== null && tr.docChanged) pos = tr.mapping.map(pos);
        const { selection } = next;
        const kept =
          pos !== null &&
          trackState(next)?.on !== true &&
          selection instanceof NodeSelection &&
          selection.from === pos &&
          selection.node.type.name === "picture" &&
          // Turned (a rotate button), it is no longer cropped on the page.
          Number(selection.node.attrs.rotation ?? 0) % TURN === 0;
        return kept ? pos : null;
      },
    },
  });
}

/** Word's first `relativeHeight`, and the gap between new ones. */
const Z_BASE = 251_658_240;
const Z_STEP = 1024;

/** The floating objects of the body in document order, with where each is front to back. */
function stacking(state: EditorState): { pos: number; z: number }[] {
  const out: { pos: number; z: number }[] = [];
  state.doc.descendants((node, pos) => {
    const float = node.attrs.float as { zOrder?: number } | null | undefined;
    if (OBJECTS.has(node.type.name) && float)
      out.push({ pos, z: float.zOrder ?? Z_BASE + out.length * Z_STEP });
    return true;
  });
  return out;
}

/** How Bring Forward and Send Backward move an object. */
export type ObjectOrder = "forward" | "front" | "backward" | "back";

/**
 * Word's Bring Forward, Bring to Front, Send Backward and Send to Back for the floating object at
 * `pos` (33.6). The body's floating objects are put in order, back to front (by `float.zOrder`;
 * one without counts where it stands in the document, among those without, ties by place), the
 * object moved in that order, and every one given its rank as its `zOrder` (Word's
 * `relativeHeight` steps): what is drawn and written is then always the order shown. One undo
 * step; not while tracking; false where it would not move.
 */
export function setObjectOrder(pos: number, order: ObjectOrder): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node?.attrs.float || trackState(state)?.on === true) return false;
    const stack = stacking(state)
      .map((o, i) => ({ ...o, i }))
      .sort((a, b) => a.z - b.z || a.i - b.i);
    const at = stack.findIndex((o) => o.pos === pos);
    if (at < 0) return false;
    const to =
      order === "front"
        ? stack.length - 1
        : order === "back"
          ? 0
          : order === "forward"
            ? Math.min(at + 1, stack.length - 1)
            : Math.max(at - 1, 0);
    if (to === at) return false;
    const [moved] = stack.splice(at, 1);
    stack.splice(to, 0, moved as (typeof stack)[number]);
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(closeHistory, true);
      stack.forEach((o, rank) => {
        const n = tr.doc.nodeAt(o.pos) as Node;
        const float = n.attrs.float as Record<string, unknown>;
        const zOrder = Z_BASE + rank * Z_STEP;
        if (float.zOrder !== zOrder)
          tr.setNodeMarkup(o.pos, n.type, { ...n.attrs, float: { ...float, zOrder } });
      });
      if (state.selection instanceof NodeSelection && state.selection.from === pos)
        tr.setSelection(NodeSelection.create(tr.doc, pos));
    });
  };
}

/** Word's Align for one object: against the margins. */
export type ObjectAlign = "left" | "center" | "right" | "top" | "middle" | "bottom";

/**
 * Word's Align (Align Left … Align Bottom) for the floating object at `pos` (33.6): aligned in
 * the margins on that axis, the other axis kept. One undo step; not while tracking.
 */
export function alignObject(pos: number, align: ObjectAlign): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node?.attrs.float) return false;
    const across = align === "left" || align === "center" || align === "right";
    return setFloat(pos, (n) => ({
      ...(n.attrs.float as Record<string, unknown>),
      [across ? "horizontal" : "vertical"]: {
        relativeTo: "margin",
        align: align === "middle" ? "center" : align,
      },
    }))(state, dispatch);
  };
}

/** How far an arrow key moves a floating object (Word's 0.08" grid step); with Ctrl, a pixel. */
export const NUDGE = { step: 73_152, fine: EMU_PER_PX } as const;

/**
 * Where a dragged object is let go (44.2): the paragraph nearest its new top, which becomes its
 * anchor, and that paragraph's top and the object's new top, in CSS px from the top of the page
 * they are on.
 */
export interface ObjectAnchor {
  /** A position in the paragraph (its start is where the object goes). */
  pos: number;
  paragraphTop: number;
  top: number;
}

/**
 * Moves the floating object at `pos` by `dx`, `dy` EMU (34.4: a drag or an arrow key), one undo
 * step. An axis with an offset gets it moved; one aligned (centered, at the margin…) is given
 * the offset `placement` says it is drawn at, from its column or its paragraph, then moved. With
 * `anchor` (a drag, 44.2) the object goes to the start of that paragraph, as Word moves an
 * anchor: placed from the paragraph or line, it is then placed from its new paragraph; from the
 * page or the margin, from the page it lands on. In line, or while tracking: nothing.
 */
export function moveObject(
  pos: number,
  dx: number,
  dy: number,
  placement?: ObjectPlacement,
  anchor?: ObjectAnchor,
): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node?.attrs.float || (!dx && !dy) || !Number.isFinite(dx) || !Number.isFinite(dy))
      return false;
    const $pos = state.doc.resolve(pos);
    const $to =
      anchor && anchor.pos >= 0 && anchor.pos <= state.doc.content.size
        ? state.doc.resolve(anchor.pos)
        : null;
    // The same paragraph, or no paragraph to go to: only its offsets change.
    if (!$to?.parent.inlineContent || $to.start() === $pos.start() || !anchor)
      return setFloat(pos, (n) => movedFloat(n, dx, dy, placement))(state, dispatch);
    if (trackState(state)?.on === true || !Number.isFinite(anchor.top + anchor.paragraphTop))
      return false;
    const float = movedFloat(node, dx, 0, placement);
    // From a character of its old paragraph: from the column, where it is drawn.
    // shortcut: a column offset stays its old column's, wrong when dropped in another column of a
    // multi-column section; send the target column's left in `anchor` if that matters.
    const horizontal = float.horizontal as ObjectAxis;
    if (horizontal.relativeTo === "character" && placement)
      float.horizontal = {
        relativeTo: "column",
        offset: emu(placement.left - placement.columnLeft) + Math.round(dx),
      };
    const vertical = float.vertical as ObjectAxis;
    const fromText = vertical.relativeTo === "paragraph" || vertical.relativeTo === "line";
    const attrs = {
      ...node.attrs,
      float: {
        ...float,
        vertical: fromText
          ? { relativeTo: "paragraph", offset: emu(anchor.top - anchor.paragraphTop) }
          : { relativeTo: "page", offset: emu(anchor.top) },
      },
    };
    const target = $to.start();
    // Not into a paragraph that cannot hold it.
    if (!$to.parent.type.contentMatch.matchType(node.type)) return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(closeHistory, true);
      tr.delete(pos, pos + 1);
      const at = tr.mapping.map(target);
      tr.insert(at, node.type.create(attrs, null, carried(node, false)));
      tr.setSelection(NodeSelection.create(tr.doc, at));
    });
  };
}

/**
 * `node`'s float moved by `dx`, `dy` EMU (`moveObject`). An axis in `fix` (one whose size
 * changes) is given an offset even unmoved: aligned, it would otherwise realign at its new size.
 */
function movedFloat(
  node: Node,
  dx: number,
  dy: number,
  placement: ObjectPlacement | undefined,
  fix: { h?: boolean; v?: boolean } = {},
): Record<string, unknown> {
  const moved = (
    axis: ObjectAxis,
    by: number,
    drawn: number | undefined,
    from: string,
    fixed?: boolean,
  ) => {
    if (!by && !fixed) return axis;
    if (typeof axis.offset === "number")
      return { relativeTo: axis.relativeTo, offset: Math.round(axis.offset + by) };
    // Aligned: from where it is drawn, or (not drawn) from its reference's start.
    return {
      relativeTo: drawn === undefined ? axis.relativeTo : from,
      offset: Math.round((drawn ?? 0) + by),
    };
  };
  const float = node.attrs.float as Record<string, unknown>;
  return {
    ...float,
    horizontal: moved(
      float.horizontal as ObjectAxis,
      dx,
      placement && emu(placement.left - placement.columnLeft),
      "column",
      fix.h,
    ),
    vertical: moved(
      float.vertical as ObjectAxis,
      dy,
      placement && emu(placement.top - placement.paragraphTop),
      "paragraph",
      fix.v,
    ),
  };
}

/**
 * Resizes the object at `pos` to `width` × `height` EMU and, floating, moves its box's top left
 * corner by `dx`, `dy` EMU (44.1: a left or top handle, or Ctrl's resize about the center), in
 * one undo step, the object kept selected. An axis whose size changes is written as an offset
 * (`placement`, as `moveObject`). In line it is `setObjectSize` (it cannot move). Not while
 * tracking.
 */
export function resizeObject(
  pos: number,
  width: number,
  height: number,
  dx = 0,
  dy = 0,
  placement?: ObjectPlacement,
): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node?.attrs.float) return setObjectSize(pos, width, height)(state, dispatch);
    if (!validSize(width) || !validSize(height) || !Number.isFinite(dx) || !Number.isFinite(dy))
      return false;
    return setFloat(
      pos,
      (n) =>
        movedFloat(n, dx, dy, placement, {
          h: n.attrs.width !== width,
          v: n.attrs.height !== height,
        }),
      () => ({ width, height }),
    )(state, dispatch);
  };
}

/**
 * The marks a moved object takes to its new place: its run's formatting, not its old place's
 * link; while tracking not its tracked change either (the move records its own), else its
 * pending insertion stays one.
 */
const carried = (node: Node, tracking = true) =>
  node.marks.filter(
    (m) => m.type.name !== "link" && !(tracking && ["insertion", "deletion"].includes(m.type.name)),
  );

/**
 * Moves the in-line object at `pos` (a picture, chart, SmartArt graphic or shape in a line) to
 * `to`, a position in text (44.4: dragged into the text), or puts a copy there (`copy`: Ctrl's
 * drag). One undo step, the object (or its copy) selected at its new place; while tracking, a
 * move as Word records it (`w:moveFrom`, `w:moveTo`), a copy an insertion. False where it would
 * not move (on itself), where text cannot hold it, or for a floating object.
 */
export function moveInlineObject(pos: number, to: number, copy = false): Command {
  return (state, dispatch) => {
    const node = objectAt(state, pos);
    if (!node || node.attrs.float || !Number.isInteger(to)) return false;
    // Deleted content (a pending tracked deletion) does not move.
    if (node.marks.some((m) => m.type.name === "deletion")) return false;
    if (to < 0 || to > state.doc.content.size || (!copy && (to === pos || to === pos + 1)))
      return false;
    const $to = state.doc.resolve(to);
    if (!$to.parent.inlineContent || !$to.parent.type.contentMatch.matchType(node.type))
      return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(closeHistory, true);
      const track = trackState(state);
      const tracking = track?.on === true;
      const moved = node.type.create(node.attrs, null, carried(node, tracking));
      if (copy) tr.insert(to, moved);
      else {
        // One's own insertion moved is still only an insertion: no move with one end.
        const own = node.marks.some(
          (m) => m.type.name === "insertion" && m.attrs.author === track?.author,
        );
        if (tracking && !own) tr.setMeta(trackedMove, true);
        // The later end first, so that the earlier's position holds.
        if (to < pos) tr.delete(pos, pos + 1).insert(to, moved);
        else tr.insert(to, moved).delete(pos, pos + 1);
      }
      const at = copy || to < pos ? to : to - 1;
      tr.setSelection(NodeSelection.create(tr.doc, at));
    });
  };
}
