import { deepEqual } from "../model/attrs.js";
import type { Node } from "../model/index.js";
import { type Mappable, Mapping, type MapResult, type StepMap } from "../transform/stepmap.js";
import {
  AddMarkStep,
  NodeMarkupBatchStep,
  NodeMarkupStep,
  RemoveMarkStep,
  ReplaceStep,
  type Step,
} from "../transform/steps.js";
import { TransformError } from "../transform/transform.js";
import type { ControlJSON } from "../v3/document.js";
import { changeName, runningChange } from "./change.js";
import { isShared } from "./ids.js";
import { keptProtection, PROTECTION, protectionKey } from "./protecteddoc.js";
import { Selection, type SelectionJSON } from "./selection.js";
import {
  type Command,
  type EditorState,
  isRemote,
  Plugin,
  PluginKey,
  type Transaction,
} from "./state.js";
import {
  addDefinitions,
  afterEnvelopeSteps,
  applicableSteps,
  changesDefinition,
  changesLook,
  coversLook,
  type Definitions,
  EnvelopeStep,
  getIn,
  lookChanged,
  missingDefinitions,
  remadeChanges,
  removedDefinitions,
  removedPlaces,
  StoryEditStep,
  StoryStep,
  stepDefinitions,
  storedStepsApply,
  storyBody,
  storyStepsApply,
  type WordEnvelope,
  wordContext,
} from "./word.js";

/**
 * One undoable unit: inverted steps in the order they apply, and the selection to restore.
 * @internal
 */
export interface HistoryEvent {
  /** The same through undo, redo and what others change meanwhile: what a list of them goes by. */
  readonly id: number;
  readonly name: string;
  /** What makes it again (`repeat`), in order; none: typing is typed again, the rest is not. */
  readonly repeat?: readonly Command[] | undefined;
  /** Someone else wrote inside what this typed: typed again it would be their text too. */
  readonly mixed?: boolean;
  readonly steps: readonly Step[];
  readonly selection: SelectionJSON;
  /** The parts others changed since of the look this chose (`lookParts`); all: they chose another. */
  readonly looks?: ReadonlySet<string> | undefined;
}

let lastId = 0;

/** @internal The history plugin's state; its shape will change (collaboration, Phase 12). */
export interface HistoryState {
  /** Undo stack, oldest first. The last event applies to the current document. */
  readonly done: readonly HistoryEvent[];
  /** Redo stack, oldest first. */
  readonly undone: readonly HistoryEvent[];
  /** Time and changed ranges (in current-document positions) of the last recorded change. */
  readonly prevTime: number;
  readonly prevRanges: readonly number[] | null;
  /** The story `prevRanges` are positions of (ADR-0007); none: the body. */
  readonly prevStory?: string | null;
  /** The selection-only transaction whose appended change opened the last event. */
  readonly prevRoot?: Transaction;
  /**
   * The images, styles and lists taken out of the document outside this history (another editor's
   * undo) that a stored event's content needs: undo or redo gives them back with it.
   */
  readonly removed?: Definitions | undefined;
}

export interface HistoryOptions {
  /** Changes closer together than this (ms) and adjacent in the document merge into one undo step. */
  newGroupDelay?: number;
  /** Maximum number of undo events kept. */
  depth?: number;
}

/** @internal */
export const historyKey = new PluginKey<HistoryState>("history");
/** @internal Meta set on undo/redo transactions: which operation produced them. */
export const historyOp = "historyOp";

/** Set this meta on a transaction to make it an undo step of its own (no merging either side). */
export const closeHistory = "closeHistory";

/** Set this meta on a transaction to make it part of the undo step before it. */
export const joinHistory = "joinHistory";

/**
 * On a body transaction carrying a story's change: the story's id and its own transaction, which
 * decides what typing joins, as the body's does for body typing.
 * @internal
 */
export const storyEdit = "storyEdit";
/** @internal */
export interface StoryEdit {
  id: string;
  tr: Transaction;
}

const EMPTY: HistoryState = { done: [], undone: [], prevTime: 0, prevRanges: null };

/**
 * Undo/redo history. Recorded changes become inverted steps (consecutive typing collapses into
 * one step). Unrecorded changes (`addToHistory: false`) are rebased into every stored event, so
 * undo still targets the right content after them. Changes appended by plugins join the event
 * of the transaction they react to, unless they set `closeHistory`: then they are an event of
 * their own (`autoFormat()`'s, undone before the typing they follow).
 */
export function history({ newGroupDelay = 500, depth = 100 }: HistoryOptions = {}): Plugin {
  return new Plugin<HistoryState>({
    key: historyKey,
    state: {
      init: () => EMPTY,
      apply(tr, hist, oldState) {
        const own = tr.getMeta(historyKey) as HistoryState | undefined;
        if (own) return own;
        if (!tr.docChanged) return hist;
        // Protected from now on: what was done before is not undone under it, as in Word.
        if (startsProtection(tr, oldState)) return EMPTY;

        const root = tr.getMeta("appendedTransaction") as Transaction | undefined;
        const rootOp = root?.getMeta(historyOp) as "undo" | "redo" | undefined;
        const inverted = invertedSteps(oldState, tr);
        const opened = (): HistoryEvent => {
          const { repeat } = runningChange();
          return {
            id: ++lastId,
            name: nameOf(tr, root),
            ...(repeat && !root ? { repeat: [repeat] } : {}),
            steps: inverted,
            selection: oldState.selection.toJSON(),
          };
        };

        if (rootOp) {
          // A plugin reacted to undo/redo: undoing that undo/redo must also revert the reaction.
          const stack = rootOp === "undo" ? hist.undone : hist.done;
          const top = stack[stack.length - 1];
          const merged = top
            ? [...stack.slice(0, -1), { ...top, steps: prepend(inverted, top.steps) }]
            : [...stack, opened()];
          // The other stack still applies to the document before the reaction: move it past it.
          return rootOp === "undo"
            ? { ...hist, undone: merged, done: rebase(hist.done, tr.mapping, tr.doc) }
            : { ...hist, done: merged, undone: rebase(hist.undone, tr.mapping, tr.doc) };
        }

        if (!tr.addToHistory || (root && !root.addToHistory)) {
          const own = madeAgain(hist.done, (tr.getMeta(remadeChanges) ?? []) as Remade);
          const since = (events: readonly HistoryEvent[], was = events) =>
            rebase(lookedOver(events, was, oldState, tr), tr.mapping, tr.doc);
          const done = since(own, hist.done);
          const undone = since(hist.undone);
          const removed = removedDefinitions(oldState, tr, hist.removed, [hist.done, hist.undone]);
          // Another editor's steps between two keys: the typing goes on as one undo step.
          if (isRemote(tr)) {
            const story = hist.prevStory ?? null;
            const mapping = story === null ? tr.mapping : tr.mapping.storyMapping(story);
            return {
              ...hist,
              done,
              undone,
              removed,
              prevRanges: mapRanges(hist.prevRanges, mapping),
            };
          }
          return { done, undone, removed, prevTime: 0, prevRanges: null };
        }

        const last = hist.done[hist.done.length - 1];
        const story = tr.getMeta(storyEdit) as StoryEdit | undefined;
        const merge =
          last !== undefined &&
          // An appended change joins its root's event; a root that changed nothing has none,
          // so its first appended change opens one and the later ones join that.
          // An appended change that closes history (AutoFormat's, 38.5) is an event of its own.
          ((root !== undefined &&
            !tr.getMeta(closeHistory) &&
            (root.docChanged || hist.prevRoot === root)) ||
            tr.getMeta(joinHistory) === true ||
            (!tr.getMeta(closeHistory) &&
              tr.time - hist.prevTime < newGroupDelay &&
              (hist.prevStory ?? null) === (story?.id ?? null) &&
              isAdjacent(hist.prevRanges, story?.tr ?? tr)));
        // A dialog's changes, one step together: all of them are made again.
        const also = !root && tr.getMeta(joinHistory) === true ? runningChange().repeat : undefined;
        // Text typed on after a tab: what was typed is typed again, not the tab's key alone.
        const typing = merge && !root && !tr.getMeta(joinHistory) && last.name === TYPING;
        const again = typing ? undefined : last?.repeat;
        const done = merge
          ? [
              ...hist.done.slice(0, -1),
              {
                ...last,
                repeat: also && last.repeat ? [...last.repeat, also] : again,
                steps: prepend(inverted, last.steps),
              },
            ]
          : [...hist.done, opened()];
        return {
          // `slice(-0)` is everything.
          done: depth > 0 ? done.slice(-depth) : [],
          undone: [],
          removed: hist.removed,
          // A closed change is a step of its own on both sides: what follows does not join it.
          prevTime: tr.getMeta(closeHistory) ? 0 : root ? hist.prevTime : tr.time,
          prevRanges: root
            ? mapRanges(hist.prevRanges, tr.mapping)
            : changedRanges(story?.tr ?? tr),
          prevStory: root ? (hist.prevStory ?? null) : (story?.id ?? null),
          ...(root && !root.docChanged ? { prevRoot: root } : {}),
        };
      },
    },
  });
}

/**
 * Whether `tr` protects the document (in another way than it was), for an editor that follows it.
 * Received steps make one's own unconfirmed start or stop again: what counts is how it ends.
 */
function startsProtection(tr: Transaction, state: EditorState): boolean {
  const last = tr.steps
    .filter(
      (step) =>
        step instanceof EnvelopeStep && step.key === "controls" && step.path[0] === PROTECTION,
    )
    .at(-1) as EnvelopeStep | undefined;
  if (!last || !state.plugins.some((plugin) => plugin.key === protectionKey)) return false;
  const was = wordContext(state)?.envelope.controls?.[PROTECTION];
  return (
    !!keptProtection({ [PROTECTION]: last.after as ControlJSON })?.protection &&
    JSON.stringify(last.after) !== JSON.stringify(was)
  );
}

/**
 * The steps that take `tr` (from `state`) back, in order. A style or list goes back to its place
 * among the others; in a shared document last, as everyone who receives it puts it.
 */
function invertedSteps(state: EditorState, tr: Transaction): Step[] {
  const envelope = isShared(state) ? undefined : wordContext(state)?.envelope;
  const places = envelope ? removedPlaces(envelope, tr.steps) : [];
  return tr.steps
    .map((step, i) =>
      step instanceof EnvelopeStep && places[i] !== undefined
        ? step.invert(tr.docBefore(i), places[i])
        : step.invert(tr.docBefore(i)),
    )
    .reverse();
}

/** Puts `inverted` (applied first) before `steps`, merging adjacent steps (typing runs). */
function prepend(inverted: readonly Step[], steps: readonly Step[]): Step[] {
  const joined = [...inverted, ...steps];
  const at = inverted.length - 1;
  const left = joined[at];
  const right = joined[at + 1];
  if (!left || !right) return joined;
  // The newest inverse meets the oldest stored one: consecutive keystrokes become one step.
  const merged =
    left instanceof ReplaceStep
      ? left.merge(right)
      : left instanceof StoryStep && right instanceof StoryStep
        ? left.merge(right)
        : left instanceof StoryEditStep && right instanceof StoryEditStep
          ? left.merge(right)
          : null;
  if (merged) joined.splice(at, 2, merged);
  return joined;
}

/** Whether `tr`'s first change touches a range changed by the previous recorded transaction. */
function isAdjacent(prev: readonly number[] | null, tr: Transaction): boolean {
  const first = tr.mapping.maps[0];
  if (!prev || !first) return false;
  let touches = false;
  first.forEach((start, end) => {
    for (let i = 0; i + 1 < prev.length && !touches; i += 2) {
      touches = start <= (prev[i + 1] as number) && end >= (prev[i] as number);
    }
  });
  return touches;
}

/** Ranges changed by `tr`, in positions of its final document. */
function changedRanges(tr: Transaction): number[] {
  const { maps } = tr.mapping;
  const ranges: number[] = [];
  for (let i = 0; i < maps.length; i++) {
    // Each range in its step's output, then moved through the steps after it.
    const later = tr.mapping.slice(i + 1);
    (maps[i] as StepMap).forEach((_from, _to, start, end) => {
      ranges.push(later.map(start, -1), later.map(end, 1));
    });
  }
  return ranges;
}

function mapRanges(ranges: readonly number[] | null, mapping: Mappable): number[] | null {
  // Starts stick left, ends right: the ranges keep what was inserted at their edges.
  return ranges?.map((pos, i) => mapping.map(pos, i % 2 === 0 ? -1 : 1)) ?? null;
}

/**
 * Maps positions from the space of an original inverted step into the rebased space:
 * invert(m_k) · … · invert(m_1) · base · m'_1 · … · m'_k, where m_i is an original step's map and
 * m'_i its rebased copy's (null if dropped). Each pair is mirrored: a position inside content the
 * inverse removes is recovered at its copy. Linear in the number of steps per lookup.
 */
class RebaseMapping implements Mappable {
  private readonly inverted: StepMap[] = [];
  private readonly rebased: (StepMap | null)[] = [];

  constructor(private readonly base: Mappable) {}

  /** A story's positions through the same path: the originals taken back, the base, the rebased. */
  storyMapping(id: string): Mapping | undefined {
    const m = new Mapping();
    const count = this.inverted.length;
    for (let i = count - 1; i >= 0; i--) m.appendMap(this.inverted[i] as StepMap);
    if (this.base instanceof Mapping) m.appendMapping(this.base);
    else {
      const story = this.base.storyMapping?.(id);
      if (story) m.appendMapping(story);
    }
    this.rebased.forEach((map, i) => {
      if (map) m.appendMap(map, count - 1 - i);
    });
    return m.storyMapping(id);
  }

  push(original: Step, rebased: Step | null): void {
    this.inverted.push(original.getMap().invert());
    this.rebased.push(rebased ? rebased.getMap() : null);
  }

  map(pos: number, assoc = 1): number {
    return this.mapResult(pos, assoc).pos;
  }

  breaks(from: number, to: number): boolean {
    let [a, b] = [from, to];
    for (let i = this.inverted.length - 1; i >= 0; i--) {
      const map = this.inverted[i] as StepMap;
      if (!this.rebased[i] && map.breaks(a, b)) return true;
      const start = map.mapResult(a, 1);
      const end = map.mapResult(b, -1);
      // In what a step here puts in: it is put in again, whole.
      if (this.rebased[i] && (start.recover !== null || end.recover !== null)) return false;
      [a, b] = [start.pos, end.pos];
    }
    return this.base.breaks?.(a, b) ?? false;
  }

  mapResult(pos: number, assoc = 1): MapResult {
    let deleted = false;
    let from = 0;
    let recovered = false;
    // Which side of each original step's changed range the position was on. Content deleted
    // outside history can collapse that distinction; the rebased step's map must restore it, or a
    // position left of re-inserted content ends up right of it (and vice versa).
    const sides: number[][] = [];
    for (let i = this.inverted.length - 1; i >= 0; i--) {
      sides[i] = (this.inverted[i] as StepMap).sides(pos);
      const result = (this.inverted[i] as StepMap).mapResult(pos, assoc);
      const mirror = this.rebased[i];
      if (result.recover !== null && mirror) {
        pos = mirror.recover(result.recover);
        from = i + 1;
        recovered = true;
        break;
      }
      deleted ||= result.deleted;
      pos = result.pos;
    }
    if (!recovered) {
      const result = this.base.mapResult(pos, assoc);
      deleted ||= result.deleted;
      pos = result.pos;
    }
    for (let i = from; i < this.rebased.length; i++) {
      const result = this.rebased[i]?.mapResult(pos, assoc, sides[i]);
      if (!result) continue;
      deleted ||= result.deleted;
      pos = result.pos;
    }
    return { pos, deleted, recover: null };
  }
}

/** Range ends stick to the content they bound (start leftwards, end rightwards); a caret sticks left. */
function mapSelection(sel: SelectionJSON, mapping: Mappable): SelectionJSON {
  const [from, to] = sel.anchor <= sel.head ? [sel.anchor, sel.head] : [sel.head, sel.anchor];
  if (mapping.breaks?.(from, to)) {
    const head = mapping.map(sel.head, -1);
    return { ...sel, anchor: head, head };
  }
  const anchorAssoc = sel.anchor <= sel.head ? -1 : 1;
  const headAssoc = sel.anchor === sel.head ? -1 : -anchorAssoc;
  return {
    ...sel,
    anchor: mapping.map(sel.anchor, anchorAssoc),
    head: mapping.map(sel.head, headAssoc),
  };
}

/**
 * `events`, each that chose a look with the parts of it that others have changed since (`tr`, a
 * received transaction): none for one made again over theirs (other than in `was`), or whose look
 * is there again.
 */
function lookedOver(
  events: readonly HistoryEvent[],
  was: readonly HistoryEvent[],
  state: EditorState,
  tr: Transaction,
): readonly HistoryEvent[] {
  const parts = tr.getMeta(lookChanged) as ReadonlySet<string> | undefined;
  const envelope = parts && wordContext(state)?.envelope;
  if (!parts || !envelope) return events;
  const now = afterEnvelopeSteps(envelope, tr.steps);
  return events.map((event, i) => {
    if (!event.steps.some((s) => changesLook(s) && s.choice?.whole)) return event;
    const looks =
      lookThere(event, now) || event !== was[i]
        ? undefined
        : new Set([...(event.looks ?? []), ...parts]);
    return { ...event, looks };
  });
}

/** Whether the look that `event` left is the one in `now`: whoever changed it since took that back. */
const lookThere = (event: HistoryEvent, now: WordEnvelope): boolean =>
  event.steps.every(
    (s) => !(changesLook(s) && s.choice?.whole) || deepEqual(getIn(now[s.key], s.path), s.before),
  );

type Remade = readonly (readonly [was: EnvelopeStep, now: EnvelopeStep])[];

/**
 * `events` once a received transaction took this editor's unsent changes of the theme, the defaults
 * or a style back and made them again over others' (`remade`: each one's inverse, and the change
 * as it is now): undo then gives back what the others made of it in the meantime, not what was
 * there before both.
 */
function madeAgain(events: readonly HistoryEvent[], remade: Remade): readonly HistoryEvent[] {
  if (!remade.length) return events;
  // The last change was undone last: its inverse is in the last events.
  const left = [...remade].reverse();
  const out = [...events];
  for (let e = out.length - 1; e >= 0 && left.length; e--) {
    const event = out[e] as HistoryEvent;
    let changed = false;
    const steps = event.steps.map((step) => {
      const json = step instanceof EnvelopeStep ? step.toJSON() : null;
      const at = json ? left.findIndex(([was]) => deepEqual(was.toJSON(), json)) : -1;
      if (at < 0) return step;
      const [, now] = left.splice(at, 1)[0] as Remade[number];
      changed = true;
      return now.invert();
    });
    if (changed) out[e] = { ...event, steps };
  }
  return out;
}

/**
 * Moves stored events (the last applies to `doc` first) through an unrecorded change. Every
 * rebased step is applied to a running copy of the document; a step that no longer applies is
 * dropped and its map left out, so the remaining steps stay positioned for what undo will really do.
 */
function rebase(
  events: readonly HistoryEvent[],
  mapping: Mappable,
  doc: Node,
  /** What a step puts in goes before what was typed at its place since. */
  left = false,
): HistoryEvent[] {
  const remap = new RebaseMapping(mapping);
  let current = doc;
  const out: HistoryEvent[] = [];
  for (let e = events.length - 1; e >= 0; e--) {
    const event = events[e] as HistoryEvent;
    const steps: Step[] = [];
    let mixed = event.mixed;
    for (const step of event.steps) {
      const at = left && step instanceof ReplaceStep && step.from === step.to ? step : null;
      const mapped = at
        ? new ReplaceStep(remap.map(at.from, -1), remap.map(at.from, -1), at.slice, at.structure)
        : step.map(remap);
      const result = mapped?.apply(current);
      const applied = result?.doc ? mapped : null;
      if (applied && result?.doc) {
        current = result.doc;
        steps.push(applied);
        mixed ||= replaced(applied) > replaced(step);
      }
      remap.push(step, applied);
    }
    if (steps.length)
      out.unshift({
        ...event,
        ...(mixed ? { mixed } : {}),
        steps,
        selection: mapSelection(event.selection, remap),
      });
  }
  return out;
}

/**
 * `steps`, which apply to the document `mapping` starts from, as they apply to `doc`, which it leads
 * to: what they put in before what was typed after it, and those that no longer apply left out.
 * @internal
 */
export function rebaseSteps(steps: readonly Step[], mapping: Mappable, doc: Node): readonly Step[] {
  const event = { id: 0, name: "", steps, selection: Selection.atStart(doc).toJSON() };
  return rebase([event], mapping, doc, true)[0]?.steps ?? [];
}

/** How much a step takes out. */
function replaced(step: Step): number {
  if (step instanceof StoryEditStep) return step.steps.reduce((sum, s) => sum + replaced(s), 0);
  return step instanceof ReplaceStep ? step.to - step.from : 0;
}

/**
 * Applies a stored step during undo/redo. Mark steps go through addMark/removeMark so only ranges
 * that actually change get steps; otherwise a mark already present (e.g. added outside history)
 * would make the recorded reverse remove it, and redo would not be exact.
 */
function applyStored(tr: Transaction, step: Step): boolean {
  if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
    if (step.from < 0 || step.to > tr.doc.content.size || step.from >= step.to) return false;
    try {
      if (step instanceof AddMarkStep) tr.addMark(step.from, step.to, step.mark);
      else tr.removeMark(step.from, step.to, step.mark);
      return true;
    } catch (error) {
      if (error instanceof TransformError) return false;
      throw error;
    }
  }
  return tr.maybeStep(step).failed === null;
}

function historyCommand(redo: boolean): Command {
  const command: Command = (state, dispatch) => {
    // One history, the body's: a story's editor has none of its own.
    const body = storyBody(state);
    if (body) return dispatch ? body.run(command) : body.can(command);
    const hist = historyKey.getState(state);
    const source = hist && (redo ? hist.undone : hist.done);
    const event = source?.[source.length - 1];
    if (!hist || !source || !event) return false;
    if (dispatch) {
      let tr = state.tr;
      const context = wordContext(state);
      // Theirs may be gone by now, with a later change of this editor's undone just before.
      const covered =
        coversLook(event.looks ?? new Set(), event.steps) &&
        !(context && lookThere(event, context.envelope));
      let steps = applicableSteps(state, event.steps, covered);
      // The envelope changed outside history: the event is dropped whole, never half applied.
      if (context && !storedStepsApply(context, steps)) {
        const rest = source.slice(0, -1);
        tr.setMeta(historyKey, {
          done: redo ? hist.done : rest,
          undone: redo ? rest : hist.undone,
          removed: hist.removed,
          prevTime: 0,
          prevRanges: null,
        } satisfies HistoryState);
        dispatch(tr);
        return true;
      }
      // Rebasing keeps stored steps applicable; should one still fail, later steps are remapped
      // as if it never existed rather than applied at positions that assumed it.
      const replay = (): RebaseMapping | null => {
        let remap: RebaseMapping | null = null;
        for (const step of steps) {
          const mapped = remap ? step.map(remap) : step;
          const applied = mapped !== null && applyStored(tr, mapped);
          if (!applied && !remap) remap = new RebaseMapping(new Mapping());
          remap?.push(step, applied ? mapped : null);
        }
        return remap;
      };
      let remap = replay();
      // An image, style or list that someone else's content uses by now stays. A redo that takes
      // a style away deletes it again (`deleteStyle`), from text that uses it too.
      const kept = new Map(
        [...missingDefinitions(state, tr, stepDefinitions(state, tr.steps))].filter(
          ([, { key }]) => !redo || key === "resources",
        ),
      );
      if (kept.size) {
        steps = steps.filter((step) => !changesDefinition(step, kept));
        tr = state.tr;
        remap = replay();
      }
      addDefinitions(state, tr, missingDefinitions(state, tr, hist.removed, true));
      const selection = remap ? mapSelection(event.selection, remap) : event.selection;
      tr.setSelection(Selection.fromJSON(tr.doc, selection));
      // Story edits mapped on the way have no tree to invert against yet.
      if (context) storyStepsApply(context.stories, tr.steps);
      const reverse: HistoryEvent = {
        ...event,
        looks: undefined,
        steps: invertedSteps(state, tr),
        selection: state.selection.toJSON(),
      };
      const rest = source.slice(0, -1);
      // If nothing could be applied, the event is discarded rather than turned into an empty reverse.
      const pushed = reverse.steps.length ? [reverse] : [];
      tr.setMeta(historyKey, {
        done: redo ? [...hist.done, ...pushed] : rest,
        undone: redo ? rest : [...hist.undone, ...pushed],
        removed: hist.removed,
        prevTime: 0,
        prevRanges: null,
      } satisfies HistoryState);
      tr.setMeta(historyOp, redo ? "redo" : "undo");
      dispatch(tr);
    }
    return true;
  };
  return command;
}

export const undo: Command = historyCommand(false);
export const redo: Command = historyCommand(true);

export function undoDepth(state: EditorState): number {
  return historyKey.getState(storyBody(state)?.state ?? state)?.done.length ?? 0;
}

export function redoDepth(state: EditorState): number {
  return historyKey.getState(storyBody(state)?.state ?? state)?.undone.length ?? 0;
}

/** @internal */
export const TYPING = "Typing";
const FORMATTING = "Formatting";
/** What a change of one kind of formatting alone is called. */
const MARKS: Readonly<Record<string, string>> = {
  bold: "Bold",
  italic: "Italic",
  underline: "Underline",
  strike: "Strikethrough",
  font: "Font",
  fontSize: "Font size",
  color: "Font color",
  highlight: "Highlight",
  link: "Link",
  characterStyle: "Style",
  // While tracking.
  insertion: TYPING,
  deletion: "Delete",
};

/** A change's name: given, or after what its steps do. */
function nameOf(tr: Transaction, root: Transaction | undefined): string {
  const given = (tr.getMeta(changeName) ?? root?.getMeta(changeName)) as string | undefined;
  const name = given ?? runningChange().name;
  if (name) return name;
  const steps = tr.steps.flatMap((step) => (step instanceof StoryEditStep ? step.steps : [step]));
  const kinds = new Set<string>();
  let typed = false;
  for (const step of steps) {
    if (step instanceof AddMarkStep || step instanceof RemoveMarkStep)
      kinds.add(step.mark.type.name);
    else if (step instanceof NodeMarkupStep || step instanceof NodeMarkupBatchStep) kinds.add("");
    else if (step instanceof ReplaceStep) {
      typed ||= step.slice.size > 0;
      kinds.add(step.slice.content.content.some((node) => !plainText(node)) ? "change" : "text");
    } else kinds.add("change");
  }
  // What tracking adds to a change of formatting.
  kinds.delete("formatChange");
  if (kinds.has("change")) return "Change";
  if (kinds.has("text")) return typed || kinds.has("insertion") ? TYPING : "Delete";
  const [only] = kinds;
  return (kinds.size === 1 && only && MARKS[only]) || FORMATTING;
}

/** Text, or paragraphs of text: what typing makes. */
const plainText = (node: Node): boolean =>
  node.isText || (node.isTextblock && node.content.content.every((child) => child.isText));
