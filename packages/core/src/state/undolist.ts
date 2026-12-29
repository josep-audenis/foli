/**
 * The list of undo steps and Repeat (Phase 52, ADR-0028), over the history plugin's own events.
 */
import { RemoveMarkStep, ReplaceStep, type Step } from "../transform/steps.js";
import { making } from "./change.js";
import { insertText, splitBlock } from "./commands.js";
import { chainCommands } from "./dialogs.js";
import {
  closeHistory,
  type HistoryEvent,
  historyKey,
  historyOp,
  redo,
  TYPING,
  undo,
} from "./history.js";
import { Selection } from "./selection.js";
import type { Command, EditorState, Transaction } from "./state.js";
import { StoryEditStep, storyBody, wordContext } from "./word.js";

/** One undo step, as a list of them shows it (Word's arrow at Undo). */
export interface UndoStep {
  /** What `undoTo` takes: this step's while the document is open, whatever others change. */
  readonly id: number;
  /** "Typing", "Bold", "Insert table"…: in English, `changeName`'s or by what the step did. */
  readonly name: string;
}

/**
 * The steps `undo` would take back one after another, the last one first: this editor's own, never
 * what others changed. From a story's state too: the document has one history.
 */
export function undoSteps(state: EditorState): UndoStep[] {
  const done = historyKey.getState(storyBody(state)?.state ?? state)?.done ?? [];
  return done.map(({ id, name }) => ({ id, name })).reverse();
}

/**
 * Undoes back to the step `id` (one of `undoSteps`) and that one too, as one change of the document;
 * redo gives them back one by one. False when the step is not there any more (undone meanwhile).
 */
export function undoTo(id: number): Command {
  const command: Command = (state, dispatch) => {
    const body = storyBody(state);
    if (body) return dispatch ? body.run(command) : body.can(command);
    const stack = (at: EditorState) => historyKey.getState(at)?.done ?? [];
    if (!stack(state).some((event) => event.id === id)) return false;
    if (!dispatch) return true;
    const tr = state.tr;
    let current = state;
    for (let last = 0; last !== id; ) {
      last = stack(current)[stack(current).length - 1]?.id ?? id;
      let next: Transaction | undefined;
      undo(current, (undone) => {
        next = undone;
      });
      const applied = next && current.applyTransaction(next);
      // Refused by a filter: what is undone up to here stays undone.
      if (!applied?.transactions.length) break;
      for (const { steps } of applied.transactions) for (const step of steps) tr.step(step);
      current = applied.state;
    }
    if (current === state) return false;
    tr.setSelection(Selection.fromJSON(tr.doc, current.selection.toJSON()));
    tr.setMeta(historyKey, historyKey.getState(current)).setMeta(historyOp, "undo");
    dispatch(tr);
    return true;
  };
  return command;
}

/**
 * Word's Repeat: the last undo step made again on the selection, as a step of its own. A command
 * runs again as its button or key would, and does nothing where that would do nothing; typing is
 * typed again. False with nothing to repeat: no step, or one that is of its place alone (a paste, a
 * picture sized, a comment answered).
 */
export const repeat: Command = (state, dispatch) => {
  const from = storyBody(state)?.state ?? state;
  const done = historyKey.getState(from)?.done ?? [];
  const last = done[done.length - 1];
  // One command as it is: repeated again and again it would be wrapped once more each time.
  const again =
    last &&
    (last.repeat?.length === 1
      ? last.repeat[0]
      : last.repeat
        ? chainCommands(last.repeat)
        : typedAgain(from, last));
  if (!last || !again) return false;
  if (!dispatch) return again(state);
  return making({ name: last.name, repeat: again }, () =>
    again(state, (tr) => dispatch(tr.setMeta(closeHistory, true))),
  );
};

/** Word's Ctrl+Y and F4: redo, and with nothing to redo, `repeat`. */
export const redoOrRepeat: Command = (state, dispatch) =>
  redo(state, dispatch) || repeat(state, dispatch);

/**
 * The text a "Typing" step typed, typed again; null for a step that did something else too, but
 * for taking out (or striking, while tracking) what was selected when it was typed.
 */
function typedAgain(state: EditorState, event: HistoryEvent): Command | null {
  if (event.name !== TYPING || event.mixed) return null;
  const [first] = event.steps;
  const id = first instanceof StoryEditStep ? first.id : null;
  if (event.steps.some((s) => (s instanceof StoryEditStep ? s.id : null) !== id)) return null;
  const doc = id === null ? state.doc : wordContext(state)?.stories.get(id)?.doc;
  // Undo takes the typed text out first, then gives back what it took the place of.
  const [step, ...rest] = event.steps.flatMap((s) => (s instanceof StoryEditStep ? s.steps : [s]));
  const givesBack = (s: Step) =>
    s instanceof ReplaceStep
      ? s.from === s.to
      : s instanceof RemoveMarkStep && s.mark.type.name === "deletion";
  if (!doc || !(step instanceof ReplaceStep) || step.to > doc.content.size) return null;
  if (!rest.every(givesBack)) return null;
  let text = true;
  doc.nodesBetween(step.from, step.to, (node) => {
    text &&= node.isText || !node.isLeaf;
    return text;
  });
  const lines = text ? doc.textBetween(step.from, step.to, "\n").split("\n") : [];
  const typed = lines.flatMap((line, i) => [
    ...(i ? [splitBlock] : []),
    ...(line ? [insertText(line)] : []),
  ]);
  return typed.length ? chainCommands(typed) : null;
}
