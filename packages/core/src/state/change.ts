/**
 * What a change is called and how it is made again (Phase 52, ADR-0028): Word's list of undo steps
 * and its Repeat. Both stay in this editor: history keeps them beside its steps, and nothing of
 * them is in the steps others receive.
 */
import type { Command } from "./state.js";

/**
 * Transaction metadata: the name of the change in the list of undo steps (`undoSteps`), in English;
 * a UI translates it. Without one the change is named after what its steps do.
 */
export const changeName = "changeName";

/** The change a command makes, as history keeps it. */
export interface Change {
  name?: string | undefined;
  /** What makes the change again wherever the selection is (`repeat`). */
  repeat?: Command | undefined;
}

let running: Change = {};

/** @internal The change being made: read by history when its transaction arrives. */
export const runningChange = (): Change => running;

/**
 * Runs `run` as making `change`: every transaction it dispatches, in the body too when it runs from
 * a header, is that change. One inside another says more: what it gives replaces the outer's.
 */
export function making<T>(change: Change, run: () => T): T {
  const outer = running;
  running = { ...outer, ...change };
  try {
    return run();
  } finally {
    running = outer;
  }
}

/**
 * `command` with the name its undo step gets ("Insert table"), and made again by `repeat` (F4). A
 * command made for one place in the document (it holds a position or an id) is given with
 * `repeat: false`: run again it would change that place, not the selection.
 */
export function named(
  name: string,
  command: Command,
  { repeat = true }: { repeat?: boolean } = {},
): Command {
  return (state, dispatch) =>
    dispatch
      ? making({ name, repeat: repeat ? command : undefined }, () => command(state, dispatch))
      : command(state);
}
