/**
 * Edits Word cannot track (ADR-0024): refused unless the session allows them
 * (`SessionOptions.untracked`), made with tracking off for their one transaction, and listed in
 * the answer (`Changed.untracked`).
 */
import type { Command } from "@folijs/core";
import { trackState } from "@folijs/core";
import { withTrackState } from "@folijs/core/internal";
import type { Changed, Context } from "./operations.js";
import { type Refusal, refuse } from "./result.js";

/**
 * @internal The refusal of a session that makes only tracked changes: `what` names each change
 * Word cannot track ("the page color"); with `yet`, one Word tracks and Foli does not yet
 * (ADR-0024 point 4: a content control's own insertion).
 */
export const untrackedRefusal = (what: readonly string[], yet = false): Refusal =>
  refuse(
    "refused",
    `${yet ? "Foli cannot track" : "Word cannot track"} ${what.join(", ")}${yet ? " yet" : ""}, and this session makes only tracked changes: nothing was changed. Tell the person: they can make it in Word, or allow untracked edits (the server's --untracked).`,
  );

/**
 * @internal Runs `command` on the context's editor with tracking off for its one transaction,
 * and on again after it (also when it throws); whether it ran. The caller has checked
 * `context.untracked`, and runs it inside the call's checkpoint.
 */
export function runUntracked(context: Context, command: Command): boolean {
  const { editor } = context;
  const track = trackState(editor.state);
  if (!track?.on) return editor.run(command);
  // Pinned stays: the document's own setting does not turn it back on in between.
  const set = (on: boolean) =>
    editor.dispatch(
      withTrackState(editor.state.tr, { ...track, on }).setMeta("addToHistory", false),
    );
  set(false);
  try {
    return editor.run(command);
  } finally {
    set(true);
  }
}

/** @internal `result` saying the untracked changes it made, in its text and `untracked`. */
export function withUntracked<T extends Changed>(result: T, made: readonly string[]): T {
  if (!made.length) return result;
  return {
    ...result,
    untracked: [...made],
    text: `${result.text ? `${result.text}\n` : ""}Untracked (tell the person: a review will not show it): ${made.join(", ")}.`,
  };
}
