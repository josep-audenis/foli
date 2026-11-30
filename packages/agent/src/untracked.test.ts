import { type Command, createDocument, trackedChanges, trackState } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { openSession } from "./index.js";
import type { Context } from "./operations.js";
import { runUntracked, untrackedRefusal, withUntracked } from "./untracked.js";

const session = () =>
  openSession(
    createDocument({
      type: "doc",
      content: [{ type: "paragraph", content: [{ type: "text", text: "One" }] }],
    }),
    { author: "Agent", untracked: true },
  );
/** A command core would refuse while tracking (as mergeCells does). */
const typeX: Command = (state, dispatch) => {
  if (trackState(state)?.on) return false;
  dispatch?.(state.tr.insertText("X", 1));
  return true;
};

describe("untracked edits (ADR-0024)", () => {
  it("runs a command with tracking off for its one transaction, then on again", () => {
    const s = session();
    const context = { editor: s.editor, untracked: true } as Context;
    expect(s.editor.run(typeX)).toBe(false);
    expect(runUntracked(context, typeX)).toBe(true);
    expect(s.editor.state.doc.textContent).toBe("XOne");
    expect(trackedChanges(s.editor.state.doc)).toEqual([]);
    expect(trackState(s.editor.state)).toMatchObject({ on: true, pinned: true });
    // Undone in one step, as the command's own.
    s.editor.commands.undo();
    expect(s.editor.state.doc.textContent).toBe("One");
  });

  it("turns tracking on again when the command throws", () => {
    const s = session();
    const context = { editor: s.editor, untracked: true } as Context;
    expect(() =>
      runUntracked(context, () => {
        throw new Error("no");
      }),
    ).toThrow("no");
    expect(trackState(s.editor.state)?.on).toBe(true);
  });

  it("says what it made, and refuses naming the option", () => {
    expect(withUntracked({ blocks: [], text: "Done." }, ["the page color"])).toEqual({
      blocks: [],
      text: "Done.\nUntracked, as Word cannot track it (tell the person: a review will not show it): the page color.",
      untracked: ["the page color"],
    });
    expect(untrackedRefusal(["the watermark"]).message).toMatch(
      /^Word cannot track the watermark.*nothing was changed.*--untracked/,
    );
  });
});
