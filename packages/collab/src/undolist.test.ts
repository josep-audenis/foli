import {
  collab,
  createDocument,
  createEditor,
  type Editor,
  insertText,
  redo,
  repeat,
  splitBlock,
  toggleMark,
  undoSteps,
  undoTo,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import {
  type ClientMessage,
  type Connection,
  connect,
  createAuthority,
  createHub,
  type HubMessage,
  type Outgoing,
} from "./index.js";

/**
 * The list of undo steps and Repeat in a session (Phase 52): each one's list has their own steps
 * only, undoing back to one takes nothing of the other's, and everyone ends with one document,
 * whenever the messages arrive.
 */

interface Peer {
  editor: Editor;
  connection: Connection;
}

/** A repeatable random number below `n`. */
const random = (seed: number) => {
  let state = seed * 7919 + 1;
  return (n: number) => {
    state = (state * 48271) % 2147483647;
    return state % n;
  };
};

function session() {
  const document = createDocument({
    type: "doc",
    content: [
      { type: "paragraph", content: [{ type: "text", text: "Hello" }] },
      { type: "paragraph", content: [{ type: "text", text: "world" }] },
    ],
  });
  const hub = createHub(createAuthority({ document }));
  const peers: Peer[] = [];
  const queue: (() => void)[] = [];
  const sent: string[] = [];
  const join = (id: number): Peer => {
    const { message } = hub.join(id)[0] as Outgoing;
    const snapshot = message as HubMessage & { type: "snapshot" };
    const editor = createEditor({
      document: snapshot.document,
      plugins: [collab({ version: snapshot.version, clientID: id })],
    });
    const peer = { editor } as Peer;
    peer.connection = connect(editor, {
      name: `Peer ${id}`,
      color: "#123456",
      send: (message: ClientMessage) => {
        const text = JSON.stringify(message);
        sent.push(text);
        queue.push(() => {
          for (const { to, message } of hub.receive(text, id))
            for (const other of peers)
              if (to === "everyone" || (to === "sender") === (other === peer)) {
                const answer = JSON.stringify(message);
                queue.push(() => other.connection.receive(answer));
              }
        });
      },
    });
    peers.push(peer);
    return peer;
  };
  const settle = (most = 1000) => {
    for (let n = 0; queue.length && n < most; n++) queue.shift()?.();
  };
  return { join, settle, sent };
}

const count = (editor: Editor, letter: string) =>
  editor.state.doc.textContent.split(letter).length - 1;

describe("the undo list in a session (52.2)", () => {
  it("undoes back to one's own step around what the other wrote, and they agree", () => {
    const { join, settle, sent } = session();
    const [a, b] = [join(1), join(2)];
    a.editor.select(6);
    a.editor.run(insertText("AAA"));
    settle();
    b.editor.select(3);
    b.editor.run(insertText("bbb"));
    a.editor.select(1, 6);
    a.editor.run(toggleMark("bold"));
    const steps = undoSteps(a.editor.state);
    expect(steps.map((step) => step.name)).toEqual(["Bold", "Typing"]);
    settle();
    // Theirs came: the same two steps, by the same ids.
    expect(undoSteps(a.editor.state)).toEqual(steps);
    expect(undoSteps(b.editor.state).map((step) => step.name)).toEqual(["Typing"]);
    a.editor.run(undoTo(steps[1]?.id as number));
    settle();
    expect(b.editor.state.doc.textContent).toBe("Hebbblloworld");
    expect(a.editor.getDocument()).toEqual(b.editor.getDocument());
    expect(undoSteps(b.editor.state).map((step) => step.name)).toEqual(["Typing"]);
    a.editor.run(redo);
    a.editor.run(redo);
    settle();
    expect(b.editor.state.doc.textContent).toBe("HebbblloAAAworld");
    expect(a.editor.getDocument()).toEqual(b.editor.getDocument());
    // A name is nobody else's.
    expect(sent.join()).not.toMatch(/"(Bold|Typing)"|changeName/);
  });

  it("takes nothing of the other's, whatever is done and whenever it arrives", () => {
    for (let seed = 1; seed <= 60; seed++) {
      const next = random(seed);
      const { join, settle } = session();
      const peers = [join(1), join(2)];
      const letters = ["A", "b"];
      for (let turn = 0; turn < 30; turn++) {
        const who = next(2);
        const { editor } = peers[who] as Peer;
        const theirs = letters[1 - who] as string;
        const before = count(editor, theirs);
        const steps = undoSteps(editor.state);
        editor.select(1 + next(editor.state.doc.content.size - 2));
        const kind = next(7);
        if (kind < 3) editor.run(insertText((letters[who] as string).repeat(1 + next(3))));
        else if (kind === 3) editor.run(splitBlock);
        else if (kind === 4) editor.run(repeat);
        else if (kind === 5) editor.run(redo);
        else if (steps.length) editor.run(undoTo(steps[next(steps.length)]?.id as number));
        expect(count(editor, theirs), `seed ${seed}, turn ${turn}`).toBe(before);
        settle(next(4));
      }
      settle();
      const [a, b] = peers as [Peer, Peer];
      expect(a.editor.getDocument(), `seed ${seed}`).toEqual(b.editor.getDocument());
      // Each takes back all of theirs, and only the other's is left.
      const first = undoSteps(a.editor.state).at(-1);
      if (first) a.editor.run(undoTo(first.id));
      expect(undoSteps(a.editor.state)).toEqual([]);
      settle();
      expect(a.editor.getDocument(), `seed ${seed}`).toEqual(b.editor.getDocument());
    }
  });
});
