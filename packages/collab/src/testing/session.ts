import { collab, createEditor, type Editor, type FoliDocument } from "@folijs/core";
import { expect } from "vitest";
import {
  type ClientMessage,
  type Connection,
  connect,
  createAuthority,
  createHub,
  type HubMessage,
  type Outgoing,
} from "../index.js";

/** Two editors and the authority between them; messages wait for `settle`. */
export const sessionOf = (document: FoliDocument) => {
  const authority = createAuthority({ document });
  const hub = createHub(authority);
  const queue: (() => void)[] = [];
  const peers: { id: number; editor: Editor; connection: Connection }[] = [];
  const errors: string[] = [];
  const join = (id: number): Editor => {
    const snapshot = JSON.parse(
      JSON.stringify((hub.join(id)[0] as Outgoing).message),
    ) as HubMessage & { type: "snapshot" };
    const editor = createEditor({
      document: snapshot.document,
      plugins: [collab({ version: snapshot.version, clientID: id })],
    });
    const connection = connect(editor, {
      send: (sent: ClientMessage) => {
        const text = JSON.stringify(sent);
        queue.push(() => {
          for (const { to, message } of hub.receive(text, id))
            for (const peer of peers)
              if (to === "everyone" || (to === "sender") === (peer.id === id))
                queue.push(() => peer.connection.receive(JSON.stringify(message)));
        });
      },
      name: `Peer ${id}`,
      color: "#123456",
      onError: (reason, text) => errors.push(`${reason}: ${text}`),
    });
    peers.push({ id, editor, connection });
    return editor;
  };
  const a = join(1);
  const b = join(2);
  /** Delivers every message; what everyone then has, which opens for one who joins. */
  const settle = (): FoliDocument => {
    for (let n = 0; queue.length; n++) {
      if (n > 1000) throw new Error("did not settle");
      queue.shift()?.();
    }
    const { document } = authority.snapshot();
    expect(errors).toEqual([]);
    expect(a.getDocument()).toEqual(document);
    expect(b.getDocument()).toEqual(document);
    expect(() => createEditor({ document })).not.toThrow();
    return document;
  };
  return { a, b, authority, settle };
};
