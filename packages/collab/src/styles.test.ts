import {
  collab,
  createDocument,
  createEditor,
  type Editor,
  type FoliDocument,
  type NodeJSON,
  setParagraphStyle,
} from "@folijs/core";
import { type WordContext, withEnvelope, wordContext } from "@folijs/core/internal";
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

/** Styles two people change at once (50.2). */

type Style = FoliDocument["styles"][number];

const paragraph = (text: string, style?: string): NodeJSON => ({
  type: "paragraph",
  ...(style ? { attrs: { style } } : {}),
  content: [{ type: "text", text }],
});

const document = (): FoliDocument => {
  const made = createDocument({
    type: "doc",
    content: [paragraph("One", "P"), paragraph("Two", "Q"), paragraph("Three")],
  });
  return {
    ...made,
    styles: [
      ...made.styles,
      {
        id: "P",
        type: "paragraph",
        name: "P",
        basedOn: "Normal",
        paragraph: { tabs: [{ position: 720, kind: "left" }] },
        run: [{ type: "fontSize", attrs: { value: 24 } }],
      } as Style,
      { id: "Q", type: "paragraph", name: "Q", basedOn: "Normal" } as Style,
    ],
  };
};

/** Two editors and the authority between them; messages wait for `settle`. */
const session = () => {
  const authority = createAuthority({ document: document() });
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

const styleIn = (from: FoliDocument, id: string) => from.styles.find((s) => s.id === id);

/** Changes the definition of style `id`; `change` returning undefined takes it away. */
const edit = (editor: Editor, id: string, change: (style: Style) => Style | undefined) => {
  const { envelope } = wordContext(editor.state) as WordContext;
  const styles = envelope.styles.flatMap((s) => (s.id === id ? (change(s) ?? []) : s));
  editor.dispatch(withEnvelope(editor.state.tr, { ...envelope, styles }));
};
const mark = (type: string, attrs = {}) => ({ type, attrs });
const withMark =
  (type: string, attrs = {}) =>
  (style: Style): Style =>
    ({
      ...style,
      run: [...(style.run ?? []).filter((m) => m.type !== type), mark(type, attrs)],
    }) as Style;

/** Runs `x` by A and `y` by B at once, A's first at the authority, then the other way round. */
const eitherOrder = (
  x: (editor: Editor) => void,
  y: (editor: Editor) => void,
  check: (document: FoliDocument) => void,
) => {
  for (const [first, second] of [
    [x, y],
    [y, x],
  ] as const) {
    const { a, b, settle } = session();
    first(a);
    second(b);
    check(settle());
  }
};

describe("one style changed by two people at once", () => {
  it("each one's text formatting stays", () => {
    eitherOrder(
      (e) => edit(e, "P", withMark("bold")),
      (e) => edit(e, "P", withMark("color", { value: "FF0000" })),
      (document) => {
        const run = styleIn(document, "P")?.run ?? [];
        expect(run.map((m) => m.type).sort()).toEqual(["bold", "color", "fontSize"]);
      },
    );
  });

  it("each one's tab stops stay, and a stop taken away stays away", () => {
    const tabs =
      (...positions: number[]) =>
      (style: Style): Style =>
        ({
          ...style,
          paragraph: {
            ...style.paragraph,
            tabs: positions.map((position) => ({ position, kind: "left" })),
          },
        }) as Style;
    eitherOrder(
      (e) => edit(e, "P", tabs(720, 1440)),
      (e) => edit(e, "P", tabs(2880)),
      (document) => {
        const found = styleIn(document, "P")?.paragraph?.tabs ?? [];
        expect(found.map((t) => t.position).sort((x, y) => x - y)).toEqual([1440, 2880]);
      },
    );
  });

  it("undo takes back one's own change and leaves the other's", () => {
    const { a, b, settle } = session();
    edit(a, "P", withMark("bold"));
    settle();
    edit(b, "P", withMark("italic"));
    settle();
    a.commands.undo();
    const types = () => (styleIn(settle(), "P")?.run ?? []).map((m) => m.type);
    expect(types()).toEqual(["fontSize", "italic"]);
    a.commands.redo();
    expect(types().sort()).toEqual(["bold", "fontSize", "italic"]);
  });

  it("undo leaves a property that the other has changed since", () => {
    const { a, b, settle } = session();
    edit(a, "P", withMark("fontSize", { value: 30 }));
    settle();
    edit(b, "P", withMark("fontSize", { value: 40 }));
    settle();
    a.commands.undo();
    expect(styleIn(settle(), "P")?.run).toEqual([mark("fontSize", { value: 40 })]);
  });

  it("deleted by one and changed by the other, it stays deleted", () => {
    eitherOrder(
      (e) => {
        // Nothing names it any more: what others still use stays (`images.test.ts`).
        e.select(1);
        e.run(setParagraphStyle("Normal"));
        edit(e, "P", () => undefined);
      },
      (e) => edit(e, "P", withMark("bold")),
      (document) => expect(styleIn(document, "P")).toBeUndefined(),
    );
  });

  it("two bases that would close a circle: the later one keeps the base it had", () => {
    const { a, b, settle } = session();
    edit(a, "P", (s) => ({ ...s, basedOn: "Q" }));
    edit(b, "Q", (s) => ({ ...s, basedOn: "P" }));
    const document = settle();
    expect(styleIn(document, "P")?.basedOn).toBe("Q");
    expect(styleIn(document, "Q")?.basedOn).toBe("Normal");
  });
});

it("the authority refuses a style based on itself", () => {
  const { authority } = session();
  const before = document().styles.find((s) => s.id === "P");
  const result = authority.receive({
    version: 0,
    clientID: 9,
    steps: [
      {
        stepType: "envelope",
        key: "styles",
        path: ["P"],
        before,
        after: { ...before, basedOn: "P" },
      },
    ],
  });
  expect(result).toMatchObject({ ok: false, reason: "invalid" });
});
