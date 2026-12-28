import {
  applyStyle,
  changeStyle,
  collab,
  createDocument,
  createEditor,
  createStyle,
  deleteStyle,
  documentStyles,
  type Editor,
  type FoliDocument,
  type NodeJSON,
  setParagraphStyle,
  updateStyleToSelection,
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

  it("a value of several parts is one side's: a line and its rule, a border, a font", () => {
    const paragraph =
      (props: object) =>
      (style: Style): Style =>
        ({ ...style, paragraph: { ...style.paragraph, ...props } }) as Style;
    const side = (style: string, size: number, color: string) => ({
      borders: { top: { style, size, space: 1, color } },
    });
    const minor = { asciiTheme: "minorHAnsi", hAnsiTheme: "minorHAnsi" };
    const font = (name: string) => ({ ascii: name, hAnsi: name });
    // [as it was, A's, B's]
    const cases: [string, (s: Style) => Style, (s: Style) => Style, (s: Style) => Style][] = [
      [
        "line",
        paragraph({ spacing: { line: 259, lineRule: "auto" } }),
        paragraph({ spacing: { line: 300, lineRule: "exact" } }),
        paragraph({ spacing: { line: 400, lineRule: "exact" } }),
      ],
      [
        "indent",
        paragraph({ indent: { left: 720 } }),
        paragraph({ indent: { left: 720, firstLine: 300 } }),
        paragraph({ indent: { left: 720, hanging: 400 } }),
      ],
      [
        "border",
        paragraph(side("single", 4, "FF0000")),
        paragraph(side("double", 12, "FF0000")),
        paragraph(side("single", 24, "00FF00")),
      ],
      [
        "font",
        withMark("font", minor),
        withMark("font", font("Arial")),
        withMark("font", font("Georgia")),
      ],
    ];
    for (const [name, was, mine, theirs] of cases) {
      const last = theirs(was({ id: "P" } as Style));
      const shown = (document: FoliDocument) => {
        const { paragraph: { tabs: _tabs, ...rest } = {}, run = [] } = styleIn(document, "P") ?? {};
        return [rest, run.filter((m) => m.type === "font")];
      };
      const wanted = [last.paragraph ?? {}, (last.run ?? []).filter((m) => m.type === "font")];
      // A's undone after B's.
      const { a, b, settle } = session();
      edit(a, "P", was);
      settle();
      edit(a, "P", mine);
      settle();
      edit(b, "P", theirs);
      settle();
      a.commands.undo();
      expect([name, ...shown(settle())]).toEqual([name, ...wanted]);
      // Both at once: the one the authority took last.
      const both = session();
      edit(both.a, "P", was);
      both.settle();
      edit(both.a, "P", mine);
      edit(both.b, "P", theirs);
      expect([name, ...shown(both.settle())]).toEqual([name, ...wanted]);
    }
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

describe("a style updated to match three bold paragraphs, a paragraph of someone else's between them", () => {
  /** All bold, then A updates Q to match and B, at any moment, adds `marks` text after the first. */
  const start = () => {
    const made = session();
    const { a, settle } = made;
    a.select(1, a.state.doc.content.size - 1);
    a.commands.toggleMark("bold");
    settle();
    a.select(1, a.state.doc.content.size - 1);
    return made;
  };
  const insert = (editor: Editor, ...marks: { type: string }[]) => {
    const node = editor.state.schema.nodeFromJSON({
      type: "paragraph",
      content: [{ type: "text", text: "Mine", marks }],
    });
    editor.dispatch(editor.state.tr.insert(editor.state.doc.child(0).nodeSize, node));
  };
  const marksOf = (document: FoliDocument) =>
    document.content.content?.map((n) => (n.content?.[0]?.marks ?? []).map((m) => m.type));

  it("undoing the update leaves the other's paragraph as it is", () => {
    const { a, b, settle } = start();
    expect(a.run(updateStyleToSelection("Q"))).toBe(true);
    settle();
    insert(b);
    expect(marksOf(settle())).toEqual([[], [], [], []]);
    a.commands.undo();
    expect(marksOf(settle())).toEqual([["bold"], [], ["bold"], ["bold"]]);
  });

  it("at the same moment, the other's bold paragraph stays bold", () => {
    const { a, b, settle } = start();
    insert(b, { type: "bold" });
    expect(a.run(updateStyleToSelection("Q"))).toBe(true);
    expect(marksOf(settle())).toEqual([[], ["bold"], [], []]);
  });
});

describe("a style deleted on purpose", () => {
  const type = (editor: Editor, at: number) => {
    editor.select(at);
    editor.commands.insertText("x");
  };

  it("stays deleted while the other types, in its text or elsewhere", () => {
    for (const at of [2, 12])
      eitherOrder(
        (e) => e.run(deleteStyle("P")),
        (e) => type(e, at),
        (document) => {
          expect(styleIn(document, "P")).toBeUndefined();
          expect(JSON.stringify(document.content)).toContain("x");
        },
      );
  });

  it("stays deleted when the other puts text in it at that moment, and after more typing", () => {
    eitherOrder(
      (e) => e.run(deleteStyle("P")),
      (e) => {
        e.select(12);
        e.run(applyStyle("P"));
      },
      (document) => expect(styleIn(document, "P")).toBeUndefined(),
    );
    const { a, b, settle } = session();
    a.run(deleteStyle("P"));
    settle();
    type(b, 2);
    type(a, 12);
    expect(styleIn(settle(), "P")).toBeUndefined();
  });

  it("comes back when the other puts the first text in it at that moment", () => {
    for (const deleteFirst of [true, false]) {
      const { a, b, settle } = session();
      a.select(1);
      a.run(setParagraphStyle("Normal"));
      settle();
      b.select(12);
      if (deleteFirst) a.run(deleteStyle("P"));
      expect(b.run(applyStyle("P"))).toBe(true);
      if (!deleteFirst) a.run(deleteStyle("P"));
      expect(styleIn(settle(), "P")).toBeDefined();
    }
  });

  it("undo gives it back with its text, also after the other's edits, and redo deletes it", () => {
    const { a, b, settle } = session();
    const before = styleIn(settle(), "P");
    a.run(deleteStyle("P"));
    settle();
    type(b, 2);
    settle();
    a.commands.undo();
    expect(styleIn(settle(), "P")).toEqual(before);
    a.commands.redo();
    expect(styleIn(settle(), "P")).toBeUndefined();
    a.commands.undo();
    expect(styleIn(settle(), "P")).toEqual(before);
  });

  it("two styles made at once under one name are two styles with two names", () => {
    const { a, b, settle } = session();
    a.run(createStyle({ name: "Mine", type: "paragraph" }, { apply: true }));
    b.run(createStyle({ name: "Mine", type: "paragraph" }, { apply: true }));
    const document = settle();
    const made = document.styles.filter((s) => /^Mine/.test(s.name ?? ""));
    expect(new Set(made.map((s) => s.id)).size).toBe(2);
    expect(new Set(made.map((s) => s.name)).size).toBe(2);
    // One made after a delete is another style too.
    a.run(deleteStyle(made[0]?.id as string));
    settle();
    b.run(createStyle({ name: "Mine", type: "paragraph" }));
    expect(settle().styles.filter((s) => s.id === made[0]?.id)).toEqual([]);
  });

  it("whatever two people do with styles, they end with the same document, and it opens", () => {
    // A fixed sequence of numbers: a failure comes back.
    let seed = 7;
    const random = (n: number) => {
      seed = (seed * 48271) % 2147483647;
      return seed % n;
    };
    for (let round = 0; round < 25; round++) {
      const { a, b, settle } = session();
      for (let n = 0; n < 20; n++) {
        const e = random(2) ? a : b;
        const own = documentStyles(e.state).filter((s) => s.inDocument);
        const id = () => own[random(own.length)]?.id as string;
        e.select(1 + random(e.state.doc.content.size - 2));
        const acts = [
          () => e.run(createStyle({ name: `S${random(4)}`, type: "linked" }, { apply: true })),
          () => e.run(deleteStyle(id())),
          () => e.run(deleteStyle(id())),
          () => e.run(changeStyle(id(), { basedOn: id() })),
          () => e.run(changeStyle(id(), { name: `S${random(4)}` })),
          () => e.run(changeStyle(id(), { next: id(), quick: random(2) === 0 })),
          () => e.run(applyStyle(id())),
          () => e.commands.undo(),
          () => e.commands.redo(),
          () => type(e, e.state.selection.from),
        ];
        acts[random(acts.length)]?.();
        if (random(4) === 0) settle();
      }
      settle();
    }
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
