import { readFileSync } from "node:fs";
import { isDeepStrictEqual } from "node:util";
import {
  collab,
  createDocument,
  createEditor,
  type Editor,
  type FoliDocument,
  Fragment,
  insertPicture,
  insertTextBox,
  type Node,
  type NodeJSON,
  parseContent,
  ReplaceStep,
  Slice,
  sendableSteps,
  setParagraphStyle,
} from "@folijs/core";
import {
  copiedDefinitions,
  EnvelopeStep,
  fitPaste,
  StoryEditStep,
  StoryStep,
  type WordContext,
  withEnvelope,
  wordContext,
} from "@folijs/core/internal";
import { embedImages, exportDocx, importDocx } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import {
  type AuthorityLimits,
  type ClientMessage,
  type Connection,
  connect,
  createAuthority,
  createHub,
  type HubMessage,
  type Outgoing,
} from "./index.js";

/** A document's images in a session (46.3): they travel with their steps and the snapshot. */

const png = (bytes: number) => `data:image/png;base64,${btoa("\x07".repeat(bytes))}`;
const picture = (data: string, alt = "A dot") =>
  insertPicture({ contentType: "image/png", data, width: 9525, height: 9525, alt });

interface Peer {
  id: number;
  editor: Editor;
  connection: Connection;
  errors: string[];
}

/** A hub and its peers; every message is JSON text, delivered in `settle`. */
function session(document: FoliDocument, limits: AuthorityLimits = {}) {
  const authority = createAuthority({ document, limits });
  const hub = createHub(authority);
  const peers: Peer[] = [];
  const queue: (() => void)[] = [];
  /** Peers whose connection is down: what is sent to them, and by them, is lost. */
  const away = new Set<Peer>();
  const route = (from: Peer, out: Outgoing[]) => {
    for (const { to, message } of out)
      for (const peer of peers)
        if (to === "everyone" || (to === "sender") === (peer === from)) {
          const text = JSON.stringify(message);
          queue.push(() => {
            if (!away.has(peer)) peer.connection.receive(text);
          });
        }
  };
  const join = (id: number): Peer => {
    const { message } = hub.join(id)[0] as Outgoing;
    const snapshot = JSON.parse(JSON.stringify(message)) as HubMessage & { type: "snapshot" };
    const editor = createEditor({
      document: snapshot.document,
      author: `Peer ${id}`,
      plugins: [collab({ version: snapshot.version, clientID: id })],
    });
    const peer = { id, editor, errors: [] as string[] } as unknown as Peer;
    peer.connection = connect(editor, {
      send: (sent: ClientMessage) => {
        const text = JSON.stringify(sent);
        if (!away.has(peer)) queue.push(() => route(peer, hub.receive(text, id)));
      },
      name: `Peer ${id}`,
      color: "#123456",
      onError: (reason, text) => peer.errors.push(`${reason}: ${text}`),
    });
    peers.push(peer);
    return peer;
  };
  /** Delivers every message, or the next `most`; `pick` says which of those waiting is next. */
  const settle = (most = Number.POSITIVE_INFINITY, pick = (_waiting: number) => 0) => {
    for (let n = 0; queue.length && n < most; n++) {
      if (n > 1000) throw new Error("did not settle");
      queue.splice(pick(queue.length), 1)[0]?.();
    }
  };
  return { authority, hub, join, settle, away };
}

const resourcesOf = (peer: Peer) => peer.editor.getDocument().resources ?? {};
const blank = (): FoliDocument =>
  createDocument({
    type: "doc",
    content: [{ type: "paragraph", content: [{ type: "text", text: "Hello world" }] }],
  });
const pictures = (document: FoliDocument) => {
  const keys: string[] = [];
  const visit = (node: NodeJSON) => {
    if (node.type === "picture") keys.push(String(node.attrs?.resource));
    node.content?.forEach(visit);
  };
  visit(document.content);
  return keys;
};

/** A copy of all of `source` pasted in `to`, as the view pastes a Foli copy. */
function pasteCopy(source: Editor, to: Editor) {
  const context = wordContext(source.state) as WordContext;
  const { content, word } = JSON.parse(
    JSON.stringify({
      content: source.state.doc.toJSON(),
      word: copiedDefinitions(context, source.state.doc),
    }),
  );
  const pasted = fitPaste(to.state, content, word);
  const tr = to.state.tr.replaceSelection(pasted.doc.slice(1, pasted.doc.content.size - 1));
  withEnvelope(tr, pasted.envelope);
  for (const { id, story } of pasted.notes ?? []) tr.step(new StoryStep(id, null, story));
  to.dispatch(tr);
}
/** Another document: one picture, its image under `key` and as its alt text. */
const pictured = (key: string, data: string) =>
  createEditor({
    document: {
      ...createDocument({
        type: "doc",
        content: [
          {
            type: "paragraph",
            content: [
              {
                type: "picture",
                attrs: { resource: key, width: 9525, height: 9525, alt: data },
              },
            ],
          },
        ],
      }),
      resources: { [key]: { contentType: "image/png", data } },
    },
  });
/** The image each picture of `peer`'s document shows. */
const shown = (peer: Peer) =>
  pictures(peer.editor.getDocument()).map((key) => resourcesOf(peer)[key]?.data);

describe("images in a session (46.3)", () => {
  it("an imported document's reach who joins, and an inserted one everyone", async () => {
    const file = readFileSync(
      new URL("../../../corpus/word/07-picture-report.docx", import.meta.url),
    );
    const { document, package: pkg } = await importDocx(file);
    const { document: kept, skipped } = embedImages(document, pkg);
    expect(skipped).toEqual([]);
    const { authority, join, settle } = session(kept);
    const a = join(1);
    const b = join(2);
    expect(resourcesOf(b)).toEqual(kept.resources);
    a.editor.select(1);
    expect(a.editor.run(picture(png(10)))).toBe(true);
    settle();
    const added = Object.keys(resourcesOf(a)).filter(
      (k) => !Object.hasOwn(kept.resources ?? {}, k),
    );
    expect(added).toHaveLength(1);
    expect(resourcesOf(b)[added[0] as string]).toEqual({ contentType: "image/png", data: png(10) });
    expect(b.editor.getDocument()).toEqual(a.editor.getDocument());
    expect(authority.snapshot().document).toEqual(a.editor.getDocument());
    // One that joins later has them with the document, and exports it without the package.
    const c = join(3);
    expect(resourcesOf(c)).toEqual(resourcesOf(a));
    const again = await importDocx(await exportDocx(c.editor.getDocument()));
    expect(pictures(again.document)).toHaveLength(pictures(kept).length + 1);
    const sizes = (d: FoliDocument) => pictures(d).map((key) => d.resources?.[key]?.size);
    expect(sizes(again.document)).toEqual([10, ...sizes(kept)]);
    expect([a, b, c].flatMap((peer) => peer.errors)).toEqual([]);
  });

  it("one pasted from another document brings its image to everyone", () => {
    const source = createEditor({ document: blank() });
    source.select(1);
    source.run(picture(png(5)));
    const { join, settle } = session(blank());
    const a = join(1);
    const b = join(2);
    pasteCopy(source, a.editor);
    settle();
    const [key] = pictures(b.editor.getDocument());
    expect(resourcesOf(b)[key as string]?.data).toBe(png(5));
    expect([...a.errors, ...b.errors]).toEqual([]);
  });

  // The longest key a document holds: the one made from it is one too.
  it.each(["image1", "foli-picture-2", "k".repeat(255)])(
    "two copies pasted at once with other images under one key both stay: %s",
    async (key) => {
      const { authority, join, settle } = session(blank());
      const a = join(1);
      const b = join(2);
      a.editor.select(1);
      b.editor.select(12);
      pasteCopy(pictured(key, png(1)), a.editor);
      pasteCopy(pictured(key, png(2)), b.editor);
      settle();
      expect([...a.errors, ...b.errors]).toEqual([]);
      expect(b.editor.getDocument()).toEqual(a.editor.getDocument());
      expect(authority.snapshot().document).toEqual(a.editor.getDocument());
      expect(shown(a)).toEqual([png(1), png(2)]);
      const again = await importDocx(await exportDocx(a.editor.getDocument()));
      const sizes = pictures(again.document).map((k) => again.document.resources?.[k]?.size);
      expect(sizes).toEqual([1, 2]);
      // Each is undone alone, and redone.
      a.editor.commands.undo();
      settle();
      expect(shown(b)).toEqual([png(2)]);
      a.editor.commands.redo();
      settle();
      expect(shown(b)).toEqual([png(1), png(2)]);
    },
  );

  it("a copy pasted again, or in its own document, keeps no second image", () => {
    const { join, settle } = session(blank());
    const a = join(1);
    const b = join(2);
    const source = pictured("image1", png(1));
    pasteCopy(source, a.editor);
    settle();
    pasteCopy(source, a.editor);
    pasteCopy(a.editor, a.editor);
    pasteCopy(source, b.editor);
    settle();
    expect(shown(b)).toEqual(pictures(b.editor.getDocument()).map(() => png(1)));
    expect(shown(b).length).toBeGreaterThan(3);
    expect(Object.keys(resourcesOf(b))).toHaveLength(1);
    expect(b.editor.getDocument()).toEqual(a.editor.getDocument());
  });

  it("two people's first pictures at once both stay, and each is undone alone", () => {
    const { authority, join, settle } = session(blank());
    const a = join(1);
    const b = join(2);
    a.editor.select(1);
    b.editor.select(12);
    a.editor.run(picture(png(1)));
    b.editor.run(picture(png(2)));
    settle();
    expect(b.editor.getDocument()).toEqual(a.editor.getDocument());
    expect(pictures(a.editor.getDocument())).toHaveLength(2);
    expect(pictures(a.editor.getDocument()).map((key) => resourcesOf(a)[key]?.data)).toEqual([
      png(1),
      png(2),
    ]);
    a.editor.commands.undo();
    settle();
    expect(pictures(b.editor.getDocument()).map((key) => resourcesOf(b)[key]?.data)).toEqual([
      png(2),
    ]);
    b.editor.commands.undo();
    settle();
    expect(authority.snapshot().document).toEqual(blank());
    expect([...a.errors, ...b.errors]).toEqual([]);
  });

  it("the authority refuses an image over its limits, and takes one within them", () => {
    const { authority, join, settle } = session(blank(), { imageSize: 10, imagesSize: 25 });
    const a = join(1);
    for (const size of [10, 10]) a.editor.run(picture(png(size)));
    settle();
    expect(authority.version).toBeGreaterThan(0);
    const before = authority.snapshot();
    a.editor.run(picture(png(6)));
    settle();
    expect(a.errors).toEqual(["too-large: images over 25 bytes in all"]);
    const b = join(2);
    b.editor.run(picture(png(11)));
    settle();
    expect(b.errors).toEqual(["too-large: an image over 10 bytes"]);
    expect(authority.snapshot()).toEqual(before);
    // Taking one away is never refused, nor an image at a URL.
    const c = join(3);
    c.editor.run(
      insertPicture({
        contentType: "image/png",
        url: "https://img.test/a.png",
        width: 9525,
        height: 9525,
        alt: "A dot",
      }),
    );
    c.editor.commands.undo();
    settle();
    expect(c.errors).toEqual([]);
  });

  it("takes at its defaults what it says: the largest image, and several made while away", () => {
    const { authority, join, settle } = session(blank());
    const a = join(1);
    a.editor.run(picture(png(3_000_000)));
    settle();
    // Sent together once the first is confirmed.
    for (const size of [1000, 1_600_000, 1_600_000, 1_600_000]) a.editor.run(picture(png(size)));
    settle();
    expect(a.errors).toEqual([]);
    expect(pictures(authority.snapshot().document)).toHaveLength(5);
    // The rest of a message is bounded as before.
    a.editor.commands.insertText("x".repeat(4_000_000));
    settle();
    expect(a.errors).toEqual(["too-large: a message over 4000000 characters without its images"]);
  });

  it("a deleted picture's image makes room, up to four times the limit", () => {
    const { join, settle } = session(blank(), { imageSize: 10, imagesSize: 25 });
    const a = join(1);
    for (let i = 0; i < 10; i++) {
      a.editor.select(1);
      a.editor.run(picture(png(10)));
      settle();
      a.editor.select(1, 2);
      a.editor.commands.deleteSelection();
      settle();
      expect(pictures(a.editor.getDocument())).toEqual([]);
      expect(a.errors).toEqual([]);
    }
    a.editor.run(picture(png(10)));
    settle();
    expect(a.errors).toEqual(["too-large: images over 25 bytes in all"]);
  });

  it("a document over the limits from the start is edited, but takes no more images", () => {
    const source = createEditor({ document: blank() });
    source.run(picture(png(50)));
    const document = source.getDocument();
    const { join, settle } = session(document, { imageSize: 10, imagesSize: 25 });
    const a = join(1);
    a.editor.commands.insertText("x");
    settle();
    expect(a.errors).toEqual([]);
    a.editor.run(picture(png(1)));
    settle();
    expect(a.errors).toEqual(["too-large: images over 25 bytes in all"]);
  });

  it.each([
    ["a page as data", { contentType: "image/png", data: "data:text/html,<script>" }],
    ["a script as its URL", { contentType: "image/png", url: "javascript:alert(1)" }],
    ["no image's type", { contentType: "text/html", url: "https://img.test/a" }],
    ["nothing", { contentType: "image/png" }],
  ])("refuses a resource with %s, one or all of them", (_, resource) => {
    const { authority } = session(blank());
    for (const step of [
      new EnvelopeStep("resources", undefined, resource, ["x"]),
      new EnvelopeStep("resources", undefined, { x: resource }),
    ])
      expect(authority.receive({ version: 0, clientID: 1, steps: [step.toJSON()] })).toMatchObject({
        ok: false,
        reason: "malformed",
      });
  });

  it.each(["__proto__", "k".repeat(300)])("refuses an entry no document holds: %s", (id) => {
    const { authority, join } = session(blank());
    for (const [key, value] of [
      ["resources", { contentType: "image/png", url: "https://img.test/a" }],
      ["controls", { kind: "text" }],
    ] as const) {
      const step = new EnvelopeStep(key, undefined, value, [id]).toJSON();
      expect(
        authority.receive(JSON.stringify({ version: 0, clientID: 1, steps: [step] })),
      ).toMatchObject({ ok: false, reason: "malformed" });
    }
    const style = { id: "Other", type: "paragraph", name: "Other" };
    const steps = [new EnvelopeStep("styles", undefined, style, ["Mine"]).toJSON()];
    expect(authority.receive({ version: 0, clientID: 1, steps })).toMatchObject({
      ok: false,
      reason: "malformed",
    });
    expect(resourcesOf(join(1))).toEqual({});
  });

  it("refuses a step whose `before` lies about what it replaces", () => {
    const { authority } = session(blank(), { imagesSize: 25 });
    const heavy = { contentType: "image/png", data: png(20) };
    const steps = [new EnvelopeStep("resources", { y: heavy }, { x: heavy, z: heavy }).toJSON()];
    expect(authority.receive({ version: 0, clientID: 1, steps })).toMatchObject({ ok: false });
  });
});

describe("undo of an image others use", () => {
  /** Everyone and the authority have one document. */
  const same = ({ authority }: ReturnType<typeof session>, peers: Peer[]) => {
    const { document } = authority.snapshot();
    for (const peer of peers) {
      expect(peer.errors).toEqual([]);
      expect(peer.editor.getDocument()).toEqual(document);
    }
    return document;
  };
  /** …and it exports: each picture has its image. */
  const whole = (made: ReturnType<typeof session>, peers: Peer[]) =>
    expect(exportDocx(same(made, peers))).resolves.toBeDefined();
  const start = (document = blank(), limits: AuthorityLimits = {}) => {
    const made = session(document, limits);
    const a = made.join(1);
    const b = made.join(2);
    a.editor.select(1);
    b.editor.select(12);
    return { made, a, b, settle: made.settle };
  };
  /** How often an image is in the steps everyone got. */
  const sent = ({ authority }: ReturnType<typeof session>) =>
    JSON.stringify(authority.log.steps).split('"data":').length - 1;
  const alts = (node: NodeJSON): unknown[] =>
    node.type === "picture" ? [node.attrs?.alt] : (node.content ?? []).flatMap(alts);
  const undo = (peer: Peer) => peer.editor.commands.undo();
  const redo = (peer: Peer) => peer.editor.commands.redo();

  it("keeps it for a picture pasted since from the same copy", async () => {
    const { made, a, b, settle } = start();
    pasteCopy(pictured("image1", png(1)), a.editor);
    settle();
    pasteCopy(pictured("image1", png(1)), b.editor);
    settle();
    undo(a);
    settle();
    expect(shown(b)).toEqual([png(1)]);
    await whole(made, [a, b]);
    redo(a);
    settle();
    expect(shown(b)).toEqual([png(1), png(1)]);
    await whole(made, [a, b]);
  });

  it("keeps it for a copy made inside the document", async () => {
    const { made, a, b, settle } = start();
    a.editor.run(picture(png(1)));
    settle();
    b.editor.select(b.editor.state.doc.content.size - 1);
    pasteCopy(b.editor, b.editor);
    settle();
    undo(a);
    settle();
    expect(shown(b)).toEqual([png(1)]);
    await whole(made, [a, b]);
  });

  it.each([
    ["header", "rId90"],
    ["footnote", "footnote:1"],
  ] as const)("keeps it for a picture in a %s", async (kind, id) => {
    const { made, a, b, settle } = start({
      ...blank(),
      stories: {
        [id]: { kind, content: { type: "doc", content: [{ type: "paragraph" }] } },
      },
    });
    a.editor.run(picture(png(1)));
    settle();
    const { doc } = b.editor.state;
    const found: Node[] = [];
    doc.descendants((node) => {
      if (node.type.name === "picture") found.push(node);
    });
    const slice = new Slice(Fragment.from(found), 0, 0);
    b.editor.dispatch(
      b.editor.state.tr.step(new StoryEditStep(id, [new ReplaceStep(1, 1, slice)])),
    );
    settle();
    undo(a);
    settle();
    const { stories, resources } = made.authority.snapshot().document;
    expect(JSON.stringify(stories)).toContain('"picture"');
    expect(Object.values(resources ?? {}).map((r) => r.data)).toEqual([png(1)]);
    await whole(made, [a, b]);
  });

  it.each([
    // How often the image travelled: added; or added, taken away and given again.
    ["the paste first", ["b", "a"], 1],
    ["the undo first", ["a", "b"], 3],
  ])("keeps it when both happen at once, %s", async (_, order, times) => {
    const { made, a, b, settle } = start();
    pasteCopy(pictured("image1", png(1)), a.editor);
    settle();
    // What is dispatched first is delivered first.
    for (const who of order)
      if (who === "a") undo(a);
      else pasteCopy(pictured("image1", png(1)), b.editor);
    settle();
    expect(sent(made)).toBe(times);
    expect(shown(b)).toEqual([png(1)]);
    await whole(made, [a, b]);
    redo(a);
    settle();
    expect(shown(b)).toEqual([png(1), png(1)]);
    undo(a);
    settle();
    expect(shown(a)).toEqual([png(1)]);
    await whole(made, [a, b]);
  });

  it("gives it back with a picture that undo or redo puts back", async () => {
    const { made, a, b, settle } = start();
    pasteCopy(pictured("image1", png(1)), a.editor);
    settle();
    pasteCopy(pictured("image1", png(1)), b.editor);
    settle();
    undo(b);
    settle();
    undo(a);
    settle();
    expect(made.authority.snapshot().document).toEqual(blank());
    redo(b);
    settle();
    expect(shown(a)).toEqual([png(1)]);
    await whole(made, [a, b]);
    redo(a);
    settle();
    expect(shown(b)).toEqual([png(1), png(1)]);
    await whole(made, [a, b]);
  });

  it("weighs it once, and sends it no second time", () => {
    const { a, b, settle } = start(blank(), { imageSize: 20, imagesSize: 25 });
    pasteCopy(pictured("image1", png(20)), a.editor);
    settle();
    pasteCopy(pictured("image1", png(20)), b.editor);
    settle();
    undo(a);
    expect(JSON.stringify(sendableSteps(a.editor.state)?.steps)).not.toContain("data:image");
    settle();
    expect([...a.errors, ...b.errors]).toEqual([]);
    a.editor.run(picture(png(10)));
    settle();
    expect(a.errors).toEqual(["too-large: images over 25 bytes in all"]);
  });

  it.each([
    ["the copy last", ["a", "b"]],
    ["the copy first", ["b", "a"]],
  ])("a picture made after an undo never takes the image's key, %s", async (_, order) => {
    const { made, a, b, settle } = start();
    a.editor.run(picture(png(1)));
    settle();
    for (const who of order)
      if (who === "a") {
        undo(a);
        a.editor.run(picture(png(2)));
      } else pasteCopy(b.editor, b.editor);
    settle();
    expect(shown(b).sort()).toEqual([png(1), png(2)].sort());
    await whole(made, [a, b]);
  });

  it("a copy pasted after its image has gone brings it again", async () => {
    const { made, a, b, settle } = start();
    a.editor.run(picture(png(1)));
    settle();
    const copied = createEditor({ document: b.editor.getDocument() });
    const context = wordContext(b.editor.state) as WordContext;
    const word = copiedDefinitions(context, b.editor.state.doc);
    undo(a);
    settle();
    const pasted = fitPaste(b.editor.state, copied.state.doc.toJSON(), word);
    const tr = b.editor.state.tr.replaceSelection(pasted.doc.slice(1, pasted.doc.content.size - 1));
    b.editor.dispatch(withEnvelope(tr, pasted.envelope));
    settle();
    expect(shown(a)).toEqual([png(1)]);
    await whole(made, [a, b]);
  });

  it("two copies at once of one an undo takes away send the image once each at most", async () => {
    const { made, a, b, settle } = start();
    const c = made.join(3);
    a.editor.run(picture(png(1)));
    settle();
    undo(a);
    for (const peer of [b, c]) pasteCopy(peer.editor, peer.editor);
    settle();
    expect(shown(a)).toEqual([png(1), png(1)]);
    // Added, taken away, given again: by one of the two.
    expect(sent(made)).toBe(3);
    await whole(made, [a, b, c]);
  });

  it("leaves no picture without its image, whatever is done in whatever order", () => {
    let seed = 0;
    const random = (n: number) => {
      seed = (seed * 48271) % 2147483647;
      return seed % n;
    };
    // The first three each found an image lost: edits not sent yet, taken back and done again.
    const seeds = [1781281548, 1623924265, 40, ...Array(20).keys()];
    for (const first of seeds) {
      seed = first + 1;
      const made = session(blank());
      const peers = [1, 2, 3].map(made.join);
      for (let i = 0; i < 25; i++) {
        const peer = peers[random(3)] as Peer;
        const { editor } = peer;
        const size = editor.state.doc.content.size;
        editor.select(1 + random(size - 1));
        const what = random(8);
        if (what < 2) pasteCopy(pictured("image1", png(1 + random(2))), editor);
        else if (what < 4) undo(peer);
        else if (what === 4) redo(peer);
        else if (what === 5) {
          editor.select(1, size - 1);
          editor.commands.deleteSelection();
        } else if (what === 6 && size < 60) pasteCopy(editor, editor);
        else if (what === 7) {
          const data = png(3 + random(9));
          editor.run(picture(data, data));
        }
        made.settle(random(6));
      }
      made.settle();
      const document = same(made, peers);
      // Each its own image: its alt text says which.
      expect(shown(peers[0] as Peer), `seed ${first}`).toEqual(alts(document.content));
    }
  }, 30_000);
});

describe("text boxes in a session", () => {
  const boxed = (text: string) =>
    createEditor({
      document: {
        ...createDocument({
          type: "doc",
          content: [
            {
              type: "paragraph",
              content: [{ type: "textBox", attrs: { story: "textbox:1", width: 1, height: 1 } }],
            },
          ],
        }),
        stories: {
          "textbox:1": {
            kind: "textBox",
            content: {
              type: "doc",
              content: [{ type: "paragraph", content: [{ type: "text", text }] }],
            },
          },
        },
      },
    });

  it.each([
    ["pasted", (peer: Peer) => pasteCopy(boxed(`From ${peer.id}`), peer.editor)],
    ["inserted", (peer: Peer) => peer.editor.run(insertTextBox())],
  ])("two %s at once each keep a text of their own", (how, add) => {
    const { join, settle } = session(blank());
    const a = join(1);
    const b = join(2);
    a.editor.select(1);
    b.editor.select(12);
    add(a);
    add(b);
    settle();
    const { stories, content } = b.editor.getDocument();
    const boxes = content.content?.[0]?.content?.filter((n) => n.type === "textBox") ?? [];
    const texts = boxes.map((box) => JSON.stringify(stories?.[String(box.attrs?.story)]));
    expect(new Set(boxes.map((box) => box.attrs?.story)).size).toBe(2);
    expect(texts.map((t) => /From \d/.exec(t)?.[0])).toEqual(
      how === "pasted" ? ["From 1", "From 2"] : [undefined, undefined],
    );
    expect(a.editor.getDocument()).toEqual(b.editor.getDocument());
    expect([...a.errors, ...b.errors]).toEqual([]);
  });
});

describe("styles in a session", () => {
  type Style = FoliDocument["styles"][number];
  type Run = NonNullable<Style["run"]>;
  const bold: Run = [{ type: "bold", attrs: { complexScript: true } }];
  const italic: Run = [{ type: "italic", attrs: { complexScript: true } }];
  const paragraph = (text: string, style?: string, run?: string): NodeJSON => ({
    type: "paragraph",
    ...(style ? { attrs: { style } } : {}),
    content: [
      {
        type: "text",
        text,
        ...(run ? { marks: [{ type: "characterStyle", attrs: { id: run } }] } : {}),
      },
    ],
  });
  /** Another document: its `styles`, and `content` between two paragraphs that join the target's. */
  const styled = (styles: Style[], content: NodeJSON) => {
    const document = createDocument({
      type: "doc",
      content: [paragraph("start"), content, paragraph("end")],
    });
    return createEditor({ document: { ...document, styles: [...document.styles, ...styles] } });
  };
  /** `x` in A's paragraph and `y` in B's: pasted at once, before either has the other's. */
  const together = (x: Editor, y: Editor, document = blank()) => {
    const { authority, join, settle } = session(document);
    const a = join(1);
    const b = join(2);
    a.editor.select(1);
    b.editor.select(12);
    pasteCopy(x, a.editor);
    pasteCopy(y, b.editor);
    settle();
    expect([...a.errors, ...b.errors]).toEqual([]);
    expect(b.editor.getDocument()).toEqual(a.editor.getDocument());
    expect(authority.snapshot().document).toEqual(a.editor.getDocument());
    return { a, b, settle, document: a.editor.getDocument() };
  };
  /** The style of the paragraph, table or text that holds `text`. */
  const styleOf = (document: FoliDocument, text: string, kind = "paragraph") => {
    let found: Style | undefined;
    const visit = (node: NodeJSON) => {
      if (!JSON.stringify(node).includes(text)) return;
      const id =
        kind === "character"
          ? node.marks?.find((m) => m.type === "characterStyle")?.attrs?.id
          : node.type === kind
            ? node.attrs?.style
            : undefined;
      if (id) found = document.styles.find((s) => s.id === id);
      node.content?.forEach(visit);
    };
    visit(document.content);
    return found;
  };
  const named = (document: FoliDocument, name: string) =>
    document.styles.filter((s) => s.name?.toLowerCase() === name.toLowerCase());
  const distinctIds = (document: FoliDocument) =>
    expect(new Set(document.styles.map((s) => s.id)).size).toBe(document.styles.length);

  const one = (id = "a1", name = "My one") =>
    styled([{ id, type: "paragraph", name, run: bold }], paragraph("From A", id));
  const other = (id = "a1", name = "Other") =>
    styled([{ id, type: "paragraph", name, run: italic }], paragraph("From B", id));

  it("two pasted at once with one id and other names both stay, in the file too", async () => {
    const { a, b, settle, document } = together(one(), other());
    const check = (d: FoliDocument) => {
      distinctIds(d);
      expect(styleOf(d, "From A")).toMatchObject({ name: "My one", run: bold });
      expect(styleOf(d, "From B")).toMatchObject({ name: "Other", run: italic });
    };
    check(document);
    check((await importDocx(await exportDocx(document))).document);
    // Each is undone alone, and redone.
    a.editor.commands.undo();
    settle();
    expect(named(b.editor.getDocument(), "My one")).toEqual([]);
    expect(styleOf(b.editor.getDocument(), "From B")).toMatchObject({ name: "Other", run: italic });
    a.editor.commands.redo();
    settle();
    check(b.editor.getDocument());
  });

  it.each([
    ["the same", "a1", "My one"],
    ["another", "b7", "my One"],
  ])("two pasted at once of one name are one style, their ids %s", async (_, id, name) => {
    const { a, b, settle, document } = together(one(), one(id, name));
    expect(named(document, "My one")).toHaveLength(1);
    const again = (await importDocx(await exportDocx(document))).document;
    expect(named(again, "My one")).toHaveLength(1);
    // A later paste uses it.
    pasteCopy(one("c3"), b.editor);
    settle();
    expect(named(a.editor.getDocument(), "My one")).toHaveLength(1);
  });

  it("one name with other definitions is the first one's, whole", () => {
    const { a, b, settle, document } = together(one(), other("a1", "My one"));
    expect(named(document, "My one")).toMatchObject([{ run: bold }]);
    expect(styleOf(document, "From B")).toBe(named(document, "My one")[0]);
    // The second one's paste is undone without it, and redone.
    b.editor.commands.undo();
    settle();
    expect(JSON.stringify(a.editor.getDocument().content)).not.toContain("From B");
    expect(styleOf(a.editor.getDocument(), "From A")).toMatchObject({ run: bold });
    b.editor.commands.redo();
    settle();
    expect(a.editor.getDocument()).toEqual(document);
  });

  it("styles based on each other in the two documents make no circle", async () => {
    const chain = (text: string, from: string, to: string) =>
      styled(
        [
          { id: "a1", type: "paragraph", name: from, basedOn: "a2" },
          { id: "a2", type: "paragraph", name: to, run: bold },
        ],
        paragraph(text, "a1"),
      );
    const { document } = together(chain("From A", "P", "Q"), chain("From B", "Q", "P"));
    expect(styleOf(document, "From A")?.name).toBe("P");
    expect(styleOf(document, "From B")?.name).toBe("Q");
    // The document still opens, and exports.
    createEditor({ document });
    expect(named((await importDocx(await exportDocx(document))).document, "P")).toHaveLength(1);
  });

  it("the styles they are based on, link to and are followed by go with each", () => {
    const family = (text: string, name: string, run: Run) =>
      styled(
        [
          { id: "a1", type: "paragraph", name, basedOn: "a2", next: "a3", link: "a4" },
          { id: "a2", type: "paragraph", name: `${name} base`, run },
          { id: "a3", type: "paragraph", name: `${name} next` },
          { id: "a4", type: "character", name: `${name} Char`, link: "a1", run },
        ],
        paragraph(text, "a1", "a4"),
      );
    const { document } = together(
      family("From A", "My one", bold),
      family("From B", "Other", italic),
    );
    distinctIds(document);
    const nameOf = (id?: string) => document.styles.find((s) => s.id === id)?.name;
    for (const [text, name] of [
      ["From A", "My one"],
      ["From B", "Other"],
    ] as const) {
      const style = styleOf(document, text);
      expect(style?.name).toBe(name);
      expect(nameOf(style?.basedOn)).toBe(`${name} base`);
      expect(nameOf(style?.next)).toBe(`${name} next`);
      expect(nameOf(style?.link)).toBe(`${name} Char`);
      const char = styleOf(document, text, "character");
      expect(char).toMatchObject({ name: `${name} Char`, link: style?.id });
    }
  });

  it("table styles, and styles of other types under one id, both stay", () => {
    const table = (text: string, name: string) =>
      styled([{ id: "a1", type: "table", name }], {
        type: "table",
        attrs: { style: "a1", grid: [2000] },
        content: [
          { type: "tableRow", content: [{ type: "tableCell", content: [paragraph(text)] }] },
        ],
      });
    const text = styled(
      [{ id: "a1", type: "character", name: "Grid A", run: italic }],
      paragraph("From B", undefined, "a1"),
    );
    const two = together(table("From A", "Grid A"), table("From B", "Grid B")).document;
    expect(styleOf(two, "From A", "table")?.name).toBe("Grid A");
    expect(styleOf(two, "From B", "table")?.name).toBe("Grid B");
    const mixed = together(table("From A", "Grid A"), text).document;
    distinctIds(mixed);
    expect(styleOf(mixed, "From A", "table")).toMatchObject({ type: "table", name: "Grid A" });
    expect(styleOf(mixed, "From B", "character")).toMatchObject({ type: "character", run: italic });
  });

  it.each([
    ["its own id", "Heading7", "My heading", 2],
    ["the same name", "Ttulo7", "Heading 7", 1],
  ])("one pasted while someone takes a built-in style, with %s", (_, id, name, count) => {
    const { join, settle } = session(blank());
    const a = join(1);
    const b = join(2);
    a.editor.select(1);
    b.editor.select(12);
    pasteCopy(one(id, name), a.editor);
    b.editor.run(setParagraphStyle("Heading7"));
    settle();
    const document = a.editor.getDocument();
    expect(b.editor.getDocument()).toEqual(document);
    expect(styleOf(document, "From A")?.name?.toLowerCase()).toBe(name.toLowerCase());
    expect(named(document, "heading 7")).toHaveLength(1);
    expect(document.styles.filter((s) => /heading$|heading 7/i.test(s.name ?? ""))).toHaveLength(
      count,
    );
    expect([...a.errors, ...b.errors]).toEqual([]);
  });

  it("styles without a name are told apart by id and type, and used again", () => {
    const unnamed = (text: string, id: string, run: Run) =>
      styled([{ id, type: "paragraph", run }], paragraph(text, id));
    const { a, settle, document } = together(
      unnamed("From A", "a1", bold),
      unnamed("From B", "a2", italic),
    );
    expect(styleOf(document, "From A")?.run).toEqual(bold);
    expect(styleOf(document, "From B")?.run).toEqual(italic);
    pasteCopy(unnamed("Again", "a1", bold), a.editor);
    settle();
    expect(a.editor.getDocument().styles).toHaveLength(document.styles.length);
  });

  it("alone, a pasted style keeps its id when it is free", () => {
    const editor = createEditor({ document: blank() });
    pasteCopy(one(), editor);
    expect(named(editor.getDocument(), "My one")).toMatchObject([{ id: "a1" }]);
    pasteCopy(other(), editor);
    expect(named(editor.getDocument(), "Other")).toMatchObject([{ id: "a11" }]);
  });

  const undo = (peer: Peer) => peer.editor.commands.undo();
  const redo = (peer: Peer) => peer.editor.commands.redo();
  /** Two people in a document, and what everyone has of it: it opens for one who joins now. */
  const two = () => {
    const made = session(blank());
    const a = made.join(1);
    const b = made.join(2);
    a.editor.select(1);
    b.editor.select(12);
    let joined = 10;
    const everyone = () => {
      made.settle();
      const { document } = made.authority.snapshot();
      expect([...a.errors, ...b.errors]).toEqual([]);
      expect(a.editor.getDocument()).toEqual(document);
      expect(b.editor.getDocument()).toEqual(document);
      expect(made.join(joined++).editor.getDocument()).toEqual(document);
      expect(problems(document)).toEqual([]);
      return document;
    };
    return { ...made, a, b, everyone };
  };
  /** What `document` names and does not have: styles and lists, of text and of other styles. */
  const problems = (document: FoliDocument): string[] => {
    const out: string[] = [];
    const { abstracts, instances } = document.numbering;
    const style = (id: unknown, by: string) => {
      if (id && !document.styles.some((s) => s.id === id)) out.push(`${by}: no style ${id}`);
    };
    const list = (id: unknown, by: string) => {
      const instance = instances.find((n) => n.id === id);
      if (id && !abstracts.some((n) => n.id === instance?.abstract))
        out.push(`${by}: no list ${id}`);
    };
    const visit = (node: NodeJSON) => {
      const text = JSON.stringify(node.content ?? "").slice(0, 60);
      style(node.attrs?.style, text);
      list((node.attrs?.numbering as { id?: number } | undefined)?.id, text);
      for (const mark of node.marks ?? [])
        if (mark.type === "characterStyle") style(mark.attrs?.id, text);
      node.content?.forEach(visit);
    };
    visit(document.content);
    for (const story of Object.values(document.stories ?? {})) visit(story.content);
    for (const s of document.styles) {
      for (const id of [s.basedOn, s.next, s.link]) style(id, `style ${s.name}`);
      list(s.paragraph?.numbering?.id, `style ${s.name}`);
    }
    return out;
  };
  /** A document with a paragraph in style `name`, based on style `base` when it is given. */
  const based = (name: string, base?: string, run: Run = bold) =>
    styled(
      [
        { id: "a1", type: "paragraph", name, run, ...(base ? { basedOn: "a2" } : {}) },
        ...(base ? [{ id: "a2", type: "paragraph", name: base, run } as Style] : []),
      ],
      paragraph(`In ${name}`, "a1"),
    );
  /** A document with a paragraph in style `name` and in the list that the style numbers with. */
  const numbered = (name: string, format = "decimal") => {
    const item = paragraph(`In ${name}`, "a1");
    const { numbering, ...source } = styled(
      [{ id: "a1", type: "paragraph", name, paragraph: { numbering: { id: 1, level: 0 } } }],
      { ...item, attrs: { ...item.attrs, numbering: { id: 1, level: 0 } } },
    ).getDocument();
    const level = { level: 0, start: 1, format, text: format === "bullet" ? "•" : "%1." };
    return createEditor({
      document: {
        ...source,
        numbering: {
          ...numbering,
          abstracts: [{ id: 1, levels: [level] }],
          instances: [{ id: 1, abstract: 1 }],
        },
      },
    });
  };
  /** Changes the definition of the document's style `name`, as a dialog would. */
  const edit = (peer: Peer, name: string, change: (style: Style) => Style) => {
    const { envelope } = wordContext(peer.editor.state) as WordContext;
    const styles = envelope.styles.map((s) => (s.name === name ? change(s) : s));
    peer.editor.dispatch(withEnvelope(peer.editor.state.tr, { ...envelope, styles }));
  };
  const italicised = (style: Style): Style => ({ ...style, run: italic });

  it("a style pasted after undo took its base away is not based on itself", () => {
    const { a, b, join, everyone, settle } = two();
    const c = join(3);
    pasteCopy(based("Q"), a.editor);
    settle();
    pasteCopy(based("P", "Q"), b.editor);
    settle();
    undo(a);
    settle();
    c.editor.select(1);
    pasteCopy(based("Q", "P"), c.editor);
    const document = everyone();
    expect(styleOf(document, "In Q")?.name).toBe("Q");
    expect(styleOf(document, "In P")?.name).toBe("P");
  });

  it("a style based on one that someone changed and undo kept is not based on itself", () => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("P", "Q"), a.editor);
    settle();
    edit(b, "P", italicised);
    settle();
    undo(a);
    settle();
    pasteCopy(based("Q", "P"), b.editor);
    expect(styleOf(everyone(), "In Q")?.name).toBe("Q");
  });

  it("a paste done again does not base a style on itself", () => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("P", "Q"), a.editor);
    settle();
    undo(a);
    settle();
    pasteCopy(based("Q", "P"), b.editor);
    settle();
    redo(a);
    const document = everyone();
    expect(styleOf(document, "In P")?.name).toBe("P");
    expect(styleOf(document, "In Q")?.name).toBe("Q");
  });

  it("two styles given each other as base at once are not based on themselves", () => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("P"), a.editor);
    pasteCopy(based("Q"), b.editor);
    settle();
    const id = (name: string) => named(a.editor.getDocument(), name)[0]?.id as string;
    edit(a, "P", (style) => ({ ...style, basedOn: id("Q") }));
    edit(b, "Q", (style) => ({ ...style, basedOn: id("P") }));
    everyone();
  });

  it("undo keeps the base and the list of a style someone changed", () => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("P", "Q"), a.editor);
    pasteCopy(numbered("L"), a.editor);
    settle();
    pasteCopy(based("P"), b.editor);
    pasteCopy(numbered("L"), b.editor);
    edit(b, "P", italicised);
    edit(b, "L", italicised);
    settle();
    undo(a);
    undo(a);
    const document = everyone();
    expect(named(document, "Q")).toHaveLength(1);
    expect(styleOf(document, "In P")).toMatchObject({ run: italic });
    expect(styleOf(document, "In L")?.paragraph?.numbering?.id).toBeTruthy();
  });

  it.each([
    ["pasted before", true],
    ["pasted at once", false],
  ])("undo keeps a style someone else's text is in, %s", async (_, before) => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("Mine", "Base"), a.editor);
    if (before) settle();
    pasteCopy(based("Mine", "Base", italic), b.editor);
    settle();
    undo(a);
    const document = everyone();
    expect(styleOf(document, "In Mine")).toMatchObject({ name: "Mine", run: bold });
    const again = (await importDocx(await exportDocx(document))).document;
    expect(styleOf(again, "In Mine")).toMatchObject({ name: "Mine", run: bold });
    redo(a);
    expect(named(everyone(), "Mine")).toHaveLength(1);
    // Neither one's text is left: both undone, and both done again.
    for (const peer of [a, b, b, a]) {
      if (peer === a && b.editor.state.doc.childCount === 1) redo(peer);
      else undo(peer);
      settle();
    }
    everyone();
  });

  it("redo brings back the style that the other's undo took since", () => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("Mine"), a.editor);
    pasteCopy(based("Mine", "Base", italic), b.editor);
    settle();
    undo(b);
    settle();
    undo(a);
    expect(named(everyone(), "Mine")).toEqual([]);
    redo(b);
    expect(styleOf(everyone(), "In Mine")).toMatchObject({ run: bold });
    redo(a);
    expect(named(everyone(), "Mine")).toHaveLength(1);
  });

  it("redo of a paste uses the style another brought under its name since", () => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("Mine"), a.editor);
    settle();
    undo(a);
    settle();
    pasteCopy(based("Mine", undefined, italic), b.editor);
    settle();
    redo(a);
    const document = everyone();
    expect(JSON.stringify(document.content).split("In Mine")).toHaveLength(3);
    expect(named(document, "Mine")).toMatchObject([{ run: italic }]);
  });

  it("undo keeps a list that has items someone copied inside the document", () => {
    const { a, b, everyone, settle } = two();
    a.editor.select(12);
    pasteCopy(numbered("L"), a.editor);
    settle();
    b.editor.select(1);
    pasteCopy(b.editor, b.editor);
    settle();
    const list = b.editor.getDocument().numbering;
    undo(a);
    const document = everyone();
    expect(JSON.stringify(document.content).split("In L")).toHaveLength(2);
    expect(document.numbering).toEqual(list);
  });

  it("a list pasted after undo does not take the number of the one undone", () => {
    const { a, b, everyone, settle } = two();
    a.editor.select(12);
    pasteCopy(numbered("L"), a.editor);
    settle();
    b.editor.select(1);
    pasteCopy(b.editor, b.editor);
    undo(a);
    pasteCopy(numbered("M", "bullet"), a.editor);
    const document = everyone();
    const formatOf = (text: string) => {
      const item = document.content.content?.find((n) => JSON.stringify(n).includes(text));
      const id = (item?.attrs?.numbering as { id: number } | undefined)?.id;
      const { abstracts, instances } = document.numbering;
      const of = instances.find((n) => n.id === id)?.abstract;
      return abstracts.find((n) => n.id === of)?.levels[0]?.format;
    };
    expect([formatOf("In L"), formatOf("In M")]).toEqual(["decimal", "bullet"]);
  });

  it.each([
    [
      "a footnote",
      ({ editor }: Peer, id: string) => {
        const story: NodeJSON = { type: "doc", content: [paragraph("Note", id)] };
        const doc = parseContent(story, { schema: editor.state.schema });
        const step = new StoryStep("footnote:9", null, { kind: "footnote", doc });
        editor.dispatch(editor.state.tr.step(step));
      },
    ],
    [
      "a change of style someone can still reject",
      ({ editor }: Peer, id: string) => {
        editor.select(1);
        editor.run(setParagraphStyle(id));
        editor.commands.setTrackChanges(true);
        editor.run(setParagraphStyle("Heading1"));
      },
    ],
  ])("undo keeps a style, and its base, that only %s is in", (_, use) => {
    const { a, b, everyone, settle } = two();
    pasteCopy(based("Mine", "Base"), a.editor);
    settle();
    use(b, named(b.editor.getDocument(), "Mine")[0]?.id as string);
    settle();
    undo(a);
    const document = everyone();
    expect(JSON.stringify(document.content)).not.toContain("In Mine");
    expect(named(document, "Mine")).toHaveLength(1);
    expect(named(document, "Base")).toHaveLength(1);
  });

  it("undo keeps a table style, and takes it away when no one uses it", () => {
    const table = () =>
      styled([{ id: "a1", type: "table", name: "Grid A" }], {
        type: "table",
        attrs: { style: "a1", grid: [2000] },
        content: [
          { type: "tableRow", content: [{ type: "tableCell", content: [paragraph("Cell")] }] },
        ],
      });
    const { a, b, everyone, settle } = two();
    pasteCopy(table(), a.editor);
    settle();
    undo(a);
    expect(named(everyone(), "Grid A")).toEqual([]);
    redo(a);
    settle();
    pasteCopy(table(), b.editor);
    settle();
    undo(a);
    expect(styleOf(everyone(), "Cell", "table")?.name).toBe("Grid A");
  });

  it("a paste with a style and a picture is undone from under someone else's, and redone", async () => {
    const both = () => {
      const source = based("Mine", "Base");
      source.select(source.state.doc.content.size - 1);
      source.run(picture(png(4)));
      return source;
    };
    const { a, b, everyone, settle } = two();
    pasteCopy(both(), a.editor);
    settle();
    pasteCopy(both(), b.editor);
    settle();
    undo(a);
    const document = everyone();
    expect(shown(b)).toEqual([png(4)]);
    expect(styleOf(document, "In Mine")?.name).toBe("Mine");
    await expect(exportDocx(document)).resolves.toBeDefined();
    redo(a);
    everyone();
    expect(shown(b)).toEqual([png(4), png(4)]);
    undo(b);
    undo(a);
    everyone();
    expect(shown(b)).toEqual([]);
  });

  /**
   * What goes wrong in a session of three and one who joins late: pastes, styles changed, given
   * and based on others, tracked and plain deletions, undo and redo, messages in any order,
   * connections lost.
   */
  const wrongIn = (first: number): string[] => {
    let seed = first + 1;
    const random = (n: number) => {
      seed = (seed * 48271) % 2147483647;
      return seed % n;
    };
    const made = session(blank());
    const peers = [1, 2, 3].map(made.join);
    const sources = [
      () => based("Mine"),
      () => based("Mine", undefined, italic),
      () => based("P", "Q"),
      () => based("Q", "P"),
      () => based("Q"),
      () => based("Mine", "P"),
      () => numbered("L"),
      () => numbered("P"),
      () => pictured("image1", png(1)),
    ];
    try {
      for (let i = 0; i < 30; i++) {
        const peer = peers[random(3)] as Peer;
        const { editor } = peer;
        editor.select(1 + random(editor.state.doc.content.size - 1));
        const what = random(17);
        if (what < 4) pasteCopy((sources[random(sources.length)] as () => Editor)(), editor);
        else if (what < 7) undo(peer);
        else if (what < 9) redo(peer);
        else if (what === 9) {
          const name = ["Mine", "P", "Q", "L"][random(4)] as string;
          const run = [bold, italic, [...bold, ...italic]][random(3)] as Run;
          edit(peer, name, (style) => ({ ...style, run }));
        } else if (what === 10) editor.commands.splitBlock();
        else if (what === 11) editor.commands.setTrackChanges(random(2) === 0);
        else if (what === 12) {
          const size = editor.state.doc.content.size - 1;
          const from = 1 + random(size);
          editor.select(from, Math.min(size, from + random(30)));
          editor.commands.deleteSelection();
        } else if (what === 13 && editor.state.doc.childCount < 12) pasteCopy(editor, editor);
        else if (what < 16) {
          const { envelope } = wordContext(editor.state) as WordContext;
          const own = envelope.styles.filter((s) => /^(Mine|P|Q|L)$/.test(s.name ?? ""));
          const [one, other] = [own[random(own.length)], own[random(own.length)]];
          if (!one || !other) continue;
          if (what === 14) editor.run(setParagraphStyle(one.id));
          else {
            // As a dialog lets one: not on a style that is based on this one.
            const chain = [other.id];
            for (let at = other.basedOn; at; at = own.find((s) => s.id === at)?.basedOn)
              chain.push(at);
            if (!chain.includes(one.id))
              edit(peer, one.name as string, (s) => ({ ...s, basedOn: other.id }));
          }
        } else if (made.away.has(peer)) {
          made.away.delete(peer);
          peer.connection.resume();
        } else made.away.add(peer);
        made.settle(random(6), random);
      }
      for (const peer of made.away) {
        made.away.delete(peer);
        peer.connection.resume();
      }
      made.settle(undefined, random);
      for (const peer of peers) peer.connection.resume();
      made.settle();
      const { document } = made.authority.snapshot();
      const late = made.join(4).editor.getDocument();
      const text = JSON.stringify(document);
      const apart = [late, ...peers.map((peer) => peer.editor.getDocument())].filter(
        (d) => !isDeepStrictEqual(d, document),
      );
      return [
        ...peers.flatMap((peer) => peer.errors),
        ...apart.map(() => `apart: ${text.length}`),
        ...problems(document),
      ];
    } catch (error) {
      return [String(error)];
    }
  };

  it("leaves no text without its style or list, whatever is done in whatever order", () => {
    for (let seed = 0; seed < 25; seed++) expect(wrongIn(seed), `seed ${seed}`).toEqual([]);
  }, 30_000);
});
