import { readFileSync } from "node:fs";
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
  ReplaceStep,
  Slice,
  sendableSteps,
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
  const route = (from: Peer, out: Outgoing[]) => {
    for (const { to, message } of out)
      for (const peer of peers)
        if (to === "everyone" || (to === "sender") === (peer === from)) {
          const text = JSON.stringify(message);
          queue.push(() => peer.connection.receive(text));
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
        queue.push(() => route(peer, hub.receive(text, id)));
      },
      name: `Peer ${id}`,
      color: "#123456",
      onError: (reason, text) => peer.errors.push(`${reason}: ${text}`),
    });
    peers.push(peer);
    return peer;
  };
  /** Delivers every message, or the next `most`. */
  const settle = (most = Number.POSITIVE_INFINITY) => {
    for (let n = 0; queue.length && n < most; n++) {
      if (n > 1000) throw new Error("did not settle");
      queue.shift()?.();
    }
  };
  return { authority, hub, join, settle };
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
