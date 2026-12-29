// @vitest-environment jsdom
import {
  addComment,
  type Command,
  changeStyle,
  collab,
  createEditor,
  type Editor,
  type EditorOptions,
  editComment,
  type FoliDocument,
  insertNote,
  insertTextBox,
  type MarkJSON,
  type NodeJSON,
  named,
  type PasteMode,
  receiveTransaction,
  redo,
  replyToComment,
  resolveComment,
  Step,
  type StyleJSON,
  sendableSteps,
  setAlign,
  setFontSize,
  setTrackChanges,
  splitBlock,
  undo,
  undoSteps,
  wordKeymap,
} from "@folijs/core";
import { type WordContext, wordContext } from "@folijs/core/internal";
import { afterEach, describe, expect, it, vi } from "vitest";
import { FOLI_MIME, serializeRange } from "./clipboard.js";
import { EditorView, type EditorViewOptions } from "./index.js";

/** Word's paste options (52.4): how a paste looks, and switching it after. */

const heading = (run: MarkJSON[], paragraph = {}): StyleJSON[] => [
  { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
  { id: "Heading1", type: "paragraph", name: "heading 1", basedOn: "Normal", run, paragraph },
];
const size = (value: number): MarkJSON => ({ type: "fontSize", attrs: { value } });
const color = (value: string): MarkJSON => ({ type: "color", attrs: { value } });
const font = (name: string): MarkJSON => ({ type: "font", attrs: { ascii: name, hAnsi: name } });
const text = (value: string, ...marks: MarkJSON[]): NodeJSON => ({
  type: "text",
  text: value,
  ...(marks.length ? { marks } : {}),
});
const p = (attrs: Record<string, unknown>, ...content: NodeJSON[]): NodeJSON => ({
  type: "paragraph",
  ...(Object.keys(attrs).length ? { attrs } : {}),
  ...(content.length ? { content } : {}),
});
const documentOf = (styles: StyleJSON[], ...content: NodeJSON[]): FoliDocument => ({
  schemaVersion: 5,
  section: {},
  defaults: { run: [size(22)] },
  styles,
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content },
});

const views: EditorView[] = [];
// jsdom lays nothing out: where notes and boxes ask, nothing is anywhere.
Range.prototype.getClientRects = () => [] as unknown as DOMRectList;
afterEach(() => {
  for (const view of views.splice(0)) {
    view.destroy();
    view.host.remove();
  }
});
function mount(document: FoliDocument, options: EditorViewOptions = {}, more: EditorOptions = {}) {
  const editor = createEditor({ ...more, document });
  const host = globalThis.document.createElement("div");
  globalThis.document.body.append(host);
  const view = new EditorView(host, editor, options);
  views.push(view);
  const story = () => editor.storyView as NonNullable<Editor["storyView"]>;
  return {
    editor,
    view,
    paste: (types: Record<string, string>, mode?: boolean | PasteMode) =>
      story().paste?.(clipboard(types), mode),
    offer: () => story().pasteOffer ?? null,
    switchTo: (mode: PasteMode) => story().switchPaste?.(mode),
    dismiss: () => story().dismissPaste?.(),
    blocks: () => editor.getDocument().content.content ?? [],
    lines: () => editor.state.doc.content.content.map((node) => node.textContent),
  };
}
const clipboard = (types: Record<string, string>) =>
  ({ getData: (type: string) => types[type] ?? "", files: [], items: [], types: [] }) as never;
/** What copying all of `document` gives. */
function copied(document: FoliDocument, from?: number, to?: number): Record<string, string> {
  const { state } = createEditor({ document });
  const { json, html, text } = serializeRange(
    state.doc,
    from ?? 0,
    to ?? state.doc.content.size,
    globalThis.document,
    { context: wordContext(state) as WordContext, ratio: () => 1.2 },
  );
  return { [FOLI_MIME]: json, "text/html": html, "text/plain": text };
}
/** A change made elsewhere. */
const others = (editor: Editor, at: number, inserted: string) =>
  editor.dispatch(editor.state.tr.insertText(inserted, at).setMeta("addToHistory", false));

const SOURCE = documentOf(
  heading([size(40), color("C00000")], { justification: "center" }),
  p({ style: "Heading1" }, text("Title")),
  p({}, text("plain "), text("bold", { type: "bold" })),
);
SOURCE.defaults = { run: [size(22), font("Georgia")] };
const TARGET = (...content: NodeJSON[]) =>
  documentOf(heading([size(30), { type: "bold" }]), ...content);

describe("how a paste looks (52.4)", () => {
  it("as the document's styles have it, or as where it was copied", () => {
    const styles = mount(TARGET(p({})));
    styles.paste(copied(SOURCE));
    expect(styles.blocks()[0]).toEqual(p({ style: "Heading1" }, text("Title")));
    const source = mount(TARGET(p({})));
    source.paste(copied(SOURCE), "source");
    const [title, plain] = source.blocks();
    expect(title?.attrs).toMatchObject({ style: "Heading1", justification: "center" });
    const marks = new Map(title?.content?.[0]?.marks?.map((m) => [m.type, m.attrs]));
    expect(marks.get("fontSize")).toMatchObject({ value: 40 });
    expect(marks.get("color")).toMatchObject({ value: "C00000" });
    expect(marks.get("bold")).toMatchObject({ value: false });
    expect(marks.get("font")).toMatchObject({ ascii: "Georgia" });
    // Only what differs is written: the size is this document's too.
    expect(plain?.content?.[0]?.marks?.map((m) => m.type)).toEqual(["font"]);
  });

  it("source: a heading's words keep their look in a line of text", () => {
    const { editor, paste, blocks } = mount(TARGET(p({}, text("ab"))));
    editor.select(2);
    paste(copied(SOURCE, 1, 6), "source");
    expect(blocks()).toHaveLength(1);
    expect(blocks()[0]?.attrs).toBeUndefined();
    expect(blocks()[0]?.content?.[1]).toMatchObject({ text: "Title" });
    expect(
      blocks()[0]
        ?.content?.[1]?.marks?.map((m) => m.type)
        .sort(),
    ).toEqual(["color", "font", "fontSize"]);
  });

  it("merged: the text around it, its lists, and only its emphasis kept", () => {
    const { editor, paste, blocks } = mount(
      TARGET(p({ justification: "right" }, text("ab", color("00B050")))),
    );
    editor.select(3);
    paste(copied(SOURCE), "merge");
    expect(blocks()).toEqual([
      p({ justification: "right" }, text("abTitle", color("00B050"))),
      p(
        { justification: "right" },
        text("plain ", color("00B050")),
        text("bold", { type: "bold" }, color("00B050")),
      ),
    ]);
    expect(editor.getDocument().styles).toEqual(TARGET().styles);
  });

  it("text alone, and HTML with its own fonts only as the source", () => {
    const html = `<style><!-- p.MsoNormal, li.MsoNormal {margin:0cm; font-size:14.0pt; font-family:"Verdana",sans-serif;} --></style>
      <p class=MsoNormal>One <span style="font-size:20px;font-family:serif">two</span></p>`;
    const types = { "text/html": html, "text/plain": "One two" };
    const as = (mode: PasteMode) => {
      const target = mount(TARGET(p({})));
      target.paste(types, mode);
      return target.blocks()[0]?.content?.map((n) => [n.text, n.marks ?? []]);
    };
    expect(as("text")).toEqual([["One two", []]]);
    expect(as("styles")).toEqual([["One two", []]]);
    expect(as("merge")).toEqual([["One two", []]]);
    const [one, two] = as("source") ?? [];
    expect(one?.[1]).toMatchObject([{ attrs: { ascii: "Verdana" } }, { attrs: { value: 28 } }]);
    expect(two?.[1]).toMatchObject([{ attrs: { ascii: "Verdana" } }, { attrs: { value: 30 } }]);
  });

  it("the view's default is what a paste that says nothing looks as", () => {
    const { view, paste, offer } = mount(TARGET(p({})), { pasteMode: "merge" });
    paste(copied(SOURCE));
    expect(offer()?.mode).toBe("merge");
    view.setOptions({ pasteMode: "text" });
    paste(copied(SOURCE));
    expect(offer()?.mode).toBe("text");
  });
});

describe("switching a paste (52.4)", () => {
  it("is in place and one undo step, whatever the ways; redo gives the last one", () => {
    const target = mount(TARGET(p({}, text("a|b"))));
    const { editor, paste, offer, switchTo, lines, blocks } = target;
    const before = editor.getDocument();
    editor.select(2, 3);
    paste(copied(SOURCE));
    const first = editor.getDocument();
    expect(offer()).toMatchObject({ mode: "styles", modes: ["source", "styles", "merge", "text"] });
    for (const mode of ["text", "source", "merge", "styles"] as const) {
      expect(switchTo(mode)).toBe(true);
      expect(offer()?.mode).toBe(mode);
      expect(lines()).toEqual(["aTitle", "plain boldb"]);
      expect(undoSteps(editor.state).map(({ name }) => name)).toEqual(["Paste"]);
    }
    expect(editor.getDocument()).toEqual(first);
    switchTo("text");
    const alone = blocks();
    editor.run(undo);
    expect(editor.getDocument()).toEqual(before);
    expect(offer()).toBeNull();
    editor.run(redo);
    expect(blocks()).toEqual(alone);
  });

  it("keeps what others wrote beside it, and is over once they write in it", () => {
    const { editor, paste, offer, switchTo, lines } = mount(TARGET(p({}, text("ab"))));
    editor.select(2);
    paste(copied(SOURCE, 1, 6));
    others(editor, 7, "<right>");
    others(editor, 2, "<left>");
    others(editor, 1, "0");
    expect(offer()?.pos).toBe(14);
    expect(switchTo("text")).toBe(true);
    expect(lines()[0]).toBe("0a<left>Title<right>b");
    others(editor, 11, "X");
    expect(offer()).toBeNull();
    expect(switchTo("source")).toBe(false);
    expect(lines()[0]).toContain("X");
  });

  it("pastes over what it replaced again; is over once others write right beside that", () => {
    for (const trackChanges of [false, true]) {
      const target = () => {
        const mounted = mount(TARGET(p({}, text("a old b"))), {}, { trackChanges, author: "Ana" });
        mounted.editor.select(3, 6);
        mounted.paste(copied(SOURCE, 1, 6));
        return mounted;
      };
      const struck = trackChanges ? "old" : "";
      const { editor, switchTo } = target();
      others(editor, 1, "<far>");
      expect(switchTo("text")).toBe(true);
      expect(editor.state.doc.textContent).toBe(`<far>a ${struck}Title b`);
      editor.run(undo);
      expect(editor.state.doc.textContent).toBe("<far>a old b");
      for (const right of [true, false]) {
        const { editor, offer, switchTo } = target();
        others(editor, right ? (offer()?.pos ?? 0) : 3, "<theirs>");
        const { doc } = editor.state;
        expect(offer()).toBeNull();
        expect(switchTo("text")).toBe(false);
        expect(editor.state.doc).toBe(doc);
        expect(doc.textContent).toBe(
          right ? `a ${struck}Title<theirs> b` : `a <theirs>${struck}Title b`,
        );
      }
    }
  });

  it("is over once a switch was refused, the paste as it was", () => {
    const cell = (value: string): NodeJSON => ({
      type: "tableCell",
      content: [p({}, text(value))],
    });
    const { editor, offer, paste, switchTo } = mount(
      TARGET(
        { type: "table", content: [{ type: "tableRow", content: ["one", "two"].map(cell) }] },
        p({}),
      ),
    );
    // From one cell into another, as text: only code selects so.
    editor.select(5, 11);
    paste(copied(SOURCE, 1, 6));
    expect(offer()).not.toBeNull();
    const { doc } = editor.state;
    expect(switchTo("text")).toBe(false);
    expect(editor.state.doc.eq(doc)).toBe(true);
    expect(offer()).toBeNull();
  });

  it("is over after any other change of one's own, Escape, and in a read-only document", () => {
    const after = (then: (target: ReturnType<typeof mount>) => void) => {
      const target = mount(TARGET(p({}, text("ab")), p({}, text("cd"))));
      target.paste(copied(SOURCE, 1, 6));
      expect(target.offer()).not.toBeNull();
      then(target);
      const { doc } = target.editor.state;
      const shown = target.offer() !== null;
      expect(target.switchTo("text")).toBe(shown);
      if (!shown) expect(target.editor.state.doc).toBe(doc);
      return shown;
    };
    expect(after(({ editor }) => editor.select(10))).toBe(true);
    // Typed right after it: the same undo step, and not to be taken away with it.
    expect(after(({ editor }) => editor.commands.insertText("x"))).toBe(false);
    expect(after(({ editor }) => editor.run(setAlign("center")))).toBe(false);
    expect(after(({ editor }) => editor.run(undo))).toBe(false);
    expect(after(({ dismiss }) => dismiss())).toBe(false);
    expect(after(({ view }) => view.setOptions({ editable: false }))).toBe(false);
  });

  it("is not offered for what has one look: plain text, a link", () => {
    const { paste, offer } = mount(TARGET(p({})));
    paste({ "text/plain": "a\nb" });
    expect(offer()).toBeNull();
    paste({
      "text/plain": "https://example.com/",
      "text/html": "<a href='https://example.com/'>x</a>",
    });
    expect(offer()).toBeNull();
    paste({ "text/html": "<p>only</p>" });
    expect(offer()?.modes).toEqual(["source", "styles", "merge"]);
  });

  it("while tracking is an insertion whichever way, and leaves no deletion of its own", () => {
    const { editor, paste, switchTo, blocks } = mount(
      TARGET(p({}, text("ab"))),
      {},
      { trackChanges: true, author: "Ana" },
    );
    editor.select(2);
    paste(copied(SOURCE, 1, 6));
    expect(switchTo("text")).toBe(true);
    const kinds = blocks()[0]?.content?.map((n) => [n.text, n.marks?.map((m) => m.type) ?? []]);
    expect(kinds).toEqual([
      ["a", []],
      ["Title", ["insertion"]],
      ["b", []],
    ]);
  });

  it("asks once for its images, and gives them to each way", async () => {
    const webImage = vi.fn(async (url: string) => url);
    const { editor, paste, switchTo, offer } = mount(TARGET(p({})), { webImage });
    paste({
      "text/html": '<p>a <img src="https://example.com/a.png" width=10 height=10></p>',
      "text/plain": "a ",
    });
    const pictures = () => {
      const { content, resources } = editor.getDocument();
      const found = content.content?.flatMap((b) => b.content ?? []);
      return found
        ?.filter((n) => n.type === "picture")
        .map((n) => resources?.[String(n.attrs?.resource)]?.url);
    };
    const settled = () => new Promise((resolve) => setTimeout(resolve, 80));
    await settled();
    const shown = pictures();
    expect(shown).toHaveLength(1);
    expect(offer()).not.toBeNull();
    switchTo("source");
    await settled();
    expect(pictures()).toEqual(shown);
    switchTo("text");
    await settled();
    expect(pictures()).toEqual([]);
    editor.run(undo);
    editor.run(redo);
    switchTo("merge");
    expect(webImage).toHaveBeenCalledTimes(1);
  });
});

describe("names and Repeat in the view (52.2, 52.3)", () => {
  const key = (host: HTMLElement, init: KeyboardEventInit) =>
    host.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init }));

  it("names what the pointer and the clipboard do; a key's command is made again, a paste not", () => {
    const { editor, view, paste } = mount(
      TARGET(p({}, text("one two"))),
      {},
      {
        plugins: [wordKeymap()],
      },
    );
    editor.select(1, 4);
    key(view.host, { key: "b", ctrlKey: true });
    editor.select(5, 8);
    key(view.host, { key: "F4" });
    const names = () => undoSteps(editor.state).map(({ name }) => name);
    expect(names()).toEqual(["Bold", "Bold"]);
    paste(copied(SOURCE, 1, 6));
    const { doc } = editor.state;
    key(view.host, { key: "F4" });
    expect(editor.state.doc).toBe(doc);
    expect(names()[0]).toBe("Paste");
  });

  it("repeats nothing in a read-only document", () => {
    const { editor, view } = mount(
      TARGET(p({}, text("one two"))),
      {},
      {
        plugins: [wordKeymap()],
      },
    );
    editor.select(1, 4);
    editor.run(named("Font size", setFontSize(20)));
    editor.select(5, 8);
    view.setOptions({ editable: false });
    const { doc } = editor.state;
    key(view.host, { key: "F4" });
    expect(editor.state.doc).toBe(doc);
    expect(undoSteps(editor.state)).toHaveLength(1);
  });
});

describe("two people (52.4)", () => {
  /** Two editors that send each other their changes through one list of them. */
  function session(document: FoliDocument) {
    const mine = mount(document, {}, { plugins: [collab({ version: 0, clientID: 1 })] });
    const theirs = createEditor({
      document,
      plugins: [collab({ version: 0, clientID: 2 })],
    });
    const log: { step: unknown; clientID: number }[] = [];
    const seen = new Map<Editor, number>([
      [mine.editor, 0],
      [theirs, 0],
    ]);
    const pull = (editor: Editor) => {
      const news = log.slice(seen.get(editor));
      seen.set(editor, log.length);
      if (!news.length) return;
      const steps = news.map(({ step }) => Step.fromJSON(editor.state.schema, step as never));
      editor.dispatch(
        receiveTransaction(
          editor.state,
          steps,
          news.map(({ clientID }) => clientID),
        ),
      );
    };
    const push = (editor: Editor) => {
      pull(editor);
      const sendable = sendableSteps(editor.state);
      for (const step of sendable?.steps ?? [])
        log.push({ step: step.toJSON(), clientID: sendable?.clientID as number });
    };
    const settle = () => {
      for (const editor of [mine.editor, theirs, mine.editor, theirs]) push(editor);
      for (const editor of [mine.editor, theirs]) pull(editor);
      expect(mine.editor.getDocument()).toEqual(theirs.getDocument());
    };
    return { mine, theirs, settle, log };
  }

  it("switches a paste the other typed beside, sent or not, and both have the same", () => {
    const { mine, theirs, settle, log } = session(TARGET(p({}, text("ab"))));
    mine.editor.select(2);
    mine.paste(copied(SOURCE), "source");
    theirs.select(3);
    theirs.commands.insertText("THEIRS");
    // Mine is not sent yet: theirs comes first.
    settle();
    expect(mine.offer()).not.toBeNull();
    mine.switchTo("text");
    settle();
    expect(mine.lines()).toEqual(["aTitle", "plain boldbTHEIRS"]);
    // Names and looks are nobody else's.
    expect(JSON.stringify(log)).not.toMatch(/"Paste"|changeName/);
    mine.editor.run(undo);
    settle();
    expect(theirs.state.doc.textContent).toBe("abTHEIRS");
  });

  it("is over when the other wrote in it, whose text stays", () => {
    const { mine, theirs, settle } = session(TARGET(p({}, text("ab"))));
    mine.editor.select(2);
    mine.paste(copied(SOURCE, 1, 6));
    settle();
    theirs.select(4);
    theirs.commands.insertText("X");
    settle();
    expect(mine.offer()).toBeNull();
    expect(mine.switchTo("text")).toBe(false);
    settle();
    expect(theirs.state.doc.textContent).toBe("aTiXtleb");
  });

  it("in a header goes on while the other writes elsewhere, and is over once they write there", () => {
    const { mine, theirs, settle } = session(TARGET(p({}, text("ab"))));
    mine.editor.storyView?.edit("header");
    settle();
    const view = mine.editor.storyView;
    const id = view?.open?.id ?? "";
    view?.paste?.({ getData: (type: string) => html[type] ?? "", files: [] } as never);
    theirs.select(3);
    theirs.commands.insertText("THEIRS");
    settle();
    expect(view?.pasteOffer?.mode).toBe("styles");
    expect(view?.switchPaste?.("text")).toBe(true);
    settle();
    const header = theirs.story(id) as Editor;
    expect(header.state.doc.textContent).toBe("Red bold");
    header.select(1);
    header.commands.insertText("X");
    settle();
    expect(view?.pasteOffer).toBeNull();
    expect(view?.switchPaste?.("source")).toBe(false);
    settle();
    expect(theirs.story(id)?.state.doc.textContent).toBe("XRed bold");
    expect(theirs.state.doc.textContent).toBe("abTHEIRS");
  });

  /** `document` with `change` made in it, for what a paste brings. */
  const changed = (document: FoliDocument, from: number, to: number, change: Command) => {
    const editor = createEditor({ document, author: "Source" });
    editor.select(from, to);
    expect(editor.run(change)).toBe(true);
    return editor.getDocument();
  };

  it("is over when the other writes in a note or a text box that came with it", () => {
    for (const insert of [insertNote("footnote"), insertTextBox()]) {
      const { mine, theirs, settle } = session(TARGET(p({}, text("ab"))));
      mine.editor.select(2);
      mine.paste(copied(changed(TARGET(p({}, text("hello"))), 3, 3, insert)));
      settle();
      const [id] = Object.keys(theirs.getDocument().stories ?? {});
      const story = theirs.story(id as string) as Editor;
      story.select(story.state.doc.content.size - 1);
      story.commands.insertText("THEIRS");
      settle();
      expect(mine.offer()).toBeNull();
      const before = mine.editor.getDocument();
      expect(mine.switchTo("source")).toBe(false);
      expect(mine.editor.getDocument()).toEqual(before);
      expect(JSON.stringify(before.stories)).toContain("THEIRS");
      expect(undoSteps(mine.editor.state)).toHaveLength(1);
    }
  });

  it("is over when the other changes a comment, or a style, that came with it", () => {
    const comment = changed(TARGET(p({}, text("hello"))), 1, 4, addComment("note this"));
    const first = (editor: Editor) => editor.getDocument().comments[0]?.id as number;
    const styled = documentOf(
      [
        { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
        { id: "Offer", type: "paragraph", name: "Offer", run: [size(36)] },
      ],
      p({ style: "Offer" }, text("Offer")),
      p({}, text("x")),
    );
    const offerStyle = (editor: Editor) =>
      editor.getDocument().styles.find(({ name }) => name === "Offer")?.id as string;
    const cases: [FoliDocument, (editor: Editor) => Command][] = [
      [comment, (editor) => editComment(first(editor), "THEIRS")],
      [comment, (editor) => resolveComment(first(editor), true)],
      [comment, (editor) => replyToComment(first(editor), "THEIRS")],
      [styled, (editor) => changeStyle(offerStyle(editor), { run: [size(50)] })],
    ];
    for (const [source, change] of cases) {
      const { mine, theirs, settle } = session(TARGET(p({}, text("ab"))));
      mine.editor.select(2);
      mine.paste(copied(source));
      settle();
      expect(mine.offer()).not.toBeNull();
      expect(theirs.run(change(theirs))).toBe(true);
      settle();
      expect(mine.offer()).toBeNull();
      expect(mine.switchTo("source")).toBe(false);
      settle();
    }
  });

  it("is over after a change of one's own that leaves the text as it is", () => {
    const { mine } = session(TARGET(p({}, text("ab"))));
    mine.editor.select(2);
    mine.paste(copied(changed(TARGET(p({}, text("hello"))), 1, 4, addComment("note this"))));
    const [comment] = mine.editor.getDocument().comments;
    expect(mine.editor.run(resolveComment(comment?.id as number, true))).toBe(true);
    expect(mine.offer()).toBeNull();
  });

  it("goes on for one that replaced text while the other writes elsewhere, sent or not", () => {
    const { mine, theirs, settle } = session(TARGET(p({}, text("a old b")), p({}, text("cd"))));
    mine.editor.select(3, 6);
    mine.paste(copied(SOURCE, 1, 6));
    for (const mode of ["text", "source"] as const) {
      theirs.select(1);
      theirs.commands.insertText("1");
      theirs.select(theirs.state.doc.content.size - 1);
      theirs.commands.insertText("2");
      settle();
      expect(mine.switchTo(mode)).toBe(true);
    }
    settle();
    expect(theirs.state.doc.textContent).toBe("11a Title bcd22");
    mine.editor.run(undo);
    settle();
    expect(theirs.state.doc.textContent).toBe("11a old bcd22");
  });

  /** Digits are the other's, a to n were there, P to S are pasted. */
  const cell = (value: string): NodeJSON => ({
    type: "tableCell",
    content: [p({}, ...(value ? [text(value)] : []))],
  });
  const row = (...cells: string[]): NodeJSON => ({
    type: "table",
    attrs: { grid: cells.map(() => 2000) },
    content: [{ type: "tableRow", content: cells.map(cell) }],
  });
  const MIXED: FoliDocument = {
    ...TARGET(
      p({}, text("abcd")),
      p({}),
      row("ef", ""),
      p({ controls: ["1"] }, text("gh")),
      p({ justification: "center" }, text("ij")),
      p({}, text("klmn")),
    ),
    controls: { "1": { kind: "richText" } },
  };
  const PASTES: Record<string, string>[] = [
    copied(documentOf(heading([size(40)]), p({}, text("PQRS")))),
    copied(
      documentOf(
        heading([size(40)], { justification: "center" }),
        p({ style: "Heading1" }, text("PQ")),
        p({}, text("R"), text("S", { type: "bold" })),
      ),
    ),
    copied(documentOf([], p({}, text("PQ")), row("R", "S"), p({}))),
    {
      "text/html": "<h1>PQ</h1><ul><li>R</li></ul><p style='color:red'>S</p>",
      "text/plain": "PQRS",
    },
  ];

  it.each([
    ["the body", false, false],
    ["the body, tracked", true, false],
    ["a text box", false, true],
    ["a text box, tracked", true, true],
  ])(
    "at random in %s: never the other's text away, nor replaced text back",
    (_where, tracked, box) => {
      const SEEDS = 60;
      const modes = ["source", "styles", "merge", "text"] as const;
      let switched = 0;
      for (let seed = 1; seed <= SEEDS; seed++) {
        let state = seed * 7919 + 1;
        const next = (n: number) => {
          state = (state * 48271) % 2147483647;
          return state % Math.max(1, n);
        };
        const { mine, theirs, settle } = session(MIXED);
        let id = "";
        if (box) {
          mine.editor.select(2);
          mine.editor.run(insertTextBox());
          settle();
          id = Object.keys(mine.editor.getDocument().stories ?? {})[0] as string;
          expect(mine.editor.storyView?.editTextBox?.(id)).toBe(true);
          mine.editor.story(id)?.commands.insertText("abcdefgh");
        }
        if (tracked) mine.editor.run(setTrackChanges(true));
        settle();
        const at = (editor: Editor) => (box ? (editor.story(id) as Editor) : editor);
        const counted = () => {
          const all = at(mine.editor).state.doc.textContent;
          return [/\d/g, /[a-n]/g, /[P-S]/g].map((of) => (all.match(of) ?? []).sort().join(""));
        };
        const did: unknown[] = [seed];
        for (let round = 0; round < 2; round++) {
          const editor = at(mine.editor);
          const { size } = editor.state.doc.content;
          const from = next(size);
          editor.select(from, next(3) ? next(size) : from);
          const mode = modes[next(4)] as PasteMode;
          did.push(["paste", editor.state.selection.toJSON(), mode]);
          mine.paste(PASTES[next(PASTES.length)] as Record<string, string>, mode);
          for (let i = 0; i < 3 && mine.offer(); i++) {
            const other = at(theirs);
            // Often right where it was pasted.
            const near = next(2) ? (mine.offer()?.pos ?? 0) - next(6) : next(99);
            other.select(Math.max(0, Math.min(near, other.state.doc.content.size)));
            did.push(["theirs", other.state.selection.toJSON()]);
            if (next(6)) other.commands.insertText(String(1 + next(9)));
            else other.run(splitBlock);
            if (next(3)) settle();
            if (!mine.offer()) break;
            const before = counted();
            const steps = undoSteps(mine.editor.state).length;
            const to = modes[next(4)] as PasteMode;
            did.push(["switch", to]);
            if (mine.switchTo(to)) switched++;
            expect(counted(), JSON.stringify(did)).toEqual(before);
            expect(undoSteps(mine.editor.state), JSON.stringify(did)).toHaveLength(steps);
            settle();
          }
        }
        for (const view of views.splice(0)) {
          view.destroy();
          view.host.remove();
        }
      }
      expect(switched).toBeGreaterThan(SEEDS / 3);
    },
    60_000,
  );

  /** Another document: a picture, and a style of its own on a paragraph and on words. */
  const PICTURED: FoliDocument = {
    ...documentOf(
      [
        { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
        { id: "Offer", type: "paragraph", name: "Offer", basedOn: "Normal", run: [size(36)] },
        { id: "Term", type: "character", name: "Term", run: [{ type: "italic" }] },
      ],
      p({ style: "Offer" }, text("Offer")),
      p({}, text("see "), text("term", { type: "characterStyle", attrs: { id: "Term" } }), {
        type: "picture",
        attrs: { resource: "r1", width: 9525, height: 9525, alt: "A dot" },
      }),
    ),
    resources: { r1: { contentType: "image/png", data: "data:image/png;base64,AAAA" } },
  };
  /** What a document names and does not have: images, styles. */
  const missing = (document: FoliDocument) => {
    const styles = new Set(document.styles.map((style) => style.id));
    const out: unknown[] = [];
    const visit = (node: NodeJSON) => {
      const { resource, style } = node.attrs ?? {};
      if (node.type === "picture" && !document.resources?.[String(resource)]) out.push(resource);
      if (typeof style === "string" && !styles.has(style)) out.push(style);
      for (const mark of node.marks ?? [])
        if (mark.type === "characterStyle" && !styles.has(String(mark.attrs?.id)))
          out.push(mark.attrs?.id);
      node.content?.forEach(visit);
    };
    visit(document.content);
    return out;
  };
  const drawn = (editor: Editor) =>
    JSON.stringify(editor.getDocument().content).split('"type":"picture"').length - 1;

  it.each(["source", "styles", "merge", "text"] as const)(
    "a picture and styles pasted as %s and switched to each other look stay whole for both",
    (first) => {
      for (const next of ["source", "styles", "merge", "text"] as const) {
        const { mine, theirs, settle } = session(TARGET(p({}, text("ab")), p({}, text("cd"))));
        const whole = () => {
          settle();
          expect(missing(mine.editor.getDocument())).toEqual([]);
        };
        mine.editor.select(2);
        mine.paste(copied(PICTURED), first);
        // At the same time the other writes, and takes its copy too.
        theirs.select(6);
        theirs.commands.insertText("THEIRS");
        whole();
        theirs.select(3);
        theirs.commands.insertText("+");
        expect(drawn(mine.editor)).toBe(first === "text" ? 0 : 1);
        mine.switchTo(next);
        whole();
        expect(drawn(theirs)).toBe(next === "text" ? 0 : 1);
        const after = mine.editor.getDocument().content;
        mine.editor.run(undo);
        whole();
        expect(theirs.state.doc.textContent.replace("+", "")).toBe("abcTHEIRSd");
        expect(drawn(theirs)).toBe(0);
        mine.editor.run(redo);
        whole();
        expect(mine.editor.getDocument().content).toEqual(after);
      }
    },
  );
});

describe("in a header (52.4)", () => {
  it("is switched there, one undo step, its caret drawn", () => {
    const { editor } = mount(TARGET(p({}, text("body"))));
    editor.storyView?.edit("header");
    const view = editor.storyView;
    view?.paste?.({ getData: (type: string) => html[type] ?? "", files: [] } as never);
    expect(view?.pasteOffer?.mode).toBe("styles");
    expect(JSON.stringify(editor.getDocument())).toContain("Red ");
    expect(view?.switchPaste?.("text")).toBe(true);
    expect(view?.pasteOffer?.mode).toBe("text");
    const saved = JSON.stringify(editor.getDocument());
    expect(saved).toContain("Red bold");
    editor.run(undo);
    expect(JSON.stringify(editor.getDocument())).not.toContain("Red");
  });
});
const html: Record<string, string> = {
  "text/html": '<p style="color:#c00000">Red <b>bold</b></p>',
  "text/plain": "Red bold",
};
