/**
 * The benchmark page (`/bench.html`, dev server only): mounts the editor on demand and times it
 * from inside the page. Driven by `apps/playground/bench/`; see docs/benchmarks.md.
 */
import { createAuthority } from "@folijs/collab";
import {
  applyStyleSet,
  type Command,
  changeStyle,
  closeHistory,
  collab,
  countWords,
  createEditor,
  type Editor,
  type FoliDocument,
  getVersion,
  insertText,
  named,
  type PasteMode,
  parseDocument,
  receiveTransaction,
  STYLE_SETS,
  Step,
  sendableSteps,
  setListLook,
  setTheme,
  THEMES,
} from "@folijs/core";
import { type FoliChange, FoliEditor, type FoliEditorHandle, wordRibbonTabs } from "@folijs/react";
import { flushSync } from "react-dom";
import { createRoot, type Root } from "react-dom/client";
import "@folijs/react/styles.css";

/** Resolves after the next frame has been painted (a task queued from its rAF callback). */
function painted(): Promise<number> {
  return new Promise((resolve) =>
    requestAnimationFrame((frame) => setTimeout(() => resolve(frame))),
  );
}

const pages = () => document.querySelectorAll(".foli-page").length;
const container = document.getElementById("root") as HTMLElement;
let root: Root | null = null;

/**
 * One key: time from the start of its keydown dispatch in the page to the end of the editor's
 * handlers, and from the event's creation (`timeStamp`: input delivery included) to the next
 * paint. `seq` counts keydowns, so the caller can check it is reading the key it pressed.
 */
interface KeySample {
  seq: number;
  handlerMs: number;
  paintMs: number;
}
let key: Promise<KeySample> | null = null;
let keys = 0;
let handled = 0;
// Bubble listeners on the window run after the editor's own (on its host).
for (const type of ["keydown", "beforeinput", "input"]) {
  addEventListener(type, () => {
    handled = performance.now();
  });
}
addEventListener(
  "keydown",
  (event) => {
    const seq = ++keys;
    const created = event.timeStamp;
    const start = performance.now();
    key = painted().then(() => ({
      seq,
      handlerMs: handled - start,
      paintMs: performance.now() - created,
    }));
  },
  { capture: true },
);

// Every change reads the document back, as an app that saves on each change does (the
// playground saves after a pause instead): the whole document is serialized per keystroke.
const readBack = (change: FoliChange) => change.document;

/**
 * The font swap: the document's runs carry their fonts inline (and the test font is forced over
 * them), so the other font is a rule that overrides both.
 */
const swap = document.createElement("style");
swap.textContent =
  "html body .foli-canvas .foli-page :is(p, h1, h2, h3, h4, h5, h6, span) " +
  "{ font-family: sans-serif !important; }";

/**
 * Others editing the document at once (22.12): `count` headless editors, each typing a character
 * into a paragraph of the document's second half every 50 ms, through an in-page authority; the
 * mounted editor sends its own steps and receives theirs, as over a network with no delay.
 */
let others: ReturnType<typeof setInterval>[] = [];
let measured: Editor | null = null;
function collaborate(document: FoliDocument, own: Editor, count: number): void {
  for (const timer of others) clearInterval(timer);
  others = [];
  const authority = createAuthority({ document });
  const editors = [own];
  const flush = () => {
    for (const editor of editors) {
      const sendable = sendableSteps(editor.state);
      if (!sendable) continue;
      const result = authority.receive({
        version: sendable.version,
        clientID: sendable.clientID,
        steps: sendable.steps.map((s) => s.toJSON()),
      });
      if (!result.ok) continue;
      for (const each of editors) {
        if (getVersion(each.state) !== result.broadcast.version) continue;
        const steps = result.broadcast.steps.map((json) => Step.fromJSON(each.state.schema, json));
        each.dispatch(receiveTransaction(each.state, steps, result.broadcast.clientIDs));
      }
    }
  };
  for (let i = 0; i < count; i++) {
    const editor = createEditor({ document, plugins: [collab({ clientID: i + 2 })] });
    editors.push(editor);
    let at = 0;
    others.push(
      setInterval(() => {
        // A paragraph far from the first page: what they type moves no line of the user's.
        const size = editor.state.doc.content.size;
        const pos = Math.floor(size * (0.6 + 0.1 * i)) + (at++ % 5);
        try {
          editor.select(pos);
          editor.commands.insertText("x");
        } catch {
          // Not a text position: the next tick tries another.
        }
        flush();
      }, 50),
    );
  }
  own.subscribe(() => queueMicrotask(flush));
}

const bench = {
  /**
   * Mounts a stored document: time until it is laid out (synchronous), and until painted. With
   * `remote`, that many others edit it at once (`collaborate`); `whole`, with Word's ribbon and
   * the status bar, which read the document after every change (48.5); `"titled"`, with the title
   * bar and its search for a command too (52.1).
   */
  async mount(
    json: unknown,
    remote = 0,
    whole: boolean | "titled" = false,
  ): Promise<{ layoutMs: number; paintMs: number; pages: number }> {
    const document = parseDocument(json);
    root?.unmount();
    for (const timer of others) clearInterval(timer);
    others = [];
    root = createRoot(container);
    const start = performance.now();
    let handle: FoliEditorHandle | null = null;
    flushSync(() =>
      root?.render(
        <FoliEditor
          ref={(value) => {
            handle = value;
          }}
          initialContent={document}
          onChange={readBack}
          {...(whole ? { toolbar: wordRibbonTabs, statusBar: true } : {})}
          {...(whole === "titled" ? { titleBar: true } : {})}
          {...(remote ? { plugins: [collab({ clientID: 1 })] } : {})}
        />,
      ),
    );
    const mounted = handle as FoliEditorHandle | null;
    const layoutMs = performance.now() - start;
    // After the layout's time: setting the others up is not the document's layout.
    if (remote && mounted) collaborate(document, mounted.editor, remote);
    measured = mounted?.editor ?? null;
    await painted();
    return { layoutMs, paintMs: performance.now() - start, pages: pages() };
  },
  /**
   * What counting the words costs a key, in ms: the status bar's count of the document and of a
   * selection of all of it, after each of `keys` characters typed at the caret.
   */
  wordCount(keys = 200): { ms: number; words: number } {
    let state = (measured as Editor).state;
    let ms = 0;
    let words = 0;
    for (let i = 0; i < keys; i++) {
      state = state.apply(state.tr.insertText("x", state.selection.from, state.selection.from));
      const all = { from: 0, to: state.doc.content.size };
      const start = performance.now();
      words = countWords(state).words;
      countWords(state, all);
      ms += performance.now() - start;
    }
    return { ms: ms / keys, words };
  },
  /** The authority's version the mounted editor has: how many steps reached it. */
  version(): number {
    return measured ? getVersion(measured.state) : -1;
  },
  /** The timing of the last key pressed, once its frame is painted. */
  lastKey(): Promise<KeySample> {
    if (!key) throw new Error("No key pressed yet");
    return key;
  },
  /**
   * A full re-flow as when a web font with other metrics finishes loading: the text's font
   * switches (between the test font and the default sans-serif) and `loadingdone` fires. The
   * browser lays all the text out again and the view measures every block and flows the whole
   * document. Time from the start of the frame that re-flows until painted, and the font the
   * first paragraph's text then shows (the swap took).
   */
  async reflow(): Promise<{ ms: number; pages: number; font: string }> {
    if (swap.isConnected) swap.remove();
    else document.head.append(swap);
    document.fonts.dispatchEvent(new Event("loadingdone"));
    const frame = await painted();
    const span = document.querySelector(".foli-page p span");
    const font = span ? getComputedStyle(span).fontFamily : "";
    return { ms: performance.now() - frame, pages: pages(), font };
  },

  /**
   * A style's text one half-point larger or smaller again (50.7): `Heading2`, which one block in
   * fourteen has, or `Normal`, which they all use. The time of the change with what it draws and
   * flows, and how many blocks were drawn again.
   */
  restyle(id: string, larger: boolean): { ms: number; drawn: number } {
    const editor = measured;
    if (!editor) throw new Error("no editor");
    const before = new Set(document.querySelectorAll(".foli-page p, .foli-page h2"));
    const start = performance.now();
    editor.run(
      changeStyle(id, { run: [{ type: "fontSize", attrs: { value: larger ? 27 : 26 } }] }),
    );
    // Read: the layout the browser owes is part of it.
    document.body.getBoundingClientRect();
    const ms = performance.now() - start;
    const now = [...document.querySelectorAll(".foli-page p, .foli-page h2")];
    return { ms, drawn: now.filter((e) => !before.has(e)).length };
  },
  /**
   * The level the caret's list item is in given another look (51.6), as `restyle`: one list of
   * the document's hundred.
   */
  relist(letters: boolean): { ms: number; drawn: number } {
    const editor = measured;
    if (!editor) throw new Error("no editor");
    const before = new Set(document.querySelectorAll(".foli-page p, .foli-page h2"));
    const start = performance.now();
    if (!editor.run(setListLook({ format: letters ? "upperRoman" : "decimal", text: "%1)" })))
      throw new Error("no list at the caret");
    document.body.getBoundingClientRect();
    const ms = performance.now() - start;
    const now = [...document.querySelectorAll(".foli-page p, .foli-page h2")];
    return { ms, drawn: now.filter((e) => !before.has(e)).length };
  },
  /**
   * The document's look changed (55): the `n`th theme's `colors`, or its `fonts`, or the `n`th
   * style set. `shown`: only under the pointer, then taken away again. The time with what the
   * browser owes of the layout.
   */
  look(what: "colors" | "fonts" | "set", n: number, shown: boolean): { ms: number; back: number } {
    const editor = measured;
    if (!editor) throw new Error("no editor");
    const theme = THEMES[n % THEMES.length] as (typeof THEMES)[number];
    const set = STYLE_SETS[n % STYLE_SETS.length] as (typeof STYLE_SETS)[number];
    const command: Command =
      what === "set" ? applyStyleSet(set.id) : setTheme({ [what]: theme[what] });
    const timed = (run: () => unknown) => {
      const start = performance.now();
      if (run() === false && !shown) throw new Error("no change");
      document.body.getBoundingClientRect();
      return performance.now() - start;
    };
    if (!shown) return { ms: timed(() => editor.run(command)), back: 0 };
    return {
      ms: timed(() => editor.storyView?.preview?.(command)),
      back: timed(() => editor.storyView?.preview?.(null)),
    };
  },
  /** Ten formatted paragraphs pasted at the caret (52.4), laid out: the time of the event. */
  paste(): number {
    const data = new DataTransfer();
    data.setData(
      "text/html",
      '<p style="font-family:Arial">A <b>pasted</b> paragraph of <i>some</i> words.</p>'.repeat(10),
    );
    data.setData("text/plain", "A pasted paragraph of some words.\n".repeat(10));
    const start = performance.now();
    document
      .querySelector('[role="textbox"]')
      ?.dispatchEvent(
        new ClipboardEvent("paste", { clipboardData: data, bubbles: true, cancelable: true }),
      );
    document.body.getBoundingClientRect();
    return performance.now() - start;
  },
  /** `count` undo steps at the caret (52.2): a character each. */
  steps(count: number): void {
    for (let i = 0; i < count; i++)
      measured?.run(
        named("Typing", (state, dispatch) =>
          insertText("x")(state, dispatch && ((tr) => dispatch(tr.setMeta(closeHistory, true)))),
        ),
      );
  },
  /** The last paste given another look (52.4), laid out. */
  switchPaste(mode: PasteMode): number {
    const start = performance.now();
    if (!measured?.storyView?.switchPaste?.(mode)) throw new Error("not switched");
    document.body.getBoundingClientRect();
    return performance.now() - start;
  },
  /** The search for a command (52.1) opened, and `query` typed at once: each with its list laid out. */
  async search(query: string): Promise<{ open: number; type: number; found: number }> {
    const box = document.querySelector<HTMLInputElement>(".foli-search-box");
    if (!box) throw new Error("no search");
    const start = performance.now();
    flushSync(() => box.focus());
    document.body.getBoundingClientRect();
    const open = performance.now() - start;
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value")?.set;
    const from = performance.now();
    set?.call(box, query);
    flushSync(() => box.dispatchEvent(new Event("input", { bubbles: true })));
    document.body.getBoundingClientRect();
    const type = performance.now() - from;
    const found = document.querySelectorAll(".foli-search-list [role=option]").length;
    flushSync(() => box.blur());
    return { open, type, found };
  },
  /** The ribbon's menu that `name` opens: the time of the press, with the menu laid out. */
  async menu(name: string): Promise<number> {
    const button = document.querySelector<HTMLElement>(`[aria-label="${name}"]`);
    if (!button) throw new Error(`no ${name}`);
    const start = performance.now();
    button.click();
    await Promise.resolve();
    if (!document.querySelector('[role="menu"]')?.getBoundingClientRect().height)
      throw new Error("no menu");
    const ms = performance.now() - start;
    button.click();
    return ms;
  },
};

declare global {
  interface Window {
    foliBench: typeof bench;
  }
}
window.foliBench = bench;
