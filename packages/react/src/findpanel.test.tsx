// @vitest-environment jsdom
import {
  type CommentJSON,
  changeStyle,
  createDocument,
  createEditor,
  type Editor,
  type FoundMatches,
  type NodeJSON,
  type StoryView,
  undoDepth,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { FoliNavigation, type FoliNavigationProps, FoliToolbar, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

const red = { type: "color", attrs: { value: "FF0000" } };
const t = (text: string, ...marks: NodeJSON[]): NodeJSON => ({
  type: "text",
  text,
  ...(marks.length ? { marks } : {}),
});
const p = (...content: (NodeJSON | string)[]): NodeJSON => ({
  type: "paragraph",
  content: content.map((c) => (typeof c === "string" ? t(c) : c)),
});
const shape: NodeJSON = {
  type: "shape",
  attrs: { geometry: "rect", width: 914400, height: 914400 },
};

function setup(
  content: NodeJSON[],
  extra?: React.ReactNode | ((editor: Editor) => React.ReactNode),
  more: { comments?: CommentJSON[]; props?: Partial<FoliNavigationProps> } = {},
) {
  const editor = createEditor({
    document: {
      ...createDocument({ type: "doc", content }),
      stories: { h: { kind: "header", content: { type: "doc", content: [p("cat h")] } } },
      section: { headers: { default: "h" } },
      ...(more.comments ? { comments: more.comments } : {}),
    },
  });
  const shown: (FoundMatches | null)[] = [];
  editor.storyView = {
    open: null,
    edit: () => false,
    editNote: () => false,
    toReference: () => false,
    close: () => {},
    fieldLayout: { pages: 1, pageAt: () => ({ number: 1, sectionPages: 1 }) },
    updateFields: () => ({ updated: 0, unchanged: 0, rebuilt: 0, skipped: [] }),
    showMatches: (found) => shown.push(found),
    reveal: vi.fn((target) => {
      if (target.story === null) editor.select(target.from, target.to);
      return true;
    }),
    goToPage: () => true,
    focus: () => {},
  } satisfies StoryView;
  render(
    <>
      {typeof extra === "function" ? extra(editor) : extra}
      <FoliNavigation editor={editor} {...more.props} />
    </>,
  );
  return { editor, last: () => shown[shown.length - 1] };
}
const ask = (
  editor: Editor,
  request: Parameters<NonNullable<Editor["navigation"]>>[0],
  query?: string,
) =>
  act(() => {
    expect(editor.navigation?.(request, query)).toBe(true);
  });
const panel = () => screen.getByRole("dialog", { name: "Find and replace" });
const field = (name: string) => screen.getByLabelText(name) as HTMLInputElement;
const type = (name: string, value: string) => fireEvent.change(field(name), { target: { value } });
const press = (name: string, inside: HTMLElement = panel()) =>
  fireEvent.click(within(inside).getByRole("button", { name }));
const status = () => within(panel()).getByRole("status").textContent;
const part = (name: string) => screen.getByRole("group", { name });
const pick = (inside: HTMLElement, label: string, value: string) =>
  fireEvent.change(within(inside).getByLabelText(label), { target: { value } });
const written = (editor: Editor) =>
  (editor.getDocument().content.content ?? [])
    .map((b) => (b.content ?? []).map((n) => n.text ?? `<${n.type}>`).join(""))
    .join("¶");
const frame = () => act(() => new Promise((resolve) => setTimeout(resolve, 30)));

afterEach(cleanup);

describe("special characters and wildcards", () => {
  it("are read in what is typed: ^p^p becomes ^p, in one undo step", () => {
    const { editor } = setup([p("a"), p(), p("b"), p(), p(), p("c")]);
    ask(editor, "replace");
    type("Find what", "^p^p");
    expect(status()).toBe("1 of 2");
    type("Replace with", "^p");
    press("Replace all");
    expect(written(editor)).toBe("a¶b¶¶c");
    expect(status()).toBe("Replaced 2.");
    expect(undoDepth(editor.state)).toBe(1);
  });

  it("are put in where the caret is, from the list, by the keyboard's own controls", async () => {
    const { editor } = setup([p("a b")]);
    ask(editor, "replace");
    type("Find what", "ab");
    field("Find what").setSelectionRange(1, 1);
    press("More");
    const insert = within(part("Find what")).getByRole("button", { name: "Insert" });
    expect((insert as HTMLButtonElement).disabled).toBe(true);
    pick(part("Find what"), "Special characters", "^w");
    fireEvent.click(insert);
    expect(field("Find what").value).toBe("a^wb");
    expect(document.activeElement).toBe(field("Find what"));
    expect(status()).toBe("1 of 1");
    pick(part("Replace with"), "Special characters", "^&");
    press("Insert", part("Replace with"));
    expect(field("Replace with").value).toBe("^&");
    await frame();
    expect(field("Replace with").selectionStart).toBe(2);
    // With wildcards the list is the patterns'.
    fireEvent.click(field("Wildcards"));
    const codes = [...within(part("Find what")).getByLabelText("Special characters").children];
    expect(codes.map((o) => (o as HTMLOptionElement).value)).toContain("*");
    expect((field("Match case") as HTMLInputElement).disabled).toBe(true);
  });

  it("find by a pattern and put its parts elsewhere", () => {
    const { editor } = setup([p("Ann Lee, Bob Ray")]);
    ask(editor, "replace");
    press("More");
    fireEvent.click(field("Wildcards"));
    type("Find what", "(<*>) (<*>)");
    type("Replace with", "\\2 \\1");
    press("Replace all");
    expect(written(editor)).toBe("Lee Ann, Ray Bob");
  });

  it("say what is wrong with them, and replace nothing", () => {
    const { editor } = setup([p("a cat")]);
    ask(editor, "replace");
    type("Find what", "^y");
    expect(status()).toBe("There is no such special character.");
    expect(field("Find what").getAttribute("aria-invalid")).toBe("true");
    type("Find what", "cat");
    expect(field("Find what").getAttribute("aria-invalid")).toBeNull();
    type("Replace with", "^y");
    press("Replace all");
    expect(status()).toBe("There is no such special character.");
    press("Replace");
    press("Replace");
    expect(status()).toBe("There is no such special character.");
    expect(written(editor)).toBe("a cat");
  });

  it("say when a search stopped, and do not replace a part", () => {
    const { editor } = setup([p("a ".repeat(60_000)), p("a ".repeat(60_000))]);
    ask(editor, "replace");
    // Text alone is found wherever it is: only what takes work is counted.
    type("Find what", "a");
    expect(status()).toBe("1 of 120001");
    type("Find what", "^$");
    expect(status()).toBe("1 of 100000. The search stopped early: there may be more.");
    press("Replace all");
    expect(status()).toMatch(/^Nothing was replaced/);
    expect(undoDepth(editor.state)).toBe(0);
  });

  it("are not read in the text selected, which is itself", () => {
    const { editor } = setup([p("2^p (x)*"), p("2")]);
    act(() => editor.select(1, 9));
    ask(editor, "find");
    expect(field("Find what").value).toBe("2^^p (x)*");
    expect(status()).toBe("1 of 1");
    press("More");
    fireEvent.click(field("Wildcards"));
    ask(editor, "find");
    expect(field("Find what").value).toBe("2^^p \\(x\\)\\*");
    expect(status()).toBe("1 of 1");
  });
});

describe("formatting", () => {
  it("makes every red word bold and black in one step", async () => {
    const { editor, last } = setup([p("a ", t("red", red), " and ", t("other", red)), p("red")]);
    ask(editor, "replace");
    press("More");
    press("Font…", part("Find what"));
    // The panel gives way to the dialog, whose boxes are blank.
    expect(screen.queryByRole("dialog", { name: "Find and replace" })).toBeNull();
    const font = () => screen.getByRole("dialog", { name: "Font" });
    expect((within(font()).getByLabelText("Font style") as HTMLSelectElement).value).toBe("");
    fireEvent.change(within(font()).getByLabelText("Font color"), { target: { value: "#ff0000" } });
    press("Close", font());
    await frame();
    expect(document.activeElement?.textContent).toBe("Font…");
    expect(panel().textContent).toContain("Font color: Red");
    expect(field("Find what").getAttribute("aria-describedby")).toBeTruthy();
    // No text: every stretch that looks so.
    expect(status()).toBe("1 of 2");
    expect(last()?.format).toEqual({ run: [red] });

    press("Font…", part("Replace with"));
    fireEvent.change(within(font()).getByLabelText("Font style"), { target: { value: "bold" } });
    fireEvent.change(within(font()).getByLabelText("Font color"), { target: { value: "#000000" } });
    press("Close", font());
    expect(panel().textContent).toMatch(/Bold, Not: Italic, Font color: /);
    press("Replace all");
    expect(status()).toBe("Replaced 2.");
    expect(undoDepth(editor.state)).toBe(1);
    const marks = editor
      .getDocument()
      .content.content?.[0]?.content?.map((n) =>
        (n.marks ?? []).map((m) => `${m.type} ${m.attrs?.value ?? true}`),
      );
    expect(marks?.[1]).toEqual(expect.arrayContaining(["bold true", "color 000000"]));
    expect(marks?.[0]).toEqual([]);
    expect(written(editor)).toBe("a red and other¶red");
  });

  it("keeps what was named when the dialog changes nothing, and takes all of it off", () => {
    const { editor } = setup([p(t("a", red), "b")]);
    ask(editor, "find");
    press("More");
    pick(part("Find what"), "Highlight", "any");
    expect(status()).toBe("No results");
    press("Paragraph…", part("Find what"));
    press("Close", screen.getByRole("dialog", { name: "Paragraph" }));
    expect(panel().querySelector(".foli-find-summary")?.textContent).toBe("Highlighted");
    press("No formatting");
    expect(status()).toBe("");
    pick(part("Find what"), "Style", "Normal");
    expect(status()).toBe("1 of 2");
  });

  it("is read from the selection: Select ▸ Find text with similar formatting", () => {
    const { editor } = setup([p("a ", t("red", red)), p(t("two", red))], (editor) => (
      <FoliToolbar editor={editor} tabs={wordRibbonTabs} />
    ));
    act(() => editor.select(4, 5));
    fireEvent.click(screen.getByRole("button", { name: "Select" }));
    fireEvent.click(screen.getByRole("menuitem", { name: "Find text with similar formatting" }));
    expect(panel().textContent).toContain("Similar formatting: Normal, ");
    expect(status()).toMatch(/of 2$/);
  });

  it("looks again when a style changes what the text looks like", async () => {
    const { editor } = setup([p("a"), p("b")]);
    ask(editor, "find");
    press("More");
    press("Font…", part("Find what"));
    const font = screen.getByRole("dialog", { name: "Font" });
    fireEvent.change(within(font).getByLabelText("Font style"), { target: { value: "bold" } });
    press("Close", font);
    expect(status()).toBe("No results");
    act(() => {
      editor.run(changeStyle("Normal", { run: [{ type: "bold" }] }));
    });
    await act(() => new Promise((resolve) => setTimeout(resolve, 400)));
    expect(status()).toBe("3 found");
  });

  it("finds objects: Select ▸ Find objects", () => {
    const { editor, last } = setup([p("a ", shape, " b"), p(shape)], (editor) => (
      <FoliToolbar editor={editor} tabs={wordRibbonTabs} />
    ));
    fireEvent.click(screen.getByRole("button", { name: "Select" }));
    fireEvent.click(screen.getByRole("menuitem", { name: "Find objects" }));
    expect(field("Find what").value).toBe("^g");
    expect(status()).toBe("1 of 2");
    expect(last()?.matches.map((m) => m.from)).toEqual([3, 8]);
    expect(editor.state.selection.empty).toBe(true);
  });
});

describe("where to look", () => {
  it("is a place of the document", () => {
    const { editor } = setup([p("cat cat")]);
    ask(editor, "find");
    type("Find what", "cat");
    expect(status()).toBe("1 of 3");
    press("More");
    pick(panel(), "Look in", "body");
    expect(status()).toBe("1 of 2");
    // Said with the options put away too.
    press("More");
    expect(panel().textContent).toContain("Main text");
  });

  it("is the text selected then, wherever it has moved, until the panel closes", async () => {
    const { editor, last } = setup([p("cat cat"), p("cat")]);
    act(() => editor.select(1, 8));
    ask(editor, "replace");
    type("Find what", "cat");
    press("More");
    act(() => editor.select(5));
    pick(panel(), "Look in", "selection");
    expect(status()).toBe("Select the text to look in first.");
    act(() => editor.select(5, 8));
    pick(panel(), "Look in", "selection");
    expect(status()).toBe("1 of 1");
    // Typed before it, by anyone: the same text is looked in.
    act(() => {
      editor.dispatch(editor.state.tr.insertText("the cat ", 1));
    });
    await act(() => new Promise((resolve) => setTimeout(resolve, 400)));
    expect(last()?.matches.map((m) => m.from)).toEqual([13]);
    type("Replace with", "dog");
    press("Replace all");
    expect(written(editor)).toBe("the cat cat dog¶cat");
    fireEvent.keyDown(panel(), { key: "Escape" });
    act(() => editor.select(1));
    ask(editor, "find");
    expect(status()).toMatch(/of 4$/);
  });

  it("follows what others change: Replace acts on what is there now", () => {
    const { editor } = setup([p("a"), p(), p("b")]);
    ask(editor, "replace");
    type("Find what", "^p^p");
    press("Next");
    act(() => {
      editor.dispatch(editor.state.tr.insertText("x", 4));
    });
    press("Replace");
    expect(written(editor)).toBe("a¶x¶b");
  });
});

it("speaks another language", () => {
  const editor = createEditor({ document: createDocument({ type: "doc", content: [p("a")] }) });
  render(<FoliNavigation editor={editor} messages={es.messages} />);
  ask(editor, "find");
  fireEvent.click(screen.getByRole("button", { name: "Más" }));
  fireEvent.click(screen.getByRole("button", { name: "Fuente…" }));
  expect(screen.getByRole("dialog", { name: "Fuente" })).toBeTruthy();
});

describe("in comments", () => {
  const comment = (...content: NodeJSON[]): CommentJSON => ({
    id: 1,
    author: "Ann",
    date: "2026-01-01T00:00:00Z",
    content: content as CommentJSON["content"],
  });
  const inComment = (editor: Editor) => editor.getDocument().comments?.[0]?.content?.[0]?.content;

  it("a formatting alone is given to the words, which stay", () => {
    const { editor } = setup([p("a cat")], undefined, {
      comments: [comment(p("the cat is here"))],
    });
    ask(editor, "replace");
    type("Find what", "cat");
    press("More");
    pick(part("Replace with"), "Highlight", "yellow");
    press("Replace in comments");
    expect(inComment(editor)).toEqual([
      t("the "),
      t("cat", { type: "highlight", attrs: { value: "yellow" } }),
      t(" is here"),
    ]);
    expect(status()).toBe("Replaced 1 in comments.");
  });

  it("a search that stopped early is told, and why nothing was replaced", () => {
    const { editor } = setup([p("a")], undefined, { comments: [comment(p("x ".repeat(60_000)))] });
    ask(editor, "replace");
    press("More");
    fireEvent.click(field("Wildcards"));
    type("Find what", "?");
    type("Replace with", "y");
    expect(status()).toContain("The search stopped early");
    press("Replace in comments");
    expect(status()).toContain("Nothing was replaced");
  });
});

describe("the panel beside the document", () => {
  it("F3 from the document goes on in the text selected, where it is by now", () => {
    const { editor } = setup([p("cat one"), p("cat two"), p("cat three")]);
    act(() => editor.select(10, 27));
    ask(editor, "find");
    type("Find what", "cat");
    press("More");
    pick(panel(), "Look in", "selection");
    expect(status()).toBe("1 of 2");
    act(() => {
      editor.dispatch(editor.state.tr.insertText("so, ", 1));
      editor.select(1);
    });
    const at = () => editor.state.selection.from;
    ask(editor, "next");
    expect(at()).toBe(14);
    ask(editor, "next");
    expect(at()).toBe(23);
    ask(editor, "previous");
    expect(at()).toBe(14);
  });

  it("the selection to look in can be taken again", () => {
    const { editor } = setup([p("cat one"), p("cat two"), p("cat three")]);
    act(() => editor.select(1, 8));
    ask(editor, "find");
    type("Find what", "cat");
    press("More");
    pick(panel(), "Look in", "selection");
    expect(status()).toBe("1 of 1");
    act(() => editor.select(1, 17));
    press("Use the text selected now");
    expect(status()).toContain("of 2");
  });

  it("a selection looked in before the panel closed is forgotten: a new document keeps the place", () => {
    const { editor } = setup([p("cat one"), p("cat two")]);
    act(() => editor.select(1, 8));
    ask(editor, "find", "cat");
    press("More");
    pick(panel(), "Look in", "selection");
    press("Close", panel());
    ask(editor, "find");
    if (!screen.queryByLabelText("Look in")) press("More");
    pick(panel(), "Look in", "body");
    act(() => editor.setDocument(editor.getDocument()));
    expect((screen.getByLabelText("Look in") as HTMLSelectElement).value).toBe("body");
  });

  it("a press elsewhere puts the dialog away and keeps the focus it took", async () => {
    const { editor } = setup([p("a")], <button type="button">outside</button>);
    ask(editor, "find");
    press("More");
    press("Font…", part("Find what"));
    const outside = screen.getByText("outside");
    fireEvent.pointerDown(outside);
    outside.focus();
    await frame();
    expect(screen.queryByRole("dialog", { name: "Font" })).toBeNull();
    expect(document.activeElement).toBe(outside);
    press("Font…", part("Find what"));
    press("Close", screen.getByRole("dialog", { name: "Font" }));
    await frame();
    expect(document.activeElement?.textContent).toBe("Font…");
  });

  it("another search starts without the similar formatting, not without one's own", () => {
    const { editor } = setup([p("a cat ", t("red", red)), p("a dog")]);
    act(() => editor.select(8, 10));
    ask(editor, "similar");
    expect(status()).toBe("1 of 1");
    act(() => editor.select(3, 6));
    ask(editor, "find");
    expect(field("Find what").value).toBe("cat");
    expect(status()).toContain("of 2");
    ask(editor, "similar");
    ask(editor, "find", "dog");
    expect(status()).toBe("1 of 1");
    press("More");
    pick(part("Find what"), "Highlight", "yellow");
    act(() => editor.select(3, 6));
    ask(editor, "find");
    expect(status()).toBe("No results");
  });

  it("the Paragraph dialog has the app's unit, and every highlight a name", () => {
    const { editor } = setup([p("a")], undefined, {
      props: { units: "cm", messages: es.messages },
    });
    ask(editor, "find");
    const dialog = screen.getByRole("dialog", { name: "Buscar y reemplazar" });
    press("Más", dialog);
    const lists = within(dialog).getAllByRole("combobox");
    const names = [...(lists.at(-1) as HTMLSelectElement).options].map((o) => o.text);
    expect(names).toContain("Blanco");
    expect(names).not.toContain("white");
    const left = () =>
      within(screen.getByRole("dialog", { name: "Párrafo" })).getByRole("textbox", {
        name: "Izquierda",
      }) as HTMLInputElement;
    press("Párrafo…", dialog);
    fireEvent.change(left(), { target: { value: "2" } });
    press("Cerrar", screen.getByRole("dialog", { name: "Párrafo" }));
    press("Párrafo…", dialog);
    expect(left().value).toBe("2 cm");
  });
});
