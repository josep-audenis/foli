// @vitest-environment jsdom
import {
  createDocument,
  createEditor,
  type DocumentLook,
  documentTheme,
  type Editor,
  insertShape,
  insertTable,
  parseDocument,
  setTheme,
  styleSetAt,
  THEMES,
  undo,
  undoSteps,
  withDocumentLook,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { FoliToolbar, type FoliToolbarProps, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

/** Design ▸ Document Formatting (Phase 55), and what the color menus store of the theme. */

const harbor = THEMES[0] as (typeof THEMES)[number];
const clay = THEMES[2] as (typeof THEMES)[number];
const text = (words: string) => ({
  type: "paragraph",
  content: [{ type: "text", text: words }],
});
const documentOf = () =>
  createDocument({ type: "doc", content: [text("one two"), text("three")] } as never);

afterEach(() => {
  cleanup();
  vi.useRealTimers();
});

function open(props: Partial<FoliToolbarProps> = {}, tab = "Design") {
  const editor = createEditor({ document: documentOf() });
  const preview = vi.fn();
  (editor as { storyView: unknown }).storyView = { preview };
  const ui = (more: Partial<FoliToolbarProps> = {}) => (
    <FoliToolbar editor={editor} tabs={wordRibbonTabs} {...props} {...more} />
  );
  const { rerender } = render(ui());
  if (tab) fireEvent.click(screen.getByRole("tab", { name: tab }));
  return { editor, preview, rerender: (more: Partial<FoliToolbarProps>) => rerender(ui(more)) };
}
const press = (name: string) => fireEvent.click(screen.getByRole("button", { name }));
const entry = (name: RegExp | string) => screen.getByRole("menuitemcheckbox", { name });
const colors = (editor: Editor) => documentTheme(editor.state)?.colors;
const submit = (name: string) =>
  fireEvent.submit(screen.getByRole("dialog", { name }).querySelector("form") as HTMLFormElement);

describe("Themes, Colors and Fonts", () => {
  it("one choice sets the colors and the fonts, in one undo step", () => {
    const { editor } = open();
    press("Themes");
    expect(screen.getAllByRole("menuitemcheckbox")).toHaveLength(THEMES.length);
    fireEvent.click(entry(/^Harbor/));
    expect(documentTheme(editor.state)).toMatchObject({
      colors: harbor.colors,
      fonts: { major: { latin: "Georgia" }, minor: { latin: "Calibri" } },
    });
    expect(undoSteps(editor.state).map((s) => s.name)).toEqual(["Themes"]);
    // The one in use is checked, and choosing it again changes nothing.
    press("Themes");
    expect(entry(/^Harbor/).getAttribute("aria-checked")).toBe("true");
    const before = editor.state;
    fireEvent.click(entry(/^Harbor/));
    expect(editor.state).toBe(before);
    editor.run(undo);
    expect(editor.getDocument().theme).toBeUndefined();
  });

  it("Colors keeps the fonts, and Fonts the colors", () => {
    const { editor } = open();
    press("Themes");
    fireEvent.click(entry(/^Harbor/));
    press("Colors");
    fireEvent.click(entry(/^Clay/));
    expect(colors(editor)).toEqual(clay.colors);
    expect(documentTheme(editor.state)?.fonts.major.latin).toBe("Georgia");
    press("Fonts");
    expect(entry(/^Harbor/).getAttribute("aria-checked")).toBe("true");
    fireEvent.click(entry(/^Orchard/));
    expect(documentTheme(editor.state)?.fonts.major.latin).toBe("Cambria");
    expect(colors(editor)).toEqual(clay.colors);
    press("Themes");
    for (const item of screen.getAllByRole("menuitemcheckbox"))
      expect(item.getAttribute("aria-checked")).toBe("false");
  });

  it("the app's themes come first, by the names they have, as text", () => {
    const { editor } = open({ themes: [{ ...clay, id: "file", name: "Bold <b>x</b>" }] });
    press("Colors");
    const [first] = screen.getAllByRole("menuitemcheckbox");
    expect(first?.textContent?.trim()).toBe("Bold <b>x</b>");
    expect(first?.querySelector("b")).toBeNull();
    fireEvent.click(first as HTMLElement);
    expect(colors(editor)).toEqual(clay.colors);
  });

  it("are off where the text cannot change", () => {
    for (const mode of [{ disabled: true }, { commentOnly: true }]) {
      open({ ...mode, onSetAsDefault: () => {} });
      for (const name of [
        "Themes",
        "Style Set",
        "Colors",
        "Fonts",
        "Paragraph Spacing",
        "Set as Default",
      ])
        expect(screen.getByRole("button", { name }).getAttribute("aria-disabled")).toBe("true");
      cleanup();
    }
  });
});

describe("Preview", () => {
  const last = (preview: ReturnType<typeof vi.fn>) => preview.mock.calls.at(-1)?.[0];

  it("shows an entry once the pointer rests on it, and ends on leaving and on Escape", () => {
    vi.useFakeTimers();
    const { editor, preview } = open();
    const before = editor.state;
    press("Colors");
    vi.advanceTimersByTime(1000);
    // Opening the menu shows nothing.
    expect(preview).not.toHaveBeenCalled();
    fireEvent.mouseEnter(entry(/^Harbor/));
    vi.advanceTimersByTime(60);
    fireEvent.mouseEnter(entry(/^Clay/));
    vi.advanceTimersByTime(119);
    expect(preview).not.toHaveBeenCalled();
    vi.advanceTimersByTime(1);
    expect(preview).toHaveBeenCalledTimes(1);
    let shown = before;
    last(preview)(before, (tr: never) => {
      shown = before.apply(tr);
    });
    expect(documentTheme(shown)?.colors).toEqual(clay.colors);
    // An entry that shows nothing ends it, as leaving the menu does.
    fireEvent.mouseEnter(screen.getByRole("menuitem", { name: "Customize Colors…" }));
    expect(last(preview)).toBeNull();
    fireEvent.keyDown(entry(/^Harbor/), { key: "End" });
    fireEvent.keyDown(document.activeElement as Element, { key: "Home" });
    vi.advanceTimersByTime(120);
    expect(last(preview)).toBeTypeOf("function");
    fireEvent.mouseLeave(screen.getByRole("menu"));
    expect(last(preview)).toBeNull();
    fireEvent.mouseEnter(entry(/^Harbor/));
    vi.advanceTimersByTime(120);
    fireEvent.keyDown(document.activeElement as Element, { key: "Escape" });
    expect(screen.queryByRole("menu")).toBeNull();
    expect(last(preview)).toBeNull();
    // Nor does one still waiting come after.
    vi.advanceTimersByTime(1000);
    expect(last(preview)).toBeNull();
    expect(editor.state).toBe(before);
  });

  it("asks nothing of the pages for menus without samples", () => {
    vi.useFakeTimers();
    const { preview } = open({}, "Layout");
    press("Margins");
    fireEvent.mouseEnter(screen.getAllByRole("menuitemcheckbox")[0] as HTMLElement);
    vi.advanceTimersByTime(1000);
    expect(preview.mock.calls.filter(([command]) => command)).toEqual([]);
  });
});

describe("Customize Colors", () => {
  const box = (name: string) => screen.getByLabelText(name) as HTMLInputElement;
  const customize = () => {
    press("Colors");
    fireEvent.click(screen.getByRole("menuitem", { name: "Customize Colors…" }));
  };

  it("sets what was changed in it, and keeps what someone else changed meanwhile", () => {
    const { editor, preview } = open();
    editor.run(setTheme({ colors: harbor.colors }));
    customize();
    expect(document.activeElement).toBe(box("Text, dark 1"));
    fireEvent.change(box("Accent 1"), { target: { value: "#123abc" } });
    act(() => {
      editor.run(setTheme({ colors: { accent2: "ABCDEF" } }));
    });
    submit("Theme Colors");
    expect(colors(editor)).toEqual({ ...harbor.colors, accent1: "123ABC", accent2: "ABCDEF" });
    expect(preview).toHaveBeenLastCalledWith(null);
    expect(undoSteps(editor.state)[0]?.name).toBe("Theme Colors");
  });

  it("says when text would be hard to read", () => {
    open();
    customize();
    expect(screen.getByRole("status").textContent).toBe("");
    fireEvent.change(box("Text, dark 1"), { target: { value: "#dddddd" } });
    expect(screen.getByRole("status").textContent).toMatch(/hard to read/);
  });

  it("Escape leaves everything as it was", () => {
    const { editor } = open();
    const before = editor.state;
    customize();
    fireEvent.change(box("Accent 1"), { target: { value: "#123abc" } });
    fireEvent.keyDown(box("Accent 1"), { key: "Escape" });
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(editor.state).toBe(before);
  });
});

describe("Customize Fonts", () => {
  const customize = () => {
    press("Fonts");
    fireEvent.click(screen.getByRole("menuitem", { name: "Customize Fonts…" }));
  };

  it("sets the fonts changed, and takes no name a file cannot hold", () => {
    const { editor } = open();
    editor.run(setTheme({ fonts: harbor.fonts }));
    const before = editor.state;
    customize();
    const heading = screen.getByLabelText("Heading font") as HTMLInputElement;
    expect(heading.value).toBe("Georgia");
    for (const bad of ["", " ", "a\u0001b"]) {
      fireEvent.change(heading, { target: { value: bad } });
      submit("Theme Fonts");
      expect(screen.getByRole("alert").textContent).toContain("Heading font");
      expect(document.activeElement).toBe(heading);
      expect(editor.state).toBe(before);
    }
    // Whatever else it is, it is only a name.
    fireEvent.change(heading, { target: { value: 'x"; color: red' } });
    const sample = document.querySelector<HTMLElement>(".foli-theme-font-sample > span");
    expect(sample?.style.color).toBe("");
    fireEvent.change(heading, { target: { value: "Arial" } });
    submit("Theme Fonts");
    expect(documentTheme(editor.state)?.fonts).toMatchObject({
      major: { latin: "Arial" },
      minor: { latin: "Calibri" },
    });
  });
});

describe("Customize Fonts in a file with a theme without a text font", () => {
  it("changes the headings' alone", () => {
    const { name: _n, id: _i, ...theme } = harbor;
    const document = parseDocument({
      ...documentOf(),
      theme: { ...theme, fonts: { major: { latin: "Georgia" }, minor: { latin: "" } } },
    });
    const editor = createEditor({ document });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    fireEvent.click(screen.getByRole("tab", { name: "Design" }));
    press("Fonts");
    fireEvent.click(screen.getByRole("menuitem", { name: "Customize Fonts…" }));
    fireEvent.change(screen.getByLabelText("Heading font"), { target: { value: "Arial" } });
    submit("Theme Fonts");
    expect(screen.queryByRole("alert")).toBeNull();
    expect(documentTheme(editor.state)?.fonts).toEqual({
      major: { latin: "Arial" },
      minor: { latin: "" },
    });
  });
});

describe("Style Set, Paragraph Spacing and Set as Default", () => {
  it("a style set is one step, and the one in use is checked", () => {
    const { editor } = open();
    press("Style Set");
    fireEvent.click(entry(/^Report/));
    expect(styleSetAt(editor.state)).toBe("report");
    expect(undoSteps(editor.state)).toHaveLength(1);
    press("Style Set");
    expect(entry(/^Report/).getAttribute("aria-checked")).toBe("true");
  });

  it("Paragraph Spacing sets the document's spacing, said with its name", () => {
    const { editor } = open();
    press("Paragraph Spacing");
    fireEvent.click(entry("Airy Before 0 pt, after 9 pt, line 1.3"));
    press("Paragraph Spacing");
    expect(entry(/^Airy/).getAttribute("aria-checked")).toBe("true");
    editor.run(undo);
    expect(undoSteps(editor.state)).toHaveLength(0);
  });

  it("Set as Default is there only with the app's hook, and gives it the look", () => {
    open();
    expect(screen.queryByRole("button", { name: "Set as Default" })).toBeNull();
    cleanup();
    const kept: DocumentLook[] = [];
    const { editor } = open({ onSetAsDefault: (look) => kept.push(look) });
    press("Themes");
    fireEvent.click(entry(/^Clay/));
    press("Style Set");
    fireEvent.click(entry(/^Press/));
    const before = editor.state;
    press("Set as Default");
    expect(editor.state).toBe(before);
    expect(kept).toHaveLength(1);
    const look = JSON.parse(JSON.stringify(kept[0]));
    const next = createEditor({ document: parseDocument(withDocumentLook(documentOf(), look)) });
    expect(documentTheme(next.state)?.colors).toEqual(clay.colors);
    expect(styleSetAt(next.state)).toBe("press");
  });
});

describe("In another language", () => {
  it("shows the names in it, and undo too", () => {
    const { editor } = open({ messages: es.messages }, "");
    fireEvent.click(screen.getByRole("tab", { name: "Diseño" }));
    press("Temas");
    fireEvent.click(entry(/^Puerto/));
    expect(colors(editor)).toEqual(harbor.colors);
  });
});

describe("Theme colors picked from a menu", () => {
  const pick = (button: RegExp, color: string) => {
    fireEvent.click(screen.getByRole("button", { name: button }));
    fireEvent.click(within(screen.getByRole("menu")).getByRole("menuitemradio", { name: color }));
  };

  it("the text's and the page's keep their link, and follow another theme", () => {
    const { editor } = open();
    pick(/^Page color/i, "Accent 2, Lighter 80%");
    expect(editor.getDocument().settings?.background).toMatchObject({
      themeColor: "accent2",
      themeTint: "33",
    });
    fireEvent.click(screen.getByRole("tab", { name: "Home" }));
    act(() => editor.select(1, 4));
    pick(/^Text color, more/i, "Accent 1");
    const mark = editor.state.doc.nodeAt(1)?.marks.find((m) => m.type.name === "color");
    expect(mark?.attrs).toMatchObject({ themeColor: "accent1" });
    act(() => {
      editor.run(setTheme({ colors: clay.colors }));
    });
    // The swatch is the theme's now, and the entry still the checked one.
    fireEvent.click(screen.getByRole("button", { name: /^Text color, more/i }));
    const now = screen.getByRole("menuitemradio", { name: "Accent 1" });
    expect(now.getAttribute("aria-checked")).toBe("true");
    expect((now.querySelector(".foli-menu-swatch") as HTMLElement).style.background).toBe(
      `rgb(${[0, 2, 4].map((i) => Number.parseInt(clay.colors.accent1.slice(i, i + 2), 16)).join(", ")})`,
    );
  });

  it("a paragraph's, a cell's and a shape's keep theirs", () => {
    const { editor } = open({}, "Home");
    pick(/^Shading, more/i, "Accent 1, Lighter 60%");
    expect(editor.getDocument().content.content?.[0]?.attrs?.shading).toMatchObject({
      themeFill: "accent1",
      themeFillTint: "66",
    });
    act(() => {
      editor.run(insertTable(1, 1));
    });
    fireEvent.click(screen.getByRole("tab", { name: "Table Design" }));
    pick(/^Shading/i, "Text 2");
    expect(JSON.stringify(editor.getDocument().content)).toContain('"themeFill":"text2"');
    act(() => {
      editor.select(editor.state.doc.content.size - 1);
      editor.run(insertShape("rect"));
    });
    fireEvent.click(screen.getByRole("tab", { name: "Shape Format" }));
    pick(/^Shape Fill/i, "Accent 3");
    pick(/^Shape Outline/i, "Accent 4, Darker 25%");
    const made = JSON.stringify(editor.getDocument().content);
    expect(made).toContain('"fillTheme":{"color":"accent3"}');
    expect(made).toContain('"theme":{"color":"accent4","mods":[{"type":"lumMod","value":75000}]}');
  }, 30_000);

  it("a shape's is the checked one, also where its color is rounded otherwise", () => {
    const { editor } = open({}, "Home");
    act(() => {
      editor.select(editor.state.doc.content.size - 1);
      editor.run(insertShape("rect"));
    });
    fireEvent.click(screen.getByRole("tab", { name: "Shape Format" }));
    for (const [id, name] of [
      ["orchard", "Text 2, Lighter 10%"],
      ["plum", "Text 2, Lighter 50%"],
      ["fjord", "Text 2, Lighter 50%"],
    ] as const) {
      act(() => {
        editor.run(setTheme(THEMES.find((one) => one.id === id) as (typeof THEMES)[number]));
      });
      for (const button of [/^Shape Fill/i, /^Shape Outline/i]) {
        pick(button, name);
        fireEvent.click(screen.getByRole("button", { name: button }));
        const checked = screen.getAllByRole("menuitemradio", { checked: true });
        expect(checked.map((one) => one.getAttribute("aria-label"))).toEqual([name]);
        fireEvent.keyDown(checked[0] as HTMLElement, { key: "Escape" });
      }
    }
  });
});
