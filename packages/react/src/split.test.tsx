// @vitest-environment jsdom
import { createEditor, type Editor, type FoliDocument } from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { FoliToolbar, type ToolbarGroups, toolbarItems, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

afterEach(cleanup);

const word: FoliDocument = {
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: {
    type: "doc",
    content: [{ type: "paragraph", content: [{ type: "text", text: "Hello" }] }],
  },
};

const button = (name: string) => screen.getByRole("button", { name });
const press = (name: string) => fireEvent.click(button(name), { detail: 1 });
const marks = (editor: Editor) => editor.getDocument().content.content?.[0]?.content?.[0]?.marks;

/** A button in two halves between two plain ones: what ran. */
function split(extra: object = {}) {
  const ran: string[] = [];
  const run = (key: string) => (_state: unknown, dispatch?: unknown) => {
    if (dispatch) ran.push(key);
    return true;
  };
  const items: ToolbarGroups = [
    [
      { key: "a", label: "A", command: run("a") },
      {
        key: "accept",
        label: "Accept it",
        command: run("accept"),
        menu: {
          actions: [
            { key: "one", label: "One", command: run("one") },
            { key: "all", label: "All", command: run("all") },
          ],
        },
        ...extra,
      },
      { key: "b", label: "B", command: run("b") },
    ],
  ];
  return { ran, items };
}

describe("a button in two halves (49.2)", () => {
  it("runs with a press; its arrow opens the menu, which gives the focus back to the arrow", () => {
    const { ran, items } = split();
    render(<FoliToolbar editor={createEditor({ document: word })} items={items} />);
    press("Accept it");
    expect(ran).toEqual(["accept"]);
    const arrow = button("Accept it, more options");
    expect(arrow.getAttribute("aria-haspopup")).toBe("menu");
    expect(button("Accept it").hasAttribute("aria-haspopup")).toBe(false);
    fireEvent.click(arrow);
    expect(arrow.getAttribute("aria-expanded")).toBe("true");
    fireEvent.click(screen.getByRole("menuitem", { name: "All" }));
    expect(ran).toEqual(["accept", "all"]);
    expect(document.activeElement).toBe(arrow);
  });

  it("is two stops for the arrow keys; ArrowDown on either opens the menu", () => {
    const { items } = split();
    render(<FoliToolbar editor={createEditor({ document: word })} items={items} />);
    act(() => button("A").focus());
    const key = (k: string) => fireEvent.keyDown(document.activeElement as Element, { key: k });
    key("ArrowRight");
    expect(document.activeElement).toBe(button("Accept it"));
    key("ArrowRight");
    expect(document.activeElement).toBe(button("Accept it, more options"));
    key("ArrowRight");
    expect(document.activeElement).toBe(button("B"));
    key("ArrowLeft");
    key("ArrowDown");
    expect(document.activeElement).toBe(screen.getByRole("menuitem", { name: "One" }));
    key("Escape");
    expect(screen.queryByRole("menu")).toBeNull();
    act(() => button("Accept it").focus());
    key("ArrowDown");
    screen.getByRole("menu", { name: "Accept it, more options" });
    // One tab stop in the toolbar.
    expect(screen.getAllByRole("button").filter((b) => b.tabIndex === 0)).toHaveLength(1);
  });

  it("asks each half whether it applies, and names the arrow as the app says", () => {
    const { ran, items } = split({
      enabled: () => false,
      menu: {
        label: "What to accept",
        enabled: () => true,
        actions: [{ key: "all", label: "All", command: () => true }],
      },
    });
    render(<FoliToolbar editor={createEditor({ document: word })} items={items} />);
    expect(button("Accept it").getAttribute("aria-disabled")).toBe("true");
    press("Accept it");
    expect(ran).toEqual([]);
    expect(button("What to accept").hasAttribute("aria-disabled")).toBe(false);
    press("What to accept");
    screen.getByRole("menu", { name: "What to accept" });
  });

  it("closes its menu and does nothing in a toolbar disabled meanwhile", () => {
    const { ran, items } = split();
    const editor = createEditor({ document: word });
    const { rerender } = render(<FoliToolbar editor={editor} items={items} />);
    press("Accept it, more options");
    rerender(<FoliToolbar editor={editor} items={items} disabled />);
    expect(screen.queryByRole("menu")).toBeNull();
    act(() => button("Accept it").focus());
    fireEvent.keyDown(button("Accept it"), { key: "ArrowDown" });
    expect(screen.queryByRole("menu")).toBeNull();
    press("Accept it");
    expect(ran).toEqual([]);
  });

  it("picks the last color again with a press, the arrow another", () => {
    const editor = createEditor({ document: word });
    const picked = vi.fn();
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} onClickCommand={picked} />);
    act(() => editor.select(1, 6));
    press("Text color");
    expect(JSON.stringify(marks(editor))).toMatch(/ff0000/i);
    expect(picked).toHaveBeenCalled();
    press("Text color, more options");
    fireEvent.click(screen.getByRole("menuitemradio", { name: "Dark blue" }), { detail: 1 });
    expect(JSON.stringify(marks(editor))).toMatch(/002060/i);
    act(() => editor.select(1, 3));
    press("Text color, more options");
    fireEvent.click(screen.getByRole("menuitemradio", { name: "Automatic" }), { detail: 1 });
    // The last one picked is none: a press takes the color of the rest away too.
    act(() => editor.select(1, 6));
    press("Text color");
    expect(JSON.stringify(marks(editor) ?? [])).not.toMatch(/002060/i);
  });

  it("keeps the default toolbar's color button whole, and its key and menu", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} />);
    expect(toolbarItems.textColor.colors.press).toBeUndefined();
    press("Text color");
    screen.getByRole("menu", { name: "Text color" });
    expect(screen.queryByRole("button", { name: "Text color, more options" })).toBeNull();
  });

  it("has the underline's styles under its arrow", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    act(() => editor.select(1, 6));
    press("Underline");
    expect(button("Underline").getAttribute("aria-pressed")).toBe("true");
    press("Underline style");
    fireEvent.click(screen.getByRole("menuitemcheckbox", { name: "Wave" }), { detail: 1 });
    expect(JSON.stringify(marks(editor))).toContain("wave");
  });

  it("names the arrow in the toolbar's language", () => {
    render(
      <FoliToolbar
        editor={createEditor({ document: word })}
        tabs={wordRibbonTabs}
        messages={es.messages}
      />,
    );
    screen.getByRole("button", { name: `${es.messages.Highlight}, más opciones` });
  });
});

describe("KeyTips of two letters (49.2)", () => {
  const alt = () => {
    fireEvent.keyDown(document.body, { key: "Alt", altKey: true });
    fireEvent.keyUp(document.body, { key: "Alt" });
  };
  const type = (keys: string) => {
    for (const key of keys)
      fireEvent.keyDown(document.activeElement ?? document.body, { key: key.toLowerCase() });
  };
  const tabs = (items: ToolbarGroups) => [{ key: "home", label: "Home", items }];

  it("press an item once whole; Escape forgets the first letter", () => {
    const { ran, items } = split({ keyTip: "FP", pressed: () => false });
    render(<FoliToolbar editor={createEditor({ document: word })} tabs={tabs(items)} />);
    alt();
    type("HF");
    expect(ran).toEqual([]);
    fireEvent.keyDown(document.body, { key: "Escape" });
    // P alone is not one: still the items' letters.
    type("P");
    expect(ran).toEqual([]);
    type("FP");
    expect(ran).toEqual(["accept"]);
  });

  it("open the menu of a button in two halves that is no toggle", () => {
    const { ran, items } = split({ keyTip: "V" });
    render(<FoliToolbar editor={createEditor({ document: word })} tabs={tabs(items)} />);
    alt();
    type("HV");
    expect(ran).toEqual([]);
    screen.getByRole("menu", { name: "Accept it, more options" });
  });

  it("are given to every item of a tab with more of them than letters", () => {
    const ran: number[] = [];
    const many = Array.from({ length: 50 }, (_, i) => ({
      key: `k${i}`,
      label: "Same",
      command: (_state: unknown, dispatch?: unknown) => {
        if (dispatch) ran.push(i);
        return true;
      },
    }));
    const { container } = render(
      <FoliToolbar editor={createEditor({ document: word })} tabs={tabs([many])} />,
    );
    // jsdom has no layout: give every element a box, so the letters show.
    const box = vi
      .spyOn(Element.prototype, "getBoundingClientRect")
      .mockReturnValue(new DOMRect(0, 0, 10, 10));
    try {
      alt();
      type("H");
      const tips = [...container.querySelectorAll(".foli-keytip")].map((t) => t.textContent ?? "");
      expect(tips).toHaveLength(50);
      expect(new Set(tips).size).toBe(50);
      for (const tip of tips) expect(tips.filter((other) => other.startsWith(tip))).toEqual([tip]);
      type(tips[49] as string);
      expect(ran).toEqual([49]);
    } finally {
      box.mockRestore();
    }
  });
});

describe("a group with a button in two halves", () => {
  it("draws the two as one, in its row", () => {
    render(<FoliToolbar editor={createEditor({ document: word })} tabs={wordRibbonTabs} />);
    const font = screen.getByRole("group", { name: "Font" });
    const row = font.querySelectorAll<HTMLElement>(".foli-toolbar-row")[1] as HTMLElement;
    expect(within(row).getAllByRole("button")[0]?.getAttribute("aria-label")).toBe("Bold");
    const halves = within(row).getByRole("button", { name: "Underline" }).parentElement;
    expect(halves?.classList.contains("foli-toolbar-split")).toBe(true);
    expect(within(halves as HTMLElement).getAllByRole("button")).toHaveLength(2);
  });
});
