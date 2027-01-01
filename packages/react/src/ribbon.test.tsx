// @vitest-environment jsdom
import { createEditor, type FoliDocument, fieldCodesShown, insertTable } from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, onTestFinished, vi } from "vitest";
import {
  defaultToolbarTabs,
  developerTab,
  FoliToolbar,
  selectionInTable,
  type ToolbarGroup,
  type ToolbarItem,
  toolbarIcons,
  toolbarItems,
  wordRibbonTabs,
} from "./index.js";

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

const tabNames = () => screen.getAllByRole("tab").map((tab) => tab.textContent);

describe("wordRibbonTabs", () => {
  afterEach(cleanup);

  it("has Word's tabs in captioned groups, every built-in item in them", () => {
    expect(wordRibbonTabs.map((tab) => tab.label)).toEqual([
      "Home",
      "Insert",
      "Design",
      "Layout",
      "References",
      "Review",
      "View",
      "Help",
      "Table Design",
      "Table Layout",
      "Picture Format",
      "Shape Format",
      "Chart Design",
      "Format",
    ]);
    const groups = wordRibbonTabs.flatMap((tab) => tab.items);
    for (const group of groups) expect(Array.isArray(group)).toBe(false);
    // Each group's items and its launcher (large buttons are copies: by key).
    const keysOf = (g: (typeof groups)[number]) =>
      "items" in g
        ? [...g.items, ...(g.launcher ? [g.launcher] : [])].map((i) => i.key)
        : g.map((i) => i.key);
    // An item twice in one tab would share a key.
    for (const tab of wordRibbonTabs) {
      const keys = tab.items.flatMap(keysOf);
      expect(new Set(keys).size).toBe(keys.length);
    }
  });

  it("keeps every command the ribbon had before Phase 49, as a button or in a menu", () => {
    const before =
      "undo redo formatPainter font size growFont shrinkFont changeCase clearFormatting bold italic " +
      "underline underlineStyle strike subscript superscript textColor highlight fontSettings " +
      "bulletList orderedList outdent indent formattingMarks align-start align-center align-end " +
      "align-justify lineSpacing shading borders paragraphSettings styleGallery navigate coverPage " +
      "blankPage pageBreak horizontalRule table picture shapes link crossReference headerFooter " +
      "pageNumber date textBox controls controlProperties fields dateTime equation symbol watermark " +
      "pageColor pageBorders margins orientation pageSize columns breaks lineNumbers hyphenation " +
      "pageSetup indentLeft indentRight spaceBefore spaceAfter position wrapText tableOfContents " +
      "updateFields footnote endnote goToNote notes noteOptions caption tableOfFigures spelling " +
      "language newComment trackChanges reviewView acceptChange rejectChange acceptAll rejectAll " +
      "previousChange nextChange readMode printLayout webLayout outlineView focusMode fullScreen " +
      "ruler navigationPane fieldCodes zoom100 onePage multiplePages pageWidth keyboardShortcuts " +
      "styleHeaderRow firstColumn totalRow lastColumn bandedRows bandedColumns tableStyleGallery " +
      "cellShading tablePen cellBorders borderPainter tableProperties deleteRows deleteColumns " +
      "deleteTable rowAbove rowBelow columnLeft columnRight mergeCells splitCell autoFit columnWidth " +
      "distributeRows distributeColumns textDirection cellMargins headerRow bringForward " +
      "sendBackward alignObject rotateLeft rotateRight crop objectHeight objectWidth objectSize " +
      "shapeStyles shapeFill shapeGradient shapeOutline outlineWeight outlineDashes outlineArrows " +
      "shapeEffects editChartData";
    const editor = createEditor({ document: word });
    const entries = (item: ToolbarItem) => {
      const actions = item.actions ?? item.menu?.actions ?? [];
      return (typeof actions === "function" ? actions(editor) : actions).map((a) => a.key);
    };
    const items = [...wordRibbonTabs, developerTab].flatMap((tab) =>
      tab.items.flatMap((g) =>
        "items" in g ? [...g.items, ...(g.launcher ? [g.launcher] : [])] : g,
      ),
    );
    const now = new Set(items.flatMap((item) => [item.key, ...entries(item)]));
    // What a menu's entries, or an entry of another name, stand for.
    const moved: Record<string, readonly string[]> = {
      horizontalRule: ["borderLine"],
      updateFields: ["updateAll"],
      rotateLeft: ["turnLeft"],
      rotateRight: ["turnRight"],
      underlineStyle: entries(toolbarItems.underlineStyle),
      headerFooter: entries(toolbarItems.headerFooter),
      // Bookmarks… and Outline are Insert ▸ Bookmark and View ▸ Navigation pane.
      navigate: ["find", "replace", "goTo", "bookmark", "navigationPane"],
    };
    for (const key of before.split(" "))
      for (const command of moved[key] ?? [key])
        expect(now, `${key}: ${command}`).toContain(command);
    // And every built-in item there is, but the ones another stands for: the Styles galleries for
    // the style boxes, Layout's menus for the Section menu, the button beside an object for its
    // Layout Options.
    const other = new Set(["style", "tableStyle", "section", "layoutOptions"]);
    for (const { key } of Object.values(toolbarItems))
      if (!other.has(key))
        for (const command of moved[key] ?? [key]) expect(now, key).toContain(command);
  });

  it("puts everyday commands in Word's tab and group", () => {
    const place = (tab: string, group: string) => {
      const found = wordRibbonTabs
        .find((t) => t.label === tab)
        ?.items.find((g) => "label" in g && g.label === group) as ToolbarGroup | undefined;
      return found?.items.map((item) => item.key).join(" ");
    };
    expect(place("Home", "Clipboard")).toBe("paste cut copy formatPainter");
    expect(place("Home", "Editing")).toBe("find replace selectMenu");
    expect(place("Insert", "Links")).toBe("link bookmark crossReference");
    expect(place("Insert", "Header & Footer")).toBe("header footer pageNumber");
    expect(place("References", "Captions")).toBe(
      "caption tableOfFigures updateFigures crossReference",
    );
    expect(place("Review", "Tracking")).toBe(
      "trackChanges acceptChange rejectChange previousChange nextChange",
    );
    expect(place("Table Layout", "Rows & Columns")).toBe(
      "tableDelete rowAbove rowBelow columnLeft columnRight",
    );
    const arrange = "position wrapText bringForward sendBackward alignObject rotate";
    for (const tab of ["Layout", "Picture Format", "Shape Format", "Format"])
      expect(place(tab, "Arrange"), tab).toBe(arrange);
  });

  it("has one KeyTip for each item, none the start of another", () => {
    for (const tab of [...wordRibbonTabs, developerTab]) {
      const tips = tab.items.flatMap((g) =>
        "items" in g
          ? [...g.items, ...(g.launcher ? [g.launcher] : [])].flatMap((i) => i.keyTip ?? [])
          : [],
      );
      for (const tip of tips)
        expect(
          tips.filter((other) => other.startsWith(tip)),
          `${tab.key} ${tip}`,
        ).toEqual([tip]);
    }
  });

  it("shows the table tabs, drawn apart, only while the selection is in a table", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    expect(tabNames()).toEqual([
      "Home",
      "Insert",
      "Design",
      "Layout",
      "References",
      "Review",
      "View",
      "Help",
    ]);
    act(() => {
      editor.run(insertTable(2, 2));
    });
    expect(selectionInTable(editor.state)).toBe(true);
    expect(tabNames()).toContain("Table Design");
    const layout = screen.getByRole("tab", { name: "Table Layout" });
    expect(layout.classList.contains("foli-ribbon-tab-contextual")).toBe(true);
    expect(screen.getByRole("tab", { name: "Home" }).classList).not.toContain(
      "foli-ribbon-tab-contextual",
    );
    // A row button of its own, as the Table menu's entry.
    fireEvent.click(layout, { detail: 1 });
    const panel = screen.getByRole("tabpanel");
    within(panel).getByRole("group", { name: "Rows & Columns" });
    const table = () =>
      (editor.getDocument().content.content ?? []).find((b) => b.type === "table");
    expect(table()?.content).toHaveLength(2);
    fireEvent.click(within(panel).getByRole("button", { name: "Insert below" }), { detail: 1 });
    expect(table()?.content).toHaveLength(3);
    // At a caret nothing is merged, and only a cell selection merges.
    const off = (name: string) =>
      within(panel).getByRole("button", { name }).getAttribute("aria-disabled");
    expect(off("Merge cells")).toBe("true");
    // Word's Split Cells splits a cell nobody merged too (53.4).
    expect(off("Split Cells")).toBeNull();
    fireEvent.click(within(panel).getByRole("button", { name: "Delete" }), { detail: 1 });
    fireEvent.click(screen.getByRole("menuitem", { name: "Delete rows" }), { detail: 1 });
    expect(table()?.content).toHaveLength(2);
  });

  it("enables an entry's button as its menu would: no note where none can go", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} defaultTab="references" />);
    const state = (name: string) =>
      screen.getByRole("button", { name }).getAttribute("aria-disabled");
    expect(state("Footnote")).toBeNull();
    // No note at the caret, nor a note open: nothing to go to.
    expect(state("Show notes")).toBe("true");
    fireEvent.click(screen.getByRole("tab", { name: "View" }), { detail: 1 });
    // No navigation pane mounted (`FoliNavigation`): nothing opens it.
    expect(state("Navigation pane")).toBe("true");
  });

  it("runs a menu's entry from its own button: a footnote, the field codes", () => {
    const editor = createEditor({ document: word });
    render(
      <FoliToolbar
        editor={editor}
        tabs={[...wordRibbonTabs, developerTab]}
        defaultTab="references"
      />,
    );
    fireEvent.click(screen.getByRole("button", { name: "Footnote" }), { detail: 1 });
    const text = JSON.stringify(editor.getDocument());
    expect(text).toContain("noteReference");
    fireEvent.click(screen.getByRole("tab", { name: "Developer" }), { detail: 1 });
    const codes = screen.getByRole("button", { name: "Field codes" });
    expect(codes.getAttribute("aria-pressed")).toBe("false");
    fireEvent.click(codes, { detail: 1 });
    expect(fieldCodesShown(editor.state)).toBe(true);
    expect(codes.getAttribute("aria-pressed")).toBe("true");
  });

  it("draws large buttons named by their text, and a group's launcher after its items", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} defaultTab="references" />);
    const footnote = screen.getByRole("button", { name: "Footnote" });
    expect(footnote.classList.contains("foli-toolbar-large")).toBe(true);
    const group = screen.getByRole("group", { name: "Footnotes" });
    const launcher = within(group).getByRole("button", { name: "Note options…" });
    expect(launcher.classList.contains("foli-toolbar-launcher")).toBe(true);
    expect(launcher.getAttribute("aria-haspopup")).toBe("dialog");
    // The last of the group for the arrow keys.
    const buttons = within(group).getAllByRole("button");
    expect(buttons.at(-1)).toBe(launcher);
    fireEvent.click(launcher, { detail: 1 });
    screen.getByRole("dialog", { name: "Note options" });
  });

  it("draws icons: alone for formatting, beside the text for the rest, over it when large", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    // Bold: its icon only, named by its label.
    const bold = screen.getByRole("button", { name: "Bold" });
    expect(bold.querySelector("svg.foli-toolbar-icon")).not.toBeNull();
    expect(bold.textContent).toBe("");
    // Undo keeps its text out, as Word's.
    expect(screen.getByRole("button", { name: "Undo" }).textContent).toBe("");
    fireEvent.click(screen.getByRole("tab", { name: "Insert" }), { detail: 1 });
    // Page break: its icon beside its text, which names it.
    const pageBreak = screen.getByRole("button", { name: "Page break" });
    expect(pageBreak.classList.contains("foli-toolbar-medium")).toBe(true);
    expect(pageBreak.hasAttribute("aria-label")).toBe(false);
    expect(pageBreak.querySelector(".foli-toolbar-medium-icon svg")).not.toBeNull();
    // Table, large: its icon over its text.
    const table = screen.getByRole("button", { name: "Table" });
    expect(table.querySelector(".foli-toolbar-large-icon svg")).not.toBeNull();
    // Every built-in but the boxes has an icon in the ribbon.
    const boxes = new Set([
      ...["style", "font", "size", "lineSpacing", "reviewView", "tableStyle"],
      ...["styleGallery", "tableStyleGallery"],
      // The table pen's boxes and the Border Painter: the app's own kind of control.
      ...["tablePen", "borderPainter"],
      // The View tab's own controls (37.6): Full Screen and the Zoom group, drawn as their text.
      ...["fullScreen", "zoom100", "onePage", "multiplePages", "pageWidth"],
      // Table Style Options: Word's check boxes, drawn as their text.
      ...["styleHeaderRow", "totalRow", "bandedRows", "firstColumn", "lastColumn", "bandedColumns"],
      ...["indentLeft", "indentRight", "spaceBefore", "spaceAfter"],
      ...["objectHeight", "objectWidth", "tableRowHeight", "tableColumnWidth"],
    ]);
    for (const item of Object.values(toolbarItems))
      expect(boxes.has(item.key) || item.key in toolbarIcons, item.key).toBe(true);
  });

  it("has Word's Font group: scripts, grow and shrink, change case, clear all", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    act(() => {
      editor.select(1, 6);
    });
    const press = (name: string) =>
      fireEvent.click(screen.getByRole("button", { name }), { detail: 1 });
    press("Superscript");
    expect(screen.getByRole("button", { name: "Superscript" }).getAttribute("aria-pressed")).toBe(
      "true",
    );
    press("Increase font size");
    press("Change case");
    fireEvent.click(screen.getByRole("menuitem", { name: "UPPERCASE" }));
    expect(editor.getDocument().content.content?.[0]?.content?.[0]?.text).toBe("HELLO");
    press("Clear all formatting");
    expect(editor.getDocument().content.content?.[0]?.content?.[0]?.marks).toBeUndefined();
  });

  it("has Word's Styles gallery: each style in its look; arrows, Enter and a click apply", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    const gallery = screen.getByRole("listbox", { name: "Styles" });
    const names = within(gallery)
      .getAllByRole("option")
      .map((o) => o.textContent);
    expect(names.slice(0, 5)).toEqual([
      "Normal",
      "No Spacing",
      "Heading 1",
      "Heading 2",
      "Heading 3",
    ]);
    expect(
      within(gallery).getByRole("option", { name: "Normal" }).getAttribute("aria-selected"),
    ).toBe("true");
    fireEvent.click(within(gallery).getByRole("option", { name: "Heading 1" }));
    expect(editor.getDocument().content.content?.[0]?.attrs?.style).toBe("Heading1");
    act(() => {
      editor.select(1);
    });
    fireEvent.keyDown(gallery, { key: "ArrowDown" });
    fireEvent.keyDown(gallery, { key: "Enter" });
    expect(editor.getDocument().content.content?.[0]?.attrs?.style).toBe("Heading2");
  });

  it("orders the gallery as Word: the default style, then the Quick Styles by priority", () => {
    const quick = (priority: number, quote = '"') =>
      `<w:style><w:qFormat/><w:uiPriority w:val=${quote}${priority}${quote}/></w:style>`;
    const editor = createEditor({
      document: {
        ...word,
        styles: [
          { id: "Plain", type: "paragraph", name: "Plain", ext: "<w:style/>" },
          { id: "Late", type: "paragraph", name: "Late", ext: quick(30) },
          { id: "Early", type: "paragraph", name: "Early", ext: quick(5, "'") },
          { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
        ],
      },
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    const names = within(screen.getByRole("listbox", { name: "Styles" }))
      .getAllByRole("option")
      .map((o) => o.textContent);
    // Word's own that are not in the document yet come at Word's priorities; "Plain", which the
    // file does not put in the gallery, is in the Styles pane alone.
    expect(names).toEqual([
      "Normal",
      "No Spacing",
      "Early",
      ...["Heading 1", "Heading 2", "Heading 3", "Title", "Subtitle"],
      ...["Subtle Emphasis", "Emphasis", "Intense Emphasis", "Strong", "Quote"],
      "Intense Quote",
      "Late",
      ...["Subtle Reference", "Intense Reference", "Book Title", "List Paragraph"],
    ]);
  });

  it("draws Home's Font and Paragraph groups in two rows; the gallery folds on a press away", () => {
    const editor = createEditor({ document: word });
    const { container } = render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    const font = screen.getByRole("group", { name: "Font" });
    const rows = font.querySelectorAll(".foli-toolbar-row");
    expect(rows).toHaveLength(2);
    expect(
      within(rows[1] as HTMLElement)
        .getAllByRole("button")[0]
        ?.getAttribute("aria-label"),
    ).toBe("Bold");
    const gallery = container.querySelector(".foli-style-gallery") as HTMLElement;
    fireEvent.click(gallery.querySelector(".foli-style-gallery-more") as Element);
    expect(gallery.classList.contains("foli-style-gallery-open")).toBe(true);
    fireEvent.pointerDown(document.body);
    expect(gallery.classList.contains("foli-style-gallery-open")).toBe(false);
  });

  it("leaves the default toolbar's items as they were: letters and text", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={defaultToolbarTabs} />);
    expect(screen.getByRole("button", { name: "Bold" }).textContent).toBe("B");
    expect(toolbarItems.bold.icon).toBe("B");
  });

  it("collapses to its tabs: a click shows a tab over the document, Escape puts it away", () => {
    const editor = createEditor({ document: word });
    const changes: boolean[] = [];
    render(
      <FoliToolbar
        editor={editor}
        tabs={wordRibbonTabs}
        onCollapsedChange={(c) => changes.push(c)}
      />,
    );
    const panel = () => screen.getByRole("tabpanel", { hidden: true });
    const collapse = screen.getByRole("button", { name: "Collapse the ribbon" });
    expect(collapse.getAttribute("aria-expanded")).toBe("true");
    fireEvent.click(collapse);
    expect(panel().hidden).toBe(true);
    expect(changes).toEqual([true]);
    const pin = screen.getByRole("button", { name: "Pin the ribbon" });
    expect(pin.getAttribute("aria-expanded")).toBe("false");

    const insert = screen.getByRole("tab", { name: "Insert" });
    fireEvent.click(insert, { detail: 1 });
    expect(panel().hidden).toBe(false);
    expect(panel().closest(".foli-ribbon")?.classList.contains("foli-ribbon-floating")).toBe(true);
    fireEvent.keyDown(screen.getByRole("button", { name: "Page break" }), { key: "Escape" });
    expect(panel().hidden).toBe(true);
    expect(document.activeElement).toBe(insert);

    // ArrowDown on a tab shows the panel and goes into it; a press elsewhere puts it away.
    fireEvent.keyDown(insert, { key: "ArrowDown" });
    expect(panel().hidden).toBe(false);
    expect(panel().contains(document.activeElement)).toBe(true);
    fireEvent.pointerDown(document.body);
    expect(panel().hidden).toBe(true);

    // Ctrl+F1 pins it again, as a double-click on a tab does.
    fireEvent.keyDown(document, { key: "F1", ctrlKey: true });
    expect(panel().hidden).toBe(false);
    fireEvent.doubleClick(insert);
    expect(panel().hidden).toBe(true);
    expect(changes).toEqual([true, false, true]);
  });

  it("follows the app's `collapsed`", () => {
    const editor = createEditor({ document: word });
    const { rerender } = render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} collapsed />);
    const panel = () => screen.getByRole("tabpanel", { hidden: true });
    expect(panel().hidden).toBe(true);
    // A pick only asks: the app keeps it collapsed.
    fireEvent.click(screen.getByRole("button", { name: "Pin the ribbon" }));
    expect(panel().hidden).toBe(true);
    rerender(<FoliToolbar editor={editor} tabs={wordRibbonTabs} collapsed={false} />);
    expect(panel().hidden).toBe(false);
  });

  it("puts the panel over the document away when a command runs from it, without onClickCommand", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} defaultCollapsed />);
    const panel = () => screen.getByRole("tabpanel", { hidden: true });
    fireEvent.click(screen.getByRole("tab", { name: "Home" }), { detail: 1 });
    expect(panel().hidden).toBe(false);
    fireEvent.click(screen.getByRole("button", { name: "Bold" }), { detail: 1 });
    expect(panel().hidden).toBe(true);
  });

  it("forgets a panel over the document when the app pins the ribbon", () => {
    const editor = createEditor({ document: word });
    const { rerender } = render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} collapsed />);
    const panel = () => screen.getByRole("tabpanel", { hidden: true });
    fireEvent.click(screen.getByRole("tab", { name: "Home" }), { detail: 1 });
    expect(panel().hidden).toBe(false);
    rerender(<FoliToolbar editor={editor} tabs={wordRibbonTabs} collapsed={false} />);
    rerender(<FoliToolbar editor={editor} tabs={wordRibbonTabs} collapsed />);
    expect(panel().hidden).toBe(true);
  });

  it("shows KeyTips on Alt: a tab's letter shows it, an item's letter presses it", () => {
    const editor = createEditor({ document: word });
    const { container } = render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    const tips = () => [...container.querySelectorAll(".foli-keytip")].map((b) => b.textContent);
    const alt = () => {
      fireEvent.keyDown(document.body, { key: "Alt", altKey: true });
      fireEvent.keyUp(document.body, { key: "Alt" });
    };
    // jsdom lays nothing out: the letters are placed from zero-sized boxes, so read the state
    // through the keys instead of the badges.
    alt();
    fireEvent.keyDown(document.body, { key: "n" });
    expect(screen.getByRole("tab", { name: "Insert" }).getAttribute("aria-selected")).toBe("true");
    // Word's letter for Page break (Alt N B).
    const before = JSON.stringify(editor.getDocument()).split('"pageBreak"').length;
    fireEvent.keyDown(document.body, { key: "b" });
    expect(JSON.stringify(editor.getDocument()).split('"pageBreak"').length).toBe(before + 1);
    // The letters are gone after the press; Escape with none shown does nothing.
    expect(tips()).toEqual([]);
    alt();
    fireEvent.keyDown(document.body, { key: "Escape" });
    fireEvent.keyDown(document.body, { key: "h" });
    expect(screen.getByRole("tab", { name: "Insert" }).getAttribute("aria-selected")).toBe("true");
  });

  it("gives Web Layout the map's L1, not its item's own L", () => {
    const view = wordRibbonTabs.find((tab) => tab.key === "view");
    const items = view?.items.flatMap((g) => ("items" in g ? g.items : g)) ?? [];
    expect(items.find((item) => item.key === "webLayout")?.keyTip).toBe("L1");
  });

  it("leaves Alt alone with keyTips={false}", () => {
    const editor = createEditor({ document: word });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} keyTips={false} />);
    fireEvent.keyDown(document.body, { key: "Alt", altKey: true });
    fireEvent.keyUp(document.body, { key: "Alt" });
    fireEvent.keyDown(document.body, { key: "n" });
    expect(screen.getByRole("tab", { name: "Home" }).getAttribute("aria-selected")).toBe("true");
  });

  describe('with overflow="menu" in a row too narrow', () => {
    // jsdom lays nothing out: the row's widths are given, from its large buttons.
    const widths = (scroll: (large: number, folds: number) => number) => {
      const bar = (e: Element) => e.classList.contains("foli-toolbar");
      // Large and medium buttons, which drawn small save room (not in a collapsed group's
      // panel), and collapsed groups' buttons (39.6).
      const inRow = (e: Element, selector: string) =>
        [...e.querySelectorAll(selector)].filter((b) => !b.closest(".foli-toolbar-collapsed-panel"))
          .length;
      const large = (e: Element) =>
        inRow(e, ".foli-toolbar-large:not(.foli-toolbar-collapse), .foli-toolbar-medium");
      const scrollWidth = Object.getOwnPropertyDescriptor(Element.prototype, "scrollWidth");
      const clientWidth = Object.getOwnPropertyDescriptor(Element.prototype, "clientWidth");
      Object.defineProperty(Element.prototype, "scrollWidth", {
        configurable: true,
        get(this: Element) {
          return bar(this) ? scroll(large(this), inRow(this, ".foli-toolbar-collapse")) : 0;
        },
      });
      Object.defineProperty(Element.prototype, "clientWidth", {
        configurable: true,
        get(this: Element) {
          return bar(this) ? 450 : 0;
        },
      });
      onTestFinished(() => {
        if (scrollWidth) Object.defineProperty(Element.prototype, "scrollWidth", scrollWidth);
        if (clientWidth) Object.defineProperty(Element.prototype, "clientWidth", clientWidth);
      });
    };
    const big = (key: string, label: string) => ({
      key,
      label,
      icon: "*",
      size: "large" as const,
      command: () => true,
    });
    const tabs = [
      {
        key: "t",
        label: "T",
        items: [
          { label: "One", items: [big("a", "A")] },
          { label: "Two", items: [big("b", "B"), big("c", "C")] },
        ],
      },
    ];

    it("draws the last groups' large buttons small while that narrows the row", () => {
      // Each large button drawn small saves 40 px: two of three are enough.
      widths((large) => 400 + 40 * large);
      const editor = createEditor({ document: word });
      const { container } = render(<FoliToolbar editor={editor} tabs={tabs} overflow="menu" />);
      // The last group (two buttons) small, the first still large.
      const large = [...container.querySelectorAll(".foli-toolbar-large")].map(
        (b) => b.getAttribute("aria-label") ?? b.textContent,
      );
      expect(large).toEqual(["*A"]);
    });

    it("draws medium buttons as their icon alone when that narrows the row", () => {
      widths((large) => 400 + 40 * large);
      const mid = (key: string) => ({
        key,
        label: key,
        text: key,
        icon: "*",
        size: "medium" as const,
        command: () => true,
      });
      const editor = createEditor({ document: word });
      const { container } = render(
        <FoliToolbar
          editor={editor}
          tabs={[
            {
              key: "t",
              label: "T",
              items: [
                { label: "One", items: [big("a", "A")] },
                { label: "Two", items: [mid("m")] },
              ],
            },
          ]}
          overflow="menu"
        />,
      );
      // The last group's medium button drawn small: its icon, named by its label.
      const m = container.querySelector(".foli-toolbar-m") as HTMLElement;
      expect(m.classList.contains("foli-toolbar-medium")).toBe(false);
      expect(m.getAttribute("aria-label")).toBe("m");
    });

    it("then folds the last group into a button that opens it, the keys going through (39.6)", () => {
      // Small buttons save 40 px each, a folded group 100: both groups small, then Two folded.
      widths((large, folds) => 500 + 40 * large - 100 * folds);
      const editor = createEditor({ document: word });
      const { container } = render(<FoliToolbar editor={editor} tabs={tabs} overflow="menu" />);
      const fold = screen.getByRole("button", { name: "Two" });
      expect(fold.getAttribute("aria-expanded")).toBe("false");
      const panel = container.querySelector(".foli-toolbar-collapsed-panel") as HTMLElement;
      expect(panel.hidden).toBe(true);
      // The tab stop is on an item that shows.
      const a = screen.getByRole("button", { name: "A" });
      expect(a.tabIndex).toBe(0);
      // The arrows go into the group (it opens) and Escape closes it, the focus on its button.
      a.focus();
      fireEvent.keyDown(a, { key: "ArrowRight" });
      expect(fold.getAttribute("aria-expanded")).toBe("true");
      expect(document.activeElement).toBe(screen.getByRole("button", { name: "B" }));
      // In it, the group's own sizes (large).
      expect(screen.getByRole("button", { name: "B" }).classList).toContain("foli-toolbar-large");
      fireEvent.keyDown(document.activeElement as Element, { key: "Escape" });
      expect(fold.getAttribute("aria-expanded")).toBe("false");
      expect(document.activeElement).toBe(fold);
      // From its button: ArrowDown opens it on its first item, ArrowRight goes past it.
      fireEvent.keyDown(fold, { key: "ArrowDown" });
      expect(document.activeElement).toBe(screen.getByRole("button", { name: "B" }));
      fireEvent.keyDown(document.activeElement as Element, { key: "Escape" });
      fireEvent.keyDown(fold, { key: "ArrowRight" });
      expect(document.activeElement).toBe(a);
      expect(fold.getAttribute("aria-expanded")).toBe("false");
    });

    /** Two groups, Two folded, its letter T shown: the items' runs, its button, the keys. */
    const keyTipped = () => {
      widths((large, folds) => 500 + 40 * large - 100 * folds);
      const ran: string[] = [];
      const run = (key: string, label: string) => ({
        ...big(key, label),
        // Dry-run (no dispatch) to draw it enabled: only a run counts.
        command: (_state: unknown, dispatch?: unknown) => {
          if (dispatch) ran.push(key);
          return true;
        },
      });
      const editor = createEditor({ document: word });
      render(
        <FoliToolbar
          editor={editor}
          tabs={[
            {
              key: "t",
              label: "T",
              items: [
                { label: "One", items: [run("a", "A")] },
                { label: "Two", items: [run("b", "B"), run("c", "C")] },
              ],
            },
          ]}
          overflow="menu"
        />,
      );
      const fold = screen.getByRole("button", { name: "Two" });
      const key = (k: string, init: object = {}) =>
        fireEvent.keyDown(document.activeElement ?? document.body, { key: k, ...init });
      const alt = () => {
        key("Alt", { altKey: true });
        fireEvent.keyUp(document.activeElement ?? document.body, { key: "Alt" });
      };
      // Alt, the tab's T, then the group's T (A, B and C are the items': T is its name's first
      // free letter).
      const open = () => {
        alt();
        key("t");
        key("t");
      };
      return { ran, fold, key, alt, open };
    };

    it("gives a collapsed group a KeyTip that opens it on its items' letters (42.15)", () => {
      const { ran, fold, key, alt, open } = keyTipped();
      open();
      expect(fold.getAttribute("aria-expanded")).toBe("true");
      // The focus on its first item (Word's).
      expect(document.activeElement).toBe(screen.getByRole("button", { name: "B" }));
      // Only the open group's letters work: A is outside it.
      key("a");
      expect(ran).toEqual([]);
      // Escape steps back: the group closes (the focus on its button), its letter works again.
      key("Escape");
      expect(fold.getAttribute("aria-expanded")).toBe("false");
      expect(document.activeElement).toBe(fold);
      key("t");
      expect(fold.getAttribute("aria-expanded")).toBe("true");
      key("c");
      expect(ran).toEqual(["c"]);
      // Escape twice from the group: back to the tabs' letters (T shows the tab again).
      alt();
      key("t");
      key("t");
      key("Escape");
      key("Escape");
      key("t");
      expect(fold.getAttribute("aria-expanded")).toBe("false");
      key("t");
      expect(fold.getAttribute("aria-expanded")).toBe("true");
    });

    it("closes the group a KeyTip opened when Alt is pressed again or the window is left", () => {
      const { fold, alt, open } = keyTipped();
      open();
      alt();
      expect(fold.getAttribute("aria-expanded")).toBe("false");
      expect(document.activeElement).toBe(fold);
      open();
      expect(fold.getAttribute("aria-expanded")).toBe("true");
      fireEvent.blur(window);
      expect(fold.getAttribute("aria-expanded")).toBe("false");
    });

    it("keeps the group a KeyTip opened for the arrow keys, closes it for others", () => {
      const { fold, key, open } = keyTipped();
      open();
      key("ArrowRight");
      expect(fold.getAttribute("aria-expanded")).toBe("true");
      expect(document.activeElement).toBe(screen.getByRole("button", { name: "C" }));
      open();
      key("Tab");
      expect(fold.getAttribute("aria-expanded")).toBe("false");
      expect(document.activeElement).toBe(fold);
    });

    it("keeps a group open when folding it does not narrow the row", () => {
      widths((large) => 500 + 40 * large);
      const editor = createEditor({ document: word });
      const { container } = render(<FoliToolbar editor={editor} tabs={tabs} overflow="menu" />);
      expect(container.querySelector(".foli-toolbar-collapse")).toBeNull();
    });

    it("keeps them large when drawing them small does not narrow the row", () => {
      widths(() => 600);
      const editor = createEditor({ document: word });
      const { container } = render(<FoliToolbar editor={editor} tabs={tabs} overflow="menu" />);
      expect(container.querySelectorAll(".foli-toolbar-large")).toHaveLength(3);
    });
  });
});

describe("a toolbar too narrow, its groups with turns (49.8)", () => {
  afterEach(cleanup);
  // jsdom lays nothing out: 60 px a large button, 30 a small one, 40 a group as one button.
  const widthOf = (bar: Element) =>
    [...bar.querySelectorAll(".foli-toolbar-button")].reduce(
      (sum, b) =>
        sum +
        (b.closest(".foli-toolbar-collapsed-panel") || b.classList.contains("foli-toolbar-more")
          ? 0
          : b.classList.contains("foli-toolbar-collapse")
            ? 40
            : b.classList.contains("foli-toolbar-large")
              ? 60
              : 30),
      0,
    );
  const drawn = (room: number, groups: readonly ToolbarGroup[], width = widthOf) => {
    for (const [name, get] of [
      ["scrollWidth", (e: Element) => width(e)],
      ["clientWidth", () => room],
    ] as const) {
      const before = Object.getOwnPropertyDescriptor(Element.prototype, name);
      Object.defineProperty(Element.prototype, name, {
        configurable: true,
        get(this: Element) {
          return this.classList.contains("foli-toolbar") ? get(this) : 0;
        },
      });
      onTestFinished(() => {
        if (before) Object.defineProperty(Element.prototype, name, before);
      });
    }
    const editor = createEditor({ document: word });
    return render(<FoliToolbar editor={editor} items={groups} overflow="menu" />).container;
  };
  const shape = (room: number, groups: readonly ToolbarGroup[]) => {
    drawn(room, groups);
    const made = groups.map(({ label }) => {
      if (screen.queryByRole("button", { name: label })) return "button";
      const box = screen.getByRole("group", { name: label });
      return box.querySelector(".foli-toolbar-large") ? "large" : "small";
    });
    cleanup();
    return made.join(" ");
  };
  const group = (label: string, shrink?: number): ToolbarGroup => ({
    label,
    shrink,
    items: ["a", "b"].map((key) => ({
      key: `${label}-${key}`,
      label: `${label} ${key}`,
      icon: <svg aria-hidden="true" />,
      size: "large",
      command: () => true,
    })),
  });

  it("stops trying where nothing narrows the row, however many the groups", () => {
    const groups = Array.from({ length: 26 }, (_, i) => group(`G${i}`, i + 1));
    const stuck = vi.spyOn(console, "error").mockImplementation(() => {});
    const row = drawn(100, groups, () => 5000);
    expect(row.querySelectorAll(".foli-toolbar-large")).toHaveLength(52);
    cleanup();
    // Each step narrows it, and there are more of them than React takes updates in a row.
    expect(drawn(100, groups).querySelector(".foli-toolbar-collapse")).not.toBeNull();
    expect(stuck).not.toHaveBeenCalled();
    stuck.mockRestore();
  }, 30_000);

  it("shrinks the first one's buttons, then folds it, before the next one's turn", () => {
    const groups = [group("One", 3), group("Two", 1), group("Three", 2)];
    expect(shape(360, groups)).toBe("large large large");
    expect(shape(359, groups)).toBe("large small large");
    expect(shape(299, groups)).toBe("large button large");
    expect(shape(279, groups)).toBe("large button small");
    expect(shape(219, groups)).toBe("large button button");
    expect(shape(199, groups)).toBe("small button button");
    expect(shape(139, groups)).toBe("button button button");
  });

  it("leaves groups without a turn for last, from the end: all small, then as buttons", () => {
    const groups = [group("One"), group("Two", 1), group("Three")];
    expect(shape(299, groups)).toBe("large button large");
    expect(shape(279, groups)).toBe("large button small");
    expect(shape(219, groups)).toBe("small button small");
    expect(shape(159, groups)).toBe("small button button");
    expect(shape(139, groups)).toBe("button button button");
  });
});
