// @vitest-environment jsdom
import {
  type ControlJSON,
  createDocument,
  createEditor,
  type Editor,
  type FoliDocument,
  type NodeJSON,
  type ProtectionKind,
  parseDocument,
  protectDocument,
  unprotectDocument,
} from "@folijs/core";
import { PROTECTION, protectionEntry } from "@folijs/core/internal";
import { afterEach, describe, expect, it } from "vitest";
import { EditorView } from "./view.js";

const views: EditorView[] = [];
afterEach(() => {
  for (const view of views.splice(0)) view.destroy();
  document.body.replaceChildren();
});

const field = (id: string, value: string): NodeJSON[] => [
  { type: "controlStart", attrs: { id } },
  { type: "text", text: value },
  { type: "controlEnd", attrs: { id } },
];
const TEXT: ControlJSON = { kind: "text" };
const form = (kind: ProtectionKind | null): FoliDocument =>
  parseDocument({
    ...createDocument({
      type: "doc",
      content: [
        {
          type: "paragraph",
          content: [
            { type: "text", text: "Name " },
            ...field("a", "Ann"),
            { type: "text", text: "." },
          ],
        },
        { type: "paragraph", content: [{ type: "text", text: "Town " }, ...field("b", "Vic")] },
      ],
    }),
    controls: {
      a: TEXT,
      b: TEXT,
      ...(kind ? { [PROTECTION]: protectionEntry(kind, null, false) } : {}),
    },
  } as FoliDocument);
function open(kind: ProtectionKind | null): {
  editor: Editor;
  view: EditorView;
  host: HTMLElement;
} {
  const host = document.createElement("div");
  document.body.append(host);
  const editor = createEditor({ document: form(kind) });
  const view = new EditorView(host, editor, {});
  views.push(view);
  return { editor, view, host };
}
const press = (host: HTMLElement, key: string, init: KeyboardEventInit = {}) => {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  host.dispatchEvent(event);
  return event.defaultPrevented;
};
const typed = (host: HTMLElement, data: string) =>
  host.dispatchEvent(
    new InputEvent("beforeinput", {
      inputType: "insertText",
      data,
      bubbles: true,
      cancelable: true,
    }),
  );
const selected = ({ state }: Editor) =>
  state.doc.textBetween(state.selection.from, state.selection.to);

describe("a protected document in its view", () => {
  it("for reading or comments is shown as read-only, and editable again when it stops", async () => {
    for (const kind of ["readOnly", "comments"] as const) {
      const { editor, host } = open(kind);
      expect(host.getAttribute("contenteditable")).toBe("false");
      expect(host.getAttribute("aria-readonly")).toBe("true");
      typed(host, "x");
      expect(editor.state.doc.textContent).toBe("Name Ann.Town Vic");
      await unprotectDocument(editor);
      expect(host.getAttribute("contenteditable")).toBe("true");
      expect(host.hasAttribute("aria-readonly")).toBe(false);
      await protectDocument(editor, kind);
      expect(host.getAttribute("contenteditable")).toBe("false");
    }
  });

  it("stays read-only when the app says so", async () => {
    const { editor, view, host } = open("readOnly");
    view.setOptions({ editable: false });
    await unprotectDocument(editor);
    expect(host.getAttribute("contenteditable")).toBe("false");
    view.setOptions({ editable: true });
    expect(host.getAttribute("contenteditable")).toBe("true");
  });

  it("as a form takes typing in its fields, Tab going round them", () => {
    const { editor, host } = open("forms");
    expect(host.getAttribute("contenteditable")).toBe("true");
    editor.select(2);
    expect(host.getAttribute("inputmode")).toBe("none");
    typed(host, "x");
    expect(editor.state.doc.textContent).toBe("Name Ann.Town Vic");
    expect(press(host, "Tab")).toBe(true);
    expect(selected(editor)).toBe("Ann");
    expect(host.hasAttribute("inputmode")).toBe(false);
    typed(host, "Bea");
    expect(press(host, "Tab")).toBe(true);
    expect(selected(editor)).toBe("Vic");
    typed(host, "Olot");
    expect(editor.state.doc.textContent).toBe("Name Bea.Town Olot");
    press(host, "Tab");
    expect(selected(editor)).toBe("Bea");
    press(host, "Tab", { shiftKey: true });
    expect(selected(editor)).toBe("Olot");
    // No trap: Escape, then Tab goes on.
    press(host, "Escape");
    expect(press(host, "Tab")).toBe(false);
  });

  it("drops what was being composed outside a field when the form is protected", async () => {
    const { editor, host } = open(null);
    editor.select(2);
    host.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
    const text = host.querySelector("p")?.firstChild;
    const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
    const node = (text && walker.nextNode()) as Text;
    node.data = `N漢${node.data.slice(1)}`;
    await protectDocument(editor, "forms");
    host.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }));
    await new Promise((done) => setTimeout(done));
    expect(editor.state.doc.textContent).toBe("Name Ann.Town Vic");
    expect(host.textContent).not.toContain("漢");
  });
});
