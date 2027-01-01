// @vitest-environment jsdom
import {
  commentsPaneShown,
  createDocument,
  documentProtection,
  type FoliDocument,
  type ProtectionKind,
  parseDocument,
  protectDocument,
  toggleRestrictPane,
  trackState,
} from "@folijs/core";
import { PROTECTION, protectionEntry } from "@folijs/core/internal";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { createRef } from "react";
import { afterEach, describe, expect, it } from "vitest";
import {
  FoliContextMenu,
  FoliEditor,
  type FoliEditorHandle,
  type FoliEditorProps,
  wordRibbonTabs,
} from "./index.js";

afterEach(cleanup);

const form = (kind: ProtectionKind | null): FoliDocument =>
  parseDocument({
    ...createDocument({
      type: "doc",
      content: [
        {
          type: "paragraph",
          content: [
            { type: "text", text: "Name " },
            { type: "controlStart", attrs: { id: "a" } },
            { type: "text", text: "Ann" },
            { type: "controlEnd", attrs: { id: "a" } },
          ],
        },
      ],
    }),
    controls: {
      a: { kind: "text" },
      ...(kind ? { [PROTECTION]: protectionEntry(kind, null, false) } : {}),
    },
  } as FoliDocument);

function open(kind: ProtectionKind | null, props: Partial<FoliEditorProps> = {}) {
  const ref = createRef<FoliEditorHandle>();
  render(
    <FoliEditor
      ref={ref}
      initialContent={form(kind)}
      statusBar
      contextMenu
      toolbar={wordRibbonTabs}
      {...props}
    />,
  );
  return (ref.current as FoliEditorHandle).editor;
}
const tab = (name: string) => fireEvent.click(screen.getByRole("tab", { name }));
const ribbon = () => screen.getAllByRole("toolbar").at(-1) as HTMLElement;
const button = (name: string) => within(ribbon()).getByRole("button", { name });
const off = (name: string) => button(name).getAttribute("aria-disabled") === "true";

describe("a protected document's toolbar", () => {
  it("turns off what a read-only document refuses, and says why", () => {
    const editor = open("readOnly");
    tab("Home");
    expect(off("Bold")).toBe(true);
    expect(button("Bold").title).toBe("Bold. This document is protected: it can only be read.");
    fireEvent.click(button("Bold"));
    tab("Review");
    for (const name of ["New comment", "Track changes", "Spelling"]) expect(off(name)).toBe(true);
    expect(off("Restrict Editing")).toBe(false);
    tab("View");
    expect(off("Ruler")).toBe(false);
    expect(editor.dirty).toBe(false);
    expect(screen.getByRole("button", { name: "Protected" })).toBeTruthy();
  });

  it("leaves commenting on for comments", () => {
    const editor = open("comments");
    act(() => editor.select(1, 4));
    tab("Review");
    expect(off("New comment")).toBe(false);
    fireEvent.click(button("New comment"));
    expect(editor.getDocument().comments).toHaveLength(1);
    tab("Insert");
    expect(off("Page break")).toBe(true);
    expect(commentsPaneShown(editor.state)).toBe(true);
  });

  it("keeps tracking on, and accepting and rejecting off", () => {
    const editor = open("trackedChanges");
    act(() => {
      editor.select(1);
      editor.commands.insertText("X");
    });
    tab("Review");
    for (const name of ["Track changes", "Accept", "Reject"]) expect(off(name)).toBe(true);
    const status = screen.getByRole("button", { name: "Track changes: on" });
    expect(status.getAttribute("aria-disabled")).toBe("true");
    fireEvent.click(status);
    expect(trackState(editor.state)?.on).toBe(true);
    tab("Home");
    expect(off("Bold")).toBe(false);
  });

  it("offers a form's formatting in its fields only, and says why an edit is refused", async () => {
    const editor = open("forms");
    tab("Home");
    act(() => editor.select(2));
    expect(off("Bold")).toBe(true);
    act(() => void editor.commands.insertText("X"));
    expect((await screen.findByText(/only its form fields/)).getAttribute("role")).toBe("status");
    act(() => editor.select(8));
    expect(off("Bold")).toBe(false);
    // Not the paragraph, which is more than the field.
    expect([off("Center"), off("Bulleted list"), off("Italic")]).toEqual([true, true, false]);
    tab("Layout");
    expect(off("Margins")).toBe(true);
  });

  it("formats whole paragraphs in a field that has them", () => {
    const whole = form("forms");
    const [line] = (whole.content as { content: { content: object[] }[] }).content;
    const [, , text] = (line as { content: object[] }).content;
    const content = {
      type: "doc",
      content: [{ type: "paragraph", attrs: { controls: ["a"] }, content: [text] }],
    };
    const controls = { ...whole.controls, a: { kind: "richText" } };
    const initialContent = parseDocument({ ...whole, content, controls } as FoliDocument);
    const editor = open("forms", { initialContent });
    tab("Home");
    act(() => editor.select(2));
    expect(off("Center")).toBe(false);
    fireEvent.click(button("Center"));
    expect(JSON.stringify(editor.getDocument().content)).toContain('"center"');
    tab("Insert");
    expect(off("Table")).toBe(true);
  });

  it("offers no comment in a form's context menu, whatever the app lets one do", () => {
    const editor = open("forms", { commentOnly: true });
    act(() => editor.select(7, 9));
    render(<FoliContextMenu editor={editor} commentOnly at={{ x: 1, y: 1 }} onClose={() => {}} />);
    expect(screen.getAllByRole("menuitem").map((i) => i.textContent)).toEqual(["Copy"]);
  });
});

describe("Restrict Editing", () => {
  const pane = () => screen.getByRole("region", { name: "Restrict Editing" });

  it("starts protection with a password, keeps the focus, and stops with it alone", async () => {
    const editor = open(null);
    tab("Review");
    fireEvent.click(button("Restrict Editing"));
    fireEvent.click(within(pane()).getByLabelText("Filling in forms"));
    const password = within(pane()).getByLabelText<HTMLInputElement>("Password (optional)");
    const again = within(pane()).getByLabelText<HTMLInputElement>("Password again");
    password.value = "pw";
    fireEvent.click(within(pane()).getByRole("button", { name: "Start protection" }));
    expect(within(pane()).getByRole("alert").textContent).toBe("The passwords are not the same.");
    expect(documentProtection(editor.state)).toBeNull();
    again.value = "pw";
    const start = within(pane()).getByRole("button", { name: "Start protection" });
    start.focus();
    fireEvent.click(start);
    await waitFor(() => expect(documentProtection(editor.state)?.kind).toBe("forms"), {
      timeout: 15_000,
    });
    const field = within(pane()).getByLabelText<HTMLInputElement>("Password");
    expect(document.activeElement).toBe(field);
    const stop = () =>
      fireEvent.click(within(pane()).getByRole("button", { name: "Stop protection" }));
    field.value = "no";
    stop();
    await waitFor(
      () =>
        expect(within(pane()).getByRole("alert").textContent).toBe("The password is incorrect."),
      { timeout: 15_000 },
    );
    expect(field.value).toBe("");
    field.value = "pw";
    stop();
    await waitFor(() => expect(documentProtection(editor.state)).toBeNull(), { timeout: 15_000 });
    expect(within(pane()).getByLabelText("No changes (read only)")).toBeTruthy();
  }, 50_000);

  it("is the document's owner's: not in an app's own read-only or comment-only editor", () => {
    const editor = open("forms", { readOnly: true });
    act(() => void editor.run(toggleRestrictPane));
    expect(screen.queryByRole("region", { name: "Restrict Editing" })).toBeNull();
    // Said in the status bar, where nothing can be opened from it.
    expect(screen.getByText("Protected").tagName).toBe("SPAN");
  });

  it("leaves the focus in the document when a wrong password is found out", async () => {
    const editor = open(null);
    await act(async () => void (await protectDocument(editor, "trackedChanges", "pw")));
    act(() => void editor.run(toggleRestrictPane));
    const field = within(pane()).getByLabelText<HTMLInputElement>("Password");
    field.value = "no";
    fireEvent.click(within(pane()).getByRole("button", { name: "Stop protection" }));
    const page = screen.getByRole("textbox", { name: "Document" });
    act(() => page.focus());
    await waitFor(() => within(pane()).getByRole("alert"), { timeout: 15_000 });
    expect(document.activeElement).toBe(page);
  }, 50_000);

  it("is not followed by an app that says so, and stays in the document", () => {
    const editor = open("readOnly", { protection: "ignore" });
    expect(editor.commands.insertText("x")).toBe(true);
    tab("Home");
    expect(off("Bold")).toBe(false);
    expect(editor.getDocument().controls?.[PROTECTION]).toBeDefined();
  });
});
