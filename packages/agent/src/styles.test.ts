import { type FoliDocument, trackState } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { agentTools, openSession } from "./index.js";

const p = (text: string, style?: string) => ({
  type: "paragraph",
  ...(style ? { attrs: { style } } : {}),
  content: [{ type: "text", text }],
});
const document: FoliDocument = {
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [
    { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
    {
      id: "Heading1",
      type: "paragraph",
      name: "heading 1",
      basedOn: "Normal",
      next: "Normal",
      paragraph: { outlineLevel: 0, keepNext: true },
      run: [{ type: "bold" }, { type: "fontSize", attrs: { value: 32 } }],
    },
    { id: "Own", type: "paragraph", name: "Own", basedOn: "Heading1" },
    { id: "Term", type: "character", name: "Term", run: [{ type: "italic" }] },
  ],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content: [p("Title", "Heading1"), p("Some text"), p("Mine", "Own")] },
};
const open = (untracked = true) => openSession(document, { author: "Agent", untracked });
const styleOf = (s: ReturnType<typeof open>, name: string) =>
  s.editor.getDocument().styles.find((style) => style.name === name);
const shown = (s: ReturnType<typeof open>) => {
  const read = s.read();
  return read.ok ? read.text : read.message;
};
const said = (result: { ok: boolean; message?: string }) => (result.ok ? "" : result.message);

describe("styles (50.8)", () => {
  it("changes a style as format_text and format_paragraph would, in one undo step", () => {
    const s = open();
    const before = s.editor.getDocument();
    const done = s.editStyle("Heading 1", {
      text: { size: 20, color: "#1f3864", bold: false },
      paragraph: { align: "center", spaceBefore: 24 },
    });
    expect(done).toMatchObject({ ok: true, blocks: [], untracked: ['the style "heading 1"'] });
    expect(styleOf(s, "heading 1")).toMatchObject({
      paragraph: {
        outlineLevel: 0,
        keepNext: true,
        justification: "center",
        spacing: { before: 480 },
      },
    });
    expect(styleOf(s, "heading 1")?.run).toEqual(
      expect.arrayContaining([
        { type: "fontSize", attrs: { value: 40, complexScript: 40 } },
        { type: "color", attrs: { value: "1F3864" } },
      ]),
    );
    expect(JSON.stringify(styleOf(s, "heading 1")?.run)).not.toContain('"bold"');
    // Tracking stays on, and the text has no formatting of its own for it.
    expect(trackState(s.editor.state)?.on).toBe(true);
    expect(s.editor.getDocument().content).toEqual(before.content);
    s.editor.commands.undo();
    expect(s.editor.getDocument()).toEqual(before);
  });

  it("makes one to put text in, renames it, deletes it", () => {
    const s = open();
    expect(
      s.editStyle("Callout", {
        create: true,
        basedOn: "Own",
        next: "Normal",
        text: { italic: true },
      }).ok,
    ).toBe(true);
    expect(styleOf(s, "Callout")).toMatchObject({ basedOn: "Own", next: "Normal" });
    s.read();
    expect(s.setStyle("b2", "Callout").ok).toBe(true);
    // Text alone too, as Word's New Style makes one.
    expect(s.formatText("b1", { style: "Callout" }).ok).toBe(true);
    expect(s.editStyle("Callout", { rename: "Note" }).ok).toBe(true);
    expect(shown(s)).toContain("[b2] Note");
    expect(s.editStyle("note", { delete: true }).ok).toBe(true);
    expect(s.styles()).not.toContain("Note");
    expect(shown(s)).toContain("Some text");
  });

  it("puts text in a character style, tracked, and takes it out", () => {
    const s = open(false);
    s.read();
    expect(s.formatText("b2", { style: "term" }, { on: "text" }).ok).toBe(true);
    expect(JSON.stringify(s.editor.getDocument().content)).toContain(
      '"characterStyle","attrs":{"id":"Term"}',
    );
    expect(JSON.stringify(s.editor.getDocument().content)).toContain("formatChange");
    s.formatText("b2", { style: null });
    expect(JSON.stringify(s.editor.getDocument().content)).not.toContain(
      '"marks":[{"type":"characterStyle"',
    );
    expect(said(s.formatText("b2", { style: "Own" }))).toMatch(/whole paragraphs.*set_style/);
    expect(said(s.formatText("b2", { style: "Nope" }))).toMatch(/no style "Nope". The styles are:/);
  });

  it("refuses in words, and changes nothing", () => {
    const tracked = open(false);
    expect(said(tracked.editStyle("Own", { text: { bold: true } }))).toMatch(
      /^Word cannot track the style "Own" changed.*--untracked/,
    );
    const s = open();
    const before = s.editor.getDocument();
    const refused: [string, unknown, RegExp][] = [
      ["Nope", { text: { bold: true } }, /no style "Nope"/],
      ["Own", {}, /Nothing to change/],
      ["Own", { colour: "red" }, /no "colour": it takes create/],
      ["Own", { delete: true, rename: "x" }, /goes alone/],
      ["Heading 1", { delete: true }, /Word's own/],
      ["Heading 1", { rename: "Big" }, /Word's own/],
      ["Heading 1", { basedOn: "Own" }, /based on itself/],
      ["Own", { basedOn: "Term" }, /no paragraph style "Term"/],
      ["Own", { rename: "heading 1" }, /has that name|Word's own/],
      ["Own", { rename: "a;b" }, /semicolons/],
      ["Own", { rename: 5 }, /rename is the style's new name/],
      ["Own", { basedOn: 5 }, /by its name, a string/],
      ["Own", { next: {} }, /by its name, a string/],
      ["Own", { create: true }, /has that name/],
      ["Own", { type: "character" }, /keeps its type/],
      ["Own", { text: { size: -3 } }, /size is in points/],
      ["Own", { text: { link: "https://example.com" } }, /no link/],
      ["Own", { paragraph: { list: "bullet" } }, /numbering cannot be set yet/],
      ["Own", { paragraph: { align: "middle" } }, /align is/],
      ["Term", { paragraph: { align: "center" } }, /no paragraph formatting/],
    ];
    for (const [name, change, why] of refused)
      expect(said(s.editStyle(name, change as never)), JSON.stringify(change)).toMatch(why);
    expect(said(s.editStyle(3 as never, { create: true }))).toMatch(/needs a name/);
    expect(s.editor.getDocument()).toEqual(before);
    expect(s.editStyle("Own", { gallery: false })).toMatchObject({ ok: true });
  });

  it("lists every style with its base, use and look", () => {
    const tools = new Map(agentTools(open()).map((t) => [t.name, t]));
    const lines = tools.get("list_styles")?.run({ details: true }).text.split("\n") ?? [];
    expect(lines).toContain(
      "heading 1: paragraph, based on Normal, then Normal, in use, 16 pt bold",
    );
    expect(lines.find((l) => l.startsWith("Term:"))).toMatch(/^Term: character.*not used.*italic/);
    expect(tools.get("list_styles")?.run().text).not.toContain("Term");
    const done = tools.get("edit_style")?.run({ name: "Own", text: { bold: false } });
    expect(done?.isError).toBeUndefined();
    expect(done?.text).toContain("Untracked");
  });
});
