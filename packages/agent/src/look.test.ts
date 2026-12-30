import {
  createDocument,
  documentStyles,
  documentTheme,
  setTextColor,
  styleSetAt,
  THEMES,
  trackState,
  undo,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { agentTools, openSession } from "./index.js";

const harbor = THEMES[0] as (typeof THEMES)[number];
const open = (untracked = true) =>
  openSession(
    createDocument({
      type: "doc",
      content: [{ type: "paragraph", content: [{ type: "text", text: "Some text" }] }],
    } as never),
    { author: "Agent", untracked },
  );
const tool = (session: ReturnType<typeof open>) => {
  const found = agentTools(session).find((t) => t.name === "set_look");
  if (!found) throw new Error("no set_look");
  return found;
};

describe("the document's look (55.5)", () => {
  it("sets a theme, a style set and a spacing, untracked, and says so", () => {
    const s = open();
    const before = s.editor.getDocument();
    const done = s.setLook({ theme: "harbor", styleSet: "report", spacing: "airy" });
    expect(done).toMatchObject({
      ok: true,
      untracked: ["the theme", "the style set", "the paragraph spacing"],
    });
    expect(documentTheme(s.editor.state)?.colors).toEqual(harbor.colors);
    // The set's headings, with a spacing that is not the set's: none of them now.
    expect(documentStyles(s.editor.state).some((style) => style.name === "heading 1")).toBe(true);
    expect(styleSetAt(s.editor.state)).toBeNull();
    expect(s.look()).toContain("spacing: before 0 pt, after 9 pt, 1.3 lines");
    // Tracking is on again.
    expect(trackState(s.editor.state)?.on).toBe(true);
    // An undo step each, as when a person sets them.
    for (let i = 0; i < 3; i++) s.editor.run(undo);
    expect(s.editor.getDocument()).toEqual(before);
    s.setLook({ styleSet: "report" });
    expect(s.look()).toContain("styleSet: report");
  });

  it("changes some colors and one font, and keeps the rest", () => {
    const s = open();
    s.setLook({ theme: "harbor" });
    expect(s.setLook({ colors: { accent1: "aa0000" }, fonts: { body: "Arial" } }).ok).toBe(true);
    const theme = documentTheme(s.editor.state);
    expect(theme?.colors).toEqual({ ...harbor.colors, accent1: "AA0000" });
    expect(theme?.fonts).toMatchObject({ major: { latin: "Georgia" }, minor: { latin: "Arial" } });
    expect(s.look()).toContain("colors: its own (dk1 000000");
  });

  it("refuses what is not a look, and everything where only tracked changes are made", () => {
    const s = open();
    const before = s.editor.state;
    for (const change of [
      {},
      { theme: "office" },
      { colors: { accent1: "red" } },
      { colors: { accent9: "FF0000" } },
      { fonts: { heading: "" } },
      { fonts: { title: "Arial" } },
      { styleSet: "none" },
      { spacing: "tight" },
      { spacing: { before: -1, after: 0, lines: 1 } },
      // One part wrong, none made.
      { theme: "harbor", spacing: "tight" },
    ]) {
      const refused = s.setLook(change as never);
      expect(refused, JSON.stringify(change)).toMatchObject({ ok: false, code: "invalid" });
      expect(s.editor.state).toBe(before);
    }
    const tracked = open(false);
    const no = tool(tracked).run({ theme: "harbor" });
    expect(no.isError).toBe(true);
    expect(no.text).toContain("Word cannot track the theme");
    expect(tracked.editor.getDocument().theme).toBeUndefined();
    // What it is now can always be asked.
    expect(tool(tracked).run({}).text).toContain("fonts: its own");
  });

  it("text the agent colored keeps its color", () => {
    const s = open();
    s.editor.select(1, 5);
    s.editor.run(setTextColor("#aa0000"));
    s.setLook({ theme: "harbor" });
    expect(JSON.stringify(s.editor.getDocument().content)).toContain("AA0000");
  });
});
