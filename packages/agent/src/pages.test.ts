import {
  createDocument,
  documentProperties,
  documentSections,
  pageColorOf,
  trackState,
} from "@folijs/core";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession, type Session, toolsFor } from "./index.js";

const PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEUlEQVR42mP8z8DwnwEIGGEMAD0rA/0nYSgAAAAAAElFTkSuQmCC",
  ),
  (c) => c.charCodeAt(0),
);

const open = (untracked = false, ...texts: string[]) =>
  openSession(
    createDocument({
      type: "doc",
      content: (texts.length ? texts : ["One", "Two"]).map((text) => ({
        type: "paragraph",
        content: [{ type: "text", text }],
      })),
    }),
    { author: "Agent", untracked },
  );
const handles = (session: Session) =>
  (session.read() as { blocks: { handle: string }[] }).blocks.map((b) => b.handle);
const sections = (session: Session) => documentSections(session.editor.state);
const xml = async (session: Session, part = "/word/document.xml") =>
  (await readPackage(await exportDocx(session.document()))).text(part) ?? "";

describe("page_setup (43.3)", () => {
  it("changes a section's page as one tracked change Word reads (w:sectPrChange)", async () => {
    const session = open();
    const done = session.pageSetup(null, {
      margins: { top: 36, left: 54 },
      size: "a4",
      orientation: "landscape",
      columns: { count: 2, separator: true },
      lineNumbers: { restart: "newPage" },
      pageBorders: { color: "FF0000" },
    });
    expect(done.ok).toBe(true);
    if (!done.ok) return;
    expect(done.untracked).toBeUndefined();
    expect(done.text).toMatch(/tracked change \(margins, orientation, size, columns/);
    const setup = sections(session)[0]?.setup;
    expect(setup?.pageSize).toEqual({ width: 16_838, height: 11_906, orientation: "landscape" });
    expect(setup?.margins).toMatchObject({ top: 720, left: 1080 });
    expect(setup?.columns).toMatchObject({ count: 2, separator: true });
    expect(setup?.lineNumbers).toEqual({ countBy: 1, restart: "newPage" });
    expect(setup?.pageBorders?.top).toMatchObject({ style: "single", size: 4, color: "FF0000" });
    expect(setup?.change?.author).toBe("Agent");
    const out = await xml(session);
    expect(out).toContain("<w:sectPrChange");
    expect(out).toMatch(/<w:pgSz [^>]*w:orient="landscape"/);
    expect(out).toContain("<w:pgBorders");
    // Rejecting it gives the page back.
    session.editor.commands.rejectAllChanges();
    expect(sections(session)[0]?.setup.pageSize?.orientation).not.toBe("landscape");
    const again = (await importDocx(await exportDocx(session.document()))).document;
    expect(again.section?.columns?.count ?? 1).toBe(1);
  });

  it("changes the section a block is in, starts it, and removes its break, tracked", () => {
    const session = open(false, "A", "B", "C");
    const [a, b] = handles(session) as [string, string];
    expect(session.insertItem(a, { kind: "sectionBreak" }).ok).toBe(true);
    expect(sections(session)).toHaveLength(2);
    const second = session.pageSetup(b, { start: "continuous", margins: { bottom: 18 } });
    expect(second.ok && second.text).toMatch(/section 2 of 2/);
    expect(sections(session)[1]?.setup).toMatchObject({ type: "continuous" });
    expect(sections(session)[0]?.setup.margins?.bottom).not.toBe(360);
    const removed = session.pageSetup(a, { removeBreak: true });
    expect(removed.ok && removed.text).toMatch(/Section break removed/);
    // Tracked: the mark is deleted, not gone, until a person accepts it.
    session.editor.commands.acceptAllChanges();
    expect(sections(session)).toHaveLength(1);
  });

  it("refuses what Word cannot track by default, naming the option, and changes nothing", () => {
    const session = open();
    const before = session.document();
    const refused = session.pageSetup(null, { pageColor: "FFF2CC", margins: { top: 36 } });
    expect(refused).toMatchObject({ ok: false, code: "refused" });
    expect(!refused.ok && refused.message).toMatch(/Word cannot track the page color.*--untracked/);
    expect(session.document()).toEqual(before);
    const tool = agentTools(session).find((t) => t.name === "page_setup");
    expect(tool?.description).toMatch(/refuses what Word cannot track/);
    expect(tool?.run({ hyphenation: true })).toMatchObject({ isError: true });
  });

  it("with untracked, makes the document's settings untracked and lists them", async () => {
    const session = open(true);
    expect(session.untracked).toBe(true);
    const done = session.pageSetup(null, {
      margins: { top: 36 },
      mirrorMargins: true,
      hyphenation: true,
      defaultTabStop: 18,
      pageColor: "FFF2CC",
      watermark: { text: "DRAFT" },
      properties: { title: "Offer", author: "Ada", comments: "Signed" },
    });
    expect(done.ok).toBe(true);
    if (!done.ok) return;
    expect(done.untracked).toEqual([
      "mirrored margins",
      "hyphenation",
      "the default tab stops",
      "the page color",
      "the watermark",
      "the document's properties",
    ]);
    expect(done.text).toMatch(/Untracked, as Word cannot track it.*the page color/);
    const { state } = session.editor;
    expect(pageColorOf(state)).toBe("FFF2CC");
    expect(documentProperties(state)).toMatchObject({
      title: "Offer",
      creator: "Ada",
      description: "Signed",
    });
    // Tracking is on again, and only the margins are a tracked change.
    expect(session.editor.commands.rejectAllChanges()).toBe(true);
    expect(pageColorOf(session.editor.state)).toBe("FFF2CC");
    const settings = await xml(session, "/word/settings.xml");
    expect(settings).toContain("<w:mirrorMargins/>");
    expect(settings).toContain("<w:autoHyphenation/>");
    expect(settings).toContain('<w:defaultTabStop w:val="360"/>');
    // The document's own track setting untouched: the session's switch is its own.
    expect(settings).not.toContain("trackRevisions");
    expect(trackState(session.editor.state)?.on).toBe(true);
    // A tracked edit after it is tracked as before.
    const [one] = handles(session) as [string];
    expect(session.replaceText(one, "One", "Uno").ok).toBe(true);
    expect(await xml(session)).toContain("<w:ins ");
    // Already so: said, not listed.
    const again = session.pageSetup(null, { pageColor: "FFF2CC" });
    expect(again.ok && again.text).toMatch(/Already so/);
    expect(again.ok && again.untracked).toBeUndefined();
  });

  it("sets a picture watermark from a path through the tool, and removes it", () => {
    const session = open(true);
    const tools = agentTools(session, { picture: () => ({ ok: true, data: PNG }) });
    const tool = tools.find((t) => t.name === "page_setup");
    expect(tool?.description).toMatch(/makes what Word cannot track untracked/);
    const set = tool?.run({ watermark: { picture: "logo.png" } });
    expect(set?.isError).toBeUndefined();
    expect(set?.text).toMatch(/the watermark/);
    expect(tool?.run({ watermark: null })?.text).toMatch(/Untracked.*the watermark/);
  });

  it("refuses what does not fit, and a rollback leaves nothing", () => {
    const session = open(true);
    const [one] = handles(session) as [string];
    for (const [setup, why] of [
      [{}, /Say what to change/],
      [{ size: "b9" }, /size is one of/],
      [{ margins: { top: 2000 } }, /0 to 1584/],
      [{ margins: { top: 700, bottom: 700 } }, /no room for text/],
      [{ removeBreak: true }, /needs the handle/],
      [{ properties: { owner: "x" } }, /properties are title/],
      // The margins first, then the color: all or nothing.
      [{ margins: { top: 10 }, pageColor: "red" }, /RRGGBB/],
    ] as const) {
      const before = session.document();
      const refused = session.pageSetup(null, setup as never);
      expect(refused.ok, JSON.stringify(setup)).toBe(false);
      expect(!refused.ok && refused.message).toMatch(why);
      expect(session.document()).toEqual(before);
    }
    expect(session.pageSetup(one, { removeBreak: true })).toMatchObject({ ok: false });
  });

  it("refuses what Word cannot hold or the document refuses, and the save still works (43.3 review)", async () => {
    const session = open(true);
    for (const [setup, why] of [
      [{ watermark: { text: "DR\u0001AFT" } }, /character Word cannot hold/],
      [{ watermark: { text: "DRAFT", font: 5 } }, /font's name/],
      [{ watermark: { text: "DRAFT", font: "x".repeat(1_000_000) } }, /font's name/],
      [{ properties: { title: "a\u0001b" } }, /character Word cannot hold/],
      [{ properties: { title: "a\ud800b" } }, /character Word cannot hold/],
      [{ pageBorders: { style: "foo" } }, /line style/],
      [{ pageBorders: { style: "apples" } }, /art borders/],
    ] as const) {
      const refused = session.pageSetup(null, setup as never);
      expect(refused.ok, JSON.stringify(setup).slice(0, 80)).toBe(false);
      expect(!refused.ok && refused.message).toMatch(why);
    }
    // A value the document already has is said so; one core refuses is a refusal, not "so".
    expect(session.pageSetup(null, { hyphenation: false })).toMatchObject({ ok: true });
    expect(session.pageSetup(null, { properties: { title: "  " } })).toMatchObject({ ok: true });
    await exportDocx(session.document());
  });

  it("is in toolsFor's list, with the session's word on untracked edits", () => {
    const names = toolsFor({ reviewing: false }).map((t) => t.name);
    expect(names).toContain("page_setup");
    const off = toolsFor({ reviewing: false }).find((t) => t.name === "page_setup");
    const on = toolsFor({ reviewing: false, untracked: true }).find((t) => t.name === "page_setup");
    expect(off?.description).not.toBe(on?.description);
  });
});
