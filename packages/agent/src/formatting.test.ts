import { createDocument, trackedChanges } from "@folijs/core";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { openSession } from "./index.js";

const open = (text: string) =>
  openSession(
    createDocument({
      type: "doc",
      content: [{ type: "paragraph", content: [{ type: "text", text }] }],
    }),
    { author: "Agent" },
  );
const first = (session: ReturnType<typeof open>) => {
  const read = session.read();
  if (!read.ok) throw new Error(read.message);
  return read.blocks[0]?.handle as string;
};

describe("text formatting (23.4)", () => {
  it("formats text in a paragraph as a tracked formatting change, and read shows it", async () => {
    const session = open("Total due: 40 pounds. Total paid: 0.");
    const handle = first(session);
    const done = session.formatText(
      handle,
      { bold: true, color: "1F3864", size: 14 },
      { on: "Total", all: true },
    );
    expect(done.ok).toBe(true);
    expect(trackedChanges(session.editor.state.doc).every((c) => c.kind === "formatting")).toBe(
      true,
    );
    const read = session.read({ formatting: true });
    expect(read.ok && read.text).toMatch(
      /\n +formatting: bold, 14 pt, color 1F3864: "Total"; bold, 14 pt, color 1F3864: "Total"$/,
    );
    // Read without asking: no formatting line.
    expect((session.read() as { text: string }).text).not.toContain("formatting:");
    // Through .docx: the same.
    const again = openSession((await importDocx(await exportDocx(session.document()))).document, {
      author: "A",
    });
    expect((again.read({ formatting: true }) as { text: string }).text).toMatch(
      /bold, 14 pt, color 1F3864: "Total"/,
    );
    session.editor.commands.rejectAllChanges();
    expect((session.read({ formatting: true }) as { text: string }).text).not.toContain(
      "formatting:",
    );
  });

  it("takes bold off, highlights, links, and refuses what it cannot do", () => {
    const session = open("Read the site now");
    const handle = first(session);
    expect(session.formatText(handle, { bold: true }).ok).toBe(true);
    expect(session.formatText(handle, { bold: false }, { on: "site" }).ok).toBe(true);
    expect(session.formatText(handle, { highlight: "yellow" }, { on: "now" }).ok).toBe(true);
    expect(session.formatText(handle, { link: "example.com" }, { on: "site" }).ok).toBe(true);
    const text = (session.read({ formatting: true }) as { text: string }).text;
    expect(text).toMatch(/link "https:\/\/example\.com"/);
    expect(text).toMatch(/highlight yellow/);
    const refusals = [
      session.formatText(handle, {}),
      session.formatText(handle, { bold: "yes" } as never),
      session.formatText(handle, { color: "blue" }),
      session.formatText(handle, { highlight: "mauve" }),
      session.formatText(handle, { link: "javascript:alert(1)" }),
      session.formatText(handle, { glow: true } as never),
      session.formatText(handle, { bold: true }, { on: "absent" }),
    ];
    expect(refusals.map((r) => r.ok)).toEqual([false, false, false, false, false, false, false]);
  });
});

/** The main document part of the session's document exported to .docx. */
const documentXml = async (session: ReturnType<typeof open>) => {
  const pkg = await readPackage(await exportDocx(session.document()));
  return pkg.text(pkg.mainDocument);
};

describe("the Font dialog's options (43.2)", () => {
  it("sets effects, script, spacing, position, language and proofing as Word's rPrChange", async () => {
    const session = open("H2O and x2 in English");
    const handle = first(session);
    const done = [
      session.formatText(handle, { script: "subscript" }, { on: "2", all: true }),
      session.formatText(
        handle,
        { underline: "double", doubleStrike: true, smallCaps: true, hidden: true },
        { on: "and" },
      ),
      session.formatText(handle, { caps: true, spacing: 2, position: -3 }, { on: "in" }),
      session.formatText(handle, { language: "fr-FR", noProof: true }, { on: "English" }),
    ];
    expect(done.map((d) => d.ok)).toEqual([true, true, true, true]);
    expect(trackedChanges(session.editor.state.doc).every((c) => c.kind === "formatting")).toBe(
      true,
    );
    const text = (session.read({ formatting: true }) as { text: string }).text;
    expect(text).toContain('subscript: "2"');
    expect(text).toContain('underlined double, double strike, small caps, hidden: "and"');
    expect(text).toContain('all caps, spacing 2 pt, position -3 pt: "in"');
    expect(text).toContain('no proofing, language fr-FR: "English"');
    const xml = await documentXml(session);
    expect(xml).toMatch(/<w:rPrChange [^>]*w:author="Agent"/);
    for (const element of [
      '<w:vertAlign w:val="subscript"/>',
      '<w:u w:val="double"/>',
      "<w:dstrike/>",
      "<w:smallCaps/>",
      "<w:vanish/>",
      "<w:caps/>",
      '<w:spacing w:val="40"/>',
      '<w:position w:val="-6"/>',
      '<w:lang w:val="fr-FR"/>',
      "<w:noProof/>",
    ])
      expect(xml).toContain(element);
    session.editor.commands.rejectAllChanges();
    expect((session.read({ formatting: true }) as { text: string }).text).not.toContain(
      "formatting:",
    );
  });

  it("changes case as a deletion and an insertion, and clears formatting", () => {
    const session = open("make this loud");
    const handle = first(session);
    expect(session.formatText(handle, { bold: true, italic: true }, { on: "this" }).ok).toBe(true);
    expect(session.formatText(handle, { case: "upper" }, { on: "loud" }).ok).toBe(true);
    expect(trackedChanges(session.editor.state.doc).map((c) => c.kind)).toEqual(
      expect.arrayContaining(["deletion", "insertion"]),
    );
    expect((session.read() as { blocks: { text: string }[] }).blocks[0]?.text).toBe(
      "make this LOUD",
    );
    expect(session.formatText(handle, { clear: true }, { on: "this" }).ok).toBe(true);
    expect((session.read({ formatting: true }) as { text: string }).text).not.toMatch(
      /bold|italic/,
    );
  });

  it("refuses options given wrong", () => {
    const session = open("x y");
    const handle = first(session);
    for (const format of [
      { underline: "zigzag" },
      { script: "up" },
      { spacing: 2000 },
      { position: "1" },
      { case: "shout" },
      { case: "upper", link: "https://example.com" },
      { clear: false },
      { language: "not a tag" },
      { noProof: "yes" },
      { caps: 1 },
    ])
      expect(session.formatText(handle, format as never).ok).toBe(false);
  });
});
