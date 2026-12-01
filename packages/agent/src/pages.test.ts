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

describe("page_setup headers, footers and notes (43.6)", () => {
  const two = (untracked = false) => {
    const session = open(untracked, "A", "B");
    const [first] = handles(session) as [string];
    expect(session.insertItem(first, { kind: "sectionBreak" }).ok).toBe(true);
    // The first block reads in section 1, the last in section 2.
    const all = handles(session);
    return { session, a: all[0] as string, b: all.at(-1) as string };
  };
  const read = (session: Session) =>
    (session.read({ headers: true }) as { text: string }).text.split("\n");

  it("adds a header where none shows, which the text tools fill as a tracked insertion", async () => {
    const session = open();
    const done = session.pageSetup(null, { header: {}, footer: { variant: "default" } });
    expect(done.ok && done.text).toMatch(/A header added, empty[\s\S]*A footer added/);
    expect(done.ok && done.untracked).toBeUndefined();
    expect(read(session)).toEqual(
      expect.arrayContaining(["header of section 1:", "[h1] Normal: "]),
    );
    expect(session.replaceText("h1", "", "Draft")).toMatchObject({ ok: true });
    // Only an empty paragraph takes find "".
    const full = session.replaceText("h1", "", "More");
    expect(!full.ok && full.message).toMatch(/"" only in an empty paragraph/);
    // One that reads empty, its text deleted as a tracked change, takes it too (43.6 review).
    const other = open();
    const [one] = handles(other) as [string];
    expect(other.comment(one, "Why?")).toMatchObject({ ok: true });
    expect(other.replaceText(one, "One", "")).toMatchObject({ ok: true });
    const filled = other.replaceText(one, "", "Uno");
    expect(filled.ok && filled.text).toBe(`[${one}] Normal, changed, 1 comment: Uno`);
    // Inside the comment's range, after its start.
    const names: string[] = [];
    other.editor.state.doc.firstChild?.forEach((n) => {
      names.push(n.type.name);
    });
    expect(names.slice(0, 2)).toEqual(["commentStart", "text"]);
    // Shown already: said so, nothing added.
    const again = session.pageSetup(null, { header: {} });
    expect(again.ok && again.text).toMatch(/shows a header already/);
    const pkg = await readPackage(await exportDocx(session.document()));
    const parts = pkg.parts
      .filter((p) => /header\d*\.xml$/.test(p.name))
      .map((p) => pkg.text(p.name));
    // As Word records typing in a header while tracking (checked with Word 16).
    expect(parts.join("")).toMatch(/<w:ins [^>]*><w:r><w:t[^>]*>Draft<\/w:t><\/w:r><\/w:ins>/);
  });

  it("turns on a different first page as a tracked change (w:titlePg in w:sectPrChange)", async () => {
    const session = open();
    const refused = session.pageSetup(null, { header: { variant: "first" } });
    expect(!refused.ok && refused.message).toMatch(/shows only with differentFirstPage/);
    const done = session.pageSetup(null, {
      differentFirstPage: true,
      header: { variant: "first" },
    });
    expect(done.ok && done.text).toMatch(
      /tracked change \(differentFirstPage\)[\s\S]*first page header added/,
    );
    expect(sections(session)[0]?.setup.titlePage).toBe(true);
    expect(read(session)).toContain("header of section 1, first page:");
    const out = await xml(session);
    expect(out).toMatch(/<w:titlePg\/>[\s\S]*<w:sectPrChange[\s\S]*<w:titlePg w:val="0"\/>/);
    session.editor.commands.rejectAllChanges();
    expect(sections(session)[0]?.setup.titlePage).toBeFalsy();
  });

  it("on another author's page setup change read from a file, records it as Word does (43.6 review)", async () => {
    const alice = openSession(open().document(), { author: "Alice" });
    expect(alice.pageSetup(null, { margins: { top: 36 } }).ok).toBe(true);
    const { document, package: pkg } = await importDocx(await exportDocx(alice.document()));
    expect(document.section?.change?.previous.ext).toBeTruthy();
    const agent = openSession(document, { author: "Agent" });
    expect(agent.pageSetup(null, { differentFirstPage: true }).ok).toBe(true);
    const out = (await readPackage(await exportDocx(agent.document(), pkg))).text(
      "/word/document.xml",
    );
    const recorded = /<w:sectPrChange([^>]*)>([\s\S]*)<\/w:sectPrChange>/.exec(out ?? "");
    // One change, the setup first recorded kept, under the latest author; the first page off.
    expect(recorded?.[1]).toContain('w:author="Agent"');
    expect(recorded?.[2]).toContain('w:top="1440"');
    expect(recorded?.[2]).toContain('<w:titlePg w:val="0"/>');
  });

  it("on Word's change recording only its margins, leaves what it does not record (43.6 review)", async () => {
    // As Word 16 records a tracked margin change: `w:pgMar` alone, the first page and line
    // numbers on from before tracking.
    const ext =
      '<w:sectPr><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
    const document = {
      ...open().document(),
      schemaVersion: 9 as const,
      section: {
        margins: { top: 720, right: 1440, bottom: 1440, left: 1440 },
        titlePage: true,
        lineNumbers: { countBy: 1 },
        change: {
          id: 7,
          author: "Bob",
          date: "2026-11-30T10:00:00Z",
          previous: { margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 }, ext },
        },
      },
    };
    const session = openSession(document, { author: "Agent" });
    expect(session.pageSetup(null, { margins: { top: 50 } }).ok).toBe(true);
    const recorded = (await xml(session)).match(/<w:sectPrChange[\s\S]*<\/w:sectPrChange>/)?.[0];
    expect(recorded).toContain('w:author="Agent"');
    expect(recorded).not.toMatch(/lnNumType|titlePg/);
    // Then turning the first page off and on again records it as it was before the edit.
    expect(session.pageSetup(null, { differentFirstPage: false }).ok).toBe(true);
    expect(sections(session)[0]?.setup.change?.previous.titlePage).toBe(true);
    // Rejected: the margins back, the first page and line numbers as they were.
    session.editor.commands.rejectAllChanges();
    expect(sections(session)[0]?.setup).toMatchObject({
      titlePage: true,
      lineNumbers: { countBy: 1 },
      margins: { top: 1440 },
    });
  });

  it("links a section's header to the previous one only untracked, and unlinks it as its own copy", () => {
    const tracked = two();
    tracked.session.pageSetup(null, { header: {} });
    const refused = tracked.session.pageSetup(tracked.b, { header: { linked: true } });
    expect(!refused.ok && refused.message).toMatch(/Word cannot track the header linked/);
    const first = tracked.session.pageSetup(tracked.a, { header: { linked: false } });
    expect(!first.ok && first.message).toMatch(/first has no previous one/);
    const own = tracked.session.pageSetup(tracked.b, { header: { linked: false } });
    expect(own.ok && own.text).toMatch(/header of section 2 is its own now/);
    expect(read(tracked.session)).toContain("header of section 2:");

    const allowed = two(true);
    allowed.session.pageSetup(null, { header: {} });
    allowed.session.pageSetup(allowed.b, { header: { linked: false } });
    const linked = allowed.session.pageSetup(allowed.b, { header: { linked: true } });
    expect(linked.ok && linked.untracked).toEqual([
      "the header of section 2 linked to the previous",
    ]);
    expect(read(allowed.session)).toContain("header of sections 1–2:");
  });

  it("sets odd and even pages, note options and converts notes only untracked", async () => {
    const refused = open().pageSetup(null, {
      differentOddEven: true,
      notes: { format: "upperRoman" },
    });
    expect(!refused.ok && refused.message).toMatch(
      /Word cannot track different odd and even pages, the note options/,
    );
    const session = open(true);
    const [one] = handles(session) as [string];
    expect(session.insertItem(one, { kind: "footnote", text: "A note" })).toMatchObject({
      ok: true,
    });
    const done = session.pageSetup(null, {
      differentOddEven: true,
      header: { variant: "even" },
      notes: { format: "upperRoman", restart: "eachSect" },
    });
    expect(done.ok && done.untracked).toEqual(["different odd and even pages", "the note options"]);
    expect(read(session)).toContain("header of section 1, even pages:");
    const settings = await xml(session, "/word/settings.xml");
    expect(settings).toContain("<w:evenAndOddHeaders/>");
    expect(settings).toMatch(/<w:footnotePr>[\s\S]*<w:numFmt w:val="upperRoman"\/>/);
    const converted = session.pageSetup(null, { convertNotes: "endnote" });
    expect(converted.ok && converted.untracked).toEqual(["the notes converted"]);
    expect(converted.ok && converted.text).toMatch(/read with notes again/);
    expect((session.read({ notes: true }) as { text: string }).text).toMatch(
      /^endnote i, in \[b1\]:$/m,
    );
    const same = session.pageSetup(null, { convertNotes: "endnote" });
    expect(same.ok && same.text).toMatch(/Already so, not changed: the notes converted/);
    for (const [setup, why] of [
      [{ notes: { kind: "endnote", position: "pageBottom" } }, /position is docEnd or sectEnd/],
      [{ notes: { restart: "eachSect", start: 3 } }, /restart start at 1/],
      [{ notes: { format: "hebrew" } }, /format is one of/],
      [{ notes: {} }, /say what to change/],
      [{ convertNotes: "both" }, /footnote or endnote/],
      [{ header: { variant: "odd" } }, /default, first or even/],
      [{ footer: { side: 1 } }, /footer has no side/],
      [{ differentFirstPage: "yes" }, /true or false/],
    ] as const) {
      const r = session.pageSetup(null, setup as never);
      expect(!r.ok && r.message, JSON.stringify(setup)).toMatch(why);
    }
  });
});
