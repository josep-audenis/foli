import { readFileSync } from "node:fs";
import { createDocument, trackedChanges } from "@folijs/core";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession, type Session } from "./index.js";

const open = (...texts: string[]) =>
  openSession(
    createDocument({
      type: "doc",
      content: texts.map((text) => ({ type: "paragraph", content: [{ type: "text", text }] })),
    }),
    { author: "Agent" },
  );
const handles = (session: Session) =>
  (session.read() as { blocks: { handle: string }[] }).blocks.map((b) => b.handle);
const text = (session: Session) => (session.read({ formatting: true }) as { text: string }).text;

describe("paragraph formatting and lists (23.5)", () => {
  it("aligns and spaces paragraphs as tracked formatting changes; read shows it", async () => {
    const session = open("Title", "Body");
    const [title] = handles(session);
    const done = session.formatParagraphs(title as string, {
      align: "center",
      spaceAfter: 12,
      lineSpacing: 2,
    });
    expect(done.ok).toBe(true);
    expect(trackedChanges(session.editor.state.doc).map((c) => c.kind)).toEqual([
      "paragraphFormatting",
    ]);
    expect(text(session)).toMatch(
      /formatting: paragraph centered, line spacing 2, space after 12 pt/,
    );
    const again = openSession((await importDocx(await exportDocx(session.document()))).document, {
      author: "A",
    });
    expect(text(again)).toMatch(/paragraph centered/);
    session.editor.commands.rejectAllChanges();
    expect(text(session)).not.toMatch(/centered/);
  });

  it("makes paragraphs next to each other one list, takes a level deeper, and off again", () => {
    const session = open("Intro", "One", "Two", "Three");
    const [, one, two, three] = handles(session) as [string, string, string, string];
    expect(session.formatParagraphs([one, two, three], { list: "numbered" }).ok).toBe(true);
    const numbers = () =>
      (session.read() as { blocks: { number?: string }[] }).blocks.map((b) => b.number ?? "");
    expect(numbers()).toEqual(["", "1.", "2.", "3."]);
    expect(session.formatParagraphs(two, { indent: "more" }).ok).toBe(true);
    expect(numbers()[2]).not.toBe("2.");
    expect(session.formatParagraphs([one, two, three], { list: null }).ok).toBe(true);
    expect(numbers()).toEqual(["", "", "", ""]);
    expect(session.formatParagraphs(one, { list: "bullet" }).ok).toBe(true);
    expect(numbers()[1]).not.toBe("");
  });

  it("refuses what it cannot do, through the tool too", () => {
    const session = open("x");
    const [x] = handles(session) as [string];
    for (const format of [
      {},
      { align: "middle" },
      { lineSpacing: 0 },
      { spaceAfter: -1 },
      { indent: 2 },
      { list: "roman" },
      { bold: true },
    ])
      expect(session.formatParagraphs(x, format as never).ok).toBe(false);
    expect(session.formatParagraphs([], { align: "center" }).ok).toBe(false);
    const tool = agentTools(session).find((t) => t.name === "format_paragraph");
    expect(tool?.run({ handles: [x], format: { align: "right" } }).isError).toBeUndefined();
    expect(tool?.run({ handles: [x], format: { align: "up" } }).isError).toBe(true);
  });

  it("takes numbering off paragraphs in two lists or partly numbered (23.5 review)", () => {
    const session = open("One", "Two", "Dot", "Plain");
    const [one, two, dot, plain] = handles(session) as [string, string, string, string];
    session.formatParagraphs([one, two], { list: "numbered" });
    session.formatParagraphs(dot, { list: "bullet" });
    expect(session.formatParagraphs([one, two, dot, plain], { list: null }).ok).toBe(true);
    const numbers = (session.read() as { blocks: { number?: string }[] }).blocks.map(
      (b) => b.number ?? "",
    );
    expect(numbers).toEqual(["", "", "", ""]);
  });

  it("refuses a paragraph in a locked content control, changing nothing (23.5 review)", async () => {
    const bytes = readFileSync(
      new URL("../../../corpus/word/03-offer-letter-template.docx", import.meta.url),
    );
    const { document } = await importDocx(new Uint8Array(bytes));
    const locked = {
      ...document,
      controls: Object.fromEntries(
        Object.entries(document.controls ?? {}).map(([id, c]) => [
          id,
          { ...c, lock: "contentLocked" },
        ]),
      ),
    };
    const session = openSession(locked as typeof document, { author: "Agent" });
    const read = session.read() as { blocks: { handle: string; text: string }[] };
    const inside = read.blocks.find((b) => /\[empty: /.test(b.text))?.handle as string;
    const outside = read.blocks.find((b) => b.text && !/\[|«/.test(b.text))?.handle as string;
    const before = session.editor.state.doc;
    const refused = session.formatParagraphs([inside, outside], { align: "center" });
    expect(refused.ok || refused.message).toMatch(/locked content control/);
    expect(session.editor.state.doc).toBe(before);
  });

  it("says which paragraphs a command left as they were", () => {
    const session = open("a", "b");
    const [a, b] = handles(session) as [string, string];
    session.formatParagraphs(b, { indent: "more" });
    const done = session.formatParagraphs([a, b], { indent: "less" });
    expect(done.ok && done.text).toContain(`no further to go: ${a})`);
  });
});

describe("the Paragraph dialog's options (43.2)", () => {
  it("sets indents, spacing rules, breaks, outline level, tabs, borders and shading as Word's pPrChange", async () => {
    const session = open("Heading", "Body");
    const [heading, body] = handles(session) as [string, string];
    const done = [
      session.formatParagraphs(heading, {
        lineSpacing: { exactly: 18 },
        keepWithNext: true,
        keepLines: true,
        pageBreakBefore: true,
        widowControl: false,
        contextualSpacing: true,
        suppressLineNumbers: true,
        noHyphenation: true,
        outlineLevel: 1,
        borders: { sides: ["bottom"], style: "double", width: 1.5, color: "1F3864" },
        shading: "D9E2F3",
      }),
      session.formatParagraphs(body, {
        lineSpacing: { atLeast: 14 },
        indentLeft: 36,
        indentRight: 18,
        firstLine: -18,
        tabs: { set: [{ position: 216, alignment: "right", leader: "dot" }] },
      }),
    ];
    expect(done.map((d) => d.ok)).toEqual([true, true]);
    expect(
      trackedChanges(session.editor.state.doc).every((c) => c.kind === "paragraphFormatting"),
    ).toBe(true);
    const read = text(session);
    expect(read).toContain(
      "paragraph line spacing exactly 18 pt, keep with next, keep lines together, not widow control, page break before, no space between same style, no line numbers, no hyphenation, outline level 1, borders bottom double, shading D9E2F3",
    );
    expect(read).toContain(
      "paragraph line spacing at least 14 pt, indent 36 pt, right indent 18 pt, hanging 18 pt, tabs right 216 pt dot leader",
    );
    const pkg = await readPackage(await exportDocx(session.document()));
    const xml = pkg.text(pkg.mainDocument);
    expect(xml).toMatch(/<w:pPrChange [^>]*w:author="Agent"/);
    for (const element of [
      "<w:keepNext/>",
      "<w:keepLines/>",
      "<w:pageBreakBefore/>",
      '<w:widowControl w:val="0"/>',
      "<w:suppressLineNumbers/>",
      "<w:suppressAutoHyphens/>",
      "<w:contextualSpacing/>",
      '<w:outlineLvl w:val="0"/>',
      '<w:bottom w:val="double" w:sz="12" w:space="1" w:color="1F3864"/>',
      'w:fill="D9E2F3"',
      'w:line="360" w:lineRule="exact"',
      'w:line="280" w:lineRule="atLeast"',
      '<w:tab w:val="right" w:leader="dot" w:pos="4320"/>',
      'w:hanging="360"',
    ])
      expect(xml).toContain(element);
    session.editor.commands.rejectAllChanges();
    expect(text(session)).not.toContain("formatting:");
  });

  it("clears tabs, takes borders and shading off, and refuses options given wrong", () => {
    const session = open("x");
    const [x] = handles(session) as [string];
    session.formatParagraphs(x, {
      tabs: { set: [{ position: 72 }, { position: 144, alignment: "center" }] },
      borders: { sides: ["top", "bottom"] },
      shading: "FFFF00",
    });
    expect(text(session)).toContain(
      "tabs left 72 pt, center 144 pt, borders top single, bottom single",
    );
    expect(
      session.formatParagraphs(x, { tabs: { clear: "all" }, borders: null, shading: null }).ok,
    ).toBe(true);
    expect(text(session)).not.toMatch(/tabs|borders|shading/);
    for (const format of [
      { lineSpacing: { exactly: 0 } },
      { lineSpacing: { exactly: 12, atLeast: 12 } },
      { indentLeft: 2000 },
      { firstLine: "1" },
      { keepWithNext: 1 },
      { outlineLevel: 0 },
      { outlineLevel: 10 },
      { tabs: { set: [{ position: 72, alignment: "middle" }] } },
      { tabs: { clear: "some" } },
      { tabs: {} },
      { borders: { sides: [] } },
      { borders: { sides: ["top"], style: "zigzag" } },
      { borders: { sides: ["top"], width: 20 } },
      { shading: "yellow" },
    ])
      expect(session.formatParagraphs(x, format as never).ok).toBe(false);
  });

  it("refuses more than 64 tab stops in a paragraph (Word's limit), its own counted, changing nothing", () => {
    const session = open("a", "b");
    const [a, b] = handles(session) as [string, string];
    const stops = (n: number, from = 0) =>
      Array.from({ length: n }, (_, i) => ({ position: (from + i + 1) * 6 }));
    const many = session.formatParagraphs(a, { tabs: { set: stops(10_000) } });
    expect(many.ok || many.message).toMatch(/more than 64 tab stops/);
    expect(session.formatParagraphs(b, { tabs: { set: stops(60) } }).ok).toBe(true);
    const before = session.editor.state.doc;
    const refused = session.formatParagraphs([a, b], {
      align: "center",
      tabs: { set: stops(10, 60) },
    });
    expect(refused.ok || refused.message).toMatch(/more than 64 tab stops.*nothing was changed/);
    expect(session.editor.state.doc).toBe(before);
    // Clearing first makes room: the count is what the paragraph ends with.
    expect(session.formatParagraphs(b, { tabs: { clear: "all", set: stops(10, 60) } }).ok).toBe(
      true,
    );
    expect(session.formatParagraphs(b, { tabs: { clear: "all", set: stops(64) } }).ok).toBe(true);
    expect(session.formatParagraphs(b, { tabs: { clear: "all", set: stops(65) } }).ok).toBe(false);
  });
});
