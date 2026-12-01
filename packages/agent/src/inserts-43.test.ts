import { createDocument, rejectAllChanges } from "@folijs/core";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, type InsertItem, openSession, type Session, toolsFor } from "./index.js";

const open = (untracked = false) =>
  openSession(
    createDocument({
      type: "doc",
      content: [
        {
          type: "paragraph",
          attrs: { style: "Heading1" },
          content: [{ type: "text", text: "Intro" }],
        },
        { type: "paragraph", content: [{ type: "text", text: "Body text" }] },
      ],
    }),
    { author: "Agent", untracked },
  );
const blocks = (session: Session) =>
  (session.read() as { blocks: { handle: string; text: string }[] }).blocks;
const text = (session: Session) => blocks(session).map((b) => b.text);
const body = (session: Session) => blocks(session)[1]?.handle as string;
/** The document after Word's export and import, every change rejected: its blocks' text. */
const rejected = async (session: Session) => {
  const again = openSession((await importDocx(await exportDocx(session.document()))).document, {
    author: "Reviewer",
  });
  expect(again.editor.run(rejectAllChanges())).toBe(true);
  return text(again);
};
const documentXml = async (session: Session) =>
  (await readPackage(await exportDocx(session.document()))).text("/word/document.xml") ?? "";

describe("insert's kinds (43.4)", () => {
  const tracked: [string, InsertItem, RegExp][] = [
    ["a page number", { kind: "pageNumber" }, /<w:ins [^>]*><w:r><w:fldChar w:fldCharType="begin"/],
    ["a date", { kind: "date", format: "yyyy-MM-dd" }, /DATE \\@ "yyyy-MM-dd"/],
    ["a column break", { kind: "columnBreak" }, /<w:ins [^>]*><w:r><w:br w:type="column"\/>/],
    [
      "an equation",
      { kind: "equation", math: "a^2+b^2=c^2" },
      /<m:oMath><m:sSup><m:sSupPr><m:ctrlPr><w:ins /,
    ],
    [
      "a shape",
      { kind: "shape", geometry: "ellipse" },
      /<w:ins [^>]*><w:r><w:drawing>.*prst="ellipse"/,
    ],
    ["a text box", { kind: "textBox", text: "Boxed" }, /<w:ins [^>]*><w:r><w:drawing>.*Boxed/],
    ["a cross-reference", { kind: "crossReference", to: "b1" }, /REF _Ref\d+ \\h/],
  ];
  for (const [what, item, xml] of tracked)
    it(`inserts ${what} as a tracked insertion Word writes, which rejecting removes`, async () => {
      const session = open();
      if (item.kind === "crossReference") blocks(session);
      const done = session.insertItem(body(session), item);
      expect(done.ok ? done.text : done.message).toMatch(/changed/);
      expect(await documentXml(session)).toMatch(xml);
      expect(await rejected(session)).toEqual(["Intro", "Body text"]);
    });

  it("inserts a table of contents, a caption and a table of figures as paragraphs of their own", async () => {
    const session = open();
    const [intro, para] = blocks(session).map((b) => b.handle) as [string, string];
    const contents = session.insertItem(
      intro,
      { kind: "tableOfContents", levels: 2 },
      { where: "before" },
    );
    expect(contents.ok && contents.blocks.length).toBeGreaterThan(1);
    const caption = session.insertItem(para, { kind: "caption", label: "Table", text: "Sales" });
    expect(caption.ok && caption.blocks.at(-1)?.text).toBe("Table 1 Sales");
    expect(session.insertItem(para, { kind: "tableOfFigures", label: "Table" }).ok).toBe(true);
    const xml = await documentXml(session);
    expect(xml).toMatch(/TOC \\o "1-2" \\h \\z \\u/);
    expect(xml).toMatch(/SEQ Table \\\* ARABIC/);
    expect(xml).toMatch(/TOC \\h \\z \\c "Table"/);
    expect(await rejected(session)).toEqual(["Intro", "Body text"]);
  });

  it("puts a blank page at a paragraph's end, tracked", async () => {
    const session = open();
    expect(session.insertItem(body(session), { kind: "blankPage" }).ok).toBe(true);
    expect(text(session)).toEqual(["Intro", "Body text[page break]", "", "[page break]"]);
    expect(await rejected(session)).toEqual(["Intro", "Body text"]);
  });

  it("puts a page number in a footer and an inline one after on", () => {
    const session = open();
    const done = session.insertItem(body(session), { kind: "pageNumber", on: "Body" });
    expect(done.ok && done.blocks[0]?.text).toBe("Body1 text");
    const caption = session.insertItem(body(session), { kind: "caption" });
    expect(caption.ok && caption.blocks.at(-1)?.text).toBe("Figure 1");
  });

  it("refuses what does not fit, saying why, and changes nothing", () => {
    const session = open();
    const b = body(session);
    const refused = (item: unknown) => {
      const done = session.insertItem(b, item as InsertItem);
      return done.ok ? "" : done.message;
    };
    expect(refused({ kind: "equation", math: " " })).toMatch(/linear form/);
    expect(refused({ kind: "shape", geometry: "blob" })).toMatch(/DrawingML preset/);
    expect(refused({ kind: "crossReference", to: "Nowhere" })).toMatch(/no bookmark "Nowhere"/);
    expect(refused({ kind: "tableOfContents", levels: 12 })).toMatch(/1 to 9/);
    expect(refused({ kind: "contentControl", control: "picture" })).toMatch(/control is one of/);
    expect(text(session)).toEqual(["Intro", "Body text"]);
  });

  it("refuses a bookmark, a content control and a cover page unless the session is untracked", () => {
    const session = open();
    const b = body(session);
    for (const item of [
      { kind: "bookmark", name: "Here" },
      { kind: "contentControl", control: "text", title: "Name" },
      { kind: "coverPage", design: "Simple" },
    ] as InsertItem[]) {
      const done = session.insertItem(b, item);
      expect(done.ok ? "" : done.message).toMatch(
        /cannot track .*only tracked changes.*--untracked/,
      );
    }
    expect(text(session)).toEqual(["Intro", "Body text"]);
  });

  it("makes them untracked in a session that allows it, and says so", async () => {
    const session = open(true);
    const b = body(session);
    const mark = session.insertItem(b, { kind: "bookmark", name: "Here", on: "Body" });
    expect(mark.ok && mark.untracked).toEqual(['the bookmark "Here"']);
    const reference = session.insertItem(b, { kind: "crossReference", to: "Here" });
    expect(reference.ok && reference.blocks[0]?.text).toBe("Body textBody");
    const control = session.insertItem(b, {
      kind: "contentControl",
      control: "dropDown",
      title: "Choice",
      items: ["Yes", "No"],
    });
    expect(control.ok && control.text).toMatch(/Untracked.*a content control/);
    expect(session.controls().map((c) => [c.name, c.items])).toEqual([["Choice", ["Yes", "No"]]]);
    const cover = session.insertItem(b, { kind: "coverPage", design: "Simple" });
    expect(cover.ok && cover.untracked).toEqual(["a cover page"]);
    expect(text(session)[0]).toMatch(/\[empty: Title\]/);
    const removed = session.insertItem(b, { kind: "coverPage", design: null });
    expect(removed.ok && removed.untracked).toEqual(["the cover page's removal"]);
    expect(text(session)[0]).toBe("Intro");
    const gone = session.insertItem(b, { kind: "bookmark", name: "Here", remove: true });
    expect(gone.ok).toBe(true);
    expect(await documentXml(session)).not.toMatch(/w:bookmarkStart[^>]*w:name="Here"/);
  });

  it("adds a repeating section's item and changes a control's properties, untracked", () => {
    const session = open(true);
    const b = body(session);
    expect(
      session.insertItem(b, { kind: "contentControl", control: "repeating", title: "Rows" }).ok,
    ).toBe(true);
    const added = session.addControlItem("Rows");
    expect(added.ok && added.blocks.map((x) => x.text)).toEqual(["Body text"]);
    expect(added.ok && added.untracked).toEqual(['an item of "Rows"']);
    expect(text(session)).toEqual(["Intro", "Body text", "Body text"]);
    const tracking = openSession(session.document(), { author: "Agent" });
    const refusedItem = tracking.addControlItem("Rows");
    expect(refusedItem.ok ? "" : refusedItem.message).toMatch(
      /Foli cannot track an item of "Rows" yet/,
    );
    const named = session.setControlProperties("Rows", { title: "Lines", lock: "sdtLocked" });
    expect(named.ok && named.untracked).toEqual(['the properties of the control "Rows"']);
    expect(session.controls()[0]?.title).toBe("Lines");
    expect(open().setControlProperties("x", { tag: "y" }).ok).toBe(false);
    const strict = openSession(session.document(), { author: "Agent" });
    const refused = strict.setControlProperties("Lines", { tag: "t" });
    expect(refused.ok ? "" : refused.message).toMatch(/Word cannot track the properties/);
  });

  it("refuses a reference to a heading all deleted, and an overlong linear form", () => {
    const session = open();
    const [intro, b] = blocks(session).map((x) => x.handle) as [string, string];
    expect(session.replaceText(intro, "Intro", "").ok).toBe(true);
    const done = session.insertItem(b, { kind: "crossReference", to: intro });
    expect(done.ok ? "" : done.message).toMatch(/no text but deleted text/);
    const long = session.insertItem(b, { kind: "equation", math: "x".repeat(10_001) });
    expect(long.ok ? "" : long.message).toMatch(/at most 10000 characters/);
  });

  it("offers the untracked kinds and options only to a session that makes them", () => {
    const schema = (untracked: boolean) => {
      const tools = toolsFor({ reviewing: false, untracked });
      const insert = tools.find((t) => t.name === "insert");
      const fill = tools.find((t) => t.name === "fill_control");
      return {
        kinds: (insert?.inputSchema.properties?.what as { enum?: string[] } | undefined)?.enum,
        options: Object.keys(insert?.inputSchema.properties ?? {}),
        fill: Object.keys(fill?.inputSchema.properties ?? {}),
        methods: fill?.methods.map((m) => m.name),
        said: `${insert?.description} ${fill?.description}`,
      };
    };
    const off = schema(false);
    expect(off.kinds).not.toContain("bookmark");
    expect(off.options).not.toContain("design");
    expect(off.fill).toEqual(["name", "value"]);
    expect(off.methods).toEqual(["fillControl"]);
    expect(off.said).toMatch(/cover pages need --untracked.*properties need --untracked/);
    const on = schema(true);
    expect(on.kinds).toContain("cover_page");
    expect(on.fill).toContain("addItem");
    expect(on.methods).toContain("setControlProperties");
    expect(on.said).toMatch(/Untracked: bookmark/);
  });

  it("is one tool: what names the kind, the rest its options", () => {
    const session = open(true);
    const tools = Object.fromEntries(agentTools(session).map((t) => [t.name, t]));
    const insert = tools.insert;
    expect(insert?.description).toMatch(/makes what Word cannot track untracked/);
    const done = insert?.run({ handle: body(session), what: "page_number", where: "before" });
    expect(done?.isError).toBeFalsy();
    expect(text(session)[1]).toBe("1Body text");
    const eq = insert?.run({ handle: body(session), what: "equation", math: "x=1" });
    expect(eq?.text).toMatch(/\[equation[^\]]*: x=1\]/);
    const fill = tools.fill_control;
    expect(fill?.run({ name: "x" })?.text).toMatch(/needs value, addItem or properties/);
  });
});
