import { readFileSync } from "node:fs";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession, type Session } from "./index.js";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const open = async (name: string) => {
  const { document, package: pkg } = await importDocx(
    new Uint8Array(readFileSync(new URL(name, CORPUS))),
  );
  return { session: openSession(document, { author: "Agent" }), pkg };
};
const lines = (session: Session) =>
  (session.read({ headers: true }) as { text: string }).text.split("\n");
const handleOf = (session: Session, text: string) =>
  (session.read({ headers: true }) as { blocks: { handle: string; text: string }[] }).blocks.find(
    (b) => b.text === text,
  )?.handle as string;

describe("headers and footers (23.7)", () => {
  it("reads them after the body only when asked, each under where it is used", async () => {
    const { session } = await open("04-board-report.docx");
    expect((session.read() as { text: string }).text).not.toMatch(/^\[h\d+\]/m);
    const read = lines(session);
    expect(read).toContain("header of sections 1–2:");
    expect(read).toContain("[h1] header: Quarterly Board Report - Q1 2026");
    expect(read.some((l) => /^\[f\d+\] footer: Page/.test(l))).toBe(true);
    const block = (
      session.read({ headers: true }) as { blocks: { handle: string; story?: object }[] }
    ).blocks.find((b) => b.handle === "h1");
    expect(block?.story).toMatchObject({ kind: "header" });
  });

  it("edits a header with the same operations, as a tracked change, and saves it", async () => {
    const { session, pkg } = await open("04-board-report.docx");
    const h1 = handleOf(session, "Quarterly Board Report - Q1 2026");
    const done = session.replaceText(h1, "Q1 2026", "Q1 2026 (draft)");
    expect(done.ok && done.text).toBe(
      "[h1] header, changed: Quarterly Board Report - Q1 2026 (draft)",
    );
    expect(session.formatText(h1, { bold: true }, { on: "(draft)" }).ok).toBe(true);
    expect(session.insertAfter(h1, "Confidential").ok).toBe(true);
    expect(lines(session)).toContain("[h4] header, changed: Confidential");
    const { document } = await importDocx(await exportDocx(session.document(), pkg));
    const again = openSession(document, { author: "B" });
    expect(lines(again).join("\n")).toMatch(/Q1 2026 \(draft\)[\s\S]*Confidential/);
    session.editor.commands.rejectAllChanges();
    expect(lines(session)).toContain("[h1] header: Quarterly Board Report - Q1 2026");
  });

  it("refuses a comment in a header, and through the tools takes h and f handles", async () => {
    const { session } = await open("04-board-report.docx");
    const h1 = handleOf(session, "Quarterly Board Report - Q1 2026");
    const comment = session.comment(h1, "Check");
    expect(comment.ok || comment.message).toMatch(/no comments in headers and footers/);
    const tools = new Map(agentTools(session).map((t) => [t.name, t]));
    const read = tools.get("read")?.run({ headers: true });
    expect(read?.text).toContain("[h1] header:");
    const set = tools.get("set_style")?.run({ handle: h1, style: "Normal" });
    expect(set?.isError).toBeUndefined();
    // A handle a read never gave is refused, as in the body.
    expect(session.replaceText("h99", "a", "b").ok).toBe(false);
  });

  it("labels first-page and even-page parts as Word shows them (23.7 review)", async () => {
    const { session } = await open("04-board-report.docx");
    const labels = lines(session).filter((l) => !l.startsWith("["));
    expect(labels).toContain("header of section 1, first page:");
    expect(labels.some((l) => l.includes("even pages"))).toBe(false);
    const newsletter = await open("08-newsletter.docx");
    expect(lines(newsletter.session)).toContain("header of sections 1–5, even pages:");
  });

  it("keeps header handles through body edits, undo, a rollback and setDocument (23.7 review)", async () => {
    const { session } = await open("04-board-report.docx");
    const h1 = handleOf(session, "Quarterly Board Report - Q1 2026");
    const first = (session.read() as { blocks: { handle: string }[] }).blocks[0]?.handle as string;
    expect(session.insertBefore(first, "A new first paragraph").ok).toBe(true);
    expect(session.replaceText(h1, "Q1", "Q2").ok).toBe(true);
    session.editor.commands.undo();
    expect((session.block(h1) as { text: string }).text).toBe(
      "[h1] header: Quarterly Board Report - Q1 2026",
    );
    // A rollback brings back a removed story block under its handle.
    const added = session.insertAfter(h1, "X");
    const x = added.ok ? (added.blocks[0]?.handle as string) : "";
    const point = session.checkpoint();
    expect(session.deleteBlock(x).ok).toBe(true);
    point.rollback();
    expect(session.block(x).ok).toBe(true);
    // A new document: every handle goes, and a read gives the headers new ones that work.
    session.editor.setDocument(session.document());
    expect(session.block(h1).ok).toBe(false);
    const again = handleOf(session, "Quarterly Board Report - Q1 2026");
    expect(session.replaceText(again, "Q1", "Q3").ok).toBe(true);
    expect(lines(session).join(" ")).toContain("Q3 2026");
  });

  it("puts a page number and a date in a header, tracked (43.4)", async () => {
    const { session } = await open("04-board-report.docx");
    const h1 = handleOf(session, "Quarterly Board Report - Q1 2026");
    const done = session.insertItem(h1, { kind: "pageNumber" });
    expect(done.ok && done.blocks[0]?.text).toMatch(/Q1 2026\d+$/);
    expect(session.insertItem(h1, { kind: "date", format: "yyyy" }, { where: "before" }).ok).toBe(
      true,
    );
    expect(lines(session).find((l) => l.startsWith("[h1]"))).toMatch(
      /^\[h1\] header, changed: \d{4}Quarterly/,
    );
  });

  it("refuses breaks and notes in a header, and blocks of two stories in one call", async () => {
    const { session } = await open("04-board-report.docx");
    const h1 = handleOf(session, "Quarterly Board Report - Q1 2026");
    for (const item of [{ kind: "pageBreak" }, { kind: "footnote", text: "x" }] as const) {
      const refused = session.insertItem(h1, item);
      expect(refused.ok || refused.message).toMatch(
        /takes pictures, lines, page numbers, dates and equations of these: put the (page break|section break|note) in the body/,
      );
    }
    const f1 = (session.read({ headers: true }) as { blocks: { handle: string }[] }).blocks.find(
      (b) => b.handle.startsWith("f"),
    )?.handle as string;
    const mixed = session.formatParagraphs([h1, f1], { align: "center" });
    expect(mixed.ok || mixed.message).toMatch(/different stories/);
  });
});

describe("notes (43.6)", () => {
  const notes = (session: Session) =>
    (session.read({ notes: true }) as { text: string }).text.split("\n");

  it("reads the notes' text last, each under its number and its reference's block", async () => {
    const { session } = await open("09-pump-test-memo.docx");
    expect((session.read() as { text: string }).text).not.toMatch(/^\[n\d+\]/m);
    const read = notes(session);
    expect(read).toContain("footnote 1, in [b4]:");
    expect(read).toContain("[n1] footnote text: [note mark] Procedure P-14, issue 3.");
    expect(read).toContain("endnote ii, in [b10]:");
    const block = (
      session.read({ notes: true }) as { blocks: { handle: string; story?: object }[] }
    ).blocks.find((b) => b.handle === "n3");
    expect(block?.story).toMatchObject({ kind: "endnote" });
    // With headers too: the headers first, the notes last.
    const both = (session.read({ headers: true, notes: true }) as { text: string }).text;
    expect(both.indexOf("[h1]")).toBeLessThan(both.indexOf("[n1]"));
  });

  it("edits a note's text with the same tools, as a tracked change Word reads", async () => {
    const { session, pkg } = await open("09-pump-test-memo.docx");
    notes(session);
    const done = session.replaceText("n1", "issue 3", "issue 4");
    expect(done.ok && done.text).toBe(
      "[n1] footnote text, changed: [note mark] Procedure P-14, issue 4.",
    );
    expect(session.formatText("n1", { italic: true }, { on: "P-14" }).ok).toBe(true);
    const out = await readPackage(await exportDocx(session.document(), pkg));
    const footnotes = out.text("/word/footnotes.xml") ?? "";
    expect(footnotes).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>)[\s\S])*<w:delText[^>]*>[^<]*3</);
    expect(footnotes).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>)[\s\S])*<w:t[^>]*>[^<]*4</);
    expect(footnotes).toContain("<w:rPrChange");
    session.editor.commands.rejectAllChanges();
    expect(notes(session)).toContain("[n1] footnote text: [note mark] Procedure P-14, issue 3.");
    for (const [result, why] of [
      [session.comment("n1", "Why?"), /comment the paragraph whose \[note\] this is/],
      [
        session.insertItem("n1", { kind: "footnote", text: "x" }),
        /text box or note takes pictures/,
      ],
    ] as const)
      expect(result.ok || result.message).toMatch(why);
    const tools = new Map(agentTools(session).map((t) => [t.name, t]));
    expect(tools.get("read")?.run({ notes: true }).text).toContain("[n2] footnote text:");
  });

  it("deletes a note's text but keeps its number, which Word needs (43.6 review)", async () => {
    const { session, pkg } = await open("09-pump-test-memo.docx");
    notes(session);
    const done = session.deleteBlock("n1");
    expect(done.ok && done.text).toMatch(
      /^Block n1's text was deleted, the note's number stays: a note goes with its \[note\]/,
    );
    expect(notes(session)).toContain("[n1] footnote text, changed: [note mark]");
    const again = session.deleteBlock("n1");
    expect(!again.ok && again.message).toMatch(/holds nothing but the note's number/);
    const footnotes =
      (await readPackage(await exportDocx(session.document(), pkg))).text("/word/footnotes.xml") ??
      "";
    // The reference mark is never inside the deletion: accepted, the note keeps its number.
    expect(footnotes).toMatch(/<w:del /);
    expect(footnotes).not.toMatch(/<w:del [^>]*>(?:(?!<\/w:del>)[\s\S])*<w:footnoteRef\/>/);
  });
});
