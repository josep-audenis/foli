import { createDocument, trackedChanges } from "@folijs/core";
import { exportDocx, importDocx } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { openSession, type Session } from "./index.js";
import { numberOf } from "./lists.js";

const open = (texts: string[], options = {}) =>
  openSession(
    createDocument({
      type: "doc",
      content: texts.map((text) => ({ type: "paragraph", content: [{ type: "text", text }] })),
    }),
    { author: "Agent", ...options },
  );
const blocks = (session: Session) =>
  (session.read() as { blocks: { handle: string; number?: string }[] }).blocks;
const handles = (session: Session) => blocks(session).map((b) => b.handle);
const numbers = (session: Session) => blocks(session).map((b) => b.number ?? "");
const again = async (session: Session) =>
  openSession((await importDocx(await exportDocx(session.document()))).document, { author: "A" });

describe("lists of format_paragraph (51.6)", () => {
  it("reads a number as its first one looks", () => {
    expect(numberOf("(a)")).toEqual({ format: "lowerLetter", text: "(%1)" });
    expect(numberOf("1.1", 1)).toEqual({ format: "decimal", text: "%1.%2" });
    expect(numberOf("(i)", 3)).toEqual({ format: "lowerRoman", text: "(%4)" });
    expect(numberOf("Article I.")).toEqual({ format: "upperRoman", text: "Article %1." });
    expect(numberOf("Via 1")).toEqual({ format: "decimal", text: "Via %1" });
    expect(numberOf("Section 1.01", 1)).toEqual({ format: "decimalZero", text: "Section %1.%2" });
    for (const no of ["", "2.", "Bajo", "1.1", "%1"]) expect(numberOf(no)).toBeNull();
  });

  it("puts paragraphs in a list of their own look, tracked, and starts it again", async () => {
    const session = open(["One", "Two", "Three", "Four"]);
    const [one, two, three, four] = handles(session) as [string, string, string, string];
    const done = session.formatParagraphs([one, two, three, four], { list: { number: "(a)" } });
    expect(done.ok && done.untracked).toBeUndefined();
    expect(numbers(session)).toEqual(["(a)", "(b)", "(c)", "(d)"]);
    expect(session.formatParagraphs(three, { numbering: "restart" }).ok).toBe(true);
    expect(numbers(session)).toEqual(["(a)", "(b)", "(a)", "(b)"]);
    expect(numbers(await again(session))).toEqual(["(a)", "(b)", "(a)", "(b)"]);
    expect(session.formatParagraphs(three, { numbering: "continue" }).ok).toBe(true);
    expect(numbers(session)).toEqual(["(a)", "(b)", "(c)", "(d)"]);
    expect(session.formatParagraphs(four, { numbering: 9 }).ok).toBe(true);
    expect(numbers(session)).toEqual(["(a)", "(b)", "(c)", "(i)"]);
    expect(session.formatParagraphs([one, two], { list: { bullet: "–" } }).ok).toBe(true);
    // read says every bullet as one: the document has the one asked for.
    expect(numbers(session).slice(0, 2)).toEqual(["•", "•"]);
    expect(session.document().numbering.abstracts.at(-1)?.levels[0]?.text).toBe("–");
    expect(new Set(trackedChanges(session.editor.state.doc).map((c) => c.kind))).toEqual(
      new Set(["paragraphFormatting"]),
    );
    session.editor.commands.rejectAllChanges();
    expect(numbers(session)).toEqual(["", "", "", ""]);
  });

  it("changes a whole list only in a session that makes untracked edits", () => {
    for (const untracked of [false, true]) {
      const session = open(["One", "Two"], { untracked });
      const [one, two] = handles(session) as [string, string];
      session.formatParagraphs([one, two], { list: "numbered" });
      const before = session.document();
      const look = session.formatParagraphs(two, { align: "center", list: { number: "I)" } });
      expect(look.ok).toBe(untracked);
      if (look.ok) {
        expect(look.untracked).toEqual(["the look of a list that is there"]);
        expect(numbers(session)).toEqual(["I)", "II)"]);
      } else {
        expect(look.message).toMatch(/Word cannot track the look of a list/);
        expect(session.document()).toEqual(before);
      }
      const start = session.formatParagraphs(one, { numbering: 4 });
      expect(start.ok).toBe(untracked);
      expect(numbers(session)).toEqual(untracked ? ["IV)", "V)"] : ["1.", "2."]);
    }
  });

  it("numbers a contract's headings by the levels of one list", async () => {
    const session = open(["Definitions", "Terms", "Agreement", "Annexes", "Duration"], {
      untracked: true,
    });
    const all = handles(session);
    const styles = ["Heading 1", "Heading 2", "Heading 3", "Heading 4"];
    for (const [i, level] of [0, 1, 2, 3, 0].entries())
      expect(session.setStyle(all[i] as string, styles[level] as string).ok).toBe(true);
    const done = session.formatParagraphs(all[0] as string, {
      list: { levels: ["1.", "1.1", "(a)", "(i)"], styles },
    });
    expect(done.ok && done.untracked).toEqual(["the numbering of styles"]);
    const wanted = ["1.", "1.1", "(a)", "(i)", "2."];
    expect(numbers(session)).toEqual(wanted);
    expect(numbers(await again(session))).toEqual(wanted);
  });

  it("numbers a level under Roman ones in figures, as Word's legal style", () => {
    const session = open(["One", "Two"]);
    const [one, two] = handles(session) as [string, string];
    expect(session.formatParagraphs([one, two], { list: { levels: ["I.", "1.1"] } }).ok).toBe(true);
    session.formatParagraphs(two, { indent: "more" });
    expect(numbers(session)).toEqual(["I.", "1.1"]);
  });

  it("starts the list it makes at the number given, in a tracked session too", () => {
    for (const untracked of [false, true])
      for (const [list, first] of [
        ["numbered", "4."],
        [{ number: "(a)" }, "(d)"],
        [{ levels: ["I.", "I.a"] }, "IV."],
      ] as const) {
        const session = open(["One", "Two"], { untracked });
        const done = session.formatParagraphs(handles(session), { list, numbering: 4 } as never);
        expect(done).toMatchObject({ ok: true });
        expect(done.ok && done.untracked).toBeUndefined();
        expect(numbers(session)[0]).toBe(first);
      }
    // A list that is there is another thing: Word does not track where it starts.
    const session = open(["One", "Two"]);
    const all = handles(session);
    session.formatParagraphs(all, { list: "numbered" });
    expect(session.formatParagraphs(all, { list: "numbered", numbering: 4 }).ok).toBe(false);
    expect(numbers(session)).toEqual(["1.", "2."]);
  });

  it("says so when there is no list to start", () => {
    const session = open(["One"], { untracked: true });
    for (const format of [{ numbering: 4 }, { list: null, numbering: 4 }])
      expect(session.formatParagraphs(handles(session), format).ok).toBe(false);
  });

  it("answers a very long number at once, and refuses what XML cannot hold", () => {
    const session = open(["One"], { untracked: true });
    const [one] = handles(session) as [string];
    const before = performance.now();
    const long = session.formatParagraphs(one, { list: { number: `${"1.".repeat(32_000)}b` } });
    expect(performance.now() - before).toBeLessThan(1000);
    expect(long.ok).toBe(false);
    expect(!long.ok && long.message.length).toBeLessThan(400);
    for (const list of [{ bullet: "\u0001" }, { bullet: "\ud800" }, { number: "\u0001 1." }])
      expect(session.formatParagraphs(one, { list }).ok, JSON.stringify(list)).toBe(false);
  });

  it("refuses what is not a list, a number or a start", () => {
    const session = open(["One"], { untracked: true });
    const [one] = handles(session) as [string];
    for (const format of [
      { list: {} },
      { list: { bullet: "ab" } },
      { list: { number: "2." } },
      { list: { number: "1.", bullet: "–" } },
      { list: { number: "1.", styles: ["Normal"] } },
      { list: { levels: [] } },
      { list: { levels: ["1.", "a.1"] } },
      { list: { levels: ["1."], styles: ["No such"] } },
      { list: { levels: ["1.", "1.1"], styles: ["Heading 1", "heading 1"] } },
      { numbering: -1 },
      { numbering: 1.5 },
      { numbering: "again" },
    ])
      expect(session.formatParagraphs(one, format as never).ok, JSON.stringify(format)).toBe(false);
    expect(numbers(session)).toEqual([""]);
  });
});
