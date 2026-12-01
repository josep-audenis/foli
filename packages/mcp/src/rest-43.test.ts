import { copyFileSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { readPackage } from "@folijs/docx";
import { afterEach, describe, expect, it } from "vitest";
import { foliServer } from "./server.js";
import { connect } from "./testing/client.js";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const made: string[] = [];
afterEach(() => {
  for (const dir of made.splice(0)) rmSync(dir, { recursive: true, force: true });
});

describe("move_block, replace everywhere, compare and save's formats (43.8)", () => {
  it("moves and replaces tracked, exports copies, and compares two files", async () => {
    const root = mkdtempSync(join(tmpdir(), "foli-mcp-"));
    made.push(root);
    copyFileSync(new URL("04-board-report.docx", CORPUS), join(root, "report.docx"));
    const client = await connect(foliServer({ root, version: "0.0.0", author: "Agent" }));
    const call = async (name: string, args: Record<string, unknown>) => {
      const result = await client.callTool({ name, arguments: args });
      return {
        text: (result.content as { text: string }[])[0]?.text ?? "",
        error: result.isError === true,
      };
    };
    await call("open", { path: "report.docx" });
    const lines = (await call("read", { limit: 2000 })).text.split("\n");
    // Costs with what it holds, before Sales by region: no table, no note (refused while tracking).
    const [first, last] = [": Sales by region", ": Costs"]
      .map((t) => lines.find((l) => l.endsWith(t)))
      .map((l) => /^\[(b\d+)\]/.exec(l ?? "")?.[1] as string);
    const moved = await call("move_block", { handle: last, to: first, where: "before" });
    expect(moved.error).toBe(false);
    expect(moved.text).toMatch(/^Moved, as a tracked move:\n\[b\d+\] heading 2, changed: Costs\n/);
    const noted = /^\[(b\d+)\]/.exec(lines.find((l) => l.includes("is asked to")) ?? "")?.[1];
    const refused = await call("move_block", { handle: noted, to: first });
    expect(refused).toMatchObject({ error: true });
    expect(refused.text).toMatch(
      /^Foli cannot track moving a footnote's or endnote's reference yet.*nothing was changed.*--untracked/,
    );

    const replaced = await call("replace_text", {
      find: "board",
      replacement: "Committee",
      everywhere: true,
      matchCase: false,
      wholeWord: true,
    });
    expect(replaced.error).toBe(false);
    expect(replaced.text).toMatch(/^Replaced \d+ of \d+ places/);

    for (const [format, file] of [
      ["html", "report.agent.html"],
      ["markdown", "report.agent.md"],
      ["text", "report.agent.txt"],
    ] as const) {
      const saved = await call("save", { format });
      expect(saved.text.startsWith(`Saved d1 as ${file}.`)).toBe(true);
      expect(readFileSync(join(root, file), "utf8")).toContain("Committee");
    }
    expect((await call("save", { format: "html", path: "x.docx" })).text).toMatch(
      /written as a \.html or \.htm file/,
    );
    // An export is a copy: the document still has changes to save.
    expect((await call("close", {})).error).toBe(true);
    expect((await call("save", {})).text).toBe("Saved d1 as report.agent.docx.");
    const xml = (await readPackage(readFileSync(join(root, "report.agent.docx")))).text(
      "/word/document.xml",
    );
    expect(xml).toContain("<w:moveTo ");
    expect(xml).toContain("<w:moveFrom ");

    const compared = await call("compare", { path: "report.docx", with: "report.agent.docx" });
    expect(compared.error).toBe(false);
    expect(compared.text).toMatch(/^Compared as d2\.\n\[b\d+\]/);
    expect((await call("close", { document: "d2" })).error).toBe(true);
    expect((await call("save", { document: "d2" })).text).toBe("Saved d2 as report.agent-2.docx.");
    expect(
      (await call("compare", { path: "report.agent.docx", with: "report.docx" })).text,
    ).toMatch(/^report\.docx is open as d1: save it/);
    expect((await call("compare", { path: "report.docx", with: "../x.docx" })).text).toMatch(
      /relative to the server's folder/,
    );
    await client.close();
  });
});
