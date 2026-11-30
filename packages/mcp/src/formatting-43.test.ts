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

describe("format_text's and format_paragraph's options through the server (43.2)", () => {
  it("saves Word's tracked formatting changes, and refuses an option given wrong", async () => {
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
    const read = (await call("read", { limit: 2000 })).text;
    const line = read.split("\n").find((l) => l.includes("The Board is asked to approve"));
    const handle = /^\[(b\d+)\]/.exec(line ?? "")?.[1] as string;
    const text = await call("format_text", {
      handle,
      format: { smallCaps: true, underline: "dotted", script: "superscript", noProof: true },
      on: "Board",
    });
    expect(text.error).toBe(false);
    const paragraph = await call("format_paragraph", {
      handles: [handle],
      format: { lineSpacing: { exactly: 15 }, outlineLevel: 2, pageBreakBefore: true },
    });
    expect(paragraph.error).toBe(false);
    const formatting = (await call("read", { limit: 2000, formatting: true })).text;
    expect(formatting).toMatch(/small caps, superscript, no proofing.*: "Board"/);
    expect(formatting).toContain("line spacing exactly 15 pt");
    expect(formatting).toContain("page break before, outline level 2");
    expect(
      (await call("format_paragraph", { handles: [handle], format: { outlineLevel: 12 } })).error,
    ).toBe(true);
    expect((await call("format_text", { handle, format: { underline: "zigzag" } })).error).toBe(
      true,
    );
    expect((await call("save", {})).text).toMatch(/report\.agent\.docx/);
    await client.close();

    const pkg = await readPackage(readFileSync(join(root, "report.agent.docx")));
    const xml = pkg.text(pkg.mainDocument);
    expect(xml).toMatch(/<w:rPrChange [^>]*w:author="Agent"/);
    expect(xml).toMatch(/<w:pPrChange [^>]*w:author="Agent"/);
    for (const element of [
      "<w:smallCaps/>",
      '<w:u w:val="dotted"/>',
      '<w:vertAlign w:val="superscript"/>',
      "<w:noProof/>",
      "<w:pageBreakBefore/>",
      '<w:outlineLvl w:val="1"/>',
      'w:lineRule="exact"',
    ])
      expect(xml).toContain(element);
  });
});
