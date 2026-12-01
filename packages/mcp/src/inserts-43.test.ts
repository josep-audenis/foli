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

describe("insert's kinds through the server (43.4)", () => {
  for (const untracked of [false, true])
    it(`inserts an equation and a date tracked; a content control ${untracked ? "untracked with" : "refused without"} --untracked`, async () => {
      const root = mkdtempSync(join(tmpdir(), "foli-mcp-"));
      made.push(root);
      copyFileSync(new URL("05-business-letter.docx", CORPUS), join(root, "letter.docx"));
      const client = await connect(
        foliServer({ root, version: "0.0.0", author: "Agent", untracked }),
      );
      const call = async (name: string, args: Record<string, unknown>) => {
        const result = await client.callTool({ name, arguments: args });
        return {
          text: (result.content as { text: string }[])[0]?.text ?? "",
          error: result.isError === true,
        };
      };
      await call("open", { path: "letter.docx" });
      const read = (await call("read", { limit: 2000 })).text;
      const handle = /^\[(b\d+)\] Normal: \S/m.exec(read)?.[1] as string;
      const equation = await call("insert", { handle, what: "equation", math: "x^2" });
      expect(equation.text).toMatch(/changed: .*\[equation[^\]]*: x2\]/);
      expect((await call("insert", { handle, what: "date", format: "yyyy" })).error).toBe(false);
      const control = await call("insert", {
        handle,
        what: "content_control",
        control: "text",
        name: "Reference",
      });
      expect(control.error).toBe(!untracked);
      // Without the option the kind and its options are not offered at all.
      expect(control.text).toMatch(untracked ? /Untracked.*a content control/ : /Wrong arguments/);
      const { tools } = await client.listTools();
      const insert = tools.find((t) => t.name === "insert");
      expect(insert?.description).toMatch(
        untracked ? /Untracked: bookmark/ : /cover pages need --untracked/,
      );
      expect(JSON.stringify(insert?.inputSchema).includes("cover_page")).toBe(untracked);
      expect((await call("save", {})).text).toMatch(/letter\.agent\.docx/);
      await client.close();
      const pkg = await readPackage(readFileSync(join(root, "letter.agent.docx")));
      const xml = pkg.text(pkg.mainDocument) ?? "";
      expect(xml).toMatch(/<m:oMath><m:sSup><m:sSupPr><m:ctrlPr><w:ins [^>]*w:author="Agent"/);
      expect(xml).toContain('DATE \\@ "yyyy"');
      expect(xml.includes('<w:alias w:val="Reference"/>')).toBe(untracked);
    });
});
