import { copyFileSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  type ChartDataEdit,
  chartData,
  createEditor,
  type Node,
  setChartData,
  setChartTitle,
} from "@folijs/core";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { afterEach, describe, expect, it } from "vitest";
import { foliServer } from "./server.js";
import { connect } from "./testing/client.js";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const made: string[] = [];
afterEach(() => {
  for (const dir of made.splice(0)) rmSync(dir, { recursive: true, force: true });
});

/** Each drawn chart's edit, as 45.6's e2e makes it: a category, a value, a name, the title. */
function edits(node: Node, n: number): (ChartDataEdit & { title: string }) | null {
  const data = chartData(node);
  if (!data || data.locked) return null;
  const categories = [...data.categories];
  categories[0] = data.scatter ? "0.25" : data.numericCategories ? "2002-04-01" : "First";
  const series = data.series.map((s, i) => ({
    name: i === 0 ? `${s.name} edited` : s.name,
    values: i === 0 ? [42, ...s.values.slice(1)] : [...s.values],
  }));
  return { categories, series, title: `Edited chart ${n}` };
}

/** A package's parts by name (their bytes as Latin-1 text: a difference shows). */
const parts = async (bytes: Uint8Array) => {
  const pkg = await readPackage(bytes);
  return Object.fromEntries(
    pkg.parts.map((p) => [p.name, new TextDecoder("latin1").decode(p.data)]),
  );
};

describe("a chart's data edited through the MCP server (45.6)", () => {
  it("gives the file the editor's commands give", async () => {
    const bytes = readFileSync(new URL("14-charts-smartart.docx", CORPUS));
    // The editor's way: Edit Data's commands.
    const { document, package: pkg } = await importDocx(bytes);
    const editor = createEditor({ document });
    const wanted: (ReturnType<typeof edits> | null)[] = [];
    editor.state.doc.descendants((node) => {
      if (node.type.name === "graphic" && node.attrs.kind === "chart")
        wanted.push(edits(node, wanted.length + 1));
    });
    expect(wanted.filter(Boolean)).toHaveLength(8);
    for (const [n, edit] of wanted.entries()) {
      if (!edit) continue;
      let pos = -1;
      let k = 0;
      editor.state.doc.descendants((node, at) => {
        if (node.type.name === "graphic" && node.attrs.kind === "chart" && k++ === n) pos = at;
      });
      expect(
        editor.run(setChartData(pos, edit)),
        `data ${n} ${JSON.stringify(edit.categories)}`,
      ).toBe(true);
      expect(editor.run(setChartTitle(pos, edit.title)), `title ${n}`).toBe(true);
    }
    const reference = await exportDocx(editor.getDocument(), pkg);

    // The agent's: object's chart, through the server.
    const root = mkdtempSync(join(tmpdir(), "foli-mcp-"));
    made.push(root);
    copyFileSync(new URL("14-charts-smartart.docx", CORPUS), join(root, "charts.docx"));
    const client = await connect(
      foliServer({ root, version: "0.0.0", author: "Agent", untracked: true }),
    );
    const call = async (name: string, args: Record<string, unknown>) => {
      const result = await client.callTool({ name, arguments: args });
      return {
        text: (result.content as { text: string }[])[0]?.text ?? "",
        error: result.isError === true,
      };
    };
    await call("open", { path: "charts.docx" });
    const read = (await call("read", {})).text;
    const handles = [...read.matchAll(/\[chart (o\d+)/g)].map((m) => m[1] as string);
    expect(handles).toHaveLength(9);
    for (const [n, edit] of wanted.entries()) {
      if (!edit) continue;
      const done = await call("object", { handle: handles[n], chart: edit });
      expect(done.error, done.text).toBe(false);
    }
    const saved = await call("save", { path: "out.docx" });
    expect(saved.error, saved.text).toBe(false);
    const agent = readFileSync(join(root, "out.docx"));
    expect(await parts(agent)).toEqual(await parts(reference));
    // And the edits are in it: each chart's category, value, name and title read back.
    const back = await importDocx(agent);
    const readBack: ReturnType<typeof chartData>[] = [];
    createEditor({ document: back.document }).state.doc.descendants((node) => {
      if (node.type.name === "graphic" && node.attrs.kind === "chart")
        readBack.push(chartData(node));
    });
    for (const [n, edit] of wanted.entries()) {
      if (!edit) continue;
      expect(readBack[n]?.title).toBe(edit.title);
      expect(readBack[n]?.series[0]).toMatchObject(edit.series[0] as object);
      if (!readBack[n]?.numericCategories || readBack[n]?.scatter)
        expect(readBack[n]?.categories[0]).toBe(edit.categories[0]);
      else expect(readBack[n]?.categories[0]).toBe("4/1/2002");
    }
    expect(await parts(agent)).not.toEqual(await parts(bytes));
  });
});
