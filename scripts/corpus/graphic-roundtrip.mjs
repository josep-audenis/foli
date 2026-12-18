// Charts and SmartArt between Foli and Word (Phase 40, ADR-0022). Run after `pnpm build`, with Word:
//
//   node scripts/corpus/graphic-roundtrip.mjs make <dir>
//   powershell -ExecutionPolicy Bypass -File scripts/corpus/word-reference.ps1 `
//     -In <dir>/foli -Out <dir>/word
//   powershell -ExecutionPolicy Bypass -File scripts/corpus/chart-data-word.ps1 `
//     -In <dir>/foli -Out <dir>/word
//   node scripts/corpus/graphic-roundtrip.mjs check <dir>
//
// `make` exports the corpus documents with graphics to <dir>/foli: as imported (<name>.docx) and
// edited (<name>-edited.docx): the first chart resized and wrapped square, the floating chart
// moved, a SmartArt graphic's alt text changed, and a chart and a SmartArt graphic copied (each
// copy with parts of its own). `check` reads what Word made of them (its `graphics`): each file
// opened, the unchanged one's graphics as Word's reference of the corpus file, the edited one's as
// Foli wrote them; and the unchanged export's chart, diagram and embedded parts byte for byte the
// corpus file's. A third copy (<name>-data.docx, Phase 45) has each drawn chart's first value,
// category and series name and its title changed through core's commands, the first chart a
// row and a series more: `check` reads what Word draws and what Edit Data reads from the
// workbook (`chart-data-word.ps1`) and wants the edits in both. Prints one line per document;
// exits 1 on any difference.

import { mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  chartData,
  createEditor,
  parseDocument,
  setChartData,
  setChartTitle,
} from "../../packages/core/dist/index.js";
import { exportDocx, importDocx, readPackage } from "../../packages/docx/dist/index.js";

const [mode, dir] = process.argv.slice(2);
if ((mode !== "make" && mode !== "check") || !dir) {
  console.error("Usage: node scripts/corpus/graphic-roundtrip.mjs make|check <dir>");
  process.exit(2);
}
const root = join(import.meta.dirname, "..", "..");
const corpus = join(root, "corpus", "word");
const reference = join(root, "corpus", "reference", "word");
const EMU_PER_PT = 12_700;

/** Every graphic node of the body, in document order, with the paragraph holding it. */
function graphics(node, out = [], parent = null) {
  if (node.type === "graphic") out.push({ node, parent });
  for (const child of node.content ?? []) graphics(child, out, node);
  return out;
}

const names = readdirSync(corpus).filter((name) => name.endsWith(".docx"));
const read = async (name) => importDocx(new Uint8Array(readFileSync(join(corpus, name))));

if (mode === "make") {
  mkdirSync(join(dir, "foli"), { recursive: true });
  for (const name of names) {
    const { document, package: pkg } = await read(name);
    const found = graphics(document.content);
    if (!found.length) continue;
    writeFileSync(join(dir, "foli", name), await exportDocx(document, pkg));
    const edited = structuredClone(document);
    const all = graphics(edited.content);
    const first = all.find((g) => !g.node.attrs.float)?.node;
    if (first)
      first.attrs = {
        ...first.attrs,
        width: 180 * EMU_PER_PT,
        height: 120 * EMU_PER_PT,
        float: {
          horizontal: { relativeTo: "column", offset: 0 },
          vertical: { relativeTo: "paragraph", offset: 0 },
          wrap: "square",
        },
      };
    const floating = all.find((g) => g !== all[0] && g.node.attrs.float)?.node;
    if (floating?.attrs.float?.horizontal?.offset !== undefined)
      floating.attrs.float.horizontal.offset -= 20 * EMU_PER_PT;
    const smart = all.find((g) => g.node.attrs.kind === "smartArt");
    if (smart) smart.node.attrs = { ...smart.node.attrs, alt: "Edited SmartArt" };
    // A copy of a chart and of a SmartArt graphic, beside them.
    for (const kind of ["chart", "smartArt"]) {
      const original = all.find((g) => g.node.attrs.kind === kind && !g.node.attrs.float);
      if (original?.parent)
        original.parent.content.push({
          type: "graphic",
          attrs: { ...structuredClone(original.node.attrs), alt: `Copied ${kind}` },
        });
    }
    writeFileSync(
      join(dir, "foli", name.replace(/\.docx$/, "-edited.docx")),
      await exportDocx(parseDocument(edited), pkg),
    );
    // Phase 45: each drawn chart's data and title edited, as a person does in Edit Data.
    const editor = createEditor({ document: parseDocument(structuredClone(document)) });
    const positions = [];
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === "graphic" && node.attrs.kind === "chart") positions.push(pos);
    });
    const expected = [];
    for (const [n, pos] of positions.entries()) {
      const data = chartData(editor.state.doc.nodeAt(pos));
      if (!data || data.locked) continue;
      const categories = [...data.categories];
      categories[0] = data.scatter ? "0.25" : data.numericCategories ? "2002-04-01" : "First";
      const series = data.series.map((s, i) => ({
        name: i === 0 ? `${s.name} edited` : s.name,
        values: i === 0 ? [42, ...s.values.slice(1)] : [...s.values],
      }));
      if (n === 0) {
        categories.push("Added");
        for (const s of series) s.values.push(1);
        series.push({ name: "Added series", values: categories.map((_, k) => k + 1) });
      }
      const run = (command) => {
        if (!command(editor.state, (tr) => editor.dispatch(tr)))
          throw new Error(`${name}: chart ${n + 1} not edited`);
      };
      run(setChartData(pos, { categories, series }));
      run(setChartTitle(pos, `Edited chart ${n + 1}`));
      const after = chartData(editor.state.doc.nodeAt(pos));
      expected.push({
        title: after.title,
        series: after.series,
        firstCategory: data.numericCategories ? null : after.categories[0],
      });
    }
    writeFileSync(
      join(dir, "foli", name.replace(/\.docx$/, "-data.docx")),
      await exportDocx(editor.getDocument(), pkg),
    );
    writeFileSync(
      join(dir, "foli", name.replace(/\.docx$/, "-data.expect.json")),
      `${JSON.stringify(expected, null, 2)}\n`,
    );
    console.log(`${name}: written`);
  }
} else {
  let failed = false;
  const json = (path) => JSON.parse(readFileSync(path, "utf8").replace(/^﻿/, ""));
  const near = (a, b) => Math.abs(a - b) <= 0.6;
  for (const name of names) {
    const { document } = await read(name);
    if (!graphics(document.content).length) continue;
    const problems = [];
    const want = json(join(reference, name.replace(/\.docx$/, ".json"))).graphics;
    const plain = json(join(dir, "word", name.replace(/\.docx$/, ".json")));
    const edited = json(join(dir, "word", name.replace(/\.docx$/, "-edited.json")));
    if (!plain.opened) problems.push(`unchanged: not opened (${plain.error})`);
    if (!edited.opened) problems.push(`edited: not opened (${edited.error})`);
    // Unchanged: Word finds the graphics where its reference of the corpus file has them.
    if (plain.graphics.length !== want.length)
      problems.push(`unchanged: ${plain.graphics.length} graphics, wanted ${want.length}`);
    for (const [i, g] of want.entries()) {
      const got = plain.graphics[i];
      if (!got || got.kind !== g.kind || !near(got.width, g.width) || !near(got.height, g.height))
        problems.push(
          `unchanged graphic ${i}: Word ${JSON.stringify(got)}, wanted ${JSON.stringify(g)}`,
        );
    }
    // Its parts: as the corpus file has them.
    const before = await readPackage(new Uint8Array(readFileSync(join(corpus, name))));
    const after = await readPackage(new Uint8Array(readFileSync(join(dir, "foli", name))));
    for (const part of before.parts)
      if (/\/(charts|diagrams|embeddings)\//.test(part.name)) {
        const out = after.part(part.name)?.data;
        if (!out || Buffer.compare(Buffer.from(out), Buffer.from(part.data)) !== 0)
          problems.push(`unchanged: ${part.name} not byte for byte`);
      }
    // Edited: two graphics more (the copies), the first one floating at its new size.
    if (edited.graphics.length !== want.length + 2)
      problems.push(`edited: ${edited.graphics.length} graphics, wanted ${want.length + 2}`);
    const resized = edited.graphics.find(
      (g) => g.float && near(g.width, 180) && near(g.height, 120),
    );
    if (!resized) problems.push("edited: no chart 180 by 120 pt floating");
    for (const alt of ["Copied chart", "Copied smartArt", "Edited SmartArt"])
      if (!edited.graphics.some((g) => g.alt === alt)) problems.push(`edited: no graphic "${alt}"`);
    // Phase 45: the data edited, in Word's chart and in Edit Data.
    const expect = json(join(dir, "foli", name.replace(/\.docx$/, "-data.expect.json")));
    const word = json(join(dir, "word", name.replace(/\.docx$/, "-data.charts.json")));
    if (!word.opened) problems.push(`data: not opened (${word.error})`);
    const num = (v) => (v === null || v === "" ? null : Number(v));
    const sameSeries = (got, want) =>
      got?.length === want.length &&
      want.every(
        (s, i) =>
          got[i].name === s.name &&
          s.values.every(
            (v, k) => num(got[i].values[k]) === v || (v === null && !got[i].values[k]),
          ),
      );
    for (const want of expect) {
      const got = word.charts?.find((c) => c.drawn.title === want.title);
      if (!got) {
        problems.push(`data: no chart titled "${want.title}"`);
        continue;
      }
      if (!sameSeries(got.drawn.series, want.series))
        problems.push(`data: "${want.title}" drawn ${JSON.stringify(got.drawn.series)}`);
      if (got.editData?.error || !sameSeries(got.editData?.series, want.series))
        problems.push(`data: "${want.title}" in Edit Data ${JSON.stringify(got.editData)}`);
      const header = got.cells?.[0] ?? [];
      for (const s of want.series)
        if (!header.includes(s.name)) problems.push(`data: "${want.title}" cells lack ${s.name}`);
      if (want.firstCategory !== null && got.cells?.[1]?.[0] !== want.firstCategory)
        problems.push(`data: "${want.title}" first category ${got.cells?.[1]?.[0]}`);
    }
    failed ||= problems.length > 0;
    console.log(
      `${name}: ${problems.length ? problems.join("; ") : "Word reads Foli's graphics as written"}`,
    );
  }
  process.exit(failed ? 1 : 0);
}
