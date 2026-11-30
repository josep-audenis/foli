// Charts and SmartArt between Foli and Word (Phase 40, ADR-0022). Run after `pnpm build`, with Word:
//
//   node scripts/corpus/graphic-roundtrip.mjs make <dir>
//   powershell -ExecutionPolicy Bypass -File scripts/corpus/word-reference.ps1 `
//     -In <dir>/foli -Out <dir>/word
//   node scripts/corpus/graphic-roundtrip.mjs check <dir>
//
// `make` exports the corpus documents with graphics to <dir>/foli: as imported (<name>.docx) and
// edited (<name>-edited.docx): the first chart resized and wrapped square, the floating chart
// moved, a SmartArt graphic's alt text changed, and a chart and a SmartArt graphic copied (each
// copy with parts of its own). `check` reads what Word made of them (its `graphics`): each file
// opened, the unchanged one's graphics as Word's reference of the corpus file, the edited one's as
// Foli wrote them; and the unchanged export's chart, diagram and embedded parts byte for byte the
// corpus file's. Prints one line per document; exits 1 on any difference.

import { mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { parseDocument } from "../../packages/core/dist/index.js";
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
    failed ||= problems.length > 0;
    console.log(
      `${name}: ${problems.length ? problems.join("; ") : "Word reads Foli's graphics as written"}`,
    );
  }
  process.exit(failed ? 1 : 0);
}
