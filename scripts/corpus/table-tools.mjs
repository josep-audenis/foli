// Phase 36's table tools between Foli and Word (36.6). Run after `pnpm build`, with Word:
//
//   node scripts/corpus/table-tools.mjs make <dir>
//   powershell -ExecutionPolicy Bypass -File scripts/corpus/table-tools-word.ps1 -In <dir> -Out <dir>/word.json
//   node scripts/corpus/table-tools.mjs check <dir>
//
// `make` takes every corpus document with tables, and a new document with a table from Insert ▸
// Table (00-new), and edits its first table as a person would with Phase 36's commands: Word's
// Grid Table 4 - Accent 1 from the gallery, Header Row, Total Row and Banded Columns on, centered, its first
// row at least half an inch, the first cell's outside borders a red ¾ pt double line and its
// text turned downwards, then AutoFit Window; each is exported to <dir>. `check` reads what
// Word 16 made of them (table-tools-word.ps1) and says, per document, whether Word sees each of
// those as Foli set it. Exits 1 on any difference.

import { mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  autoFitTable,
  createDocument,
  createEditor,
  insertTable,
  setCellBorders,
  setTableProperties,
  setTableStyle,
  setTableStyleOptions,
  setTextDirection,
  setTrackChanges,
} from "../../packages/core/dist/index.js";
import { exportDocx, importDocx } from "../../packages/docx/dist/index.js";

const [mode, dir] = process.argv.slice(2);
if ((mode !== "make" && mode !== "check") || !dir) {
  console.error("Usage: node scripts/corpus/table-tools.mjs make|check <dir>");
  process.exit(2);
}
const root = join(import.meta.dirname, "..", "..");
const corpus = join(root, "corpus", "word");
const PEN = { style: "double", size: 6, space: 0, color: "FF0000" };

/** Phase 36's commands on the first top-level table, the caret in its first cell. */
function edit(editor) {
  let cell = -1;
  editor.state.doc.forEach((node, offset) => {
    if (cell < 0 && node.type.name === "table") cell = offset + 3;
  });
  if (cell < 0) return false;
  editor.select(cell + 1);
  const steps = [
    setTableStyle("Grid Table 4 Accent 1"),
    setTableStyleOptions({ headerRow: true, totalRow: true, bandedColumns: true }),
    setTableProperties({ justification: "center", rowHeight: { value: 720, rule: "atLeast" } }),
    setCellBorders("outside", PEN),
    setTextDirection("tbRl"),
    autoFitTable("window"),
  ];
  return steps.every((step) => editor.run(step));
}

if (mode === "make") {
  mkdirSync(dir, { recursive: true });
  for (const name of readdirSync(corpus)
    .filter((n) => n.endsWith(".docx"))
    .sort()) {
    const { document, package: pkg } = await importDocx(readFileSync(join(corpus, name)));
    if (!(document.content.content ?? []).some((b) => b.type === "table")) continue;
    const editor = createEditor({ document });
    // Not tracked: the grid (AutoFit) does not change while changes are tracked.
    editor.run(setTrackChanges(false));
    if (!edit(editor)) {
      console.error(`${name}: an edit did not apply`);
      process.exitCode = 1;
      continue;
    }
    writeFileSync(join(dir, name), await exportDocx(editor.getDocument(), pkg));
    console.log(`${name}: written`);
  }
  const editor = createEditor({ document: createDocument() });
  editor.select(1);
  editor.run(insertTable(4, 3));
  if (!edit(editor)) throw new Error("00-new: an edit did not apply");
  writeFileSync(join(dir, "00-new.docx"), await exportDocx(editor.getDocument()));
  console.log("00-new.docx: written");
} else {
  const word = JSON.parse(readFileSync(join(dir, "word.json"), "utf8"));
  /** What Word says when it reads what Foli set (Word's enumerations: WdRowAlignment…). */
  const expected = {
    opened: true,
    style: "Grid Table 4 - Accent 1",
    headerRow: true,
    totalRow: true,
    bandedColumns: true,
    alignment: 1, // wdAlignRowCenter
    preferredWidthType: 2, // wdPreferredWidthPercent
    cellWidthType: 2, // its share in percent
    heightRule: 1, // wdRowHeightAtLeast
    height: 36, // points
    topLine: 7, // wdLineStyleDouble
    topColor: 255, // red, as Word's BGR number
    orientation: 3, // wdTextOrientationDownward
  };
  let failed = false;
  for (const [name, got] of Object.entries(word)) {
    const wrong = Object.entries(expected).filter(([key, value]) => got[key] !== value);
    // 100 %; Word answers "undefined" (9999999) for a table whose rows carry table property
    // exceptions of their own (02, 06), whatever its width.
    if (got.preferredWidth !== 100 && got.preferredWidth !== 9999999)
      wrong.push(["preferredWidth", got.preferredWidth]);
    if (got.error) wrong.push(["error", got.error]);
    failed ||= wrong.length > 0;
    console.log(
      wrong.length
        ? `${name}: ${wrong.map(([key]) => `${key} ${JSON.stringify(got[key])}`).join(", ")}`
        : `${name}: as Foli set it (${got.tables} tables, first ${got.rows} rows)`,
    );
  }
  if (failed) process.exit(1);
}
