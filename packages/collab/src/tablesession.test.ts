import {
  autoFitTable,
  CellSelection,
  type Command,
  createDocument,
  deleteCells,
  deleteColumns,
  deleteRows,
  type Editor,
  insertCells,
  insertColumn,
  insertRow,
  mergeCells,
  type NodeJSON,
  redo,
  setCellShading,
  sort,
  splitCells,
  splitTable,
  TextSelection,
  tableToText,
  textToTable,
  undo,
} from "@folijs/core";
import { gridOf } from "@folijs/core/internal";
import { describe, expect, it } from "vitest";
import { sessionOf } from "./testing/session.js";

/**
 * Random sessions of two people in one table (Phase 53), over the hub: whatever they do, every
 * word typed is there once, in the cell it was typed in, unless someone deleted it.
 *
 * Where a word belongs is known from a second run of the same session, whose paragraphs all have
 * an indent of their own: none can be taken for another there, as those of the first (repeated
 * figures, blank cells) can.
 */

const SEEDS = Number(process.env.FOLI_SEEDS ?? 120);
const FIRST = Number(process.env.FOLI_FIRST_SEED ?? 1);

/** A small generator of the same numbers each time. */
const generator = (seed: number) => () => {
  seed = (seed + 0x6d2b79f5) | 0;
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
};

type Doc = Editor["state"]["doc"];
type Found = { node: Doc; pos: number };

const textOf = (node: Doc): string =>
  node.isTextblock
    ? node.content.content.map((n) => (n.type.name === "tab" ? "→" : n.textContent)).join("")
    : node.type.name === "table"
      ? `[${node.content.content.map((row) => row.content.content.map((cell) => `${cell.attrs.vMerge === "continue" ? "^" : ""}${cell.content.content.map(textOf).join("|")}`).join(", ")).join(" / ")}]`
      : node.content.content.map(textOf).join("|");
const shape = ({ state }: Editor) => state.doc.content.content.map(textOf).join(" ; ");
const wordsOf = (editor: Editor): string[] => shape(editor).match(/<\d+>/g) ?? [];

/** The words in each cell or paragraph, by its place. */
const wordsByCell = ({ state }: Editor): string => {
  const out: string[] = [];
  state.doc.descendants((node) => {
    if (node.type.name !== "tableCell" && !node.isTextblock) return true;
    out.push((node.textContent.match(/<\d+>/g) ?? []).sort().join(""));
    return false;
  });
  return out.join(",");
};

const tablesOf = ({ state }: Editor): Found[] => {
  const out: Found[] = [];
  state.doc.forEach((node, pos) => {
    if (node.type.name === "table") out.push({ node, pos });
  });
  return out;
};

/** What of the tables' structure is wrong: a cell merged under none, more columns than there are. */
const broken = (editor: Editor): string[] =>
  tablesOf(editor).flatMap(({ node }) => {
    const out: string[] = [];
    let above = new Set<string>();
    const grid = (node.attrs.grid as number[]).length;
    node.forEach((row) => {
      const here = new Set<string>();
      let column = (row.attrs.gridBefore as number | null) ?? 0;
      row.forEach((cell) => {
        const span = (cell.attrs.gridSpan as number | null) ?? 1;
        const key = `${column}:${span}`;
        if (cell.attrs.vMerge === "continue" && !above.has(key)) out.push("covered under nothing");
        if (cell.attrs.vMerge) here.add(key);
        column += span;
      });
      if (column > grid) out.push(`${column} of ${grid} columns`);
      above = here;
    });
    return out;
  });

/** What a session did, and what is there after it. */
interface Ran {
  /** Which words are in which cell. */
  cells: string;
  /**
   * Someone deleted cells, or undid a merge: which of several alike it was is not to be told by
   * those who receive it (docs/limitations.md).
   */
  unclear: boolean;
  log: string[];
}

function run(seed: number, apart: boolean): Ran {
  const next = generator(seed);
  const pick = <T>(list: readonly T[]): T => list[Math.floor(next() * list.length)] as T;
  const words = pick([
    ["0", "0", "5", "10", ""],
    ["a", "", "", "7", "7"],
    ["", "tea", "ale", "0", "a b"],
  ]);
  let own = 0;
  const p = (text = ""): NodeJSON => ({
    type: "paragraph",
    ...(apart ? { attrs: { indent: { left: ++own } } } : {}),
    content: text
      .split(/(\t)/)
      .filter(Boolean)
      .map((t) => (t === "\t" ? { type: "tab" } : { type: "text", text: t })),
  });
  const cell = () => (next() < 0.15 ? [p(pick(words)), p(pick(words))] : [p(pick(words))]);
  const columns = pick([2, 3, 3, 4]);
  const line = () => Array.from({ length: columns }, () => pick(words)).join("\t");
  const start: NodeJSON =
    next() < 0.75
      ? {
          type: "table",
          attrs: { grid: Array(columns).fill(2000) },
          content: Array.from({ length: pick([2, 3, 4]) }, () => ({
            type: "tableRow",
            content: Array.from({ length: columns }, () => ({
              type: "tableCell",
              attrs: { width: { value: 2000, type: "dxa" } },
              content: cell(),
            })),
          })),
        }
      : p(line());
  const content =
    start.type === "table"
      ? [p("begin"), start, p("end")]
      : [p("begin"), start, p(line()), p(pick([line(), ""])), p("end")];
  const { a, b, settle } = sessionOf(createDocument({ type: "doc", content }));
  const log: string[] = [];
  let unclear = false;
  let merged = false;
  let typed = 0;
  /**
   * Words that may be gone: typed in what someone deleted, or undid, at the same time, or in a new
   * blank paragraph of a change that gave way to someone else's.
   */
  const loose = new Set<string>();

  /** A paragraph between the first and the last. */
  const place = (editor: Editor, at: number): Found => {
    const found: Found[] = [];
    editor.state.doc.descendants((node, pos) => {
      if (node.isTextblock) found.push({ node, pos });
      // Not in a cell a merge covers: nobody sees it.
      return !node.isTextblock && node.attrs.vMerge !== "continue";
    });
    const inside = found.slice(1, -1);
    return (inside[Math.floor(at * inside.length)] ?? found[0]) as Found;
  };
  const type = (editor: Editor, changed: ReadonlySet<Editor>): string => {
    const { node, pos } = place(editor, next());
    const word = `<${++typed}>`;
    if (!node.content.size && changed.has(editor)) loose.add(word);
    editor.select(pos + 1 + Math.floor(next() * (node.content.size + 1)));
    editor.commands.insertText(word);
    return word;
  };
  const cells = (editor: Editor, at: number, to: number): boolean => {
    const found = tablesOf(editor)[0];
    if (!found) return false;
    const grid = gridOf(found.node, found.pos);
    const [first, last] = [at, to].map((x) => grid[Math.floor(x * grid.length)]?.pos ?? 0);
    const selection = CellSelection.create(editor.state.doc, first as number, last as number);
    editor.dispatch(editor.state.tr.setSelection(selection));
    return true;
  };
  const change = (editor: Editor): string => {
    const [at, to, flag] = [next(), next(), next() < 0.5];
    const separator = pick(["\t", ";", "\n"]);
    const parts = { rows: pick([1, 2]), columns: pick([2, 1, 3]) };
    const name = pick([
      ...["sort", "split", "toText", "toText", "insert", "cells", "merge", "column", "shade"],
      ...["shade", "row", "fit", "deleteCells", "deleteRows", "deleteColumns"],
    ]);
    const commands: Record<string, Command> = {
      sort: sort({ keys: [{ field: 0, type: "text", descending: flag }] }),
      split: splitTable,
      toText: tableToText({ separator }),
      insert: insertCells(flag ? "right" : "down"),
      cells: splitCells(parts),
      merge: mergeCells,
      column: insertColumn(flag ? 1 : -1),
      shade: setCellShading("FF0000"),
      row: insertRow(flag ? 1 : -1),
      fit: autoFitTable("window"),
      deleteCells: deleteCells(flag ? "left" : "up"),
      deleteRows,
      deleteColumns,
    };
    if (!cells(editor, at, name === "merge" || name === "shade" ? to : at)) {
      // No table: the lines between become one.
      const { doc } = editor.state;
      const last = doc.content.size - (doc.lastChild?.nodeSize ?? 0) - 1;
      const first = (doc.firstChild?.nodeSize ?? 0) + 1;
      if (last <= first) return "nothing";
      editor.dispatch(editor.state.tr.setSelection(TextSelection.create(doc, first, last)));
      const command = textToTable(separator === "\n" ? { separator, columns: parts.columns } : {});
      return `toTable ${editor.run(command)}`;
    }
    const done = editor.run(commands[name] as Command);
    if (done && name.startsWith("delete")) unclear = true;
    if (done && name === "merge") merged = true;
    return `${name} ${done}`;
  };

  for (let round = 0; round < 4; round++) {
    const fresh: string[] = [];
    let taken = false;
    const changed = new Set<Editor>();
    for (let n = 1 + Math.floor(next() * 5); n > 0; n--) {
      const editor = pick([a, b]);
      const before = new Set(wordsOf(editor));
      const kind = next();
      let what: string;
      if (kind < 0.45) {
        what = type(editor, changed);
        fresh.push(what);
      } else if (kind < 0.8) {
        what = change(editor);
        changed.add(editor);
      } else {
        what = kind < 0.93 ? "undo" : "redo";
        if (merged) unclear = true;
        editor.run(kind < 0.93 ? undo : redo);
      }
      const after = new Set(wordsOf(editor));
      for (const word of before) if (!after.has(word)) loose.add(word);
      if (/undo|redo|delete/.test(what)) taken = true;
      log.push(`${editor === a ? "a" : "b"} ${what}: ${shape(editor)}`);
    }
    if (taken) for (const word of fresh) loose.add(word);
    settle();
    log.push(`= ${shape(a)}`);
    const there = wordsOf(a);
    const trail = `seed ${seed}${apart ? " apart" : ""}\n${log.join("\n")}`;
    expect(new Set(there).size, `a word twice, ${trail}`).toBe(there.length);
    for (let i = 1; i <= typed; i++)
      if (!loose.has(`<${i}>`)) expect(there, `<${i}> lost, ${trail}`).toContain(`<${i}>`);
    expect(broken(a), trail).toEqual([]);
  }
  return { cells: wordsByCell(a), unclear, log };
}

describe("any change of a table against any other, and typing", () => {
  it("every word is there once, where it was typed, unless it was deleted", () => {
    const wrong: string[] = [];
    for (let seed = FIRST; seed < FIRST + SEEDS; seed++) {
      let ran: Ran | undefined;
      try {
        ran = run(seed, false);
        const known = run(seed, true);
        if (!ran.unclear && ran.cells !== known.cells)
          wrong.push(
            `seed ${seed}\n${ran.log.join("\n")}\n-- known apart\n${known.log.join("\n")}`,
          );
      } catch (error) {
        wrong.push(`seed ${seed}: ${error instanceof Error ? error.message : error}`);
      }
    }
    if (process.env.FOLI_SEEDS) console.log(`${wrong.length} of ${SEEDS} wrong`);
    expect(wrong.slice(0, Number(process.env.FOLI_SHOW ?? 2)).join("\n\n")).toBe("");
  }, 600_000);
});
