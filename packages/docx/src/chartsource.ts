/**
 * Where a chart's data is (Phase 45, ADR-0025): the formulas of a chart part's series, read as
 * the grid Word lays a chart's data out in (one sheet; the categories, a scatter's x, in a column;
 * each series' values in the next columns over the same rows, its name in the cell above), and the
 * workbook the part names. Read on import (`chart.data`) and again on export, to write an edited
 * chart's part and workbook.
 */
import type { XmlElement } from "./xml.js";

const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Where a chart's data is: Foli edits `workbook`'s (ADR-0025). @internal */
export type ChartDataKind = "workbook" | "linked" | "cache" | "ranges";

/**
 * The grid of a chart's data in its workbook: the sheet (as a formula names it, quotes kept), the
 * categories' column (0 for A) and rows, each series' column, the names' row above the first.
 * @internal
 */
export interface ChartGrid {
  /** As the formulas write it: `Sheet1` or `'My sheet'`. */
  readonly sheetRef: string;
  /** The sheet's name. */
  readonly sheet: string;
  readonly column: number;
  readonly first: number;
  readonly last: number;
  readonly series: number;
}

/** A chart part's series elements (`c:ser`) of its one chart group, by `c:order`. @internal */
export function seriesOf(group: XmlElement): XmlElement[] {
  const order = (ser: XmlElement) => Number(plainOf(kidOf(ser, "order"), "val") ?? Number.NaN) || 0;
  return elementsOf(group)
    .filter((e) => e.ns === CHART && e.local === "ser")
    .sort((a, b) => order(a) - order(b));
}

/** The one chart group of a part's plot area (`c:barChart`…), if it has one. @internal */
export function groupOf(space: XmlElement): XmlElement | undefined {
  const plot = kidOf(kidOf(space, "chart"), "plotArea");
  const groups = plot
    ? elementsOf(plot).filter((e) => e.ns === CHART && e.local.endsWith("Chart"))
    : [];
  return groups.length === 1 ? groups[0] : undefined;
}

const elementsOf = (el: XmlElement) =>
  el.children.filter((c): c is XmlElement => c.kind === "element");
/** A chart child `local` of `el`. @internal */
export const kidOf = (el: XmlElement | undefined, local: string) =>
  el ? elementsOf(el).find((c) => c.ns === CHART && c.local === local) : undefined;
const plainOf = (el: XmlElement | undefined, local: string) =>
  el?.attributes.find((a) => a.ns === "" && a.local === local)?.value;
const textOf = (el: XmlElement | undefined): string =>
  el
    ? el.children
        .map((c) => (c.kind === "text" ? c.text : c.kind === "element" ? textOf(c) : ""))
        .join("")
    : "";

/** `A` → 0, `AB` → 27. @internal */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
/** 0 → `A`, 27 → `AB`. @internal */
export function columnName(index: number): string {
  let out = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26))
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  return out;
}

/** A formula naming one cell or one range of a sheet: `Sheet1!$A$2:$A$5`. @internal */
export function rangeOf(formula: string) {
  const m =
    /^\s*('(?:[^']|'')+'|[^'![\]:]+)!\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?\s*$/.exec(
      formula,
    );
  if (!m) return undefined;
  const sheetRef = m[1] as string;
  const sheet = sheetRef.startsWith("'") ? sheetRef.slice(1, -1).replace(/''/g, "'") : sheetRef;
  const left = columnIndex(m[2] as string);
  const top = Number(m[3]);
  const right = m[4] ? columnIndex(m[4]) : left;
  const bottom = m[5] ? Number(m[5]) : top;
  if (right < left || bottom < top || top < 1) return undefined;
  return { sheetRef, sheet, left, top, right, bottom };
}

const formulaOf = (source: XmlElement | undefined, ref: "strRef" | "numRef") =>
  textOf(kidOf(kidOf(source, ref), "f"));

/**
 * Where the chart part `space` keeps its data: `kind`, and for `workbook` the grid and the
 * relationship id of its workbook. `rels` are the part's relationships.
 * @internal
 */
export function chartSource(
  space: XmlElement,
  rels: readonly { id: string; type: string; external: boolean; partName?: string | undefined }[],
  exists: (partName: string) => boolean,
): { kind: ChartDataKind; grid?: ChartGrid; workbook?: string } {
  const external = kidOf(space, "externalData");
  const id = external?.attributes.find((a) => a.ns === R && a.local === "id")?.value;
  const rel = id === undefined ? undefined : rels.find((r) => r.id === id);
  if (rel?.external) return { kind: "linked" };
  const group = groupOf(space);
  const all = group ? seriesOf(group) : [];
  // A formula naming another workbook (`[1]Sheet1!…`).
  const anyFormula = space && JSON.stringify(formulas(space));
  if (anyFormula && /\[\d+\]/.test(anyFormula)) return { kind: "linked" };
  if (!rel || !rel.partName || !exists(rel.partName) || !/\/package$/.test(rel.type))
    return { kind: "cache" };
  if (!group || !all.length || hasFiltered(space)) return { kind: "ranges" };
  const scatter = group.local === "scatterChart";
  let grid: ChartGrid | undefined;
  for (const [i, ser] of all.entries()) {
    const name = rangeOf(formulaOf(kidOf(ser, "tx"), "strRef"));
    const catSource = kidOf(ser, scatter ? "xVal" : "cat");
    const cat = rangeOf(formulaOf(catSource, "strRef") || formulaOf(catSource, "numRef"));
    // A scatter's x are numbers.
    if (scatter && !kidOf(catSource, "numRef")) return { kind: "ranges" };
    const val = rangeOf(formulaOf(kidOf(ser, scatter ? "yVal" : "val"), "numRef"));
    if (!name || !cat || !val) return { kind: "ranges" };
    if (cat.left !== cat.right || val.left !== val.right) return { kind: "ranges" };
    if (name.left !== name.right || name.top !== name.bottom) return { kind: "ranges" };
    grid ??= {
      sheetRef: cat.sheetRef,
      sheet: cat.sheet,
      column: cat.left,
      first: cat.top,
      last: cat.bottom,
      series: all.length,
    };
    const same = (r: { sheet: string }) => r.sheet === grid?.sheet;
    if (
      !same(cat) ||
      !same(val) ||
      !same(name) ||
      cat.left !== grid.column ||
      cat.top !== grid.first ||
      cat.bottom !== grid.last ||
      val.left !== grid.column + 1 + i ||
      val.top !== grid.first ||
      val.bottom !== grid.last ||
      name.left !== val.left ||
      name.top !== grid.first - 1
    )
      return { kind: "ranges" };
    // Each cache as long as the grid (a category in its last row: import reads that many), no
    // point past it, within what a chart holds.
    const rows = grid.last - grid.first + 1;
    if (rows > MAX_ROWS) return { kind: "ranges" };
    const cats = cacheOf(catSource);
    const vals = cacheOf(kidOf(ser, scatter ? "yVal" : "val"));
    if (!fits(cats, rows, true) || !fits(vals, rows, false)) return { kind: "ranges" };
  }
  // Dates counted from 1904 (old Mac files): core types dates from 1900.
  const date1904 = kidOf(space, "date1904");
  if (date1904 && ["1", "true", undefined].includes(attrValue(date1904, "val")) && !scatter)
    if (all.some((ser) => kidOf(kidOf(ser, "cat"), "numRef"))) return { kind: "ranges" };
  return grid ? { kind: "workbook", grid, workbook: rel.partName } : { kind: "ranges" };
}

/** Most rows a chart's grid has (core's points). */
const MAX_ROWS = 4096;
const attrValue = (el: XmlElement | undefined, local: string) =>
  el?.attributes.find((a) => a.ns === "" && a.local === local)?.value;
/** A data source's cache (`c:strCache`, `c:numCache`). */
const cacheOf = (source: XmlElement | undefined) => {
  const ref = kidOf(source, "strRef") ?? kidOf(source, "numRef");
  return kidOf(ref, "strCache") ?? kidOf(ref, "numCache");
};
/** Whether `cache` counts `rows` points, none past them (and, `full`, one in the last row). */
function fits(cache: XmlElement | undefined, rows: number, full: boolean): boolean {
  if (!cache || Number(attrValue(kidOf(cache, "ptCount"), "val")) !== rows) return false;
  const idx = elementsOf(cache)
    .filter((e) => e.local === "pt")
    .map((e) => Number(attrValue(e, "idx")));
  if (idx.some((i) => !Number.isInteger(i) || i < 0 || i >= rows)) return false;
  return !full || idx.includes(rows - 1);
}

/** Every `c:f` of a part. */
function formulas(el: XmlElement, out: string[] = []): string[] {
  for (const c of elementsOf(el)) {
    if (c.ns === CHART && c.local === "f") out.push(textOf(c));
    else formulas(c, out);
  }
  return out;
}

/** Whether a part holds hidden series (`c15:filtered…Series`): they hold columns of the sheet. */
function hasFiltered(el: XmlElement): boolean {
  return elementsOf(el).some((c) => /^filtered\w*Series$/.test(c.local) || hasFiltered(c));
}
