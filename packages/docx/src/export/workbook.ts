/**
 * A chart's embedded workbook edited in place (Phase 45, ADR-0025): the cells of the chart's
 * grid written (names, categories, values), cells a smaller grid leaves removed, the sheet's
 * `dimension` and a table over the grid set to the new grid; every other entry of the `.xlsx`
 * copied as it is. No spreadsheet library: the ZIP and the XML are `@folijs/docx`'s own.
 */
import { type ChartGrid, columnIndex, columnName } from "../chartsource.js";
import { DocxError } from "../package.js";
import { parseXml, type XmlElement } from "../xml.js";
import { deflateEntry, inflateEntry, readZip, writeZip, type ZipEntry } from "../zip.js";
import { applyEdits, type Edit } from "./frames.js";
import { escapeAttribute, escapeText } from "./xmlout.js";

const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

interface Data {
  categories?: string[];
  categoryValues?: (number | null)[];
  series: { name?: string; values: (number | null)[]; x?: (number | null)[] }[];
}

const elementsOf = (el: XmlElement | undefined) =>
  el ? el.children.filter((c): c is XmlElement => c.kind === "element") : [];
const kid = (el: XmlElement | undefined, local: string) =>
  elementsOf(el).find((e) => e.ns === S && e.local === local);
const attr = (el: XmlElement | undefined, local: string, ns = "") =>
  el?.attributes.find((a) => a.ns === ns && a.local === local);
const textOf = (el: XmlElement | undefined): string =>
  el
    ? el.children
        .map((c) => (c.kind === "text" ? c.text : c.kind === "element" ? textOf(c) : ""))
        .join("")
    : "";

/** `../worksheets/sheet1.xml` from part `xl/workbook.xml`: `xl/worksheets/sheet1.xml`. */
function resolve(from: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = from.split("/").slice(0, -1);
  for (const piece of target.split("/")) {
    if (piece === "..") parts.pop();
    else if (piece !== ".") parts.push(piece);
  }
  return parts.join("/");
}
const relsOf = (name: string) => {
  const slash = name.lastIndexOf("/");
  return `${name.slice(0, slash + 1)}_rels/${name.slice(slash + 1)}.rels`;
};

/** `B2` → { column: 1, row: 2 }. */
function cellRef(ref: string | undefined) {
  const m = ref ? /^([A-Z]{1,3})(\d{1,7})$/.exec(ref) : null;
  return m ? { column: columnIndex(m[1] as string), row: Number(m[2]) } : undefined;
}
/** `A1:D5`. */
function areaOf(ref: string | undefined) {
  const [a, b] = (ref ?? "").split(":");
  const from = cellRef(a);
  const to = cellRef(b ?? a);
  return from && to
    ? { left: from.column, top: from.row, right: to.column, bottom: to.row }
    : undefined;
}
const areaText = (a: { left: number; top: number; right: number; bottom: number }) =>
  `${columnName(a.left)}${a.top}:${columnName(a.right)}${a.bottom}`;

/**
 * The workbook `bytes` with the chart's data `data` written into `grid` (grown or shrunk to it),
 * and the series' names as written (a name a table column already has, whatever its case, gets a
 * number after it, as Excel renames one).
 * @internal
 */
export async function editWorkbook(
  bytes: Uint8Array,
  grid: ChartGrid,
  data: Data,
): Promise<{ data: Uint8Array; names: string[] }> {
  let entries: ZipEntry[];
  try {
    entries = readZip(bytes);
  } catch (error) {
    throw new DocxError(`A chart's workbook is not a zip Foli reads: ${(error as Error).message}`, {
      cause: error,
    });
  }
  const byName = new Map(entries.map((e) => [e.name.replace(/^\//, ""), e]));
  const decoder = new TextDecoder();
  const texts = new Map<string, string>();
  const read = async (name: string) => {
    const known = texts.get(name);
    if (known !== undefined) return known;
    const entry = byName.get(name);
    if (!entry) return undefined;
    const text = decoder.decode(await inflateEntry(entry));
    texts.set(name, text);
    return text;
  };
  const changed = new Map<string, string>();
  const relations = async (part: string) => {
    const text = await read(relsOf(part));
    if (!text) return [];
    return elementsOf(parseXml(text).root)
      .filter((e) => e.ns === RELS && e.local === "Relationship")
      .map((e) => ({
        id: attr(e, "Id")?.value ?? "",
        type: attr(e, "Type")?.value ?? "",
        external: attr(e, "TargetMode")?.value === "External",
        target: resolve(part, attr(e, "Target")?.value ?? ""),
      }));
  };
  const root = (await relations("")).find((r) => /\/officeDocument$/.test(r.type) && !r.external);
  const book = root && (await read(root.target));
  if (!root || !book) throw new DocxError("A chart's workbook has no workbook part");
  const bookRels = await relations(root.target);
  const sheetEl = elementsOf(kid(parseXml(book).root, "sheets")).find(
    (s) => (attr(s, "name")?.value ?? "").toLowerCase() === grid.sheet.toLowerCase(),
  );
  const sheetRel = bookRels.find((r) => r.id === attr(sheetEl, "id", R)?.value);
  const sheetName = sheetRel?.target;
  const sheetText = sheetName && (await read(sheetName));
  if (!sheetName || !sheetText)
    throw new DocxError(`A chart's workbook has no sheet ${JSON.stringify(grid.sheet)}`);

  // Shared strings: what each index says, and those appended.
  const sstName = bookRels.find((r) => /\/sharedStrings$/.test(r.type) && !r.external)?.target;
  const sstText = sstName ? await read(sstName) : undefined;
  const sst = sstText ? parseXml(sstText) : undefined;
  const strings = sst
    ? elementsOf(sst.root)
        .filter((e) => e.local === "si")
        .map((si) => textOf(si))
    : [];
  const plainIndex = new Map<string, number>();
  if (sst)
    elementsOf(sst.root)
      .filter((e) => e.local === "si")
      .forEach((si, i) => {
        // Reused only when the item is plain text (one `t`, no runs).
        const kids = elementsOf(si);
        if (kids.length === 1 && kids[0]?.local === "t" && !plainIndex.has(textOf(si)))
          plainIndex.set(textOf(si), i);
      });
  const appended: string[] = [];
  let references = 0;
  const stringIndex = (text: string) => {
    references++;
    const known = plainIndex.get(text);
    if (known !== undefined) return known;
    const index = strings.length + appended.length;
    appended.push(text);
    plainIndex.set(text, index);
    return index;
  };

  const sheet = parseXml(sheetText);
  const sheetData = kid(sheet.root, "sheetData");
  if (!sheetData) throw new DocxError("A chart's sheet has no sheetData");
  const rows = elementsOf(sheetData).filter((e) => e.local === "row");
  type Cell = { el: XmlElement; column: number; row: number };
  const cells = new Map<string, Cell>();
  for (const row of rows)
    for (const c of elementsOf(row).filter((e) => e.local === "c")) {
      const at = cellRef(attr(c, "r")?.value);
      if (at) cells.set(`${at.column},${at.row}`, { el: c, ...at });
    }
  const cellText = (column: number, row: number): string | undefined => {
    const c = cells.get(`${column},${row}`)?.el;
    if (!c) return undefined;
    const t = attr(c, "t")?.value;
    if (t === "s") return strings[Number(textOf(kid(c, "v")))];
    if (t === "inlineStr") return textOf(kid(c, "is"));
    return textOf(kid(c, "v"));
  };

  // The tables of the sheet, and the one over the grid.
  const oldLast = grid.last;
  const oldRight = grid.column + grid.series;
  const oldArea = { left: grid.column, top: grid.first - 1, right: oldRight, bottom: oldLast };
  const tables: { name: string; text: string; doc: ReturnType<typeof parseXml> }[] = [];
  for (const rel of (await relations(sheetName)).filter(
    (r) => /\/table$/.test(r.type) && !r.external,
  )) {
    const text = await read(rel.target);
    if (text) tables.push({ name: rel.target, text, doc: parseXml(text) });
  }
  const table = tables.find(
    (t) =>
      areaText(
        areaOf(attr(t.doc.root, "ref")?.value) ?? { left: 0, top: 0, right: 0, bottom: 0 },
      ) === areaText(oldArea),
  );

  // Names: distinct from each other and from the categories' header, whatever their case.
  const header = cellText(grid.column, grid.first - 1) ?? "";
  const taken = new Set([header.trim().toLowerCase()]);
  const names = data.series.map((s, i) => {
    const wanted = s.name ?? `Series ${i + 1}`;
    let name = wanted;
    for (let n = 2; taken.has(name.trim().toLowerCase()); n++) name = `${wanted}${n}`;
    taken.add(name.trim().toLowerCase());
    return name;
  });

  // The new grid's cells: its names, categories and values.
  const scatter = !data.categories && !data.categoryValues;
  const count = scatter
    ? (data.series[0]?.x?.length ?? 0)
    : (data.categoryValues?.length ?? data.categories?.length ?? 0);
  const last = grid.first + count - 1;
  const right = grid.column + data.series.length;
  type Wanted = { kind: "s"; text: string } | { kind: "n"; value: number } | { kind: "empty" };
  const wanted = new Map<string, Wanted>();
  const put = (column: number, row: number, w: Wanted) => wanted.set(`${column},${row}`, w);
  for (let k = 0; k < count; k++) {
    const row = grid.first + k;
    const category = scatter
      ? (data.series[0]?.x?.[k] ?? null)
      : data.categoryValues
        ? (data.categoryValues[k] ?? null)
        : (data.categories?.[k] ?? "");
    put(
      grid.column,
      row,
      category === null || category === ""
        ? { kind: "empty" }
        : typeof category === "number"
          ? { kind: "n", value: category }
          : { kind: "s", text: category },
    );
  }
  for (const [i, s] of data.series.entries()) {
    const column = grid.column + 1 + i;
    put(column, grid.first - 1, { kind: "s", text: names[i] as string });
    for (let k = 0; k < count; k++) {
      const v = s.values[k] ?? null;
      put(column, grid.first + k, v === null ? { kind: "empty" } : { kind: "n", value: v });
    }
  }
  // What the old grid held that the new one does not: removed (the categories' header stays).
  const removed = new Set<string>();
  for (let column = grid.column; column <= Math.max(oldRight, right); column++)
    for (let row = grid.first - 1; row <= Math.max(oldLast, last); row++) {
      const key = `${column},${row}`;
      if (column === grid.column && row === grid.first - 1) continue;
      const inOld = column <= oldRight && row <= oldLast;
      if (inOld && !wanted.has(key)) removed.add(key);
    }
  // A cell's style: its own, else the one above it, else the one before it, in the old sheet.
  const styleOf = (column: number, row: number): string | undefined => {
    for (const [c, r] of [
      [column, row],
      [column, row - 1],
      [column - 1, row],
      [column, Math.min(row, oldLast)],
      [Math.min(column, oldRight), row],
    ] as const) {
      if (r === grid.first - 1 && row !== grid.first - 1) continue;
      const s = attr(cells.get(`${c},${r}`)?.el, "s")?.value;
      if (s !== undefined) return s;
    }
    return undefined;
  };
  let dropped = 0;
  const cellXml = (column: number, row: number, w: Wanted) => {
    const ref = `${columnName(column)}${row}`;
    const style = styleOf(column, row);
    const s = style === undefined ? "" : ` s="${escapeAttribute(style)}"`;
    if (w.kind === "empty") return `<c r="${ref}"${s}/>`;
    if (w.kind === "n") return `<c r="${ref}"${s}><v>${String(w.value)}</v></c>`;
    return `<c r="${ref}"${s} t="s"><v>${stringIndex(w.text)}</v></c>`;
  };
  // Rows: those the grids touch written anew (their other cells as read), others as read.
  const touched = new Set<number>();
  for (const key of [...wanted.keys(), ...removed]) touched.add(Number(key.split(",")[1]));
  const sheetEdits: Edit[] = [];
  const rowOf = new Map(rows.map((r) => [Number(attr(r, "r")?.value), r]));
  for (const rowNumber of [...touched].sort((a, b) => a - b)) {
    const row = rowOf.get(rowNumber);
    const out: { column: number; xml: string }[] = [];
    for (const c of row ? elementsOf(row).filter((e) => e.local === "c") : []) {
      const at = cellRef(attr(c, "r")?.value);
      const key = at ? `${at.column},${at.row}` : "";
      if (!at || (!wanted.has(key) && !removed.has(key))) {
        out.push({ column: at?.column ?? -1, xml: sheetText.slice(c.start, c.end) });
        continue;
      }
      if (attr(c, "t")?.value === "s") dropped++;
    }
    for (const [key, w] of wanted) {
      const [column, r] = key.split(",").map(Number) as [number, number];
      if (r === rowNumber) out.push({ column, xml: cellXml(column, r, w) });
    }
    out.sort((a, b) => a.column - b.column);
    const attrs = row
      ? row.attributes
          .filter((a) => !(a.ns === "" && a.local === "spans"))
          .map((a) => ` ${sheetText.slice(a.start, a.end)}`)
          .join("")
      : ` r="${rowNumber}"`;
    const p = row?.prefix ? `${row.prefix}:` : "";
    const xml = out.length
      ? `<${p}row${attrs}>${out.map((o) => o.xml).join("")}</${p}row>`
      : `<${p}row${attrs}/>`;
    if (row) sheetEdits.push({ from: row.start, to: row.end, text: xml });
    else {
      // A row the sheet lacks: before the first row after it.
      if (!out.length) continue;
      const next = rows.find((r) => Number(attr(r, "r")?.value) > rowNumber);
      const at = next ? next.start : sheetData.closeStart;
      if (sheetData.openEnd === sheetData.end)
        throw new DocxError("A chart's sheet has an empty sheetData written as one tag");
      sheetEdits.push({ from: at, to: at, text: xml });
    }
  }
  // Its dimension, grown to the new grid.
  const dimension = kid(sheet.root, "dimension");
  const area = areaOf(attr(dimension, "ref")?.value);
  const ref = attr(dimension, "ref");
  if (area && ref) {
    const grown = {
      left: Math.min(area.left, grid.column),
      top: Math.min(area.top, grid.first - 1),
      right: Math.max(area.right, right),
      bottom: Math.max(area.bottom, last),
    };
    sheetEdits.push({ from: ref.valueStart, to: ref.valueEnd, text: areaText(grown) });
  }
  changed.set(sheetName, applyEdits(sheetText, sheetEdits));

  if (sst && sstName && sstText && (appended.length || references || dropped)) {
    const edits: Edit[] = [];
    if (appended.length)
      edits.push({
        from: sst.root.closeStart,
        to: sst.root.closeStart,
        text: appended.map((t) => `<si><t xml:space="preserve">${escapeText(t)}</t></si>`).join(""),
      });
    const count = attr(sst.root, "count");
    if (count)
      edits.push({
        from: count.valueStart,
        to: count.valueEnd,
        text: String(Math.max(0, Number(count.value) - dropped + references)),
      });
    const unique = attr(sst.root, "uniqueCount");
    if (unique)
      edits.push({
        from: unique.valueStart,
        to: unique.valueEnd,
        text: String(strings.length + appended.length),
      });
    if (sst.root.openEnd === sst.root.end)
      throw new DocxError("A chart's shared strings are written as one tag");
    changed.set(sstName, applyEdits(sstText, edits));
  } else if (!sst && appended.length) {
    throw new DocxError("A chart's workbook has no shared strings part for its text");
  }

  if (table) {
    const t = table.doc.root;
    const edits: Edit[] = [];
    const newArea = areaText({ left: grid.column, top: grid.first - 1, right, bottom: last });
    const tRef = attr(t, "ref");
    if (tRef) edits.push({ from: tRef.valueStart, to: tRef.valueEnd, text: newArea });
    const filter = kid(t, "autoFilter");
    const fRef = attr(filter, "ref");
    if (fRef) edits.push({ from: fRef.valueStart, to: fRef.valueEnd, text: newArea });
    const columns = kid(t, "tableColumns");
    if (!columns) throw new DocxError("A chart's table has no columns");
    const list = elementsOf(columns).filter((e) => e.local === "tableColumn");
    const count = attr(columns, "count");
    if (count)
      edits.push({ from: count.valueStart, to: count.valueEnd, text: String(names.length + 1) });
    let id = Math.max(0, ...list.map((c) => Number(attr(c, "id")?.value) || 0));
    for (const [i, c] of list.entries()) {
      if (i === 0) continue;
      const name = names[i - 1];
      if (name === undefined) edits.push({ from: c.start, to: c.end, text: "" });
      else {
        const n = attr(c, "name");
        if (n) edits.push({ from: n.valueStart, to: n.valueEnd, text: escapeAttribute(name) });
      }
    }
    const p = columns.prefix ? `${columns.prefix}:` : "";
    const added = names
      .slice(list.length - 1)
      .map((name) => `<${p}tableColumn id="${++id}" name="${escapeAttribute(name)}"/>`)
      .join("");
    const lastColumn = list[list.length - 1];
    if (added && lastColumn) edits.push({ from: lastColumn.end, to: lastColumn.end, text: added });
    changed.set(table.name, applyEdits(table.text, edits));
  }

  const encoder = new TextEncoder();
  const out: ZipEntry[] = [];
  for (const entry of entries) {
    const name = entry.name.replace(/^\//, "");
    const text = changed.get(name);
    out.push(
      text === undefined ? entry : await deflateEntry(entry.name, encoder.encode(text), entry),
    );
  }
  return { data: writeZip(out), names };
}
