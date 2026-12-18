/**
 * A chart's data and title written back (Phase 45, ADR-0025): when a chart's `chart` attribute
 * says other than its part, the part's series (caches and formulas' ranges), its title, and the
 * cells of its embedded workbook are written anew; everything else in both stays as read.
 */
import {
  type ChartGrid,
  chartSource,
  columnName,
  groupOf,
  kidOf,
  seriesOf,
} from "../chartsource.js";
import { DocxError, parseRelationships } from "../package.js";
import { parseXml, type XmlElement } from "../xml.js";
import { applyEdits, type Edit } from "./frames.js";
import type { Media } from "./pictures.js";
import { editWorkbook } from "./workbook.js";
import { escapeText } from "./xmlout.js";

type Json = Record<string, unknown>;
const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** What export needs to read and write a chart's parts, the package's or a copy's. @internal */
export interface ChartParts {
  bytes(name: string): Uint8Array | undefined;
  relationships(
    name: string,
  ): readonly { id: string; type: string; external: boolean; partName?: string | undefined }[];
  set(name: string, data: Uint8Array): void;
}

interface Model {
  type: string;
  categories?: string[];
  categoryValues?: (number | null)[];
  categoryFormat?: string;
  series: { name?: string; values: (number | null)[]; x?: (number | null)[] }[];
  title?: { text: string; auto?: boolean };
  format?: string;
}

const elementsOf = (el: XmlElement | undefined) =>
  el ? el.children.filter((c): c is XmlElement => c.kind === "element") : [];
const val = (el: XmlElement | undefined) =>
  el?.attributes.find((a) => a.ns === "" && a.local === "val")?.value;
const textOf = (el: XmlElement | undefined): string =>
  el
    ? el.children
        .map((c) => (c.kind === "text" ? c.text : c.kind === "element" ? textOf(c) : ""))
        .join("")
    : "";

/** A cache's (`c:strCache`, `c:numCache`) points, `ptCount` long, as read text (null: none). */
function points(cache: XmlElement | undefined): (string | null)[] {
  const count = Math.min(Number(val(kidOf(cache, "ptCount")) ?? 0) || 0, 4096);
  const out: (string | null)[] = Array.from({ length: count }, () => null);
  for (const pt of elementsOf(cache).filter((e) => e.local === "pt")) {
    const idx = Number(pt.attributes.find((a) => a.local === "idx")?.value);
    if (Number.isInteger(idx) && idx >= 0 && idx < count) out[idx] = textOf(kidOf(pt, "v"));
  }
  return out;
}
const number = (v: string | null) => {
  if (v === null) return null;
  const n = Number(v.trim());
  return Number.isFinite(n) ? n : null;
};
/** Without the empty cells at the end (a cache's count may run past its last point). */
const trimmed = <T>(list: readonly (T | null)[]) => {
  let end = list.length;
  while (end > 0 && list[end - 1] === null) end--;
  return list.slice(0, end);
};
const same = (a: readonly unknown[], b: readonly unknown[]) =>
  JSON.stringify(trimmed(a)) === JSON.stringify(trimmed(b));

/** The title a part shows: none, Word's own (`auto`), or its text. */
function partTitle(space: XmlElement, series: number): { text: string } | "auto" | null {
  const chart = kidOf(space, "chart");
  const title = kidOf(chart, "title");
  if (!title) {
    const deleted = kidOf(chart, "autoTitleDeleted");
    const on =
      deleted && (val(deleted) === undefined || ["1", "true"].includes(val(deleted) ?? ""));
    return !on && series === 1 ? "auto" : null;
  }
  const tx = kidOf(title, "tx");
  const rich = kidOf(tx, "rich");
  if (rich)
    return {
      text: elementsOf(rich)
        .filter((p) => p.ns === A && p.local === "p")
        .map((p) =>
          elementsOf(p)
            .map((e) =>
              e.local === "br" ? "\n" : e.local === "r" || e.local === "fld" ? textOf(e) : "",
            )
            .join(""),
        )
        .join("\n"),
    };
  const linked = kidOf(kidOf(tx, "strRef"), "strCache");
  return linked ? { text: points(linked)[0] ?? "" } : "auto";
}

/** Whether `model`'s data is other than the part's caches. */
function dataChanged(model: Model, space: XmlElement): boolean {
  const group = groupOf(space);
  if (!group) return false;
  const scatter = group.local === "scatterChart";
  const all = seriesOf(group);
  if (all.length !== model.series.length) return true;
  for (const [i, ser] of all.entries()) {
    const own = model.series[i];
    if (!own) return true;
    const tx = kidOf(ser, "tx");
    const name = kidOf(tx, "strRef")
      ? points(kidOf(kidOf(tx, "strRef"), "strCache"))[0]
      : textOf(kidOf(tx, "v"));
    if ((own.name ?? null) !== (name ?? null) && own.name !== undefined) return true;
    const values = points(
      kidOf(kidOf(kidOf(ser, scatter ? "yVal" : "val"), "numRef"), "numCache"),
    ).map(number);
    if (!same(own.values, values)) return true;
    const cat = kidOf(ser, scatter ? "xVal" : "cat");
    const num = kidOf(cat, "numRef");
    if (scatter) {
      if (!same(own.x ?? [], points(kidOf(num, "numCache")).map(number))) return true;
    } else if (i === 0) {
      if (model.categoryValues) {
        if (!same(model.categoryValues, points(kidOf(num, "numCache")).map(number))) return true;
      } else {
        const text = points(kidOf(kidOf(cat, "strRef"), "strCache")).map((v) => v ?? "");
        if (JSON.stringify(model.categories ?? []) !== JSON.stringify(text)) return true;
      }
    }
  }
  return false;
}

/** A number as a cache writes it. */
const numberText = (n: number) => String(n);

/**
 * The part `name` with the chart's data and title of `model` written into it, and its workbook's
 * cells; nothing written when they are as the part says. A chart whose data changed but whose
 * workbook Foli does not edit: DocxError.
 * @internal
 */
export async function writeChart(name: string, model: Model, parts: ChartParts): Promise<void> {
  const bytes = parts.bytes(name);
  if (!bytes) return;
  const source = new TextDecoder().decode(bytes);
  const doc = parseXml(source);
  const space = doc.root;
  if (space.ns !== CHART || space.local !== "chartSpace") return;
  const edits: Edit[] = [];
  const changed = model.type !== "other" && dataChanged(model, space);
  if (changed) {
    const found = chartSource(space, parts.relationships(name), (n) => !!parts.bytes(n));
    if (found.kind !== "workbook" || !found.grid || !found.workbook)
      throw new DocxError(
        `${name}: the chart's data was changed, but its data is not in a workbook Foli edits (${found.kind})`,
      );
    const workbook = parts.bytes(found.workbook);
    if (!workbook) throw new DocxError(`${name}: its workbook ${found.workbook} is missing`);
    const { data, names } = await editWorkbook(workbook, found.grid, model);
    parts.set(found.workbook, data);
    seriesEdits(source, space, found.grid, model, names, edits);
  }
  titleEdits(source, space, model, edits);
  if (!edits.length) return;
  parts.set(name, new TextEncoder().encode(applyEdits(source, edits)));
}

/** `Sheet1!$B$2:$B$5`. */
const range = (grid: ChartGrid, column: number, top: number, bottom: number) =>
  `${grid.sheetRef}!$${columnName(column)}$${top}${bottom === top ? "" : `:$${columnName(column)}$${bottom}`}`;

/** Edits making the part's series `model`'s, `names` as the workbook holds them. */
function seriesEdits(
  source: string,
  space: XmlElement,
  grid: ChartGrid,
  model: Model,
  names: readonly string[],
  edits: Edit[],
): void {
  const group = groupOf(space) as XmlElement;
  const scatter = group.local === "scatterChart";
  const all = seriesOf(group);
  const p = all[0]?.prefix ? `${all[0].prefix}:` : "";
  const count = scatter ? (model.series[0]?.x?.length ?? 0) : (model.categories?.length ?? 0);
  const last = grid.first + count - 1;
  const pts = (list: readonly (string | null)[]) =>
    `<${p}ptCount val="${list.length}"/>${list
      .map((v, i) =>
        v === null ? "" : `<${p}pt idx="${i}"><${p}v>${escapeText(v)}</${p}v></${p}pt>`,
      )
      .join("")}`;
  const numbers = (
    tag: string,
    formula: string,
    format: string,
    list: readonly (number | null)[],
  ) =>
    `<${p}${tag}><${p}numRef><${p}f>${escapeText(formula)}</${p}f><${p}numCache><${p}formatCode>${escapeText(format)}</${p}formatCode>${pts(list.map((n) => (n === null ? null : numberText(n))))}</${p}numCache></${p}numRef></${p}${tag}>`;
  const format = model.format ?? "General";
  const categories = (cat: XmlElement | undefined) => {
    const tag = scatter ? "xVal" : "cat";
    const formula = range(grid, grid.column, grid.first, last);
    if (scatter) return numbers(tag, formula, codeOf(cat) ?? "General", model.series[0]?.x ?? []);
    if (model.categoryValues)
      return numbers(
        tag,
        formula,
        model.categoryFormat ?? codeOf(cat) ?? "General",
        model.categoryValues,
      );
    return `<${p}${tag}><${p}strRef><${p}f>${escapeText(formula)}</${p}f><${p}strCache>${pts(model.categories ?? [])}</${p}strCache></${p}strRef></${p}${tag}>`;
  };
  const parts = (i: number, cat: XmlElement | undefined) => {
    const column = grid.column + 1 + i;
    const s = model.series[i] as Model["series"][number];
    const values = [...s.values, ...Array<null>(Math.max(0, count - s.values.length)).fill(null)];
    return {
      tx: `<${p}tx><${p}strRef><${p}f>${escapeText(range(grid, column, grid.first - 1, grid.first - 1))}</${p}f><${p}strCache>${pts([names[i] ?? ""])}</${p}strCache></${p}strRef></${p}tx>`,
      cat: categories(cat),
      val: numbers(
        scatter ? "yVal" : "val",
        range(grid, column, grid.first, last),
        format,
        values.slice(0, count),
      ),
    };
  };
  // Existing series: their name, categories and values; past the new count, removed.
  for (const [i, ser] of all.entries()) {
    if (i >= model.series.length) {
      edits.push({ from: ser.start, to: ser.end, text: "" });
      continue;
    }
    replaceIn(source, ser, parts(i, kidOf(ser, scatter ? "xVal" : "cat")), scatter, edits, count);
  }
  // New series: the last one's element, renumbered, in the next accent, its own data.
  const template = all[all.length - 1] as XmlElement;
  const maxOf = (local: string) =>
    Math.max(
      -1,
      ...elementsOf(group)
        .filter((e) => e.local === "ser")
        .map((e) => Number(val(kidOf(e, local))) || 0),
    );
  let idx = maxOf("idx");
  let order = maxOf("order");
  let added = "";
  for (let i = all.length; i < model.series.length; i++) {
    idx++;
    order++;
    const local: Edit[] = [];
    replaceIn(
      source,
      template,
      parts(i, kidOf(template, scatter ? "xVal" : "cat")),
      scatter,
      local,
      count,
    );
    for (const el of elementsOf(template)) {
      if (el.local === "idx")
        local.push({ from: el.start, to: el.end, text: `<${p}idx val="${idx}"/>` });
      if (el.local === "order")
        local.push({ from: el.start, to: el.end, text: `<${p}order val="${order}"/>` });
      // Its own points and labels go, as its unique id (Word gives it one).
      if (el.local === "dPt" || el.local === "extLst")
        local.push({ from: el.start, to: el.end, text: "" });
    }
    const text = applyEdits(source, local);
    const grown = local.reduce((sum, e) => sum + e.text.length - (e.to - e.from), 0);
    added += text
      .slice(template.start, template.end + grown)
      .replace(/(schemeClr val=")accent\d(")/g, `$1accent${(i % 6) + 1}$2`);
  }
  if (added) edits.push({ from: template.end, to: template.end, text: added });
}

const codeOf = (source: XmlElement | undefined) => {
  const cache = kidOf(kidOf(source, "numRef"), "numCache");
  const code = kidOf(cache, "formatCode");
  return code ? textOf(code) : undefined;
};

/** Edits replacing a series' `c:tx`, `c:cat`/`c:xVal` and `c:val`/`c:yVal`; its slices past `count` dropped. */
function replaceIn(
  source: string,
  ser: XmlElement,
  made: { tx: string; cat: string; val: string },
  scatter: boolean,
  edits: Edit[],
  count: number,
): void {
  const want: Record<string, string> = {
    tx: made.tx,
    [scatter ? "xVal" : "cat"]: made.cat,
    [scatter ? "yVal" : "val"]: made.val,
  };
  const kids = elementsOf(ser);
  for (const [local, text] of Object.entries(want)) {
    const el = kids.find((e) => e.ns === CHART && e.local === local);
    if (el) edits.push({ from: el.start, to: el.end, text });
    else {
      // Not there (a series without categories): where the schema puts it, before what follows.
      const after =
        local === "tx"
          ? [
              "spPr",
              "invertIfNegative",
              "pictureOptions",
              "dPt",
              "dLbls",
              "trendline",
              "errBars",
              "cat",
              "val",
              "xVal",
              "yVal",
            ]
          : local === "cat" || local === "xVal"
            ? ["val", "yVal", "smooth", "shape", "extLst"]
            : ["smooth", "shape", "bubbleSize", "bubble3D", "extLst"];
      const next = kids.find((e) => after.includes(e.local));
      const at = next ? next.start : ser.closeStart;
      edits.push({ from: at, to: at, text });
    }
  }
  for (const dPt of kids.filter((e) => e.local === "dPt"))
    if ((Number(val(kidOf(dPt, "idx"))) || 0) >= count)
      edits.push({ from: dPt.start, to: dPt.end, text: "" });
  void source;
}

/** Edits making the part's title `model`'s: typed text keeping its look, or none. */
function titleEdits(source: string, space: XmlElement, model: Model, edits: Edit[]): void {
  if (model.title?.auto) return;
  const group = groupOf(space);
  const shown = partTitle(space, group ? seriesOf(group).length : 0);
  const wanted = model.title ? model.title.text : null;
  if (wanted === null ? shown === null : typeof shown === "object" && shown?.text === wanted)
    return;
  const chart = kidOf(space, "chart") as XmlElement;
  const p = chart.prefix ? `${chart.prefix}:` : "";
  const title = kidOf(chart, "title");
  const deleted = kidOf(chart, "autoTitleDeleted");
  if (wanted === null) {
    if (title) edits.push({ from: title.start, to: title.end, text: "" });
    const on = `<${p}autoTitleDeleted val="1"/>`;
    if (deleted) edits.push({ from: deleted.start, to: deleted.end, text: on });
    else edits.push({ from: chart.openEnd, to: chart.openEnd, text: on });
    return;
  }
  const a = prefixOf(space, A) ?? "a";
  const tx = kidOf(title, "tx");
  const rich = kidOf(tx, "rich");
  const look = rich ?? kidOf(title, "txPr");
  const slice = (el: XmlElement | undefined) => (el ? source.slice(el.start, el.end) : "");
  const bodyPr = elementsOf(look).find((e) => e.ns === A && e.local === "bodyPr");
  const lstStyle = elementsOf(look).find((e) => e.ns === A && e.local === "lstStyle");
  const firstP = elementsOf(look).find((e) => e.ns === A && e.local === "p");
  const pPr = elementsOf(firstP).find((e) => e.local === "pPr");
  const rPr = elementsOf(elementsOf(firstP).find((e) => e.local === "r")).find(
    (e) => e.local === "rPr",
  );
  const paragraphs = wanted
    .split("\n")
    .map(
      (line) =>
        `<${a}:p>${slice(pPr)}<${a}:r>${rPr ? slice(rPr) : `<${a}:rPr lang="en-US"/>`}<${a}:t>${escapeText(line)}</${a}:t></${a}:r></${a}:p>`,
    )
    .join("");
  const made = `<${p}tx><${p}rich>${slice(bodyPr) || `<${a}:bodyPr/>`}${slice(lstStyle) || `<${a}:lstStyle/>`}${paragraphs}</${p}rich></${p}tx>`;
  if (title) {
    if (tx) edits.push({ from: tx.start, to: tx.end, text: made });
    else edits.push({ from: title.openEnd, to: title.openEnd, text: made });
    if (title.openEnd === title.end)
      throw new DocxError("A chart's title written as an empty element cannot hold its text");
  } else
    edits.push({
      from: chart.openEnd,
      to: chart.openEnd,
      text: `<${p}title>${made}<${p}overlay val="0"/></${p}title>`,
    });
  if (deleted && ["1", "true"].includes(val(deleted) ?? "1"))
    edits.push({ from: deleted.start, to: deleted.end, text: `<${p}autoTitleDeleted val="0"/>` });
}

/** The prefix a part's root declares for `ns`. */
function prefixOf(root: XmlElement, ns: string): string | undefined {
  const decl = root.attributes.find((a) => a.prefix === "xmlns" && a.value === ns);
  return decl?.local;
}

/** `/word/charts/_rels/chart1.xml.rels` for `/word/charts/chart1.xml`. */
function relsName(name: string): string {
  const slash = name.lastIndexOf("/");
  return `${name.slice(0, slash)}/_rels/${name.slice(slash + 1)}.rels`;
}

/**
 * Writes the charts `media` met into their parts: the package's into `replace`, a copy's into
 * the copy `media` adds.
 * @internal
 */
export async function writeCharts(media: Media, replace: Map<string, Uint8Array>): Promise<void> {
  const pkg = media.pkg;
  const added = (name: string) =>
    media.added.find((p) => p.name.toLowerCase() === name.toLowerCase());
  const parts: ChartParts = {
    bytes: (name) => added(name)?.data ?? replace.get(name) ?? pkg?.part(name)?.data,
    relationships: (name) => {
      const own = added(relsName(name));
      if (!own) return pkg?.part(name) ? pkg.relationships(name) : [];
      const text = new TextDecoder().decode(own.data);
      return parseRelationships(parseXml(text).root, name, own.name);
    },
    set: (name, data) => {
      const copy = added(name);
      if (copy) copy.data = data;
      else replace.set(pkg?.part(name)?.name ?? name, data);
    },
  };
  for (const { part, chart } of media.charts)
    await writeChart(part, chart as unknown as Model, parts);
}
