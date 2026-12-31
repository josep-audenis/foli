/**
 * A chart's data and title edited (Phase 45, ADR-0025): Word's Edit Data and the chart's title.
 * The `graphic` node's `chart` attribute is changed in one undo step, untracked (Word records
 * neither, tracking on or off); `@folijs/docx` writes the change into the chart part and its
 * embedded workbook on export.
 */
import type { Node } from "../model/index.js";
import { formatChartNumber } from "../v3/chartnumbers.js";
import { type ColorLinkJSON, hasLinks, STANDARD_COLORS, themeColor } from "../v3/themecolor.js";
import { attempt } from "./attempt.js";
import { closeHistory } from "./history.js";
import { NodeSelection } from "./selection.js";
import type { Command, EditorState } from "./state.js";
import { untracked } from "./track.js";
import { wordContext } from "./word.js";

/**
 * Why a chart's data is not edited: `linked` (an external workbook), `cache` (no workbook: the
 * values only in the chart), `ranges` (laid out other than Word lays out a chart's data),
 * `kind` (a chart Foli draws as a placeholder) or `imported` (imported before Foli read where its
 * data is: import the file again).
 */
export type ChartLock = "linked" | "cache" | "ranges" | "kind" | "imported";

/** A series of a chart's data: its name and a value per category (null: an empty cell). */
export interface ChartSeriesData {
  name: string;
  values: (number | null)[];
}

/** What Edit Data shows and changes: the categories (a scatter's x values) by the series. */
export interface ChartDataEdit {
  categories: string[];
  series: ChartSeriesData[];
}

/** A chart's data as Word's Edit Data shows it, its title, and whether Foli edits it. */
export interface ChartData extends ChartDataEdit {
  /** The values' number format code (Excel's; `General` when the chart says none). */
  format: string;
  /** The title Word shows, or null for none. */
  title: string | null;
  /** Whether the title is Word's own (the only series' name, or "Chart Title"), not typed. */
  autoTitle: boolean;
  /** A scatter chart: the categories are its x values, numbers. */
  scatter: boolean;
  /**
   * The categories are numbers or dates (shown in their format): a category is typed as the
   * text it shows, a number, or a date `yyyy-mm-dd`.
   */
  numericCategories: boolean;
  /** Why the data is not edited; missing when it is. The title is edited in any chart. */
  locked?: ChartLock;
}

type Json = Record<string, unknown>;
interface ChartSeries extends Json {
  name?: string;
  values: (number | null)[];
  x?: (number | null)[];
  color?: string | null;
  theme?: ColorLinkJSON;
  colors?: (string | null)[];
  colorsTheme?: (ColorLinkJSON | null)[];
  line?: { color: string; theme?: ColorLinkJSON; width: number } | null;
}
interface Chart extends Json {
  type: string;
  series: ChartSeries[];
  categories?: string[];
  title?: { text: string; auto?: boolean } & Json;
  data?: string;
  format?: string;
  categoryValues?: (number | null)[];
  categoryFormat?: string;
  lang?: string;
}

/** Phase 40's budgets (core's `chart` check says the same). */
const MAX_POINTS = 4096;
const MAX_SERIES = 255;
const MAX_CELLS = 32_768;
const MAX_NAME = 1024;
const MAX_TITLE = 4096;

const chartOf = (node: Node | null | undefined): Chart | null =>
  node?.type.name === "graphic" && node.attrs.kind === "chart" && node.attrs.chart
    ? (node.attrs.chart as Chart)
    : null;

const lockOf = (chart: Chart): ChartLock | undefined => {
  if (chart.type === "other") return "kind";
  if (chart.data === undefined) return "imported";
  return chart.data === "workbook" ? undefined : (chart.data as ChartLock);
};

/** A scatter's x value as Edit Data shows it. */
const xText = (x: number | null) => (x === null ? "" : String(x));

/** The data of the chart `node` is, or null when it is not a chart. */
export function chartData(node: Node): ChartData | null {
  const chart = chartOf(node);
  if (!chart) return null;
  const scatter = chart.type === "scatter";
  const locked = lockOf(chart);
  return {
    categories: scatter ? (chart.series[0]?.x ?? []).map(xText) : [...(chart.categories ?? [])],
    series: chart.series.map((s, i) => ({
      name: s.name || `Series ${i + 1}`,
      values: [...s.values],
    })),
    format: chart.format ?? "General",
    title: chart.title ? chart.title.text : null,
    autoTitle: chart.title?.auto === true,
    scatter,
    numericCategories: !scatter && Array.isArray(chart.categoryValues),
    ...(locked ? { locked } : {}),
  };
}

const chartAt = (state: EditorState, pos: number) => {
  const node = pos >= 0 && pos < state.doc.content.size ? state.doc.nodeAt(pos) : null;
  const chart = chartOf(node);
  return node && chart ? { node, chart } : null;
};

/** A number Edit Data takes as a scatter's x: finite, or "" for an empty cell (null). */
const xOf = (text: string): number | null | undefined => {
  if (!text.trim()) return null;
  const n = Number(text.trim());
  return Number.isFinite(n) ? n : undefined;
};

/** Excel's serial of 1899-12-30, its day 0, in ms. */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const FIRST_DATE = Date.UTC(1900, 2, 1);

/**
 * How a typed category of a chart whose categories are numbers or dates reads: the text one
 * showed (its number), a number, a date `yyyy-mm-dd` (Excel's serial), "" (an empty cell), or
 * undefined for none of those.
 */
function categoryNumber(chart: Chart): (text: string) => number | null | undefined {
  const shown = new Map<string, number | null>();
  (chart.categories ?? []).forEach((t, i) => {
    if (!shown.has(t)) shown.set(t, chart.categoryValues?.[i] ?? null);
  });
  return (text) => {
    if (shown.has(text)) return shown.get(text);
    const n = xOf(text);
    if (n !== undefined) return n;
    // Excel's dates: from 1900-03-01 (its serials before count a 29 February 1900 that was not).
    const date = /^\s*(\d{4})-(\d{2})-(\d{2})\s*$/.exec(text);
    if (!date) return undefined;
    const [y, m, d] = [Number(date[1]), Number(date[2]), Number(date[3])];
    const ms = Date.UTC(y, m - 1, d);
    const back = new Date(ms);
    if (back.getUTCMonth() !== m - 1 || back.getUTCDate() !== d || ms < FIRST_DATE)
      return undefined;
    return (ms - EXCEL_EPOCH) / 86_400_000;
  };
}

/**
 * Why `data` cannot be `node`'s data, or undefined: a category and a series at least (a pie
 * one), within Phase 40's budgets, each series named on one line (names distinct whatever their
 * case, as Word's table needs), its values finite or null and no more than the categories, a
 * scatter's categories numbers, numeric categories numbers or dates.
 */
export function chartDataProblem(node: Node, data: ChartDataEdit): string | undefined {
  const chart = chartOf(node);
  if (!chart) return "is not a chart";
  const scatter = chart.type === "scatter";
  const numeric = !scatter && Array.isArray(chart.categoryValues) ? categoryNumber(chart) : null;
  const { categories, series } = data;
  if (!Array.isArray(categories) || !Array.isArray(series)) return "needs categories and series";
  if (!categories.length) return "needs a category at least";
  if (categories.length > MAX_POINTS) return `holds at most ${MAX_POINTS} categories`;
  if (!series.length) return "needs a series at least";
  if (series.length > MAX_SERIES) return `holds at most ${MAX_SERIES} series`;
  if (categories.some((c) => typeof c !== "string" || c.length > MAX_NAME))
    return `a category is text of at most ${MAX_NAME} characters`;
  if (scatter && categories.some((c) => xOf(c) === undefined))
    return "a scatter chart's categories are its x values: numbers";
  if (numeric && categories.some((c) => numeric(c) === undefined))
    return "this chart's categories are numbers or dates: type a number or a date as 2024-01-31";
  if (chart.type === "pie" && series.length > 1) return "a pie chart shows one series";
  const seen = new Set<string>();
  // As core's `chart` check counts what setChartData makes: the categories (and their numbers),
  // each series' values padded to them, a scatter's x and a pie's colors per point.
  const count = categories.length;
  const last = chart.series[chart.series.length - 1];
  let cells = scatter ? 0 : count * (numeric ? 2 : 1);
  for (const [i, s] of series.entries()) {
    if (typeof s?.name !== "string" || !s.name.trim()) return "each series needs a name";
    if (/[\r\n]/.test(s.name)) return "a series' name is one line";
    if (s.name.length > MAX_NAME) return `a series' name is at most ${MAX_NAME} characters`;
    const key = s.name.trim().toLowerCase();
    if (seen.has(key)) return `two series are named ${JSON.stringify(s.name)}`;
    seen.add(key);
    if (!Array.isArray(s.values) || s.values.length > categories.length)
      return `series ${JSON.stringify(s.name)} has more values than categories`;
    if (s.values.some((v) => v !== null && (typeof v !== "number" || !Number.isFinite(v))))
      return `series ${JSON.stringify(s.name)} has a value that is not a finite number`;
    const look = chart.series[i] ?? last;
    cells += count * (1 + (scatter ? 1 : 0) + (look?.colors ? 1 : 0));
  }
  return cells > MAX_CELLS ? `holds at most ${MAX_CELLS} values` : undefined;
}

/** Replaces the chart at `pos` with `chart`, untracked, one undo step, kept selected. */
function setChart(pos: number, node: Node, chart: Chart): Command {
  return (state, dispatch) =>
    attempt(state, dispatch, (tr) => {
      tr.setMeta(untracked, true).setMeta(closeHistory, true);
      tr.setNodeMarkup(pos, node.type, { ...node.attrs, chart });
      if (state.selection instanceof NodeSelection && state.selection.from === pos)
        tr.setSelection(NodeSelection.create(tr.doc, pos));
    });
}

/**
 * Word's Edit Data: the chart at `pos` takes `data`'s categories (a scatter's x values) and
 * series, each series' values padded with empty cells to the categories. A series keeps its
 * look; a new one takes the theme's next accent (a pie's new slice too). An automatic title
 * follows the only series' name. Untracked, one undo step; false for a chart Foli does not edit
 * (`chartData(node).locked`) or data `chartDataProblem` refuses.
 */
export function setChartData(pos: number, data: ChartDataEdit): Command {
  return (state, dispatch) => {
    const found = chartAt(state, pos);
    if (!found || lockOf(found.chart)) return false;
    const { node, chart } = found;
    const scatter = chart.type === "scatter";
    if (chartDataProblem(node, data)) return false;
    const count = data.categories.length;
    const theme = wordContext(state)?.envelope.theme;
    const slot = (i: number) => `accent${(i % 6) + 1}`;
    const accent = (i: number) =>
      (themeColor(theme, slot(i)) ?? (STANDARD_COLORS[slot(i)] as string)).toUpperCase();
    // What is new follows the theme where the chart does (one with colors of its own, or read
    // before schema 20, has no link).
    const follows = hasLinks(chart);
    const link = (i: number) => (follows ? { theme: { color: slot(i) } } : {});
    const last = chart.series[chart.series.length - 1];
    const x = scatter ? data.categories.map((c) => xOf(c) ?? null) : undefined;
    const series = data.series.map((s, i): ChartSeries => {
      const values = [...s.values, ...Array<null>(count - s.values.length).fill(null)];
      const own = chart.series[i];
      // A new series: the last one's look in the next accent.
      const look: ChartSeries = own ?? {
        ...(last ?? { values: [] }),
        color: accent(i),
        ...link(i),
        ...(last?.line ? { line: { ...last.line, color: accent(i), ...link(i) } } : {}),
      };
      const out: ChartSeries = { ...look, name: s.name, values };
      if (x) out.x = x;
      else delete out.x;
      if (look.colors) {
        // A pie's colors per slice: one color for all, or the theme's accents in turn.
        const varied = new Set(look.colors).size > 1 || (look.colors.length === 1 && count > 1);
        out.colors = values.map((_, k) =>
          // A slice that has one keeps its look (null: no fill).
          k < (look.colors?.length ?? 0)
            ? (look.colors?.[k] ?? null)
            : varied
              ? accent(k)
              : (look.colors?.[0] ?? accent(0)),
        );
        if (follows)
          out.colorsTheme = values.map((_, k) =>
            k < (look.colors?.length ?? 0)
              ? (look.colorsTheme?.[k] ?? null)
              : varied
                ? { color: slot(k) }
                : (look.colorsTheme?.[0] ?? (look.colors?.[0] ? null : { color: slot(0) })),
          );
      }
      return out;
    });
    const next: Chart = { ...chart, series };
    if (scatter) delete next.categories;
    else if (Array.isArray(chart.categoryValues)) {
      // Numbers or dates: their numbers, shown in the categories' format.
      const read = categoryNumber(chart);
      const numbers = data.categories.map((c) => read(c) ?? null);
      next.categoryValues = numbers;
      next.categories = numbers.map((n) =>
        n === null ? "" : formatChartNumber(n, chart.categoryFormat ?? "General", chart.lang),
      );
    } else next.categories = [...data.categories];
    // Word's own title: the only series' name, "Chart Title" over several.
    // shortcut: a chart part without `c:title` shows none over several series in Word; the model
    // does not say which it was, so Foli shows "Chart Title" until the file is read again.
    if (next.title?.auto)
      next.title = {
        ...next.title,
        text: series.length === 1 ? String(series[0]?.name) : "Chart Title",
      };
    return setChart(pos, node, next)(state, dispatch);
  };
}

/**
 * The title of the chart at `pos`: `title` typed (its look kept; not blank, at most 4096
 * characters), or null for none (Word's Chart Title ▸ None). Untracked, one undo step; false when it is so already.
 */
export function setChartTitle(pos: number, title: string | null): Command {
  return (state, dispatch) => {
    const found = chartAt(state, pos);
    if (!found) return false;
    const { node, chart } = found;
    if (title !== null && (typeof title !== "string" || !title.trim() || title.length > MAX_TITLE))
      return false;
    if (title === null ? !chart.title : chart.title?.text === title && !chart.title.auto)
      return false;
    const next: Chart = { ...chart };
    if (title === null) delete next.title;
    else {
      const { auto: _auto, ...look } = chart.title ?? { text: "" };
      next.title = { ...look, text: title };
    }
    return setChart(pos, node, next)(state, dispatch);
  };
}
