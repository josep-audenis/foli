/**
 * Word's Sort (53.2): a table's rows, or paragraphs (a list's items too), by up to three keys read
 * as text, numbers or dates in the document's language. The order is decided here once and goes
 * out as one step (`rearrange`), so everybody in a shared session gets the same whatever their
 * own language, and what someone types in a row meanwhile goes with the row (ADR-0029).
 */
import { Fragment, type Node } from "../model/index.js";
import { rearrange } from "../transform/rearrange.js";
import { cellValue, isNumberAlone, numberStyle } from "./formula.js";
import { partsRanges } from "./outline.js";
import { TextSelection } from "./selection.js";
import type { Command, EditorState } from "./state.js";
import { apply, around, rowPos, tooLargeToShare, tracking } from "./tablecommands.js";
import { CellSelection } from "./tables.js";
import { wordContext } from "./word.js";
import { languageAt } from "./wordformat.js";

/** How a key's text is read. */
export type SortType = "text" | "number" | "date";

export interface SortKey {
  /** The table's column, or the part of a paragraph between separators; from 0. */
  field: number;
  type: SortType;
  descending?: boolean;
}

export interface SortOptions {
  /** One to three, the first deciding first. */
  keys: readonly SortKey[];
  /** The first row or paragraph is a header: it stays. */
  header?: boolean;
  /** What parts a paragraph's fields (a tab without one). Not used for a table. */
  separator?: string;
  /** The language whose order, numbers and dates are used (BCP 47); without one, the text's. */
  language?: string;
}

/**
 * Why there is no sort: changes are being tracked, cells merged down the table (as Word), a
 * comment, bookmark or field reaching from one row or paragraph into the next, a content control
 * holding some of them, a section's end or a table among the paragraphs, nothing to put in order,
 * or, where others edit too, more than one change can carry to them.
 */
export type SortRefused =
  | "tracking"
  | "merged"
  | "range"
  | "control"
  | "section"
  | "table"
  | "size"
  | "nothing";

/** What a sort would sort, for a dialog. */
export interface SortTarget {
  of: "rows" | "paragraphs";
  /** The fields' texts in the first row or paragraph: names for the dialog when it is a header. */
  fields: string[];
  /** What each field's texts look like. */
  types: SortType[];
  /** Whether the first row or paragraph looks like a header (or is one, repeated on each page). */
  header: boolean;
  language: string;
}

/** A row, or a paragraph with the deeper list items under it. */
interface Unit {
  nodes: Node[];
  fields: string[];
}

interface Target {
  of: "rows" | "paragraphs";
  from: number;
  to: number;
  units: Unit[];
  /** Header rows (repeated on each page) left out above `from`. */
  headers: number;
}

/** The text `block` shows: no field codes, nothing deleted by a tracked change. @internal */
export function shownText(block: Node): string {
  let text = "";
  /** For each field around: whether it is still its code. */
  const codes: boolean[] = [];
  block.descendants((node) => {
    const name = node.type.name;
    if (name === "table") return false;
    if (node.isTextblock && text) text += "\n";
    if (name === "fieldStart") codes.push(true);
    else if (name === "fieldSeparator") codes[codes.length - 1] = false;
    else if (name === "fieldEnd") codes.pop();
    else if (codes.includes(true) || node.marks.some((m) => m.type.name === "deletion"))
      return true;
    else if (node.isText) text += node.text;
    else if (name === "tab") text += "\t";
    else if (name === "hardBreak") text += " ";
    return true;
  });
  return text;
}

/** The paragraphs a sort takes: those selected, else the list around the caret. */
function paragraphs(
  state: EditorState,
): { parent: Node; start: number; first: number; last: number } | null {
  const { $from, $to } = state.selection;
  const depth = $from.sharedDepth($to.pos);
  const at = Math.min(depth, $from.depth - 1, $to.depth - 1);
  if (at < 0) return null;
  const parent = $from.node(at);
  const start = $from.start(at);
  let first = $from.index(at);
  let last = $to.index(at);
  // A selection to the next paragraph's start does not take it in.
  if (last > first && $to.depth === at + 1 && $to.parentOffset === 0) last--;
  if (first === last && $from.depth === at + 1) {
    const resolver = wordContext(state)?.resolver;
    const inList = (i: number) => {
      const node = parent.maybeChild(i);
      return !!node?.isTextblock && !!resolver?.numbering(node.attrs);
    };
    if (!inList(first)) return null;
    while (inList(first - 1)) first--;
    while (inList(last + 1)) last++;
  }
  return { parent, start, first, last };
}

/** Whether there is something to sort at the selection; cheap, for a button. */
export function canSort(state: EditorState): boolean {
  if (tracking(state)) return false;
  const { selection } = state;
  if (selection instanceof CellSelection) return true;
  const { $from, $to } = selection;
  if (!$from.parent.isTextblock) return false;
  const found = paragraphs(state);
  if (found && found.last > found.first) return true;
  return $from.sharedDepth($to.pos) >= $from.depth - 1 && around(state) !== null;
}

/** An id of a content control around some of the units but not all: moving them would part it. */
function partsControls(units: readonly Unit[]): boolean {
  const counts = new Map<string, number>();
  for (const { nodes } of units) {
    const ids = new Set(nodes.flatMap((n) => (n.attrs.controls as string[] | null) ?? []));
    for (const id of ids) counts.set(id, (counts.get(id) ?? 0) + 1);
  }
  return [...counts.values()].some((n) => n > 1 && n < units.length);
}

/** The paragraphs to sort, two or more; else it is rows. */
function severalParagraphs(state: EditorState) {
  const run = state.selection instanceof CellSelection ? null : paragraphs(state);
  return run && run.last > run.first ? run : null;
}

/** The rows of the table around that a sort takes, first to last: those selected, else all. */
function rowsAround(state: EditorState) {
  const cells = around(state);
  if (!cells) return null;
  const some = state.selection instanceof CellSelection && cells.bottom > cells.top;
  const top = some ? cells.top : 0;
  const last = some ? cells.bottom : cells.table.childCount - 1;
  let first = top;
  // Rows repeated on each page are a run from the top: they stay there.
  while (first <= last && cells.table.child(first).attrs.header === true) first++;
  return { ...cells, first, last, headers: first - top };
}

/**
 * Where the cell `column` of each row a sort would order is, the first row left out with
 * `header`; null when it would sort paragraphs. A row with fewer cells has none.
 */
export function sortedCells(state: EditorState, column: number, header: boolean): number[] | null {
  const rows = severalParagraphs(state) ? null : rowsAround(state);
  if (!rows) return null;
  const { table, pos, first, last, headers } = rows;
  const found: number[] = [];
  const from = first + (header && !headers ? 1 : 0);
  let start = pos + 1;
  table.forEach((row, _, r) => {
    let cell = start + 1;
    start += row.nodeSize;
    if (r < from || r > last || column >= row.childCount) return;
    for (let i = 0; i < column; i++) cell += row.child(i).nodeSize;
    found.push(cell);
  });
  return found;
}

function target(state: EditorState, separator: string): Target | { refused: SortRefused } {
  if (tracking(state)) return { refused: "tracking" };
  const run = severalParagraphs(state);
  let found: Target;
  if (run) {
    const { parent, start, first, last } = run;
    const resolver = wordContext(state)?.resolver;
    const units: Unit[] = [];
    let from = start;
    for (let i = 0; i < first; i++) from += parent.child(i).nodeSize;
    let to = from;
    let top: number | null = null;
    for (let i = first; i <= last; i++) {
      const node = parent.child(i);
      to += node.nodeSize;
      if (!node.isTextblock) return { refused: "table" };
      if (node.attrs.section) return { refused: "section" };
      const level = resolver?.numbering(node.attrs)?.level ?? null;
      const above = units[units.length - 1];
      // An item under another in its list goes with it.
      if (above && level !== null && top !== null && level > top) above.nodes.push(node);
      else {
        top = level;
        units.push({ nodes: [node], fields: shownText(node).split(separator) });
      }
    }
    found = { of: "paragraphs", from, to, units, headers: 0 };
  } else {
    const rows = rowsAround(state);
    if (!rows) return { refused: "nothing" };
    const { table, pos, grid, first, last, headers } = rows;
    if (grid.some((c) => c.rowSpan > 1 && c.row <= last && c.row + c.rowSpan > first))
      return { refused: "merged" };
    const units: Unit[] = [];
    for (let r = first; r <= last; r++) {
      const row = table.child(r);
      units.push({ nodes: [row], fields: row.content.content.map(shownText) });
    }
    found = {
      of: "rows",
      from: rowPos(table, pos, first),
      to: rowPos(table, pos, last + 1),
      units,
      headers,
    };
  }
  if (found.units.length < 2) return { refused: "nothing" };
  if (found.units.some(({ nodes }) => partsRanges(nodes))) return { refused: "range" };
  if (partsControls(found.units)) return { refused: "control" };
  if (tooLargeToShare(state, found.from, found.to)) return { refused: "size" };
  return found;
}

const languageOf = (state: EditorState, language?: string) => {
  const tag = language ?? languageAt(state) ?? "en-US";
  try {
    return Intl.getCanonicalLocales(tag)[0] ?? "en-US";
  } catch {
    return "en-US";
  }
};

/** What Sort would sort at the selection, or why it cannot. */
export function sortTarget(
  state: EditorState,
  separator = "\t",
): SortTarget | { refused: SortRefused } {
  const found = target(state, separator);
  if ("refused" in found) return found;
  const language = languageOf(state);
  const { units, of, headers } = found;
  const first = units[0]?.fields ?? [];
  const count = Math.max(...units.map((u) => u.fields.length));
  const style = numberStyle(language);
  const looks = (texts: string[]): SortType => {
    const filled = texts.filter((t) => t.trim());
    if (!filled.length) return "text";
    const readsAs = (type: SortType) => {
      const read = reader(type, language);
      return filled.every((t) => read(t) !== null);
    };
    if (filled.every((t) => isNumberAlone(t, style))) return "number";
    if (readsAs("date")) return "date";
    // Sums, percentages, prices: figures without a word.
    return filled.every((t) => !/\p{L}/u.test(t)) && readsAs("number") ? "number" : "text";
  };
  const types: SortType[] = [];
  let header = false;
  for (let i = 0; i < count; i++) {
    const texts = units.map((u) => u.fields[i] ?? "");
    const type = looks(texts.slice(1));
    types.push(type);
    // A name above numbers or dates.
    if (type !== "text" && texts[0]?.trim() && looks([texts[0]]) === "text") header = true;
  }
  return {
    of,
    fields: Array.from({ length: count }, (_, i) => (first[i] ?? "").trim()),
    types: header ? types : types.map((_, i) => looks(units.map((u) => u.fields[i] ?? ""))),
    header: header && !headers,
    language,
  };
}

/** How `type` reads a text in `language`: null for one that is not such a value. */
function reader(type: SortType, language: string): (text: string) => number | null {
  if (type === "date") {
    const dates = dateReader(language);
    return (text) => dates(text);
  }
  const style = numberStyle(language);
  return (text) => cellValue(text, style)?.value ?? null;
}

/**
 * Word's Sort (53.2). The rows of the table around the caret (or of the cells selected), or the
 * paragraphs selected (the list around the caret), in the order of `keys`; ties keep the order
 * they had. Texts go by the language's rules, whatever their letters' case, empty ones first; numbers are read as formulas read them, and dates in the language's order of day and
 * month, with what is not one first. Descending turns all of it round. Header rows (repeated on
 * each page) stay, and so does the first with `header`. Items under a list's item go with it.
 * One undo step; refused as `sortTarget` says.
 */
export function sort(options: SortOptions): Command {
  return (state, dispatch) => {
    const { keys, header, separator = "\t" } = options;
    const valid = (key: SortKey) => Number.isInteger(key.field) && key.field >= 0;
    if (!keys.length || keys.length > 3 || !keys.every(valid) || !separator) return false;
    const found = target(state, separator);
    if ("refused" in found) return false;
    const fixed = header && !found.headers ? 1 : 0;
    const units = found.units.slice(fixed);
    if (units.length < 2) return false;
    if (!dispatch) return true;
    const language = languageOf(state, options.language);
    const collator = new Intl.Collator(language, { usage: "sort", sensitivity: "accent" });
    const read = keys.map(({ type }) => (type === "text" ? null : reader(type, language)));
    const rows = units.map((unit) => ({
      unit,
      values: keys.map(({ field }, i) => {
        const text = unit.fields[field] ?? "";
        return read[i] ? (read[i](text) ?? Number.NEGATIVE_INFINITY) : text;
      }),
    }));
    rows.sort((x, y) => {
      for (const [i, { descending }] of keys.entries()) {
        const [a, b] = [x.values[i], y.values[i]];
        const by =
          typeof a === "string"
            ? collator.compare(a, b as string)
            : a === b
              ? 0
              : (a as number) < (b as number)
                ? -1
                : 1;
        if (by) return descending ? -by : by;
      }
      return 0;
    });
    const nodes = [...found.units.slice(0, fixed), ...rows.map((r) => r.unit)].flatMap(
      (u) => u.nodes,
    );
    return apply(state, dispatch, (tr) => {
      const { from, to } = found;
      tr.step(rearrange(tr.doc, from, to, Fragment.from(nodes)));
      const { selection } = state;
      if (selection instanceof CellSelection) {
        const last = tr.doc.resolve(to).nodeBefore as Node;
        const cell = to - 1 - (last.lastChild as Node).nodeSize;
        tr.setSelection(CellSelection.create(tr.doc, from + 1, cell));
      } else if (!selection.empty) tr.setSelection(TextSelection.create(tr.doc, from + 1, to - 1));
    });
  };
}

// ---- Dates -------------------------------------------------------------------------------------

interface DateWords {
  /** The day, the month and the year in the order the language writes them. */
  order: ("day" | "month" | "year")[];
  months: Map<string, number>;
  /** Words a date may have that say nothing: weekdays, "de". */
  other: Set<string>;
}
const dateWords = new Map<string, DateWords>();

const bare = (word: string) => word.toLowerCase().replace(/\./g, "");
const wordsIn = (text: string) => bare(text).match(/\p{L}[\p{L}\p{M}]*/gu) ?? [];

function wordsOf(language: string): DateWords {
  let found = dateWords.get(language);
  if (found) return found;
  const at = (options: Intl.DateTimeFormatOptions, date: Date) =>
    new Intl.DateTimeFormat(language, {
      ...options,
      timeZone: "UTC",
      calendar: "gregory",
    }).formatToParts(date);
  const order = at({ day: "numeric", month: "numeric", year: "numeric" }, new Date(0))
    .map((p) => p.type)
    .filter((t) => t === "day" || t === "month" || t === "year");
  const months = new Map<string, number>();
  const other = new Set(
    // 1st, 1er, 1º, 1.º; del 2026; 10 p. m.
    "st nd rd th er re º ª o de del d den le am pm a p m t z".split(" "),
  );
  const named = new Map<string, Set<number>>();
  for (let m = 0; m < 12; m++)
    for (const month of ["long", "short"] as const)
      for (const tag of [language, "en"]) {
        const date = new Date(Date.UTC(2023, m, 1));
        const format = { month, day: "numeric", timeZone: "UTC", calendar: "gregory" } as const;
        const name = new Intl.DateTimeFormat(tag, format)
          .formatToParts(date)
          .find((p) => p.type === "month")?.value;
        // One written as a figure and a sign (3月) is read by its figure.
        for (const word of wordsIn(name ?? "")) {
          if (/\d/.test(name ?? "")) other.add(word);
          else named.set(word, (named.get(word) ?? new Set()).add(m + 1));
        }
      }
  // A word that goes with several months ("de març", "d’abril") names none of them.
  for (const [word, which] of named) {
    const [month] = which;
    if (which.size === 1 && month && !other.has(word)) months.set(word, month);
    else other.add(word);
  }
  for (let d = 0; d < 7; d++)
    for (const weekday of ["long", "short"] as const)
      for (const part of at(
        { weekday, day: "numeric", month: "long", year: "numeric" },
        new Date(Date.UTC(2023, 0, 1 + d)),
      ))
        if (part.type === "weekday" || part.type === "literal")
          for (const word of wordsIn(part.value)) other.add(word);
  found = { order, months, other };
  dateWords.set(language, found);
  return found;
}

/**
 * Reads the dates `language` writes (`5/3/2026`, `5 mar 2026`, `2026-03-05`), with a time or
 * without, as milliseconds; one without a year is this year's, a time alone today's. Null for
 * what is not one: a number alone, a day no month has.
 * @internal
 */
export function dateReader(language: string, now = new Date()): (text: string) => number | null {
  const { order, months, other } = wordsOf(language);
  const year = now.getFullYear();
  return (text) => {
    let rest = bare(
      text
        .trim()
        .slice(0, 100)
        .normalize("NFC")
        .replace(/(\d)\.(?=\d)/g, "$1/"),
    );
    let time = 0;
    const clock = /(\d{1,2}):(\d{2})(?::(\d{2})(?:[.,]\d+)?)?(?:\s*([ap])\s?m\b)?/.exec(rest);
    if (clock) {
      let hour = Number(clock[1]);
      if (clock[4]) hour = (hour % 12) + (clock[4] === "p" ? 12 : 0);
      const [minute, second] = [Number(clock[2]), Number(clock[3] ?? 0)];
      if (hour > 23 || minute > 59 || second > 59) return null;
      time = ((hour * 60 + minute) * 60 + second) * 1000;
      rest = rest.replace(clock[0], " ");
    }
    const words = wordsIn(rest);
    if (words.some((word) => !months.has(word) && !other.has(word))) return null;
    const all = words.filter((word) => months.has(word));
    // Tuesday is March too in some ("mar, 7 abr"): the one that is only a month's.
    const only = all.filter((word) => !other.has(word));
    const named = only.length ? only : all;
    if (new Set(named.map((word) => months.get(word))).size > 1) return null;
    const figures = rest.match(/\d+/g) ?? [];
    const long = figures.findIndex((f) => f.length === 4);
    // Beside a whole date in figures ("mar, 6/1/2026", "mar 6/1") it is Tuesday.
    const weekday =
      !only.length &&
      (figures.length === 3 ||
        (long < 0 && /\p{L}[\s,]+\d+\s*[/.\-\u2010-\u2015]\s*\d/u.test(rest)));
    const month = weekday ? 0 : (months.get(named[0] ?? "") ?? 0);
    if (!figures.length && !month && clock)
      return Date.UTC(year, now.getMonth(), now.getDate()) + time;
    if (figures.some((f) => f.length > 4) || figures.length > 3) return null;
    const parts: Partial<Record<"day" | "month" | "year", string>> = {};
    const take = (names: ("day" | "month" | "year")[]) =>
      names.forEach((name, i) => {
        if (figures[i] !== undefined) parts[name] = figures[i];
      });
    if (month) {
      if (figures.length === 1) take([long === 0 ? "year" : "day"]);
      else if (figures.length === 2) take(long === 0 ? ["year", "day"] : ["day", "year"]);
      else return null;
    } else {
      // Or the signs after the figures (2026年5月4日); "1 o 2" is no date.
      if (!/\d\s*[/.\-\u2010-\u2015\p{Script=Han}\p{Script=Hangul}]\s*\d/u.test(rest)) return null;
      if (figures.length === 3) take(long === 0 ? ["year", "month", "day"] : order);
      else if (figures.length === 2 && long >= 0)
        take(long === 0 ? ["year", "month"] : ["month", "year"]);
      else if (figures.length === 2) take(order.filter((name) => name !== "year"));
      else return null;
    }
    let day = Number(parts.day ?? 1);
    let m = month || Number(parts.month);
    // 3/15 where the day goes first can only be 15 March.
    if (!month && m > 12 && day <= 12) [day, m] = [m, day];
    let y = parts.year === undefined ? year : Number(parts.year);
    if (parts.year && parts.year.length <= 2) y += y < 50 ? 2000 : 1900;
    const date = new Date(Date.UTC(2000, m - 1, day));
    date.setUTCFullYear(y, m - 1, day);
    if (date.getUTCMonth() !== m - 1 || date.getUTCDate() !== day) return null;
    return date.getTime() + time;
  };
}
