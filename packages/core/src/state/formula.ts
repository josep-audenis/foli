/**
 * Word's formulas (`{ =SUM(ABOVE) }`, 53.5): numbers read from a table's cells, an expression
 * worked out from its text, and the result written as Word writes it. The expression is parsed as
 * data by the parser here (nothing is evaluated as code), with limits on its length, its nesting
 * and how many cells it reads. Checked against Word 16 (ADR-0029).
 *
 * Decimal, thousands and list separators are those of the text's language: Word takes the
 * computer's, and ignores the ones a file names (`w:decimalSymbol`, `w:listSeparator`).
 */
import type { Node } from "../model/index.js";

/** How a language writes numbers and lists of them. */
export interface NumberStyle {
  decimal: string;
  group: string;
  list: string;
  /** Its country's currency sign, and whether it stands before the number. */
  currency: string;
  before: boolean;
}

const EURO = new Set(
  "AD AT BE BG CY DE EE ES FI FR GR HR IE IT LT LU LV MC ME MT NL PT SI SK SM VA XK".split(" "),
);
/** The signs that are not a dollar. shortcut: the commonest; add a country's when it is asked for. */
const SIGNS: Readonly<Record<string, string>> = {
  GB: "£",
  JP: "¥",
  CN: "¥",
  BR: "R$",
  CH: "CHF",
  IN: "₹",
  KR: "₩",
  PL: "zł",
  CZ: "Kč",
  DK: "kr",
  NO: "kr",
  SE: "kr",
  RU: "₽",
  UA: "₴",
  TR: "₺",
  IL: "₪",
};

const styles = new Map<string, NumberStyle>();
/** The same object for every language that writes numbers alike. */
const alike = new Map<string, NumberStyle>();

/** The number style of `language` (a BCP 47 tag; English without one, or one not known). */
export function numberStyle(language?: string | null): NumberStyle {
  const key = language || "en-US";
  let found = styles.get(key);
  if (!found) {
    let part = { decimal: ".", group: "," };
    let region = "US";
    let before = true;
    try {
      const parts = new Intl.NumberFormat(key).formatToParts(1234567.8);
      const of = (type: string) => parts.find((p) => p.type === type)?.value;
      part = { decimal: of("decimal") ?? ".", group: of("group") ?? "," };
      region = new Intl.Locale(key).maximize().region ?? "US";
      const money = new Intl.NumberFormat(key, { style: "currency", currency: "USD" });
      before = /^[^\d]*\p{Sc}/u.test(money.format(1));
    } catch {
      // Not a tag: English.
    }
    const currency = EURO.has(region) ? "€" : (SIGNS[region] ?? "$");
    // Languages that group by spaces write a no-break one, a narrow one or not. A typed one parts
    // two numbers, as in Word: `1 234` is 1 and 234.
    const group = /\s/.test(part.group) ? "\u00a0" : part.group;
    const own = { ...part, group, list: part.decimal === "," ? ";" : ",", currency, before };
    const written = JSON.stringify([own.decimal, group, currency, before]);
    found = alike.get(written) ?? own;
    alike.set(written, found);
    styles.set(key, found);
  }
  return found;
}

/** What went into a value, which decides how it is written. */
interface Shown {
  decimals: number;
  grouped: boolean;
  currency: boolean;
  brackets: boolean;
  divided: boolean;
}

/** A number and how it is to be written. @internal */
export interface FormulaValue {
  value: number;
  shown: Shown;
}

const PLAIN: Shown = {
  decimals: 0,
  grouped: false,
  currency: false,
  brackets: false,
  divided: false,
};

const joined = (a: Shown, b: Shown): Shown => ({
  decimals: Math.max(a.decimals, b.decimals),
  grouped: a.grouped || b.grouped,
  currency: a.currency || b.currency,
  brackets: a.brackets || b.brackets,
  divided: a.divided || b.divided,
});

/** Why a formula has no result. */
export type FormulaProblem =
  | "syntax"
  | "zero-divide"
  | "no-cell"
  | "no-table"
  | "circular"
  | "size";

/** @internal */
export class FormulaError extends Error {
  constructor(readonly problem: FormulaProblem) {
    super(problem);
  }
}
const wrong = (problem: FormulaProblem = "syntax"): never => {
  throw new FormulaError(problem);
};

const MAX_LENGTH = 4000;
const MAX_DEPTH = 64;

type Token =
  | { type: "number"; value: number; shown: Shown }
  | { type: "word"; text: string }
  | { type: "sign"; text: string };

const escaped = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
const numbers = new Map<NumberStyle, RegExp>();

/** A number at the start of a text: grouped in threes, or plain; or its decimals alone. */
function numberPattern(style: NumberStyle): RegExp {
  let found = numbers.get(style);
  if (!found) {
    const group = style.group === "\u00a0" ? "[\\u00a0\\u202f]" : escaped(style.group);
    const decimal = escaped(style.decimal);
    found = new RegExp(
      `^(?:(\\d{1,3}(?:${group}\\d{3})+)(?!\\d)|(\\d+))(?:${decimal}(\\d+))?|^${decimal}(\\d+)`,
      "u",
    );
    numbers.set(style, found);
  }
  return found;
}

/** The number at the start of `text`, and how long it is there. */
function readNumber(
  text: string,
  style: NumberStyle,
): { value: number; shown: Shown; length: number } | null {
  const match = numberPattern(style).exec(text);
  if (!match) return null;
  const [all, grouped, plain, fraction = match[4] ?? ""] = match;
  const whole = (grouped ?? plain ?? "0").replace(/\D/g, "");
  return {
    value: Number(`${whole}.${fraction || "0"}`),
    shown: { ...PLAIN, decimals: fraction.length, grouped: grouped !== undefined },
    length: all.length,
  };
}

/** `text` in parts. In a cell, what is not part of a sum is passed over; in a formula it is wrong. */
function tokenize(text: string, style: NumberStyle, cell: boolean): Token[] {
  if (text.length > MAX_LENGTH) return wrong("size");
  const out: Token[] = [];
  let i = 0;
  const signs = cell ? "+-*/^%()" : `+-*/^%()=<>:${style.list}`;
  while (i < text.length) {
    const rest = text.slice(i);
    const c = rest[0] as string;
    const number = readNumber(rest, style);
    if (number) {
      i += number.length;
      const power = /^E([+-]\d{1,3})(?![\p{L}\d])/iu.exec(text.slice(i));
      if (power) {
        i += power[0].length;
        number.value *= 10 ** Number(power[1]);
      } else if (/^e\d/i.test(text.slice(i))) wrong();
      const { value, shown } = number;
      out.push({ type: "number", value, shown });
      continue;
    }
    if (rest.startsWith(style.currency)) {
      i += style.currency.length;
      const last = out[out.length - 1];
      if (style.before) {
        const space = /^\s*/.exec(text.slice(i))?.[0].length ?? 0;
        const next = readNumber(text.slice(i + space), style);
        if (next) {
          i += space + next.length;
          out.push({ ...next, type: "number", shown: { ...next.shown, currency: true } });
        } else if (!cell) wrong();
      } else if (last?.type === "number") last.shown = { ...last.shown, currency: true };
      // In front of a number where it goes after it: nothing Word reads as one.
      else if (!cell || /^\s*[\d]/.test(text.slice(i))) wrong();
      continue;
    }
    const word = /^[\p{L}_][\p{L}\p{N}_]*/u.exec(rest)?.[0];
    if (word) {
      i += word.length;
      if (!cell) out.push({ type: "word", text: word });
      continue;
    }
    const pair = /^(?:<>|<=|>=)/.exec(rest)?.[0];
    if (pair && !cell) out.push({ type: "sign", text: pair });
    else if (signs.includes(c)) out.push({ type: "sign", text: c });
    else if (!/\s/.test(c) && !cell) wrong();
    i += pair && !cell ? 2 : c.length;
  }
  return out;
}

/** A place in a table: columns and rows from 1; a column or a row alone is 0 in the other. @internal */
export interface CellReference {
  column: number;
  row: number;
}

/** What a formula reads outside itself. Values are null for a cell without a number. @internal */
export interface FormulaScope {
  style: NumberStyle;
  cells(from: CellReference, to: CellReference): readonly (FormulaValue | null)[];
  /** A cell on its own: undefined when the table has none there. */
  cell(at: CellReference): FormulaValue | null | undefined;
  towards(side: "ABOVE" | "BELOW" | "LEFT" | "RIGHT"): readonly FormulaValue[];
  /** What bookmark `name` holds, as a number; undefined when there is none. */
  bookmark(name: string): FormulaValue | null | undefined;
}

const REFERENCE = /^([A-Za-z]{1,2})(\d{1,5})$/;
const COLUMN = /^[A-Za-z]{1,2}$/;
const columnNumber = (letters: string) =>
  [...letters.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);

/** Fourteen digits, as Word keeps: 0.1 + 0.2 is 0.3. */
const kept = (value: number) => Number(value.toPrecision(14));

/** The place of `value`'s first digit: 0 for units, 1 for tens, -1 for tenths. */
const magnitude = (value: number) =>
  value ? Number(Math.abs(value).toExponential(14).split("e")[1]) : 0;

/** `value` to `places` (tens, hundreds when negative), halves away from zero. */
function rounded(value: number, places: number): number {
  // Nothing to round past the digits a number keeps.
  if (magnitude(value) + places >= 15) return value;
  const [digits = "0", power = "0"] = Math.abs(value).toExponential(14).split("e");
  const whole = Math.round(Number(`${digits}e${Number(power) + places}`));
  // (Adding 0: never -0.)
  return Math.sign(value) * Number(`${whole}e${-places}`) + 0;
}

const LISTS: Readonly<Record<string, (values: readonly number[]) => number>> = {
  SUM: (v) => v.reduce((a, b) => a + b, 0),
  PRODUCT: (v) => (v.length ? v.reduce((a, b) => a * b, 1) : 0),
  AVERAGE: (v) => (v.length ? v.reduce((a, b) => a + b, 0) / v.length : wrong("zero-divide")),
  COUNT: (v) => v.length,
  MAX: (v) => v.reduce((a, b) => Math.max(a, b), v[0] ?? 0),
  MIN: (v) => v.reduce((a, b) => Math.min(a, b), v[0] ?? 0),
};
const SIDES = new Set(["ABOVE", "BELOW", "LEFT", "RIGHT"]);
const SINGLE: Readonly<Record<string, number>> = {
  ABS: 1,
  AND: 2,
  IF: 3,
  INT: 1,
  MOD: 2,
  NOT: 1,
  OR: 2,
  ROUND: 2,
  SIGN: 1,
};
/** The functions Word's Formula dialog offers. */
export const FORMULA_FUNCTIONS: readonly string[] = [
  ...Object.keys(LISTS),
  ...Object.keys(SINGLE),
  "DEFINED",
  "FALSE",
  "TRUE",
].sort();

class Parser {
  private at = 0;
  private depth = 0;

  constructor(
    private readonly tokens: readonly Token[],
    /** None in a cell's own text, where numbers side by side are added. */
    private readonly scope: FormulaScope | null,
  ) {}

  private sign(...texts: string[]): string | null {
    const token = this.tokens[this.at];
    if (token?.type !== "sign" || !texts.includes(token.text)) return null;
    this.at++;
    return token.text;
  }

  private expect(text: string): void {
    if (!this.sign(text)) wrong();
  }

  all(): FormulaValue {
    const value = this.scope ? this.comparison() : this.sum();
    if (this.at < this.tokens.length) wrong();
    return value;
  }

  private comparison(): FormulaValue {
    if (++this.depth > MAX_DEPTH) wrong("size");
    let left = this.sum();
    for (let op = this.sign("=", "<>", "<=", ">=", "<", ">"); op; ) {
      const right = this.sum();
      const [a, b] = [kept(left.value), kept(right.value)];
      const holds = {
        "=": a === b,
        "<>": a !== b,
        "<": a < b,
        ">": a > b,
        "<=": a <= b,
        ">=": a >= b,
      }[op];
      left = { value: holds ? 1 : 0, shown: PLAIN };
      op = this.sign("=", "<>", "<=", ">=", "<", ">");
    }
    this.depth--;
    return left;
  }

  private sum(): FormulaValue {
    let left = this.product();
    for (;;) {
      const op = this.sign("+", "-");
      const next = this.tokens[this.at];
      const beside =
        !op &&
        !this.scope &&
        (next?.type === "number" || (next?.type === "sign" && next.text === "("));
      if (!op && !beside) return left;
      const right = this.product();
      left = {
        value: op === "-" ? left.value - right.value : left.value + right.value,
        shown: joined(left.shown, right.shown),
      };
    }
  }

  private product(): FormulaValue {
    let left = this.power();
    for (let op = this.sign("*", "/"); op; op = this.sign("*", "/")) {
      const right = this.power();
      if (op === "/" && !right.value) wrong("zero-divide");
      const shown = joined(left.shown, right.shown);
      left =
        op === "*"
          ? { value: left.value * right.value, shown }
          : { value: left.value / right.value, shown: { ...shown, divided: true } };
    }
    return left;
  }

  private power(): FormulaValue {
    const base = this.unary();
    if (!this.sign("^")) return base;
    if (++this.depth > MAX_DEPTH) wrong("size");
    const by = this.power();
    this.depth--;
    const value = base.value ** by.value;
    if (!Number.isFinite(value)) wrong(base.value ? "size" : "zero-divide");
    return { value, shown: joined(base.shown, by.shown) };
  }

  private unary(): FormulaValue {
    let minus = false;
    while (this.sign("-")) minus = !minus;
    let { value, shown } = this.atom();
    if (this.sign("%")) {
      value /= 100;
      shown = { ...shown, decimals: shown.decimals + 2 };
    }
    return { value: minus ? -value : value, shown };
  }

  private atom(): FormulaValue {
    const token = this.tokens[this.at++];
    const after = this.tokens[this.at];
    // `A:A` and `1:2` only as what a function takes many of.
    if (!token || (after?.type === "sign" && after.text === ":")) return wrong();
    if (token.type === "number") {
      return token;
    }
    if (token.type === "sign") {
      if (token.text !== "(") return wrong();
      const [inner, close] = [this.tokens[this.at], this.tokens[this.at + 1]];
      // A number alone in brackets is a negative one, as accounts write it.
      if (inner?.type === "number" && close?.type === "sign" && close.text === ")") {
        this.at += 2;
        return { value: -inner.value, shown: { ...inner.shown, brackets: true } };
      }
      if (++this.depth > MAX_DEPTH) wrong("size");
      const value = this.scope ? this.comparison() : this.sum();
      this.depth--;
      this.expect(")");
      return value;
    }
    const scope = this.scope as FormulaScope;
    const name = token.text.toUpperCase();
    if (name === "TRUE" || name === "FALSE")
      return { value: name === "TRUE" ? 1 : 0, shown: PLAIN };
    if (this.sign("(")) return this.call(name);
    const reference = REFERENCE.exec(token.text);
    if (reference) {
      const [, column = "", row = ""] = reference;
      const found = scope.cell({ column: columnNumber(column), row: Number(row) });
      if (found !== undefined) return found ?? { value: 0, shown: PLAIN };
    }
    const found = scope.bookmark(token.text);
    if (found === undefined) return wrong(reference ? "no-cell" : "syntax");
    return found ?? { value: 0, shown: PLAIN };
  }

  private call(name: string): FormulaValue {
    const { list } = (this.scope as FormulaScope).style;
    if (name === "DEFINED") {
      const token = this.tokens[this.at];
      const start = this.at;
      let defined = false;
      try {
        this.comparison();
        defined = true;
      } catch (error) {
        if (!(error instanceof FormulaError) || token?.type !== "word") throw error;
        this.at = start + 1;
      }
      this.expect(")");
      return { value: defined ? 1 : 0, shown: PLAIN };
    }
    const work = LISTS[name];
    if (work) {
      const found: FormulaValue[] = [];
      do for (const value of this.several()) found.push(value);
      while (this.sign(list));
      this.expect(")");
      const shown = found.reduce((s, v) => joined(s, v.shown), PLAIN);
      return {
        value: work(found.map((v) => v.value)),
        // A count of prices is written as one, as Word writes it.
        shown:
          name === "COUNT"
            ? { ...shown, decimals: 0 }
            : { ...shown, divided: shown.divided || name === "AVERAGE" },
      };
    }
    const count = SINGLE[name];
    if (!count) return wrong();
    const args: FormulaValue[] = [];
    for (let i = 0; i < count; i++) {
      if (i) this.expect(list);
      args.push(this.comparison());
    }
    this.expect(")");
    const [a = 0, b = 0] = args.map((v) => v.value);
    const shown = (args[0] as FormulaValue).shown;
    const truth = (value: boolean) => ({ value: value ? 1 : 0, shown: PLAIN });
    switch (name) {
      case "ABS":
        return { value: Math.abs(a), shown };
      case "AND":
        return truth(a !== 0 && b !== 0);
      case "OR":
        return truth(a !== 0 || b !== 0);
      case "NOT":
        return truth(a === 0);
      case "IF":
        return (a ? args[1] : args[2]) as FormulaValue;
      case "INT":
        return { value: Math.trunc(kept(a)), shown: { ...shown, decimals: 0, divided: false } };
      case "MOD":
        return b
          ? { value: a % b, shown: joined(shown, args[1]?.shown ?? PLAIN) }
          : wrong("zero-divide");
      case "SIGN":
        return { value: Math.sign(a), shown: PLAIN };
      default: {
        const places = Math.max(-20, Math.min(20, Math.trunc(b)));
        return {
          value: rounded(a, places),
          shown: { ...shown, decimals: Math.max(places, 0), divided: false },
        };
      }
    }
  }

  /** An argument of a function over many: a side, a range of cells, a column, a row or a value. */
  private several(): readonly FormulaValue[] {
    const scope = this.scope as FormulaScope;
    const first = this.tokens[this.at];
    const next = this.tokens[this.at + 1];
    const last = this.tokens[this.at + 2];
    const ranged = next?.type === "sign" && next.text === ":";
    const present = (cells: readonly (FormulaValue | null)[]) => cells.filter((c) => c !== null);
    if (ranged) {
      const from = place(first);
      const to = place(last);
      if (!from || !to || !from.row !== !to.row || !from.column !== !to.column) return wrong();
      this.at += 3;
      return present(scope.cells(from, to));
    }
    if (first?.type === "word" && (next?.type !== "sign" || next.text !== "(")) {
      const name = first.text.toUpperCase();
      if (SIDES.has(name)) {
        this.at++;
        return scope.towards(name as "ABOVE");
      }
      const alone = next?.type === "sign" && (next.text === ")" || next.text === scope.style.list);
      const at = REFERENCE.test(first.text) && alone ? place(first) : null;
      // A cell the table does not have counts for nothing here.
      if (at) {
        this.at++;
        return present(scope.cells(at, at));
      }
    }
    return [this.comparison()];
  }
}

/** A cell, a whole column or a whole row, as a range names its ends. */
function place(token: Token | undefined): CellReference | null {
  if (token?.type === "number")
    return Number.isInteger(token.value) && token.value > 0
      ? { column: 0, row: token.value }
      : null;
  if (token?.type !== "word") return null;
  const cell = REFERENCE.exec(token.text);
  if (cell) return { column: columnNumber(cell[1] as string), row: Number(cell[2]) };
  return COLUMN.test(token.text) ? { column: columnNumber(token.text), row: 0 } : null;
}

/** What `expression` (without its `=`) comes to in `scope`; throws `FormulaError`. @internal */
export function evaluateFormula(expression: string, scope: FormulaScope): FormulaValue {
  const tokens = tokenize(expression, scope.style, false);
  const result = new Parser(tokens, scope).all();
  if (!Number.isFinite(result.value)) wrong("size");
  return result;
}

/**
 * The number Word reads in a cell's text: its numbers added (`9 8` is 17), sums and products in it
 * worked out, `(3)` as -3, `5%` as 0.05, words passed over; null when there is none.
 * @internal
 */
export function cellValue(text: string, style: NumberStyle): FormulaValue | null {
  if (!/\d/.test(text)) return null;
  try {
    const tokens = tokenize(text, style, true);
    const found = new Parser(tokens, null).all();
    return Number.isFinite(found.value) ? found : null;
  } catch (error) {
    if (error instanceof FormulaError) return null;
    throw error;
  }
}

/** What a formula makes of a cell. @internal */
export interface CellReading {
  value: FormulaValue | null;
  /** A number and nothing else. */
  alone: boolean;
}

/** Whether a cell holds a number and nothing else, which `ABOVE` and the like go on over. @internal */
export function isNumberAlone(text: string, style: NumberStyle): boolean {
  const bare = text.trim().replace(style.currency, "").trim();
  const number = readNumber(bare.replace(/^[-$£¥]\s*/, ""), style);
  if (!number) return false;
  return /^\s*%?$/.test(bare.replace(/^[-$£¥]\s*/, "").slice(number.length));
}

/** `value` in digits, without an exponent. */
function digitsOf(value: number, decimals: number): [string, string] {
  const size = Math.abs(value);
  // Past fourteen digits Word writes zeros.
  if (size >= 1e14) {
    const [digits = "", power = "0"] = size.toExponential(13).split("e");
    return [digits.replace(".", "").padEnd(Number(power) + 1, "0"), ""];
  }
  // Fourteen digits in all, as Word; two decimals at least where money is written with them.
  const places = Math.min(decimals, Math.max(13 - magnitude(size), 2), 20);
  const [whole = "0", fraction = ""] = rounded(size, places).toFixed(places).split(".");
  return [whole, fraction];
}

/** A result as Word writes it without a picture: as its operands were. @internal */
export function formatFormulaValue({ value, shown }: FormulaValue, style: NumberStyle): string {
  const decimals = shown.currency ? 2 : Math.max(shown.decimals, shown.divided ? 2 : 0);
  const [whole, fraction] = digitsOf(value, decimals);
  let cut = shown.currency ? fraction : fraction.replace(/0+$/, "");
  const zero = !/[1-9]/.test(whole + fraction);
  // A division that comes to nothing.
  if (zero && shown.divided && !shown.currency) cut = "0";
  const grouped =
    shown.grouped || shown.currency ? whole.replace(/\B(?=(\d{3})+$)/g, style.group) : whole;
  const number = cut ? `${grouped}${style.decimal}${cut}` : grouped;
  const sign = shown.currency
    ? style.before
      ? `${style.currency}${number}`
      : `${number} ${style.currency}`
    : number;
  if (value >= 0 || zero) return sign;
  return shown.brackets || shown.currency ? `(${sign})` : `-${sign}`;
}

/** A `\#` picture in a language's separators, as `formatNumericPicture` takes one. @internal */
export function plainPicture(picture: string, { decimal, group }: NumberStyle): string {
  const grouped =
    group === "\u00a0" ? picture.replace(/(?<=[#0x])[ \u00a0\u202f](?=[#0x])/g, "\0") : picture;
  return [...grouped]
    .map((c) => (c === decimal ? "." : c === group || c === "\0" ? "," : c === "." ? "," : c))
    .join("");
}

/** What `formatNumericPicture` made of it, in the language's separators. @internal */
export const inStyle = (text: string, { decimal, group }: NumberStyle): string =>
  [...text].map((c) => (c === "." ? decimal : c === "," ? group : c)).join("");

// ---- A table as formulas read it --------------------------------------------------------------

/** A cell of a table, as a formula reads it. */
interface ReadCell {
  pos: number;
  node: Node;
  column: number;
  span: number;
  covered: boolean;
}

/** The rows of `table` (at `start`), each cell with its place in the grid. @internal */
export function readTable(table: Node, start: number): ReadCell[][] {
  const rows: ReadCell[][] = [];
  let rowPos = start + 1;
  table.forEach((row) => {
    let column = (row.attrs.gridBefore as number | null) ?? 0;
    let pos = rowPos + 1;
    const cells: ReadCell[] = [];
    row.forEach((node) => {
      const span = (node.attrs.gridSpan as number | null) ?? 1;
      cells.push({ pos, node, column, span, covered: node.attrs.vMerge === "continue" });
      column += span;
      pos += node.nodeSize;
    });
    rows.push(cells);
    rowPos += row.nodeSize;
  });
  return rows;
}

/**
 * What a formula in the cell at `cellPos` reads of its table. `look` gives what a cell holds, and
 * stops a formula that reads too many.
 * @internal
 */
export function tableScope(
  rows: readonly (readonly ReadCell[])[],
  cellPos: number,
  look: (cell: { pos: number; node: Node }) => CellReading,
): Pick<FormulaScope, "cells" | "cell" | "towards"> {
  const read = (cell: ReadCell) => look(cell).value;
  const row = rows.findIndex((cells) => cells.some((c) => c.pos === cellPos));
  const index = rows[row]?.findIndex((c) => c.pos === cellPos) ?? -1;
  const own = rows[row]?.[index];
  return {
    cell: ({ column, row: r }) => {
      const cell = rows[r - 1]?.[column - 1];
      return cell && read(cell);
    },
    cells: (from, to) => {
      const span = (a: number, b: number, size: number) =>
        a ? [Math.min(a, b) - 1, Math.min(Math.max(a, b), size)] : [0, size];
      const [top = 0, bottom = 0] = span(from.row, to.row, rows.length);
      return rows.slice(top, bottom).flatMap((cells) => {
        const [left, right] = span(from.column, to.column, cells.length);
        return cells.slice(left, right).map(read);
      });
    },
    towards: (side) => {
      if (!own) return [];
      const line: ReadCell[] = [];
      if (side === "LEFT" || side === "RIGHT") {
        const cells = rows[row] ?? [];
        line.push(...(side === "LEFT" ? cells.slice(0, index).reverse() : cells.slice(index + 1)));
      } else {
        const column = own.column + own.span - 1;
        const beyond = side === "ABOVE" ? rows.slice(0, row).reverse() : rows.slice(row + 1);
        for (const cells of beyond) {
          const cell = cells.find((c) => c.column <= column && column < c.column + c.span);
          if (cell) line.push(cell);
        }
      }
      // From the formula out: what stands next to it whatever it is, then numbers up to the first
      // cell that is not one alone (a heading, a gap).
      const found: FormulaValue[] = [];
      let numbers = false;
      for (const cell of line) {
        const { value, alone } = look(cell);
        if (numbers && !alone) break;
        numbers ||= alone;
        found.push(value ?? { value: 0, shown: PLAIN });
        if (cell.covered) break;
      }
      return found;
    },
  };
}
