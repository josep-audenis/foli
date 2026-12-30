/**
 * Word's codes (`^p`) and wildcards in find and replace (ADR-0030, 1 and 2): what is typed becomes
 * a short program, never a regular expression, run by a backtracking matcher that counts its
 * steps. For each repeat it keeps where the rest is known to fail, so a pattern with several `*`
 * costs the length of the text and not a power of it.
 */

/**
 * What stands in a searched text for something that is not text. Noncharacters: no document has
 * them. `WALL` matches nothing.
 * @internal
 */
export const WALL = "\ufffc";
/** @internal */
export const MARK = "\ufdd0";
/** @internal */
export const SECTION = "\ufdd1";
/** @internal */
export const FOOTNOTE = "\ufdd2";
/** @internal */
export const ENDNOTE = "\ufdd3";
/** @internal */
export const GRAPHIC = "\ufdd4";
/** @internal */
export const COMMENT = "\ufdd5";
/** @internal */
export const PAGE_BREAK = "\ufdd6";
/** @internal */
export const COLUMN_BREAK = "\ufdd7";
/** @internal */
export const FIELD = "\ufdd8";
/** @internal */
export const STAND_INS = /[\ufdd0-\ufddf\ufffc]/;

/** Why a query or a replacement cannot be read. */
export type FindProblem =
  /** A `^` code that does not exist, or that cannot be used there. */
  | "code"
  /** `[`, `(` or `{` left open, `]`, `)` or `}` without one, an empty one, or a group in a group. */
  | "bracket"
  /** A range from a later character to an earlier one (`[z-a]`). */
  | "range"
  /** `@` or `{2,5}` with nothing before it to repeat, or numbers that are not 1 to 255 in order. */
  | "repeat"
  /** `\2` without a second group. */
  | "group"
  /** Nothing that could be found (`<` alone), or a `\` or a `^` at the end. */
  | "pattern";

/** What a character is read as beside the text it is. */
type Test = ((code: number) => boolean) & {
  /** Its steps, when it is more than one: the ranges of a long `[…]` are looked at one by one. */
  cost?: number;
};

type Item =
  | { kind: "char"; char: string }
  | { kind: "test"; test: Test; crosses: boolean; many?: boolean };

/** Any space but a line's end. */
const SPACE = /[^\S\r\n\u2028\u2029]/u;
const LETTER = /\p{L}/u;
const DIGIT = /\p{Nd}/u;
const PUNCTUATION = /\p{P}/u;
const char = String.fromCodePoint;
const isStandIn = (code: number) => (code >= 0xfdd0 && code <= 0xfddf) || code === 0xfffc;
const ofText =
  (pattern: RegExp): Test =>
  (code) =>
    !isStandIn(code) && pattern.test(char(code));

/** Codes for one character, in a query and in a replacement. */
const CHARACTERS: Readonly<Record<string, string>> = {
  t: "\t",
  s: "\u00a0",
  l: "\n",
  "~": "\u2011",
  "-": "\u00ad",
  "+": "\u2014",
  "=": "\u2013",
  "%": "\u00a7",
  v: "\u00b6",
  q: "\u2005",
  "^": "^",
  p: MARK,
  m: PAGE_BREAK,
  n: COLUMN_BREAK,
};
/** Codes for what a query finds and a replacement cannot write. */
const FOUND_ONLY: Readonly<Record<string, string>> = {
  f: FOOTNOTE,
  e: ENDNOTE,
  g: GRAPHIC,
  a: COMMENT,
  d: FIELD,
  b: SECTION,
};
/** The control characters Word names by number (`^13`). */
const NUMBERED: Readonly<Record<number, string>> = {
  1: GRAPHIC,
  2: FOOTNOTE,
  5: COMMENT,
  9: "\t",
  11: "\n",
  12: PAGE_BREAK,
  13: MARK,
  14: COLUMN_BREAK,
  19: FIELD,
  30: "\u2011",
  31: "\u00ad",
};
const WRITABLE = new Set([MARK, PAGE_BREAK, COLUMN_BREAK]);

/** The code after a `^` at `at - 1`: what it stands for and where it ends; null: there is none. */
function codeAt(text: string, at: number): { char: string; end: number } | null {
  const name = text[at] ?? "";
  const known = CHARACTERS[name] ?? FOUND_ONLY[name];
  if (known !== undefined) return { char: known, end: at + 1 };
  // `^0233` and `^u233`: a Unicode number; `^13`: up to three digits.
  const from = name === "u" ? at + 1 : at;
  const most = name === "u" ? 6 : name === "0" ? 5 : 3;
  let end = from;
  while (end < text.length && end - from < most && /[0-9]/.test(text[end] as string)) end++;
  if (end === from) return null;
  const number = Number(text.slice(from, end));
  const found = NUMBERED[number];
  if (found !== undefined) return { char: found, end };
  if (number < 32 || number > 0x10ffff || (number >= 0xd800 && number <= 0xdfff)) return null;
  return isStandIn(number) ? null : { char: char(number), end };
}

// ---------- a query without wildcards ----------

function readCodes(query: string): Item[] | FindProblem {
  const items: Item[] = [];
  for (let i = 0; i < query.length; ) {
    const c = char(query.codePointAt(i) as number);
    // A `^` at the end is itself, as in Word.
    if (c !== "^" || i === query.length - 1) {
      items.push({ kind: "char", char: c });
      i += c.length;
      continue;
    }
    const name = query[i + 1] as string;
    if (name === "?") items.push({ kind: "test", test: (x) => x !== 0xfffc, crosses: true });
    else if (name === "#") items.push({ kind: "test", test: ofText(DIGIT), crosses: false });
    else if (name === "$") items.push({ kind: "test", test: ofText(LETTER), crosses: false });
    else if (name === "w")
      items.push({ kind: "test", test: ofText(SPACE), crosses: false, many: true });
    else {
      const code = codeAt(query, i + 1);
      if (!code) return "code";
      items.push({ kind: "char", char: code.char });
      i = code.end;
      continue;
    }
    i += 2;
  }
  return items;
}

/** `text` as a query or a replacement with codes that means those characters. */
export const withCodes = (text: string): string =>
  text
    .replace(/\^/g, "^^")
    .replace(/\t/g, "^t")
    .replace(/\u00a0/g, "^s")
    .replace(/\u2011/g, "^~")
    .replace(/\u00ad/g, "^-")
    .replace(/\r\n|\r|\n/g, "^l");

/**
 * A query with codes as the plain text it is, when it is no more than that: then it is looked for
 * as one. Null when it needs the matcher.
 */
export function plainQuery(query: string): { text: string } | FindProblem | null {
  const items = readCodes(query);
  if (typeof items === "string") return items;
  let text = "";
  for (const item of items) {
    if (item.kind !== "char") return null;
    text += item.char;
  }
  return { text };
}

// ---------- the program ----------

const CHAR = 0;
const TEST = 1;
const MANY = 2;
const START = 3;
const END = 4;
const OPEN = 5;
const CLOSE = 6;
const BACK = 7;
const ENTER = 8;
const LOOP = 9;
const DONE = 10;

interface Step {
  op: number;
  /** A character's code unit, a group's number, or a loop's first step. */
  n: number;
  test: Test | null;
  min: number;
  max: number;
  lazy: boolean;
  /** Whether what is known to fail may be kept: the rest depends on the place alone. */
  keeps: boolean;
  /** Everything after this repeat fails from any end between these. */
  lo: number;
  hi: number;
  /** A stretch it was seen to take whole, up to what it cannot. */
  from: number;
  to: number;
}

/** @internal */
export interface Program {
  steps: Step[];
  /** How many groups a replacement can name. */
  groups: number;
  /** Whether a match can hold a paragraph's end. */
  crosses: boolean;
  /** What stands for the objects it asks for by their codes. */
  named: string;
  /** Reads the text as it is: soft hyphens count (wildcards, `^-`). */
  bare: boolean;
  /** What a match must begin with, as the text searched has it. */
  first: string | null;
  /** Checks where a match begins and ends, from the whole text around it. */
  starts: ((text: string, at: number) => boolean) | null;
  ends: ((text: string, at: number) => boolean) | null;
}

const step = (op: number, more: Partial<Step> = {}): Step => ({
  op,
  n: 0,
  test: null,
  min: 1,
  max: 1,
  lazy: false,
  keeps: true,
  lo: 1,
  hi: 0,
  from: 1,
  to: 0,
  ...more,
});

function program(steps: Step[], more: Partial<Program>): Program {
  const first = steps.find((s) => s.op !== OPEN && s.op !== START);
  return {
    steps: [...steps, step(DONE)],
    groups: 0,
    crosses: false,
    named: "",
    bare: false,
    first: first?.op === CHAR ? String.fromCharCode(first.n) : null,
    starts: null,
    ends: null,
    ...more,
  };
}

/**
 * What `compileCodes` needs of the plain search: a query's character as the text has it.
 * @internal
 */
export interface CodeOptions {
  /** How a character is written in the text searched; null: it finds only itself. */
  plain: (char: string) => string | null;
  ignorePunctuation: boolean;
  ignoreSpace: boolean;
}

/** A query with codes, but no wildcards, as a program. @internal */
export function compileCodes(
  query: string,
  codes: boolean,
  { plain, ignorePunctuation, ignoreSpace }: CodeOptions,
): Program | FindProblem {
  const items: Item[] | FindProblem = codes
    ? readCodes(query)
    : Array.from(query, (c) => ({ kind: "char" as const, char: c }));
  if (typeof items === "string") return items;
  const passed: Test | null =
    ignorePunctuation || ignoreSpace
      ? (code) =>
          !isStandIn(code) &&
          ((ignorePunctuation && PUNCTUATION.test(char(code))) ||
            (ignoreSpace && SPACE.test(char(code))))
      : null;
  const steps: Step[] = [];
  let crosses = false;
  let bare = false;
  let blank = false;
  let named = "";
  for (const item of items) {
    const wasBlank = blank;
    blank = ignoreSpace && item.kind === "char" && SPACE.test(item.char);
    if (blank && wasBlank) continue;
    if (passed && steps.length)
      steps.push(step(MANY, { test: passed, min: 0, max: Number.POSITIVE_INFINITY, lazy: true }));
    if (item.kind === "test") {
      crosses ||= item.crosses;
      steps.push(
        item.many
          ? step(MANY, { test: item.test, max: Number.POSITIVE_INFINITY })
          : step(TEST, { test: item.test }),
      );
      continue;
    }
    if (item.char === MARK || item.char === SECTION) crosses = true;
    if (item.char === "\u00ad") bare = true;
    if (STAND_INS.test(item.char)) named += item.char;
    if (blank) {
      steps.push(step(TEST, { test: ofText(SPACE) }));
      continue;
    }
    const written = plain(item.char);
    if (written === null) {
      const exact = item.char.codePointAt(0);
      steps.push(step(TEST, { test: (code) => code === exact }));
    } else
      for (let i = 0; i < written.length; i++) steps.push(step(CHAR, { n: written.charCodeAt(i) }));
  }
  return program(steps, { crosses, bare, named });
}

// ---------- wildcards ----------

const LOWER = /\p{Ll}/u;
const UPPER = /\p{Lu}/u;
let collator: Intl.Collator | undefined;

/** Whether `code` is in the range `from`-`to`: letters of one case by their base letter. */
function inRange(from: number, to: number): Test {
  const [a, b] = [char(from), char(to)];
  const lower = LOWER.test(a) && LOWER.test(b);
  if (!lower && !(UPPER.test(a) && UPPER.test(b))) return (code) => code >= from && code <= to;
  const known = new Map<number, boolean>();
  const order = (x: string, y: string) => {
    collator ??= new Intl.Collator("en", { sensitivity: "base" });
    return collator.compare(x, y);
  };
  return (code) => {
    if (code < 128) return code >= from && code <= to;
    let found = known.get(code);
    if (found === undefined) {
      const c = char(code);
      found = LETTER.test(c) && UPPER.test(c) !== lower && order(c, a) >= 0 && order(c, b) <= 0;
      known.set(code, found);
    }
    return found;
  };
}

/**
 * `[a-z]` from the character after its `[`: what it takes, the codes of objects it lists, and
 * where it ends.
 */
function classAt(
  query: string,
  at: number,
): { test: Test; named: string; end: number } | FindProblem {
  let i = at;
  const not = query[i] === "!";
  if (not) i++;
  const listed = new Set<number>();
  const ranges: Test[] = [];
  const next = (): number | FindProblem => {
    const c = query.codePointAt(i);
    if (c === undefined) return "bracket";
    if (c === 0x5c) {
      i++;
      const escaped = query.codePointAt(i);
      if (escaped === undefined) return "bracket";
      i += escaped > 0xffff ? 2 : 1;
      return escaped;
    }
    if (c === 0x5e) {
      const code = codeAt(query, i + 1);
      if (!code) return "code";
      i = code.end;
      return code.char.codePointAt(0) as number;
    }
    i += c > 0xffff ? 2 : 1;
    return c;
  };
  while (i < query.length && query[i] !== "]") {
    const from = next();
    if (typeof from === "string") return from;
    if (query[i] === "-" && query[i + 1] !== "]" && i + 1 < query.length) {
      i++;
      const to = next();
      if (typeof to === "string") return to;
      if (to < from) return "range";
      ranges.push(inRange(from, to));
    } else listed.add(from);
  }
  if (query[i] !== "]" || !(listed.size || ranges.length)) return "bracket";
  const test: Test = (code) =>
    code !== 0xfffc && (listed.has(code) || ranges.some((range) => range(code))) !== not;
  test.cost = ranges.length;
  const named = not ? "" : char(...[...listed].filter(isStandIn));
  return { test, named, end: i + 1 };
}

/** `{2}`, `{2,}`, `{2,5}` (or with `;`) from the character after its `{`. */
function timesAt(
  query: string,
  at: number,
): { min: number; max: number; end: number } | FindProblem {
  const end = query.indexOf("}", at);
  if (end < 0) return "bracket";
  const parts = query.slice(at, end).split(/[,;]/);
  const [low, high] = parts.map((part) => part.trim());
  if (parts.length > 2 || !/^\d{1,3}$/.test(low ?? "")) return "repeat";
  if (high !== undefined && !/^\d{0,3}$/.test(high)) return "repeat";
  const min = Number(low);
  const max = high === undefined ? min : high === "" ? Number.POSITIVE_INFINITY : Number(high);
  if (min < 1 || min > 255 || max < min || (max !== Number.POSITIVE_INFINITY && max > 255))
    return "repeat";
  return { min, max, end: end + 1 };
}

const ANY: Test = (code) => code !== 0xfffc;

/** A query with Word's wildcards as a program. @internal */
export function compileWildcards(query: string): Program | FindProblem {
  const steps: Step[] = [];
  let groups = 0;
  /** Where the group being read began. */
  let open = -1;
  let crosses = false;
  let named = "";
  let back = false;
  /** Where what a repeat would repeat begins; -1: nothing. */
  let last = -1;
  /** What was read last was an `@`: another one adds nothing. */
  let repeated = false;
  const single = (s: Step) => {
    last = steps.length;
    steps.push(s);
  };
  const letter = (code: number) => {
    if (code === 0xfdd0 || code === 0xfdd1) crosses = true;
    if (isStandIn(code)) named += char(code);
    single(step(TEST, { test: (x) => x === code, n: code }));
  };
  for (let i = 0; i < query.length; ) {
    const c = query.codePointAt(i) as number;
    const at = char(c);
    i += at.length;
    if (at !== "@") repeated = false;
    if (at === "?") {
      crosses = true;
      single(step(TEST, { test: ANY }));
    } else if (at === "*") {
      crosses = true;
      last = -1;
      steps.push(step(MANY, { test: null, min: 0, max: Number.POSITIVE_INFINITY, lazy: true }));
    } else if (at === "[") {
      const found = classAt(query, i);
      if (typeof found === "string") return found;
      if (found.test(0xfdd0) || found.test(0xfdd1)) crosses = true;
      named += found.named;
      single(step(TEST, { test: found.test }));
      i = found.end;
    } else if (at === "(") {
      if (open >= 0) return "bracket";
      open = steps.length;
      last = -1;
      steps.push(step(OPEN, { n: ++groups }));
    } else if (at === ")") {
      if (open < 0 || steps.length === open + 1) return "bracket";
      steps.push(step(CLOSE, { n: groups }));
      last = open;
      open = -1;
    } else if (at === "<" || at === ">") {
      last = -1;
      steps.push(step(at === "<" ? START : END));
    } else if (at === "@" || at === "{") {
      if (at === "@" && repeated) continue;
      if (last < 0) return "repeat";
      let times = { min: 1, max: Number.POSITIVE_INFINITY, end: i };
      if (at === "{") {
        const found = timesAt(query, i);
        if (typeof found === "string") return found;
        times = found;
      }
      i = times.end;
      const [first] = steps.slice(last);
      if (steps.length === last + 1 && first?.op === TEST)
        steps[last] = step(MANY, {
          test: first.test,
          min: times.min,
          max: times.max,
          lazy: at === "@",
        });
      else {
        // A group, or what one found: as many as there are, `@` too (as Word).
        const body = steps.splice(last);
        // What follows a repeat inside depends on how often the group has come.
        for (const inner of body) inner.keeps = false;
        steps.push(
          step(ENTER),
          ...body,
          step(LOOP, { min: times.min, max: times.max, n: last + 1 }),
        );
      }
      last = -1;
      repeated = at === "@";
    } else if (at === "]" || at === "}") return "bracket";
    else if (at === "\\") {
      const escaped = query.codePointAt(i);
      if (escaped === undefined) return "pattern";
      i += escaped > 0xffff ? 2 : 1;
      if (escaped >= 0x31 && escaped <= 0x39) {
        const n = escaped - 0x30;
        if (n > groups || (n === groups && open >= 0)) return "group";
        back = true;
        single(step(BACK, { n }));
      } else letter(escaped);
    } else if (at === "^" && i < query.length) {
      const code = codeAt(query, i);
      if (!code) return "code";
      letter(code.char.codePointAt(0) as number);
      i = code.end;
    } else letter(c);
  }
  if (open >= 0) return "bracket";
  if (!steps.some((s) => s.op === TEST || s.op === MANY || s.op === BACK)) return "pattern";
  // What `\1` finds depends on the way there.
  if (back) for (const s of steps) s.keeps = false;
  const first = steps.find((s) => s.op !== OPEN && s.op !== START && s.op !== ENTER);
  return program(steps, {
    groups,
    crosses,
    named,
    bare: true,
    first: first?.op === TEST && first.n ? char(first.n) : null,
  });
}

// ---------- running it ----------

/** What a search may still spend, and whether it ran out. @internal */
export interface Budget {
  steps: number;
  matches: number;
  stopped: boolean;
}

/** The work of one search: counted, so every computer stops at the same place. @internal */
export const newBudget = (): Budget => ({ steps: 20_000_000, matches: 100_000, stopped: false });
const MAX_STACK = 5_000_000;

/** A text to search. All three have the same length. @internal */
export interface Hay {
  /** As a query's characters are written in it. */
  text: string;
  /** As the document has it, with walls where nothing may be found. */
  raw: string;
  /** The same without those walls: what a word's edges are read from. */
  full: string;
}

const isWordCode = (code: number) =>
  code < 128
    ? (code >= 97 && code <= 122) || (code >= 65 && code <= 90) || (code >= 48 && code <= 57)
    : !isStandIn(code) && /[\p{L}\p{N}\p{M}]/u.test(char(code));

/** Whether the character at `at` is part of a word: a letter, a digit, an apostrophe inside one. */
function inWord(text: string, at: number): boolean {
  if (at < 0 || at >= text.length) return false;
  let code = text.codePointAt(at) as number;
  if (code >= 0xdc00 && code <= 0xdfff && at > 0) code = text.codePointAt(at - 1) as number;
  if (code !== 0x27 && code !== 0x2019) return isWordCode(code);
  return (
    at > 0 &&
    at + 1 < text.length &&
    isWordCode(text.charCodeAt(at - 1)) &&
    isWordCode(text.charCodeAt(at + 1))
  );
}

const width = (code: number) => (code > 0xffff ? 2 : 1);

// What the stack holds, five numbers each.
const LAZIER = 0;
const SHORTER = 1;
const CAPTURE = 2;
const COUNT = 3;
const GOTO = 4;

/** Where a match from `start` ends, or -1; its groups in `caps`. */
function matchAt(
  { steps, ends }: Program,
  { text, raw, full }: Hay,
  start: number,
  caps: number[],
  budget: Budget,
): number {
  const stack: number[] = [];
  let pc = 0;
  let pos = start;
  let count = 0;
  let since = -1;
  let left = budget.steps;
  const takes = (test: Test | null, at: number): number => {
    left -= test?.cost || 1;
    if (at >= raw.length) return 0;
    const code = raw.codePointAt(at) as number;
    return (test ? test(code) : code !== 0xfffc) ? width(code) : 0;
  };
  /** The place one character before `at`. */
  const before = (at: number, least: number) => {
    const low = raw.charCodeAt(at - 1);
    return at - (low >= 0xdc00 && low <= 0xdfff && at - 2 >= least ? 2 : 1);
  };
  const fails = (s: Step, from: number, to: number) => {
    if (!s.keeps || s.max !== Number.POSITIVE_INFINITY) return;
    s.lo = s.hi === to ? Math.min(s.lo, from) : from;
    s.hi = to;
  };
  for (;;) {
    if (--left <= 0 || stack.length > MAX_STACK) {
      budget.steps = 0;
      budget.stopped = true;
      return -1;
    }
    const s = steps[pc] as Step;
    let ok = true;
    switch (s.op) {
      case CHAR:
        ok = text.charCodeAt(pos) === s.n;
        pos++;
        pc++;
        break;
      case TEST: {
        const wide = takes(s.test, pos);
        ok = wide > 0;
        pos += wide;
        pc++;
        break;
      }
      case MANY: {
        let end = pos;
        let times = 0;
        while (times < s.min) {
          const wide = takes(s.test, end);
          if (!wide) break;
          end += wide;
          times++;
        }
        ok = times === s.min && !(end >= s.lo && end <= s.hi);
        if (!ok) break;
        const least = end;
        if (!s.lazy) {
          const open = s.max === Number.POSITIVE_INFINITY;
          while (times < s.max && left > 0) {
            if (open && end >= s.from && end <= s.to) {
              end = s.to;
              break;
            }
            const wide = takes(s.test, end);
            if (!wide) break;
            end += wide;
            times++;
          }
          if (open) {
            s.from = least;
            s.to = end;
          }
          const longest = end;
          // The longer ends are known to fail.
          if (end === s.hi && s.lo > least) end = before(s.lo, least);
          stack.push(SHORTER, pc, end, least, longest);
        } else stack.push(LAZIER, pc, end, times, least);
        pos = end;
        pc++;
        break;
      }
      case START:
        ok = inWord(full, pos) && !inWord(full, pos - 1);
        pc++;
        break;
      case END:
        ok = inWord(full, pos - 1) && !inWord(full, pos);
        pc++;
        break;
      case OPEN:
      case CLOSE: {
        const slot = s.n * 2 + (s.op === CLOSE ? 1 : 0);
        stack.push(CAPTURE, slot, caps[slot] ?? -1, 0, 0);
        caps[slot] = pos;
        pc++;
        break;
      }
      case BACK: {
        const found = raw.slice(caps[s.n * 2], caps[s.n * 2 + 1]);
        left -= found.length;
        ok = raw.startsWith(found, pos);
        pos += found.length;
        pc++;
        break;
      }
      case ENTER:
        stack.push(COUNT, count, since, 0, 0);
        count = 0;
        since = pos;
        pc++;
        break;
      case LOOP: {
        const times = count + 1;
        // A turn that took nothing would come round for ever.
        if (times >= s.max || (times >= s.min && pos === since)) {
          pc++;
          break;
        }
        stack.push(COUNT, count, since, 0, 0);
        if (times >= s.min) stack.push(GOTO, pc + 1, pos, 0, 0);
        count = times;
        since = pos;
        pc = s.n;
        break;
      }
      default:
        if (pos > start && (!ends || ends(full, pos))) {
          budget.steps = left;
          return pos;
        }
        ok = false;
    }
    // Back to the last choice.
    while (!ok) {
      if (!stack.length) {
        budget.steps = left;
        return -1;
      }
      const d = stack.pop() as number;
      const c = stack.pop() as number;
      const b = stack.pop() as number;
      const a = stack.pop() as number;
      switch (stack.pop()) {
        case LAZIER: {
          const many = steps[a] as Step;
          const wide = c < many.max ? takes(many.test, b) : 0;
          const end = b + wide;
          if (!wide || (end >= many.lo && end <= many.hi)) {
            fails(many, d, wide ? many.hi : b);
            break;
          }
          stack.push(LAZIER, a, end, c + 1, d);
          pos = end;
          pc = a + 1;
          ok = true;
          break;
        }
        case SHORTER: {
          if (b <= c) {
            fails(steps[a] as Step, c, d);
            break;
          }
          const end = before(b, c);
          stack.push(SHORTER, a, end, c, d);
          pos = end;
          pc = a + 1;
          ok = true;
          break;
        }
        case CAPTURE:
          caps[a] = b;
          break;
        case COUNT:
          count = a;
          since = b;
          break;
        default:
          pc = a;
          pos = b;
          ok = true;
      }
    }
  }
}

/**
 * Every match of `code` in `hay`, none overlapping: `hit` gets each one's ends and its groups'
 * (`[from, to]` in order). Stops when `budget` is spent.
 * @internal
 */
export function run(
  code: Program,
  hay: Hay,
  budget: Budget,
  hit: (from: number, to: number, groups: [number, number][]) => void,
): void {
  // What is known to fail is another text's.
  for (const s of code.steps) {
    s.lo = s.from = 1;
    s.hi = s.to = 0;
  }
  const { text, full } = hay;
  for (let at = 0; at < text.length; ) {
    if (code.first !== null) {
      at = text.indexOf(code.first, at);
      if (at < 0) return;
    }
    if (budget.stopped) return;
    let end = -1;
    const caps: number[] = [];
    if (!code.starts || code.starts(full, at)) end = matchAt(code, hay, at, caps, budget);
    else budget.steps--;
    if (budget.stopped) return;
    if (end < 0) {
      const unit = text.charCodeAt(at);
      at += unit >= 0xd800 && unit <= 0xdbff ? 2 : 1;
      continue;
    }
    if (budget.matches-- <= 0) {
      budget.stopped = true;
      return;
    }
    const groups: [number, number][] = [];
    for (let n = 1; n <= code.groups; n++) groups.push([caps[n * 2] ?? at, caps[n * 2 + 1] ?? at]);
    hit(at, end, groups);
    at = end;
  }
}

// ---------- the replacement ----------

/**
 * A part of a replacement: text, a paragraph's end, a break, or (`0`: the whole match) a group.
 * @internal
 */
export type Part =
  | { kind: "text"; text: string }
  | { kind: "mark" }
  | { kind: "break"; node: "pageBreak" | "columnBreak" }
  | { kind: "kept"; group: number };

/** What a replacement says. `groups`: how many the query has, null without wildcards. @internal */
export function readReplacement(
  text: string,
  codes: boolean,
  groups: number | null,
): Part[] | FindProblem {
  const out: Part[] = [];
  const add = (value: string) => {
    const last = out[out.length - 1];
    if (last?.kind === "text") last.text += value;
    else out.push({ kind: "text", text: value });
  };
  for (let i = 0; i < text.length; i++) {
    const c = text[i] as string;
    if (groups !== null && c === "\\") {
      const next = text[++i];
      if (next === undefined) return "pattern";
      if (!/[0-9]/.test(next)) add(next);
      else if (Number(next) > groups || next === "0") return "group";
      else out.push({ kind: "kept", group: Number(next) });
      continue;
    }
    if (!codes || c !== "^") {
      add(c);
      continue;
    }
    if (i === text.length - 1) return "pattern";
    if (text[i + 1] === "&") {
      out.push({ kind: "kept", group: 0 });
      i++;
      continue;
    }
    const code = codeAt(text, i + 1);
    if (!code || (STAND_INS.test(code.char) && !WRITABLE.has(code.char))) return "code";
    if (code.char === MARK) out.push({ kind: "mark" });
    else if (code.char === PAGE_BREAK) out.push({ kind: "break", node: "pageBreak" });
    else if (code.char === COLUMN_BREAK) out.push({ kind: "break", node: "columnBreak" });
    else add(code.char);
    i = code.end - 1;
  }
  return out;
}
