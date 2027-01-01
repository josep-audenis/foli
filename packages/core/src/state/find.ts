/**
 * Find and replace over the body and every story (ADR-0007, 11.11), and in comments (19.2), with the rules Word 16 was seen
 * to follow through its object model: a match runs across runs, marks and whatever draws nothing
 * (field markers, bookmarks, comment anchors) but not across a note reference or a picture; a
 * straight quote finds curly ones and a space a no-break space, not the other way round; "whole
 * words" takes letters and digits as word characters (`_` and `'` end a word) and is ignored when
 * the query has a space; the replacement takes the formatting of the match's first character and,
 * unless the case must match, follows its capitals.
 *
 * Codes (`^p`), wildcards, formatting and places are Phase 54's (ADR-0030): `findcodes.ts` runs what
 * is typed with counted steps, never as a regular expression; `findformat.ts` compares formatting.
 */
import { Fragment, type Mark, type Node, Slice } from "../model/index.js";
import { Transform } from "../transform/index.js";
import type { CommentJSON, ControlJSON } from "../v3/document.js";
import type { CellFormat } from "../v3/resolve.js";
import { making } from "./change.js";
import { controlAt, controlsIn, readOnlyAt } from "./controls.js";
import { createEditor, type Editor, type EditorDocument } from "./editor.js";
import { fieldAround, fieldCodesShown, fieldsIn, isUnseen } from "./fields.js";
import { inlineText, storyIdOf, withoutReview } from "./fieldupdate.js";
import {
  type Budget,
  COLUMN_BREAK,
  COMMENT,
  compileCodes,
  compileWildcards,
  ENDNOTE,
  FIELD,
  type FindProblem,
  FOOTNOTE,
  GRAPHIC,
  MARK,
  newBudget,
  PAGE_BREAK,
  type Part,
  type Program,
  plainQuery,
  readReplacement,
  run,
  SECTION,
  STAND_INS,
  WALL,
} from "./findcodes.js";
import {
  cellAround,
  type FindFormat,
  type FormatTest,
  formatTest,
  giveFormat,
  isFormat,
  ofParagraphs,
} from "./findformat.js";
import { closeHistory } from "./history.js";
import { keepLastMark } from "./mark.js";
import { TextSelection } from "./selection.js";
import type { EditorState, Transaction } from "./state.js";
import { editTrees } from "./stories.js";
import { styleFor } from "./styles.js";
import {
  deletionHidden,
  inLine,
  type ReviewLook,
  reviewLook,
  shownAs,
  trackTransaction,
  untracked,
} from "./track.js";
import {
  type Story,
  setComments,
  splitAttrs,
  storyBody,
  type WordContext,
  withEnvelope,
  wordContext,
} from "./word.js";

/** Where find looks: the text, headers and footers, footnotes and endnotes, text boxes and shapes. */
export type FindPlace = "body" | "headers" | "notes" | "textBoxes";

export interface FindOptions {
  /** Capitals count. Default false; wildcards always count them. */
  matchCase?: boolean | undefined;
  /** Only whole words (ignored when the query has a space, as in Word). Default false. */
  wholeWord?: boolean | undefined;
  /** Only where a word begins, or ends, with what is found. */
  matchPrefix?: boolean | undefined;
  matchSuffix?: boolean | undefined;
  /** Finds the text with punctuation, or spaces, between its characters. Not with wildcards. */
  ignorePunctuation?: boolean | undefined;
  ignoreSpace?: boolean | undefined;
  /**
   * Word's codes are read in the query and the replacement: `^p` a paragraph's end, `^t` a tab,
   * `^&` what was found… (docs/api.md). Default false: a `^` is a `^`.
   */
  codes?: boolean | undefined;
  /** The query is a pattern of Word's wildcards (`<(*)@>`); codes are read too. */
  wildcards?: boolean | undefined;
  /** Only text that looks so. With an empty query: each stretch of a paragraph that does. */
  format?: FindFormat | undefined;
  /** Only these places. Default: all. */
  in?: readonly FindPlace[] | undefined;
  /** Only in these ranges of one story (null: the body), as the selection's. */
  within?: FindRange | undefined;
}

/** A part of the document to look in. */
export interface FindRange {
  story: string | null;
  ranges: readonly (readonly [from: number, to: number])[];
}

export interface ReplaceOptions extends FindOptions {
  /**
   * Formatting for what replaces the text. With an empty replacement the text found stays and
   * takes it.
   */
  give?: FindFormat | undefined;
}

/** A place the query was found. Positions are those of its tree. */
export interface FindMatch {
  /** The story it is in; null: the body. */
  story: string | null;
  from: number;
  /** `from` too for the last paragraph's end, which has nothing after it. */
  to: number;
  /** The text found, as the document has it (a paragraph's end a line feed, an object U+FFFC). */
  text: string;
}

export interface FindResult {
  matches: FindMatch[];
  /** The search took too much work and stopped: there may be more matches than these. */
  stopped: boolean;
  /** Why the query cannot be read; null when it can. */
  problem: FindProblem | null;
}

/** Why a match was left as it is. */
export type ReplaceRefusal =
  /** In a content control that is locked or filled from bound data, or in a custom node. */
  | "locked"
  /** A control's kind does not take it, or the match runs over a control's edge. */
  | "control"
  /** The match runs over the edge of a field's result. */
  | "field"
  /** In a field's code, which shows only while codes are shown. */
  | "field-code"
  /** In text already deleted as a tracked change. */
  | "deleted"
  /** A picture, a note or another object in it would be lost. */
  | "object"
  /** A paragraph's end that has to stay: the last one, one before a table, a section's. */
  | "mark"
  /** The document no longer has this text there. */
  | "stale"
  /** It could not be made or recorded as a tracked change. */
  | "refused";

export interface ReplaceReport {
  replaced: number;
  refused: { match: FindMatch; reason: ReplaceRefusal }[];
  /** Finding every match took too much work: nothing was replaced. */
  stopped?: boolean | undefined;
  /** Why the query or the replacement cannot be read: nothing was replaced. */
  problem?: FindProblem | undefined;
}

// ---------- matching text ----------

/** What a plain character in a query also finds. */
const LOOSE: Readonly<Record<string, string>> = {
  "‘": "'",
  "’": "'",
  "“": '"',
  "”": '"',
  " ": " ",
  // The non-breaking hyphen.
  "\u2011": "-",
};
const LOOSE_CHARS = /[‘’“” \u2011]/g;
/** What find looks through, as Word does: the soft hyphen and the zero-width space. */
const UNSEEN = /[\u00ad\u200b]/;

/**
 * `text` without the characters find looks through; `map` (when any went) gives each kept
 * character's offset in `text`, and `text.length` after the last.
 */
function seen(text: string): { text: string; map: number[] | null } {
  if (!UNSEEN.test(text)) return { text, map: null };
  let out = "";
  const map: number[] = [];
  for (let i = 0; i < text.length; i++) {
    const c = text[i] as string;
    if (UNSEEN.test(c)) continue;
    out += c;
    map.push(i);
  }
  map.push(text.length);
  return { text: out, map };
}

/** A found `[from, to)` of `seen`'s text as offsets in the text it came from. */
const unseen = (map: number[] | null, from: number, to: number): [number, number] =>
  map ? [map[from] as number, (map[to - 1] as number) + 1] : [from, to];
const loosen = (text: string) => text.replace(LOOSE_CHARS, (c) => LOOSE[c] as string);
/** Letters, digits and what combines with them. */
const WORD_CHAR = /^[\p{L}\p{N}\p{M}]/u;

/** Lower case, unit for unit, so offsets stay the text's. */
function fold(text: string): string {
  let out = text.toLowerCase();
  if (out.length !== text.length) {
    // By code point, so a capital outside the BMP still folds; one that grows stays as it is.
    out = "";
    for (const char of text) {
      const lower = char.toLowerCase();
      out += lower.length === char.length ? lower : char;
    }
  }
  return out.replace(/ς/g, "σ"); // a final sigma is a sigma
}

interface Needle {
  query: string;
  text: string;
  matchCase: boolean;
  /** Offsets of the characters that find only themselves. */
  exact: number[];
  edges: Edges;
}

/** Whether a match must begin, or end, where a word does. */
interface Edges {
  starts: boolean;
  ends: boolean;
}

/** As in Word, "whole words" does not count for a query with a space. */
const edgesOf = (query: string, options: FindOptions): Edges => {
  const whole = !!options.wholeWord && !/\s/.test(query);
  return { starts: whole || !!options.matchPrefix, ends: whole || !!options.matchSuffix };
};

/** `query` as a text to look for. `bare`: soft hyphens in it count (`^-`). */
function needleFor(given: string, options: FindOptions, bare = false): Needle | null {
  const query = bare ? given : seen(given).text;
  if (!query) return null;
  const { matchCase = false } = options;
  const plain = loosen(query);
  const exact: number[] = [];
  for (let i = 0; i < query.length; i++) if (query[i] !== plain[i]) exact.push(i);
  const text = matchCase ? plain : fold(plain);
  return { query, text, matchCase, exact, edges: edgesOf(query, options) };
}

const charAfter = (text: string, at: number) =>
  String.fromCodePoint(text.codePointAt(at) as number);
function charBefore(text: string, at: number): string {
  const unit = text.charCodeAt(at - 1);
  return unit >= 0xdc00 && unit <= 0xdfff && at > 1 ? text.slice(at - 2, at) : (text[at - 1] ?? "");
}

/** Whether a word goes on from before `at` to after it. */
const inWord = (text: string, at: number) =>
  at > 0 &&
  at < text.length &&
  WORD_CHAR.test(charBefore(text, at)) &&
  WORD_CHAR.test(charAfter(text, at));

/** `full`: `raw` without the walls a search puts in it, where words are read. */
function eachHit(
  raw: string,
  full: string,
  haystack: string,
  needle: Needle,
  hit: (from: number, to: number) => void,
): void {
  const { text, query, exact, edges } = needle;
  let at = haystack.indexOf(text);
  while (at >= 0) {
    const end = at + text.length;
    if (
      exact.every((i) => raw[at + i] === query[i]) &&
      !(edges.starts && inWord(full, at)) &&
      !(edges.ends && inWord(full, end))
    ) {
      hit(at, end);
      at = haystack.indexOf(text, end);
    } else at = haystack.indexOf(text, at + 1);
  }
}

/**
 * Where `query` is in a plain text, by Word's rules: `[from, to]` pairs, none overlapping. Of the
 * options, those about capitals and words; a query is the text it is.
 */
export function findInText(
  text: string,
  query: string,
  options: FindOptions = {},
): [number, number][] {
  const needle = needleFor(query, options);
  if (!needle || STAND_INS.test(needle.query)) return [];
  const out: [number, number][] = [];
  const shown = seen(text);
  const plain = loosen(shown.text);
  const haystack = needle.matchCase ? plain : fold(plain);
  eachHit(shown.text, shown.text, haystack, needle, (from, to) => {
    out.push(unseen(shown.map, from, to));
  });
  return out;
}

// ---------- what is looked for ----------

/** A query and its options, read: a text, a program, or (neither) all that looks as asked. */
interface Seeker {
  needle: Needle | null;
  code: Program | null;
  /** Soft hyphens are characters. */
  bare: boolean;
  /** The text is searched as it is: capitals, curly quotes and no-break spaces are themselves. */
  strict: boolean;
  matchCase: boolean;
  /** Matches can run over paragraphs' ends. */
  crosses: boolean;
  /** What stands for the objects it asks for by their codes: `^a`, `^m`… */
  named: string;
  format: FindFormat | null;
  budget: Budget;
}

/** Null: nothing to look for. */
function seekerFor(query: string, options: FindOptions): Seeker | FindProblem | null {
  const { matchCase = false, wildcards = false } = options;
  const codes = wildcards || !!options.codes;
  const format = isFormat(options.format) ? options.format : null;
  const seeker: Seeker = {
    needle: null,
    code: null,
    bare: false,
    strict: wildcards,
    matchCase,
    crosses: false,
    named: "",
    format,
    budget: newBudget(),
  };
  if (!query) return format && seeker;
  // What stands for an object is no text to look for: its code is.
  if (STAND_INS.test(query)) return null;
  if (wildcards) {
    const code = compileWildcards(query);
    if (typeof code === "string") return code;
    return { ...seeker, code, bare: true, crosses: code.crosses, named: code.named };
  }
  const passes = !!options.ignorePunctuation || !!options.ignoreSpace;
  if (!passes) {
    const plain = codes ? plainQuery(query) : { text: query };
    if (typeof plain === "string") return plain;
    if (plain) {
      const { text } = plain;
      const bare = codes && text.includes("\u00ad");
      const needle = needleFor(text, options, bare);
      return (
        needle && {
          ...seeker,
          needle,
          bare,
          crosses: text.includes(MARK) || text.includes(SECTION),
          named: text,
        }
      );
    }
  }
  const code = compileCodes(codes ? query : seen(query).text, codes, {
    plain: (char) => {
      const plain = loosen(char);
      return plain === char ? (matchCase ? char : fold(char)) : null;
    },
    ignorePunctuation: !!options.ignorePunctuation,
    ignoreSpace: !!options.ignoreSpace,
  });
  if (typeof code === "string") return code;
  const { starts, ends } = edgesOf(query, options);
  if (starts) code.starts = (text, at) => !inWord(text, at);
  if (ends) code.ends = (text, at) => !inWord(text, at);
  const { bare, crosses, named } = code;
  return { ...seeker, code, bare, crosses, named };
}

// ---------- what can be searched ----------

/** What a stretch of a line stands for. */
type Kind =
  | "text"
  /** A field code or a custom node: one node, however long its text. */
  | "code"
  /** A picture, a note reference, a break: one character. */
  | "object"
  /** A paragraph's end. */
  | "mark";

/** A stretch of a line's text and where it is in the tree. */
interface Piece {
  at: number;
  length: number;
  pos: number;
  kind: Kind;
  marks: readonly Mark[];
  line: Line;
  /** Of a mark: the position after it; its own when it has to stay (no paragraph follows). */
  to: number;
  /** Of a mark: it has to stay. */
  fixed: "end" | "section" | null;
}

/** A text find looks in: a paragraph, or those that follow one another. */
interface Strip {
  text: string;
  pieces: Piece[];
  /** Its first position in the tree and its last. */
  from: number;
  to: number;
  plain?: string;
  folded?: string;
  /** Its text without what find looks through (`seen`). */
  shown?: { text: string; map: number[] | null };
}

/** A paragraph as find sees it. */
interface Line extends Strip {
  node: Node;
  parent: Node;
}

/** What shows, which decides what can be found. */
interface Scope {
  codes: boolean;
  /** How the changes show: deleted text out of the line is not found. */
  look: ReviewLook;
  controls: Readonly<Record<string, ControlJSON>> | undefined;
  stories: ReadonlyMap<string, Story> | undefined;
}

interface Hidden {
  from: number;
  to: number;
  /** It shows as something else: a match cannot run across it. */
  barrier: boolean;
}

const PAGE_FIELDS = new Set(["PAGE", "NUMPAGES", "SECTIONPAGES"]);
const hasMark = (node: Node, name: string) =>
  node.marks.some((m) => m.type.name === name && m.attrs.value !== false);

/** What of `tree` is not on the page, in order, overlaps joined. */
function hiddenRanges(tree: Node, scope: Scope, story: boolean): Hidden[] {
  const ranges: Hidden[] = [];
  for (const field of fieldsIn(tree)) {
    if (scope.codes) {
      if (field.separator !== null)
        ranges.push({ from: field.separator + 1, to: field.resultTo, barrier: false });
      continue;
    }
    ranges.push({ from: field.from, to: field.codeEnd, barrier: false });
    // The view draws these page by page: what the tree stores is not what shows.
    if (story && PAGE_FIELDS.has(field.name))
      ranges.push({ from: field.resultFrom, to: field.resultTo, barrier: true });
  }
  const { controls } = scope;
  if (controls)
    for (const range of controlsIn(tree))
      if (Object.hasOwn(controls, range.id) && controls[range.id]?.placeholder?.showing)
        ranges.push({ from: range.contentFrom, to: range.contentTo, barrier: true });
  ranges.sort((a, b) => a.from - b.from);
  const out: Hidden[] = [];
  for (const range of ranges) {
    const last = out[out.length - 1];
    if (last && range.from <= last.to) {
      last.to = Math.max(last.to, range.to);
      last.barrier ||= range.barrier;
    } else out.push({ ...range });
  }
  return out;
}

interface Known {
  key: string;
  controls: Scope["controls"];
  lines: Line[];
  flows: Strip[] | null;
}
/** By tree, without and with the characters `^a` and `^d` find. */
const known = [new WeakMap<Node, Known>(), new WeakMap<Node, Known>()] as const;

const MATH = /^<(?:[\w.-]+:)?oMath(?:Para)?[\s>]/;
const ENTITIES: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

/**
 * An OMML equation's characters: its runs' text (`m:t`), structure left out, without Word's
 * alignment marks (`&` in an equation array) and, with `hideDeleted`, without text a tracked
 * change deleted (`w:del`, `w:moveFrom`). For `@folijs/core/internal`.
 */
export function equationText(xml: string, hideDeleted = false): string {
  let source = xml;
  if (hideDeleted)
    // Not a self-closing one (`m:ctrlPr`'s deletion mark): it holds no text.
    source = source.replace(
      /<((?:[\w.-]+:)?(?:del|moveFrom))(?:\s[^>]*?)?(?<!\/)>[\s\S]*?<\/\1>/g,
      "",
    );
  // In an equation array, `&` (written `&amp;`) marks where the lines align.
  source = source.replace(/<(?:[\w.-]+:)?eqArr[\s>][\s\S]*?<\/(?:[\w.-]+:)?eqArr>/g, (array) =>
    array.replace(/&amp;/g, ""),
  );
  let out = "";
  for (const m of source.matchAll(/<(?:[\w.-]+:)?t(?:\s[^>]*)?>([^<]*)<\/(?:[\w.-]+:)?t>/g))
    out += String(m[1]).replace(
      /&(lt|gt|amp|quot|apos|#[0-9]+|#x[0-9a-fA-F]+);/g,
      (_, e: string) => {
        if (e[0] !== "#") return ENTITIES[e] ?? "";
        const code =
          e[1] === "x" ? Number.parseInt(e.slice(2), 16) : Number.parseInt(e.slice(1), 10);
        return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
      },
    );
  return out;
}

/** What draws an object, by its node, as the character that stands for it. */
const OBJECTS: Readonly<Record<string, string>> = {
  picture: GRAPHIC,
  shape: GRAPHIC,
  textBox: GRAPHIC,
  graphic: GRAPHIC,
  pageBreak: PAGE_BREAK,
  columnBreak: COLUMN_BREAK,
};

const BREAKS: Readonly<Record<string, string>> = {
  [PAGE_BREAK]: "pageBreak",
  [COLUMN_BREAK]: "columnBreak",
};

/** The lines of `tree`, kept while the tree and what shows stay the same (typing in the panel). */
function linesOf(tree: Node, scope: Scope, story: boolean, anchors = false): Known {
  const look = story ? inLine(scope.look) : scope.look;
  const key = `${scope.codes}|${look.view}|${JSON.stringify(look.markup)}`;
  const gone = (author: unknown) => deletionHidden(look, author);
  const kept = known[anchors ? 1 : 0];
  const cached = kept.get(tree);
  if (cached?.key === key && cached.controls === scope.controls) return cached;
  const hidden = hiddenRanges(tree, scope, story);
  const lines: Line[] = [];
  let h = 0;
  tree.descendants((node, pos, parent) => {
    if (!node.isTextblock) return true;
    const pieces: Piece[] = [];
    const line: Line = {
      text: "",
      pieces,
      from: pos + 1,
      to: pos + 1 + node.content.size,
      node,
      parent: parent ?? tree,
    };
    let text = "";
    let walled = -1;
    const add = (value: string, at: number, marks: readonly Mark[], kind: Kind = "text") => {
      const { length } = value;
      pieces.push({ at: text.length, length, pos: at, kind, marks, line, to: at + 1, fixed: null });
      text += value;
    };
    node.forEach((child, offset) => {
      const at = pos + 1 + offset;
      while (h < hidden.length && (hidden[h] as Hidden).to <= at) h++;
      const range = hidden[h];
      const name = child.type.name;
      if (anchors && name === "fieldStart" && scope.codes) add(FIELD, at, child.marks, "object");
      if (range && range.from <= at) {
        if (range.barrier && walled !== h) {
          walled = h;
          text += WALL;
        }
        return;
      }
      if (hasMark(child, "hidden")) return;
      const deletion = child.marks.find((m) => m.type.name === "deletion");
      if (deletion && gone(deletion.attrs.author)) return;
      const { marks } = child;
      if (child.isText) add(child.text as string, at, marks);
      else if (name === "tab") add("\t", at, marks);
      else if (name === "hardBreak") add("\n", at, marks);
      else if (name === "fieldCode" && scope.codes)
        add(String(child.attrs.text ?? ""), at, marks, "code");
      // A custom or foreign node (ADR-0008): found by its text, one position, never replaced.
      else if (child.type.spec.text) add(child.type.spec.text(child.attrs), at, marks, "code");
      // Word's equation kept as its OMML (35.4): found by its characters, never replaced.
      else if (
        name === "equation" ||
        (name === "opaqueInline" && MATH.test(String(child.attrs.xml ?? "")))
      ) {
        const value = equationText(String(child.attrs.xml), shownAs(look, null) !== "markup");
        // An empty one still parts the words around it, as any other object.
        if (value) add(value, at, marks, "code");
        else text += WALL;
      } else if (name === "noteReference") {
        const end = scope.stories?.get(String(child.attrs.story))?.kind === "endnote";
        add(end ? ENDNOTE : FOOTNOTE, at, marks, "object");
      } else if (OBJECTS[name]) add(OBJECTS[name], at, marks, "object");
      else if (anchors && name === "commentReference") add(COMMENT, at, marks, "object");
      else if (!isUnseen(child)) text += WALL;
    });
    line.text = text;
    lines.push(line);
    return false;
  });
  const found = { key, controls: scope.controls, lines, flows: null };
  kept.set(tree, found);
  return found;
}

/** The paragraphs of `known` that follow one another, joined, with their ends between them. */
function flowsOf(known: Known, scope: Scope, story: boolean): Strip[] {
  if (known.flows) return known.flows;
  const flows: Strip[] = [];
  const { lines } = known;
  let texts: string[] = [];
  let length = 0;
  let flow: Strip | null = null;
  lines.forEach((line, i) => {
    if (!flow) {
      flow = { text: "", pieces: [], from: line.from, to: line.to };
      texts = [];
      length = 0;
    }
    for (const piece of line.pieces) flow.pieces.push({ ...piece, at: piece.at + length });
    texts.push(line.text);
    length += line.text.length;
    flow.to = line.to;
    const next = lines[i + 1];
    const follows = next?.parent === line.parent && next.from === line.to + 2;
    const { attrs } = line.node;
    const revision = attrs.revision as { deletion?: { author?: unknown } } | null | undefined;
    const gone =
      !!revision?.deletion &&
      deletionHidden(story ? inLine(scope.look) : scope.look, revision.deletion.author);
    // A cell's end is not a paragraph's, as in Word; a deleted end shows only in the markup.
    const none = !follows && line.parent.type.name === "tableCell" && endsParent(line);
    if (!none && !(gone && follows)) {
      flow.pieces.push({
        at: length,
        length: 1,
        pos: line.to,
        kind: "mark",
        marks: [],
        line,
        to: follows ? line.to + 2 : line.to,
        fixed: attrs.section ? "section" : follows ? null : "end",
      });
      texts.push(attrs.section ? SECTION : MARK);
      length++;
    }
    if (follows) return;
    flow.text = texts.join("");
    flows.push(flow);
    flow = null;
  });
  known.flows = flows;
  return flows;
}

const endsParent = (line: Line) => line.parent.lastChild === line.node;

/** A stretch of a match, by its offsets in the text searched and its positions. */
interface HitPart {
  at: number;
  upto: number;
  from: number;
  to: number;
  kind: Kind;
  marks: readonly Mark[];
  line: Line;
  fixed: Piece["fixed"];
}

/** A found place with the stretches of the tree it covers. */
interface Hit {
  match: FindMatch;
  parts: HitPart[];
  /** Its ends, and its groups', in the text searched. */
  at: number;
  upto: number;
  groups: [number, number][];
  /** The breaks its query asks for by their codes, which may then go: the nodes' names. */
  breaks: readonly string[];
}

/** `part` between two offsets; null: none of it. */
function clip(part: HitPart, from: number, to: number): HitPart | null {
  const at = Math.max(part.at, from);
  const upto = Math.min(part.upto, to);
  if (at >= upto) return null;
  if (part.kind !== "text") return part;
  return { ...part, at, upto, from: part.from + at - part.at, to: part.from + upto - part.at };
}

/** The pieces of `strip` between two offsets. */
function partsOf({ pieces }: Strip, from: number, to: number): HitPart[] {
  let low = 0;
  let high = pieces.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    const piece = pieces[middle] as Piece;
    if (piece.at + piece.length <= from) low = middle + 1;
    else high = middle;
  }
  const out: HitPart[] = [];
  for (let i = low; i < pieces.length; i++) {
    const { at, length, pos, kind, marks, line, fixed, to: after } = pieces[i] as Piece;
    if (at >= to) break;
    const whole = { at, upto: at + length, from: pos, to: kind === "text" ? pos + length : after };
    const part = clip({ ...whole, kind, marks, line, fixed }, from, to);
    if (part) out.push(part);
  }
  return out;
}

const objects = new RegExp(STAND_INS.source, "g");
const shownText = (text: string) =>
  STAND_INS.test(text)
    ? text.replace(objects, (c) => (c === MARK || c === SECTION ? "\n" : WALL))
    : text;

/** A tree to search: the body, a story or a comment. */
interface Target {
  id: string | null;
  tree: Node;
  /** What its paragraphs in a table take from its style, by the cell's position. */
  cells: Map<number, CellFormat>;
}

/** The format of the table cell `line` is in, if any. */
const cellOf = ({ tree, cells }: Target, context: WordContext, line: Line) =>
  line.parent.type.name === "tableCell" ? cellAround(tree, context, line.from, cells) : undefined;

type Ranges = FindRange["ranges"];

/** Whether a piece looks as asked. */
type Fits = (piece: Piece) => boolean;

function fitsOf(target: Target, context: WordContext, test: FormatTest): Fits {
  let line: Line | null = null;
  let whole = false;
  let cell: CellFormat | undefined;
  return (piece) => {
    if (piece.line !== line) {
      line = piece.line;
      cell = cellOf(target, context, line);
      whole = test.paragraph(line.node, cell);
    }
    if (!whole) return false;
    const { marks } = piece;
    const own = piece.kind === "mark" && (line.node.attrs.markFormat as never[] | null);
    return test.run(
      line.node,
      cell,
      own ? own.map((mark) => target.tree.type.schema.markFromJSON(mark)) : marks,
    );
  };
}

const SEEN_UNITS = /[^\u00ad\u200b]/g;

/**
 * The text of `strip` with walls where a match may not be; null: none anywhere, "" everywhere.
 * What find looks through stays (unless `bare`), so offsets agree.
 */
function walled(strip: Strip, fits: Fits | null, ranges: Ranges | null, bare: boolean) {
  const { text, pieces } = strip;
  const wall = (part: string) => (bare ? WALL.repeat(part.length) : part.replace(SEEN_UNITS, WALL));
  const out: string[] = [];
  let at = 0;
  let some = false;
  let all = true;
  for (const piece of pieces) {
    if (piece.at > at) out.push(text.slice(at, piece.at));
    at = piece.at + piece.length;
    const own = text.slice(piece.at, at);
    if (fits && !fits(piece)) {
      all = false;
      out.push(wall(own));
      continue;
    }
    if (!ranges) {
      some = true;
      out.push(own);
      continue;
    }
    const size = piece.kind === "text" ? piece.length : piece.to - piece.pos;
    let from = 0;
    for (const [start, end] of ranges) {
      let a = Math.max(from, Math.min(size, start - piece.pos));
      let b = Math.max(a, Math.min(size, end - piece.pos));
      if (piece.kind !== "text") {
        // One character, in the range whole or not at all.
        const inside = start <= piece.pos && end >= piece.to;
        a = inside ? 0 : from;
        b = inside ? piece.length : from;
      }
      if (b <= a) continue;
      if (a > from) {
        all = false;
        out.push(wall(own.slice(from, a)));
      }
      out.push(own.slice(a, b));
      from = b;
      some = true;
    }
    if (from < piece.length) {
      all = false;
      out.push(wall(own.slice(from)));
    }
  }
  if (!some) return "";
  if (all) return null;
  out.push(text.slice(at));
  return out.join("");
}

/** Every stretch that looks as asked, or (`whole`) every paragraph that does. */
function stretches(
  line: Line,
  masked: string | null,
  whole: boolean,
  hit: (from: number, to: number) => void,
): void {
  if (whole) {
    if (masked !== "") hit(0, line.text.length);
    return;
  }
  if (masked === "") return;
  const text = masked ?? line.text;
  let from = 0;
  // A picture alone is not text that looks some way.
  let words = false;
  const end = (at: number) => {
    if (words) hit(from, at);
    words = false;
  };
  for (const piece of line.pieces) {
    // With a wall between them, two stretches.
    for (let i = piece.at; i < piece.at + piece.length; i++) {
      if (text[i] === WALL) {
        end(i);
        from = i + 1;
      } else if (piece.kind === "text") words = true;
    }
    if (text[piece.at + piece.length] === WALL) {
      end(piece.at + piece.length);
      from = piece.at + piece.length + 1;
    }
  }
  end(text.length);
}

function hitsIn(
  target: Target,
  scope: Scope,
  seeker: Seeker,
  context: WordContext | null,
  ranges: Ranges | null,
  out: Hit[],
): void {
  const { id, tree } = target;
  const { needle, code, bare, strict, matchCase, budget, format, named } = seeker;
  // Comments and field starts are characters only for a query that asks for them (`^a`, `^d`).
  const anchors = named.includes(COMMENT) || named.includes(FIELD);
  const known = linesOf(tree, scope, id !== null, anchors);
  const strips: readonly Strip[] = seeker.crosses
    ? flowsOf(known, scope, id !== null)
    : known.lines;
  if (format && !context) return;
  const test = format && context ? formatTest(context, format) : null;
  const fits = test && context ? fitsOf(target, context, test) : null;
  const everything = !needle && !code;
  const breaks = Object.keys(BREAKS).flatMap((c) =>
    named.includes(c) ? [BREAKS[c] as string] : [],
  );
  const paragraphs = everything && !!format && ofParagraphs(context, format);
  for (const strip of strips) {
    if (budget.stopped) return;
    if (ranges && !ranges.some(([from, to]) => from <= strip.to && to >= strip.from)) continue;
    const add = (from: number, to: number, groups: [number, number][] = []) => {
      const parts = partsOf(strip, from, to);
      const [first, last] = [parts[0], parts[parts.length - 1]];
      if (!paragraphs && (!first || !last)) return;
      const match = {
        story: id,
        from: paragraphs ? strip.from : (first as HitPart).from,
        to: paragraphs ? strip.to : (last as HitPart).to,
        text: shownText(strip.text.slice(from, to)),
      };
      out.push({ match, parts, at: from, upto: to, groups, breaks });
    };
    if (paragraphs) {
      const line = strip as Line;
      if (test?.paragraph(line.node, cellOf(target, context as WordContext, line)))
        if (--budget.matches < 0) budget.stopped = true;
        else add(0, line.text.length);
      continue;
    }
    if (needle && strip.text.length < needle.text.length) continue;
    const masked = fits || ranges ? walled(strip, fits, ranges, bare) : null;
    if (masked === "") continue;
    if (everything) {
      stretches(strip as Line, masked, false, (from, to) => {
        if (--budget.matches < 0) budget.stopped = true;
        else add(from, to);
      });
      continue;
    }
    strip.shown ??= seen(strip.text);
    const { map } = bare ? { map: null } : strip.shown;
    const full = bare ? strip.text : strip.shown.text;
    const raw = masked === null ? full : bare ? masked : seen(masked).text;
    let text = raw;
    if (!strict) {
      if (bare || masked !== null) {
        text = loosen(raw);
        if (!matchCase) text = fold(text);
      } else {
        strip.plain ??= loosen(raw);
        if (!matchCase) strip.folded ??= fold(strip.plain);
        text = matchCase ? strip.plain : (strip.folded as string);
      }
    }
    if (needle)
      eachHit(raw, full, text, needle, (from, to) => {
        add(...unseen(map, from, to));
      });
    else if (code)
      run(code, { text, raw, full }, budget, (from, to, groups) => {
        const [a, b] = unseen(map, from, to);
        add(a, b, groups);
      });
  }
}

/** The body's state of `target`, whichever of its editors it is. */
const bodyState = (state: EditorState) => storyBody(state)?.state ?? state;

const scopeOf = (body: EditorState): Scope => {
  const word = wordContext(body);
  return {
    codes: fieldCodesShown(body),
    look: reviewLook(body),
    controls: word?.envelope.controls,
    stories: word?.stories,
  };
};

const PLACES: Readonly<Record<Story["kind"], FindPlace>> = {
  header: "headers",
  footer: "headers",
  footnote: "notes",
  endnote: "notes",
  textBox: "textBoxes",
};

/** The trees searched: the body, then the stories that hold text (no note separators). */
function treesOf(body: EditorState, places?: readonly FindPlace[]): Target[] {
  const stories = wordContext(body)?.stories ?? new Map<string, Story>();
  const trees: { id: string | null; tree: Node; place: FindPlace }[] = [
    { id: null, tree: body.doc, place: "body" },
    ...[...stories]
      .filter(([, story]) => !story.noteType)
      .map(([id, story]) => ({ id, tree: story.doc, place: PLACES[story.kind] })),
  ];
  return trees
    .filter(({ place }) => !places || places.includes(place))
    .map(({ id, tree }) => ({ id, tree, cells: new Map() }));
}

/** What a query finds, with what each match covers. */
interface Hits {
  hits: Hit[];
  stopped: boolean;
  problem: FindProblem | null;
  /** How many groups a replacement can name; null without wildcards. */
  groups: number | null;
}

function hitsOf(body: EditorState, query: string, options: FindOptions): Hits {
  const seeker = seekerFor(query, options);
  const groups = options.wildcards ? 0 : null;
  if (typeof seeker === "string") return { hits: [], stopped: false, problem: seeker, groups };
  const hits: Hit[] = [];
  if (!seeker) return { hits, stopped: false, problem: null, groups };
  const scope = scopeOf(body);
  const { within } = options;
  const ranges = within ? [...within.ranges].sort((a, b) => a[0] - b[0]) : null;
  for (const target of treesOf(body, options.in))
    if (!within || within.story === target.id)
      hitsIn(target, scope, seeker, wordContext(body), ranges, hits);
  return {
    hits,
    stopped: seeker.budget.stopped,
    problem: null,
    groups: options.wildcards ? (seeker.code?.groups ?? 0) : null,
  };
}

/**
 * Every place `query` is, in the body then in each story, as the document shows now: a field's
 * code only while codes are shown (its result then not), text deleted as a tracked change only in
 * the `markup` review view, no control's placeholder, no hidden text. A `document` is read as an
 * editor would load it, with those at their defaults. A query that cannot be read finds nothing,
 * and one that takes too much work a part: `search` tells them apart.
 */
export function findAll(
  target: Editor | EditorDocument,
  query: string,
  options: FindOptions = {},
): FindMatch[] {
  return search(target, query, options).matches;
}

/**
 * What `findAll` gives, and whether that is all of it: the work of a search with codes, wildcards
 * or formatting is counted, and it stops after so much.
 */
export function search(
  target: Editor | EditorDocument,
  query: string,
  options: FindOptions = {},
): FindResult {
  const editor = "getDocument" in target ? target : createEditor({ document: target });
  const { hits, stopped, problem } = hitsOf(bodyState(editor.state), query, options);
  return { matches: hits.map((hit) => hit.match), stopped, problem };
}

// ---------- replacing ----------

/** The replacement as Word writes it over `found`: its capitals followed. */
function withCaseOf(found: string, text: string): string {
  const first = found[0] ?? "";
  if (first === first.toLowerCase() || !text) return text;
  if (found === found.toUpperCase()) return text.toUpperCase();
  return (text[0] as string).toUpperCase() + text.slice(1);
}

/** Control characters other than tab and line ends cannot be in a Word file. */
// biome-ignore lint/suspicious/noControlCharactersInRegex: that is what it removes
const cleaned = (text: string) => text.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");

/** What goes in a gap: nodes, or a paragraph's end. */
type Item = readonly Node[] | "mark";

/**
 * A part of a match that changes, between what the replacement keeps of it: its text goes, `out`
 * comes, one list for each paragraph; of its paragraph ends the first `kept` stay.
 */
interface Gap {
  /** Its text by paragraph. */
  own: HitPart[][];
  marks: HitPart[];
  kept: number;
  out: Node[][];
  /** Where `out` goes when no text of its own is there. */
  at: number;
  /** What it covers. */
  from: number;
  to: number;
  /** It is what the match ends with. */
  last: boolean;
}

const isDeleted = (part: HitPart) =>
  part.kind === "mark"
    ? !!(part.line.node.attrs.revision as { deletion?: unknown } | null)?.deletion
    : part.marks.some((m) => m.type.name === "deletion");

/** The nodes `part` covers, as new content. */
function copied(tree: Node, { from, to }: HitPart): Node[] {
  const out: Node[] = [];
  tree.nodesBetween(from, to, (node, pos) => {
    if (!node.isInline) return true;
    const own = node.isText
      ? node.type.schema.text(
          (node.text as string).slice(Math.max(0, from - pos), to - pos),
          withoutReview(node.marks),
        )
      : node.mark(withoutReview(node.marks));
    out.push(own);
    return false;
  });
  return out;
}

/** What `tokens` change of `hit`, or why they may not. */
function gapsOf(tree: Node, hit: Hit, tokens: readonly Part[]): Gap[] | ReplaceRefusal {
  const { schema } = tree.type;
  const { parts, match } = hit;
  // New text looks as the match's first character.
  const [first] = parts;
  const marks = withoutReview(
    parts.find((part) => part.kind === "text")?.marks ??
      first?.marks ??
      tree.resolve(match.from).nodeBefore?.marks ??
      [],
  );
  const between = (from: number, to: number) => parts.flatMap((part) => clip(part, from, to) ?? []);
  /** A break asked for by its code is no loss; one that `*` ran over is. */
  const lost = (part: HitPart) =>
    part.kind === "object" && !hit.breaks.includes(tree.nodeAt(part.from)?.type.name ?? "");
  const gaps: Gap[] = [];
  let problem: ReplaceRefusal | null = null;
  let from = hit.at;
  let items: Item[] = [];
  const close = (to: number) => {
    const inside = between(from, to);
    const before = between(hit.at, from).pop();
    if (!inside.length && !items.length) return;
    if (inside.some(lost)) problem ??= "object";
    const ends = inside.filter((part) => part.kind === "mark");
    const last = inside[inside.length - 1];
    const own: HitPart[][] = [[]];
    for (const part of inside)
      if (part.kind === "mark") own.push([]);
      else (own[own.length - 1] as HitPart[]).push(part);
    const out: Node[][] = [[]];
    for (const item of items)
      if (item === "mark") out.push([]);
      else (out[out.length - 1] as Node[]).push(...item);
    // An end that has to stay is one the replacement has too, as its last.
    if (ends.some((part) => part.fixed && (part !== last || part.fixed === "section")))
      problem ??= "mark";
    else if (last?.fixed) {
      if (out.length < 2 || out[out.length - 1]?.length) problem ??= "mark";
      out.pop();
      own.pop();
      ends.pop();
    }
    // Nothing can follow the last paragraph's end.
    if (before?.fixed && before.from === before.to) problem ??= "mark";
    const at = before ? before.to : (first?.from ?? match.from);
    const kept = Math.min(ends.length, out.length - 1);
    const covers = { from: inside[0]?.from ?? at, to: last?.to ?? at };
    gaps.push({ own, marks: ends, kept, out, at, ...covers, last: to === hit.upto });
  };
  for (const token of tokens) {
    if (token.kind === "mark") items.push("mark");
    else if (token.kind === "text") items.push(inlineText(schema, token.text, marks));
    else if (token.kind === "break")
      items.push([schema.nodes[token.node]?.create(null, null, marks) as Node]);
    else {
      const [start, end] =
        token.group === 0 ? [hit.at, hit.upto] : (hit.groups[token.group - 1] as [number, number]);
      if (start >= end) continue;
      if (start >= from) {
        // It stays where it is: only what is around it changes.
        close(start);
        from = end;
        items = [];
        continue;
      }
      for (const part of between(start, end)) {
        if (lost(part) || part.fixed === "section") problem ??= "object";
        items.push(part.kind === "mark" ? "mark" : copied(tree, part));
      }
    }
  }
  close(hit.upto);
  return problem ?? gaps;
}

/**
 * Makes the change of one gap, from the last paragraph back; returns where what it writes ends.
 * Paragraphs are joined before the text is written: it is of neither, and the first one's
 * formatting stays only when it has something of its own left (`keepLastMark`), which what the
 * matches just before wrote, from `fresh` on, is not.
 */
function fill(tr: Transform, gap: Gap, context: WordContext | null, fresh: number): number {
  const { own, marks, kept, out } = gap;
  const clear = (parts: readonly HitPart[]) => {
    for (const part of [...parts].reverse()) tr.delete(part.from, part.to);
  };
  /** Where the text of the gap's paragraph `index` begins. */
  const spot = (index: number) =>
    own[index]?.[0]?.from ??
    (index > 0 ? (marks[index - 1] as HitPart).to : (marks[0]?.from ?? gap.at));
  /** Writes `content` over `from..to`; returns where it ends. */
  const write = (from: number, to: number, content: readonly Node[] = []) => {
    const slice = new Slice(Fragment.fromArray([...content]), 0, 0);
    if (from < to || slice.size) tr.replace(from, to, slice);
    return from + slice.size;
  };
  const put = (index: number, content: readonly Node[][]): number => {
    const [first, ...rest] = own[index] as HitPart[];
    clear(rest);
    const from = spot(index);
    const to = first?.to ?? from;
    if (content.length === 1) return write(from, to, content[0]);
    // New paragraphs are the one they are made in, which keeps its own end for the last.
    const $from = tr.doc.resolve(from);
    const { parent } = $from;
    const { before, after } = context
      ? splitAttrs(context, parent, false)
      : { before: null, after: parent.attrs };
    const blocks = content.map((nodes, i) =>
      parent.type.create(i === content.length - 1 ? after : (before ?? after), [...nodes]),
    );
    const slice = new Slice(Fragment.fromArray(blocks), 1, 1);
    tr.replace(from, to, slice);
    if (before) tr.setNodeMarkup($from.before(), parent.type, before);
    return from + slice.size;
  };
  /** Whether all of the gap's paragraph `index`, between two ends, goes: no bookmark in it stays. */
  const whole = (index: number) => {
    let at = (marks[index - 1] as HitPart).to;
    for (const part of own[index] as HitPart[]) {
      if (part.from !== at) return false;
      at = part.to;
    }
    return at === (marks[index] as HitPart).from;
  };
  let end: number;
  if (marks.length > kept) {
    clear(own[marks.length] as HitPart[]);
    for (let i = marks.length - 1; i >= kept; i--) {
      const { to } = marks[i] as HitPart;
      // Whole paragraphs go in one step, however many.
      while (i > kept && whole(i)) i--;
      const parts = own[i] as HitPart[];
      clear(parts);
      const gone = parts.reduce((sum, part) => sum + part.to - part.from, 0);
      const from = (marks[i] as HitPart).from - gone;
      const pos = tr.doc.resolve(from).before();
      const next = tr.doc.resolve(to - gone).parent;
      tr.replace(from, to - gone, Slice.empty);
      keepLastMark(tr, pos, next, Math.max(pos + 1, fresh) - from);
    }
    end = write(spot(kept), spot(kept), out[kept]);
  } else end = put(kept, out.slice(kept));
  const written = tr.steps.length;
  for (let i = kept - 1; i >= 0; i--) put(i, [out[i] as Node[]]);
  return tr.mapping.slice(written).map(end, 1);
}

/**
 * What a replacement ends with: a paragraph's end with another paragraph after it ("mark"),
 * something else, or null when nothing of it is left.
 */
function endOf(hit: Hit, tokens: readonly Part[]): "mark" | "text" | null {
  // An empty paragraph found by its formatting.
  if (hit.at === hit.upto) return "text";
  for (const token of [...tokens].reverse()) {
    if (token.kind === "text" || token.kind === "break") return "text";
    let last: HitPart | undefined;
    if (token.kind === "kept") {
      const [from, to] =
        token.group === 0 ? [hit.at, hit.upto] : (hit.groups[token.group - 1] as [number, number]);
      if (from >= to) continue;
      last = hit.parts.filter((part) => part.at < to && part.upto > from).pop();
      if (last?.kind !== "mark") return "text";
    } else last = hit.parts[hit.parts.length - 1];
    return last?.kind === "mark" && last.from === last.to ? "text" : "mark";
  }
  return null;
}

/** `gap` with its positions `by` further on. */
function movedGap(gap: Gap, by: number): Gap {
  const move = (part: HitPart) => ({ ...part, from: part.from + by, to: part.to + by });
  return {
    ...gap,
    own: gap.own.map((l) => l.map(move)),
    marks: gap.marks.map(move),
    at: gap.at + by,
  };
}

/** What was changed of a tree so far, from its start on. */
interface Filled {
  /** How long the tree was before. */
  size: number;
  /** Where the last gap filled ended, in the tree as it was. */
  to: number;
  /** Where the new text that ends there starts, in the tree as it is. */
  fresh: number;
}

const unfilled = (tree: Node): Filled => ({ size: tree.content.size, to: -1, fresh: 0 });

/**
 * Makes the gaps of `hit`, then gives it `give`; returns where it ends. Matches are changed from
 * the first on, so that a join sees what those before it left of its paragraph.
 */
function applyHit(
  tr: Transform,
  { match }: Hit,
  { gaps, ends }: Plan,
  give: FindFormat | null,
  context: WordContext | null,
  filled: Filled = unfilled(tr.doc),
): number {
  const moved = () => tr.doc.content.size - filled.size;
  const from = match.from + moved();
  let end: number | null = null;
  for (const gap of gaps) {
    const by = moved();
    if (gap.from !== filled.to) filled.fresh = gap.from + by;
    filled.to = gap.to;
    const written = fill(tr, movedGap(gap, by), context, filled.fresh);
    if (gap.last) end = written;
  }
  end ??= match.to + moved();
  if (give && context && ends) {
    // After a paragraph's end the next one begins, which is not the match's.
    const to = ends === "mark" ? tr.doc.resolve(end).before() - 1 : end;
    giveFormat(tr, context, give, from, to);
  }
  return end;
}

/** What a match becomes. */
interface Plan {
  gaps: Gap[];
  ends: ReturnType<typeof endOf>;
}

/** What changing a match is checked against: its tree, and its editor's state if it has one. */
interface Ground {
  tree: Node;
  state: EditorState | null;
  controls: Scope["controls"];
  context: WordContext | null;
}

/** What `hit` becomes, or why it may not be replaced. */
function planOf(
  ground: Ground,
  hit: Hit,
  tokens: readonly Part[],
  give: FindFormat | null,
): Plan | ReplaceRefusal {
  const { tree, state, controls } = ground;
  const { parts, match } = hit;
  if (parts.some((part) => part.kind === "code"))
    return parts.some((part) => part.kind === "code" && tree.nodeAt(part.from)?.type.spec.text)
      ? "locked"
      : "field-code";
  if (parts.some(isDeleted)) return "deleted";
  const gaps = gapsOf(tree, hit, tokens);
  if (typeof gaps === "string") return gaps;
  const plan = { gaps, ends: endOf(hit, tokens) };
  if (tokens.some((token) => token.kind === "break") && !takesBreaks(ground, match))
    return "refused";
  // What goes has to be all in one field's result and in one control.
  const spots = gaps.flatMap(({ own, marks, kept }) => [
    ...own.flat().map((part) => part.from),
    ...marks.slice(kept).flatMap((mark) => [mark.from, mark.to]),
  ]);
  const [spot, ...others] = spots;
  if (spot !== undefined && others.length) {
    const field = fieldAround(tree, spot);
    if (others.some((pos) => fieldAround(tree, pos) !== field)) return "field";
    const control = controlAt(tree, spot);
    if (others.some((pos) => controlAt(tree, pos) !== control)) return "control";
  }
  const { from, to } = match;
  if (!controlsIn(tree).some((range) => range.from < Math.max(to, from + 1) && from < range.to))
    return plan;
  if (readOnlyAt(tree, controls, from, to)) return "locked";
  if (!state) return plan;
  // What else a control takes is the filter's to say.
  const tr = state.tr;
  applyHit(tr, hit, plan, give, ground.context);
  if (!tr.docChanged) return plan;
  const made = trackTransaction(state, tr);
  return made && state.applyTransaction(made).transactions.length ? plan : "control";
}

/** Whether Foli's documents have page and column breaks there: not in a table, a note, a box… */
function takesBreaks({ tree, state, context }: Ground, { story, from }: FindMatch): boolean {
  // Nor in a comment.
  if (!state) return false;
  const kind = story === null ? null : context?.stories.get(story)?.kind;
  if (kind && kind !== "header" && kind !== "footer") return false;
  const $from = tree.resolve(from);
  for (let depth = $from.depth; depth > 0; depth--)
    if ($from.node(depth).type.name === "tableCell") return false;
  return true;
}

/** A replacement, read, and how it is given to each match. */
interface Rewrite {
  tokens: readonly Part[];
  /** Whether it follows the capitals of what it replaces. */
  follows: boolean;
  give: FindFormat | null;
}

function rewriteOf(
  text: string,
  options: ReplaceOptions,
  groups: number | null,
): Rewrite | FindProblem {
  const give = isFormat(options.give) ? options.give : null;
  const value = cleaned(text);
  const codes = !!options.codes || !!options.wildcards;
  const tokens: Part[] | FindProblem =
    !value && give
      ? [{ kind: "kept", group: 0 }]
      : codes
        ? readReplacement(value, codes, groups)
        : [{ kind: "text", text: value }];
  if (typeof tokens === "string") return tokens;
  const kept = tokens.some((token) => token.kind === "kept");
  return { tokens, give, follows: !options.matchCase && !options.wildcards && !kept };
}

/** `tokens` with the capitals of `found`: all of them, or the first letter's. */
function tokensFor({ tokens, follows }: Rewrite, found: string): readonly Part[] {
  if (!follows) return tokens;
  const all = found === found.toUpperCase();
  return tokens.map((token, i) =>
    token.kind === "text" && (i === 0 || all)
      ? { kind: "text", text: withCaseOf(found, token.text) }
      : token,
  );
}

/**
 * `give` as `body` can take it: a style of Word's that the document does not have yet comes with
 * the change (`added`: the envelope with it).
 */
function giving(body: EditorState, give: FindFormat | null) {
  const own = wordContext(body);
  const styled = give?.style === undefined ? null : styleFor(body, give.style, true);
  if (!give || !styled) return { given: give, context: own, added: null };
  const { envelope } = styled;
  return {
    given: { ...give, style: styled.style.id },
    context: own && styled.added ? { ...own, envelope } : own,
    added: styled.added ? envelope : null,
  };
}

/** Replaces `hits` tree by tree in one undo step; `after`: a caret after the single one. */
function replaceHits(
  editor: Editor,
  hits: readonly Hit[],
  rewrite: Rewrite,
  caretAfter: boolean,
): ReplaceReport {
  const body = bodyState(editor.state);
  const { controls } = scopeOf(body);
  const report: ReplaceReport = { replaced: 0, refused: [] };
  const { given, context, added } = giving(body, rewrite.give);
  const byTree = new Map<string | null, { hit: Hit; plan: Plan }[]>();
  const grounds = new Map<string | null, Ground | null>();
  for (const hit of hits) {
    const { story } = hit.match;
    let ground = grounds.get(story);
    if (ground === undefined) {
      const state = story === null ? body : editor.story(story)?.state;
      ground = state ? { tree: state.doc, state, controls, context } : null;
      grounds.set(story, ground);
    }
    const plan = ground ? planOf(ground, hit, tokensFor(rewrite, hit.match.text), given) : "stale";
    if (typeof plan === "string") report.refused.push({ match: hit.match, reason: plan });
    else {
      const list = byTree.get(story);
      if (list) list.push({ hit, plan });
      else byTree.set(story, [{ hit, plan }]);
    }
  }
  const edits = new Map<string | null, (tr: Transaction) => void>();
  // The style first: it is the body's, whatever is changed.
  if (byTree.size && added)
    edits.set(null, (tr) => {
      withEnvelope(tr, added);
    });
  for (const [story, list] of byTree) {
    const before = edits.get(story);
    edits.set(story, (tr) => {
      before?.(tr);
      let caret = 0;
      const filled = unfilled(tr.doc);
      for (const { hit, plan } of list) caret = applyHit(tr, hit, plan, given, context, filled);
      if (caretAfter) tr.setSelection(TextSelection.create(tr.doc, caret));
    });
  }
  const failed = edits.size
    ? making({ name: "Replace" }, () => editTrees(editor, edits, { tracked: true }))
    : new Set();
  for (const [story, list] of byTree) {
    if (failed.has(story))
      report.refused.push(
        ...list.map(({ hit }) => ({ match: hit.match, reason: "refused" as const })),
      );
    else report.replaced += list.length;
  }
  return report;
}

/** A report of nothing done, and why if there is a reason. */
const nothing = (why: Omit<ReplaceReport, "replaced" | "refused">): ReplaceReport => ({
  replaced: 0,
  refused: [],
  ...why,
});

/**
 * Replaces one match found by `findAll`: tracked when tracking is on, in the formatting of the
 * match's first character, its capitals followed unless `matchCase`. Anything between its pieces
 * that draws nothing (a bookmark, a comment's anchor) stays. A line feed in `text` makes a line
 * break, a tab a tab. The caret goes after it. One undo step.
 *
 * `query` with the options it was found by is needed for a match of codes, wildcards or formatting:
 * the match is looked for again where it was, and left alone (`stale`) when it is no longer that.
 */
export function replace(
  editor: Editor,
  match: FindMatch,
  text: string,
  options: ReplaceOptions & { query?: string | undefined } = {},
): ReplaceReport {
  const body = bodyState(editor.state);
  const { query, ...rest } = options;
  const within = { story: match.story, ranges: [[match.from, match.to] as const] };
  // Without its query, it is its text.
  const found =
    query === undefined
      ? hitsOf(body, match.text, { matchCase: true, within })
      : hitsOf(body, query, { ...rest, in: undefined, within });
  const { hits, stopped, problem, groups } = found;
  if (problem) return nothing({ problem });
  if (stopped) return nothing({ stopped });
  const hit = hits.find((h) => h.match.from === match.from && h.match.to === match.to);
  if (!hit) return { replaced: 0, refused: [{ match, reason: "stale" }] };
  const rewrite = rewriteOf(text, options, groups);
  if (typeof rewrite === "string") return nothing({ problem: rewrite });
  return replaceHits(editor, [hit], rewrite, true);
}

/**
 * Replaces every match of `query`, in the body and every story, as one undo step. What may not be
 * replaced stays and is in `refused`, with why. A search that takes too much work replaces nothing
 * (`stopped`): never a part of the matches without saying so.
 */
export function replaceAll(
  editor: Editor,
  query: string,
  text: string,
  options: ReplaceOptions = {},
): ReplaceReport {
  const { hits, stopped, problem, groups } = hitsOf(bodyState(editor.state), query, options);
  if (problem) return nothing({ problem });
  if (stopped) return nothing({ stopped });
  const rewrite = rewriteOf(text, options, groups);
  if (typeof rewrite === "string") return nothing({ problem: rewrite });
  return replaceHits(editor, hits, rewrite, false);
}

// ---------- comments (19.2) ----------

/** A place the query was found in a comment's text. */
export interface CommentMatch {
  /** The comment's `id`. */
  comment: number;
  /** Positions in the comment's own content: a `doc` of its blocks. */
  from: number;
  to: number;
  /** The text found, as the comment has it. */
  text: string;
}

const commentTrees = new WeakMap<CommentJSON, Node>();

/** A comment's content as a tree of `state`'s schema, kept while the comment is the same. */
function commentTree(state: EditorState, comment: CommentJSON): Node {
  let tree = commentTrees.get(comment);
  if (!tree || tree.type.schema !== state.schema) {
    tree = state.schema.nodeFromJSON({ type: "doc", content: comment.content });
    commentTrees.set(comment, tree);
  }
  return tree;
}

/** The hits of `query` in each comment that has any. */
function commentHits(body: EditorState, query: string, options: FindOptions) {
  const seeker = seekerFor(query, options);
  if (typeof seeker === "string") return { problem: seeker, stopped: false, groups: 0, found: [] };
  // A comment holds no content controls of the document's.
  const scope = { ...scopeOf(body), controls: undefined };
  const context = wordContext(body);
  const found: { comment: CommentJSON; tree: Node; hits: Hit[] }[] = [];
  for (const comment of (seeker && context?.envelope.comments) || []) {
    const tree = commentTree(body, comment);
    const hits: Hit[] = [];
    if (seeker) hitsIn({ id: null, tree, cells: new Map() }, scope, seeker, context, null, hits);
    if (hits.length) found.push({ comment, tree, hits });
  }
  const groups = options.wildcards ? (seeker?.code?.groups ?? 0) : null;
  return { problem: null, stopped: !!seeker?.budget.stopped, groups, found };
}

/**
 * Every place `query` is in the document's comments (replies too), in the order the document
 * stores them, with the rules of `findAll` (places and ranges do not count here). Find in the body
 * and stories leaves comments out, as Word's "Main document" does.
 */
export function findInComments(
  target: Editor | EditorDocument,
  query: string,
  options: FindOptions = {},
): CommentMatch[] {
  return searchInComments(target, query, options).matches;
}

/** `findInComments`, and whether that is all of it. For `@folijs/core/internal`. */
export function searchInComments(
  target: Editor | EditorDocument,
  query: string,
  options: FindOptions = {},
): { matches: CommentMatch[]; stopped: boolean } {
  const editor = "getDocument" in target ? target : createEditor({ document: target });
  const { found, stopped } = commentHits(bodyState(editor.state), query, options);
  const matches = found.flatMap(({ comment, hits }) =>
    hits.map(({ match }) => ({
      comment: comment.id,
      from: match.from,
      to: match.to,
      text: match.text,
    })),
  );
  return { matches, stopped };
}

/**
 * Replaces every match of `query` in the document's comments, with the rules of `replaceAll`,
 * as one undo step; comments are not tracked changes (Word records none in them). What may not be
 * replaced stays, and is counted in `refused`.
 */
export function replaceInComments(
  editor: Editor,
  query: string,
  text: string,
  options: ReplaceOptions = {},
): Omit<ReplaceReport, "refused"> & { refused: number } {
  const body = bodyState(editor.state);
  const comments = wordContext(body)?.envelope.comments ?? [];
  const { found, stopped, problem, groups } = commentHits(body, query, options);
  const report = { replaced: 0, refused: 0 };
  if (problem) return { ...report, problem };
  if (stopped) return { ...report, stopped };
  const rewrite = rewriteOf(text, options, groups);
  if (typeof rewrite === "string") return { ...report, problem: rewrite };
  const { given, context, added } = giving(body, rewrite.give);
  const changed = new Map<CommentJSON, CommentJSON>();
  for (const { comment, tree, hits } of found) {
    const tr = new Transform(tree);
    const ground = { tree, state: null, controls: undefined, context };
    const filled = unfilled(tree);
    let count = 0;
    for (const hit of hits) {
      const plan = planOf(ground, hit, tokensFor(rewrite, hit.match.text), given);
      if (typeof plan === "string") {
        report.refused++;
        continue;
      }
      applyHit(tr, hit, plan, given, context, filled);
      count++;
    }
    report.replaced += count;
    if (count)
      changed.set(comment, {
        ...comment,
        content: (tr.doc.toJSON().content ?? []) as CommentJSON["content"],
      });
  }
  // Comments are the body's, whichever of its editors this is.
  const host = storyBody(editor.state) ?? editor;
  if (report.replaced) {
    const next = comments.map((comment) => changed.get(comment) ?? comment);
    const tr = body.tr.setMeta(untracked, true).setMeta(closeHistory, true);
    if (added) withEnvelope(tr, added);
    host.dispatch(setComments(tr, comments, next));
    // Refused (the document is protected): none of them was replaced.
    if (bodyState(editor.state) === body)
      return { ...report, replaced: 0, refused: report.refused + report.replaced };
  }
  return report;
}

/**
 * The story `editor` edits; null for the body's.
 * @internal
 */
export function storyOfEditor(editor: Editor): string | null {
  const body = storyBody(editor.state)?.state;
  return body ? storyIdOf(body, editor.state.doc) : null;
}

/**
 * The match to go to from the selection of the story open (or the body): the next, or with
 * `backward` the previous, around the end of the document.
 */
export function nextMatch(
  editor: Editor,
  matches: readonly FindMatch[],
  backward = false,
): FindMatch | null {
  if (!matches.length) return null;
  const open = editor.storyView?.open?.id ?? storyOfEditor(editor);
  const body = bodyState(editor.state);
  const order = new Map(treesOf(body).map(({ id }, i) => [id, i]));
  const rank = (story: string | null) => order.get(story) ?? -1;
  const state = (open && editor.story(open)?.state) || body;
  const here = rank(open);
  const { from, to } = state.selection;
  // The last paragraph's end has no length: a caret there is on it already.
  const on = (m: FindMatch) => m.from === m.to && from === to && m.from === from;
  const after = (m: FindMatch) => {
    const tree = rank(m.story);
    return tree > here || (tree === here && m.from >= to && !on(m));
  };
  const before = (m: FindMatch) => {
    const tree = rank(m.story);
    return tree < here || (tree === here && m.to <= from && !on(m));
  };
  if (backward)
    return [...matches].reverse().find(before) ?? (matches[matches.length - 1] as FindMatch);
  return matches.find(after) ?? (matches[0] as FindMatch);
}
