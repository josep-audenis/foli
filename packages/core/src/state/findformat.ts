/**
 * Formatting to find and to give (ADR-0030, 5 and 8): the document's own properties and marks, as a
 * style's. What is looked for is compared with what the text looks like (defaults, table style,
 * styles, its own), and only the values named are.
 */
import type { Mark, MarkJSON, Node } from "../model/index.js";
import type { Transform } from "../transform/index.js";
import { NodeMarkupStep } from "../transform/index.js";
import type { ParagraphPropertiesJSON } from "../v3/document.js";
import type { CellFormat, ParagraphFormat, RunFormat } from "../v3/resolve.js";
import { givenSteps } from "./mark.js";
import type { EditorState } from "./state.js";
import { layerParagraph, layerRun } from "./styles.js";
import { isMarker, type WordContext, wordContext } from "./word.js";
import { defaultParagraphStyleOf, paragraphStyleAt, runFormatAt } from "./wordformat.js";

/**
 * Formatting to look for, or to give what replaces the text found. The names and values are the
 * document's, as in a style: `{ run: [{ type: "color", attrs: { value: "FF0000" } }] }` is red text.
 * Looked for, only the values named count; `{ type: "highlight" }` alone is any highlight.
 */
export interface FindFormat {
  /** The paragraph's formatting. */
  paragraph?: ParagraphPropertiesJSON | undefined;
  /** The text's formatting. */
  run?: readonly MarkJSON[] | undefined;
  /** A paragraph or character style's id. */
  style?: string | undefined;
}

type Json = Record<string, unknown>;
const same = (a: unknown, b: unknown) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

/** Whether `format` says anything. @internal */
export const isFormat = (format: FindFormat | undefined): format is FindFormat =>
  !!format &&
  (!!format.style || !!format.run?.length || Object.keys(format.paragraph ?? {}).length > 0);

/** The style `format` names, if the document has it. */
const styleOf = (context: WordContext, id: string | undefined) =>
  id === undefined ? undefined : context.envelope.styles.find((s) => s.id === id);

/** Whether `format` is about paragraphs alone: then an empty one can be found by it. @internal */
export function ofParagraphs(context: WordContext | null, format: FindFormat): boolean {
  if (format.run?.length) return false;
  return !context || styleOf(context, format.style)?.type !== "character";
}

type RunCheck = (run: RunFormat, marks: readonly Mark[]) => boolean;

/** One mark looked for, as a comparison of what text shows. */
function runCheck(context: WordContext, mark: MarkJSON): RunCheck {
  const attrs = (mark.attrs ?? {}) as Json;
  const { resolver } = context;
  const want = resolver.run(resolver.paragraph({}).run, [mark]);
  const by =
    (read: (run: RunFormat) => unknown): RunCheck =>
    (run) =>
      same(read(run), read(want));
  switch (mark.type) {
    case "bold":
      return by((r) => (attrs.value === null ? r.boldCs : r.bold));
    case "italic":
      return by((r) => (attrs.value === null ? r.italicCs : r.italic));
    case "fontSize":
      return by((r) => (attrs.value == null ? r.sizeCs : r.size));
    case "font": {
      const scripts = (["ascii", "hAnsi", "eastAsia", "cs"] as const).filter(
        (script) => attrs[script] || attrs[`${script}Theme`],
      );
      // Latin text's font is the one named in a list of fonts: what others have beside it is not.
      const latin = scripts.filter((script) => script === "ascii" || script === "hAnsi");
      return by((r) =>
        (latin.length ? latin : scripts).map((script) => r.font[script]?.toLowerCase()),
      );
    }
    case "underline":
      return by((r) => (attrs.color ? [r.underline, r.underlineColor] : r.underline));
    case "color":
      return by((r) => r.color);
    case "highlight":
      return attrs.value == null ? (run) => run.highlight !== null : by((r) => r.highlight);
    case "shading":
      return by((r) => r.shading);
    case "lang":
      return by((r) =>
        (["value", "eastAsia", "bidi"] as const).map((key) => (attrs[key] ? r.lang[key] : null)),
      );
    case "characterStyle":
      return (_run, marks) =>
        marks.some((m) => m.type.name === "characterStyle" && m.attrs.id === attrs.id);
    default:
      return by((r) => (r as unknown as Json)[mark.type]);
  }
}

/** What a paragraph shows of the properties `wanted` names, to compare. */
function shownOf(wanted: ParagraphPropertiesJSON, shown: ParagraphFormat): unknown[] {
  return Object.entries(wanted).map(([key, value]) => {
    const own = (shown as unknown as Json)[key];
    // Left is what a paragraph that names no alignment has.
    if (key === "justification") return own === null || own === "start" ? "left" : own;
    if (value === null || typeof value !== "object" || Array.isArray(value)) return own;
    const parts = own as Json | null;
    return Object.keys(value).map((part) =>
      // The first line's indent is one thing in two names: in, or out (hanging).
      part === "firstLine" || part === "hanging"
        ? Number(parts?.firstLine ?? 0) - Number(parts?.hanging ?? 0)
        : parts?.[part],
    );
  });
}

/** Tests text and paragraphs for a formatting; made once for a search. @internal */
export interface FormatTest {
  /** Whether the paragraph has what is asked of paragraphs. */
  paragraph(node: Node, cell: CellFormat | undefined): boolean;
  /** Whether text with `marks` in it has what is asked of text. */
  run(node: Node, cell: CellFormat | undefined, marks: readonly Mark[]): boolean;
}

/** @internal */
export function formatTest(context: WordContext, format: FindFormat): FormatTest {
  const { resolver } = context;
  const style = styleOf(context, format.style);
  const text = style?.type === "character" ? style.id : null;
  // A linked style is its paragraph's and its text's.
  const linked = style?.type === "paragraph" ? style.link : undefined;
  const checks = (format.run ?? []).map((mark) => runCheck(context, mark));
  if (text !== null)
    checks.push(runCheck(context, { type: "characterStyle", attrs: { id: text } }));
  const wanted = format.paragraph ?? {};
  const target = Object.keys(wanted).length
    ? shownOf(wanted, resolver.paragraph(wanted as Json).paragraph)
    : null;
  const none = format.style !== undefined && !style;
  /** By paragraph style and cell: what its text starts from, and the marks already asked about. */
  const bases = new Map<string, { run: RunFormat; known: Map<string, boolean> }>();
  /** The style that applies to a paragraph that names one (or none). */
  const applied = new Map<unknown, string | null>();
  const inStyle = (node: Node) => {
    if (text !== null || !style) return true;
    const named = node.attrs.style;
    if (!applied.has(named))
      applied.set(named, resolver.paragraph({ style: named }).paragraph.style);
    return applied.get(named) === style.id;
  };
  return {
    paragraph(node, cell) {
      if (none || (!inStyle(node) && linked === undefined)) return false;
      return (
        !target || same(shownOf(wanted, resolver.paragraph(node.attrs, cell).paragraph), target)
      );
    },
    run(node, cell, marks) {
      if (!inStyle(node))
        if (!marks.some((m) => m.type.name === "characterStyle" && m.attrs.id === linked))
          return false;
      if (!checks.length) return true;
      const key = JSON.stringify([node.attrs.style, cell?.style, cell?.conditions]);
      let base = bases.get(key);
      if (!base) {
        base = { run: resolver.paragraph(node.attrs, cell).run, known: new Map() };
        bases.set(key, base);
      }
      const name = JSON.stringify(marks);
      let found = base.known.get(name);
      if (found === undefined) {
        const run = resolver.run(
          base.run,
          marks.map((m) => m.toJSON()),
        );
        found = checks.every((check) => check(run, marks));
        base.known.set(name, found);
      }
      return found;
    },
  };
}

/**
 * Gives `format` to the text in `from..to` of `tr` and to the paragraphs it touches, each over
 * what it has. What already is so gets no step.
 * @internal
 */
export function giveFormat(
  tr: Transform,
  context: WordContext,
  format: FindFormat,
  from: number,
  to: number,
): void {
  const style = styleOf(context, format.style);
  const run: MarkJSON[] = [...(format.run ?? [])];
  if (style?.type === "character") run.push({ type: "characterStyle", attrs: { id: style.id } });
  const { schema } = tr.doc.type;
  const properties = format.paragraph ?? {};
  const paragraphs: { node: Node; pos: number }[] = [];
  const texts: { node: Node; pos: number; parent: Node }[] = [];
  tr.doc.nodesBetween(from, Math.max(to, from), (node, pos, parent) => {
    if (node.isTextblock) paragraphs.push({ node, pos });
    else if (node.isInline && parent && from < to) {
      if (!isMarker(context, node)) texts.push({ node, pos, parent });
      return false;
    }
    return true;
  });
  if (!paragraphs.length) {
    // Between two characters of an empty paragraph `nodesBetween` finds nothing.
    const $from = tr.doc.resolve(from);
    if ($from.parent.isTextblock) paragraphs.push({ node: $from.parent, pos: $from.before() });
  }
  for (const { node, pos } of paragraphs) {
    const own = Object.fromEntries(
      Object.entries(node.attrs).filter(([key, value]) => key in properties && value !== null),
    );
    const attrs: Record<string, unknown> = { ...node.attrs, ...layerParagraph(own, properties) };
    if (style?.type === "paragraph")
      attrs.style = defaultParagraphStyleOf(context) === style.id ? null : style.id;
    if (same(attrs, node.attrs)) continue;
    const step = new NodeMarkupStep(pos, node.type, attrs);
    givenSteps.add(step);
    tr.step(step);
  }
  for (const mark of run) {
    const type = schema.marks[mark.type];
    if (!type) continue;
    for (const { node, pos, parent } of texts) {
      if (!parent.type.allowsMarkType(type)) continue;
      const own = type.isInSet(node.marks);
      const [next] =
        own && mark.type !== "characterStyle" ? layerRun([own.toJSON()], [mark]) : [mark];
      const given = type.create((next ?? mark).attrs);
      if (own?.eq(given)) continue;
      const start = Math.max(from, pos);
      const end = Math.min(to, pos + node.nodeSize);
      if (own) tr.removeMark(start, end, type);
      tr.addMark(start, end, given);
    }
  }
}

/**
 * The format of the table cell the textblock around `pos` is in, if any; `cells` keeps them by
 * position.
 * @internal
 */
export function cellAround(
  tree: Node,
  { resolver }: WordContext,
  pos: number,
  cells?: Map<number, CellFormat>,
): CellFormat | undefined {
  const $pos = tree.resolve(pos);
  const depth = $pos.depth - 1;
  if (depth < 2 || $pos.node(depth).type.name !== "tableCell") return undefined;
  const at = $pos.before(depth);
  let format = cells?.get(at);
  if (!format) {
    const [table, row] = [$pos.node(depth - 2), $pos.node(depth - 1)];
    format = resolver.cell(table.attrs, row.attrs, $pos.node(depth).attrs, {
      row: $pos.index(depth - 2),
      rows: table.childCount,
      cell: $pos.index(depth - 1),
      cells: row.childCount,
    });
    cells?.set(at, format);
  }
  return format;
}

/**
 * The formatting at the selection as something to look for (Word's "text with similar
 * formatting"): its paragraph's style and what the text looks like. Null outside a document's text.
 */
export function similarFormat(state: EditorState): FindFormat | null {
  const context = wordContext(state);
  if (!context) return null;
  const cells = new Map<number, CellFormat>();
  const run = runFormatAt(state, (pos) => cellAround(state.doc, context, pos, cells));
  if (!run) return null;
  const style = paragraphStyleAt(state);
  return { ...(style ? { style } : {}), run: marksShown(run) };
}

/** What text shows, as marks to look for; a property left out of `run` is left out. @internal */
export function marksShown(run: Partial<RunFormat>): MarkJSON[] {
  const marks: MarkJSON[] = [];
  const add = (type: string, attrs: Json) => marks.push({ type, attrs });
  if (run.font) {
    const { ascii, hAnsi } = run.font;
    if (ascii || hAnsi) add("font", { ...(ascii ? { ascii } : {}), ...(hAnsi ? { hAnsi } : {}) });
  }
  if (run.size !== undefined) add("fontSize", { value: run.size });
  for (const key of ["bold", "italic", "strike", "doubleStrike", "caps", "smallCaps"] as const)
    if (run[key] !== undefined) add(key, { value: run[key] });
  if (run.underline !== undefined)
    add("underline", {
      style: run.underline ?? "none",
      ...(run.underline && run.underlineColor ? { color: run.underlineColor } : {}),
    });
  if (run.color !== undefined) add("color", { value: run.color ?? "auto" });
  if (run.highlight !== undefined) add("highlight", { value: run.highlight ?? "none" });
  if (run.shading !== undefined)
    add("shading", { pattern: "clear", color: "auto", fill: run.shading ?? "auto" });
  if (run.verticalAlign !== undefined) add("verticalAlign", { value: run.verticalAlign });
  if (run.characterSpacing !== undefined) add("characterSpacing", { value: run.characterSpacing });
  if (run.position !== undefined) add("position", { value: run.position });
  return marks;
}
