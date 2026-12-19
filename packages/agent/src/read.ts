import { controlsIn, type EditorState, fieldsIn, type Mark, type Node } from "@folijs/core";
import { equationText, wideTables, wordContext } from "@folijs/core/internal";
import type { Handles } from "./handles.js";

/** A block as an agent reads it: the document as it would be with every change accepted. */
export interface Block {
  /** Its name in the session's operations. It stays the block's across edits. */
  handle: string;
  /** `other`: content Foli does not model, or a custom block. It cannot be edited. */
  kind: "paragraph" | "table" | "other";
  /** A paragraph's style, by the name Word shows; the default style when it names none. */
  style?: string;
  /** A numbered or bulleted paragraph's marker, as Word shows it ("1.", "(a)", "•"). */
  number?: string;
  /**
   * A paragraph's text: tabs as tabs, line breaks as "\n". What is not text stands in brackets:
   * a picture, text box, shape, chart, SmartArt graphic or equation with its handle in the body
   * (43.7) and its alt text, title or characters ("[picture o1: Logo]", "[text box o2]",
   * "[equation o3: x=2]"), "[note]" (a note's reference), "[page break]", "[column break]",
   * "[empty: Offer date]" (a content control showing its placeholder, by its title), "[object]".
   * Text deleted as a tracked change, hidden text and field codes are left out. A table: "".
   * Other: what it is.
   */
  text: string;
  /** A table's size: its rows, and its grid's columns (a merged cell spans several). */
  rows?: number;
  columns?: number;
  /**
   * Where a block in a table is: its table's handle, row and grid column, from 1; `span`, the
   * grid columns a cell merged across covers; `merged`, a cell merged with the ones below
   * (`down`) or part of the cell above (`up`, its text shown there).
   */
  cell?: { table: string; row: number; column: number; span?: number; merged?: "down" | "up" };
  /** How many tables it is inside: 0 in the body. */
  depth: number;
  /** It holds tracked changes not yet accepted or rejected (anyone's). */
  changed: boolean;
  /** A table's style, by name, and how many rows from its top repeat on each page (23.9). */
  tableStyle?: string;
  headerRows?: number;
  /**
   * A table of the body wider than its text (the page between its margins, or its `column`), by
   * how much, in points, from the widths the document gives it: no layout is needed. It runs past
   * the margin or, `narrowed`, is drawn in the text with its columns narrowed, its words and
   * figures broken where they do not fit.
   */
  wider?: { by: number; than: "page" | "column"; narrowed: boolean };
  /** How many comments are anchored in it. */
  comments: number;
  /**
   * The paragraph's own formatting, when `read` was asked for it (`formatting`): its own
   * properties (`paragraph centered, space after 6 pt`), then runs of text that have some, each
   * with what it has (`bold, 14 pt: "Total"`). The style's is not shown.
   */
  formatting?: string;
  /**
   * A header's or footer's block (`read` with `headers`), a text box's or shape's (43.7), or a
   * note's (`read` with `notes`): which story it is in.
   */
  story?: { id: string; kind: "header" | "footer" | "textBox" | "footnote" | "endnote" };
}

/**
 * @internal The handle of the paragraph holding position `pos` (in a table, the cell's), or null
 * when none does.
 */
export function paragraphHandleAt(doc: Node, handles: Handles, pos: number): string | null {
  const $pos = doc.resolve(pos);
  for (let d = $pos.depth; d > 0; d--) {
    const node = $pos.node(d);
    if (node.isTextblock) return handles.at($pos.before(d), node);
  }
  return null;
}

type Attrs = Record<string, unknown>;

const revisionOf = (node: Node) =>
  node.attrs.revision as { insertion?: unknown; deletion?: unknown } | null | undefined;
const marked = (node: Node, name: string) =>
  node.marks.some((m) => m.type.name === name && m.attrs.value !== false);
const TRACKED = ["insertion", "deletion", "formatChange"];
/**
 * Inline nodes that draw nothing: text runs on across them, for find too. Core's own list
 * (`isUnseen`, state/fields.ts). Anything else that is not text stops a match there, so it
 * shows in the text as something no document text is.
 */
const UNSEEN = new Set([
  "fieldStart",
  "fieldCode",
  "fieldSeparator",
  "fieldEnd",
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "commentReference",
  "controlStart",
  "controlEnd",
]);
const STANDS_AS: Record<string, string> = {
  noteReference: "[note]",
  // The number a note starts with (43.6): its line in a read says it.
  noteMark: "[note mark]",
  pageBreak: "[page break]",
  columnBreak: "[column break]",
};

/** A stretch of the body that does not show; `label`: what shows in its place. */
interface Hidden {
  from: number;
  to: number;
  label?: string;
  /** Its label is in a block's text already: a control over several paragraphs shows it once. */
  shown?: boolean;
}

/** What of the body does not show: field codes and controls' placeholders, in order. */
function hiddenRanges(state: EditorState): Hidden[] {
  const doc = state.doc;
  const ranges: Hidden[] = fieldsIn(doc).map((f) => ({ from: f.from, to: f.codeEnd }));
  const controls = wordContext(state)?.envelope.controls;
  if (controls)
    for (const range of controlsIn(doc)) {
      const control = Object.hasOwn(controls, range.id) ? controls[range.id] : undefined;
      if (control?.placeholder?.showing)
        ranges.push({
          from: range.contentFrom,
          to: range.contentTo,
          label: `[empty: ${control.alias ?? control.tag ?? control.kind}]`,
        });
    }
  return ranges.sort((a, b) => a.from - b.from);
}

/** What an object stands as: its kind, its handle, what it shows ("[picture o1: Logo]"). */
const tag = (kind: string, handle: string | null, label: unknown) =>
  `[${kind}${handle ? ` ${handle}` : ""}${typeof label === "string" && label.trim() ? `: ${label}` : ""}]`;
const KINDS: Record<string, string> = { picture: "picture", textBox: "text box", shape: "shape" };

/** A paragraph's text as `Block.text` has it, and what else a read says of it. */
function paragraphText(
  node: Node,
  pos: number,
  hiddenAt: (at: number) => Hidden | null,
  handles: Handles,
) {
  let text = "";
  let changed = !!revisionOf(node) || !!node.attrs.formatChange;
  let comments = 0;
  const object = (child: Node, offset: number) => handles.object(pos + 1 + offset, child);
  node.forEach((child, offset) => {
    const name = child.type.name;
    if (name === "commentReference") comments++;
    if (TRACKED.some((mark) => marked(child, mark))) changed = true;
    const hidden = hiddenAt(pos + 1 + offset);
    if (hidden) {
      // What stands for a placeholder, once; not for one deleted with its control.
      if (hidden.label && !hidden.shown && !marked(child, "deletion")) {
        text += hidden.label;
        hidden.shown = true;
      }
      return;
    }
    if (marked(child, "hidden") || marked(child, "deletion")) return;
    if (child.isText) text += child.text;
    else if (name === "tab") text += "\t";
    else if (name === "hardBreak") text += "\n";
    else if (child.type.spec.text) text += child.type.spec.text(child.attrs);
    // An equation (35.5) as its characters.
    else if (name === "equation")
      text += tag(
        "equation",
        object(child, offset),
        shortened(equationText(String(child.attrs.xml)), 200),
      );
    else if (KINDS[name])
      // Its alt text: what tells a model which picture it is (23.9's trial asked for it).
      text += tag(KINDS[name] as string, object(child, offset), shortened(child.attrs.alt));
    else if (name === "graphic") {
      // A chart or SmartArt (Phase 40): its alt text, else a chart's title.
      const kind = child.attrs.kind === "chart" ? "chart" : "SmartArt";
      const chart = child.attrs.chart as { title?: { text?: string; auto?: boolean } } | null;
      // The file's title, not Word's own ("Chart Title", a series' name).
      const title = chart?.title?.auto ? undefined : chart?.title?.text;
      const label = [child.attrs.alt, title].find((t) => typeof t === "string" && t.trim());
      text += tag(kind, object(child, offset), shortened(label));
    } else if (!UNSEEN.has(name)) text += STANDS_AS[name] ?? "[object]";
  });
  return { text, changed, comments };
}

/** A label in brackets: on one line, without brackets, at most `most` characters. */
function shortened(label: unknown, most = 60): string {
  if (typeof label !== "string") return "";
  const one = label.replace(/[\s[\]]+/g, " ").trim();
  const cut = [...one];
  return cut.length > most ? `${cut.slice(0, most - 3).join("")}…` : one;
}

/**
 * @internal
 * The body's blocks in document order, a table before its cells' blocks. A paragraph, a row or a
 * table deleted as a tracked change is left out when nothing of it would stay.
 *
 * shortcut: a paragraph whose mark is deleted but that keeps text is read as its own block,
 * where Word's final view joins it with the next (which, as there, has no number of its own);
 * upgrade if agents trip on it.
 */
export function readBlocks(state: EditorState, handles: Handles): Block[] {
  const context = wordContext(state);
  const styleNames = new Map<string, string>();
  for (const style of context?.envelope.styles ?? [])
    if (style.type === "paragraph" && !styleNames.has(style.id))
      styleNames.set(style.id, style.name ?? style.id);
  const hidden = hiddenRanges(state);
  let h = 0;
  // Asked in document order only: the ranges are walked once.
  const hiddenAt = (at: number) => {
    while (h < hidden.length && (hidden[h] as Hidden).to <= at) h++;
    const range = hidden[h];
    return range && range.from <= at ? range : null;
  };

  const wide = wideTables(state);
  const blocks: Block[] = [];
  /** Each read paragraph with its attributes, and whether the one before joins into it. */
  const paragraphs: { block: Block; attrs: Attrs; joined: boolean }[] = [];
  const add = (block: Omit<Block, "depth">, cell: Block["cell"], depth: number): Block => {
    const made: Block = { ...block, depth };
    if (cell) made.cell = cell;
    blocks.push(made);
    return made;
  };

  const walk = (parent: Node, start: number, cell: Block["cell"], depth: number) => {
    let joins = false;
    parent.forEach((node, offset, index) => {
      const pos = start + offset;
      const name = node.type.name;
      const joined = joins;
      joins = false;
      if (name === "paragraph") {
        const read = paragraphText(node, pos, hiddenAt, handles);
        // A deleted mark joins its paragraph with the next one, when that is a paragraph.
        const next = index + 1 < parent.childCount ? parent.child(index + 1) : null;
        const deleted = !!revisionOf(node)?.deletion && next?.type.name === "paragraph";
        if (deleted && !read.text) {
          joins = joined;
          return;
        }
        joins = deleted;
        const block = add(
          { handle: handles.at(pos, node), kind: "paragraph", ...read },
          cell,
          depth,
        );
        paragraphs.push({ block, attrs: node.attrs as Attrs, joined });
      } else if (name === "table") {
        // Every row deleted as a tracked change: the table is not read.
        let stays = false;
        node.forEach((row) => {
          stays ||= !revisionOf(row)?.deletion;
        });
        if (!stays) return;
        const handle = handles.at(pos, node);
        const table = add(
          { handle, kind: "table", text: "", changed: !!node.attrs.formatChange, comments: 0 },
          cell,
          depth,
        );
        let rows = 0;
        let columns = 0;
        node.forEach((row, rowOffset) => {
          if (revisionOf(row) || row.attrs.formatChange) table.changed = true;
          if (revisionOf(row)?.deletion) return;
          rows++;
          const rowStart = pos + 1 + rowOffset + 1;
          // The grid column each cell starts at: the columns the row leaves empty before its
          // first cell, the cells before it, and what they span.
          let grid = 1 + ((row.attrs.gridBefore as number | null) ?? 0);
          row.forEach((cellNode, cellOffset) => {
            if (cellNode.attrs.formatChange) table.changed = true;
            const span = (cellNode.attrs.gridSpan as number | null) ?? 1;
            const merge = cellNode.attrs.vMerge as string | null;
            const place = {
              table: handle,
              row: rows,
              column: grid,
              ...(span > 1 ? { span } : {}),
              ...(merge
                ? { merged: merge === "restart" ? ("down" as const) : ("up" as const) }
                : {}),
            };
            walk(cellNode, rowStart + cellOffset + 1, place, depth + 1);
            grid += span;
          });
          columns = Math.max(columns, grid - 1);
        });
        table.rows = rows;
        table.columns = columns;
        const styleId = node.attrs.style as string | null;
        const style = styleId
          ? (context?.envelope.styles.find((s) => s.id === styleId)?.name ?? styleId)
          : null;
        if (style) table.tableStyle = style;
        // From the top, among the rows read (a row deleted as a tracked change is not).
        let header = 0;
        let counting = true;
        node.forEach((row) => {
          if (!counting || revisionOf(row)?.deletion) return;
          if (row.attrs.header === true) header++;
          else counting = false;
        });
        if (header) table.headerRows = header;
        const over = depth ? undefined : wide.get(pos);
        if (over)
          table.wider = {
            by: over.by / 20,
            than: over.column ? "column" : "page",
            narrowed: over.narrowed,
          };
      } else {
        const text = node.type.spec.text?.(node.attrs) ?? String(node.attrs.label ?? name);
        add(
          { handle: handles.at(pos, node), kind: "other", text, changed: false, comments: 0 },
          cell,
          depth,
        );
      }
    });
  };
  walk(state.doc, 0, undefined, 0);

  if (context) {
    // As the view numbers the final text: what joins the paragraph before has no number.
    const markers = context.resolver.markers(
      paragraphs.map((p) => (p.joined ? { numbering: { id: 0 } } : p.attrs)),
    );
    paragraphs.forEach(({ block, attrs }, index) => {
      const id = context.resolver.paragraph(attrs).paragraph.style;
      if (id !== null) block.style = styleNames.get(id) ?? id;
      const marker = markers[index];
      // A bullet is a character of a symbol font, often in the private use area: one sign for all.
      const number =
        marker && (context.resolver.numberFormat(attrs) === "bullet" ? "•" : marker.text);
      if (number) block.number = number;
    });
  }
  return blocks;
}

/**
 * @internal
 * Text from a document on one line: every character that ends a line shows as ↵. For all a
 * document names that is put in a line for a model (a style, a list number, a control), as for
 * its text: none of it may start a line of its own, which would read as another block.
 */
export const oneLine = (text: string) => text.replace(/\r\n|[\n\r\u0085\u2028\u2029]/g, "↵");

const count = (n: number | undefined, what: string) => `${n} ${what}${n === 1 ? "" : "s"}`;

/**
 * Blocks as the text a model reads, a line each:
 *
 *     [b1] Title: Mutual Non-Disclosure Agreement
 *     [b2] Heading 1, 1.: Purpose
 *     [b3] Normal, changed, 2 comments: The parties wish to…
 *     [b4] table, 3 rows, 2 columns
 *     [b5]   r1 c1, Normal: Item
 *     [b7] table, 9 rows, 20 columns, wider than the page by 2.1 in
 *     [b9] not editable: w:sdt
 *
 * After the handle: where it is in a table, its style, its list number, `changed` when it holds
 * tracked changes, its comments; after the colon, its text. A line break inside a paragraph
 * shows as ↵, as does any other character that ends a line, so a block is always one line.
 */
export function formatBlocks(blocks: readonly Block[]): string {
  const line = (block: Block): string => {
    const start = `[${block.handle}] ${"  ".repeat(block.depth)}`;
    const at = block.cell;
    const where = at
      ? [
          `r${at.row} c${at.column}${at.span ? `-${at.column + at.span - 1}` : ""}`,
          ...(at.merged === "down" ? ["merged down"] : at.merged === "up" ? ["merged up"] : []),
        ]
      : [];
    const flags = [
      ...(block.changed ? ["changed"] : []),
      ...(block.comments ? [count(block.comments, "comment")] : []),
    ];
    if (block.kind === "table") {
      const size = [count(block.rows, "row"), count(block.columns, "column")];
      const look = [
        ...(block.tableStyle ? [oneLine(block.tableStyle)] : []),
        ...(block.headerRows ? [count(block.headerRows, "header row")] : []),
        ...(block.wider
          ? [
              `wider than the ${block.wider.than} by ${(block.wider.by / 72).toFixed(1)} in`,
              ...(block.wider.narrowed ? ["its columns narrowed to fit"] : []),
            ]
          : []),
      ];
      return start + [...where, "table", ...size, ...look, ...flags].join(", ");
    }
    const text = oneLine(block.text);
    if (block.kind === "other") return `${start}${[...where, "not editable"].join(", ")}: ${text}`;
    const head = [
      ...where,
      oneLine(block.style ?? "paragraph"),
      ...(block.number ? [oneLine(block.number)] : []),
    ];
    const own = block.formatting
      ? `
${" ".repeat(start.length)}  formatting: ${block.formatting}`
      : "";
    return `${start}${[...head, ...flags].join(", ")}: ${text}${own}`;
  };
  return blocks.map(line).join("\n");
}

/** The on/off run marks' names in a read. */
const EFFECT_NAMES: Record<string, string> = {
  doubleStrike: "double strike",
  caps: "all caps",
  smallCaps: "small caps",
  hidden: "hidden",
  noProof: "no proofing",
};

/** What a run's own marks make it, in words; empty for none. */
function described(marks: readonly Mark[]): string[] {
  const out: string[] = [];
  for (const mark of marks) {
    const a = mark.attrs;
    switch (mark.type.name) {
      case "bold":
      case "italic":
      case "strike":
        out.push(a.value === false ? `not ${mark.type.name}` : mark.type.name);
        break;
      case "doubleStrike":
      case "caps":
      case "smallCaps":
      case "hidden":
      case "noProof": {
        const name = EFFECT_NAMES[mark.type.name] as string;
        out.push(a.value === false ? `not ${name}` : name);
        break;
      }
      case "underline":
        out.push(
          a.style === "none"
            ? "not underlined"
            : a.style && a.style !== "single"
              ? `underlined ${a.style as string}`
              : "underlined",
        );
        break;
      case "verticalAlign":
        if (a.value) out.push(a.value as string);
        break;
      case "characterSpacing":
        if (typeof a.value === "number") out.push(`spacing ${a.value / 20} pt`);
        break;
      case "position":
        if (typeof a.value === "number") out.push(`position ${a.value / 2} pt`);
        break;
      case "lang": {
        const tags = [a.value, a.eastAsia, a.bidi].filter(Boolean);
        if (tags.length) out.push(`language ${tags.join(", ")}`);
        break;
      }
      case "font": {
        const name = a.ascii ?? a.hAnsi;
        if (name) out.push(`font ${JSON.stringify(name)}`);
        break;
      }
      case "fontSize":
        if (typeof a.value === "number") out.push(`${a.value / 2} pt`);
        break;
      case "color":
        if (a.value && a.value !== "auto") out.push(`color ${a.value as string}`);
        break;
      case "highlight":
        if (a.value && a.value !== "none") out.push(`highlight ${a.value as string}`);
        break;
      case "link":
        out.push(`link ${JSON.stringify(a.href)}`);
        break;
    }
  }
  return out;
}

/**
 * @internal
 * A paragraph's runs that have formatting of their own, as `Block.formatting` gives them; text
 * deleted as a tracked change is left out, as `read` leaves it out.
 */
export function runFormatting(paragraph: Node): string {
  const runs: { what: string; text: string }[] = [];
  paragraph.forEach((child) => {
    if (!child.isText || child.marks.some((m) => m.type.name === "deletion")) return;
    const what = described(child.marks).join(", ");
    const last = runs[runs.length - 1];
    if (last && last.what === what) last.text += child.text;
    else runs.push({ what, text: child.text as string });
  });
  return runs
    .filter((r) => r.what)
    .map(
      (r) =>
        `${r.what}: ${JSON.stringify(r.text.length > 80 ? `${r.text.slice(0, 77)}…` : r.text)}`,
    )
    .join("; ");
}

const PARAGRAPH_FLAGS = [
  ["keepNext", "keep with next"],
  ["keepLines", "keep lines together"],
  ["widowControl", "widow control"],
  ["pageBreakBefore", "page break before"],
  ["contextualSpacing", "no space between same style"],
  ["suppressLineNumbers", "no line numbers"],
  ["suppressAutoHyphens", "no hyphenation"],
] as const;

/**
 * @internal
 * A paragraph's own properties in words (alignment, spacing, indentation, line and page breaks,
 * outline level, tabs, borders, shading), as `Block.formatting` starts with them; empty when it
 * has none of its own.
 */
export function paragraphFormatting(paragraph: Node): string {
  const a = paragraph.attrs as Record<string, Record<string, unknown> | string | null>;
  const out: string[] = [];
  const own = paragraph.attrs as Record<string, unknown>;
  const align: Record<string, string> = {
    center: "centered",
    right: "right aligned",
    end: "right aligned",
    both: "justified",
    distribute: "justified",
    left: "left aligned",
    start: "left aligned",
  };
  if (typeof a.justification === "string" && align[a.justification])
    out.push(align[a.justification] as string);
  const spacing = (a.spacing ?? {}) as Record<string, unknown>;
  if (typeof spacing.line === "number") {
    const rule = spacing.lineRule ?? "auto";
    out.push(
      rule === "auto"
        ? `line spacing ${Math.round((spacing.line / 240) * 100) / 100}`
        : `line spacing ${rule === "exact" ? "exactly" : "at least"} ${spacing.line / 20} pt`,
    );
  }
  if (typeof spacing.before === "number") out.push(`space before ${spacing.before / 20} pt`);
  if (typeof spacing.after === "number") out.push(`space after ${spacing.after / 20} pt`);
  const indent = (a.indent ?? {}) as Record<string, unknown>;
  if (typeof indent.left === "number" && indent.left) out.push(`indent ${indent.left / 20} pt`);
  if (typeof indent.right === "number" && indent.right)
    out.push(`right indent ${indent.right / 20} pt`);
  if (typeof indent.firstLine === "number" && indent.firstLine)
    out.push(`first line ${indent.firstLine / 20} pt`);
  if (typeof indent.hanging === "number" && indent.hanging)
    out.push(`hanging ${indent.hanging / 20} pt`);
  for (const [key, name] of PARAGRAPH_FLAGS)
    if (typeof own[key] === "boolean") out.push(own[key] ? name : `not ${name}`);
  if (typeof own.outlineLevel === "number")
    out.push(own.outlineLevel === 9 ? "body text" : `outline level ${own.outlineLevel + 1}`);
  const tabs = own.tabs as { position: number; kind: string; leader?: string }[] | null;
  if (tabs?.length)
    out.push(
      `tabs ${tabs
        .map(
          (t) =>
            `${t.kind === "clear" ? "cleared" : t.kind} ${t.position / 20} pt${t.leader ? ` ${t.leader} leader` : ""}`,
        )
        .join(", ")}`,
    );
  const borders = own.borders as Record<string, { style: string }> | null;
  const sides = Object.entries(borders ?? {}).filter(
    ([, b]) => b.style !== "nil" && b.style !== "none",
  );
  if (sides.length)
    out.push(`borders ${sides.map(([side, b]) => `${side} ${b.style}`).join(", ")}`);
  const fill = (own.shading as { fill?: string } | null)?.fill;
  if (fill && fill !== "auto") out.push(`shading ${fill}`);
  return out.length ? `paragraph ${out.join(", ")}` : "";
}
