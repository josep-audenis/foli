/**
 * Paragraph formatting and lists (23.5, 43.2): alignment, line spacing, space before and after,
 * indentation, list numbering and the Paragraph dialog's line and page breaks, outline level,
 * tabs, borders and shading of paragraphs, each through core's command for it, so every change
 * is a tracked formatting change as the editor makes it.
 */
import {
  type Alignment,
  changeIndent,
  listKindAt,
  type Node,
  type ParagraphBorders,
  type ParagraphFlags,
  setAlign,
  setIndent,
  setLineSpacing,
  setOutlineLevel,
  setParagraphBorders,
  setParagraphFlags,
  setParagraphShading,
  setParagraphSpacing,
  setTabStops,
  type TabStop,
  toggleList,
  wrapInList,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { type ListFormat, listCommand, wrongList } from "./lists.js";
import {
  type Changed,
  type Context,
  changed,
  lockedControls,
  paragraphAt,
  quote,
} from "./operations.js";
import { type Refusal, type Result, refuse } from "./result.js";
import { withUntracked } from "./untracked.js";

/** What to change of the paragraphs; what is left out stays as it is. */
export interface ParagraphFormat {
  /** left, center, right or justify. */
  align?: "left" | "center" | "right" | "justify";
  /** A multiple of single spacing (1, 1.15, 1.5, 2), or exactly or at least points; null: the style's. */
  lineSpacing?: number | { exactly: number } | { atLeast: number } | null;
  /** Space before, in points; null: the style's. */
  spaceBefore?: number | null;
  /** Space after, in points; null: the style's. */
  spaceAfter?: number | null;
  /** Half an inch in or out; in a list, a level deeper or higher. */
  indent?: "more" | "less";
  /**
   * Number the paragraphs as a list (one list for paragraphs next to each other), plain or as an
   * object says; null: none.
   */
  list?: "bullet" | "numbered" | ListFormat | null;
  /** From the first paragraph on, start the list again (at 1, or this number), or continue the one before. */
  numbering?: "restart" | "continue" | number;
  /** The left indent in points (negative: into the margin); null: the style's. */
  indentLeft?: number | null;
  /** The right indent in points (negative: into the margin); null: the style's. */
  indentRight?: number | null;
  /** The first line's indent in points, negative a hanging indent, 0 none; null: the style's. */
  firstLine?: number | null;
  keepWithNext?: boolean;
  /** Keep lines together. */
  keepLines?: boolean;
  /** Widow/Orphan control. */
  widowControl?: boolean;
  pageBreakBefore?: boolean;
  /** Don't add space between paragraphs of the same style. */
  contextualSpacing?: boolean;
  suppressLineNumbers?: boolean;
  /** Don't hyphenate. */
  noHyphenation?: boolean;
  /** Word's outline level 1 to 9; null: Body Text. */
  outlineLevel?: number | null;
  /** Tab stops in points: `clear` these (or "all"), then `set` these. */
  tabs?: {
    set?: {
      position: number;
      alignment?: TabStop["alignment"];
      leader?: NonNullable<TabStop["leader"]>;
    }[];
    clear?: number[] | "all";
  };
  /** Borders on these sides (the others none), in a style, width in points and color; null: none. */
  borders?: {
    sides: ("top" | "bottom" | "left" | "right" | "between")[];
    /** Word's line styles, as its Borders and Shading dialog lists them. */
    style?:
      | "single"
      | "dotted"
      | "dashed"
      | "dashSmallGap"
      | "dotDash"
      | "double"
      | "triple"
      | "thick"
      | "wave";
    width?: number;
    color?: string;
  } | null;
  /** The shading's fill, RRGGBB ("D9E2F3"); null: none. */
  shading?: string | null;
}

/** The values of `borders.style`, as a refusal names them. */
const BORDER_STYLES: readonly NonNullable<NonNullable<ParagraphFormat["borders"]>["style"]>[] = [
  "single",
  "dotted",
  "dashed",
  "dashSmallGap",
  "dotDash",
  "double",
  "triple",
  "thick",
  "wave",
] as const;
/** The values of `borders.sides`. */
const SIDES = ["top", "bottom", "left", "right", "between"];
/** The values of a tab stop's `alignment`. */
const TAB_ALIGNMENTS = ["left", "center", "right", "decimal", "bar"];
/** The values of a tab stop's `leader`. */
const TAB_LEADERS = ["none", "dot", "hyphen", "underscore", "heavy", "middleDot"];
/** format_paragraph's names for core's paragraph flags. */
const FLAGS: Record<string, keyof ParagraphFlags> = {
  keepWithNext: "keepNext",
  keepLines: "keepLines",
  widowControl: "widowControl",
  pageBreakBefore: "pageBreakBefore",
  contextualSpacing: "contextualSpacing",
  suppressLineNumbers: "suppressLineNumbers",
  noHyphenation: "suppressAutoHyphens",
};
const RGB = /^#?[0-9A-Fa-f]{6}$/;
const rgb = (v: string) => v.trim().replace(/^#/, "").toUpperCase();

const ALIGN: Record<string, Alignment> = {
  left: "start",
  center: "center",
  right: "end",
  justify: "justify",
};
const KEYS = new Set([
  "align",
  "lineSpacing",
  "spaceBefore",
  "spaceAfter",
  "indent",
  "list",
  "numbering",
  "indentLeft",
  "indentRight",
  "firstLine",
  ...Object.keys(FLAGS),
  "outlineLevel",
  "tabs",
  "borders",
  "shading",
]);
const points = (v: unknown) => v === null || (typeof v === "number" && v >= 0 && v <= 1584);
const signed = (v: unknown) => v === null || (typeof v === "number" && v >= -1584 && v <= 1584);
const isObject = (v: unknown): v is Record<string, unknown> =>
  !!v && typeof v === "object" && !Array.isArray(v);

/** Why `lineSpacing`, `tabs` or `borders` cannot be applied as given, or null. */
function wrongParts(f: Record<string, unknown>): string | null {
  const line = f.lineSpacing;
  if (line !== undefined && line !== null) {
    const pt = isObject(line) ? (line.exactly ?? line.atLeast) : undefined;
    const ok = isObject(line)
      ? Object.keys(line).length === 1 && typeof pt === "number" && pt > 0 && pt <= 1584
      : typeof line === "number" && line >= 0.25 && line <= 132;
    if (!ok) return LINE;
  }
  if (f.tabs !== undefined) {
    const t = f.tabs;
    if (
      !isObject(t) ||
      !Object.keys(t).length ||
      Object.keys(t).some((k) => k !== "set" && k !== "clear")
    )
      return TABS;
    if (Array.isArray(t.set) && t.set.length > MAX_TABS) return TOO_MANY_TABS;
    if (
      t.set !== undefined &&
      !(
        Array.isArray(t.set) &&
        t.set.every(
          (s) =>
            isObject(s) &&
            Object.keys(s).every((k) => ["position", "alignment", "leader"].includes(k)) &&
            signed(s.position) &&
            s.position !== null &&
            (s.alignment === undefined || TAB_ALIGNMENTS.includes(s.alignment as string)) &&
            (s.leader === undefined || TAB_LEADERS.includes(s.leader as string)),
        )
      )
    )
      return TABS;
    if (
      t.clear !== undefined &&
      t.clear !== "all" &&
      !(Array.isArray(t.clear) && t.clear.every((p) => typeof p === "number" && Number.isFinite(p)))
    )
      return TABS;
  }
  const b = f.borders;
  if (b !== undefined && b !== null) {
    if (
      !isObject(b) ||
      Object.keys(b).some((k) => !["sides", "style", "width", "color"].includes(k)) ||
      !Array.isArray(b.sides) ||
      !b.sides.length ||
      !b.sides.every((s) => SIDES.includes(s)) ||
      (b.style !== undefined && !BORDER_STYLES.includes(b.style as never)) ||
      (b.width !== undefined &&
        !(typeof b.width === "number" && b.width >= 0.25 && b.width <= 6)) ||
      (b.color !== undefined && !(typeof b.color === "string" && RGB.test(b.color)))
    )
      return `borders is { "sides": [${SIDES.map((s) => `"${s}"`).join(", ")}], "style": ${BORDER_STYLES.join(" | ")}, "width": points 0.25 to 6, "color": RRGGBB }, or null to take them off.`;
  }
  return null;
}
/** Word's limit of tab stops in a paragraph (core's `setTabStops` takes no more). */
const MAX_TABS = 64;
const TOO_MANY_TABS = `A paragraph would have more than ${MAX_TABS} tab stops (Word's limit), its own stops counted: nothing was changed.`;
const LINE =
  'lineSpacing is a multiple of single spacing (1, 1.15, 1.5, 2; at least 0.25), { "exactly": points } or { "atLeast": points }, or null.';
const TABS =
  'tabs is { "set": [{ "position": points, "alignment": left | center | right | decimal | bar, "leader": none | dot | hyphen | underscore | heavy | middleDot }], "clear": [points] or "all" }.';

/** Why `format` cannot be applied as given, or null. */
function wrong(format: unknown): string | null {
  if (!format || typeof format !== "object" || Array.isArray(format))
    return 'format is an object of what to change: { "align": "center", "spaceAfter": 6 }.';
  const f = format as Record<string, unknown>;
  const keys = Object.keys(f);
  if (!keys.length) return "format names nothing to change.";
  const unknown = keys.find((k) => !KEYS.has(k));
  if (unknown) return `format has no ${quote(unknown)}: it takes ${[...KEYS].join(", ")}.`;
  if (f.align !== undefined && !Object.hasOwn(ALIGN, String(f.align)))
    return "align is left, center, right or justify.";
  const part = wrongParts(f);
  if (part) return part;
  for (const k of ["indentLeft", "indentRight"])
    if (f[k] !== undefined && !signed(f[k])) return `${k} is in points, -1584 to 1584, or null.`;
  if (f.firstLine !== undefined && !signed(f.firstLine))
    return "firstLine is in points, -1584 to 1584 (negative: a hanging indent), or null.";
  for (const k of Object.keys(FLAGS))
    if (f[k] !== undefined && typeof f[k] !== "boolean") return `${k} is true or false.`;
  if (
    f.outlineLevel !== undefined &&
    f.outlineLevel !== null &&
    !(
      Number.isInteger(f.outlineLevel) &&
      (f.outlineLevel as number) >= 1 &&
      (f.outlineLevel as number) <= 9
    )
  )
    return "outlineLevel is 1 to 9, or null for Body Text.";
  if (
    f.shading !== undefined &&
    f.shading !== null &&
    !(typeof f.shading === "string" && RGB.test(f.shading))
  )
    return 'shading is a fill color as RRGGBB ("D9E2F3"), or null to take it off.';
  if (f.spaceBefore !== undefined && !points(f.spaceBefore))
    return "spaceBefore is in points, 0 to 1584, or null.";
  if (f.spaceAfter !== undefined && !points(f.spaceAfter))
    return "spaceAfter is in points, 0 to 1584, or null.";
  if (f.indent !== undefined && f.indent !== "more" && f.indent !== "less")
    return 'indent is "more" or "less".';
  return wrongList(f);
}

/** setIndent's change for `format`'s indents, or null when it gives none. */
function indentOf(format: ParagraphFormat): Parameters<typeof setIndent>[0] | null {
  const out: Parameters<typeof setIndent>[0] = {};
  if (format.indentLeft !== undefined) out.left = format.indentLeft;
  if (format.indentRight !== undefined) out.right = format.indentRight;
  const first = format.firstLine;
  if (first === null) Object.assign(out, { firstLine: null, hanging: null });
  else if (first !== undefined)
    Object.assign(out, first < 0 ? { hanging: -first } : { firstLine: first });
  return Object.keys(out).length ? out : null;
}

/** Whether a paragraph would get more tab stops than Word takes, counted as `setTabStops` does. */
function tooManyTabs(
  context: Context,
  targets: readonly { node: Node }[],
  tabs: NonNullable<ParagraphFormat["tabs"]>,
): boolean {
  const resolver = wordContext(context.editor.state)?.resolver;
  const twips = (pt: number) => Math.round(pt * 20);
  return targets.some(({ node }) => {
    const shown =
      tabs.clear === "all" ? [] : (resolver?.paragraph(node.attrs).paragraph.tabs ?? []);
    const stops = new Set(shown.map((t) => t.position));
    if (Array.isArray(tabs.clear)) for (const pt of tabs.clear) stops.delete(twips(pt));
    for (const s of tabs.set ?? []) stops.add(twips(s.position));
    return stops.size > MAX_TABS;
  });
}

/** The borders `format` gives, as Word's Borders and Shading dialog writes them. */
function bordersOf(borders: ParagraphFormat["borders"]): ParagraphBorders | null {
  if (!borders) return null;
  const line = {
    style: borders.style ?? "single",
    size: Math.round((borders.width ?? 0.5) * 8),
    space: 1,
    color: borders.color ? rgb(borders.color) : "auto",
  };
  // Word's dialog: four points from the text at the sides, one above and below.
  return Object.fromEntries(
    borders.sides.map((side) => [
      side,
      side === "left" || side === "right" ? { ...line, space: 4 } : line,
    ]),
  );
}

/** Paragraphs next to each other, as runs: one list for each run. */
function runsOf(targets: { pos: number; node: Node }[]): { from: number; to: number }[][] {
  const runs: { from: number; to: number }[][] = [];
  let last: { pos: number; node: Node } | null = null;
  for (const t of [...targets].sort((a, b) => a.pos - b.pos)) {
    const range = { from: t.pos + 1, to: t.pos + t.node.nodeSize - 1 };
    if (last && last.pos + last.node.nodeSize === t.pos) runs[runs.length - 1]?.push(range);
    else runs.push([range]);
    last = t;
  }
  return runs;
}

/** @internal */
export function formatParagraphs(
  context: Context,
  handles: string | readonly string[],
  format: ParagraphFormat,
): Result<Changed> {
  const { editor } = context;
  const why = wrong(format);
  if (why) return refuse("invalid", why);
  const list = typeof handles === "string" ? [handles] : handles;
  if (!Array.isArray(list) || !list.length || list.some((h) => typeof h !== "string"))
    return refuse("invalid", 'handles is a paragraph\'s handle, or a list of them: ["b4", "b5"].');
  const targets: { pos: number; node: Node }[] = [];
  for (const handle of new Set(list)) {
    const target: Refusal | { pos: number; node: Node } = paragraphAt(
      context,
      handle,
      "paragraphs are formatted",
    );
    if ("ok" in target) return target;
    // A locked control refuses an edit of any paragraph in it, and with it the whole run's.
    const locked = lockedControls(context, target.pos, target.node)[0];
    if (locked)
      return refuse(
        "read-only",
        `Block ${handle} is in the locked content control ${quote(locked)}: its formatting cannot be changed. Nothing was changed.`,
      );
    targets.push(target);
  }
  // Before any change: core's setTabStops does nothing past the limit, which would leave the rest.
  if (format.tabs && tooManyTabs(context, targets, format.tabs))
    return refuse("refused", TOO_MANY_TABS);
  const start = editor.state;
  const before = start.doc;
  // No step here moves positions: each run as it comes.
  const was = new Map(targets.map((t) => [t.pos, t.node]));
  const untracked = new Set<string>();
  for (const run of runsOf(targets)) {
    const first = run[0] as { from: number };
    const last = run[run.length - 1] as { to: number };
    const select = () => editor.select(first.from, last.to);
    if (format.align !== undefined) {
      select();
      editor.run(setAlign(ALIGN[format.align] as Alignment));
    }
    const line = format.lineSpacing;
    if (line !== undefined) {
      select();
      editor.run(
        line === null || typeof line === "number"
          ? setLineSpacing(line)
          : "exactly" in line
            ? setLineSpacing(line.exactly, "exact")
            : setLineSpacing(line.atLeast, "atLeast"),
      );
    }
    const indent = indentOf(format);
    if (indent) {
      select();
      editor.run(setIndent(indent));
    }
    const flags: ParagraphFlags = {};
    for (const [name, key] of Object.entries(FLAGS)) {
      const value = format[name as keyof ParagraphFormat];
      if (typeof value === "boolean") flags[key] = value;
    }
    if (Object.keys(flags).length) {
      select();
      editor.run(setParagraphFlags(flags));
    }
    if (format.outlineLevel !== undefined) {
      select();
      editor.run(setOutlineLevel(format.outlineLevel === null ? null : format.outlineLevel - 1));
    }
    if (format.tabs) {
      select();
      const { set, clear } = format.tabs;
      editor.run(
        setTabStops({
          ...(set ? { set: set.map((s) => ({ alignment: "left", ...s })) } : {}),
          ...(clear === undefined ? {} : { clear }),
        }),
      );
    }
    if (format.borders !== undefined) {
      select();
      editor.run(setParagraphBorders(bordersOf(format.borders)));
    }
    if (format.shading !== undefined) {
      select();
      editor.run(
        setParagraphShading(
          format.shading === null
            ? null
            : { pattern: "clear", color: "auto", fill: rgb(format.shading) },
        ),
      );
    }
    if (format.spaceBefore !== undefined || format.spaceAfter !== undefined) {
      select();
      editor.run(
        setParagraphSpacing({
          ...(format.spaceBefore === undefined ? {} : { before: format.spaceBefore }),
          ...(format.spaceAfter === undefined ? {} : { after: format.spaceAfter }),
        }),
      );
    }
    const own = typeof format.list === "object" && format.list;
    if (format.list !== undefined && !own) {
      select();
      const now = listKindAt(editor.state);
      if (format.list === null) {
        // Paragraph by paragraph: a run in two lists, or partly numbered, reads as no list.
        for (const range of run) {
          editor.select(range.from, range.to);
          const kind = listKindAt(editor.state);
          if (kind) editor.run(toggleList(kind));
        }
      } else {
        const kind = format.list === "bullet" ? "bulletList" : "orderedList";
        if (now !== kind) editor.run(wrapInList(kind));
      }
    }
    // Where it starts last: of the list just made, if one was.
    for (const change of [own && { list: own }, { numbering: format.numbering }]) {
      if (!change) continue;
      select();
      const said = listCommand(context, change, start);
      if (said && typeof said === "object") return said;
      if (said) untracked.add(said);
    }
    if (format.indent !== undefined) {
      select();
      editor.run(changeIndent(format.indent === "more" ? 1 : -1));
    }
  }
  const handlesNow = [...new Set(list)];
  if (editor.state.doc === before && !untracked.size) {
    const read = changed(context, handlesNow);
    return {
      ok: true,
      blocks: read.blocks,
      text: `Nothing changed: the paragraphs already are so.\n${read.text}`,
    };
  }
  // Paragraphs a command left as they were (an indent past what the list defines, less of none).
  const same = [...new Set(list)].filter((h) => {
    const found = context.handles.resolve(h);
    return found && was.get(found.pos) === found.node;
  });
  const read = changed(context, handlesNow);
  const text =
    same.length && !untracked.size
      ? `${read.text}\n(unchanged, already so or no further to go: ${same.join(", ")})`
      : read.text;
  return withUntracked({ ok: true as const, blocks: read.blocks, text }, [...untracked]);
}
