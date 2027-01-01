/**
 * Word's Check Accessibility (56.6): what in a document keeps some people from reading it, found
 * by looking at the tree alone, and the fixes that one press can make. In the body, and in the
 * headers, footers, notes and text boxes.
 */
import type { MarkJSON, Node, TextNode } from "../model/index.js";
import type { CellFormat } from "../v3/resolve.js";
import { themedColor } from "../v3/themecolor.js";
import { named } from "./change.js";
import { MARKERS } from "./compare.js";
import { chainCommands } from "./dialogs.js";
import type { Editor } from "./editor.js";
import { headingLevel } from "./fieldupdate.js";
import { setPictureAlt } from "./pictures.js";
import { setDocumentProperties } from "./properties.js";
import { type Selection, TextSelection } from "./selection.js";
import type { Command, EditorState } from "./state.js";
import { toggleHeaderRow } from "./tablecommands.js";
import { type Story, storyBody, type WordContext, wordContext } from "./word.js";
import { HIGHLIGHT_HEX, setStyleNamed, setWordTextColor } from "./wordformat.js";

/** What is wrong: each is explained by the one who shows it. */
export type AccessibilityIssueKind =
  /** A picture, shape or chart without alt text, not marked decorative. */
  | "altText"
  /** A table whose first row is not a header row (repeated on each page). */
  | "tableHeader"
  /** A table with merged cells. */
  | "mergedCells"
  /** A heading two levels or more below the one before it. */
  | "skippedHeading"
  /** Text too close in color to what is behind it. */
  | "contrast"
  /** A link whose text does not say where it goes ("click here"). */
  | "linkText"
  /** The document has no title. */
  | "title"
  /** Text in no language: a screen reader has to guess how to say it. */
  | "language";

/** Word's three: content some people cannot read, can hardly read, could read more easily. */
export type AccessibilitySeverity = "error" | "warning" | "tip";

export interface AccessibilityIssue {
  readonly kind: AccessibilityIssueKind;
  readonly severity: AccessibilitySeverity;
  /** The story it is in; null: the body. */
  readonly story: string | null;
  readonly part: "body" | Story["kind"];
  /** Where it is, in its part's own tree (`title`: 0, the whole document's). */
  readonly from: number;
  readonly to: number;
  /** The text it is about, or that the table starts with; at most 80 characters. */
  readonly text: string;
  /** What lacks alt text. */
  readonly object?: "picture" | "shape" | "chart" | "smartArt";
  /** A skipped heading's level, and the one that would follow. */
  readonly level?: number;
  readonly expected?: number;
  /** Weak contrast: the two colors (`RRGGBB`) and their ratio, 1 to 21. */
  readonly color?: string;
  readonly background?: string;
  readonly ratio?: number;
}

const SEVERITY: Readonly<Record<AccessibilityIssueKind, AccessibilitySeverity>> = {
  altText: "error",
  tableHeader: "error",
  contrast: "warning",
  mergedCells: "warning",
  skippedHeading: "tip",
  linkText: "tip",
  title: "tip",
  language: "tip",
};
const PARTS: readonly Story["kind"][] = ["textBox", "footnote", "endnote", "header", "footer"];
const EXCERPT = 80;

/** Link texts that say nothing away from their sentence, as `plain` leaves them. */
const SAY_NOTHING: ReadonlySet<string> = new Set(
  (
    "here|click here|click|link|this link|this|more|read more|learn more|more information|details|" +
    "aquí|haz clic aquí|haga clic aquí|clic aquí|pulse aquí|enlace|este enlace|más|leer más|más información|" +
    "aquest enllaç|enllaç|fes clic aquí|feu clic aquí|més|llegeix més|més informació|" +
    "hier|hier klicken|klicken sie hier|dieser link|mehr|mehr lesen|weiterlesen|mehr erfahren|weitere informationen|" +
    "ici|cliquez ici|cliquer ici|lien|ce lien|plus|lire la suite|en savoir plus|plus d'informations|" +
    "qui|clicca qui|fai clic qui|collegamento|questo link|altro|leggi di più|leggi tutto|maggiori informazioni|" +
    "aqui|clique aqui|ligação|este link|mais|ler mais|leia mais|saiba mais|mais informações"
  ).split("|"),
);
const plain = (text: string) =>
  text
    .normalize("NFC")
    .toLowerCase()
    .replace(/’/g, "'")
    .replace(/[^\p{L}\p{N}' ]+/gu, " ")
    .replace(/\s+/g, " ")
    .trim();

/** The contrast of two colors (WCAG's), `RRGGBB`: 1 to 21. */
export function contrastRatio(a: string, b: string): number {
  const light = (color: string) => {
    const [r, g, blue] = [0, 2, 4].map((i) => {
      const c = Number.parseInt(color.slice(i, i + 2), 16) / 255;
      return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
    }) as [number, number, number];
    return 0.2126 * r + 0.7152 * g + 0.0722 * blue + 0.05;
  };
  const [x, y] = [light(a), light(b)];
  return Math.max(x, y) / Math.min(x, y);
}

const isGone = (node: Node) =>
  node.marks.some((m) => m.type.name === "deletion") ||
  !!(node.attrs.revision as { deletion?: unknown } | null | undefined)?.deletion;

/** A color's `RRGGBB`; undefined for none and Automatic. */
const hex = (value: unknown): string | undefined =>
  typeof value === "string" && /^[0-9a-f]{6}$/i.test(value) ? value.toUpperCase() : undefined;

/** What a text box or shape draws behind its text; null: not one color. */
interface Box {
  readonly background: string | null | undefined;
  readonly color: string | undefined;
}

/**
 * Everything of the document that Word's Check Accessibility would name, the body's first, each
 * part's in reading order. Deleted text (tracked) and hidden text are left out. Works through the
 * whole document: for when it is asked for, not for each key. From a story's editor too.
 *
 * Text in Automatic color is taken as readable (Word draws it black or white), and so is text over
 * a picture or a gradient, whose color is not one.
 */
export function checkAccessibility(state: EditorState): AccessibilityIssue[] {
  const body = storyBody(state)?.state ?? state;
  const word = wordContext(body);
  if (!word) return [];
  const boxes = new Map<string, Box>();
  const { theme, settings, properties } = word.envelope;
  const out: AccessibilityIssue[] = [];
  const page = settings?.background;
  const paper =
    hex(
      themedColor(
        page?.color,
        { color: page?.themeColor, tint: page?.themeTint, shade: page?.themeShade },
        theme,
      ),
    ) ?? "FFFFFF";
  if (!properties?.title?.trim())
    out.push({
      kind: "title",
      severity: SEVERITY.title,
      story: null,
      part: "body",
      from: 0,
      to: 0,
      text: "",
    });
  const seen = { heading: 0, language: false };
  checkTree(
    out,
    word,
    body.doc,
    null,
    "body",
    { background: paper, color: undefined },
    boxes,
    seen,
  );
  const stories = [...word.stories];
  // A box in a header is met before its own text is read: the boxes last but for what is in them.
  const order = [...PARTS.filter((part) => part !== "textBox"), "textBox"];
  const found = new Map<string, AccessibilityIssue[]>();
  for (const part of order)
    for (const [id, { kind, doc }] of stories) {
      if (kind !== part) continue;
      const own: AccessibilityIssue[] = [];
      const box = boxes.get(id);
      const look = {
        background: box?.background === undefined ? paper : box.background,
        color: box?.color,
      };
      checkTree(own, word, doc, id, kind, look, boxes, seen);
      found.set(id, own);
    }
  for (const part of PARTS)
    for (const [id, own] of found) if (word.stories.get(id)?.kind === part) out.push(...own);
  return out;
}

function checkTree(
  out: AccessibilityIssue[],
  word: WordContext,
  tree: Node,
  story: string | null,
  part: AccessibilityIssue["part"],
  look: Box,
  boxes: Map<string, Box>,
  seen: { heading: number; language: boolean },
): void {
  const { resolver } = word;
  const { theme } = word.envelope;
  const add = (
    kind: AccessibilityIssueKind,
    from: number,
    to: number,
    text: string,
    more: Partial<AccessibilityIssue> = {},
  ) => {
    const short = [
      ...text
        .replace(/\s+/g, " ")
        .trim()
        .slice(0, EXCERPT * 2),
    ];
    const excerpt =
      short.length > EXCERPT ? `${short.slice(0, EXCERPT).join("")}…` : short.join("");
    out.push({ kind, severity: SEVERITY[kind], story, part, from, to, text: excerpt, ...more });
  };

  const drawn = (node: Node, pos: number) => {
    const { alt, decorative, fillTheme, gradient, textColorTheme } = node.attrs;
    const name = node.type.name;
    const box = node.attrs.story as string | null | undefined;
    if ((name === "textBox" || name === "shape") && box)
      boxes.set(box, {
        background: gradient
          ? null
          : hex(themedColor(node.attrs.fill as string | null, fillTheme ?? {}, theme)),
        color: hex(themedColor(node.attrs.textColor as string | null, textColorTheme ?? {}, theme)),
      });
    // A box's text says what it is.
    const object =
      name === "picture"
        ? "picture"
        : name === "shape" && !box
          ? "shape"
          : name === "graphic"
            ? (node.attrs.kind as "chart" | "smartArt")
            : null;
    if (object && !decorative && !String(alt ?? "").trim())
      add("altText", pos, pos + node.nodeSize, String(node.attrs.title ?? ""), { object });
  };

  const paragraph = (
    node: Node,
    pos: number,
    cell: CellFormat | undefined,
    behind: string | null,
  ) => {
    const { paragraph: format, run: base } = resolver.paragraph(node.attrs, cell);
    const ground = hex(format.shading?.fill) ?? behind;
    let shown = "";
    let link: { key: string; from: number; to: number; text: string } | null = null;
    const closeLink = () => {
      const text = link && plain(link.text);
      if (link && (!text || SAY_NOTHING.has(text))) add("linkText", link.from, link.to, link.text);
      link = null;
    };
    let weak: { from: number; to: number; text: string; color: string; ground: string } | null =
      null;
    const closeWeak = () => {
      if (weak)
        add("contrast", weak.from, weak.to, weak.text, {
          color: weak.color,
          background: weak.ground,
          ratio: contrastRatio(weak.color, weak.ground),
        });
      weak = null;
    };
    node.forEach((child, offset) => {
      if (isGone(child)) return;
      const at = pos + 1 + offset;
      const end = at + child.nodeSize;
      if (!child.isText) drawn(child, at);
      // A comment's or a bookmark's end in a link does not end it.
      if (MARKERS.has(child.type.name)) return;
      const target = child.marks.find((m) => m.type.name === "link");
      const key = target ? JSON.stringify([target.attrs.href, target.attrs.anchor]) : "";
      if (link && link.key !== key) closeLink();
      // What is not text in a link (a picture, a tab) says what it says: no empty link.
      const text = child.isText ? ((child as TextNode).text as string) : target ? "x" : "";
      if (target) {
        if (link) Object.assign(link, { to: end, text: link.text + text });
        else link = { key, from: at, to: end, text };
      }
      if (!child.isText) return;
      const run = resolver.run(
        base,
        child.marks.map((m) => ({ type: m.type.name, attrs: m.attrs }) as MarkJSON),
      );
      if (run.hidden) return;
      shown += text;
      if (!text.trim()) return;
      if (!run.lang?.value && !seen.language) {
        seen.language = true;
        add("language", at, end, text);
      }
      // A control's placeholder is gone once it is filled in.
      if (child.marks.some((m) => m.attrs.id === "PlaceholderText")) {
        closeWeak();
        return;
      }
      const color = hex(run.color) ?? look.color;
      const highlight = run.highlight ? hex(HIGHLIGHT_HEX[run.highlight]?.slice(1)) : undefined;
      const under = highlight ?? hex(run.shading) ?? ground;
      const size = (run.size ?? 20) / 2;
      const needed = size >= 18 || (size >= 14 && run.bold) ? 3 : 4.5;
      if (!color || !under || contrastRatio(color, under) >= needed) {
        closeWeak();
        return;
      }
      if (weak && weak.to === at && weak.color === color && weak.ground === under)
        Object.assign(weak, { to: end, text: weak.text + text });
      else {
        closeWeak();
        weak = { from: at, to: end, text, color, ground: under };
      }
    });
    closeLink();
    closeWeak();
    if (part !== "body" || !shown.trim()) return;
    const level = headingLevel(word, node);
    if (level === null) return;
    if (seen.heading && level > seen.heading + 1)
      add("skippedHeading", pos + 1, pos + 1 + node.content.size, shown, {
        level,
        expected: seen.heading + 1,
      });
    seen.heading = level;
  };

  const blocks = (
    parent: Node,
    start: number,
    cell: CellFormat | undefined,
    behind: string | null,
  ) => {
    parent.forEach((node, offset) => {
      const pos = start + offset;
      if (node.isTextblock) paragraph(node, pos, cell, behind);
      else if (node.type.name === "table") table(node, pos, behind);
      else if (!node.isLeaf) blocks(node, pos + 1, cell, behind);
    });
  };

  const table = (node: Node, pos: number, behind: string | null) => {
    let rows = 0;
    let cells = 0;
    let merged = false;
    let header = false;
    let text = "";
    const from = out.length;
    node.forEach((row, offset, r) => {
      if (isGone(row)) return;
      if (!rows++) header = row.attrs.header === true;
      cells = Math.max(cells, row.childCount);
      row.forEach((cell, at, c) => {
        merged ||=
          ((cell.attrs.gridSpan as number | null) ?? 1) > 1 || cell.attrs.vMerge === "continue";
        if (text.length < EXCERPT) text += ` ${cell.textContent.slice(0, EXCERPT)}`;
        const format = resolver.cell(node.attrs, row.attrs, cell.attrs, {
          row: r,
          rows: node.childCount,
          cell: c,
          cells: row.childCount,
        });
        // The table's start, a row's and the cell's.
        const inside = pos + 1 + offset + 1 + at + 1;
        blocks(cell, inside, format, hex(format.shading) ?? behind);
      });
    });
    // One row or one column has nothing to head: it places what is in it.
    const own = out.splice(from);
    if (rows > 1 && cells > 1 && !header) add("tableHeader", pos, pos + node.nodeSize, text);
    if (merged) add("mergedCells", pos, pos + node.nodeSize, text);
    out.push(...own);
  };

  blocks(tree, 0, undefined, look.background ?? null);
}

/** What the person gives for a fix that needs words. */
export interface AccessibilityFix {
  /** The alt text. */
  alt?: string;
  /** Nothing to say: a screen reader passes it by. */
  decorative?: boolean;
  /** The document's title. */
  title?: string;
}

/** What the undo list calls each fix; the other kinds have none. */
const NAMES: Partial<Record<AccessibilityIssueKind, string>> = {
  altText: "Alt text",
  tableHeader: "Header row",
  skippedHeading: "Style",
  contrast: "Font color",
  title: "Title",
};

/** The selection stays where it is through a chain of commands. */
const keepSelection: Command = (state, dispatch) => {
  dispatch?.(state.tr.setSelection(state.selection));
  return true;
};
const selecting =
  (select: (state: EditorState) => Selection): Command =>
  (state, dispatch) => {
    dispatch?.(state.tr.setSelection(select(state)));
    return true;
  };

/** What fixes `issue` in the tree it is in. */
function fixOf(issue: AccessibilityIssue, fix: AccessibilityFix): Command {
  const { kind, from, to } = issue;
  const on = (select: (state: EditorState) => Selection, command: Command) =>
    chainCommands([keepSelection, selecting(select), command]);
  const caret = (state: EditorState) => TextSelection.create(state.doc, from);
  switch (kind) {
    case "altText":
      return setPictureAlt(from, fix.decorative ? "" : (fix.alt ?? ""), !!fix.decorative);
    case "title":
      return setDocumentProperties({ title: fix.title ?? null });
    case "tableHeader":
      return on((state) => {
        // The first row left: one that is deleted (tracked) is still in the tree.
        const table = state.doc.nodeAt(from) as Node;
        let at = from + 1;
        let r = 0;
        for (; isGone(table.child(r)); r++) at += table.child(r).nodeSize;
        // A paragraph of its first cell's own (one ends it): not one of a table in that cell.
        const cell = table.child(r).child(0);
        let inside = at + 2;
        for (let k = 0; k < cell.childCount && !cell.child(k).isTextblock; k++)
          inside += cell.child(k).nodeSize;
        return TextSelection.near(state.doc.resolve(inside));
      }, toggleHeaderRow);
    case "skippedHeading":
      return on(caret, setStyleNamed(`heading ${issue.expected}`));
    case "contrast": {
      const behind = issue.background as string;
      const black = contrastRatio("000000", behind) >= contrastRatio("FFFFFF", behind);
      return on(
        (state) => TextSelection.create(state.doc, from, to),
        setWordTextColor(black ? "#000000" : "#ffffff"),
      );
    }
    default:
      return () => false;
  }
}

/**
 * Fixes `issue` as `checkAccessibility` found it in `editor`'s document as it is now: alt text
 * (`fix.alt`, or `fix.decorative`), the document's title (`fix.title`), a table's first row as its
 * header row, a heading at the level that follows, text in black or white. One undo step, a
 * tracked change where Word tracks it. False when it is not there any more, when the document's
 * protection refuses it, and for what takes a person: merged cells, a link's text, a language.
 */
export function fixAccessibility(
  editor: Editor,
  issue: AccessibilityIssue,
  fix: AccessibilityFix = {},
): boolean {
  const same = (other: AccessibilityIssue) => JSON.stringify(other) === JSON.stringify(issue);
  if (!NAMES[issue.kind] || !checkAccessibility(editor.state).some(same)) return false;
  const body = storyBody(editor.state);
  const own = issue.story === null ? (body ?? editor) : body ? null : editor.story(issue.story);
  const name = NAMES[issue.kind] as string;
  return own?.run(named(name, fixOf(issue, fix), { repeat: false })) ?? false;
}
