/**
 * A document read as the few things HTML, Markdown and plain text can hold (37.1, ADR-0020):
 * headings, paragraphs, lists, tables, links, pictures, notes and comments, with the run looks
 * those formats have. What the walk leaves out is recorded in `lost`; each writer adds what its
 * own format cannot hold. No DOM.
 */
import type { Mark, Node } from "../model/index.js";
import { isSafeHref } from "../schema.js";
import { equationText } from "../state/find.js";
import { noteNumbers } from "../state/notes.js";
import { htmlLang } from "../state/wordformat.js";
import {
  type FoliDocument,
  parseContent,
  parseDocument,
  type ResourceJSON,
} from "../v3/document.js";
import type { ParseOptions } from "../v3/extensions.js";
import { formatNumber, type ListMarker, Resolver, type RunFormat } from "../v3/resolve.js";

/** What an export left out because its format cannot hold it, or the options said so. */
export type ExportLoss =
  /** The look the format has no way to show: fonts, sizes, colors, borders, shading… */
  | "formatting"
  /** Headers and footers (and what they hold, a watermark included). */
  | "headersFooters"
  /** Pictures without a URL to show them from (`picture`), or every picture (plain text). */
  | "pictures"
  /** Where floating pictures, text boxes and shapes sit, and shapes' drawings: their text is kept. */
  | "drawings"
  /** Equations, written as their characters. */
  | "equations"
  /** Comments (shown only with `comments: true`; every comment's thread and state). */
  | "comments"
  /** Tracked changes, shown as `changes` says: who made them and when. */
  | "trackedChanges"
  /** Fields' codes (their results are kept as text). */
  | "fields"
  /** Content controls' properties (their content is kept). */
  | "contentControls"
  /** Page and column breaks. */
  | "breaks"
  /** Bookmarks, and links to them. */
  | "bookmarks"
  /** Link targets: unsafe ones (`javascript:`…) everywhere, every one in plain text. */
  | "links"
  /** Merged cells, nested tables and cells' several paragraphs, as the format can't hold them. */
  | "tableLayout"
  /** Hidden text (Word's Hidden font effect). */
  | "hiddenText"
  /** Content Foli keeps as Word wrote it without modelling it (charts, SmartArt…): its text is kept. */
  | "unsupported"
  /** The app's custom nodes (ADR-0008): their text is kept. */
  | "custom";

/** Whether two pieces are in the same link. @internal */
export const sameLink = (a: Link | null, b: Link | null): boolean =>
  a === b || (!!a && !!b && a.href === b.href && a.anchor === b.anchor);

/** The order `dropped` lists losses in. */
const LOSSES: readonly ExportLoss[] = [
  "formatting",
  "headersFooters",
  "pictures",
  "drawings",
  "equations",
  "comments",
  "trackedChanges",
  "fields",
  "contentControls",
  "breaks",
  "bookmarks",
  "links",
  "tableLayout",
  "hiddenText",
  "unsupported",
  "custom",
];

export interface ExportOptions extends ParseOptions {
  /**
   * Tracked changes: `"final"` (default) as if all were accepted, `"original"` as if all were
   * rejected.
   */
  changes?: "final" | "original" | undefined;
  /** The comments, listed after the text with a reference where each is (default: left out). */
  comments?: boolean | undefined;
  /**
   * The URL a picture is shown from (`key` in the document's `resources`): the app's, or a
   * `data:` URL. Undefined: the resource's own `url` or `data`; null or "": none (the picture is
   * left out). A `.docx`'s images have neither of their own (`packageImages` in `@folijs/docx`).
   */
  picture?: ((key: string, resource: ResourceJSON) => string | null | undefined) | undefined;
}

export interface HtmlExportOptions extends Omit<ExportOptions, "changes"> {
  /** As `ExportOptions.changes`, or `"shown"`: insertions in `<ins>`, deletions in `<del>`. */
  changes?: "final" | "original" | "shown" | undefined;
  /** The page's `<title>`; default: the first heading's text. */
  title?: string | undefined;
}

/** An export's text and what it left out. */
export interface ExportResult {
  content: string;
  /** What the document held that the export left out, in a fixed order; empty when nothing. */
  dropped: ExportLoss[];
}

/** @internal */
export interface Look {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  superscript: boolean;
  subscript: boolean;
  highlight: boolean;
}

/** @internal */
export interface Link {
  href: string | null;
  anchor: string | null;
}

/** @internal */
export type Inline =
  | {
      kind: "text";
      text: string;
      look: Look;
      link: Link | null;
      change: Change;
      /** Its language where it is not its paragraph's (`htmlLang`). */
      lang?: string;
    }
  | { kind: "break"; link: Link | null }
  | { kind: "pageBreak"; link: Link | null }
  | { kind: "tab"; link: Link | null }
  | {
      kind: "picture";
      src: string | null;
      alt: string;
      /** CSS px. */
      width: number;
      height: number;
      link: Link | null;
    }
  /** A note's reference: `note` is its index in `Walked.notes`. */
  | { kind: "note"; note: number; link: Link | null }
  /** A comment's reference: `comment` is its index in `Walked.comments`. */
  | { kind: "comment"; comment: number; link: Link | null }
  | { kind: "bookmark"; name: string; link: Link | null };

/** @internal */
export type Change = "insertion" | "deletion" | null;

/** @internal */
export interface ListItem {
  level: number;
  /** The text's indent (twips): lists nest by it, as they look, whatever their definitions. */
  indent: number;
  ordered: boolean;
  /**
   * Whether the marker is what a list numbers by itself: a bullet, or the number and a period
   * ("3.", "c.", "iv."). Otherwise ("1.2", "(a)") the formats write it as text.
   */
  simple: boolean;
  /** The level's counter here. */
  value: number;
  /** The level's number format (`decimal`, `lowerRoman`…). */
  format: string;
  /** The marker as Word shows it, Symbol and Wingdings bullets as Unicode. */
  text: string;
  suffix: ListMarker["suffix"];
}

/** @internal */
export interface Paragraph {
  kind: "paragraph";
  /** 1–6 (Word's outline levels 1–9, past 6 as 6); 0 for body text. */
  heading: number;
  align: "center" | "right" | "justify" | null;
  list: ListItem | null;
  /** A numbered heading's number ("1.2"), written before its text. */
  number: string | null;
  content: Inline[];
  /** Its language (its style's) where it is not the document's (`htmlLang`). */
  lang?: string;
}

/** @internal */
export interface Cell {
  colspan: number;
  rowspan: number;
  /** Covered by the cell above's vertical merge: drawn by that cell. */
  merged: boolean;
  blocks: Block[];
}

/** @internal */
export interface Table {
  kind: "table";
  rows: { header: boolean; cells: Cell[] }[];
  /** The grid's column count. */
  columns: number;
}

/** @internal */
export type Block = Paragraph | Table;

/** @internal */
export interface Note {
  kind: "footnote" | "endnote";
  /** What its reference shows. */
  mark: string;
  blocks: Block[];
}

/** @internal */
export interface CommentEntry {
  author: string;
  date: string | null;
  /** The comment it answers (an index in `Walked.comments`), or null. */
  reply: number | null;
  blocks: Block[];
}

/** @internal */
export interface Walked {
  /** The document's language (`htmlLang` of its body text's). */
  lang: string | null;
  blocks: Block[];
  notes: Note[];
  comments: CommentEntry[];
  lost: Set<ExportLoss>;
}

/** Symbol and Wingdings bullets (`w:lvlText`, private-use code points) as Unicode. */
export const SYMBOL_BULLETS: Readonly<Record<string, string>> = {
  "": "•", // Symbol: bullet
  "": "▪", // Wingdings: small black square
  "": "◻", // Wingdings: white medium square
  "": "●", // Wingdings: black circle
  "": "■", // Wingdings: black square
  "": "❑", // Wingdings: shadowed white square
  "": "◆", // Wingdings: black diamond
  "": "❖", // Wingdings: black diamond minus white X
  "": "➢", // Wingdings: arrowhead
  "": "✓", // Wingdings: check mark
};

const EMU_PER_PX = 9525;

/** Inline nodes that mark a place, holding no content of their own. */
const MARKERS = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "fieldStart",
  "fieldSeparator",
  "fieldEnd",
  "controlStart",
  "controlEnd",
]);

/** Run looks the formats can hold, and those beyond them: compared with body text. */
const lostLook = (run: RunFormat, base: RunFormat): boolean =>
  run.font.ascii !== base.font.ascii ||
  run.size !== base.size ||
  run.color !== base.color ||
  run.shading !== base.shading ||
  run.caps !== base.caps ||
  run.smallCaps !== base.smallCaps ||
  run.doubleStrike !== base.doubleStrike ||
  run.characterSpacing !== base.characterSpacing ||
  run.position !== base.position ||
  (run.underline !== null && run.underline !== "single" && run.underline !== "none");

/**
 * The text a piece of verbatim WordprocessingML shows: its runs' text, a line per paragraph.
 * @internal
 */
export function xmlText(xml: string): string {
  return (
    xml
      // Markup compatibility: the Choice is read, its Fallback is the same content again.
      .replace(/<(?:[\w.-]+:)?Fallback(?:\s[^>]*)?>[\s\S]*?<\/(?:[\w.-]+:)?Fallback>/g, "")
      .replace(/<(?:[\w.-]+:)?(?:br|cr)(?:\s[^>]*)?\/>/g, "\n")
      .replace(/<(?:[\w.-]+:)?(?:instrText|delText)(?:\s[^>]*)?>[^<]*</g, "<")
      .replace(/<(?:[\w.-]+:)?tab(?:\s[^>]*)?\/>/g, "\t")
      .replace(/<\/(?:[\w.-]+:)?p>/g, "\n")
      .replace(/<[^>]*>/g, "")
      .replace(/&(lt|gt|amp|quot|apos|#[0-9]+|#x[0-9a-fA-F]+);/g, (_, e: string) => {
        if (e[0] !== "#") return { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" }[e] ?? "";
        const code =
          e[1] === "x" ? Number.parseInt(e.slice(2), 16) : Number.parseInt(e.slice(1), 10);
        return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
      })
      .replace(/\n+$/, "")
  );
}

const markOf = (marks: readonly Mark[], name: string) => marks.find((m) => m.type.name === name);

/**
 * Reads `input` (any saved version: validated as `parseDocument` does) into blocks. `shown`:
 * tracked changes kept and marked, else `changes` decides what is left.
 * @internal
 */
export function walk(input: FoliDocument, options: HtmlExportOptions): Walked {
  const parseOptions = options.extensions ? { extensions: options.extensions } : {};
  const document = parseDocument(input, parseOptions);
  const doc = parseContent(document.content, parseOptions);
  const resolver = new Resolver(document);
  const base = resolver.paragraph({}).run;
  const documentLang = htmlLang(base.lang);
  const changes = options.changes ?? "final";
  const lost = new Set<ExportLoss>();
  const notes: Note[] = [];
  const noteIndex = new Map<string, number>();
  const comments: CommentEntry[] = [];
  const commentIndex = new Map<number, number>();
  const stories = document.stories ?? {};
  const resources = document.resources ?? {};
  const numbers = new Map(
    noteNumbers(doc, document, { hideDeleted: changes === "final" }).map((n) => [n.story, n]),
  );
  // As rejected, a kind's kept notes take its numbers in order: the inserted ones count none.
  // shortcut: numbers restarting per section or page are taken in document order; renumber per section if a document needs it.
  const numbered = { footnote: [] as string[], endnote: [] as string[] };
  for (const n of numbers.values()) if (!n.customMark) numbered[n.kind].push(n.text);
  const kept = { footnote: 0, endnote: 0 };

  // List markers are counted over every paragraph of the body in order, tables' included.
  const paragraphs: Node[] = [];
  doc.descendants((node) => {
    if (node.type.name !== "paragraph") return true;
    if (!goneParagraph(node)) paragraphs.push(node);
    return false;
  });
  const markers = new Map<Node, ListMarker>();
  resolver.markers(paragraphs.map((p) => p.attrs)).forEach((m, i) => {
    const p = paragraphs[i];
    if (m && p) markers.set(p, m);
  });

  /** Whether a node is out of the version shown (deleted, as `changes` says). */
  function gone(marks: readonly Mark[]): boolean {
    return (
      (changes === "final" && !!markOf(marks, "deletion")) ||
      (changes === "original" && !!markOf(marks, "insertion"))
    );
  }
  /** A paragraph whose mark and content are all out of the version shown: no paragraph there. */
  function goneParagraph(node: Node): boolean {
    const revision = node.attrs.revision as { insertion?: unknown; deletion?: unknown } | null;
    const mark =
      changes === "final"
        ? revision?.deletion
        : changes === "original"
          ? revision?.insertion
          : null;
    if (!mark) return false;
    let all = true;
    node.forEach((child) => {
      // Bookmarks, comment ranges and field parts are no text of their own.
      if (!gone(child.marks) && !MARKERS.has(child.type.name)) all = false;
    });
    return all;
  }
  const changeOf = (marks: readonly Mark[]): Change => {
    if (markOf(marks, "insertion") || markOf(marks, "deletion")) lost.add("trackedChanges");
    if (changes !== "shown") return null;
    return markOf(marks, "deletion") ? "deletion" : markOf(marks, "insertion") ? "insertion" : null;
  };
  const linkOf = (marks: readonly Mark[]): Link | null => {
    const link = markOf(marks, "link");
    if (!link) return null;
    const href = link.attrs.href as string | null;
    const anchor = link.attrs.anchor as string | null;
    if (href !== null && !isSafeHref(href)) {
      lost.add("links");
      return null;
    }
    return href === null && anchor === null ? null : { href, anchor };
  };
  const pictureSrc = (key: string): string | null => {
    const resource = Object.hasOwn(resources, key) ? resources[key] : undefined;
    if (!resource) return null;
    const given = options.picture?.(key, resource);
    const src = given === undefined ? (resource.url ?? resource.data ?? null) : given || null;
    // An app's URL as a resource's would be checked: an image `data:` URL, `blob:` or a safe link.
    // No space or control character: a Markdown destination or an attribute must not end in it.
    // biome-ignore lint/suspicious/noControlCharactersInRegex: matching control characters is the point.
    if (!src || /[\s\u0000-\u001f\u007f]/.test(src)) return null;
    return /^(?:data:image\/|blob:)/i.test(src) || isSafeHref(src) ? src : null;
  };

  const storyBlocks = (id: string | null | undefined): Block[] => {
    const story = id && Object.hasOwn(stories, id) ? stories[id] : undefined;
    return story ? blocksOf(parseContent(story.content, parseOptions)) : [];
  };

  function blocksOf(container: Node): Block[] {
    const out: Block[] = [];
    container.forEach((node) => {
      if (node.attrs.controls) lost.add("contentControls");
      const name = node.type.name;
      if (name === "paragraph") paragraph(node, out);
      else if (name === "table") table(node, out);
      else if (name === "opaqueBlock") {
        lost.add("unsupported");
        for (const line of xmlText(String(node.attrs.xml)).split("\n")) out.push(plain(line, base));
      } else {
        lost.add("custom");
        const text = node.type.spec.text?.(node.attrs) ?? "";
        if (text) out.push(plain(text, base));
      }
    });
    return out;
  }

  function plain(text: string, run: RunFormat): Paragraph {
    return {
      kind: "paragraph",
      heading: 0,
      align: null,
      list: null,
      number: null,
      content: text
        ? [{ kind: "text", text, look: lookOf(run, run, false), link: null, change: null }]
        : [],
    };
  }

  function lookOf(
    shown: RunFormat,
    paragraphRun: RunFormat,
    heading: boolean,
    linked = false,
  ): Look {
    // A link's own color and underline (Word's Hyperlink style) are the link's.
    const run = linked ? { ...shown, color: base.color, underline: null } : shown;
    if (lostLook(run, base) && !(heading && !lostLook(run, paragraphRun))) lost.add("formatting");
    return {
      // A heading's own bold and italic are the heading's.
      bold: run.bold && !(heading && paragraphRun.bold),
      italic: run.italic && !(heading && paragraphRun.italic),
      underline: run.underline !== null && run.underline !== "none",
      strike: run.strike || run.doubleStrike,
      superscript: run.verticalAlign === "superscript",
      subscript: run.verticalAlign === "subscript",
      highlight: run.highlight !== null && run.highlight !== "none",
    };
  }

  function paragraph(node: Node, out: Block[]): void {
    const { paragraph: format, run: paragraphRun } = resolver.paragraph(node.attrs);
    const level = format.outlineLevel;
    const heading = level !== null && level >= 0 && level < 9 ? Math.min(level + 1, 6) : 0;
    const marker = markers.get(node);
    if (format.borders || format.shading) lost.add("formatting");
    const justification = format.justification;
    const align =
      justification === "center"
        ? "center"
        : justification === "right" || justification === "end"
          ? "right"
          : justification === "both" || justification === "distribute"
            ? "justify"
            : null;
    const shownMarker = marker && [...marker.text].map((c) => SYMBOL_BULLETS[c] ?? c).join("");
    const block: Paragraph = {
      kind: "paragraph",
      heading,
      align,
      list:
        marker && !heading
          ? {
              level: marker.level,
              indent: format.indent.left,
              ordered: marker.format !== "bullet" && marker.format !== "none",
              simple:
                marker.format === "bullet" ||
                marker.text === `${formatNumber(marker.value, marker.format)}.`,
              value: marker.value,
              format: marker.format,
              text: shownMarker ?? "",
              suffix: marker.suffix,
            }
          : null,
      number: marker && heading && shownMarker ? shownMarker : null,
      content: [],
    };
    const paragraphLang = htmlLang(paragraphRun.lang);
    if (paragraphLang && paragraphLang !== documentLang) block.lang = paragraphLang;
    const after: Block[] = [];
    /** A note with a custom mark, waiting for the text that is its mark. */
    let custom: Note | null = null;
    // Fields being read: whether each is still in its code (before its separator).
    const fields: boolean[] = [];
    node.forEach((child) => {
      const name = child.type.name;
      if (name === "fieldStart") {
        lost.add("fields");
        fields.push(true);
        return;
      }
      if (name === "fieldSeparator") {
        if (fields.length) fields[fields.length - 1] = false;
        return;
      }
      if (name === "fieldEnd") {
        fields.pop();
        return;
      }
      if (fields.includes(true) || name === "fieldCode") return;
      if (markOf(child.marks, "insertion") || markOf(child.marks, "deletion"))
        lost.add("trackedChanges");
      if (gone(child.marks)) return;
      // A custom note mark (`w:customMarkFollows`) is the text after the reference.
      let text = child.text ?? "";
      if (custom && child.isText) {
        // Its first characters (Word allows ten), the rest the body's.
        const mark = /^\S{1,10}/u.exec(text)?.[0] ?? "";
        if (mark) custom.mark = mark;
        custom = null;
        text = text.slice(mark.length);
        if (!text) return;
      }
      const link = linkOf(child.marks);
      const content = block.content;
      if (child.isText) {
        const run = resolver.run(
          paragraphRun,
          child.marks.map((m) => m.toJSON()),
        );
        if (run.hidden) {
          lost.add("hiddenText");
          return;
        }
        const lang = htmlLang(run.lang, text);
        const piece = {
          kind: "text" as const,
          text,
          look: lookOf(run, paragraphRun, heading > 0, link !== null),
          link,
          change: changeOf(child.marks),
          ...(lang && lang !== paragraphLang ? { lang } : {}),
        };
        const last = content[content.length - 1];
        // Runs that differ only in what the format cannot show are one run.
        if (
          last?.kind === "text" &&
          last.change === piece.change &&
          last.lang === piece.lang &&
          JSON.stringify([last.look, last.link]) === JSON.stringify([piece.look, piece.link])
        )
          last.text += piece.text;
        else content.push(piece);
        return;
      }
      changeOf(child.marks);
      switch (name) {
        case "tab":
          content.push({ kind: "tab", link });
          break;
        case "hardBreak":
          content.push({ kind: "break", link });
          break;
        case "pageBreak":
        case "columnBreak":
          if (name === "columnBreak") lost.add("breaks");
          content.push({ kind: "pageBreak", link });
          break;
        case "bookmarkStart": {
          const bookmark = String(child.attrs.name);
          // Word's own (where the last edit was): not one a reader made.
          if (bookmark !== "_GoBack") content.push({ kind: "bookmark", name: bookmark, link });
          break;
        }
        case "commentReference": {
          const id = child.attrs.id as number;
          if (!options.comments) {
            lost.add("comments");
            break;
          }
          const index = comment(id);
          if (index !== null) content.push({ kind: "comment", comment: index, link: null });
          break;
        }
        case "noteReference": {
          const story = String(child.attrs.story);
          let index = noteIndex.get(story);
          if (index === undefined) {
            index = notes.length;
            noteIndex.set(story, index);
            const kind = story.startsWith("endnote:") ? "endnote" : "footnote";
            const number = numbers.get(story);
            const mark = number?.customMark
              ? "*"
              : changes === "original"
                ? (numbered[kind][kept[kind]++] ?? "*")
                : number?.text || "*";
            const note: Note = { kind, mark, blocks: storyBlocks(story) };
            notes.push(note);
            if (number?.customMark) custom = note;
          }
          // Never inside a link: a reference is a link of its own.
          content.push({ kind: "note", note: index, link: null });
          break;
        }
        case "picture": {
          const src = pictureSrc(String(child.attrs.resource));
          if (child.attrs.float) lost.add("drawings");
          if (!src) {
            lost.add("pictures");
            break;
          }
          content.push({
            kind: "picture",
            src,
            alt: child.attrs.decorative ? "" : String(child.attrs.alt ?? ""),
            width: Math.round((child.attrs.width as number) / EMU_PER_PX),
            height: Math.round((child.attrs.height as number) / EMU_PER_PX),
            link,
          });
          break;
        }
        case "graphic":
          // A chart or SmartArt (Phase 40): a drawing these formats do not hold.
          lost.add("drawings");
          break;
        case "textBox":
        case "shape":
          // The text goes after the paragraph the box is anchored in, as it reads.
          lost.add("drawings");
          after.push(...storyBlocks(child.attrs.story as string | null));
          break;
        case "equation": {
          lost.add("equations");
          const text = equationText(String(child.attrs.xml), changes === "final");
          if (text)
            content.push({
              kind: "text",
              text,
              look: lookOf(base, base, false),
              link,
              change: null,
            });
          break;
        }
        case "opaqueInline": {
          lost.add("unsupported");
          const text = xmlText(String(child.attrs.xml)).replace(/\n/g, " ");
          if (text)
            content.push({
              kind: "text",
              text,
              look: lookOf(base, base, false),
              link,
              change: null,
            });
          break;
        }
        case "controlStart":
        case "controlEnd":
          lost.add("contentControls");
          break;
        case "bookmarkEnd":
        case "commentStart":
        case "commentEnd":
        case "noteMark":
          break;
        default: {
          // The app's own inline nodes, by the text they stand for.
          lost.add("custom");
          const text = child.type.spec.text?.(child.attrs) ?? "";
          if (text)
            content.push({
              kind: "text",
              text,
              look: lookOf(base, base, false),
              link,
              change: null,
            });
        }
      }
    });
    if (goneParagraph(node)) lost.add("trackedChanges");
    else out.push(block);
    out.push(...after);
  }

  function table(node: Node, out: Block[]): void {
    const rows: Table["rows"] = [];
    // Where each kept row's cells start in the grid, to find what a vertical merge covers.
    const starts: Map<number, Cell & { restart: boolean }>[] = [];
    let columns = (node.attrs.grid as number[]).length;
    let heading = true;
    node.forEach((row) => {
      const revision = row.attrs.revision as { insertion?: unknown; deletion?: unknown } | null;
      if (revision) lost.add("trackedChanges");
      if (
        (changes === "final" && revision?.deletion) ||
        (changes === "original" && revision?.insertion)
      )
        return;
      let column = (row.attrs.gridBefore as number | null) ?? 0;
      const cells: Cell[] = [];
      // The grid columns a row leaves empty before and after its cells keep their place.
      const space = (colspan: number): Cell => ({ colspan, rowspan: 1, merged: false, blocks: [] });
      if (column) cells.push(space(column));
      const placed = new Map<number, Cell & { restart: boolean }>();
      row.forEach((cell) => {
        const colspan = Math.max(1, (cell.attrs.gridSpan as number | null) ?? 1);
        const vMerge = cell.attrs.vMerge as string | null;
        const entry = {
          colspan,
          rowspan: 1,
          merged: vMerge === "continue",
          restart: vMerge === "restart",
          blocks: vMerge === "continue" ? [] : blocksOf(cell),
        };
        if (entry.merged) {
          // The cell above (merged or starting the merge) at this column takes this row too.
          let above: (Cell & { restart: boolean }) | undefined;
          for (let r = starts.length - 1; r >= 0 && !above; r--) {
            const there = starts[r]?.get(column);
            if (!there) break;
            if (!there.merged) above = there;
          }
          if (above) above.rowspan++;
          else entry.merged = false;
        }
        placed.set(column, entry);
        cells.push(entry);
        column += colspan;
      });
      const gridAfter = (row.attrs.gridAfter as number | null) ?? 0;
      if (gridAfter) cells.push(space(gridAfter));
      columns = Math.max(columns, column + gridAfter);
      starts.push(placed);
      const header = heading && row.attrs.header === true;
      heading = header;
      rows.push({ header, cells });
    });
    if (rows.length) out.push({ kind: "table", rows, columns });
  }

  function comment(id: number): number | null {
    const known = commentIndex.get(id);
    if (known !== undefined) return known;
    const found = document.comments.find((c) => c.id === id);
    if (!found) return null;
    const add = (c: (typeof document.comments)[number], reply: number | null): number => {
      const index = comments.length;
      commentIndex.set(c.id, index);
      comments.push({
        author: c.author,
        date: c.date ?? null,
        reply,
        blocks: blocksOf(parseContent({ type: "doc", content: c.content }, parseOptions)),
      });
      // Its replies after it, in the order the file has them.
      for (const r of document.comments)
        if (r.parent === c.id && !commentIndex.has(r.id)) add(r, index);
      return index;
    };
    return add(found, null);
  }

  const blocks = blocksOf(doc);
  // Headers and footers holding anything: none of the formats has pages to put them on.
  for (const story of Object.values(stories))
    if ((story.kind === "header" || story.kind === "footer") && hasContent(story.content))
      lost.add("headersFooters");
  if (!options.comments && document.comments.length) lost.add("comments");
  return { lang: documentLang, blocks, notes, comments, lost };
}

/** Whether a story holds any text or object. */
function hasContent(json: { content?: unknown[] }): boolean {
  return (json.content ?? []).some((block) => {
    const b = block as { type?: string; content?: unknown[] };
    return b.type === "paragraph" ? !!b.content?.length : hasContent(b as { content?: unknown[] });
  });
}

/** The losses in their fixed order. @internal */
export const dropped = (lost: ReadonlySet<ExportLoss>): ExportLoss[] =>
  LOSSES.filter((l) => lost.has(l));
