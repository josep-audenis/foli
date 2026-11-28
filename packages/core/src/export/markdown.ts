/**
 * A document as Markdown (37.1, ADR-0020): CommonMark with GitHub's tables, strikethrough and
 * footnotes, and no raw HTML, so it can be shown with HTML turned off.
 */
import type { FoliDocument } from "../v3/document.js";
import {
  type Block,
  dropped,
  type ExportOptions,
  type ExportResult,
  type Inline,
  type Link,
  type Paragraph,
  sameLink,
  type Table,
  walk,
} from "./walk.js";

/** Characters with a meaning in Markdown's inline syntax, escaped wherever they are. */
const escapeText = (text: string) => text.replace(/[\\`*_[\]<>|~#&!]/g, "\\$&");

/** A line that would start a block (a list, a quote, a heading's underline): its marker escaped. */
const escapeLineStart = (line: string) =>
  line.replace(/^(\s*)([-+=>]|\d+(?=[.)]))/, (_, space: string, mark: string) =>
    /\d/.test(mark) ? `${space}${mark}\\` : `${space}\\${mark}`,
  );

/** A link's or an image's destination, in angle brackets (spaces and parentheses allowed). */
const destination = (url: string) =>
  `<${url.replace(
    // biome-ignore lint/suspicious/noControlCharactersInRegex: matching control characters is the point.
    /[\s\u0000-\u001f\u007f<>\\]/g,
    (c) => `%${c.charCodeAt(0).toString(16).toUpperCase().padStart(2, "0")}`,
  )}>`;

type Delimiter = "**" | "*" | "~~";
/** What a delimiter beside punctuation must not touch to count (CommonMark's flanking rules). */
const WORD = /[\p{L}\p{N}]/u;
const PUNCTUATION = /[\p{P}\p{S}]/u;

/**
 * The document as Markdown: headings (`#`, Word's outline levels 1–6), paragraphs, lists
 * (`-` and numbered, nested by level), tables (GitHub's, the first row as the header), links,
 * bold, italic, strikethrough, line breaks, pictures (`picture` gives their URLs), footnotes
 * and endnotes (`[^1]`) and, with `comments`, comments as notes too. `dropped` lists what the
 * document held that Markdown cannot: alignment, underline, superscript, subscript and
 * highlight among the formatting.
 */
export function exportMarkdown(document: FoliDocument, options: ExportOptions = {}): ExportResult {
  const walked = walk(document, options);
  const { lost } = walked;
  const noteLabel = (i: number) => `${walked.notes[i]?.kind === "endnote" ? "e" : ""}${i + 1}`;

  /** Inline content; `line`: line breaks as spaces (a heading, a table's cell). */
  const inline = (content: readonly Inline[], line = false): string => {
    let out = "";
    let open: Link | null = null;
    let group: Inline[] = [];
    const flush = () => {
      const text = emphasis(group, line);
      if (open) {
        const target = open.href ?? null;
        if (target) out += `[${text}](${destination(target)})`;
        else {
          // A link to a bookmark: Markdown has no bookmarks to go to.
          lost.add("bookmarks");
          out += text;
        }
      } else out += text;
      group = [];
    };
    for (const piece of content) {
      if (!sameLink(piece.link, open)) {
        flush();
        open = piece.link;
      }
      group.push(piece);
    }
    flush();
    return out;
  };

  /**
   * Runs with their emphasis as CommonMark reads it: delimiters nested, kept off spaces, closed
   * before anything that is not text (a break, a note's reference), and left out where a run's
   * edge is punctuation against a letter (`a**(b)**c` is no emphasis).
   */
  const emphasis = (content: readonly Inline[], line: boolean): string => {
    let out = "";
    const open: Delimiter[] = [];
    let pending = "";
    const closeTo = (keep: ReadonlySet<Delimiter>) => {
      const at = open.findIndex((d) => !keep.has(d));
      if (at < 0) return;
      while (open.length > at) out += open.pop();
    };
    content.forEach((piece, index) => {
      if (piece.kind !== "text") {
        closeTo(new Set());
        out += pending + atom(piece, line);
        pending = "";
        return;
      }
      const { look } = piece;
      if (look.underline || look.superscript || look.subscript || look.highlight)
        lost.add("formatting");
      let wanted = new Set<Delimiter>();
      if (look.bold) wanted.add("**");
      if (look.italic) wanted.add("*");
      if (look.strike) wanted.add("~~");
      const text = piece.text.replace(/\t/g, " ");
      const core = text.trim();
      if (!core) {
        pending += text;
        return;
      }
      const lead = text.slice(0, text.indexOf(core));
      const trail = text.slice(text.indexOf(core) + core.length);
      const next = content[index + 1];
      const before = lead || pending ? " " : (out.at(-1) ?? " ");
      const after = trail ? " " : next?.kind === "text" ? (next.text[0] ?? " ") : " ";
      if (
        wanted.size &&
        ((PUNCTUATION.test(core[0] ?? "") && WORD.test(before)) ||
          (PUNCTUATION.test(core.at(-1) ?? "") && WORD.test(after)))
      ) {
        wanted = new Set();
        lost.add("formatting");
      }
      closeTo(wanted);
      out += pending + lead;
      for (const d of ["**", "*", "~~"] as const)
        if (wanted.has(d) && !open.includes(d)) {
          open.push(d);
          out += d;
        }
      out += escapeText(core);
      pending = trail;
    });
    closeTo(new Set());
    return out + pending;
  };

  const atom = (piece: Exclude<Inline, { kind: "text" }>, line: boolean): string => {
    switch (piece.kind) {
      case "tab":
        return " ";
      case "break":
        return line ? " " : "\\\n";
      case "pageBreak":
        lost.add("breaks");
        return line ? " " : "\\\n";
      case "picture":
        return `![${escapeText(piece.alt)}](${destination(piece.src ?? "")})`;
      case "note":
        return `[^${noteLabel(piece.note)}]`;
      case "comment":
        return `[^c${piece.comment + 1}]`;
      case "bookmark":
        lost.add("bookmarks");
        return "";
    }
  };

  const paragraph = (p: Paragraph): string => {
    if (p.align) lost.add("formatting");
    const number = p.number ? `${escapeText(p.number)} ` : "";
    if (p.heading) return `${"#".repeat(p.heading)} ${number}${inline(p.content, true)}`.trimEnd();
    // Leading spaces would make an indented code block: a paragraph's indent is not Markdown's.
    // A break at the end shows nothing (and a backslash there would be text).
    const text = (number + inline(p.content)).replace(/^[ \t]+/, "").replace(/(?:\\\n)+$/, "");
    return text.split("\n").map(escapeLineStart).join("\n");
  };

  /** A cell's blocks on one line: Markdown's cells hold one line of inline content. */
  const cellText = (list: readonly Block[]): string => {
    const parts: string[] = [];
    for (const b of list) {
      if (b.kind === "table") {
        lost.add("tableLayout");
        parts.push(...b.rows.flatMap((r) => r.cells.map((c) => cellText(c.blocks))));
      } else {
        const number = b.list?.text ?? b.number;
        parts.push(`${number ? `${escapeText(number)} ` : ""}${inline(b.content, true)}`);
      }
    }
    if (parts.length > 1) lost.add("tableLayout");
    return parts.filter(Boolean).join(" ").trim();
  };

  const table = (t: Table): string => {
    const lines = t.rows.map((r) => {
      const cells: string[] = [];
      for (const c of r.cells) {
        if (c.merged || c.colspan > 1 || c.rowspan > 1) lost.add("tableLayout");
        cells.push(c.merged ? "" : cellText(c.blocks));
        for (let i = 1; i < c.colspan; i++) cells.push("");
      }
      while (cells.length < t.columns) cells.push("");
      return `| ${cells.join(" | ")} |`;
    });
    // The first row is the header (GitHub's tables need one): a table without one gets it anyway.
    lines.splice(1, 0, `|${" --- |".repeat(t.columns)}`);
    return lines.join("\n");
  };

  const blocks = (list: readonly Block[]): string => {
    const out: string[] = [];
    /** The open lists: their indent, the text's column under their markers, their last item. */
    let indents: {
      indent: number;
      width: number;
      ordered: boolean;
      value: number;
      delimiter: "." | ")";
    }[] = [];
    let items: string[] = [];
    const endList = () => {
      if (items.length) out.push(items.join("\n"));
      items = [];
      indents = [];
    };
    for (const block of list) {
      if (block.kind === "table") {
        endList();
        out.push(table(block));
        continue;
      }
      const item = block.list;
      // Markdown numbers lists in decimal only: another number ("1.2", "(a)", "iv.") is text.
      if (!item?.simple || (item.ordered && item.format !== "decimal")) {
        endList();
        out.push(paragraph(item ? { ...block, list: null, number: item.text } : block));
        continue;
      }
      while ((indents[indents.length - 1]?.indent ?? -1) > item.indent) indents.pop();
      const same = indents[indents.length - 1]?.indent === item.indent ? indents.pop() : undefined;
      // Another list where one was (a bullet after a number, a number that does not follow):
      // a blank line, and for numbers the other delimiter, so Markdown starts a new list.
      const fresh =
        !!same &&
        (same.ordered !== item.ordered || (item.ordered && item.value !== same.value + 1));
      let delimiter: "." | ")" = same?.delimiter ?? ".";
      if (fresh && item.ordered && same?.ordered) delimiter = delimiter === "." ? ")" : ".";
      // A list numbered from other than 1 cannot start right under a line of text.
      if ((fresh || (!same && item.ordered && item.value !== 1)) && items.length) items.push("");
      const pad = indents[indents.length - 1]?.width ?? 0;
      const marker = item.ordered ? `${item.value}${delimiter}` : "-";
      const [first = "", ...rest] = paragraph({ ...block, list: null }).split("\n");
      const under = " ".repeat(pad + marker.length + 1);
      items.push(
        [`${" ".repeat(pad)}${marker} ${first}`, ...rest.map((l) => under + l)]
          .join("\n")
          .trimEnd(),
      );
      indents.push({
        indent: item.indent,
        width: pad + marker.length + 1,
        ordered: item.ordered,
        value: item.value,
        delimiter,
      });
    }
    endList();
    // Empty paragraphs (Word's spacing) are no Markdown block.
    return out.filter(Boolean).join("\n\n");
  };

  /** A note's or comment's definition: its first paragraph after the label, the rest indented. */
  const definition = (label: string, list: readonly Block[], before = "") => {
    const text = blocks(list);
    const [first = "", ...rest] = text.split("\n");
    return [`[^${label}]: ${before}${first}`, ...rest.map((l) => (l ? `    ${l}` : l))].join("\n");
  };

  const parts = [blocks(walked.blocks)];
  const notes = walked.notes.map((n, i) => definition(noteLabel(i), n.blocks));
  const comments = walked.comments.map((c, i) =>
    definition(
      `c${i + 1}`,
      c.blocks,
      `**${escapeText(c.author)}**${c.reply !== null ? ` ([^c${c.reply + 1}])` : ""}: `,
    ),
  );
  if (notes.length) parts.push(notes.join("\n\n"));
  if (comments.length) parts.push(comments.join("\n\n"));
  const content = `${parts.filter(Boolean).join("\n\n")}\n`;
  return { content, dropped: dropped(lost) };
}
