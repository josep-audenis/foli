/** A document as an HTML page (37.1, ADR-0020): semantic markup, no styles but alignment. */
import type { FoliDocument } from "../v3/document.js";
import {
  type Block,
  type Change,
  dropped,
  type ExportResult,
  type HtmlExportOptions,
  type Inline,
  type Link,
  type Paragraph,
  sameLink,
  type Table,
  walk,
} from "./walk.js";

const escapeHtml = (text: string) =>
  text.replace(
    /[&<>"]/g,
    (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c] ?? c,
  );

const TYPES: Readonly<Record<string, string>> = {
  lowerLetter: "a",
  upperLetter: "A",
  lowerRoman: "i",
  upperRoman: "I",
};

/**
 * The document as an HTML page: headings `h1`–`h6` (Word's outline levels), paragraphs with
 * their alignment, lists (`ul`, `ol` with their start and letter or roman type), tables (header
 * rows, merged cells), links and bookmarks, bold, italic, underline, strikethrough, superscript,
 * subscript and highlight, line breaks, pictures (`picture` gives their URLs),
 * footnotes and endnotes after the text, comments and tracked changes as `options` asks, and
 * languages (`lang`: the document's on `html`, a paragraph's or run's own where it differs).
 * `dropped` lists what the document held that the page cannot. No DOM.
 */
export function exportHtml(document: FoliDocument, options: HtmlExportOptions = {}): ExportResult {
  const walked = walk(document, options);
  const { lost } = walked;
  const noteId = (i: number) => `${walked.notes[i]?.kind ?? "footnote"}-${i + 1}`;

  const inline = (content: readonly Inline[]): string => {
    let out = "";
    let open: Link | null = null;
    for (const piece of content) {
      if (!sameLink(piece.link, open)) {
        if (open) out += "</a>";
        open = piece.link;
        if (open) out += `<a href="${escapeHtml(open.href ?? `#${open.anchor}`)}">`;
      }
      out += one(piece);
    }
    return open ? `${out}</a>` : out;
  };

  const one = (piece: Inline): string => {
    switch (piece.kind) {
      case "text": {
        let html = escapeHtml(piece.text);
        const look = piece.look;
        if (look.highlight) html = `<mark>${html}</mark>`;
        if (look.subscript) html = `<sub>${html}</sub>`;
        if (look.superscript) html = `<sup>${html}</sup>`;
        if (look.strike) html = `<s>${html}</s>`;
        if (look.underline) html = `<u>${html}</u>`;
        if (look.italic) html = `<em>${html}</em>`;
        if (look.bold) html = `<strong>${html}</strong>`;
        if (piece.lang) html = `<span lang="${escapeHtml(piece.lang)}">${html}</span>`;
        return changed(html, piece.change);
      }
      case "tab":
        return "\t";
      case "break":
        return "<br>";
      case "pageBreak":
        // A page has no place in a page of the web: the break is a line break.
        lost.add("breaks");
        return "<br>";
      case "picture":
        return `<img src="${escapeHtml(piece.src ?? "")}" alt="${escapeHtml(piece.alt)}" width="${piece.width}" height="${piece.height}">`;
      case "note": {
        const id = noteId(piece.note);
        const mark = walked.notes[piece.note]?.mark ?? "";
        return `<sup><a href="#${id}" id="${id}-ref">${escapeHtml(mark)}</a></sup>`;
      }
      case "comment":
        return `<sup><a href="#comment-${piece.comment + 1}" id="comment-${piece.comment + 1}-ref">[${piece.comment + 1}]</a></sup>`;
      case "bookmark":
        // A span: an `a` inside a link would end the link.
        return `<span id="${escapeHtml(piece.name)}"></span>`;
    }
  };

  const paragraphHtml = (p: Paragraph, prefix = ""): string => {
    const tag = p.heading ? `h${p.heading}` : "p";
    const style = p.align ? ` style="text-align: ${p.align}"` : "";
    const number = p.number ? `${escapeHtml(p.number)} ` : "";
    return `<${tag}${langAttr(p)}${style}>${prefix}${number}${inline(p.content)}</${tag}>`;
  };

  const tableHtml = (t: Table): string => {
    const head = t.rows.filter((r) => r.header);
    const body = t.rows.filter((r) => !r.header);
    const rows = (list: typeof t.rows, cellTag: string) =>
      list
        .map(
          (r) =>
            `<tr>${r.cells
              .filter((c) => !c.merged)
              .map((c) => {
                const span =
                  (c.colspan > 1 ? ` colspan="${c.colspan}"` : "") +
                  (c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : "");
                return `<${cellTag}${span}>${blocks(c.blocks)}</${cellTag}>`;
              })
              .join("")}</tr>`,
        )
        .join("\n");
    return `<table>\n${head.length ? `<thead>\n${rows(head, "th")}\n</thead>\n` : ""}<tbody>\n${rows(body, "td")}\n</tbody>\n</table>`;
  };

  const blocks = (list: readonly Block[]): string => {
    const out: string[] = [];
    // The lists open, innermost last: their text's indent and tag.
    const lists: { indent: number; tag: "ul" | "ol"; format: string; value: number }[] = [];
    const close = (to: number) => {
      while (lists.length > to) out.push(`</li></${lists.pop()?.tag}>`);
    };
    for (const block of list) {
      if (block.kind === "table") {
        close(0);
        out.push(tableHtml(block));
        continue;
      }
      const item = block.list;
      // A number a list cannot show ("1.2", "(a)", "01.") is written as the paragraph's text.
      if (!item?.simple || (item.ordered && item.format !== "decimal" && !TYPES[item.format])) {
        close(0);
        out.push(paragraphHtml(item ? { ...block, number: item.text } : block));
        continue;
      }
      const tag = item.ordered ? "ol" : "ul";
      while ((lists[lists.length - 1]?.indent ?? -1) > item.indent) close(lists.length - 1);
      const top = lists[lists.length - 1];
      // Another kind of list at the same place (bullets after numbers, letters after numbers).
      if (top && top.indent === item.indent && (top.tag !== tag || top.format !== item.format))
        close(lists.length - 1);
      const same = lists[lists.length - 1];
      const content = inline(block.content);
      if (same && same.indent === item.indent) {
        // A number that does not follow (a list restarting, another list's) is the item's own.
        const value = item.ordered && item.value !== same.value + 1 ? ` value="${item.value}"` : "";
        same.value = item.value;
        out.push(`</li><li${langAttr(block)}${value}>${content}`);
        continue;
      }
      // A list further in (or the first): its start and number type as Word's.
      const type = item.ordered && TYPES[item.format] ? ` type="${TYPES[item.format]}"` : "";
      const start = item.ordered && item.value !== 1 ? ` start="${item.value}"` : "";
      lists.push({ indent: item.indent, tag, format: item.format, value: item.value });
      out.push(`<${tag}${type}${start}><li${langAttr(block)}>${content}`);
    }
    close(0);
    return out.join("\n");
  };

  const notes = (kind: "footnote" | "endnote") => {
    const own = walked.notes.map((n, i) => ({ n, i })).filter(({ n }) => n.kind === kind);
    if (!own.length) return "";
    const entries = own.map(({ n, i }) => {
      const id = noteId(i);
      const back = `<a href="#${id}-ref">${escapeHtml(n.mark)}</a> `;
      return `<div id="${id}">\n${withPrefix(n.blocks, back)}\n</div>`;
    });
    return `\n<section class="${kind}s">\n<hr>\n${entries.join("\n")}\n</section>`;
  };

  /** Blocks with `prefix` at the start of the first paragraph (a note's or comment's mark). */
  const withPrefix = (list: readonly Block[], prefix: string): string => {
    const [first, ...rest] = list;
    if (first?.kind !== "paragraph" || first.list) return `<p>${prefix}</p>\n${blocks(list)}`;
    return [paragraphHtml(first, prefix), blocks(rest)].filter(Boolean).join("\n");
  };

  const comments = walked.comments.length
    ? `\n<section class="comments">\n<hr>\n${walked.comments
        .map((c, i) => {
          const back = `<a href="#comment-${i + 1}-ref">[${i + 1}]</a> <strong>${escapeHtml(c.author)}</strong>${c.reply !== null ? ` (${c.reply + 1})` : ""}: `;
          return `<div id="comment-${i + 1}">\n${withPrefix(c.blocks, back)}\n</div>`;
        })
        .join("\n")}\n</section>`
    : "";

  const body = blocks(walked.blocks);
  const title = options.title ?? firstHeading(walked.blocks) ?? "";
  const content = `<!DOCTYPE html>
<html${langAttr(walked)}>
<head>
<meta charset="utf-8">
<title>${escapeHtml(title)}</title>
</head>
<body>
${body}${notes("footnote")}${notes("endnote")}${comments}
</body>
</html>
`;
  return { content, dropped: dropped(lost) };
}

const langAttr = (of: { lang?: string | null }) =>
  of.lang ? ` lang="${escapeHtml(of.lang)}"` : "";

const changed = (html: string, change: Change) =>
  change === "insertion"
    ? `<ins>${html}</ins>`
    : change === "deletion"
      ? `<del>${html}</del>`
      : html;

/** The text of the first heading, or of the first paragraph with text. */
function firstHeading(blocks: readonly Block[]): string | null {
  const text = (p: Paragraph) =>
    p.content
      .map((i) => (i.kind === "text" ? i.text : ""))
      .join("")
      .trim();
  const paragraphs = blocks.filter((b): b is Paragraph => b.kind === "paragraph");
  const heading = paragraphs.find((p) => p.heading && text(p));
  return heading ? text(heading) : (paragraphs.map(text).find(Boolean) ?? null);
}
