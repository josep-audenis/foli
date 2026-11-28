/** A document as plain text (37.1, ADR-0020), as Word's Plain Text save writes it. */
import type { FoliDocument } from "../v3/document.js";
import { type Block, dropped, type ExportOptions, type ExportResult, walk } from "./walk.js";

/**
 * The document as plain text: a line per paragraph (a line break starts another), list numbers
 * and bullets as Word shows them, a table's cells parted by tabs and its rows by lines,
 * footnotes and endnotes (`[1]` where each is) and, with `comments`, comments after the text.
 * `dropped` lists what the document held beyond text: formatting, headings and alignment
 * among it, pictures, link targets.
 */
export function exportText(document: FoliDocument, options: ExportOptions = {}): ExportResult {
  const walked = walk(document, options);
  const { lost } = walked;

  const lines = (list: readonly Block[]): string[] => {
    const out: string[] = [];
    for (const block of list) {
      if (block.kind === "table") {
        for (const row of block.rows)
          out.push(
            row.cells
              .map((c) => lines(c.blocks).join(" "))
              .join("\t")
              .replace(/\n/g, " "),
          );
        continue;
      }
      if (block.heading || block.align) lost.add("formatting");
      let text = block.list
        ? `${block.list.text}${block.list.suffix === "tab" ? "\t" : block.list.suffix === "space" ? " " : ""}`
        : block.number
          ? `${block.number} `
          : "";
      for (const piece of block.content) {
        if (piece.link) lost.add("links");
        switch (piece.kind) {
          case "text": {
            const l = piece.look;
            if (l.bold || l.italic || l.underline || l.strike || l.superscript || l.subscript)
              lost.add("formatting");
            if (l.highlight) lost.add("formatting");
            text += piece.text;
            break;
          }
          case "tab":
            text += "\t";
            break;
          case "break":
            text += "\n";
            break;
          case "pageBreak":
            lost.add("breaks");
            text += "\n";
            break;
          case "picture":
            lost.add("pictures");
            break;
          case "note":
            text += `[${walked.notes[piece.note]?.mark ?? ""}]`;
            break;
          case "comment":
            text += `[c${piece.comment + 1}]`;
            break;
          case "bookmark":
            lost.add("bookmarks");
            break;
        }
      }
      out.push(text);
    }
    return out;
  };

  const parts = [lines(walked.blocks).join("\n")];
  if (walked.notes.length)
    parts.push(walked.notes.map((n) => `[${n.mark}] ${lines(n.blocks).join("\n")}`).join("\n"));
  if (walked.comments.length)
    parts.push(
      walked.comments
        .map(
          (c, i) =>
            `[c${i + 1}] ${c.author}${c.reply !== null ? ` (c${c.reply + 1})` : ""}: ${lines(c.blocks).join("\n")}`,
        )
        .join("\n"),
    );
  return { content: `${parts.join("\n\n")}\n`, dropped: dropped(lost) };
}
