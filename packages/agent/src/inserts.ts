/**
 * Inserting what is not text (23.6): pictures, page and section breaks, horizontal rules,
 * footnotes and endnotes, next to or in a paragraph, each through core's command for it so
 * every insertion is tracked as the editor tracks it.
 */
import {
  COVER_PAGES,
  type Command,
  type CoverPageDesign,
  coverPageId,
  deleteBookmark,
  insertBlankPage,
  insertBookmark,
  insertCaption,
  insertColumnBreak,
  insertControl,
  insertCoverPage,
  insertCrossReference,
  insertDate,
  insertEquation,
  insertNote,
  insertPageBreak,
  insertPageNumber,
  insertPicture,
  insertSectionBreak,
  insertShape,
  insertTableOfContents,
  insertTableOfFigures,
  insertTextBox,
  LinearFormError,
  type Node,
  NodeSelection,
  removeCoverPage,
  type SectionBreakKind,
  unicodeMathToOmml,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import {
  type Changed,
  type Context,
  changed,
  inline as inlineNodes,
  insert,
  lockedControls,
  MAX_WRITTEN,
  paragraphAt,
  placesIn,
  quote,
} from "./operations.js";
import { formatBlocks, readBlocks } from "./read.js";
import { type Refusal, type Result, refuse } from "./result.js";
import { runUntracked, untrackedRefusal, withUntracked } from "./untracked.js";

/** A picture's image: its bytes, its type, and what it shows for a reader who cannot see it. */
export interface PictureItem {
  kind: "picture";
  data: Uint8Array;
  /** `image/png`, `image/jpeg`, `image/gif`: left out, read from the bytes. */
  contentType?: string;
  /** Alt text, required: what the picture shows. */
  alt: string;
  /** In points; with one of them, the other keeps the image's proportions. Default: its size, fitted to the page. */
  width?: number;
  height?: number;
}
/** The content controls `insertItem` inserts (Word's Developer tab). */
export type ContentControlKind =
  | "richText"
  | "text"
  | "dropDown"
  | "comboBox"
  | "date"
  | "checkbox"
  | "repeating";

/** What `insertItem` inserts. `on`: text of the paragraph it goes after (a bookmark: marks). */
export type InsertItem =
  | PictureItem
  | { kind: "pageBreak" }
  | { kind: "sectionBreak"; start?: SectionBreakKind }
  | { kind: "horizontalRule" }
  | { kind: "footnote" | "endnote"; text: string; on?: string }
  | { kind: "columnBreak" | "blankPage" | "pageNumber"; on?: string }
  /** A `DATE` field; `format` a Word date picture (default `d MMMM yyyy`). */
  | { kind: "date"; format?: string; on?: string }
  /** Heading levels 1 to `levels` (default 3), linked (default), in a paragraph of its own. */
  | { kind: "tableOfContents"; levels?: number; hyperlinks?: boolean }
  /**
   * Label (default Figure) and number, then `text`: below (`where` before: above) the
   * paragraph's picture, shape or text box, or a cell's table; else after the paragraph.
   */
  | { kind: "caption"; label?: string; text?: string }
  | { kind: "tableOfFigures"; label?: string }
  /** `to`: a heading's handle or a bookmark's name; shows its text (default), page or number. */
  | { kind: "crossReference"; to: string; show?: "text" | "page" | "number"; on?: string }
  /** Untracked, as Word: over `on` (else a point at the end), or `remove` the one of `name`. */
  | { kind: "bookmark"; name: string; on?: string; remove?: boolean }
  /** Untracked: Foli does not track a control's own insertion yet (Word's `customXmlInsRange`). */
  | {
      kind: "contentControl";
      control: ContentControlKind;
      title?: string;
      tag?: string;
      /** A drop-down's or combo box's entries. */
      items?: string[];
      on?: string;
    }
  /** In points (default 144 by 72), floating unless `inline`; `text` in it. */
  | {
      kind: "textBox";
      text?: string;
      width?: number;
      height?: number;
      inline?: boolean;
      on?: string;
    }
  /** A DrawingML preset (`rect`, `ellipse`, `rightArrow`…), in points (default 72 by 72). */
  | { kind: "shape"; geometry: string; width?: number; height?: number; on?: string }
  /** `math`: the equation's linear form, Word's UnicodeMath (`a^2+b^2=c^2`). */
  | { kind: "equation"; math: string; on?: string }
  /** Untracked (its fields are content controls): at the start, replacing the current one; null removes it. */
  | { kind: "coverPage"; design: CoverPageDesign | null };

export interface InsertItemOptions {
  /** A picture or a rule as a paragraph of its own after (default) or before the block; a break at the paragraph's end or start. */
  where?: "after" | "before";
}

/**
 * A paragraph `insert` made to hold a picture or a rule: none of its neighbour's properties
 * (a heading's style, a list's number), only the content controls it is in.
 */
function plain(context: Context, handle: string, extra: Record<string, unknown> = {}): boolean {
  const found = context.handles.resolve(handle);
  if (!found) return false;
  const { editor } = context;
  editor.dispatch(
    editor.state.tr.setNodeMarkup(found.pos, found.node.type, {
      controls: found.node.attrs.controls ?? null,
      // Its own insertion stays recorded: rejecting it takes the paragraph out.
      revision: found.node.attrs.revision ?? null,
      ...extra,
    }),
  );
  return true;
}

/** The longest linear form an equation is read from: an equation, not a document. */
const MAX_MATH = 10_000;

/** EMU per point, as DrawingML measures. */
const EMU = 12_700;
/** The largest size a picture has, in EMU (as core's schema holds it). */
const MAX_EMU = 2_147_483_647;
/** The text width when the page does not say, in points (A4 with 2.54 cm margins). */
const TEXT_WIDTH = 451;

/** An image's size in pixels and its type, from its first bytes; null when not known. */
export function imageInfo(
  bytes: Uint8Array,
): { width: number; height: number; contentType: string } | null {
  const at = (i: number) => bytes[i] ?? 0;
  const be16 = (i: number) => (at(i) << 8) | at(i + 1);
  const be32 = (i: number) =>
    ((at(i) << 24) >>> 0) + (at(i + 1) << 16) + (at(i + 2) << 8) + at(i + 3);
  // PNG: the signature, then IHDR's width and height.
  if (
    at(0) === 0x89 &&
    at(1) === 0x50 &&
    at(2) === 0x4e &&
    at(3) === 0x47 &&
    String.fromCharCode(at(12), at(13), at(14), at(15)) === "IHDR"
  )
    return { width: be32(16), height: be32(20), contentType: "image/png" };
  // GIF: GIF87a or GIF89a, then the screen's width and height, little-endian.
  const gif = String.fromCharCode(at(0), at(1), at(2), at(3), at(4), at(5));
  if (gif === "GIF87a" || gif === "GIF89a")
    return { width: at(6) | (at(7) << 8), height: at(8) | (at(9) << 8), contentType: "image/gif" };
  // JPEG: markers up to a start of frame (SOF0–SOF15 but DHT, JPG and DAC).
  if (at(0) === 0xff && at(1) === 0xd8) {
    let i = 2;
    while (i + 9 < bytes.length) {
      if (at(i) !== 0xff) return null;
      const marker = at(i + 1);
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker))
        return { width: be16(i + 7), height: be16(i + 5), contentType: "image/jpeg" };
      i += 2 + be16(i + 2);
    }
  }
  return null;
}

const B64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

/** @internal Bytes as base64, with no platform's encoder (the package runs anywhere core does). */
export function base64(bytes: Uint8Array): string {
  const chunks: string[] = [];
  let out: string[] = [];
  for (let i = 0; i < bytes.length; i += 3) {
    // A string per 196 K characters (48 K entries of 4), not one array of all: a large picture's memory.
    if (out.length >= 0xc000) {
      chunks.push(out.join(""));
      out = [];
    }
    const a = bytes[i] as number;
    const b = bytes[i + 1];
    const c = bytes[i + 2];
    const n = (a << 16) | ((b ?? 0) << 8) | (c ?? 0);
    out.push(
      B64[(n >> 18) & 63] as string,
      B64[(n >> 12) & 63] as string,
      b === undefined ? "=" : (B64[(n >> 6) & 63] as string),
      c === undefined ? "=" : (B64[n & 63] as string),
    );
  }
  chunks.push(out.join(""));
  return chunks.join("");
}

/** The body's text width in points, from the last section's page. */
function textWidth(context: Context): number {
  const section = wordContext(context.editor.state)?.envelope.section;
  const width = section?.pageSize?.width;
  const margins = section?.margins as { left?: number; right?: number } | undefined;
  if (typeof width !== "number") return TEXT_WIDTH;
  return Math.max(36, (width - (margins?.left ?? 1440) - (margins?.right ?? 1440)) / 20);
}

/** Each kind, in words for a refusal. */
const NAMES: Record<InsertItem["kind"], string> = {
  picture: "picture",
  pageBreak: "page break",
  sectionBreak: "section break",
  horizontalRule: "horizontal line",
  footnote: "note",
  endnote: "note",
  columnBreak: "column break",
  blankPage: "blank page",
  pageNumber: "page number",
  date: "date",
  tableOfContents: "table of contents",
  caption: "caption",
  tableOfFigures: "table of figures",
  crossReference: "cross-reference",
  bookmark: "bookmark",
  contentControl: "content control",
  textBox: "text box",
  shape: "shape",
  equation: "equation",
  coverPage: "cover page",
};
const KINDS = Object.keys(NAMES);
const STARTS: readonly SectionBreakKind[] = ["nextPage", "continuous", "evenPage", "oddPage"];
const CONTROLS: readonly ContentControlKind[] = [
  "richText",
  "text",
  "dropDown",
  "comboBox",
  "date",
  "checkbox",
  "repeating",
];
/** What a header or footer takes of them, as Word's Header & Footer tab inserts. */
const IN_STORIES = new Set(["picture", "horizontalRule", "pageNumber", "date", "equation"]);
const short = (v: unknown, most = MAX_WRITTEN) =>
  v === undefined || (typeof v === "string" && v.length <= most);

/** Why `item` cannot be inserted as given, or null. */
function wrong(item: unknown): string | null {
  if (!item || typeof item !== "object" || !KINDS.includes((item as { kind?: string }).kind ?? ""))
    return `kind is one of ${KINDS.join(", ")}.`;
  const i = item as Record<string, unknown>;
  const size = (v: unknown) =>
    v === undefined || (typeof v === "number" && v >= 1 && v <= 22 * 72 * 10);
  if (i.kind === "picture") {
    if (!(i.data instanceof Uint8Array) || !i.data.length)
      return "A picture needs its image's bytes.";
    if (typeof i.alt !== "string" || !i.alt.trim())
      return "A picture needs alt text: what it shows, for a reader who cannot see it.";
    if (!size(i.width) || !size(i.height)) return "width and height are in points, 1 to 15840.";
  }
  if (
    i.kind === "sectionBreak" &&
    i.start !== undefined &&
    !STARTS.includes(i.start as SectionBreakKind)
  )
    return `start is one of ${STARTS.join(", ")}.`;
  if (
    (i.kind === "footnote" || i.kind === "endnote") &&
    (typeof i.text !== "string" || !i.text.trim())
  )
    return "A note needs its text.";
  if ((i.kind === "footnote" || i.kind === "endnote") && (i.text as string).length > MAX_WRITTEN)
    return `A note's text is at most ${MAX_WRITTEN} characters.`;
  if (!short(i.on)) return "on is text of the paragraph.";
  switch (i.kind) {
    case "date":
      return short(i.format, 64) ? null : "format is a Word date picture: d MMMM yyyy, dd/MM/yyyy…";
    case "tableOfContents":
      if (
        i.levels !== undefined &&
        !(
          typeof i.levels === "number" &&
          Number.isInteger(i.levels) &&
          i.levels >= 1 &&
          i.levels <= 9
        )
      )
        return "levels is how many heading levels it lists, 1 to 9.";
      return i.hyperlinks === undefined || typeof i.hyperlinks === "boolean"
        ? null
        : "hyperlinks is true or false.";
    case "caption":
    case "tableOfFigures":
      if (i.label !== undefined && (typeof i.label !== "string" || !i.label.trim()))
        return "label is a caption's label: Figure, Table, Equation…";
      return short(i.label, 40) && short(i.text) ? null : "label or text is too long.";
    case "crossReference":
      if (typeof i.to !== "string" || !i.to.trim())
        return "to is a heading's handle (b7) or a bookmark's name.";
      return i.show === undefined || ["text", "page", "number"].includes(i.show as string)
        ? null
        : "show is text, page or number.";
    case "bookmark":
      return typeof i.name === "string" && i.name.trim() ? null : "A bookmark needs its name.";
    case "contentControl":
      if (!CONTROLS.includes(i.control as ContentControlKind))
        return `control is one of ${CONTROLS.join(", ")}.`;
      if (!short(i.title, 255) || !short(i.tag, 255)) return "title and tag are short text.";
      if (
        i.items !== undefined &&
        (!Array.isArray(i.items) ||
          i.items.length > 100 ||
          !i.items.every((v) => typeof v === "string" && v.trim() && v.length <= 255))
      )
        return "items are the list's entries, text, at most 100.";
      return null;
    case "textBox":
    case "shape":
      if (i.kind === "shape" && (typeof i.geometry !== "string" || !i.geometry))
        return "A shape needs its geometry: rect, roundRect, ellipse, triangle, rightArrow, star5…";
      if (!size(i.width) || !size(i.height)) return "width and height are in points, 1 to 15840.";
      return short(i.text) ? null : `A text box's text is at most ${MAX_WRITTEN} characters.`;
    case "equation":
      if (typeof i.math === "string" && i.math.length > MAX_MATH)
        return `An equation's linear form is at most ${MAX_MATH} characters.`;
      return typeof i.math === "string" && i.math.trim()
        ? null
        : "An equation needs math: its linear form, as typed in Word's equation box (a^2+b^2=c^2).";
    case "coverPage":
      return i.design === null || COVER_PAGES.includes(i.design as CoverPageDesign)
        ? null
        : `design is one of ${COVER_PAGES.join(", ")}, or null to remove the cover page.`;
  }
  return null;
}

/**
 * Runs `command` (untracked, said as `untracked`, when given) with the selection at `at`: the
 * blocks it changed, `handle`'s and those it made; refused when it changes nothing.
 */
function placed(
  context: Context,
  handle: string,
  at: { from: number; to?: number } | null,
  command: Command,
  what: string,
  untracked?: string,
): Result<Changed> {
  const { editor, handles } = context;
  const known = new Set(readBlocks(editor.state, handles).map((b) => b.handle));
  if (at) editor.select(at.from, at.to ?? at.from);
  const before = editor.state.doc;
  const ran = untracked ? runUntracked(context, command) : editor.run(command);
  if (!ran || editor.state.doc === before)
    return refuse("refused", `${what} could not be inserted there. Nothing was changed.`);
  const blocks = readBlocks(editor.state, handles).filter(
    (b) => b.handle === handle || !known.has(b.handle),
  );
  const done = { blocks, text: formatBlocks(blocks) };
  return { ok: true, ...(untracked ? withUntracked(done, [untracked]) : done) };
}

/** @internal */
export function insertItem(
  context: Context,
  handle: string,
  item: InsertItem,
  options: InsertItemOptions = {},
): Result<Changed> {
  const { editor } = context;
  const why = wrong(item);
  if (why) return refuse("invalid", why);
  const where = options.where ?? "after";
  if (where !== "after" && where !== "before")
    return refuse("invalid", 'where is "after" or "before".');
  const target: Refusal | { pos: number; node: Node } = paragraphAt(
    context,
    handle,
    "it goes next to or in a paragraph",
  );
  if ("ok" in target) return target;
  if (context.story && !IN_STORIES.has(item.kind))
    return refuse(
      "invalid",
      `A header, footer, text box or note takes pictures, lines, page numbers, dates and equations of these: put the ${NAMES[item.kind]} in the body.`,
    );
  const locked = lockedControls(context, target.pos, target.node)[0];
  if (locked)
    return refuse(
      "read-only",
      `Block ${handle} is in the locked content control ${quote(locked)}: nothing goes in it.`,
    );
  const end = target.pos + target.node.nodeSize - 1;
  const caret = where === "after" ? end : target.pos + 1;
  const before = editor.state.doc;
  const failed = (what: string) =>
    refuse(
      "refused",
      `${what} could not be inserted ${where === "after" ? "after" : "before"} block ${handle}. Nothing was changed.`,
    );
  // Where an inline one goes: after `on`, else at the paragraph's end (or start).
  const spot = (): Refusal | { from: number } => {
    if (!("on" in item) || item.on === undefined) return { from: caret };
    const places = placesIn(context, handle, target, item.on, false);
    return Array.isArray(places) ? { from: (places[0] as { to: number }).to } : places;
  };
  const inline = (command: Command, what: string, untracked?: string): Result<Changed> => {
    const at = spot();
    return "ok" in at ? at : placed(context, handle, at, command, what, untracked);
  };
  const inBody = (what: string) =>
    editor.state.doc.resolve(target.pos).depth !== 0
      ? refuse("invalid", `A ${what} goes in a paragraph of the body, not in a table.`)
      : null;

  switch (item.kind) {
    case "columnBreak":
      return inBody("column break") ?? inline(insertColumnBreak, "A column break");
    case "blankPage":
      return inBody("blank page") ?? inline(insertBlankPage, "A blank page");
    case "pageNumber":
      return inline(insertPageNumber(), "A page number");
    case "date":
      return inline(insertDate(item.format), "A date");
    case "tableOfContents":
    case "tableOfFigures": {
      const why = inBody(NAMES[item.kind]);
      if (why) return why;
      const command =
        item.kind === "tableOfContents"
          ? insertTableOfContents({
              ...(item.levels ? { to: item.levels } : {}),
              ...(item.hyperlinks === false ? { hyperlinks: false } : {}),
            })
          : insertTableOfFigures(item.label ? { label: item.label } : {});
      return placed(context, handle, { from: caret }, command, `A ${NAMES[item.kind]}`);
    }
    case "caption": {
      // Beside the paragraph's object, selected; in a cell, its table; else after the paragraph.
      let object: number | null = null;
      target.node.forEach((child, offset) => {
        if (object === null && ["picture", "shape", "textBox", "graphic"].includes(child.type.name))
          object = target.pos + 1 + offset;
      });
      const options = {
        ...(item.label ? { label: item.label } : {}),
        ...(item.text?.trim() ? { text: ` ${item.text.trim()}` } : {}),
        position: where === "before" ? ("above" as const) : ("below" as const),
      };
      if (object === null) editor.select(end);
      else editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(before, object)));
      return placed(context, handle, null, insertCaption(options), "A caption");
    }
    case "crossReference": {
      const heading = context.handles.resolve(item.to.trim());
      // A heading all deleted: accepted, Word's reference would show an error.
      let kept = false;
      heading?.node.forEach((child) => {
        if (
          child.isText &&
          child.text?.trim() &&
          !child.marks.some((m) => m.type.name === "deletion")
        )
          kept = true;
      });
      if (heading && !kept)
        return refuse(
          "invalid",
          `Block ${item.to.trim()} has no text but deleted text (a tracked deletion): a reference to it would show an error once the deletion is accepted. Nothing was changed.`,
        );
      const to = heading ? heading.pos : item.to.trim();
      const done = inline(
        insertCrossReference({ to, ...(item.show ? { show: item.show } : {}) }),
        "A cross-reference",
      );
      if (done.ok || heading) return done;
      return refuse(
        "invalid",
        `There is no bookmark ${quote(item.to)}: to is a heading's handle (b7) or a bookmark's name. Nothing was changed.`,
      );
    }
    case "bookmark": {
      const name = item.name.trim();
      const what = `the bookmark ${quote(name)}`;
      if (!context.untracked) return untrackedRefusal([what]);
      if (item.remove) {
        if (!deleteBookmark(editor, name))
          return refuse("invalid", `There is no bookmark ${quote(name)}. Nothing was changed.`);
        return { ok: true, ...withUntracked(changed(context, [handle]), [`${what} removed`]) };
      }
      const places =
        item.on === undefined
          ? [{ from: caret, to: caret }]
          : placesIn(context, handle, target, item.on, false);
      if (!Array.isArray(places)) return places;
      const made = insertBookmark(editor, name, places[0]);
      if (!made.ok)
        return refuse(
          made.reason === "invalid-name" ? "invalid" : "refused",
          made.reason === "invalid-name"
            ? "A bookmark's name starts with a letter and has letters, digits and _ only, 40 at most. Nothing was changed."
            : "The bookmark could not be added there. Nothing was changed.",
        );
      return { ok: true, ...withUntracked(changed(context, [handle]), [what]) };
    }
    case "contentControl": {
      const what = "a content control";
      if (!context.untracked) return untrackedRefusal([what], true);
      const items = item.items?.map((value) => ({ value }));
      const command = insertControl(item.control, {
        ...(item.title ? { title: item.title } : {}),
        ...(item.tag ? { tag: item.tag } : {}),
        ...(items && (item.control === "dropDown" || item.control === "comboBox") ? { items } : {}),
      });
      return inline(command, "A content control", what);
    }
    case "textBox": {
      const done = inline(
        insertTextBox({
          width: Math.round((item.width ?? 144) * EMU),
          height: Math.round((item.height ?? 72) * EMU),
          ...(item.inline ? { inline: true } : {}),
        }),
        "A text box",
      );
      const box = editor.state.selection;
      if (!done.ok || !item.text || !(box instanceof NodeSelection)) return done;
      // Its story's paragraph, as typing in the box puts it.
      const story = editor.story(String(box.node.attrs.story));
      story?.dispatch(story.state.tr.insert(1, inlineNodes(editor, item.text)));
      return done;
    }
    case "shape": {
      const done = inline(
        insertShape(item.geometry, {
          width: Math.round((item.width ?? 72) * EMU),
          height: Math.round((item.height ?? 72) * EMU),
        }),
        "A shape",
      );
      return done.ok
        ? done
        : refuse(
            "invalid",
            `The shape ${quote(item.geometry)} could not be inserted: geometry is a DrawingML preset (rect, roundRect, ellipse, triangle, rightArrow, star5, cloud…). Nothing was changed.`,
          );
    }
    case "equation": {
      let xml: string;
      try {
        xml = unicodeMathToOmml(item.math.trim(), false);
      } catch (error) {
        if (error instanceof LinearFormError)
          return refuse("invalid", "The equation is nested too deeply to read.");
        throw error;
      }
      return inline(insertEquation(xml), "An equation");
    }
    case "coverPage": {
      const what = item.design === null ? "the cover page's removal" : "a cover page";
      if (!context.untracked) return untrackedRefusal([what], true);
      if (item.design === null && !coverPageId(editor.state))
        return refuse("invalid", "The document has no cover page to remove. Nothing was changed.");
      const command = item.design === null ? removeCoverPage : insertCoverPage(item.design);
      return placed(context, handle, null, command, "A cover page", what);
    }
    case "pageBreak": {
      if (editor.state.doc.resolve(target.pos).depth !== 0)
        return refuse("invalid", "A page break goes in a paragraph of the body, not in a table.");
      editor.select(caret);
      if (!editor.run(insertPageBreak) || editor.state.doc === before)
        return failed("A page break");
      return { ok: true, ...changed(context, [handle]) };
    }
    case "sectionBreak": {
      if (editor.state.doc.resolve(target.pos).depth !== 0)
        return refuse(
          "invalid",
          "A section break goes in a paragraph of the body, not in a table.",
        );
      editor.select(caret);
      if (!editor.run(insertSectionBreak(item.start ?? "nextPage")) || editor.state.doc === before)
        return failed("A section break");
      // The paragraph split there. The handle follows the paragraph mark, which is the second
      // part's: the first part, ending the section, is a paragraph of its own.
      const now = context.handles.resolve(handle);
      const first = now ? editor.state.doc.resolve(now.pos).nodeBefore : null;
      const handles = [handle];
      if (now && first) handles.unshift(context.handles.at(now.pos - first.nodeSize, first));
      return { ok: true, ...changed(context, handles) };
    }
    case "horizontalRule": {
      // Word's horizontal line: an empty paragraph with a bottom border, as typing --- makes.
      const made = insert(context, handle, [""], where);
      if (!made.ok) return made;
      const rule = made.blocks[0]?.handle as string;
      const borders = { bottom: { style: "single", size: 6, space: 1, color: "auto" } };
      if (!plain(context, rule, { borders })) return failed("A horizontal line");
      return { ok: true, ...changed(context, [rule]) };
    }
    case "footnote":
    case "endnote": {
      const places =
        item.on === undefined
          ? [{ from: end, to: end }]
          : placesIn(context, handle, target, item.on, false);
      if (!Array.isArray(places)) return places;
      const at = (places[0] as { to: number }).to;
      const stories = () => new Set(Object.keys(wordContext(editor.state)?.envelope.stories ?? {}));
      const had = stories();
      editor.select(at);
      if (!editor.run(insertNote(item.kind)) || editor.state.doc === before)
        return failed(`A ${item.kind}`);
      const id = [...stories()].find((s) => !had.has(s));
      const story = id ? editor.story(id) : null;
      if (!story) return failed(`A ${item.kind}`);
      // Word's new note: its mark and a space; the text goes after them.
      const content = story.state.doc.firstChild;
      if (!content) return failed(`A ${item.kind}`);
      story.dispatch(
        story.state.tr.insert(1 + content.content.size, inlineNodes(editor, item.text)),
      );
      return { ok: true, ...changed(context, [handle]) };
    }
    case "picture": {
      const info = imageInfo(item.data);
      const contentType = item.contentType ?? info?.contentType;
      if (!contentType)
        return refuse(
          "invalid",
          "The image's type could not be told from its bytes: give its contentType (image/png, image/jpeg…).",
        );
      if (
        info &&
        (info.width < 1 || info.height < 1) &&
        (item.width === undefined || item.height === undefined)
      )
        return refuse(
          "invalid",
          "The image's header gives it no size: give its width and height in points.",
        );
      if (!info && (item.width === undefined || item.height === undefined))
        return refuse(
          "invalid",
          "The image's size could not be read from its bytes: give its width and height in points.",
        );
      // Pixels at 96 per inch, fitted to the text width; or as given, keeping the proportions.
      const ratio = info && info.width > 0 ? info.height / info.width : 1;
      let width =
        item.width ?? (item.height !== undefined ? item.height / ratio : (info?.width ?? 0) * 0.75);
      let height = item.height ?? width * ratio;
      const most = textWidth(context);
      if (item.width === undefined && item.height === undefined && width > most) {
        height = (height * most) / width;
        width = most;
      }
      if (width * EMU > MAX_EMU || height * EMU > MAX_EMU)
        return refuse(
          "invalid",
          "The picture would be larger than Word holds (about 2,350 inches): give a smaller width or height.",
        );
      const made = insert(context, handle, [""], where);
      if (!made.ok) return made;
      const holder = made.blocks[0]?.handle as string;
      if (!plain(context, holder)) return failed("A picture");
      const found = context.handles.resolve(holder);
      if (!found) return failed("A picture");
      editor.select(found.pos + 1);
      const inserted = editor.run(
        insertPicture({
          contentType,
          data: `data:${contentType};base64,${base64(item.data)}`,
          width: Math.max(1, Math.round(width * EMU)),
          height: Math.max(1, Math.round(height * EMU)),
          alt: item.alt.trim(),
        }),
      );
      if (!inserted)
        return refuse(
          "refused",
          `The picture could not be inserted: its type ${quote(contentType)} or its bytes are not an image the document holds. Nothing was changed.`,
        );
      return { ok: true, ...changed(context, [holder]) };
    }
  }
}
