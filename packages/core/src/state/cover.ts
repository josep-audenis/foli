/**
 * Insert ▸ Pages (35.6): a cover page as Word's building block is one, and a blank page.
 *
 * Word's cover is a block content control of the Cover Pages gallery (`w:docPartObj`,
 * `w:docPartGallery` "Cover Pages", `w:docPartUnique`: one a document) at the document's start,
 * holding shapes fixed on the page, the title, subtitle, author and date as content controls, and
 * a page break. Foli's designs are its own, built the same way: Word lists the cover as its
 * current one, Insert ▸ Cover Page replaces it and Remove Current Cover Page removes it.
 */
import type { Mark, Node, NodeType } from "../model/index.js";
import type { ControlJSON } from "../v3/document.js";
import { drawingLink, STANDARD_COLORS, themeColor, themeSlot } from "../v3/themecolor.js";
import { attempt } from "./attempt.js";
import { freshControlId, placeholderRun } from "./controls.js";
import { closeHistory } from "./history.js";
import { idsOf } from "./ids.js";
import { TextSelection } from "./selection.js";
import type { Command, EditorState, Transaction } from "./state.js";
import { trackState } from "./track.js";
import {
  setEnvelopeValue,
  splitAttrs,
  storyBody,
  type WordEnvelope,
  withEnvelope,
  wordContext,
} from "./word.js";

/** The cover designs: Foli's own, each Word's way (shapes, the fields as controls). */
export const COVER_PAGES = ["Banded", "Sidebar", "Simple"] as const;
export type CoverPageDesign = (typeof COVER_PAGES)[number];

/** The cover control's properties, as Word writes them (Word gives the `w:id`). */
const COVER_EXT =
  '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/></w:docPartObj></w:sdtPr></w:sdt>';
const IS_COVER = /<[\w.-]+:docPartGallery\s+[\w.-]+:val="Cover Pages"/;

/** EMU per twip, and per inch. */
const EMU = 635;
const INCH = 914_400;

/** The document's cover control's id, if it has one: Word's cover is its first block's. */
export function coverPageId(state: EditorState): string | null {
  const controls = wordContext(state)?.envelope.controls ?? {};
  const first = (state.doc.firstChild?.attrs.controls as string[] | null) ?? [];
  for (const id of first) {
    const control = controls[id];
    if (control?.kind === "other" && control.ext && IS_COVER.test(control.ext)) return id;
  }
  return null;
}

/** The blocks a cover control holds: from the first to after the last. */
function coverRange(state: EditorState, id: string): { from: number; to: number } | null {
  // The cover's blocks are the document's first ones: the walk stops after them.
  let to = 0;
  for (let i = 0; i < state.doc.childCount; i++) {
    const block = state.doc.child(i);
    if (!((block.attrs.controls as string[] | null) ?? []).includes(id)) break;
    to += block.nodeSize;
  }
  return to ? { from: 0, to } : null;
}

/**
 * Every control a stretch of the body holds: inline ones, block, row and cell ones, and those in
 * the stories of its text boxes and shapes (a Word cover's title is in a text box).
 */
function controlsIn(state: EditorState, from: number, to: number): Set<string> {
  const ids = new Set<string>();
  const stories = wordContext(state)?.stories;
  const walk = (tree: Node, start: number, end: number) =>
    tree.nodesBetween(start, end, (node) => {
      if (node.type.name === "controlStart") ids.add(String(node.attrs.id));
      for (const id of (node.attrs.controls as string[] | null) ?? []) ids.add(id);
      const story = node.attrs.story ? stories?.get(String(node.attrs.story)) : undefined;
      if (story) walk(story.doc, 0, story.doc.content.size);
      return true;
    });
  walk(state.doc, from, to);
  return ids;
}

/** Whether the selection is where a page can break: the body, not a table's cell. */
function breaksHere(state: EditorState): boolean {
  const { $from } = state.selection;
  if (storyBody(state) || !$from.parent.inlineContent) return false;
  for (let d = $from.depth; d > 0; d--) if ($from.node(d).type.name === "tableCell") return false;
  return true;
}

/**
 * Insert ▸ Cover Page: a cover of `design` at the document's start (Word's way: replacing the
 * current one), on a page of its own, its title, subtitle, author and date controls showing
 * their placeholders, in the theme's colors (which it follows). One undo step; in the body only, not
 * while tracking.
 */
export function insertCoverPage(design: CoverPageDesign): Command {
  return (state, dispatch) => {
    const word = wordContext(state);
    if (!word || !COVER_PAGES.includes(design) || trackState(state)?.on === true) return false;
    // A header's, note's or text box's editor holds no cover.
    if (storyBody(state) || !state.schema.nodes.shape) return false;
    if (!dispatch) return true;
    return attempt(state, dispatch, (tr) => {
      const current = coverPageId(state);
      const range = current ? coverRange(state, current) : null;
      let envelope: WordEnvelope = word.envelope;
      const controls: Record<string, ControlJSON> = { ...(envelope.controls ?? {}) };
      // The current cover goes, with every control it holds.
      if (range) for (const gone of controlsIn(state, range.from, range.to)) delete controls[gone];
      const fresh = idsOf(state);
      const id = freshControlId(controls, fresh);
      controls[id] = { kind: "other", ext: COVER_EXT };
      const built = coverBlocks(state, design, id, controls, envelope, fresh);
      envelope = built.envelope;
      if (range) tr.delete(range.from, range.to);
      tr.insert(0, built.blocks);
      if (envelope !== word.envelope) withEnvelope(tr, envelope);
      setEnvelopeValue(state, tr, "controls", built.controls);
      tr.setSelection(TextSelection.create(tr.doc, 1)).setMeta(closeHistory, true);
    });
  };
}

/** Insert ▸ Cover Page ▸ Remove Current Cover Page: the cover's blocks and controls, one step. */
export const removeCoverPage: Command = (state, dispatch) => {
  const word = wordContext(state);
  const id = coverPageId(state);
  const range = id ? coverRange(state, id) : null;
  if (!word || !id || !range || storyBody(state) || trackState(state)?.on === true) return false;
  if (!dispatch) return true;
  return attempt(state, dispatch, (tr) => {
    const gone = controlsIn(state, range.from, range.to);
    const paragraph = tr.doc.type.schema.nodes.paragraph as NodeType;
    // The document keeps a paragraph.
    if (range.from === 0 && range.to === state.doc.content.size)
      tr.insert(range.to, paragraph.create());
    tr.delete(range.from, range.to);
    const controls = Object.fromEntries(
      Object.entries(word.envelope.controls ?? {}).filter(([key]) => !gone.has(key)),
    );
    setEnvelopeValue(state, tr, "controls", controls);
    tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(1, tr.doc.content.size))));
    tr.setMeta(closeHistory, true);
  });
};

/**
 * Insert ▸ Blank Page, as Word's: a page break, an empty paragraph (the blank page, where the
 * caret goes), a page break; in the body, not in a table's cell. One undo step.
 */
export const insertBlankPage: Command = (state, dispatch) => {
  const type = state.schema.nodes.pageBreak;
  if (!type || !wordContext(state) || !breaksHere(state)) return false;
  if (!dispatch) return true;
  return attempt(state, dispatch, (tr: Transaction) => {
    if (!state.selection.empty) tr.deleteSelection();
    const at = tr.selection.from;
    // …[break] | (empty) | [break]…, split as Enter splits: the last piece keeps the paragraph's
    // mark (its section, its ids).
    const split = (pos: number) => {
      const $pos = tr.doc.resolve(pos);
      const word = wordContext(state);
      if (!word || $pos.parent.type.name !== "paragraph") return void tr.split(pos);
      const atEnd = $pos.parentOffset === $pos.parent.content.size;
      const { before, after } = splitAttrs(word, $pos.parent, atEnd);
      tr.split(pos, 1, [{ type: $pos.parent.type, attrs: after }]);
      if (before) tr.setNodeMarkup($pos.before(), $pos.parent.type, before);
    };
    tr.insert(at, type.create());
    split(at + 1);
    split(at + 3);
    tr.insert(at + 5, type.create());
    tr.setSelection(TextSelection.create(tr.doc, at + 3)).setMeta(closeHistory, true);
  });
};

// ---------- the designs ----------

/** A color of the theme: its slot, by Word's name, and what it is in the document's theme. */
interface Slot {
  name: string;
  value: string;
}

interface Field {
  alias: "Title" | "Subtitle" | "Author" | "Date";
  placeholder: string;
  /** Half points. */
  size: number;
  color?: Slot;
  bold?: boolean;
}

function coverBlocks(
  state: EditorState,
  design: CoverPageDesign,
  coverId: string,
  controls: Record<string, ControlJSON>,
  envelope: WordEnvelope,
  fresh: (after: number) => number,
): { blocks: Node[]; controls: Record<string, ControlJSON>; envelope: WordEnvelope } {
  const { schema } = state;
  const word = wordContext(state);
  const slot = (name: string): Slot => ({
    name,
    value: (themeColor(word?.envelope.theme, name) ??
      STANDARD_COLORS[themeSlot(name) as string]) as string,
  });
  const accent = slot("accent1");
  const dark = slot("text2");
  // The cover's page is the first section's: the first block's that ends one, else the last's.
  let section = word?.envelope.section;
  let found = false;
  state.doc.forEach((block) => {
    if (!found && block.attrs.section) {
      section = { ...section, ...(block.attrs.section as typeof section) };
      found = true;
    }
  });
  const pageWidth = (section?.pageSize?.width ?? 12_240) * EMU;
  const pageHeight = (section?.pageSize?.height ?? 15_840) * EMU;
  const paragraph = schema.nodes.paragraph as NodeType;
  const inCover = { controls: [coverId] };
  const mark = (name: string, attrs: Record<string, unknown>): Mark[] => {
    const type = schema.marks[name];
    return type ? [type.create(attrs)] : [];
  };
  const colored = ({ name, value }: Slot) => ({ value, themeColor: name });
  /** A content control showing its placeholder, in the field's look. */
  const field = (f: Field): Node[] => {
    const id = freshControlId(controls, fresh);
    const format = [
      { type: "fontSize", attrs: { value: f.size, complexScript: f.size } },
      ...(f.color ? [{ type: "color", attrs: colored(f.color) }] : []),
      ...(f.bold ? [{ type: "bold" }] : []),
    ];
    const control: ControlJSON =
      f.alias === "Date"
        ? {
            kind: "date",
            alias: f.alias,
            dateFormat: "MMMM d, yyyy",
            format,
            placeholder: { showing: true, text: f.placeholder },
          }
        : {
            kind: "text",
            alias: f.alias,
            format,
            placeholder: { showing: true, text: f.placeholder },
          };
    controls[id] = control;
    const made = placeholderRun(state, control, envelope);
    envelope = made.envelope;
    const looks = [
      ...made.run.marks,
      ...mark("fontSize", { value: f.size, complexScript: f.size }),
      ...(f.color ? mark("color", colored(f.color)) : []),
      ...(f.bold ? mark("bold", {}) : []),
    ];
    return [
      (schema.nodes.controlStart as NodeType).create({ id }),
      schema.text(made.run.text ?? "", looks),
      (schema.nodes.controlEnd as NodeType).create({ id }),
    ];
  };
  /** A rectangle fixed on the page, behind the text. */
  const band = (x: number, y: number, width: number, height: number, fill: Slot): Node =>
    (schema.nodes.shape as NodeType).create({
      geometry: "rect",
      width: Math.round(width),
      height: Math.round(height),
      float: {
        horizontal: { relativeTo: "page", offset: Math.round(x) },
        vertical: { relativeTo: "page", offset: Math.round(y) },
        wrap: "behind",
        distance: { top: 0, bottom: 0, left: 114_300, right: 114_300 },
      },
      fill: fill.value,
      fillTheme: drawingLink({ color: fill.name }),
      outline: null,
    });
  const p = (attrs: Record<string, unknown>, content: Node[] = []) =>
    paragraph.create({ ...inCover, ...attrs }, content);
  const space = (before: number) => ({ spacing: { before, after: 0 } });
  const title: Field = { alias: "Title", placeholder: "[Document title]", size: 72, color: accent };
  const subtitle: Field = { alias: "Subtitle", placeholder: "[Document subtitle]", size: 32 };
  const author: Field = { alias: "Author", placeholder: "[Author name]", size: 24, color: accent };
  const date: Field = { alias: "Date", placeholder: "[Date]", size: 24 };
  const pageBreak = (schema.nodes.pageBreak as NodeType).create();
  let blocks: Node[];
  if (design === "Banded") {
    // A band of the accent across the page's top third, the title under it.
    blocks = [
      p(space(0), [band(0, 0, pageWidth, pageHeight / 3, accent)]),
      p(space(4320), field(title)),
      p(space(240), field(subtitle)),
      p(space(3600), field(author)),
      p(space(120), field(date)),
      p({}, [pageBreak]),
    ];
  } else if (design === "Sidebar") {
    // A dark bar down the page's left, a thin accent line beside it; the text to its right.
    blocks = [
      p(space(0), [
        band(0, 0, INCH * 1.5, pageHeight, dark),
        band(INCH * 1.5, 0, INCH * 0.12, pageHeight, accent),
      ]),
      p({ ...space(4320), indent: { left: 1440 } }, field(title)),
      p({ ...space(240), indent: { left: 1440 } }, field(subtitle)),
      p({ ...space(3600), indent: { left: 1440 } }, field(author)),
      p({ ...space(120), indent: { left: 1440 } }, field(date)),
      p({}, [pageBreak]),
    ];
  } else {
    // Text only, centered, a rule under the title.
    const center = { justification: "center" };
    const rule = {
      style: "single",
      size: 12,
      space: 8,
      color: accent.value,
      themeColor: accent.name,
    };
    blocks = [
      p({ ...space(4320), ...center, borders: { bottom: rule } }, field(title)),
      p({ ...space(240), ...center }, field(subtitle)),
      p({ ...space(3600), ...center }, field(author)),
      p({ ...space(120), ...center }, field(date)),
      p({}, [pageBreak]),
    ];
  }
  return { blocks, controls, envelope };
}
