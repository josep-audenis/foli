import {
  createEditor,
  type DocumentTarget,
  documentProtection,
  type Editor,
  type EditorDocument,
  type Extension,
  type FieldsReport,
  type FoliDocument,
  noteNumbers,
  onRefusedEdit,
  type ProtectionKind,
  Slice,
  type Step,
  tableStyles,
  trackState,
  untracked,
} from "@folijs/core";
import { withEnvelope, withTrackState, wordContext } from "@folijs/core/internal";
import { type ChangeInfo, listChanges, type ResolveOptions, resolveChanges } from "./changes.js";
import { type CommentInfo, commentList, edit, remove, reply, resolveThread } from "./comments.js";
import { type FormatOptions, formatText, type TextFormat } from "./formatting.js";
import { Handles } from "./handles.js";
import { type InsertItem, type InsertItemOptions, insertItem } from "./inserts.js";
import { type LookChange, look, setLook } from "./look.js";
import { CHART_ROWS, changeObject, chartText, type ObjectChange } from "./objects.js";
import {
  type Changed,
  type CommentOptions,
  type Context,
  changed,
  comment,
  deleteBlock,
  insert,
  moveBlock,
  type NewParagraph,
  type ReplaceOptions,
  replaceText,
  resolve,
  setStyle,
  styles,
} from "./operations.js";
import { type PageSetup, pageSetup } from "./pages.js";
import { formatParagraphs, type ParagraphFormat } from "./paragraphs.js";
import {
  type Block,
  formatBlocks,
  paragraphFormatting,
  paragraphHandleAt,
  readBlocks,
  runFormatting,
} from "./read.js";
import { type Refusal, type Result, refuse } from "./result.js";
import { type StoryKind, storyUses } from "./stories.js";
import { editStyle, type StyleChange, type StyleItem, styleList } from "./styles.js";
import {
  autoFitTable,
  type CellBorders,
  type CellPlace,
  type CellText,
  deleteColumns,
  deleteRows,
  type InsertTableOptions,
  insertColumns,
  insertRows,
  insertTable,
  mergeCells,
  type ShadeOptions,
  type SortBy,
  type SortTableOptions,
  setCellBorders,
  setCells,
  setColumnWidth,
  setFormula,
  setHeaderRows,
  setTableProperties,
  setTableStyle,
  shadeCells,
  shiftCells,
  sortTable,
  splitCell,
  splitTable,
  type TableFormat,
  tableToText,
  textToTable,
} from "./tables.js";
import {
  addControlItem,
  type Control,
  type ControlPropertiesChange,
  controls,
  fillControl,
  setControlProps,
  type Unfilled,
  type UpdateFieldsOptions,
  updateFields,
} from "./templates.js";

export interface SessionOptions {
  /** Whose tracked changes and comments the session's edits are. */
  author: string;
  /** The app's custom node and mark types, as `createEditor` takes them. */
  extensions?: readonly Extension[];
  /**
   * The session may list, accept and reject the document's tracked changes, its own and
   * others' (23.8). Off by default: an agent's edits are proposals for a person to decide.
   */
  review?: boolean;
  /**
   * The session may make what Word cannot track (ADR-0024): the page color, the watermark, the
   * document's properties and settings. Each is made with tracking off for its one transaction
   * and listed in the answer (`Changed.untracked`). Off by default: such a change is refused,
   * as every edit is a change a person accepts or rejects.
   */
  untracked?: boolean;
}

export interface ReadOptions {
  /** Start at this block (a handle from an earlier read). Default: the first block. */
  from?: string;
  /** At most this many blocks. Default: all of them. */
  limit?: number;
  /** Also each paragraph's text formatting of its own (bold, font, size…): `Block.formatting`. */
  formatting?: boolean;
  /**
   * Also the headers and footers, after the body (in a read in parts, after its last part),
   * each under a line saying where it is used; their blocks' handles are `h1`, `f1`… and
   * `Block.story` names them (23.7).
   */
  headers?: boolean;
  /**
   * Also the footnotes' and endnotes' text, after the body and its headers, each under a line
   * saying its number and the block its reference is in; their blocks' handles are `n1`… (43.6).
   */
  notes?: boolean;
}

export interface ReadResult {
  /** The blocks as lines, each starting with its handle in brackets (`formatBlocks`). */
  text: string;
  blocks: Block[];
  /** The handle to read `from` next when `limit` cut the read short; null at the end. */
  next: string | null;
}

/** One agent's work on one document: its edits are tracked changes by `author`. */
export interface Session {
  /**
   * The headless editor under the session, for what the session has no operation for. Its
   * commands take positions; edits made through it are tracked like the session's own, unless
   * tracking is turned off on it. `setDocument` on it forgets every handle.
   */
  readonly editor: Editor;
  readonly author: string;
  /** Whether the session reviews changes (`SessionOptions.review`). */
  readonly reviewing: boolean;
  /** Whether the session makes what Word cannot track (`SessionOptions.untracked`). */
  readonly untracked: boolean;
  /**
   * What the document's protection (Word's Restrict Editing) lets be done: `readOnly` nothing,
   * `comments` comments, `forms` content controls filled, `trackedChanges` everything but
   * accepting and rejecting; null when it has none. What it does not is refused, all or nothing.
   * The session does not stop protection: a person does.
   */
  readonly protection: ProtectionKind | null;
  /** The document as it is now, to save or to export (`exportDocx` of `@folijs/docx`). */
  document(): FoliDocument;
  /**
   * The body as it would be with every tracked change accepted, a block per line. With
   * `headers`, the headers and footers after it; with `notes`, the notes' text after them.
   * Refused when `from` names no block.
   */
  read(options?: ReadOptions): Result<ReadResult>;
  /** One block by its handle. */
  block(handle: string): Result<{ block: Block; text: string }>;
  /**
   * Replaces `find` in a paragraph by `replacement` ("" deletes it). `find` is text as `read`
   * shows it, capitals and spaces included (unless `matchCase` is false), and must be in the
   * block once, unless `all`. The replacement takes the formatting of the text it replaces.
   * Returns the block as it reads now, how many places were replaced and how many could not be
   * (a locked control, a field). A null `handle` replaces every place in the document, as Word's
   * Replace All: the body, headers, footers and notes; the body's blocks changed are returned.
   * With `codes` or `wildcards` both texts are read as Word's Find and Replace reads them; with
   * `format` only text that looks so is found, and `give` is formatting for what comes. One undo
   * step.
   */
  replaceText(
    handle: string | null,
    find: string,
    replacement: string,
    options?: ReplaceOptions,
  ): Result<Changed & { replaced: number; refused: number }>;
  /**
   * Inserts paragraphs after a block (a paragraph, a table, anything read): one, or a list.
   * Next to a paragraph they are formatted as Enter there gives in Word: as the paragraph,
   * numbering included, or in the style its style names as the next (after a heading: body
   * text); a paragraph that names a `style` has that style and nothing of the neighbour's.
   * Returns the new blocks with their handles.
   */
  insertAfter(handle: string, paragraphs: NewParagraph | readonly NewParagraph[]): Result<Changed>;
  /** As `insertAfter`, before the block: the block keeps its handle. */
  insertBefore(handle: string, paragraphs: NewParagraph | readonly NewParagraph[]): Result<Changed>;
  /**
   * Deletes a paragraph, or a table with all its cells. A paragraph that must stay (the last of
   * the document or of a cell, one before a table, one that ends a section) is emptied instead,
   * and `text` says why.
   */
  deleteBlock(handle: string): Result<{ text: string }>;
  /**
   * Moves a block of the body, a heading with what it holds (to the next heading of its level
   * or above), after (or before) the block `to`, as Word's Outline view moves it: a tracked move
   * (`w:moveFrom`, `w:moveTo`; a deletion and an insertion when it holds a table). Returns the
   * moved blocks under their new handles.
   */
  moveBlock(handle: string, to: string, where?: "after" | "before"): Result<Changed>;
  /**
   * Where a block is, as positions of this session's editor (`session.editor`): what core's
   * `hint` and `goTo` take, to show an agent's change in a view of that editor.
   */
  target(handle: string): Result<{ target: DocumentTarget }>;
  /** The paragraph styles there are, by the names `read` shows and `setStyle` takes. */
  styles(): string[];
  /** Every style there is, paragraphs' and text's, with what it is based on, its use and look. */
  styleList(): StyleItem[];
  /**
   * Makes (`create`), changes or deletes a style, named by its name or id. Word tracks none of
   * it: refused unless the session is `untracked`. All or nothing; one undo step.
   */
  editStyle(name: string, change: StyleChange): Result<Changed>;
  /** The document's look, said in lines: its theme's colors and fonts, style set and spacing. */
  look(): string;
  /**
   * Changes the document's look: its theme (or its colors or fonts), style set and paragraph
   * spacing. Word tracks none of it: refused unless the session is `untracked`. All or nothing;
   * the theme, the set and the spacing are an undo step each.
   */
  setLook(change: LookChange): Result<Changed>;
  /**
   * Puts a paragraph in a style, named by its name or id (capitals do not count). Its direct
   * formatting stays. Recorded as a tracked formatting change.
   */
  setStyle(handle: string, style: string): Result<Changed>;
  /**
   * Comments a paragraph in the session's author's name: the whole block, or `on` text in it
   * (there once). A line break in `text` starts a new paragraph of the comment. A comment is
   * not a tracked change: rejecting the session's changes leaves it. Returns the comment's id.
   */
  comment(
    handle: string,
    text: string,
    options?: CommentOptions,
  ): Result<Changed & { comment: number }>;
  /**
   * The comments, in the order their ranges come, each thread's replies after its first: id,
   * author, date, whether resolved, the paragraph and text each is on, its text (43.6).
   */
  comments(): Result<{ comments: CommentInfo[]; text: string }>;
  /** Replies to comment `id` (its thread) in the session's author's name; the reply's id. */
  replyToComment(id: number, text: string): Result<Changed & { comment: number }>;
  /**
   * Replaces comment `id`'s text. The session's own comment; another's only in a session that
   * reviews changes (ADR-0024).
   */
  editComment(id: number, text: string): Result<Changed>;
  /** Resolves comment `id`'s thread, or reopens it (`resolved` false): anyone's. */
  resolveComment(id: number, resolved?: boolean): Result<Changed>;
  /** Deletes comment `id` with its replies: as `editComment`, another's only when reviewing. */
  deleteComment(id: number): Result<Changed>;
  /** The body's content controls: what a template leaves to be filled, with their values. */
  controls(): Control[];
  /**
   * Fills a content control: the one with this id, else every control with this tag, else with
   * this title. Text for a text control (line breaks only where the control takes them), an
   * item for a list, `yyyy-mm-dd` or any text for a date, true or false for a check box; null
   * or "" empties it. A tracked change. Returns the blocks changed, the controls as they are
   * now, and `unfilled`: those of the name that did not take the value, each with why.
   */
  fillControl(
    name: string,
    value: string | boolean | null,
  ): Result<Changed & { controls: Control[]; unfilled: Unfilled[] }>;
  /**
   * Adds an item to the repeating section `name` names (its id, tag or title), a copy of its
   * last as Word's + adds one. Untracked (Foli does not track a content control's own insertion
   * yet): refused unless the session is `untracked`. Returns the blocks made.
   */
  addControlItem(name: string): Result<Changed>;
  /**
   * Changes the properties of the controls `name` names: title, tag, lock, a list's items, a
   * date's format, a text control's line breaks. Word cannot track them (ADR-0024): refused
   * unless the session is `untracked`.
   */
  setControlProperties(name: string, properties: ControlPropertiesChange): Result<Changed>;
  /**
   * Updates the document's fields (dates, cross-references, tables of contents; page numbers
   * need a layout and are left), and fills its merge fields from `data`. A tracked change.
   */
  updateFields(options?: UpdateFieldsOptions): Result<FieldsReport & { text: string }>;
  /**
   * Inserts a table next to a block (after it by default), its cells' texts given row by row
   * (rows shorter than the longest get empty cells), in Word's Table Grid style unless `style`
   * names another; `header` makes its first row a header row. Returns the table's blocks.
   */
  insertTable(
    handle: string,
    cells: readonly (readonly string[])[],
    options?: InsertTableOptions,
  ): Result<Changed>;
  /**
   * Inserts rows after (or before) row `row` of a table, made like it, with these cells' texts.
   * A table is named by its handle or by a paragraph's in one of its cells; rows and columns
   * are numbered as `read` prints them (`r1 c1`). Returns the table's blocks.
   */
  insertRows(
    handle: string,
    row: number,
    cells: readonly (readonly string[])[],
    where?: "after" | "before",
  ): Result<Changed>;
  /** Deletes a table's rows (`rows`: how many); every row deletes the table. */
  deleteRows(handle: string, rows: readonly number[]): Result<Changed & { rows: number }>;
  /** Sets cells' whole text (a merged cell's is its top cell's). Returns the table's blocks. */
  setCells(handle: string, cells: readonly CellText[]): Result<Changed>;
  /** The table styles there are, by the names `setTableStyle` takes. */
  tableStyles(): string[];
  /** Gives a table a table style by name (capitals do not count), or none (null). */
  setTableStyle(handle: string, style: string | null): Result<Changed>;
  /** Shades a table's cells (`RRGGBB`; null takes it off): all, a row's, a column's or one. */
  shadeCells(handle: string, fill: string | null, options?: ShadeOptions): Result<Changed>;
  /** Makes the first `count` rows a table's header rows, repeated on each page; 0: none. */
  setHeaderRows(handle: string, count: number): Result<Changed>;
  /** Draws cells' borders (or takes them off): all, a row's, a column's or one cell's; tracked. */
  setCellBorders(handle: string, borders: CellBorders, where?: ShadeOptions): Result<Changed>;
  /**
   * Sets Table Properties and Table Style Options (lengths in points): the table's, and its rows'
   * and cells' (all, a row's, a column's or one cell's), tracked as Word tracks them.
   */
  setTableProperties(handle: string, format: TableFormat, where?: ShadeOptions): Result<Changed>;
  /**
   * Inserts `count` (default 1) empty columns after (or before) a grid column. Word cannot
   * track it: refused unless the session is `untracked`, as are the five after it.
   */
  insertColumns(
    handle: string,
    column: number,
    count?: number,
    where?: "after" | "before",
  ): Result<Changed>;
  /** Deletes `count` (default 1) grid columns from `column` (not all of them), untracked. */
  deleteColumns(handle: string, column: number, count?: number): Result<Changed>;
  /** Merges the cells from the first of `cells` to the last (the two), untracked. */
  mergeCells(handle: string, cells: readonly CellPlace[]): Result<Changed>;
  /** Splits a merged cell back into its grid's cells, or any cell `into` so many; untracked. */
  splitCell(
    handle: string,
    row: number,
    column: number,
    into?: { rows: number; columns: number },
  ): Result<Changed>;
  /**
   * Puts a formula in a cell in place of its text, as Word's Formula: `=SUM(ABOVE)`, `=B2*C2`;
   * `format` is the result's number format (`#,##0.00`). A tracked change.
   */
  setFormula(
    handle: string,
    row: number,
    column: number,
    formula: string,
    format?: string,
  ): Result<Changed>;
  /**
   * Sorts a table's rows by one to three columns; with `to`, the paragraphs from `handle` to it,
   * by their parts between tabs. In the order of the text's language; untracked.
   */
  sortTable(handle: string, by: readonly SortBy[], options?: SortTableOptions): Result<Changed>;
  /** Makes the paragraphs `first` to `last` a table, parted at `separator` (guessed); untracked. */
  textToTable(first: string, last: string, separator?: string): Result<Changed>;
  /** Makes a table text, `separator` (a tab) between its cells; untracked. */
  tableToText(handle: string, separator?: string): Result<Changed>;
  /** Makes the rows from `row` on a table of their own, untracked. */
  splitTable(handle: string, row: number): Result<Changed>;
  /** Inserts an empty cell at a place, the others of its row (or column) shifted on; untracked. */
  insertCell(
    handle: string,
    row: number,
    column: number,
    shift?: "row" | "column",
  ): Result<Changed>;
  /** Deletes the cell at a place, the others of its row (or column) shifted back; untracked. */
  deleteCell(
    handle: string,
    row: number,
    column: number,
    shift?: "row" | "column",
  ): Result<Changed>;
  /** Sets a grid column's width in points (the table widens or narrows), untracked. */
  setColumnWidth(handle: string, column: number, width: number): Result<Changed>;
  /**
   * Word's AutoFit, untracked: `contents` (the columns follow their text when Word or a view
   * lays the table out; a session measures none), `window` or `fixed`; or Distribute Columns,
   * `distribute`.
   */
  autoFitTable(
    handle: string,
    mode: "contents" | "window" | "fixed" | "distribute",
  ): Result<Changed>;
  /**
   * Formats a paragraph's text, or `on` text in it (once, or every place with `all`): bold,
   * italic, underline, strike, font, size, color, highlight, a link. What `format` leaves out
   * stays. A tracked formatting change; a link, the text deleted and inserted again with it.
   */
  formatText(handle: string, format: TextFormat, options?: FormatOptions): Result<Changed>;
  /** The body's tracked changes, a line each: `[c12] inserted, Bob (2026-11-20), in [b7]: "…"`. */
  changes(): Result<{ changes: ChangeInfo[]; text: string }>;
  /** Accepts changes by id, or "all" (every story too; `author`: only theirs). */
  acceptChanges(
    ids: readonly number[] | "all",
    options?: ResolveOptions | null,
  ): Result<{ text: string }>;
  /** Rejects changes by id, or "all", as `acceptChanges` accepts them. */
  rejectChanges(
    ids: readonly number[] | "all",
    options?: ResolveOptions | null,
  ): Result<{ text: string }>;
  /**
   * Formats paragraphs (one handle, or several: those next to each other become one list):
   * alignment, line spacing, space before and after, indentation (a list level in a list),
   * list numbering. What `format` leaves out stays. Tracked formatting changes; a list or a
   * style that is there renumbered is not (`ListFormat`, only with `untracked`).
   */
  formatParagraphs(handles: string | readonly string[], format: ParagraphFormat): Result<Changed>;
  /**
   * Inserts a picture or a horizontal line as a paragraph of its own after (or before) a
   * paragraph, a page or section break at its end (or start), a footnote or endnote at its end
   * or after `on` text in it. Tracked as insertions. Returns the blocks it changed or made.
   */
  insertItem(handle: string, item: InsertItem, options?: InsertItemOptions): Result<Changed>;
  /**
   * Changes the page setup of the section `handle`'s block is in (null: every section), tracked
   * as Word tracks it (`w:sectPrChange`; a removed break as its deleted paragraph mark), and the
   * document's settings Word cannot track (`mirrorMargins`, `hyphenation`, `defaultTabStop`,
   * `pageColor`, `watermark`, `properties`), refused unless the session is `untracked`. What
   * `setup` leaves out stays. All or nothing.
   */
  pageSetup(handle: string | null, setup: PageSetup): Result<Changed>;
  /**
   * Changes a picture, shape, text box, chart or equation of the body, named by its handle
   * (`o3`, read gives it in brackets: `[picture o3: Logo]`), as `change` says; with no change,
   * says what it is. Deleting it and changing a picture are tracked; the rest Word cannot track
   * (ADR-0024), refused unless the session is `untracked`. All or nothing.
   */
  object(handle: string, change?: ObjectChange): Result<Changed>;
  /**
   * Marks the document as it is now, to come back to: `rollback` takes back every edit made
   * since, the session's own and those made through `editor`, as if none had been (no tracked
   * change is left of them, and every handle names the block it named). `release` ends the
   * checkpoint and keeps the edits. One or the other, once: a second call throws. Undo is as it
   * was at the checkpoint: what was taken back cannot be undone or redone. `setDocument` on the editor
   * cannot be taken back: `rollback` then throws.
   */
  checkpoint(): Checkpoint;
}

export interface Checkpoint {
  rollback(): void;
  release(): void;
}

/**
 * Opens a document for an agent. The document is validated as `createEditor` does (an older
 * format is migrated); tracking is on from the start, whatever the document's own setting.
 * Throws on a document that does not validate, and on an empty `author`.
 */
export function openSession(document: EditorDocument, options: SessionOptions): Session {
  const { author, extensions, review = false, untracked: allowed = false } = options;
  if (!author.trim()) throw new TypeError("openSession: `author` must name who edits");
  const editor = createEditor({
    document,
    author,
    trackChanges: true,
    // Deleted text is neither read nor found: the agent works on the text as it would be.
    reviewView: "final",
    ...(extensions ? { extensions } : {}),
  });
  // On whatever the document's setting (`settings.trackRevisions`) says, without changing it.
  const track = trackState(editor.state);
  if (track)
    editor.dispatch(
      withTrackState(editor.state.tr, Object.assign({ ...track, on: true }, { pinned: true })),
    );
  const handles = new Handles(editor);

  const context: Context = { editor, handles, author, untracked: allowed };

  /** Headers', footers', text boxes' and notes' handles: `h1`…, `f1`…, `t1`…, `n1`…, each counted across its stories. */
  const counters = { header: { n: 0 }, footer: { n: 0 }, textBox: { n: 0 }, note: { n: 0 } };
  /** Each header's and footer's editor and handles, made when it is first read. */
  const stories = new Map<string, Context & { id: string }>();
  const storyContext = (
    id: string,
    kind: StoryKind | "textBox" | "note",
  ): (Context & { id: string }) | null => {
    let found = stories.get(id);
    // The body's document replaced (`setDocument`): core made the story's editor anew.
    if (found && editor.story(id) !== found.editor) {
      stories.delete(id);
      found = undefined;
    }
    if (!found) {
      const story = editor.story(id);
      if (!story) return null;
      const prefix =
        kind === "header" ? "h" : kind === "footer" ? "f" : kind === "textBox" ? "t" : "n";
      found = {
        id,
        story: id,
        editor: story,
        handles: new Handles(story, prefix, counters[kind], { body: editor, id }),
        author,
        untracked: allowed,
      };
      stories.set(id, found);
    }
    return found;
  };
  // `setDocument` on the body tells without a transaction: every story's handles go with it.
  let lastBody = editor.state.doc;
  editor.subscribe((state, transactions) => {
    if (!transactions.length && state.doc !== lastBody) stories.clear();
    lastBody = state.doc;
  });
  /** The context a handle's block is in: a header's or a footer's, else the body's. */
  const contextOf = (handle: unknown): Context & { id?: string } => {
    const first = Array.isArray(handle) ? handle[0] : handle;
    if (typeof first === "string" && /^[hftn][1-9]\d*$/.test(first))
      for (const story of stories.values()) if (story.handles.issued(first)) return story;
    return context;
  };
  /** Handles of several blocks: all in one story, or why not. */
  const oneStory = (list: unknown): Refusal | null => {
    if (!Array.isArray(list) || list.length < 2) return null;
    const first = contextOf(list[0]);
    return list.every((h) => contextOf(h) === first)
      ? null
      : refuse(
          "invalid",
          "These blocks are in different stories (the body, a header, a footer, a note): one call for each.",
        );
  };
  const NO_REVIEW = refuse(
    "refused",
    "This session does not review changes: a person accepts or rejects them in Word.",
  );
  const NO_COMMENT = refuse(
    "invalid",
    "Word keeps no comments in headers and footers: comment a paragraph of the body.",
  );

  const read = (options: ReadOptions = {}): Result<ReadResult> => {
    // A model's tool call may send null for an object left out.
    const { from, limit, formatting, headers, notes } = options ?? {};
    if (limit !== undefined && !(Number.isInteger(limit) && limit > 0))
      return refuse("invalid", "limit must be a whole number above 0.");
    const all = readBlocks(editor.state, handles);
    let start = 0;
    if (from !== undefined) {
      const target = resolve(context, from);
      if ("ok" in target) return target;
      start = all.findIndex((block) => block.handle === from);
    }
    const blocks = all.slice(start, limit === undefined ? undefined : start + limit);
    const formatted = (list: Block[], where: Context) => {
      if (formatting !== true) return;
      for (const block of list) {
        const node =
          block.kind === "paragraph" ? where.handles.resolve(block.handle)?.node : undefined;
        const own = node
          ? [paragraphFormatting(node), runFormatting(node)].filter(Boolean).join("; ")
          : "";
        if (own) block.formatting = own;
      }
    };
    formatted(blocks, context);
    const next = all[start + blocks.length]?.handle ?? null;
    let text = formatBlocks(blocks);
    // Text boxes' and shapes' text (43.7), after the body, each under the object's handle.
    if (next === null)
      editor.state.doc.descendants((node, pos) => {
        const id = node.attrs.story;
        // A note's reference names its story too: only boxes' and shapes' are read here.
        if (node.type.name !== "textBox" && node.type.name !== "shape") return;
        if (typeof id !== "string" || node.marks.some((m) => m.type.name === "deletion")) return;
        const story = storyContext(id, "textBox");
        if (!story) return;
        const own = readBlocks(story.editor.state, story.handles).map((b) => ({
          ...b,
          story: { id, kind: "textBox" as const },
        }));
        formatted(own, story);
        blocks.push(...own);
        const what = node.type.name === "shape" ? "shape" : "text box";
        text += `\n${what} ${handles.object(pos, node)}:\n${formatBlocks(own)}`;
      });
    // Charts' data (45.5), after the boxes' text, each under the chart's handle.
    if (next === null)
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name !== "graphic" || node.attrs.kind !== "chart") return;
        if (node.marks.some((m) => m.type.name === "deletion")) return;
        const handle = handles.object(pos, node);
        if (handle) text += `\n${chartText(node, handle, CHART_ROWS)}`;
      });
    if (headers === true && next === null)
      for (const use of storyUses(editor.state)) {
        const story = storyContext(use.id, use.kind);
        if (!story) continue;
        const own = readBlocks(story.editor.state, story.handles).map((b) => ({
          ...b,
          story: { id: use.id, kind: use.kind },
        }));
        formatted(own, story);
        blocks.push(...own);
        text += `\n${use.label}:${own.length ? `\n${formatBlocks(own)}` : " empty"}`;
      }
    const envelope = wordContext(editor.state)?.envelope;
    if (notes === true && next === null && envelope)
      for (const note of noteNumbers(editor.state.doc, envelope, { hideDeleted: true })) {
        const story = !note.deleted && storyContext(note.story, "note");
        if (!story) continue;
        const own = readBlocks(story.editor.state, story.handles).map((b) => ({
          ...b,
          story: { id: note.story, kind: note.kind },
        }));
        formatted(own, story);
        blocks.push(...own);
        const where = paragraphHandleAt(editor.state.doc, handles, note.pos);
        const label = `${note.kind} ${note.text || "(its own mark)"}${where ? `, in [${where}]` : ""}`;
        text += `\n${label}:${own.length ? `\n${formatBlocks(own)}` : " empty"}`;
      }
    return { ok: true, text, blocks, next };
  };

  const block = (handle: string): Result<{ block: Block; text: string }> => {
    const where = contextOf(handle);
    const target = resolve(where, handle);
    if ("ok" in target) return target;
    const { blocks, text } = changed(where, [handle]);
    return { ok: true, block: blocks[0] as Block, text };
  };

  const checkpoint = (): Checkpoint => {
    const start = editor.state.doc;
    const ends = handles.snapshot();
    const storyEnds = [...stories.values()].map((s) => [s.handles, s.handles.snapshot()] as const);
    // What the document holds besides its body (styles, numbering…), and undo's own state: a
    // rollback puts both back as they are now. The history plugin is found by its key's name
    // (core does not export the key): its state, given back to it, is taken as it is.
    const envelope = wordContext(editor.state)?.envelope;
    const history = editor.state.plugins.find((plugin) => plugin.key.name === "history");
    const undo = history?.key.getState(editor.state);
    // What the edits change outside the body (a comment's text, a note, a header): each such
    // step, inverted. The body's own steps are not kept: it is put back whole, so a run of
    // any number of edits costs a rollback the same, and holds no document but the first.
    const aside: Step[] = [];
    let changed = false;
    let lost = false;
    let over = false;
    let last = start;
    const stop = editor.subscribe((state, transactions) => {
      // A document replaced tells without a transaction: there are no steps to take back.
      if (!transactions.length && state.doc !== last) lost = true;
      last = state.doc;
      if (transactions.length) changed = true;
      for (const tr of transactions)
        for (const [i, step] of tr.steps.entries()) {
          const from = tr.docBefore(i);
          if (tr.docBefore(i + 1) === from) aside.push(step.invert(from));
        }
    });
    const end = () => {
      if (over) throw new Error("checkpoint: already rolled back or released");
      over = true;
      stop();
    };
    return {
      release: end,
      rollback() {
        end();
        if (lost)
          throw new Error("checkpoint: the document was replaced, it cannot be rolled back");
        if (changed) {
          // The body as it was, in one step, and what changed beside it undone, last first: one
          // change that is not tracked.
          const tr = editor.state.tr;
          tr.replace(0, tr.doc.content.size, new Slice(start.content, 0, 0));
          for (const step of aside.reverse()) tr.step(step);
          // Marked as an undo, which it is: core's rules for content controls let an undo
          // put back what no edit may write (a list's placeholder, a check box's glyph).
          tr.setMeta(untracked, true).setMeta("historyOp", "undo");
          // Undo as it was: neither this change nor those it takes back are steps of it.
          if (history) tr.setMeta(history.key, undo);
          else tr.setMeta("addToHistory", false);
          // The inverted envelope steps put the envelope back; this only makes sure of it.
          if (envelope && wordContext(editor.state)?.envelope !== envelope)
            withEnvelope(tr, envelope);
          editor.dispatch(tr);
        }
        if (!editor.state.doc.eq(start))
          throw new Error("checkpoint: the rollback did not give the document back");
        handles.restore(ends);
        for (const [own, snapshot] of storyEnds) own.restore(snapshot);
      },
    };
  };

  /** An operation of several edits, all or none: a refusal takes back what it did before it. */
  const whole = <T>(operation: () => Result<T>): Result<T> => {
    const point = checkpoint();
    let result: Result<T>;
    try {
      result = operation();
    } catch (error) {
      point.release();
      throw error;
    }
    if (result.ok) point.release();
    else point.rollback();
    return result;
  };

  const session: Session = {
    checkpoint,
    editor,
    author,
    reviewing: review,
    untracked: allowed,
    get protection() {
      return documentProtection(editor.state)?.kind ?? null;
    },
    changes: () => (review ? { ok: true, ...listChanges(context) } : NO_REVIEW),
    acceptChanges: (ids, options) =>
      review ? resolveChanges(context, ids, true, options) : NO_REVIEW,
    rejectChanges: (ids, options) =>
      review ? resolveChanges(context, ids, false, options) : NO_REVIEW,
    document: () => editor.getDocument(),
    read,
    block,
    replaceText: (handle, find, replacement, options) =>
      replaceText(contextOf(handle), handle, find, replacement, options),
    insertAfter: (handle, paragraphs) => insert(contextOf(handle), handle, paragraphs, "after"),
    insertBefore: (handle, paragraphs) => insert(contextOf(handle), handle, paragraphs, "before"),
    deleteBlock: (handle) => deleteBlock(contextOf(handle), handle),
    moveBlock: (handle, to, where) => moveBlock(contextOf(handle), handle, to, where),
    target: (handle) => {
      const where = contextOf(handle);
      const found = resolve(where, handle);
      if ("ok" in found) return found;
      // Its content: a paragraph's text, a table's cells; in its story, for a header's.
      const { pos, node } = found;
      const story = where.id ?? null;
      return { ok: true, target: { story, from: pos + 1, to: pos + node.nodeSize - 1 } };
    },
    styles: () => styles(context),
    styleList: () => styleList(context),
    editStyle: (name, change) => whole(() => editStyle(context, name, change)),
    look: () => look(context),
    setLook: (change) => whole(() => setLook(context, change)),
    setStyle: (handle, style) => setStyle(contextOf(handle), handle, style),
    comment: (handle, text, options) => {
      const where = contextOf(handle);
      if (where === context) return comment(context, handle, text, options);
      const kind = wordContext(editor.state)?.stories.get(where.id ?? "")?.kind;
      if (kind === "footnote" || kind === "endnote")
        return refuse(
          "invalid",
          "Comments are anchored in the body: comment the paragraph whose [note] this is.",
        );
      if (kind === "textBox")
        return refuse(
          "invalid",
          "Comments are anchored in the body: comment the paragraph the text box or shape is in.",
        );
      return NO_COMMENT;
    },
    comments: () => commentList(context),
    replyToComment: (id, text) => reply(context, id, text),
    editComment: (id, text) => edit(context, id, text, review),
    resolveComment: (id, resolved = true) => resolveThread(context, id, resolved !== false),
    deleteComment: (id) => remove(context, id, review),
    controls: () => controls(context),
    fillControl: (name, value) => fillControl(context, name, value),
    addControlItem: (name) => whole(() => addControlItem(context, name)),
    setControlProperties: (name, properties) =>
      whole(() => setControlProps(context, name, properties)),
    updateFields: (options) => updateFields(context, options),
    insertTable: (handle, cells, options) =>
      whole(() => insertTable(contextOf(handle), handle, cells, options)),
    insertRows: (handle, row, cells, where) =>
      whole(() => insertRows(contextOf(handle), handle, row, cells, where)),
    deleteRows: (handle, rows) => whole(() => deleteRows(contextOf(handle), handle, rows)),
    setCells: (handle, cells) => whole(() => setCells(contextOf(handle), handle, cells)),
    tableStyles: () => tableStyles(editor.state),
    setTableStyle: (handle, style) => setTableStyle(contextOf(handle), handle, style),
    shadeCells: (handle, fill, options) => shadeCells(contextOf(handle), handle, fill, options),
    setHeaderRows: (handle, count) => setHeaderRows(contextOf(handle), handle, count),
    setCellBorders: (handle, borders, where) =>
      setCellBorders(contextOf(handle), handle, borders, where),
    setTableProperties: (handle, format, where) =>
      whole(() => setTableProperties(contextOf(handle), handle, format, where)),
    insertColumns: (handle, column, count, where) =>
      whole(() => insertColumns(contextOf(handle), handle, column, count, where)),
    deleteColumns: (handle, column, count) =>
      whole(() => deleteColumns(contextOf(handle), handle, column, count)),
    mergeCells: (handle, cells) => whole(() => mergeCells(contextOf(handle), handle, cells)),
    splitCell: (handle, row, column, into) =>
      whole(() => splitCell(contextOf(handle), handle, row, column, into)),
    setFormula: (handle, row, column, formula, format) =>
      whole(() => setFormula(contextOf(handle), handle, row, column, formula, format)),
    sortTable: (handle, by, options) =>
      oneStory([handle, options?.to ?? handle]) ??
      whole(() => sortTable(contextOf(handle), handle, by, options)),
    textToTable: (first, last, separator) =>
      oneStory([first, last]) ?? whole(() => textToTable(contextOf(first), first, last, separator)),
    tableToText: (handle, separator) =>
      whole(() => tableToText(contextOf(handle), handle, separator)),
    splitTable: (handle, row) => whole(() => splitTable(contextOf(handle), handle, row)),
    insertCell: (handle, row, column, shift) =>
      whole(() => shiftCells(contextOf(handle), handle, row, column, "insert", shift)),
    deleteCell: (handle, row, column, shift) =>
      whole(() => shiftCells(contextOf(handle), handle, row, column, "delete", shift)),
    setColumnWidth: (handle, column, width) =>
      whole(() => setColumnWidth(contextOf(handle), handle, column, width)),
    autoFitTable: (handle, mode) => whole(() => autoFitTable(contextOf(handle), handle, mode)),
    insertItem: (handle, item, options) =>
      whole(() => insertItem(contextOf(handle), handle, item, options)),
    formatParagraphs: (handles, format) =>
      oneStory(handles) ?? whole(() => formatParagraphs(contextOf(handles), handles, format)),
    formatText: (handle, format, options) =>
      whole(() => formatText(contextOf(handle), handle, format, options)),
    pageSetup: (handle, setup) => whole(() => pageSetup(contextOf(handle), handle, setup)),
    object: (handle, change) => {
      // Every object named before the checkpoint: a refusal's rollback keeps their handles.
      readBlocks(editor.state, handles);
      return whole(() => changeObject(context, handle, change));
    },
  };
  // What the document's protection refuses (56.7): said before it is tried; and where it lets only
  // a part of it be done (a field of a form in a header, which is closed), none of it is.
  for (const name of EDITS) {
    const own = session[name] as (...args: unknown[]) => Result;
    const guarded = (...args: unknown[]): Result => {
      const kind = session.protection;
      if (!kind || (name === "object" && !changes(args[1]))) return own(...args);
      const allowed = ALLOWED[kind];
      if (allowed ? !allowed.has(name) : name === "acceptChanges" || name === "rejectChanges")
        return refuse("refused", PROTECTED[kind]);
      const point = checkpoint();
      let refused = false;
      const stop = onRefusedEdit(editor, () => {
        refused = true;
      });
      try {
        const result = own(...args);
        if (refused || !result.ok) point.rollback();
        else point.release();
        return refused ? refuse("refused", PROTECTED[kind]) : result;
      } catch (error) {
        point.release();
        throw error;
      } finally {
        stop();
      }
    };
    Object.assign(session, { [name]: guarded });
  }
  return session;
}

/** Whether an object is to be changed, not only asked about (the tool gives an empty change). */
const changes = (change: unknown): boolean =>
  change !== undefined &&
  (!change || typeof change !== "object" || Object.values(change).some((v) => v !== undefined));

/** The operations that change the document. */
const EDITS = [
  "acceptChanges",
  "rejectChanges",
  "replaceText",
  "insertAfter",
  "insertBefore",
  "deleteBlock",
  "moveBlock",
  "editStyle",
  "setLook",
  "setStyle",
  "comment",
  "replyToComment",
  "editComment",
  "resolveComment",
  "deleteComment",
  "fillControl",
  "addControlItem",
  "setControlProperties",
  "updateFields",
  "insertTable",
  "insertRows",
  "deleteRows",
  "setCells",
  "setTableStyle",
  "shadeCells",
  "setHeaderRows",
  "setCellBorders",
  "setTableProperties",
  "insertColumns",
  "deleteColumns",
  "mergeCells",
  "splitCell",
  "setFormula",
  "sortTable",
  "textToTable",
  "tableToText",
  "splitTable",
  "insertCell",
  "deleteCell",
  "setColumnWidth",
  "autoFitTable",
  "insertItem",
  "formatParagraphs",
  "formatText",
  "pageSetup",
  "object",
] as const satisfies readonly (keyof Session)[];

/** What each protection lets be done; null: all but accepting and rejecting. */
const ALLOWED: Readonly<Record<ProtectionKind, ReadonlySet<string> | null>> = {
  readOnly: new Set(),
  comments: new Set([
    "comment",
    "replyToComment",
    "editComment",
    "resolveComment",
    "deleteComment",
  ]),
  forms: new Set(["fillControl", "addControlItem"]),
  trackedChanges: null,
};
const PERSON = "Only a person can stop the protection (Word: Review, Restrict Editing).";
/** What each kind of protection lets an agent do, in words: a refusal's, and for who opens it. */
export const PROTECTED: Readonly<Record<ProtectionKind, string>> = {
  readOnly: `The document is protected as read-only: nothing in it can be changed. ${PERSON}`,
  comments: `The document is protected: only comments can be added. Say in a comment what to change. ${PERSON}`,
  forms: `The document is a protected form: only its content controls in the body can be filled. ${PERSON}`,
  trackedChanges: `The document is protected for tracked changes: none can be accepted or rejected. ${PERSON}`,
};
