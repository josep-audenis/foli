/**
 * The tools (ADR-0013): what a model is given to edit a session's document, with the words it
 * reads (names, descriptions, JSON Schemas, the instructions). An app running its own model
 * loop gives it `agentTools(session)`; `@folijs/mcp` serves the same definitions, and its code
 * mode (`run`) gets its methods from them.
 */
import { OBJECT_WRAPS, UNDERLINE_STYLES } from "@folijs/core";
import { CASES, SCRIPTS } from "./formatting.js";
import type { Changed } from "./operations.js";
import { BORDER_STYLES, SIDES, TAB_ALIGNMENTS, TAB_LEADERS } from "./paragraphs.js";
import type { Ok, Result } from "./result.js";
import { invalid, type JsonSchema, type JsonSchemaOrAny } from "./schema.js";
import type { Session } from "./session.js";
import type { Control } from "./templates.js";

/** Blocks the `read` tool gives when it is not told how many. */
export const READ_LIMIT = 200;

/**
 * What to say to the model once, before the tools (a system prompt's part). Each tool's
 * description stands without it.
 */
export const INSTRUCTIONS = `These tools read and edit Word documents (.docx). Every edit is a tracked change a person will accept or reject in Word: change only what the task asks, and use comment to explain a change that is not obvious.

Work on what read shows. read gives the document a line per block:
  [b7] Clause, 1.1, changed: text
[b7] is the block's handle: pass it to the other tools. After it come where the block is in a table (r1 c1: row and grid column; c1-2 a cell spanning two; "merged down" or "merged up" a vertical merge, its text in the top cell), its style, its list number, "changed" if it has tracked changes, its comments; after the colon, its text. ↵ is a line break. A line "table, 3 rows, 2 columns" is a table: its cells' blocks follow, indented. A line "not editable: …" is content you cannot change.
Words in brackets ([picture o1: Logo], [note], [empty: Offer date]) are not text: never put them in find. o1 is a picture's, shape's, text box's, chart's or equation's handle for the object tool; [empty: …] is a content control to fill with fill_control; «Name» is a merge field to fill with update_fields.
A handle stays its block's while you edit; a deleted block's is refused. A tool that changes the document returns the blocks it changed as they are now: do not read again to check (after update_fields do: it returns none). When a tool refuses, its message says what to do instead: follow it.
read shows the body, then its text boxes' and shapes' text (handles t1…); read with headers also shows the headers and footers after the body (in a read in parts, after its last part), their handles h1, f1…, which the same tools edit: no comments, breaks or notes go there, and their content controls are not filled. read with notes shows the notes' text last, each under its number and the block of its [note], their handles n1…, which the same tools edit.`;

/** What a tool answers the model: text, and whether it is a refusal. */
export interface ToolAnswer {
  text: string;
  isError?: boolean;
}

/** A tool bound to a session: give the model its name, description and schema; call `run`. */
export interface AgentTool {
  name: string;
  /** For the model: what it does, when to use it, what it returns. */
  description: string;
  /** Its arguments, as a JSON Schema object. */
  inputSchema: JsonSchema & { type: "object" };
  /** Does what the model asked; arguments that do not fit the schema are refused in words. */
  run(args?: Record<string, unknown>): ToolAnswer;
}

/**
 * A method of code mode's `doc` (ADR-0010): what a script calls instead of a tool. A refusal
 * is thrown as an `Error` with its message.
 */
export interface ScriptMethod {
  name: string;
  /** Its line in the summary of `doc` a model is given; "" when another method's line says it. */
  signature: string;
  /**
   * What a run counts of it: `edit`, the blocks its value's `blocks` are; `insert`, those and
   * how many; `delete`, a block deleted or emptied; `fields`, fields updated.
   */
  effect?: "edit" | "insert" | "delete" | "fields";
  call(session: Session, args: readonly unknown[], host?: ToolHost): unknown;
}

/**
 * What the app gives the tools that the document does not hold (23.6): a picture's bytes for a
 * path the model names. Without it, pictures are refused.
 */
export interface ToolHost {
  picture?(path: string): Result<{ data: Uint8Array; contentType?: string }>;
}

/** A tool over any session: what `agentTools` binds, and what a server serves. */
export interface ToolDefinition {
  name: string;
  description: string;
  inputSchema: JsonSchema & { type: "object" };
  /**
   * Arguments are taken as checked against `inputSchema` (`invalid` first: `agentTools` does);
   * others may be there.
   */
  run(session: Session, args: Record<string, unknown>, host?: ToolHost): ToolAnswer;
  /** Its methods in code mode, in the order they are listed. */
  methods: readonly ScriptMethod[];
  /** Only for a session that reviews changes (`SessionOptions.review`, 23.8). */
  review?: true;
  /**
   * It makes changes Word cannot track (ADR-0024): `toolsFor` ends its description with what
   * the session does with them.
   */
  untracked?: true;
  /**
   * What only a session making untracked edits is given: `toolsFor` leaves these kinds of
   * `what`, these options and methods out of one that refuses them, and ends the description
   * with `off`; else with `on`.
   */
  untrackedParts?: {
    kinds?: readonly string[];
    options: readonly string[];
    methods?: readonly string[];
    on: string;
    off: string;
  };
}

/** An object of fields a description names, and null. */
const OBJECT: JsonSchema = { type: "object", additionalProperties: true };
const NULL: JsonSchema = { type: "null" };

/** What a tool's description says of changes Word cannot track, by the session's option. */
const UNTRACKED_SAID = {
  off: "This session refuses what Word cannot track.",
  on: "This session makes what Word cannot track untracked, and the answer lists it: tell the person.",
};

/** A watermark's picture: its path, read by the host, as `insert`'s picture. */
const watermarkPicture = (
  setup: unknown,
  host: ToolHost | undefined,
): Result<{ setup: Record<string, unknown> }> => {
  const s = (setup ?? {}) as Record<string, unknown>;
  const w = s.watermark as Record<string, unknown> | null | undefined;
  if (!w || typeof w !== "object" || !("picture" in w)) return { ok: true, setup: s };
  if (!host?.picture)
    return {
      ok: false,
      code: "invalid",
      message: "Pictures cannot be used here: the app gives no files.",
    };
  const file = host.picture(String(w.picture));
  if (!file.ok) return file;
  return {
    ok: true,
    setup: {
      ...s,
      watermark: {
        ...w,
        picture: file.data,
        ...(file.contentType ? { contentType: file.contentType } : {}),
      },
    },
  };
};

const HANDLE: JsonSchema = {
  type: "string",
  description: "The block's handle, from a read line: b7.",
};
const args = (
  properties: Record<string, JsonSchemaOrAny>,
  required: readonly string[] = [],
): JsonSchema & { type: "object" } => ({
  type: "object",
  properties,
  required,
  additionalProperties: false,
});

/** A result of the library as a tool's: its text, or its refusal's message. */
const told = (
  result: { ok: true; text: string } | { ok: false; message: string },
  more = "",
): ToolAnswer =>
  result.ok ? { text: result.text + more } : { text: result.message, isError: true };

/** A result for a script: its refusal thrown. */
const given = <T>(result: Result<T>): Ok<T> => {
  if (!result.ok) throw new Error(result.message);
  return result;
};

const control = (c: Control) =>
  [
    `${c.name} (${c.kind}${c.readOnly ? ", locked" : ""}), in [${c.block}]: `,
    c.empty ? "empty" : JSON.stringify(c.value),
    c.items ? `; one of ${c.items.map((i) => JSON.stringify(i)).join(", ")}` : "",
    c.name !== c.id ? `; id ${JSON.stringify(c.id)}` : "",
  ].join("");

// A script's arguments are JSON of any shape: the library refuses what does not fit, as it does
// for a tool, so they are passed as they come.
type Args = readonly [never, never, never, never];

/**
 * Code mode's methods for edit_table's actions of 43.5: each the session's method of its name,
 * answering its blocks and the untracked changes it made.
 */
const TABLE_METHODS: readonly ScriptMethod[] = (
  [
    ["setCellBorders", "(table, borders, { row?, column? }): { blocks }"],
    ["setTableProperties", "(table, properties, { row?, column? }): { blocks }"],
    [
      "insertColumns",
      "(table, column, count?, where?)   // and the five below: { blocks, untracked? }, untracked: what Word cannot track it made",
    ],
    ["deleteColumns", "(table, column, count?)"],
    ["mergeCells", "(table, [{ row, column }, { row, column }])"],
    ["splitCell", "(table, row, column)"],
    ["setColumnWidth", "(table, column, width)"],
    ["autoFitTable", "(table, mode)"],
  ] as const
).map(([name, params]) => ({
  name,
  signature: `doc.${name}${params}`,
  effect: "edit",
  call(session, a: Args) {
    const method = session[name] as (...args: readonly unknown[]) => Result<Changed>;
    const { blocks, untracked } = given(method(...a));
    return { blocks, ...(untracked ? { untracked } : {}) };
  },
}));

/** The tools, in the order a model is given them. */
export const AGENT_TOOLS: readonly ToolDefinition[] = [
  {
    name: "read",
    description: `Reads an open document: its body as it would be with every tracked change accepted, a line per block, each starting with its handle. Reads ${READ_LIMIT} blocks unless limit says otherwise; a long document is read in parts with from.`,
    inputSchema: args({
      from: { ...HANDLE, description: "Start at this block's handle. Default: the first block." },
      limit: {
        type: "integer",
        minimum: 1,
        maximum: 2000,
        description: "At most this many blocks.",
      },
      formatting: {
        type: "boolean",
        description:
          "Also each paragraph's own formatting (bold, font, size…), on a line under it.",
      },
      headers: {
        type: "boolean",
        description:
          "Also read the headers and footers after the body (in parts: after the last part), each under a line saying where it is used. Their handles are h1, f1…; the other tools edit them as the body's, but for comments, breaks, notes and content controls.",
      },
      notes: {
        type: "boolean",
        description: "Also the notes' text, last (handles n1…).",
      },
    }),
    run(session, { from, limit, formatting, headers, notes }) {
      const result = session.read({
        ...(from === undefined ? {} : { from: from as string }),
        limit: (limit as number | undefined) ?? READ_LIMIT,
        ...(formatting === true ? { formatting: true } : {}),
        ...(headers === true ? { headers: true } : {}),
        ...(notes === true ? { notes: true } : {}),
      });
      return told(result, result.ok && result.next ? `\n(more: read from "${result.next}")` : "");
    },
    methods: [
      {
        name: "blocks",
        signature:
          "doc.blocks({ formatting?, headers?, notes? }): Block[]   // the body's blocks, then headers' and footers', then notes' (each with story), as they read now (a copy: call again after edits)",
        call: (session, [a]: Args) => {
          const options = (a ?? {}) as { formatting?: unknown; headers?: unknown; notes?: unknown };
          return given(
            session.read({
              formatting: options.formatting === true,
              headers: options.headers === true,
              notes: options.notes === true,
            }),
          ).blocks;
        },
      },
      {
        name: "block",
        signature: "doc.block(handle): Block",
        call: (session, [a]: Args) => given(session.block(a)).block,
      },
    ],
  },
  {
    name: "replace_text",
    description:
      'Replaces text in one paragraph, or everywhere, as a tracked change. find is the text exactly as read shows it, in the block once (or pass all); in an empty paragraph, "". The replacement takes the formatting of what it replaces; "" deletes.',
    inputSchema: args(
      {
        handle: HANDLE,
        find: { type: "string", description: "The text to replace, exactly as read shows it." },
        replacement: {
          type: "string",
          description: 'The new text. ↵ is a line break. "" deletes.',
        },
        all: { type: "boolean", description: "Replace every place find is in the block." },
        everywhere: {
          type: "boolean",
          description:
            "Instead of handle: every place in the document, headers, footers and notes too.",
        },
        matchCase: {
          type: "boolean",
          description: "false: any capitals, the replacement following the found text's.",
        },
        wholeWord: { type: "boolean", description: "Whole words only." },
      },
      ["find", "replacement"],
    ),
    run(session, { handle, find, replacement, all, everywhere, matchCase, wholeWord }) {
      if ((everywhere === true) === (handle !== undefined))
        return { text: "replace_text takes handle, or everywhere: true, not both.", isError: true };
      return told(
        session.replaceText(
          everywhere === true ? null : (handle as string),
          find as string,
          replacement as string,
          {
            all: all === true,
            ...(matchCase === false ? { matchCase: false } : {}),
            ...(wholeWord === true ? { wholeWord: true } : {}),
          },
        ),
      );
    },
    methods: [
      {
        name: "replaceText",
        signature:
          "doc.replaceText(handle | null, find, replacement, { all?, matchCase?, wholeWord? }): { blocks, replaced, refused }   // null: everywhere; places changed, and not (locked)",
        effect: "edit",
        call(session, [a, b, c, d]: Args) {
          const { blocks, replaced, refused } = given(session.replaceText(a, b, c, d));
          return { blocks, replaced, refused };
        },
      },
    ],
  },
  {
    name: "insert_paragraphs",
    description:
      "Inserts new paragraphs before or after any block, as a tracked change, each formatted like the paragraph it goes next to, numbering included (after a heading: body text), unless it names a style. Returns the new blocks.",
    inputSchema: args(
      {
        handle: HANDLE,
        where: { type: "string", enum: ["after", "before"], description: "Default: after." },
        paragraphs: {
          type: "array",
          description: "The paragraphs, in order: each its text, or its text and a style.",
          items: {
            anyOf: [
              { type: "string" },
              {
                type: "object",
                properties: {
                  text: { type: "string" },
                  style: {
                    type: "string",
                    description: "A paragraph style's name, as read or list_styles shows it.",
                  },
                },
                required: ["text"],
                additionalProperties: false,
              },
            ],
          },
        },
      },
      ["handle", "paragraphs"],
    ),
    run: (session, { handle, where, paragraphs }) =>
      told(
        where === "before"
          ? session.insertBefore(handle as string, paragraphs as string[])
          : session.insertAfter(handle as string, paragraphs as string[]),
      ),
    methods: [
      {
        name: "insertAfter",
        signature:
          'doc.insertAfter(handle, paragraphs): { blocks }    // paragraphs: "text" | { text, style? } | a list of them; blocks: the new ones',
        effect: "insert",
        call: (session, [a, b]: Args) => ({ blocks: given(session.insertAfter(a, b)).blocks }),
      },
      {
        name: "insertBefore",
        signature: "doc.insertBefore(handle, paragraphs): { blocks }",
        effect: "insert",
        call: (session, [a, b]: Args) => ({ blocks: given(session.insertBefore(a, b)).blocks }),
      },
    ],
  },
  {
    name: "delete_block",
    description:
      "Deletes a paragraph, or a table with its cells, as a tracked change. A paragraph that must stay (the last of the document or a cell, one before a table or ending a section) is emptied instead.",
    inputSchema: args({ handle: HANDLE }, ["handle"]),
    run: (session, { handle }) => told(session.deleteBlock(handle as string)),
    methods: [
      {
        name: "deleteBlock",
        signature: "doc.deleteBlock(handle): { text }                  // what was done",
        effect: "delete",
        call: (session, [a]: Args) => ({ text: given(session.deleteBlock(a)).text }),
      },
    ],
  },
  {
    name: "move_block",
    description:
      "Moves a block of the body, or a heading with the blocks under it, after (or before) the block to, as a tracked move. Returns the moved blocks with their new handles.",
    inputSchema: args(
      {
        handle: HANDLE,
        to: { ...HANDLE, description: "The block to move it next to." },
        where: { type: "string", enum: ["after", "before"], description: "Default: after." },
      },
      ["handle", "to"],
    ),
    run: (session, { handle, to, where }) =>
      told(
        session.moveBlock(handle as string, to as string, where === "before" ? "before" : "after"),
      ),
    methods: [
      {
        name: "moveBlock",
        signature: 'doc.moveBlock(handle, to, where?): { blocks }   // where: "after" | "before"',
        effect: "edit",
        call: (session, [a, b, c]: Args) => ({ blocks: given(session.moveBlock(a, b, c)).blocks }),
      },
    ],
  },
  {
    name: "set_style",
    description:
      "Puts a paragraph in a style (Heading 2, Normal…), as a tracked formatting change.",
    inputSchema: args(
      {
        handle: HANDLE,
        style: {
          type: "string",
          description: "The style's name, as read or list_styles shows it; capitals do not count.",
        },
      },
      ["handle", "style"],
    ),
    run: (session, { handle, style }) => told(session.setStyle(handle as string, style as string)),
    methods: [
      { name: "styles", signature: "doc.styles(): string[]", call: (session) => session.styles() },
      {
        name: "setStyle",
        signature: "doc.setStyle(handle, style): { blocks }",
        effect: "edit",
        call: (session, [a, b]: Args) => ({ blocks: given(session.setStyle(a, b)).blocks }),
      },
    ],
  },
  {
    name: "list_styles",
    description:
      "Lists the paragraph styles of an open document, by the names set_style and insert_paragraphs take.",
    inputSchema: args({}),
    run: (session) => ({ text: session.styles().join("\n") }),
    methods: [],
  },
  {
    name: "comment",
    description:
      "Comments, in the margin as in Word; not tracked changes. add (the default): a comment on a paragraph, or on text in it, to explain a change or ask the reader; a deleted block takes none. list: every comment and reply. reply, edit, resolve, reopen, delete: comment id (delete takes its replies).",
    inputSchema: args({
      action: {
        type: "string",
        enum: ["add", "list", "reply", "edit", "resolve", "reopen", "delete"],
        description: "Default: add.",
      },
      handle: HANDLE,
      text: {
        type: "string",
        description: "add, reply, edit: the comment. A line break starts a new paragraph.",
      },
      on: {
        type: "string",
        description:
          "add: text of the block to anchor the comment to, exactly as read shows it, there once.",
      },
      id: { type: "integer", description: "[3] in list is 3." },
    }),
    run(session, { action = "add", handle, text, on, id }) {
      if (action === "list") return told(session.comments());
      if (action === "add") {
        if (handle === undefined || text === undefined)
          return { text: "add needs handle and text.", isError: true };
        return told(
          session.comment(
            handle as string,
            text as string,
            on === undefined ? {} : { on: on as string },
          ),
        );
      }
      if (id === undefined) return { text: `${action as string} needs id.`, isError: true };
      const n = id as number;
      if ((action === "reply" || action === "edit") && text === undefined)
        return { text: `${action} needs text.`, isError: true };
      return told(
        action === "reply"
          ? session.replyToComment(n, text as string)
          : action === "edit"
            ? session.editComment(n, text as string)
            : action === "delete"
              ? session.deleteComment(n)
              : session.resolveComment(n, action === "resolve"),
      );
    },
    methods: [
      {
        name: "comment",
        signature:
          "doc.comment(handle, text, { on? }): { blocks, comment }   // comment: the new comment's id",
        effect: "edit",
        call(session, [a, b, c]: Args) {
          const { blocks, comment } = given(session.comment(a, b, c));
          return { blocks, comment };
        },
      },
      {
        name: "comments",
        signature:
          "doc.comments(): { id, author, date?, parent?, resolved, block, on, text }[]; doc.replyToComment(id, text), editComment(id, text), resolveComment(id, resolved = true), deleteComment(id): { blocks, comment? }",
        call: (session) => given(session.comments()).comments,
      },
      {
        name: "replyToComment",
        signature: "",
        effect: "edit",
        call(session, [a, b]: Args) {
          const { blocks, comment } = given(session.replyToComment(a, b));
          return { blocks, comment };
        },
      },
      {
        name: "editComment",
        signature: "",
        call: (session, [a, b]: Args) => ({ blocks: given(session.editComment(a, b)).blocks }),
      },
      {
        name: "resolveComment",
        signature: "",
        call: (session, [a, b]: Args) => ({
          blocks: given(session.resolveComment(a, b)).blocks,
        }),
      },
      {
        name: "deleteComment",
        signature: "",
        effect: "edit",
        call: (session, [a]: Args) => ({ blocks: given(session.deleteComment(a)).blocks }),
      },
    ],
  },
  {
    name: "list_controls",
    description:
      "Lists the content controls: the blanks a template leaves to fill ([empty: Title] in a read), each with its name for fill_control, kind, value, a list's items and its block.",
    inputSchema: args({}),
    run(session) {
      const all = session.controls();
      return {
        text: all.length ? all.map(control).join("\n") : "The document has no content controls.",
      };
    },
    methods: [
      {
        name: "controls",
        signature:
          "doc.controls(): Control[]                          // { id, name, kind, value, empty, items?, readOnly, block }",
        call: (session) => session.controls(),
      },
    ],
  },
  {
    name: "fill_control",
    untracked: true,
    description:
      "Fills a content control, as a tracked change: text, one of a list's items, a date as yyyy-mm-dd, true or false for a check box; null empties it. name is from list_controls (all controls of that name are filled; an id fills that one).",
    untrackedParts: {
      options: ["addItem", "properties"],
      methods: ["addControlItem", "setControlProperties"],
      on: "Untracked, in place of value: addItem adds an item to a repeating section; properties changes the control's.",
      off: "Adding a repeating section's item and changing a control's properties need --untracked.",
    },
    inputSchema: args(
      {
        name: { type: "string", description: "The control's name, title or id." },
        value: {
          anyOf: [{ type: "string" }, { type: "boolean" }, { type: "null" }],
          description: "The value: text, true or false, or null to empty the control.",
        },
        addItem: { type: "boolean", description: "A repeating section: add an item." },
        properties: {
          ...OBJECT,
          description:
            "{ title, tag, lock (unlocked, sdtLocked, contentLocked, sdtContentLocked), items (a list's), dateFormat, multiLine }, each optional.",
        },
      },
      ["name"],
    ),
    run(session, { name, value, addItem, properties }) {
      if (addItem === true) return told(session.addControlItem(name as string));
      if (properties !== undefined)
        return told(session.setControlProperties(name as string, properties as never));
      if (value === undefined)
        return { text: "fill_control needs value, addItem or properties.", isError: true };
      const result = session.fillControl(name as string, value as string | boolean | null);
      return told(result, result.ok ? `\n${result.controls.map(control).join("\n")}` : "");
    },
    methods: [
      {
        name: "fillControl",
        signature:
          "doc.fillControl(name, value): { blocks, controls, unfilled }   // unfilled: those that did not take it, with why",
        effect: "edit",
        call(session, [a, b]: Args) {
          const { blocks, controls, unfilled } = given(session.fillControl(a, b));
          return { blocks, controls, unfilled };
        },
      },
      {
        name: "addControlItem",
        signature:
          "doc.addControlItem(name): { blocks, untracked? }   // a repeating section's new item",
        effect: "insert",
        call(session, [a]: Args) {
          const { blocks, untracked } = given(session.addControlItem(a));
          return { blocks, ...(untracked ? { untracked } : {}) };
        },
      },
      {
        name: "setControlProperties",
        signature:
          "doc.setControlProperties(name, properties): { blocks, untracked? }   // properties: fill_control's",
        effect: "edit",
        call(session, [a, b]: Args) {
          const { blocks, untracked } = given(session.setControlProperties(a, b));
          return { blocks, ...(untracked ? { untracked } : {}) };
        },
      },
    ],
  },
  {
    name: "update_fields",
    description:
      "Fills the merge fields («Name» in a read) from data and updates the other fields (dates, cross-references), as tracked changes; a table of contents only with contents. Says what was updated; read again to see the text.",
    inputSchema: args({
      data: {
        type: "object",
        description: 'Merge field names with their values: { "FirstName": "Ada" }.',
        additionalProperties: true,
      },
      contents: {
        type: "boolean",
        description:
          "Build the tables of contents again from the headings as they are now. Their entries become new blocks with new handles, and their page numbers stay empty until Word updates the field: say so to the reader. Default: false.",
      },
    }),
    run: (session, { data, contents }) =>
      told(
        session.updateFields({
          ...(data === undefined ? {} : { data: data as Record<string, string> }),
          ...(contents === true ? { contents: true } : {}),
        }),
      ),
    methods: [
      {
        name: "updateFields",
        signature:
          "doc.updateFields({ data?, contents? }): { updated, unchanged, rebuilt, text }   // counts, and a sentence",
        effect: "fields",
        call(session, [a]: Args) {
          const { updated, unchanged, rebuilt, text } = given(session.updateFields(a));
          return { updated, unchanged, rebuilt, text };
        },
      },
    ],
  },
  {
    name: "edit_table",
    untracked: true,
    description:
      "handle: a table's, or a cell paragraph's; row, column as read numbers them (r2 c1). Tracked: insert_table (cells, next to handle's block); insert_rows (cells, next to row); delete_rows; set_cells; set_style; shade, borders, properties (the table, or row, column, or the cell at both); header_rows. Word cannot track: insert_columns, delete_columns (count from column); merge_cells (values: first and last cell); split_cell (row, column); column_width; autofit (contents: fitted at the next layout; distribute). Lengths in points. Returns the table as it reads.",
    // The objects' fields are said in words, and checked by the session (as page_setup's).
    inputSchema: args(
      {
        handle: HANDLE,
        action: {
          type: "string",
          enum: [
            "insert_table",
            "insert_rows",
            "delete_rows",
            "set_cells",
            "set_style",
            "shade",
            "borders",
            "properties",
            "header_rows",
            "insert_columns",
            "delete_columns",
            "merge_cells",
            "split_cell",
            "column_width",
            "autofit",
          ],
          description: "What to do.",
        },
        where: { type: "string", enum: ["after", "before"], description: "Default: after." },
        cells: {
          type: "array",
          description: 'Rows of texts: [["Item", "Price"], ["Tea", "3.5"]].',
          items: { type: "array", items: { type: "string" } },
        },
        row: { type: "integer", minimum: 1, description: "r2 is 2." },
        column: { type: "integer", minimum: 1, description: "c1 is 1." },
        rows: { type: "array", description: "delete_rows.", items: { type: "integer" } },
        values: {
          type: "array",
          description: "set_cells: [{ row, column, text }] (whole text).",
          items: OBJECT,
        },
        header: {
          type: "boolean",
          description: "insert_table: a repeated header row.",
        },
        style: {
          anyOf: [{ type: "string" }, NULL],
          description: "Table style; null: none.",
        },
        fill: { anyOf: [{ type: "string" }, NULL], description: "shade: RRGGBB; null: none." },
        count: {
          type: "integer",
          minimum: 0,
          maximum: 1000,
          description: "header_rows (0: none); columns (1).",
        },
        borders: {
          ...OBJECT,
          description:
            "{ sides (Word's Borders menu: all, outside, inside, none…), style, width, color }",
        },
        properties: {
          ...OBJECT,
          description:
            'width (or "50%"), alignment, indent, cellSpacing, margins {top, left…}, autoResize, headerRow, totalRow, bandedRows, firstColumn, lastColumn, bandedColumns, rowHeight (at least, or { exactly }), allowBreak, cellWidth, verticalAlign, cellMargins, wrapText, textDirection (horizontal, down, up). null: none.',
        },
        width: { type: "number", description: "column_width." },
        mode: {
          type: "string",
          enum: ["contents", "window", "fixed", "distribute"],
          description: "autofit.",
        },
      },
      ["handle", "action"],
    ),
    run(session, a) {
      const handle = a.handle as string;
      const need = (...keys: string[]) => {
        const missing = keys.filter((k) => a[k] === undefined);
        return missing.length
          ? { text: `${a.action as string} needs ${missing.join(" and ")}.`, isError: true }
          : null;
      };
      // shade, borders, properties: the table, or a row, a column or one cell.
      const where = {
        ...(a.row === undefined ? {} : { row: a.row as number }),
        ...(a.column === undefined ? {} : { column: a.column as number }),
      };
      switch (a.action) {
        case "insert_table":
          return (
            need("cells") ??
            told(
              session.insertTable(handle, a.cells as string[][], {
                ...(a.where === undefined ? {} : { where: a.where as "after" | "before" }),
                ...(a.header === true ? { header: true } : {}),
                ...(typeof a.style === "string" ? { style: a.style } : {}),
              }),
            )
          );
        case "insert_rows":
          return (
            need("row", "cells") ??
            told(
              session.insertRows(
                handle,
                a.row as number,
                a.cells as string[][],
                a.where === "before" ? "before" : "after",
              ),
            )
          );
        case "delete_rows":
          return need("rows") ?? told(session.deleteRows(handle, a.rows as number[]));
        case "set_cells":
          return need("values") ?? told(session.setCells(handle, a.values as never));
        case "set_style":
          return need("style") ?? told(session.setTableStyle(handle, a.style as string | null));
        case "shade":
          return need("fill") ?? told(session.shadeCells(handle, a.fill as string | null, where));
        case "header_rows":
          return need("count") ?? told(session.setHeaderRows(handle, a.count as number));
        case "borders":
          return need("borders") ?? told(session.setCellBorders(handle, a.borders as never, where));
        case "properties":
          return (
            need("properties") ??
            told(session.setTableProperties(handle, a.properties as never, where))
          );
        case "insert_columns":
          return (
            need("column") ??
            told(
              session.insertColumns(
                handle,
                a.column as number,
                (a.count as number | undefined) ?? 1,
                a.where === "before" ? "before" : "after",
              ),
            )
          );
        case "delete_columns":
          return (
            need("column") ??
            told(
              session.deleteColumns(
                handle,
                a.column as number,
                (a.count as number | undefined) ?? 1,
              ),
            )
          );
        case "merge_cells":
          return need("values") ?? told(session.mergeCells(handle, a.values as never));
        case "split_cell":
          return (
            need("row", "column") ??
            told(session.splitCell(handle, a.row as number, a.column as number))
          );
        case "column_width":
          return (
            need("column", "width") ??
            told(session.setColumnWidth(handle, a.column as number, a.width as number))
          );
        default:
          return need("mode") ?? told(session.autoFitTable(handle, a.mode as never));
      }
    },
    methods: [
      {
        name: "insertTable",
        signature:
          'doc.insertTable(handle, cells, { where?, header?, style? }): { blocks }   // cells: [["Item", "Price"], ["Tea", "3.50"]]; blocks: the table and its cells',
        effect: "insert",
        call: (session, [a, b, c]: Args) => ({
          blocks: given(session.insertTable(a, b, c)).blocks,
        }),
      },
      {
        name: "insertRows",
        signature:
          'doc.insertRows(table, row, cells, where?): { blocks }   // where: "after" | "before"',
        effect: "insert",
        call: (session, [a, b, c, d]: Args) => ({
          blocks: given(session.insertRows(a, b, c, d)).blocks,
        }),
      },
      {
        name: "deleteRows",
        signature: "doc.deleteRows(table, rows): { text, rows }",
        effect: "delete",
        call(session, [a, b]: Args) {
          const { text, rows } = given(session.deleteRows(a, b));
          return { text, rows };
        },
      },
      {
        name: "setCells",
        signature: "doc.setCells(table, [{ row, column, text }]): { blocks }",
        effect: "edit",
        call: (session, [a, b]: Args) => ({ blocks: given(session.setCells(a, b)).blocks }),
      },
      {
        name: "tableStyles",
        signature: "doc.tableStyles(): string[]",
        call: (session) => session.tableStyles(),
      },
      {
        name: "setTableStyle",
        signature: "doc.setTableStyle(table, style | null): { blocks }",
        effect: "edit",
        call: (session, [a, b]: Args) => ({ blocks: given(session.setTableStyle(a, b)).blocks }),
      },
      {
        name: "shadeCells",
        signature: "doc.shadeCells(table, fill | null, { row?, column? }): { blocks }",
        effect: "edit",
        call: (session, [a, b, c]: Args) => ({ blocks: given(session.shadeCells(a, b, c)).blocks }),
      },
      {
        name: "setHeaderRows",
        signature: "doc.setHeaderRows(table, count): { blocks }",
        effect: "edit",
        call: (session, [a, b]: Args) => ({ blocks: given(session.setHeaderRows(a, b)).blocks }),
      },
      ...TABLE_METHODS,
    ],
  },
  {
    name: "format_text",
    description:
      "Formats a paragraph's text, as a tracked formatting change: all of it, or on text in it (exactly as read shows it, there once, or every place with all). format says what to change, the rest stays: true or false for bold, italic, strike, doubleStrike, caps, smallCaps, hidden, noProof; underline true, false or a style; font (a name), size (points), color (RRGGBB), highlight (a Word highlight color: yellow…), spacing (points between characters, negative condenses), position (points raised, negative lowers), language (a tag: en-GB), link (an address; null takes it off), script, case (the text deleted and inserted again), clear (own formatting off, first); null gives font, size, color, spacing, position or language back to the style. read with formatting shows what text has now. Returns the block as it reads now.",
    inputSchema: args(
      {
        handle: HANDLE,
        format: {
          type: "object",
          description: 'What to change: { "bold": true, "color": "1F3864" }.',
          properties: {
            bold: { type: "boolean" },
            italic: { type: "boolean" },
            underline: {
              anyOf: [{ type: "boolean" }, { type: "string", enum: [...UNDERLINE_STYLES] }],
            },
            strike: { type: "boolean" },
            doubleStrike: { type: "boolean" },
            caps: { type: "boolean" },
            smallCaps: { type: "boolean" },
            hidden: { type: "boolean" },
            noProof: { type: "boolean" },
            script: { type: "string", enum: SCRIPTS },
            spacing: { anyOf: [{ type: "number" }, { type: "null" }] },
            position: { anyOf: [{ type: "number" }, { type: "null" }] },
            language: { anyOf: [{ type: "string" }, { type: "null" }] },
            case: { type: "string", enum: CASES },
            clear: { type: "boolean", enum: [true] },
            font: { anyOf: [{ type: "string" }, { type: "null" }] },
            size: { anyOf: [{ type: "number" }, { type: "null" }] },
            color: { anyOf: [{ type: "string" }, { type: "null" }] },
            highlight: { anyOf: [{ type: "string" }, { type: "null" }] },
            link: { anyOf: [{ type: "string" }, { type: "null" }] },
          },
          additionalProperties: false,
        },
        on: {
          type: "string",
          description: "Text of the block to format, exactly as read shows it. Default: all of it.",
        },
        all: { type: "boolean", description: "Every place on is in the block." },
      },
      ["handle", "format"],
    ),
    run: (session, { handle, format, on, all }) =>
      told(
        session.formatText(handle as string, format as never, {
          ...(on === undefined ? {} : { on: on as string }),
          ...(all === true ? { all: true } : {}),
        }),
      ),
    methods: [
      {
        name: "formatText",
        signature: "doc.formatText(handle, format, { on?, all? }): { blocks }",
        effect: "edit",
        call: (session, [a, b, c]: Args) => ({ blocks: given(session.formatText(a, b, c)).blocks }),
      },
    ],
  },
  {
    name: "format_paragraph",
    description:
      "Formats paragraphs, as tracked formatting changes: handles, one or several (paragraphs next to each other become one list). format says what to change, the rest stays: align, lineSpacing (a multiple: 1, 1.15, 2; or { exactly } or { atLeast } points), spaceBefore, spaceAfter, indentLeft, indentRight, firstLine (points; negative hangs), indent (more or less: half an inch, or a list level), list (null: no numbering), true or false for keepWithNext, keepLines, widowControl, pageBreakBefore, contextualSpacing, suppressLineNumbers, noHyphenation; outlineLevel (1 to 9; null: body text), tabs (stops to set, positions to clear or all; points), borders (the sides drawn, the others none; width in points; null: none), shading (a fill, RRGGBB; null: none); null gives spacing or an indent back to the style. read with formatting shows a paragraph's own. Returns the blocks as they read now.",
    inputSchema: args(
      {
        handles: {
          type: "array",
          description: 'The paragraphs\' handles, from read: ["b4", "b5"].',
          items: { type: "string" },
        },
        format: {
          type: "object",
          description: 'What to change: { "align": "center", "spaceAfter": 6 }.',
          properties: {
            align: { type: "string", enum: ["left", "center", "right", "justify"] },
            lineSpacing: {
              anyOf: [
                { type: "number" },
                {
                  type: "object",
                  properties: { exactly: { type: "number" }, atLeast: { type: "number" } },
                  additionalProperties: false,
                },
                { type: "null" },
              ],
            },
            spaceBefore: { anyOf: [{ type: "number" }, { type: "null" }] },
            spaceAfter: { anyOf: [{ type: "number" }, { type: "null" }] },
            indent: { type: "string", enum: ["more", "less"] },
            list: {
              anyOf: [{ type: "string", enum: ["bullet", "numbered"] }, { type: "null" }],
            },
            indentLeft: { anyOf: [{ type: "number" }, { type: "null" }] },
            indentRight: { anyOf: [{ type: "number" }, { type: "null" }] },
            firstLine: { anyOf: [{ type: "number" }, { type: "null" }] },
            keepWithNext: { type: "boolean" },
            keepLines: { type: "boolean" },
            widowControl: { type: "boolean" },
            pageBreakBefore: { type: "boolean" },
            contextualSpacing: { type: "boolean" },
            suppressLineNumbers: { type: "boolean" },
            noHyphenation: { type: "boolean" },
            outlineLevel: { anyOf: [{ type: "integer" }, { type: "null" }] },
            tabs: {
              type: "object",
              properties: {
                set: {
                  type: "array",
                  items: {
                    type: "object",
                    properties: {
                      position: { type: "number" },
                      alignment: { type: "string", enum: TAB_ALIGNMENTS },
                      leader: { type: "string", enum: TAB_LEADERS },
                    },
                    required: ["position"],
                    additionalProperties: false,
                  },
                },
                clear: {
                  anyOf: [
                    { type: "array", items: { type: "number" } },
                    { type: "string", enum: ["all"] },
                  ],
                },
              },
              additionalProperties: false,
            },
            borders: {
              anyOf: [
                {
                  type: "object",
                  properties: {
                    sides: { type: "array", items: { type: "string", enum: SIDES } },
                    style: { type: "string", enum: BORDER_STYLES },
                    width: { type: "number" },
                    color: { type: "string" },
                  },
                  required: ["sides"],
                  additionalProperties: false,
                },
                { type: "null" },
              ],
            },
            shading: { anyOf: [{ type: "string" }, { type: "null" }] },
          },
          additionalProperties: false,
        },
      },
      ["handles", "format"],
    ),
    run: (session, { handles, format }) =>
      told(session.formatParagraphs(handles as string[], format as never)),
    methods: [
      {
        name: "formatParagraphs",
        signature: "doc.formatParagraphs(handles, format): { blocks }",
        effect: "edit",
        call: (session, [a, b]: Args) => ({ blocks: given(session.formatParagraphs(a, b)).blocks }),
      },
    ],
  },
  {
    name: "insert",
    untracked: true,
    description:
      "Inserts what is not text at a paragraph (handle), tracked. As a paragraph after (or before) it: picture, horizontal_rule, table_of_contents, table_of_figures; caption: below (before: above) its picture or table. At its end (or start): page_break, section_break, column_break, blank_page; or after on: footnote, endnote, page_number, date, cross_reference, equation, text_box, shape. Returns the blocks changed.",
    untrackedParts: {
      kinds: ["bookmark", "content_control", "cover_page"],
      options: ["name", "remove", "control", "tag", "items", "design"],
      on: "Untracked: bookmark (over on), content_control, cover_page.",
      off: "Bookmarks, content controls and cover pages need --untracked.",
    },
    // Each property names the kinds it is for: a schema per kind would cost far more.
    inputSchema: args(
      {
        handle: HANDLE,
        what: {
          type: "string",
          enum: [
            "picture",
            "page_break",
            "section_break",
            "horizontal_rule",
            "footnote",
            "endnote",
            "column_break",
            "blank_page",
            "page_number",
            "date",
            "table_of_contents",
            "caption",
            "table_of_figures",
            "cross_reference",
            "bookmark",
            "content_control",
            "text_box",
            "shape",
            "equation",
            "cover_page",
          ],
          description: "What to insert.",
        },
        where: { type: "string", enum: ["after", "before"], description: "Default: after." },
        on: { type: "string", description: "Text of the paragraph to go after (bookmark: over)." },
        path: { type: "string", description: "picture: the image file." },
        alt: { type: "string", description: "picture: what it shows." },
        width: { type: "number", description: "In points." },
        height: { type: "number", description: "In points." },
        start: { type: "string", enum: ["nextPage", "continuous", "evenPage", "oddPage"] },
        text: { type: "string", description: "footnote, endnote, caption, text_box." },
        format: { type: "string", description: "date: d MMMM yyyy (default)…" },
        levels: { type: "integer", description: "table_of_contents: 3 (default)." },
        label: { type: "string", description: "caption, table_of_figures: Figure (default)…" },
        to: { type: "string", description: "cross_reference: a heading's handle, or a bookmark." },
        show: { type: "string", enum: ["text", "page", "number"] },
        math: { type: "string", description: "equation: Word's linear form (a^2+b^2=c^2)." },
        geometry: { type: "string", description: "shape: rect, ellipse, rightArrow, star5…" },
        name: { type: "string", description: "bookmark; content_control: its title." },
        remove: { type: "boolean", description: "bookmark: remove it." },
        control: {
          type: "string",
          enum: ["richText", "text", "dropDown", "comboBox", "date", "checkbox", "repeating"],
        },
        tag: { type: "string", description: "content_control: its tag." },
        items: {
          type: "array",
          items: { type: "string" },
          description: "content_control: a list's.",
        },
        design: {
          anyOf: [{ type: "string", enum: ["Banded", "Sidebar", "Simple"] }, NULL],
          description: "cover_page; null removes it.",
        },
      },
      ["handle", "what"],
    ),
    run(session, a, host) {
      // The rest is the item, but for what a server adds to every tool (`document`).
      const { handle, what, where, path, document: _, ...rest } = a;
      const options = where === "before" ? { where: "before" as const } : {};
      const kind = String(what).replace(/_(\w)/g, (_, c: string) => c.toUpperCase());
      // A content control's title is given as its name.
      const { name, ...others } = rest;
      const item = kind === "contentControl" ? { ...others, title: name } : rest;
      if (kind !== "picture")
        return told(session.insertItem(handle as string, { kind, ...item } as never, options));
      if (!host?.picture)
        return { text: "Pictures cannot be inserted here: the app gives no files.", isError: true };
      if (typeof path !== "string" || typeof a.alt !== "string")
        return { text: "picture needs path and alt.", isError: true };
      const file = host.picture(path);
      if (!file.ok) return { text: file.message, isError: true };
      return told(
        session.insertItem(
          handle as string,
          {
            ...(rest as { alt: string }),
            kind: "picture",
            data: file.data,
            ...(file.contentType ? { contentType: file.contentType } : {}),
          },
          options,
        ),
      );
    },
    methods: [
      {
        name: "insert",
        signature:
          "doc.insert(handle, { kind, ...insert's options }, { where? }): { blocks, untracked? }   // kind: insert's what in camelCase; a content control's name is title",
        effect: "edit",
        call(session, [a, b, c]: Args, host) {
          const item = b as Record<string, unknown> | undefined;
          let value = b;
          if (item?.kind === "picture") {
            if (!host?.picture)
              throw new Error("Pictures cannot be inserted here: the app gives no files.");
            const file = given(host.picture(String(item.path)));
            const { path: _, contentType: __, ...rest } = item;
            value = {
              ...rest,
              data: file.data,
              ...(file.contentType ? { contentType: file.contentType } : {}),
            } as never;
          }
          const { blocks, untracked } = given(session.insertItem(a, value, c));
          return { blocks, ...(untracked ? { untracked } : {}) };
        },
      },
    ],
  },
  {
    name: "page_setup",
    untracked: true,
    description:
      "Word's page setup, headers and notes; what is left out stays. Up to footer: the section's, tracked. From mirrorMargins on: the document's, which Word cannot track. Points, RRGGBB; null takes one off.",
    // The objects' fields are said in words, and checked by the session: a schema for each
    // would cost the model three times the characters.
    inputSchema: args({
      handle: { ...HANDLE, description: "A body block in the section. Default: every section." },
      margins: {
        ...OBJECT,
        description: "{ top?, bottom?, left?, right?, gutter?, header?, footer? }",
      },
      orientation: { type: "string", enum: ["portrait", "landscape"], description: "The page's." },
      size: {
        anyOf: [{ type: "string" }, OBJECT],
        description: "letter, legal, a3, a4, a5, executive, or { width, height }.",
      },
      columns: { ...OBJECT, description: "Equal: { count, space?, separator? (a line) }" },
      start: {
        type: "string",
        enum: ["nextPage", "continuous", "evenPage", "oddPage"],
        description: "Where it starts.",
      },
      lineNumbers: {
        anyOf: [OBJECT, NULL],
        description: "{ restart?, start?, countBy?, distance? }",
      },
      pageBorders: {
        anyOf: [OBJECT, NULL],
        description: "{ style? (single…), width?, color?, space?, sides? }",
      },
      removeBreak: { type: "boolean", description: "Remove the break ending the section." },
      differentFirstPage: { type: "boolean", description: "A first page header, footer." },
      header: {
        ...OBJECT,
        description:
          "{ variant?: default|first|even, linked? (true: untracked) }; without linked: added where none shows.",
      },
      footer: { ...OBJECT, description: "As header." },
      mirrorMargins: { type: "boolean", description: "Mirrored margins." },
      hyphenation: { type: "boolean", description: "Automatic hyphenation." },
      defaultTabStop: { type: "number", description: "Tab stops' interval." },
      pageColor: { anyOf: [{ type: "string" }, NULL], description: "Background." },
      watermark: {
        anyOf: [OBJECT, NULL],
        description: "{ text, font?, color?, layout? } or { picture: a file's path, washout? }",
      },
      properties: {
        ...OBJECT,
        description: "{ title, subject, author, keywords, comments, category }: text or null.",
      },
      differentOddEven: { type: "boolean", description: "Even pages' header, footer." },
      notes: {
        ...OBJECT,
        description: "{ kind?, position?, format?, start?, restart? }",
      },
      convertNotes: {
        type: "string",
        enum: ["footnote", "endnote"],
        description: "Every note made this kind.",
      },
    }),
    run(session, a, host) {
      // The rest is the setup, but for what a server adds to every tool (`document`).
      const { handle, document: _, ...rest } = a;
      const setup = watermarkPicture(rest, host);
      if (!setup.ok) return { text: setup.message, isError: true };
      return told(session.pageSetup((handle as string | undefined) ?? null, setup.setup as never));
    },
    methods: [
      {
        name: "pageSetup",
        signature:
          "doc.pageSetup(handle | null, setup): { blocks, untracked? }   // setup: page_setup's arguments but handle; untracked: the changes Word cannot track it made",
        effect: "edit",
        call(session, [a, b]: Args, host) {
          const { blocks, untracked } = given(
            session.pageSetup(a ?? null, given(watermarkPicture(b, host)).setup as never),
          );
          return { blocks, ...(untracked ? { untracked } : {}) };
        },
      },
    ],
  },
  {
    name: "object",
    untracked: true,
    description:
      "Changes a picture, shape, text box, chart or equation by its handle ([picture o3: …]); the handle alone says what it is. delete and picture are tracked, each alone; Word cannot track the rest. Points, degrees, RRGGBB; null removes. read shows a text box's text after the body (t1…).",
    // The objects' fields are said in words and checked by the session, as page_setup's.
    inputSchema: args(
      {
        handle: { type: "string", description: "o3." },
        delete: { type: "boolean", description: "Delete it." },
        picture: { type: "string", description: "A new image file; size and layout kept." },
        alt: { type: "string", description: "What it shows." },
        decorative: { type: "boolean", description: "No alt text." },
        width: { type: "number", description: "One alone keeps the proportions." },
        height: { type: "number", description: "As width." },
        crop: { ...OBJECT, description: "{ left, top, right, bottom }: % cut off; {} none." },
        rotation: { type: "number", description: "Clockwise." },
        wrap: { type: "string", enum: [...OBJECT_WRAPS], description: "Text around it." },
        position: {
          anyOf: [{ type: "string" }, OBJECT],
          description:
            "topLeft, topCenter… bottomRight in the margins (wraps square), or { x, y } from the margins (y from the paragraph if it moves with text).",
        },
        movesWithText: { type: "boolean", description: "false: fixed on the page." },
        distance: { ...OBJECT, description: "From text: { top, bottom, left, right }." },
        order: {
          type: "string",
          enum: ["forward", "front", "backward", "back"],
          description: "Floating objects'.",
        },
        align: {
          type: "string",
          enum: ["left", "center", "right", "top", "middle", "bottom"],
          description: "In the margins.",
        },
        fill: { anyOf: [{ type: "string" }, NULL], description: "Shape, text box." },
        outline: {
          anyOf: [OBJECT, NULL],
          description: "Shape, text box: { color, width, dash (solid, dash, sysDot…) }.",
        },
        gradient: {
          anyOf: [OBJECT, NULL],
          description: "Shape, of its fill: { variation: light or dark, angle (none: center) }.",
        },
        shadow: {
          anyOf: [OBJECT, NULL],
          description: "Shape: { color, blur, distance, direction (45: bottom right) }.",
        },
        adjust: { ...OBJECT, description: "Shape's handles: { adj: 25000 }." },
        addText: { type: "string", description: "Shape without text: this text." },
      },
      ["handle"],
    ),
    run(session, a, host) {
      const { handle, document: _, picture, ...rest } = a;
      if (typeof picture !== "string") return told(session.object(handle as string, rest));
      if (!host?.picture)
        return { text: "Pictures cannot be used here: the app gives no files.", isError: true };
      const file = host.picture(picture);
      if (!file.ok) return { text: file.message, isError: true };
      return told(session.object(handle as string, { ...rest, picture: file } as never));
    },
    methods: [
      {
        name: "object",
        signature:
          "doc.object(handle, change?): { blocks, text, untracked? }   // change: object's arguments",
        effect: "edit",
        call(session, [a, b]: Args, host) {
          const change = (b ?? {}) as Record<string, unknown>;
          if (typeof change.picture === "string") {
            if (!host?.picture)
              throw new Error("Pictures cannot be used here: the app gives no files.");
            change.picture = given(host.picture(change.picture));
          }
          const { blocks, text, untracked } = given(session.object(a, change as never));
          return { blocks, text, ...(untracked ? { untracked } : {}) };
        },
      },
    ],
  },
  {
    name: "review",
    review: true,
    description:
      'Lists the document\'s tracked changes, a line each ([c12] inserted, Bob (2026-11-20), in [b7]: "text"), and accepts or rejects them as Word does: by their numbers (ids: [12] for c12), or all of them (ids: "all", every header and footer too; author: only that person\'s). Accepted insertions stay, accepted deletions go; rejecting does the opposite. The list shows deleted text that read leaves out.',
    inputSchema: args(
      {
        action: { type: "string", enum: ["list", "accept", "reject"], description: "What to do." },
        ids: {
          anyOf: [
            { type: "array", items: { type: "integer" } },
            { type: "string", enum: ["all"] },
          ],
          description: 'accept, reject: the changes\' numbers ([12] for c12), or "all".',
        },
        author: { type: "string", description: 'With ids "all": only this person\'s changes.' },
      },
      ["action"],
    ),
    run(session, { action, ids, author }) {
      if (action === "list") return told(session.changes());
      if (ids === undefined) return { text: `${action as string} needs ids.`, isError: true };
      const options = typeof author === "string" ? { author } : {};
      return told(
        action === "accept"
          ? session.acceptChanges(ids as number[] | "all", options)
          : session.rejectChanges(ids as number[] | "all", options),
      );
    },
    methods: [
      {
        name: "changes",
        signature:
          "doc.changes(): { changes, text }   // changes: { id, kind, author, date, block, text }[], in order",
        call(session) {
          const { changes, text } = given(session.changes());
          return { changes, text };
        },
      },
      {
        name: "acceptChanges",
        signature: 'doc.acceptChanges(ids | "all", { author? }): { text }',
        call: (session, [a, b]: Args) => ({ text: given(session.acceptChanges(a, b)).text }),
      },
      {
        name: "rejectChanges",
        signature: 'doc.rejectChanges(ids | "all", { author? }): { text }',
        call: (session, [a, b]: Args) => ({ text: given(session.rejectChanges(a, b)).text }),
      },
    ],
  },
];

/**
 * The tools a session is given: the review tool only to one that reviews changes; a tool making
 * what Word cannot track says whether the session makes it (`untracked`, ADR-0024).
 */
export const toolsFor = (session: {
  reviewing: boolean;
  untracked?: boolean;
}): readonly ToolDefinition[] =>
  AGENT_TOOLS.filter((tool) => !tool.review || session.reviewing).map((tool) => {
    if (!tool.untracked) return tool;
    const parts = tool.untrackedParts;
    if (session.untracked)
      return {
        ...tool,
        description: [tool.description, parts?.on, UNTRACKED_SAID.on].filter(Boolean).join(" "),
      };
    if (!parts) return { ...tool, description: `${tool.description} ${UNTRACKED_SAID.off}` };
    const properties = Object.entries(tool.inputSchema.properties ?? {})
      .filter(([name]) => !parts.options.includes(name))
      .map(([name, schema]) => {
        const kinds = (schema as JsonSchema).enum;
        return name === "what" && parts.kinds && kinds
          ? [name, { ...schema, enum: kinds.filter((k) => !parts.kinds?.includes(String(k))) }]
          : [name, schema];
      });
    return {
      ...tool,
      description: `${tool.description} ${parts.off}`,
      inputSchema: { ...tool.inputSchema, properties: Object.fromEntries(properties) },
      methods: tool.methods.filter((m) => !parts.methods?.includes(m.name)),
    };
  });

/**
 * The tools over one session, for an app that runs its own model loop: give the model
 * `INSTRUCTIONS` and each tool's name, description and schema, and pass its calls to `run`.
 * A call whose arguments do not fit the schema is answered with why, as a refusal. `host`
 * gives the `insert` tool a picture's bytes by path; without it, pictures are refused.
 */

export function agentTools(session: Session, host: ToolHost = {}): AgentTool[] {
  return toolsFor(session).map(({ name, description, inputSchema, run }) => ({
    name,
    description,
    inputSchema,
    run(a = {}) {
      const wrong = invalid(a, inputSchema);
      return wrong
        ? { text: `Wrong arguments for ${name}: ${wrong}.`, isError: true }
        : run(session, a, host);
    },
  }));
}
