/**
 * The document's comments (43.6): listed with their threads, replied to, edited, resolved,
 * reopened and deleted through the commands the comments pane runs. Comments are not tracked
 * changes (ADR-0024 point 6): a session edits or deletes only its own author's, unless it reviews
 * changes.
 */
import {
  type Command,
  type CommentJSON,
  commentAnchors,
  deleteComment as deleteCommand,
  editComment as editCommand,
  type NodeJSON,
  replyToComment as replyCommand,
  resolveComment as resolveCommand,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { type Changed, type Context, changed, initialsOf, quote, typed } from "./operations.js";
import { oneLine, paragraphHandleAt, readBlocks } from "./read.js";
import { type Result, refuse } from "./result.js";

/** A comment as `comments` lists it. */
export interface CommentInfo {
  id: number;
  author: string;
  /** When it was made, as the file says (ISO 8601). */
  date?: string;
  /** The comment it replies to: its thread's first. */
  parent?: number;
  /** Its thread is resolved. */
  resolved: boolean;
  /** The handle of the paragraph its range ends in (its reference mark's); null when it has none. */
  block: string | null;
  /** The text it is on. */
  on: string;
  /** Its text, a line per paragraph. */
  text: string;
}

const textOf = (nodes: readonly NodeJSON[]): string =>
  nodes
    .map(function flat(node: NodeJSON): string {
      if (node.type === "text") return node.text ?? "";
      if (node.type === "hardBreak") return "\n";
      if (node.type === "tab") return "\t";
      return (node.content ?? []).map(flat).join("");
    })
    .join("\n");

const all = (context: Context): readonly CommentJSON[] =>
  wordContext(context.editor.state)?.envelope.comments ?? [];

/** @internal The comments in the order their ranges come, each thread's replies after it. */
export function commentList(context: Context): Result<{ comments: CommentInfo[]; text: string }> {
  const { doc } = context.editor.state;
  // Handles given in document order, as a read gives them, before any is named here.
  readBlocks(context.editor.state, context.handles);
  const comments = all(context);
  const anchors = commentAnchors(doc);
  const byId = new Map(comments.map((c) => [c.id, c]));
  const rootOf = (c: CommentJSON) => {
    let root = c;
    const seen = new Set<number>();
    while (root.parent !== undefined && byId.has(root.parent) && !seen.has(root.id)) {
      seen.add(root.id);
      root = byId.get(root.parent) as CommentJSON;
    }
    return root;
  };
  const where = (c: CommentJSON) =>
    anchors.get(c.id)?.start ?? anchors.get(c.id)?.reference ?? Infinity;
  const list = comments.map((c) => {
    const root = rootOf(c);
    const at = anchors.get(c.id);
    const end = at?.end ?? at?.reference;
    const info: CommentInfo = {
      id: c.id,
      author: c.author,
      ...(c.date ? { date: c.date } : {}),
      ...(root !== c ? { parent: root.id } : {}),
      resolved: c.done === true || root.done === true,
      block: end === undefined ? null : paragraphHandleAt(doc, context.handles, end),
      on:
        at?.start !== undefined && end !== undefined && root === c
          ? doc.textBetween(at.start, end, "\n", "")
          : "",
      text: textOf(c.content),
    };
    return { info, order: [where(root), root.id, root === c ? 0 : 1, where(c), c.id] };
  });
  list.sort((a, b) => {
    for (let i = 0; i < a.order.length; i++)
      if (a.order[i] !== b.order[i]) return (a.order[i] as number) - (b.order[i] as number);
    return 0;
  });
  const lines = list.map(({ info: c }) =>
    [
      c.parent === undefined ? "" : "  ",
      `[${c.id}] `,
      c.parent === undefined ? "" : "reply, ",
      c.resolved && c.parent === undefined ? "resolved, " : "",
      c.author,
      c.date ? ` (${c.date.slice(0, 10)})` : "",
      c.parent === undefined && c.block ? `, on [${c.block}]` : "",
      c.on ? ` ${quote(oneLine(c.on), 60)}` : "",
      `: ${oneLine(c.text)}`,
    ].join(""),
  );
  return {
    ok: true,
    comments: list.map((c) => c.info),
    text: lines.length ? lines.join("\n") : "The document has no comments.",
  };
}

/** Comment `id`, or why not; with `own`, refused when another's and the session does not review. */
function find(
  context: Context,
  id: unknown,
  own: false | { reviewing: boolean; what: string },
): CommentJSON | ReturnType<typeof refuse> {
  if (!Number.isInteger(id))
    return refuse(
      "invalid",
      "A comment is named by its id, a number comment list gives: [3] is 3.",
    );
  const comment = all(context).find((c) => c.id === id);
  if (!comment)
    return refuse("unknown-handle", `There is no comment ${id}: comment list gives them.`);
  if (own && comment.author !== context.author && !own.reviewing)
    return refuse(
      "refused",
      `Comment ${id} is ${comment.author}'s: this session ${own.what} only its own comments (a session that reviews changes, the server's --review, edits and deletes others'). Reply to it instead.`,
    );
  return comment;
}

/** The paragraph a comment's reference is in, as it reads now. */
function blockOf(context: Context, id: number): string | null {
  const at = commentAnchors(context.editor.state.doc).get(id);
  const pos = at?.reference ?? at?.end;
  return pos === undefined
    ? null
    : paragraphHandleAt(context.editor.state.doc, context.handles, pos);
}

/** `command` run, answered with `text` and the paragraph `block` as it reads now. */
function ran(
  context: Context,
  command: Command,
  block: string | null,
  text: string,
  why = "The comment could not be changed. Nothing was changed.",
): Result<Changed> {
  if (!context.editor.run(command)) return refuse("refused", why);
  const blocks = block ? changed(context, [block]) : { blocks: [], text: "" };
  return { ok: true, blocks: blocks.blocks, text: [text, blocks.text].filter(Boolean).join("\n") };
}

const content = (text: unknown) => (typeof text === "string" ? typed(text).trim() : "");

/** @internal Replies to comment `id`'s thread in the session's author's name. */
export function reply(
  context: Context,
  id: number,
  text: string,
): Result<Changed & { comment: number }> {
  const comment = find(context, id, false);
  if ("ok" in comment) return comment;
  const said = content(text);
  if (!said) return refuse("invalid", "A reply needs its text, a string.");
  const before = new Set(all(context).map((c) => c.id));
  const block = blockOf(context, id);
  const result = ran(
    context,
    replyCommand(id, said, { initials: initialsOf(context.author) }),
    block,
    "",
  );
  if (!result.ok) return result;
  const made = all(context).find((c) => !before.has(c.id))?.id;
  if (made === undefined) return refuse("refused", "The reply could not be made.");
  return {
    ...result,
    comment: made,
    text: `Replied to comment ${id} as comment ${made}.\n${result.text}`.trim(),
  };
}

/** @internal Replaces comment `id`'s text. */
export function edit(
  context: Context,
  id: number,
  text: string,
  reviewing: boolean,
): Result<Changed> {
  const comment = find(context, id, { reviewing, what: "edits" });
  if ("ok" in comment) return comment;
  const said = content(text);
  if (!said)
    return refuse("invalid", "A comment needs its text, a string: to remove it, delete it.");
  return ran(context, editCommand(id, said), null, `Comment ${id} edited.`);
}

/** @internal Resolves comment `id`'s thread, or reopens it. */
export function resolveThread(context: Context, id: number, done: boolean): Result<Changed> {
  const comment = find(context, id, false);
  if ("ok" in comment) return comment;
  return ran(
    context,
    resolveCommand(id, done),
    null,
    `Comment ${id}'s thread ${done ? "resolved" : "reopened"}.`,
  );
}

/** @internal Deletes comment `id` with its replies. */
export function remove(context: Context, id: number, reviewing: boolean): Result<Changed> {
  const comment = find(context, id, { reviewing, what: "deletes" });
  if ("ok" in comment) return comment;
  // Core deletes the replies with it: another author's among them only for a reviewer.
  const thread = new Set([id]);
  for (let size = 0; size !== thread.size; ) {
    size = thread.size;
    for (const c of all(context))
      if (c.parent !== undefined && thread.has(c.parent)) thread.add(c.id);
  }
  const others = reviewing
    ? []
    : all(context).filter((c) => c.id !== id && thread.has(c.id) && c.author !== context.author);
  if (others.length)
    return refuse(
      "refused",
      `Comment ${id}'s thread holds ${others.map((c) => `${c.author}'s reply [${c.id}]`).join(", ")}: deleting it deletes them, and this session deletes only its own comments. Delete your own replies one by one, or resolve the thread.`,
    );
  return ran(
    context,
    deleteCommand(id),
    blockOf(context, id),
    `Comment ${id} deleted, with its replies.`,
    `Comment ${id} is anchored in content Foli keeps as it is: it cannot be deleted here.`,
  );
}
