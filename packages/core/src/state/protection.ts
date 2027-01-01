/**
 * A document's protection followed and set (Phase 56, ADR-0032): Word's Restrict Editing. A guard
 * against slips, not security: the file is readable and changeable by anything that does not follow
 * it.
 *
 * It holds in one place, a filter every transaction of the body's editor and of its stories' goes
 * through, so typing, paste, a dialog, a command, an agent and code are refused alike. Steps
 * received from others pass: an edit made before its author knew of the protection is kept whole,
 * by everyone.
 */

import type { Node } from "../model/index.js";
import { onlyCommentSteps } from "./comments.js";
import { controlEdit, deletesField, fillableAt, fillableRanges, onlyFilled } from "./controls.js";
import type { Editor } from "./editor.js";
import { historyOp, type StoryEdit, storyEdit } from "./history.js";
import { checkPassword, hashPassword, type PasswordHash } from "./passwordhash.js";
import {
  documentProtection,
  keptOf,
  PROTECTION,
  type ProtectionKind,
  protectionEntry,
  protectionKey,
} from "./protecteddoc.js";
import { revealSelection } from "./review.js";
import { TextSelection } from "./selection.js";
import { type Command, type EditorState, isRemote, Plugin, type Transaction } from "./state.js";
import {
  CommentStep,
  changedStories,
  EnvelopeStep,
  followsEdit,
  storyBody,
  wordContext,
} from "./word.js";

/** On a transaction (true): it starts or stops protection, which protection itself lets through. */
const setsProtection = "setsProtection";

// ---------- what each kind lets through ----------

/** Whether a step of a filled form's envelope only says what filling in changes. */
function fillsIn(step: EnvelopeStep, items: boolean): boolean {
  const { key: of, before, after, path } = step;
  // A picture, a style or a list that came with what was put in a field.
  if (of === "resources" || of === "styles" || of === "numbering") return before === undefined;
  if (of !== "controls" || path.length !== 1 || path[0] === PROTECTION) return false;
  if (before === undefined) return items;
  const rest = (control: unknown) => {
    const {
      checked: _checked,
      date: _date,
      deleted: _deleted,
      placeholder,
      ...own
    } = (control ?? {}) as Record<string, unknown>;
    const { showing: _showing, ...text } = (placeholder ?? {}) as Record<string, unknown>;
    return JSON.stringify([own, text]);
  };
  return after !== undefined && rest(before) === rest(after);
}

/** What `tr` does to controls and changes; a story's edit carried to the body says it of its own. */
const editOf = (tr: Transaction) =>
  tr.getMeta(controlEdit) ??
  (tr.getMeta(storyEdit) as StoryEdit | undefined)?.tr.getMeta(controlEdit);

function onlyFillsIn(tr: Transaction, state: EditorState): boolean {
  const context = wordContext(state);
  if (!context) return false;
  const edit = editOf(tr);
  if (edit === "accept" || edit === "reject") return false;
  const items = edit === "item";
  let controls = context.envelope.controls;
  for (const step of tr.steps) {
    if (step instanceof CommentStep) return false;
    if (!(step instanceof EnvelopeStep)) continue;
    if (!fillsIn(step, items)) return false;
    if (step.key === "controls")
      controls = { ...controls, [step.path[0] as string]: step.after as never };
  }
  const last = storyBody(state) ? undefined : context.envelope.section;
  if (deletesField(tr, state.doc, context.envelope.controls, last)) return false;
  const both = { before: context.envelope.controls, after: controls };
  const filled = (before: Node, after: Node, section?: typeof last) =>
    onlyFilled(before, after, both, section, items);
  if (!filled(state.doc, tr.doc, last)) return false;
  for (const { before, after } of changedStories(context.stories, tr.steps))
    if (!before || !after || before.kind !== after.kind || !filled(before.doc, after.doc))
      return false;
  return true;
}

/** Whether protection of `kind` lets `tr` be made in `state`. */
function lets(kind: ProtectionKind, tr: Transaction, state: EditorState): boolean {
  // Undo's list starts empty when protection does (history.ts): what it holds was allowed.
  if (
    !tr.docChanged ||
    isRemote(tr) ||
    tr.getMeta(setsProtection) ||
    tr.getMeta(historyOp) ||
    // What goes with an allowed edit is in other parts, or a comment's anchors.
    (tr.getMeta(followsEdit) && (tr.doc === tr.before || onlyCommentSteps(tr.before, tr.steps)))
  )
    return true;
  switch (kind) {
    case "readOnly":
      return false;
    case "comments":
      return onlyCommentSteps(tr.before, tr.steps);
    case "trackedChanges": {
      // As Word: everything is done as with tracking on, nothing is accepted or rejected.
      const edit = editOf(tr);
      return (
        edit !== "accept" &&
        edit !== "reject" &&
        !tr.steps.some(
          (step) =>
            step instanceof EnvelopeStep &&
            ((step.key === "settings" && step.path[0] === "trackRevisions" && !step.after) ||
              (step.key === "controls" && (!step.path.length || step.path[0] === PROTECTION))),
        )
      );
    }
    case "forms":
      return onlyFillsIn(tr, state);
  }
}

/** Whether it is the protection of `state`'s document that refuses `tr`. @internal */
export function protectionRefuses(tr: Transaction, state: EditorState): boolean {
  const kind = documentProtection(state)?.kind;
  return !!kind && !lets(kind, tr, state);
}

/**
 * Whether the protection of `state`'s document takes input where the selection is (or at
 * `from..to`): false where typing would change nothing. True without protection.
 */
export function protectionAllowsInput(
  state: EditorState,
  from = state.selection.from,
  to = state.selection.to,
): boolean {
  const kind = documentProtection(state)?.kind;
  if (kind === "readOnly" || kind === "comments") return false;
  if (kind !== "forms") return true;
  const envelope = wordContext(state)?.envelope;
  return fillableAt(
    state.doc,
    envelope?.controls,
    storyBody(state) ? undefined : envelope?.section,
    from,
    to,
  );
}

// ---------- starting and stopping ----------

/** Sets what the document says of its protection: not undone, as Word does not. */
function setProtection(kind: ProtectionKind | null, hash: PasswordHash | null): Command {
  const command: Command = (state, dispatch) => {
    const body = storyBody(state);
    if (body) return dispatch ? body.run(command) : body.can(command);
    const envelope = wordContext(state)?.envelope;
    if (!envelope) return false;
    const kept = keptOf(state);
    if (!kind && !kept?.protection) return false;
    if (!dispatch) return true;
    const before = envelope.controls?.[PROTECTION];
    const entry = protectionEntry(kind, hash, kept?.formatting ?? false);
    const tr = state.tr
      .step(new EnvelopeStep("controls", before, entry, [PROTECTION]))
      .setMeta(setsProtection, true)
      .setMeta("addToHistory", false);
    // As Word: tracking is the document's from now on, and stays when the protection goes.
    const tracks = envelope.settings?.trackRevisions;
    if (kind === "trackedChanges" && tracks !== true)
      tr.step(new EnvelopeStep("settings", tracks, true, ["trackRevisions"]));
    dispatch(tr);
    return true;
  };
  return command;
}

/**
 * Protects `editor`'s document as Word's Yes, Start Enforcing Protection: `kind` is all it lets its
 * readers do from now on, `password` what stopping it takes (none: anyone stops it). False when it
 * is protected already, when another document was opened while the password was hashed, and in an
 * editor that takes no such change (`commentOnly`). Undo does not take it back, and starts anew.
 * The password is hashed as Word hashes it, in a second or less, and not kept.
 */
export async function protectDocument(
  editor: Editor,
  kind: ProtectionKind,
  password = "",
): Promise<boolean> {
  const id = wordContext(editor.state)?.id;
  const taken = () => !!keptOf(editor.state)?.protection;
  if (!id || taken()) return false;
  const hash = password ? await hashPassword(password) : null;
  // Someone else protected it while this was hashing: theirs holds.
  if (wordContext(editor.state)?.id !== id || taken()) return false;
  return editor.run(setProtection(kind, hash)) && taken();
}

/**
 * What came of stopping protection. `unknownPassword`: the password is hashed in a way Foli does
 * not check: only Word stops it. `refused`: another document was opened while the password was
 * checked, or the editor takes no such change (`commentOnly`).
 */
export type UnprotectResult =
  | "stopped"
  | "notProtected"
  | "wrongPassword"
  | "unknownPassword"
  | "refused";

/** Stops the protection of `editor`'s document, with its password when it has one. */
export async function unprotectDocument(editor: Editor, password = ""): Promise<UnprotectResult> {
  const id = wordContext(editor.state)?.id;
  for (;;) {
    const kept = keptOf(editor.state);
    if (!kept?.protection) return "notProtected";
    if (kept.protection.password === "unknown") return "unknownPassword";
    const isRight = !kept.hash || (await checkPassword(password, kept.hash));
    if (wordContext(editor.state)?.id !== id) return "refused";
    if (!isRight) return "wrongPassword";
    // Another protection by now (someone stopped it and started again): asked again of that one.
    if (keptOf(editor.state) !== kept) continue;
    editor.run(setProtection(null, null));
    return keptOf(editor.state)?.protection ? "refused" : "stopped";
  }
}

// ---------- going through a form ----------

/** A place Tab stops at: a field of this tree, or a text box with fields, by its story. */
type FormStop = { readonly story: string } | { readonly go: Transaction };

/**
 * Where Tab (`forward` false: Shift+Tab) goes from `state`'s selection, or from `pos`, in a
 * protected form: a field of this tree, all it holds selected as Word does, or with `boxes` a text
 * box that has fields, by its place in the text. Past the last one the first again with `wrap`,
 * else undefined.
 */
export function formStop(
  state: EditorState,
  forward: boolean,
  { wrap = false, boxes = false, pos }: { wrap?: boolean; boxes?: boolean; pos?: number } = {},
): FormStop | undefined {
  const context = wordContext(state);
  if (documentProtection(state)?.kind !== "forms" || !context) return undefined;
  const { controls } = context.envelope;
  const stops: { at: number; end: number; story?: string }[] = fillableRanges(
    state.doc,
    controls,
  ).map((field) => ({ at: field.contentFrom, end: field.contentTo }));
  if (boxes)
    state.doc.descendants((node, at) => {
      const { story } = node.attrs;
      const held = typeof story === "string" ? context.stories.get(story) : undefined;
      if (held?.kind === "textBox" && fillableRanges(held.doc, controls).length)
        stops.push({ at, end: at, story: story as string });
      return true;
    });
  stops.sort((a, b) => a.at - b.at);
  const { from, to } = state.selection;
  const next = forward
    ? (stops.find((s) =>
        pos === undefined ? s.at > to || (s.at === to && from !== to) : s.at > pos,
      ) ?? (wrap ? stops[0] : undefined))
    : (stops.filter((s) => s.end < (pos ?? from)).at(-1) ?? (wrap ? stops.at(-1) : undefined));
  if (!next) return undefined;
  if (next.story !== undefined) return { story: next.story };
  const { doc } = state;
  const selection = TextSelection.between(doc.resolve(next.at), doc.resolve(next.end));
  return { go: state.tr.setSelection(selection).setMeta(revealSelection, true) };
}

/**
 * Whether Tab is a form's here: not in the text of a section the form leaves open, where it is Tab.
 */
export function tabGoesToField(state: EditorState): boolean {
  if (documentProtection(state)?.kind !== "forms") return false;
  const { from, to } = state.selection;
  const fields = fillableRanges(state.doc, wordContext(state)?.envelope.controls);
  return (
    !protectionAllowsInput(state) || fields.some((f) => f.contentFrom <= from && to <= f.contentTo)
  );
}

/** The field after the selection or before it, round at the ends, while the document is a form. */
const goToField =
  (forward: boolean): Command =>
  (state, dispatch) => {
    const stop = tabGoesToField(state) && formStop(state, forward, { wrap: true });
    if (!stop || !("go" in stop)) return false;
    dispatch?.(stop.go);
    return true;
  };
/** Tab in a protected form: the next field. */
export const nextFormField: Command = goToField(true);
/** Shift+Tab in a protected form: the field before. */
export const previousFormField: Command = goToField(false);

/** The filter, and a form's keys. @internal */
export function protectionPlugin(): Plugin<never> {
  return new Plugin<never>({
    key: protectionKey,
    filterTransaction: (tr, state) => {
      const kind = keptOf(state)?.protection?.kind;
      return !kind || lets(kind, tr, state);
    },
    keymap: { Tab: nextFormField, "Shift-Tab": previousFormField },
  });
}
