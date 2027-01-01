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
import { commentsGone, onlyCommentSteps } from "./comments.js";
import { controlEdit, fillableAt, fillableRanges, onlyFilled } from "./controls.js";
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
import { CommentStep, changedStories, EnvelopeStep, storyBody, wordContext } from "./word.js";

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
    // A comment goes with the text of a field it was on.
    if (step instanceof CommentStep && (step.comment || !tr.getMeta(commentsGone))) return false;
    if (!(step instanceof EnvelopeStep)) continue;
    if (!fillsIn(step, items)) return false;
    if (step.key === "controls")
      controls = { ...controls, [step.path[0] as string]: step.after as never };
  }
  const both = { before: context.envelope.controls, after: controls };
  const filled = (before: Node, after: Node, section = false) =>
    onlyFilled(before, after, both, section ? context.envelope.section : undefined, items);
  if (!filled(state.doc, tr.doc, !storyBody(state))) return false;
  for (const { before, after } of changedStories(context.stories, tr.steps))
    if (!before || !after || before.kind !== after.kind || !filled(before.doc, after.doc))
      return false;
  return true;
}

/** Whether protection of `kind` lets `tr` be made in `state`. */
function lets(kind: ProtectionKind, tr: Transaction, state: EditorState): boolean {
  // Undo's list starts empty when protection does (history.ts): what it holds was allowed.
  if (!tr.docChanged || isRemote(tr) || tr.getMeta(setsProtection) || tr.getMeta(historyOp))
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
 * is protected already. Undo does not take it back, and starts anew. The password is hashed as
 * Word hashes it, in a second or less, and not kept.
 */
export async function protectDocument(
  editor: Editor,
  kind: ProtectionKind,
  password = "",
): Promise<boolean> {
  const taken = () => !wordContext(editor.state) || !!keptOf(editor.state)?.protection;
  if (taken()) return false;
  const hash = password ? await hashPassword(password) : null;
  // Someone else protected it while this was hashing: theirs holds.
  return !taken() && editor.run(setProtection(kind, hash));
}

/**
 * What came of stopping protection. `unknownPassword`: the password is hashed in a way Foli does
 * not check: only Word stops it.
 */
export type UnprotectResult = "stopped" | "notProtected" | "wrongPassword" | "unknownPassword";

/** Stops the protection of `editor`'s document, with its password when it has one. */
export async function unprotectDocument(editor: Editor, password = ""): Promise<UnprotectResult> {
  for (;;) {
    const kept = keptOf(editor.state);
    if (!kept?.protection) return "notProtected";
    if (kept.protection.password === "unknown") return "unknownPassword";
    if (kept.hash && !(await checkPassword(password, kept.hash))) return "wrongPassword";
    // Another protection by now (someone stopped it and started again): asked again of that one.
    if (keptOf(editor.state) !== kept) continue;
    return editor.run(setProtection(null, null)) ? "stopped" : "notProtected";
  }
}

// ---------- going through a form ----------

/** The places of this tree a form takes input at, in order. */
const fieldsOf = (state: EditorState) =>
  fillableRanges(state.doc, wordContext(state)?.envelope.controls);

/**
 * The field after the selection (`forward` false: before it), all of what it holds selected, the
 * first again after the last. Only while the document is a protected form.
 */
function goToField(forward: boolean): Command {
  return (state, dispatch) => {
    if (documentProtection(state)?.kind !== "forms") return false;
    const fields = fieldsOf(state);
    if (!fields.length) return false;
    const { from, to } = state.selection;
    const next = forward
      ? (fields.find((f) => f.contentFrom > to || (f.contentFrom === to && from !== to)) ??
        fields[0])
      : (fields.filter((f) => f.contentTo < from).at(-1) ?? fields.at(-1));
    if (!next) return false;
    dispatch?.(
      state.tr
        .setSelection(
          TextSelection.between(
            state.doc.resolve(next.contentFrom),
            state.doc.resolve(next.contentTo),
          ),
        )
        .setMeta(revealSelection, true),
    );
    return true;
  };
}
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
