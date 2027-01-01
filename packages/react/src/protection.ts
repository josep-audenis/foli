/** What a document's protection (Phase 56, ADR-0032) turns off in the toolbars, and why it says. */
import {
  documentProtection,
  type EditorState,
  type ProtectionKind,
  protectionAllowsInput,
} from "@folijs/core";
import type { ToolbarMessage } from "./messages.js";

/** @internal Why an item is off, or an edit was refused. */
export const PROTECTED: Readonly<Record<ProtectionKind, ToolbarMessage>> = {
  readOnly: "This document is protected: it can only be read.",
  comments: "This document is protected: only comments can be added.",
  trackedChanges: "This document is protected: its changes are tracked, and stay so.",
  forms: "This document is protected: only its form fields can be filled in.",
};

/** The built-in items that change nothing in the document: on whatever its protection. */
const READING: ReadonlySet<string> = new Set([
  "quickSave",
  "quickAccessMenu",
  "keyboardShortcuts",
  "previousComment",
  "nextComment",
  "showComments",
  "wordCount",
  "copy",
  "find",
  "selectMenu",
  "bookmark",
  "goToNote",
  "reviewView",
  "showMarkup",
  "reviewingPane",
  "previousChange",
  "nextChange",
  "compare",
  "combine",
  "restrictEditing",
  "accessibility",
  "navigate",
  "navigationPane",
  "ruler",
  "gridlines",
  "formattingMarks",
  "fieldCodes",
  "readMode",
  "printLayout",
  "webLayout",
  "outlineView",
  "focusMode",
  "fullScreen",
  "zoom100",
  "onePage",
  "multiplePages",
  "pageWidth",
  // Undo's list starts anew with the protection: what it holds was let through.
  "undo",
  "redo",
]);
const COMMENTING: ReadonlySet<string> = new Set(["newComment", "deleteComment", "resolveComment"]);
/** What a form's field takes besides typing: text, and how it looks. */
const FILLING: ReadonlySet<string> = new Set(
  (
    "paste cut formatPainter font size growFont shrinkFont changeCase clearFormatting bold italic " +
    "underline underlineStyle strike code subscript superscript highlight textColor fontSettings " +
    "bulletList orderedList multilevelList outdent indent align-start align-center align-end " +
    "align-justify lineSpacing shading borders paragraphSettings style styleGallery link equation " +
    "symbol dateTime date picture table indentLeft indentRight spaceBefore spaceAfter"
  ).split(" "),
);
const SETTLING: ReadonlySet<string> = new Set([
  "trackChanges",
  "acceptChange",
  "rejectChange",
  "acceptAll",
  "rejectAll",
]);

const inputs = new WeakMap<EditorState, boolean>();
/** `protectionAllowsInput` once for all the items asked about in one state. */
function allowsInput(state: EditorState): boolean {
  let input = inputs.get(state);
  if (input === undefined) {
    input = protectionAllowsInput(state);
    inputs.set(state, input);
  }
  return input;
}

/** @internal Why the built-in item `key` is off in `state` for the document's protection, null when it is not. */
export function closedBy(state: EditorState, key: string): ProtectionKind | null {
  const kind = documentProtection(state)?.kind;
  if (!kind) return null;
  const on =
    kind === "trackedChanges"
      ? !SETTLING.has(key)
      : READING.has(key) ||
        (kind === "comments" && COMMENTING.has(key)) ||
        (kind === "forms" && FILLING.has(key) && allowsInput(state));
  return on ? null : kind;
}
