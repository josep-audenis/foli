/**
 * Word's formatting dialogs (Phase 30): a command asks the UI to open one, as `openLinkEditor`
 * asks for the link dialog, and `chainCommands` applies what a dialog set in one undo step.
 */

import { keepNumbers, listAt, listValueAt } from "./numbering.js";
import type { Command, EditorState, Transaction } from "./state.js";
import { styleDefinition } from "./styles.js";
import { paragraphFormatAt } from "./wordformat.js";

/**
 * The dialogs a UI opens on request (the React toolbar's built-in ones): Word's formatting
 * dialogs, the keyboard shortcuts' help (39.2), and the keys to cut, copy and paste with when the
 * browser keeps its clipboard from the page (49.3), Paste Special (52.4), a new style's (50.4), and those of lists
 * (Phase 51): Define New Bullet, Define New Number Format, Define New Multilevel List, Adjust
 * List Indents and Set Numbering Value.
 */
export type DialogName =
  | "font"
  | "paragraph"
  | "tabs"
  | "language"
  | "shortcuts"
  | "clipboard"
  | "pasteSpecial"
  | "style"
  | "bullet"
  | "numberFormat"
  | "multilevelList"
  | "listIndents"
  | "numberingValue";

const DIALOGS: readonly DialogName[] = [
  ...(["font", "paragraph", "tabs", "language", "shortcuts", "clipboard", "style"] as const),
  "pasteSpecial",
  ...(["bullet", "numberFormat", "multilevelList", "listIndents", "numberingValue"] as const),
];
/** The ones that are not for the selected paragraphs. */
const ANYWHERE: ReadonlySet<DialogName> = new Set(["shortcuts", "clipboard", "pasteSpecial"]);
/** The ones for the list the selection is in: its indents, and a number of its. */
const IN_LIST: Readonly<Partial<Record<DialogName, (state: EditorState) => unknown>>> = {
  listIndents: listAt,
  numberingValue: listValueAt,
};

/** Transaction metadata set by `openDialog`: the dialog's name. */
export const dialogRequest = "dialogRequest";

/**
 * Asks the UI to open Word's Font, Paragraph, Tabs or Language (Set Proofing Language, 38.2)
 * dialog for the selection, or the keyboard shortcuts' help (`"shortcuts"`, 39.2), or
 * the clipboard's keys (`"clipboard"`, 49.3), or Paste Special (`"pasteSpecial"`, 52.4), or for a new style from the selection (`"style"`,
 * 50.4), or for the selection's list (`"bullet"`, `"numberFormat"`, `"multilevelList"`,
 * `"listIndents"`, `"numberingValue"`), with a transaction that changes nothing and carries
 * `dialogRequest`. A formatting dialog applies in a Word document where the selection has a
 * paragraph, the other three always; without such a UI nothing opens.
 */
export function openDialog(name: DialogName): Command {
  return (state, dispatch) => {
    if (!DIALOGS.includes(name) || (!ANYWHERE.has(name) && !paragraphFormatAt(state))) return false;
    const list = IN_LIST[name];
    if (list && !list(state)) return false;
    dispatch?.(state.tr.setMeta(dialogRequest, name));
    return true;
  };
}

/** Transaction metadata set by `openStyleDialog`: the style's id. */
const styleRequest = "styleRequest";

/**
 * Asks the UI for the dialog that changes style `id` (Word's Modify Style, 50.4); `openDialog`'s
 * `"style"` is for a new one. Applies when there is such a style, or it can be added.
 */
export function openStyleDialog(id: string): Command {
  return (state, dispatch) => {
    if (!styleDefinition(state, id)) return false;
    dispatch?.(state.tr.setMeta(dialogRequest, "style").setMeta(styleRequest, id));
    return true;
  };
}

/** The style `tr` asks to change (`openStyleDialog`); null for a new one, or no such request. */
export function requestedStyle(tr: Transaction): string | null {
  const id = tr.getMeta(styleRequest);
  return typeof id === "string" ? id : null;
}

/** The dialog `tr` asks for (`openDialog`), or null. */
export function requestedDialog(tr: Transaction): DialogName | null {
  const name = tr.getMeta(dialogRequest);
  return DIALOGS.includes(name as DialogName) ? (name as DialogName) : null;
}

/**
 * Runs `commands` one after another as one transaction (one undo step), each on the state the
 * ones before it left; applies when any of them does. A dialog's OK runs what it set this way.
 */
export function chainCommands(commands: readonly Command[]): Command {
  return (state, dispatch) => {
    let current = state;
    let tr: Transaction | null = null;
    for (const command of commands) {
      command(current, (next) => {
        if (!tr) tr = next;
        else {
          for (const step of next.steps) tr.step(step);
          if (next.storedMarks !== current.storedMarks) tr.setStoredMarks(next.storedMarks);
          keepNumbers(tr, next);
        }
        current = current.apply(next);
      });
    }
    if (!tr) return false;
    dispatch?.(tr);
    return true;
  };
}
