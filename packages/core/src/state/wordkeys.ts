import { openDialog } from "./dialogs.js";
import { toggleList } from "./lists.js";
import { Plugin } from "./state.js";
import { redoOrRepeat } from "./undolist.js";
import { changeCase, copyFormat, pasteFormat, toggleFormattingMarks } from "./wordformat.js";

/**
 * Word's own meaning for keys Foli gives to something else by default (docs/keyboard.md): add it
 * to `createEditor`'s plugins for an editor that behaves as Word. Shift+F3 changes case (not
 * find's previous result), Ctrl+Shift+L is the bulleted list, Ctrl+Shift+C copies formatting and
 * Ctrl+Shift+V pastes it while some is copied (else the key goes on to the plain-text paste),
 * Ctrl+Shift+8 shows or hides formatting marks, Ctrl+D asks for the Font dialog (`openDialog`),
 * F1 for the keyboard shortcuts' help, F4 repeats the last change (`redoOrRepeat`).
 */
export function wordKeymap(): Plugin {
  return new Plugin({
    keymap: {
      "Shift-F3": changeCase("cycle"),
      "Mod-Shift-l": toggleList("bulletList"),
      "Mod-Shift-c": copyFormat(),
      "Mod-Shift-v": pasteFormat,
      // Ctrl+* on a US keyboard; the numbered list keeps Ctrl+Shift+7.
      "Mod-Shift-8": toggleFormattingMarks,
      // Word's Repeat (52.3); after an undo it redoes, as Ctrl+Y.
      F4: redoOrRepeat,
      // Word's Paste Special (52.4; the toolbar opens it).
      "Mod-Alt-v": openDialog("pasteSpecial"),
      // Word's Font dialog (the toolbar opens it; the browser's bookmark key otherwise).
      "Mod-d": openDialog("font"),
      // Word's Help: here the keyboard shortcuts' help (39.2), not the browser's.
      F1: openDialog("shortcuts"),
    },
  });
}
