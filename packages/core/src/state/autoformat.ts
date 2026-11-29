/**
 * Word's AutoFormat As You Type (38.5, ADR-0021): an opt-in plugin, beside `wordKeymap()`. Each
 * rule applies after the character typed (a space, a quote, a closing parenthesis, Enter) as an
 * undo step of its own, so the next Ctrl+Z puts the typed text back, as in Word. It reads only
 * what the view marks as typed (`typedText`): IME composition, paste, drops, undo and other
 * editors' steps never fire it.
 */
import type { Node } from "../model/index.js";
import { closeHistory } from "./history.js";
import { TextSelection } from "./selection.js";
import { type EditorState, isRemote, Plugin, type Transaction } from "./state.js";
import { trackTransaction } from "./track.js";
import { wordContext } from "./word.js";
import { type ListStart, setParagraphBorders, wrapInWordList } from "./wordformat.js";

/**
 * Transaction metadata the view sets on what the keyboard typed through `beforeinput` (the text,
 * or "\n" for Enter): what `autoFormat()` reacts to. Composition and paste never carry it.
 */
export const typedText = "typedText";

/** Word's AutoCorrect entries AutoFormat's company has: typed with their closing parenthesis. */
const SYMBOLS: Readonly<Record<string, string>> = {
  "(c)": "©",
  "(r)": "®",
  "(tm)": "™",
  "(e)": "€",
};

/** A line of three or more of these, then Enter: Word's border under the paragraph. */
const BORDER_LINES: Readonly<Record<string, { style: string; size: number }>> = {
  "-": { style: "single", size: 6 },
  _: { style: "single", size: 18 },
  "=": { style: "double", size: 6 },
  "*": { style: "dotted", size: 18 },
  "~": { style: "wave", size: 6 },
  "#": { style: "triple", size: 6 },
};

/** "1." "3)" "a)" "A." "i." "IV)": a list's first number as Word reads one. */
function listStart(prefix: string): ListStart | null {
  const m = /^(\d{1,3}|[a-zA-Z]|[ivxIVX]{1,4})([.)])$/.exec(prefix);
  if (!m) return null;
  const [, value = "", close = "."] = m;
  const text = `%1${close}`;
  if (/^\d/.test(value)) return { format: "decimal", start: Number(value), text };
  if (/^[ivx]+$/.test(value) && (value.length > 1 || value === "i"))
    return { format: "lowerRoman", start: roman(value), text };
  if (/^[IVX]+$/.test(value) && (value.length > 1 || value === "I"))
    return { format: "upperRoman", start: roman(value), text };
  const code = value.toLowerCase().charCodeAt(0) - 96;
  return {
    format: value === value.toLowerCase() ? "lowerLetter" : "upperLetter",
    start: code,
    text,
  };
}

function roman(text: string): number {
  const values: Record<string, number> = { i: 1, v: 5, x: 10 };
  let total = 0;
  const chars = text.toLowerCase();
  for (let i = 0; i < chars.length; i++) {
    const v = values[chars[i] as string] ?? 0;
    const next = values[chars[i + 1] as string] ?? 0;
    total += v < next ? -v : v;
  }
  return total;
}

/** The text of the caret's paragraph before the caret, if the caret is in one. */
function textBefore(state: EditorState): { text: string; start: number } | null {
  const { selection } = state;
  if (!(selection instanceof TextSelection) || !selection.empty) return null;
  const { $from } = selection;
  if (!$from.parent.isTextblock) return null;
  // Inline atoms (fields, pictures) count as one character that is no letter.
  return {
    text: $from.parent.textBetween(0, $from.parentOffset, undefined, "￼"),
    start: $from.start(),
  };
}

/** A straight quote typed after `before`: Word's opening or closing curly one. */
function curly(quote: string, before: string): string {
  const opening = before === "" || /[\s([{—–-]$/u.test(before);
  if (quote === '"') return opening ? "“" : "”";
  return opening ? "‘" : "’";
}

/** The AutoFormat a typed `text` asks for in `state` (after it), or null. */
function rule(state: EditorState, typed: string): Transaction | null {
  const context = wordContext(state);
  if (!context) return null;
  if (typed === "\n") return borderRule(state);
  const at = textBefore(state);
  if (!at) return null;
  const { text, start } = at;
  const end = start + text.length;
  const tr = state.tr;
  if (typed === '"' || typed === "'") {
    const before = text.slice(0, -1);
    tr.insertText(curly(typed, before), end - 1, end);
    return tr;
  }
  if (typed === ")") {
    for (const [from, to] of Object.entries(SYMBOLS))
      if (text.toLowerCase().endsWith(from)) {
        tr.insertText(to, end - from.length, end);
        return tr;
      }
    return null;
  }
  if (typed !== " ") return null;
  // A list's start at the paragraph's start: "1. ", "a) ", "* ", "- ".
  const prefix = text.slice(0, -1);
  if (/^[*-]$/.test(prefix) || listStart(prefix)) {
    const $from = state.selection.$from;
    if (context.resolver.paragraph($from.parent.attrs).paragraph.numbering) return null;
    const kind = listStart(prefix) ? "orderedList" : "bulletList";
    const deleted = state.apply(tr.delete(start, end));
    let done: Transaction | null = null;
    // Word's "- " bullets with a dash; "* " is its usual bullet.
    const opening =
      listStart(prefix) ?? (prefix === "-" ? { format: "bullet", text: "–" } : undefined);
    wrapInWordList(kind, opening)(deleted, (next) => {
      done = next;
    });
    if (!done) return null;
    for (const step of (done as Transaction).steps) tr.step(step);
    return tr;
  }
  // "word -- word " (or " - "): an en dash; "word--word ": an em dash.
  const dash = /(\S)( -{1,2} )(\S+) $/.exec(text) ?? /(\w)(--)(\w+) $/u.exec(text);
  if (dash) {
    const from = start + (dash.index ?? 0) + (dash[1] as string).length;
    const middle = dash[2] as string;
    const to = from + middle.length;
    tr.insertText(middle === "--" ? "—" : " – ", from, to);
    return tr;
  }
  return null;
}

/** "---" then Enter: the paragraph emptied, a border under it, as Word draws one. */
function borderRule(state: EditorState): Transaction | null {
  const { $from } = state.selection;
  if (!state.selection.empty || $from.parentOffset !== 0) return null;
  const index = $from.index($from.depth - 1);
  if (index === 0) return null;
  const parent = $from.node($from.depth - 1);
  const previous = parent.child(index - 1) as Node;
  const line = previous.isTextblock ? previous.textContent : "";
  const char = line[0];
  const kind = char ? BORDER_LINES[char] : undefined;
  if (!kind || line.length < 3 || line !== char?.repeat(line.length)) return null;
  const start = $from.before() - previous.nodeSize + 1;
  const tr = state.tr.delete(start, start + previous.content.size);
  const inside = state.apply(tr.setSelection(TextSelection.create(tr.doc, start)));
  let done: Transaction | null = null;
  setParagraphBorders({ bottom: { style: kind.style, size: kind.size, space: 1, color: "auto" } })(
    inside,
    (next) => {
      done = next;
    },
  );
  if (!done) return null;
  for (const step of (done as Transaction).steps) tr.step(step);
  // The caret stays in the new paragraph.
  return tr.setSelection(TextSelection.create(tr.doc, tr.mapping.map(state.selection.head)));
}

/**
 * Word's AutoFormat As You Type (38.5): "1. " "a) " and the like start a numbered list, "* " and
 * "- " a bulleted one, "---" (and `___` `===` `***` `~~~` `###`) then Enter a border under the
 * paragraph, straight quotes become curly ones, (c) (r) (tm) (e) their symbols, and "--" between
 * words a dash. Each is its own undo step after the typed character. Opt-in, as `wordKeymap()`.
 */
export function autoFormat(): Plugin {
  return new Plugin({
    appendTransaction(transactions, _old, state) {
      const last = transactions[transactions.length - 1];
      if (!last || transactions.some(isRemote)) return null;
      const typed = last.getMeta(typedText) as string | undefined;
      if (typeof typed !== "string" || !last.docChanged) return null;
      const tr = rule(state, typed);
      // Recorded as tracked changes while tracking, as the typing it follows (none it cannot be).
      const tracked = tr && trackTransaction(state, tr);
      return tracked ? tracked.setMeta(closeHistory, true) : null;
    },
  });
}
