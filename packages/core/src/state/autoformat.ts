/**
 * Word's AutoFormat As You Type (38.5, ADR-0021): an opt-in plugin, beside `wordKeymap()`. Each
 * rule applies after the character typed (a space, a quote, a closing parenthesis, Enter) as an
 * undo step of its own, so the next Ctrl+Z puts the typed text back, as in Word. It reads only
 * what the view marks as typed (`typedText`): IME composition, paste, drops, undo and other
 * editors' steps never fire it.
 */
import { changeName } from "./change.js";
import { closeHistory } from "./history.js";
import { TextSelection } from "./selection.js";
import { type EditorState, isRemote, Plugin, type Transaction } from "./state.js";
import { trackTransaction } from "./track.js";
import { type WordContext, wordContext } from "./word.js";
import { type ListStart, styleNamed, wrapInWordList } from "./wordformat.js";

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

/**
 * A line of three or more of these, then Enter: the border Word draws under the paragraph.
 * shortcut: styles and sizes as Word writes them as far as known, not read from a file Word saved
 * (its object model does not run AutoFormat); check them against one when a Word UI run is done.
 */
const BORDER_LINES: Readonly<Record<string, { style: string; size: number }>> = {
  "-": { style: "single", size: 6 },
  _: { style: "single", size: 12 },
  "=": { style: "double", size: 6 },
  "*": { style: "dotted", size: 24 },
  "~": { style: "wave", size: 6 },
  "#": { style: "thinThickThinSmallGap", size: 24 },
};

/** Zero-width markers: not text, nothing between the characters around them. */
const ZERO_WIDTH = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "controlStart",
  "controlEnd",
]);

const ROMAN = /^(?:x{0,3})(?:ix|iv|v?i{0,3})$/;

/** "1." "3)" "a)" "A." "i." "IV)": a list's first number as Word reads one. */
function listStart(prefix: string): ListStart | null {
  const m = /^(\d{1,3}|[a-zA-Z]|[ivxIVX]{1,5})([.)])$/.exec(prefix);
  if (!m) return null;
  const [, value = "", close = "."] = m;
  const text = `%1${close}`;
  if (/^\d/.test(value))
    return Number(value) > 0 ? { format: "decimal", start: Number(value), text } : null;
  const lower = value.toLowerCase();
  // A lone "v" or "x" is a letter; "i", and more than one, a roman number.
  if ((value.length > 1 || lower === "i") && ROMAN.test(lower))
    return { format: lower === value ? "lowerRoman" : "upperRoman", start: roman(lower), text };
  if (value.length > 1) return null;
  return {
    format: lower === value ? "lowerLetter" : "upperLetter",
    start: lower.charCodeAt(0) - 96,
    text,
  };
}

function roman(text: string): number {
  const values: Record<string, number> = { i: 1, v: 5, x: 10 };
  let total = 0;
  for (let i = 0; i < text.length; i++) {
    const v = values[text[i] as string] ?? 0;
    const next = values[text[i + 1] as string] ?? 0;
    total += v < next ? -v : v;
  }
  return total;
}

/**
 * The caret's paragraph's text before the caret, and where each character is: zero-width
 * markers left out, a placeholder's text too (it goes once something is typed), any other inline
 * leaf one character that is no letter.
 */
function textBefore(
  state: EditorState,
  context: WordContext,
): { text: string; at: number[] } | null {
  const { selection } = state;
  if (!(selection instanceof TextSelection) || !selection.empty) return null;
  const { $from } = selection;
  if (!$from.parent.isTextblock) return null;
  const placeholder = styleNamed(context, "Placeholder Text", "character");
  let text = "";
  const at: number[] = [];
  const start = $from.start();
  $from.parent.forEach((node, offset) => {
    if (offset >= $from.parentOffset) return;
    const pos = start + offset;
    if (ZERO_WIDTH.has(node.type.name)) return;
    if (!node.isText) {
      text += "￼";
      at.push(pos);
      return;
    }
    if (placeholder && node.marks.some((m) => m.attrs.id === placeholder)) return;
    const value = (node.text ?? "").slice(0, $from.parentOffset - offset);
    for (let i = 0; i < value.length; i++) at.push(pos + i);
    text += value;
  });
  return { text, at };
}

/** A straight quote typed after `before`: Word's opening or closing curly one. */
function curly(quote: string, before: string): string {
  const opening = before === "" || /[\s([{—–“‘-]$/u.test(before);
  if (quote === '"') return opening ? "“" : "”";
  return opening ? "‘" : "’";
}

/** The AutoFormat a typed `text` asks for in `state` (after it), or null. */
function rule(state: EditorState, typed: string): Transaction | null {
  const context = wordContext(state);
  if (!context) return null;
  if (typed === "\n") return borderRule(state);
  const found = textBefore(state, context);
  if (!found) return null;
  const { text, at } = found;
  /** The range of characters `from..to` of `text`. */
  const range = (from: number, to: number) => [at[from] as number, (at[to - 1] as number) + 1];
  if (typed === '"' || typed === "'") {
    if (!text.endsWith(typed)) return null;
    const [from, to] = range(text.length - 1, text.length) as [number, number];
    return state.tr.insertText(curly(typed, text.slice(0, -1)), from, to);
  }
  if (typed === ")") {
    for (const [name, symbol] of Object.entries(SYMBOLS))
      if (text.toLowerCase().endsWith(name)) {
        const [from, to] = range(text.length - name.length, text.length) as [number, number];
        return state.tr.insertText(symbol, from, to);
      }
    return null;
  }
  if (typed !== " " || !text.endsWith(" ")) return null;
  // A list's start at the paragraph's start: "1. ", "a) ", "* ", "- ".
  const prefix = text.slice(0, -1);
  const opening = listStart(prefix);
  if (opening || prefix === "*" || prefix === "-") {
    const { $from } = state.selection;
    if (context.resolver.paragraph($from.parent.attrs).paragraph.numbering) return null;
    let numbered: Transaction | null = null;
    // Word's "- " bullets with a dash; "* " is its usual bullet.
    wrapInWordList(
      opening ? "orderedList" : "bulletList",
      opening ?? (prefix === "-" ? { format: "bullet", text: "–" } : undefined),
    )(state, (tr) => {
      numbered = tr;
    });
    if (!numbered) return null;
    const tr = numbered as Transaction;
    const [from, to] = range(0, text.length) as [number, number];
    return tr.delete(tr.mapping.map(from), tr.mapping.map(to));
  }
  // "word -- word " (or " - "): an en dash; "word--word ": an em dash.
  const spaced = /(\S)( -{1,2} )\S+ $/u.exec(text);
  const joined = spaced ? null : /([\p{L}\p{N}])(--)[\p{L}\p{N}]+ $/u.exec(text);
  const dash = spaced ?? joined;
  if (dash) {
    const first = dash.index + (dash[1] as string).length;
    const middle = dash[2] as string;
    const [from, to] = range(first, first + middle.length) as [number, number];
    return state.tr.insertText(joined ? "—" : " – ", from, to);
  }
  return null;
}

/** "---" then Enter at its end: the paragraph emptied, a border under it, as Word draws one. */
function borderRule(state: EditorState): Transaction | null {
  const { $from } = state.selection;
  // The new paragraph Enter made, empty: the line was the whole paragraph.
  if (!state.selection.empty || $from.parent.content.size !== 0) return null;
  const index = $from.index($from.depth - 1);
  if (index === 0) return null;
  const previous = $from.node($from.depth - 1).child(index - 1);
  const line = previous.isTextblock ? previous.textContent : "";
  const char = line[0];
  const kind = char ? BORDER_LINES[char] : undefined;
  if (!kind || line.length < 3 || line !== char?.repeat(line.length)) return null;
  if (line.length !== previous.content.size) return null;
  const pos = $from.before() - previous.nodeSize;
  const borders = { bottom: { style: kind.style, size: kind.size, space: 1, color: "auto" } };
  const tr = state.tr.setNodeMarkup(pos, previous.type, { ...previous.attrs, borders });
  return tr.delete(pos + 1, pos + 1 + previous.content.size);
}

/**
 * Word's AutoFormat As You Type (38.5): "1. " "a) " and the like start a numbered list, "* " and
 * "- " a bulleted one, "---" (and `___` `===` `***` `~~~` `###`) then Enter a border under the
 * paragraph, straight quotes become curly ones, (c) (r) (tm) (e) their symbols, and "--" between
 * words a dash. Each is its own undo step after the typed character. Opt-in, as `wordKeymap()`.
 * It runs before the built-in plugins: what they append to the typing (a content control's
 * placeholder going) joins AutoFormat's undo step, not the typing's.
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
      return tracked ? tracked.setMeta(closeHistory, true).setMeta(changeName, "AutoFormat") : null;
    },
  });
}
