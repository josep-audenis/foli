/**
 * Word's AutoFormat As You Type (38.5, ADR-0021): an opt-in plugin, beside `wordKeymap()`. Each
 * rule applies after the character typed (a space, a quote, a closing parenthesis, Enter) as an
 * undo step of its own, so the next Ctrl+Z puts the typed text back, as in Word. It reads only
 * what the view marks as typed (`typedText`): IME composition, paste, drops, undo and other
 * editors' steps never fire it.
 */

import type { Node } from "../model/index.js";
import { Mapping } from "../transform/stepmap.js";
import type { Step } from "../transform/steps.js";
import { changeName } from "./change.js";
import { closeHistory, historyOp, rebaseSteps } from "./history.js";
import { TextSelection } from "./selection.js";
import {
  type Command,
  type EditorState,
  isRemote,
  Plugin,
  PluginKey,
  type Transaction,
} from "./state.js";
import { trackTransaction, untracked } from "./track.js";
import { EnvelopeStep, type WordContext, wordContext } from "./word.js";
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
function rule(state: EditorState, typed: string): Made | null {
  const context = wordContext(state);
  if (!context) return null;
  const made = (rule: AutoFormatRule, tr: Transaction | null, from: number, to = from) =>
    tr && { rule, tr, from, to };
  if (typed === "\n") return made("borders", borderRule(state), state.selection.$from.start() - 2);
  const found = textBefore(state, context);
  if (!found) return null;
  const { text, at } = found;
  /** The range of characters `from..to` of `text`. */
  const range = (from: number, to: number) => [at[from] as number, (at[to - 1] as number) + 1];
  if (typed === '"' || typed === "'") {
    if (!text.endsWith(typed)) return null;
    const [from, to] = range(text.length - 1, text.length) as [number, number];
    return made("quotes", state.tr.insertText(curly(typed, text.slice(0, -1)), from, to), from, to);
  }
  if (typed === ")") {
    for (const [name, symbol] of Object.entries(SYMBOLS))
      if (text.toLowerCase().endsWith(name)) {
        const [from, to] = range(text.length - name.length, text.length) as [number, number];
        return made("symbols", state.tr.insertText(symbol, from, to), from, from + 1);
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
    return made("lists", tr.delete(tr.mapping.map(from), tr.mapping.map(to)), $from.start());
  }
  // "word -- word " (or " - "): an en dash; "word--word ": an em dash.
  const spaced = /(\S)( -{1,2} )\S+ $/u.exec(text);
  const joined = spaced ? null : /([\p{L}\p{N}])(--)[\p{L}\p{N}]+ $/u.exec(text);
  const dash = spaced ?? joined;
  if (dash) {
    const first = dash.index + (dash[1] as string).length;
    const middle = dash[2] as string;
    const [from, to] = range(first, first + middle.length) as [number, number];
    const text = joined ? "—" : " – ";
    return made("dashes", state.tr.insertText(text, from, to), from, from + text.length);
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

/** What AutoFormat does, each to be stopped on its own (52.5). */
export type AutoFormatRule = "lists" | "borders" | "quotes" | "symbols" | "dashes";
const RULES: readonly AutoFormatRule[] = ["lists", "borders", "quotes", "symbols", "dashes"];

/** What a rule makes, and where it shows. */
interface Made {
  rule: AutoFormatRule;
  tr: Transaction;
  from: number;
  to: number;
}

export interface AutoFormatOptions {
  /** The rules that are off, as the app kept them from `onChange`. */
  off?: readonly AutoFormatRule[] | undefined;
  /** The user stopped a rule, or turned it on again: the ones that are off now, for the app to keep. */
  onChange?: ((off: AutoFormatRule[]) => void) | undefined;
}

/** The last AutoFormat, while the caret is in its paragraph and nobody changed what it made. */
interface Last {
  rule: AutoFormatRule;
  from: number;
  to: number;
  /** The start of the text the caret was in. */
  caret: number;
  /** Its steps taken back, for the document right after it, and what changed since. */
  steps: readonly Step[];
  since: Since | null;
  /** The document it is in: a story changed from outside its editor (undo) is another one. */
  doc: Node;
}
/** A chain, not a list: nothing is copied at each key typed on. */
interface Since {
  before: Since | null;
  mapping: Mapping;
}
interface AutoFormatState {
  last: Last | null;
  settings: { off: Set<AutoFormatRule>; onChange: AutoFormatOptions["onChange"] };
}

const key = new PluginKey<AutoFormatState>("autoFormat");
const madeBy = "autoFormatted";

/** Whether `doc` is the one `last` is in; made again the same, it is (a story, after a rebase). */
const isIn = (last: Last, doc: Node) => last.doc === doc || last.doc.eq(doc);

/** `last` after `tr`: moved with it, or null when `tr` changed what it made or the caret left. */
function follow(last: Last, tr: Transaction): Last | null {
  if (tr.getMeta(historyOp) || !isIn(last, tr.before)) return null;
  const { $from } = tr.selection;
  const inText = $from.parent.isTextblock;
  if (!tr.docChanged) return inText && $from.start() === last.caret ? last : null;
  const { mapping } = tr;
  const [from, to] = [mapping.map(last.from, 1), mapping.map(last.to, -1)];
  const text = (doc: Node, a: number, b: number) => (a < b ? doc.textBetween(a, b, "\n") : "");
  if (text(tr.before, last.from, last.to) !== text(tr.doc, from, to)) return null;
  // Nor its paragraph's list or border, which are what the rule made of an empty one.
  const block = (doc: Node, pos: number) => doc.resolve(pos).parent;
  if (!block(tr.before, last.from).sameMarkup(block(tr.doc, from))) return null;
  const caret = mapping.map(last.caret, -1);
  if (!inText || $from.start() !== caret) return null;
  return { ...last, from, to, caret, since: { before: last.since, mapping }, doc: tr.doc };
}

/**
 * Word's AutoFormat As You Type (38.5): "1. " "a) " and the like start a numbered list, "* " and
 * "- " a bulleted one, "---" (and `___` `===` `***` `~~~` `###`) then Enter a border under the
 * paragraph, straight quotes become curly ones, (c) (r) (tm) (e) their symbols, and "--" between
 * words a dash. Each is its own undo step after the typed character. Opt-in, as `wordKeymap()`.
 * It runs before the built-in plugins: what they append to the typing (a content control's
 * placeholder going) joins AutoFormat's undo step, not the typing's.
 *
 * The last one can be taken back on its own (`autoFormatted`, `undoAutoFormat`), and each rule
 * turned off (`setAutoFormatRule`), for all the editors made with this plugin (52.5).
 */
export function autoFormat({ off = [], onChange }: AutoFormatOptions = {}): Plugin {
  const settings = { off: new Set(off.filter((rule) => RULES.includes(rule))), onChange };
  return new Plugin<AutoFormatState>({
    key,
    state: {
      init: () => ({ last: null, settings }),
      apply(tr, value) {
        const made = tr.getMeta(madeBy) as Omit<Made, "tr"> | null | undefined;
        // Taken back (`undoAutoFormat`), or put away.
        if (made === null) return { settings, last: null };
        if (made) {
          // A list's or a style's definition stays in the document: others may use it by now.
          const steps = tr.steps
            .map((step, i) => step.invert(tr.docs[i] as Node))
            .filter((step) => !(step instanceof EnvelopeStep))
            .reverse();
          const caret = tr.selection.$from.start();
          return { settings, last: { ...made, caret, steps, since: null, doc: tr.doc } };
        }
        const last = value.last && follow(value.last, tr);
        return last === value.last ? value : { settings, last };
      },
    },
    appendTransaction(transactions, _old, state) {
      const last = transactions[transactions.length - 1];
      if (!last || transactions.some(isRemote)) return null;
      const typed = last.getMeta(typedText) as string | undefined;
      if (typeof typed !== "string" || !last.docChanged) return null;
      const made = rule(state, typed);
      if (!made || settings.off.has(made.rule)) return null;
      // Recorded as tracked changes while tracking, as the typing it follows (none it cannot be).
      const tracked = trackTransaction(state, made.tr);
      if (!tracked) return null;
      const { rule: name, from, to } = made;
      return tracked
        .setMeta(closeHistory, true)
        .setMeta(changeName, "AutoFormat")
        .setMeta(madeBy, { rule: name, from, to });
    },
  });
}

const lastOf = (state: EditorState): Last | null => {
  const last = key.getState(state)?.last;
  return last && isIn(last, state.doc) ? last : null;
};

/**
 * What AutoFormat did last, and where, for Word's AutoCorrect Options button; null once the caret
 * leaves its paragraph, or what it made is changed or undone.
 */
export function autoFormatted(
  state: EditorState,
): { rule: AutoFormatRule; from: number; to: number } | null {
  const last = lastOf(state);
  return last ? { rule: last.rule, from: last.from, to: last.to } : null;
}

/**
 * Puts back what was typed before the last AutoFormat (`autoFormatted`), and leaves what was typed
 * since: a change of its own, which undo takes back.
 */
export const undoAutoFormat: Command = (state, dispatch) => {
  const last = lastOf(state);
  if (!last) return false;
  const mappings: Mapping[] = [];
  for (let at = last.since; at; at = at.before) mappings.unshift(at.mapping);
  const since = new Mapping();
  for (const mapping of mappings) since.appendMapping(mapping);
  const steps = rebaseSteps(last.steps, since, state.doc);
  if (!steps.length) return false;
  if (dispatch) {
    const tr = state.tr;
    for (const step of steps) tr.step(step);
    // The steps of a tracked change taken back leave what was there: none of their own.
    tr.setMeta(untracked, true)
      .setMeta(closeHistory, true)
      .setMeta(changeName, "Undo AutoFormat")
      .setMeta(madeBy, null);
    dispatch(tr);
  }
  return true;
};

/** Stops offering to take the last AutoFormat back (Escape at its button). */
export const dismissAutoFormat: Command = (state, dispatch) => {
  if (!lastOf(state)) return false;
  dispatch?.(state.tr.setMeta(madeBy, null));
  return true;
};

/** AutoFormat's rules and whether each is on; empty without `autoFormat()`. */
export function autoFormatRules(state: EditorState): { rule: AutoFormatRule; on: boolean }[] {
  const settings = key.getState(state)?.settings;
  return settings ? RULES.map((rule) => ({ rule, on: !settings.off.has(rule) })) : [];
}

/** Turns one of AutoFormat's rules on or off ("Stop automatically creating lists"). */
export function setAutoFormatRule(rule: AutoFormatRule, on: boolean): Command {
  return (state, dispatch) => {
    const settings = key.getState(state)?.settings;
    if (!settings || !RULES.includes(rule) || settings.off.has(rule) !== on) return false;
    if (dispatch) {
      if (on) settings.off.delete(rule);
      else settings.off.add(rule);
      settings.onChange?.([...settings.off]);
      // Changes nothing in the document: tells the listeners.
      dispatch(state.tr);
    }
    return true;
  };
}
