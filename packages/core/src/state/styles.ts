/**
 * Styles made, changed and deleted (Phase 50, ADR-0026). A style's definition is an entry of the
 * document's envelope, so each command here is one transaction of `EnvelopeStep`s: one undo step,
 * merged property by property with others' changes (`merge3`). Word records none of them as a
 * tracked change, nor does Foli.
 */
import { deepEqual } from "../model/attrs.js";
import type { Attrs, Mark, MarkJSON, Node } from "../model/index.js";
import { NodeMarkupBatchStep, NodeMarkupStep, RemoveMarkStep } from "../transform/steps.js";
import type { ParagraphPropertiesJSON, StyleJSON } from "../v3/document.js";
import { Resolver, type RunFormat } from "../v3/resolve.js";
import { PARAGRAPH_PROPERTY_KEYS, RUN_PROPERTY_MARKS, schema } from "../v3/schema.js";
import { styleListing, wordStyle } from "../v3/stylenames.js";
import { attempt } from "./attempt.js";
import { isShared, resourceNumber } from "./ids.js";
import { withLevelLink } from "./numbering.js";
import { marksAt, TextSelection } from "./selection.js";
import type { Command, EditorState, Transaction } from "./state.js";
import {
  freeStyleName,
  merge3,
  namedStyles,
  partOf,
  styleNameTaken,
  type WordEnvelope,
  withEnvelope,
  wordContext,
} from "./word.js";
import {
  builtinName,
  builtinStyle,
  defaultParagraphStyleOf,
  ensureStyle,
  OFFERED_STYLES,
  paragraphStyleAt,
  paragraphsIn,
  runsIn,
  setParagraphStyle,
  setRunMark,
  styleNamed,
} from "./wordformat.js";

/** A paragraph or character style, as a list of them shows it. */
export interface StyleInfo {
  id: string;
  name: string;
  type: "paragraph" | "character";
  /**
   * Of a paragraph style that text alone can be given too (Word's linked): the id of the
   * character style that is its other half (`characterStyleAt`), which the list leaves out.
   */
  linked: string | null;
  basedOn: string | null;
  /** The style of the paragraph Enter makes at the end of one in this style; null: this one. */
  next: string | null;
  /** One of Word's own: it can be changed, not renamed or deleted. */
  builtIn: boolean;
  /** The style of paragraphs that name none (Normal). */
  isDefault: boolean;
  /** Whether the Styles gallery shows it. */
  quick: boolean;
  /** Its place among Word's recommended styles, lowest first. */
  priority: number;
  /** Whether Word hides it until it is used. */
  hidden: boolean;
  /** False for one of Word's that the document gets when it is first applied or changed. */
  inDocument: boolean;
}

/** What a style says itself, without what it takes from the one it is based on. */
export interface StyleDefinition {
  name: string;
  basedOn: string | null;
  next: string | null;
  quick: boolean;
  paragraph: ParagraphPropertiesJSON;
  /** Its text formatting, as marks. */
  run: MarkJSON[];
}

/**
 * Why a style cannot be made or changed so: a name that is missing, has characters Word refuses
 * (`{ } \ ; ,`) or over 253 of them, or is another style's; one of Word's own renamed, deleted
 * or its name given to another; a base that would lead back to the style; a base or a next style
 * that does not fit (another type, none in the document, any for the default style); no such style.
 */
export type StyleProblem =
  | "name-missing"
  | "name-invalid"
  | "name-taken"
  | "built-in"
  | "loop"
  | "wrong-base"
  | "unknown";

type Paragraph = ParagraphPropertiesJSON;
type Json = Record<string, unknown>;

/** The paragraph properties a style can hold; `ext` and the paragraph mark's are a paragraph's. */
const PARAGRAPH_KEYS = PARAGRAPH_PROPERTY_KEYS.filter(
  (key) => !["style", "markFormat", "ext"].includes(key),
);
const RUN_MARKS = RUN_PROPERTY_MARKS.filter((name) => name !== "characterStyle");
/** Properties of several values, each inherited on its own. */
const PARTS = new Set(["indent", "spacing", "borders", "numbering"]);
/** Marks of several values, each inherited on its own. */
const MARK_PARTS = new Set(["font", "fontSize", "lang", "bold", "italic"]);

const isSet = (value: unknown) => value !== null && value !== undefined;

/** `style`'s paragraph properties: those set, and only those a style holds. */
function paragraphOf(from: object | undefined): Paragraph {
  const given = (from ?? {}) as Json;
  return structuredClone(
    Object.fromEntries(PARAGRAPH_KEYS.flatMap((k) => (isSet(given[k]) ? [[k, given[k]]] : []))),
  );
}

/** Marks as a style keeps them: text formatting only, without attributes that say nothing. */
function runOf(marks: readonly MarkJSON[] | undefined): MarkJSON[] {
  return (marks ?? []).flatMap(({ type, attrs }) => {
    if (!RUN_MARKS.includes(type)) return [];
    const specs = schema.marks[type]?.spec.attrs ?? {};
    const kept = Object.entries(attrs ?? {}).filter(
      ([key, value]) => value !== undefined && value !== specs[key]?.default,
    );
    return [{ type, ...(kept.length ? { attrs: Object.fromEntries(kept) } : {}) }];
  });
}

/** `over` on top of `under`, as a style's paragraph properties go over its base's. @internal */
export function layerParagraph(under: Paragraph, over: Paragraph): Paragraph {
  const out: Json = { ...under, ...over };
  for (const key of PARTS) {
    const [below, above] = [(under as Json)[key], (over as Json)[key]] as (Json | undefined)[];
    if (!below || !above) continue;
    const kept = { ...below };
    // A first line's indent and a hanging one are one value.
    if (key === "indent" && above.firstLine !== undefined) delete kept.hanging;
    else if (key === "indent" && above.hanging !== undefined) delete kept.firstLine;
    out[key] = { ...kept, ...above };
  }
  if (under.tabs && over.tabs) {
    const own = new Set(over.tabs.map((t) => t.position));
    out.tabs = [...under.tabs.filter((t) => !own.has(t.position)), ...over.tabs].sort(
      (a, b) => a.position - b.position,
    );
  }
  return out;
}

/** `over` on top of `under`, as a style's text formatting goes over its base's. @internal */
export function layerRun(under: readonly MarkJSON[], over: readonly MarkJSON[]): MarkJSON[] {
  const out = new Map(under.map((m) => [m.type, m]));
  for (const mark of over) {
    const below = out.get(mark.type);
    if (!below || !MARK_PARTS.has(mark.type)) {
      out.set(mark.type, mark);
      continue;
    }
    const specs = schema.marks[mark.type]?.spec.attrs ?? {};
    const attrs: Json = {};
    for (const key of Object.keys(specs)) {
      const given = mark.attrs?.[key] === undefined ? specs[key]?.default : mark.attrs[key];
      // A font and the theme's for the same script are one value.
      const twin = key.endsWith("Theme") ? key.slice(0, -5) : `${key}Theme`;
      const other = mark.type === "font" && isSet(mark.attrs?.[twin]);
      const was = below.attrs?.[key] === undefined ? specs[key]?.default : below.attrs[key];
      attrs[key] = isSet(given) || other ? (given ?? null) : (was ?? null);
    }
    out.set(mark.type, ...([{ type: mark.type, attrs }] as const));
  }
  return runOf([...out.values()]);
}

interface Index {
  byId: Map<string, StyleJSON>;
  /** The default paragraph and character styles' ids. */
  normal: string | null;
  font: string | null;
}
/** By list of styles: a style's chain asks for many of them. */
const indexes = new WeakMap<object, Index>();

function indexOf(envelope: WordEnvelope): Index {
  let index = indexes.get(envelope.styles);
  if (!index) {
    const byId = new Map<string, StyleJSON>();
    // With duplicate ids, the first wins, as in Word.
    for (const s of envelope.styles) if (!byId.has(s.id)) byId.set(s.id, s);
    const normal = defaultParagraphStyleOf({ envelope });
    index = { byId, normal, font: defaultParagraphStyleOf({ envelope }, "character") };
    indexes.set(envelope.styles, index);
  }
  return index;
}

const byId = (envelope: WordEnvelope, id: string | null | undefined) =>
  id == null ? undefined : indexOf(envelope).byId.get(id);

/** `style` and those it is based on, the root first. */
function chainOf(envelope: WordEnvelope, style: StyleJSON | undefined): StyleJSON[] {
  const out = new Set<StyleJSON>();
  for (let at = style; at && !out.has(at); ) {
    out.add(at);
    const base = byId(envelope, at.basedOn);
    at = base?.type === at.type ? base : undefined;
  }
  return [...out].reverse();
}

/** What `style` gives with all it is based on. */
function wholeOf(envelope: WordEnvelope, style: StyleJSON | undefined) {
  let paragraph: Paragraph = {};
  let run: MarkJSON[] = [];
  for (const s of chainOf(envelope, style)) {
    paragraph = layerParagraph(paragraph, paragraphOf(s.paragraph));
    run = layerRun(run, runOf(s.run));
  }
  return { paragraph, run };
}

/** The character style that gives text the look of paragraph style `style`, if they are linked. */
function linkedText(envelope: WordEnvelope, style: StyleJSON | undefined): StyleJSON | undefined {
  const text = style?.type === "paragraph" ? byId(envelope, style.link) : undefined;
  return text?.type === "character" ? text : undefined;
}

/**
 * The style `id` stands for, in `state`'s document: a paragraph style for the character style linked to
 * it (they are one style, as in Word); one of Word's own that the document lacks is added.
 * `write`: the document is to have what this gives (`ensureStyle`).
 * @internal
 */
export function styleFor(
  state: EditorState,
  id: string,
  write = false,
): { style: StyleJSON; envelope: WordEnvelope; added: boolean } | null {
  const envelope = wordContext(state)?.envelope;
  if (!envelope) return null;
  const style = byId(envelope, id);
  if (style) {
    const owner = style.type === "character" ? byId(envelope, style.link) : undefined;
    const found = linkedText(envelope, owner) === style ? (owner as StyleJSON) : style;
    return found.type === "paragraph" || found.type === "character"
      ? { style: found, envelope, added: false }
      : null;
  }
  const name = builtinName(id);
  const type = name && builtinStyle({ envelope }, name)?.type;
  if (!type || styleNamed({ envelope }, name, type)) return null;
  const made = ensureStyle(state, name, type, envelope, write);
  const added = made && byId(made.envelope, made.id);
  return made && added ? { style: added, envelope: made.envelope, added: true } : null;
}

const isWords = (style: StyleJSON) => wordStyle(style.name ?? style.id) !== null;

function infoOf(envelope: WordEnvelope, style: StyleJSON, inDocument: boolean): StyleInfo {
  const type = style.type as StyleInfo["type"];
  const { normal, font } = indexOf(envelope);
  const base = byId(envelope, style.basedOn);
  return {
    id: style.id,
    name: style.name ?? style.id,
    type,
    linked: linkedText(envelope, style)?.id ?? null,
    // Text that names no character style is in the default one: based on it is based on none.
    basedOn: base && !(type === "character" && base.id === font) ? base.id : null,
    next: style.next !== style.id && byId(envelope, style.next) ? (style.next as string) : null,
    builtIn: isWords(style),
    isDefault: type === "paragraph" && normal === style.id,
    ...styleListing(style),
    // Word's own that it shows once they are used.
    ...(!inDocument && /^(heading [4-9]|caption)$/.test(style.name ?? "") ? { hidden: true } : {}),
    inDocument,
  };
}

/** Lists by the envelope's styles: a keystroke gives none, a new style a new list. */
const lists = new WeakMap<object, StyleInfo[]>();

/**
 * The document's paragraph and character styles, and those of Word's it can be given, in Word's
 * recommended order. A paragraph style and its linked character style are one; the default
 * character style and table and list styles are left out.
 */
export function documentStyles(state: EditorState): readonly StyleInfo[] {
  const envelope = wordContext(state)?.envelope;
  if (!envelope) return [];
  const known = lists.get(envelope.styles);
  if (known) return known;
  const seen = new Set<string>();
  const linked = new Set(envelope.styles.map((s) => linkedText(envelope, s)));
  const own = envelope.styles.filter(
    (s) =>
      !seen.has(s.id) &&
      seen.add(s.id) &&
      (s.type === "paragraph" || (s.type === "character" && !s.isDefault && !linked.has(s))),
  );
  const offered = OFFERED_STYLES.flatMap((name) => {
    const style = builtinStyle({ envelope }, name);
    return style && !seen.has(style.id) && !styleNamed({ envelope }, name, style.type) ? style : [];
  });
  const made = [
    ...own.map((s) => infoOf(envelope, s, true)),
    ...offered.map((s) => infoOf(envelope, s, false)),
  ].sort((a, b) => a.priority - b.priority || a.name.localeCompare(b.name));
  lists.set(envelope.styles, made);
  return made;
}

/**
 * The ids of the styles the document's text uses, in its body, headers, footers, notes, text
 * boxes and comments; the default paragraph style is always one of them.
 */
export function usedStyles(state: EditorState): ReadonlySet<string> {
  const context = wordContext(state);
  if (!context) return new Set();
  const { envelope } = context;
  const named = namedStyles(state);
  const used = new Set(envelope.styles.filter((s) => named.has(s.id)).map((s) => s.id));
  // Text in a linked character style is in its paragraph style.
  for (const s of envelope.styles) if (used.has(linkedText(envelope, s)?.id ?? "")) used.add(s.id);
  const normal = defaultParagraphStyleOf(context);
  if (normal) used.add(normal);
  return used;
}

/** What style `id` says itself; null when there is no such paragraph or character style. */
export function styleDefinition(state: EditorState, id: string): StyleDefinition | null {
  const envelope = wordContext(state)?.envelope;
  const found = envelope && styleFor(state, id);
  return found ? definitionOf(found.envelope, found.style) : null;
}

function definitionOf(envelope: WordEnvelope, style: StyleJSON): StyleDefinition {
  const { name, basedOn, next, quick } = infoOf(envelope, style, true);
  return {
    name,
    basedOn,
    next,
    quick,
    paragraph: paragraphOf(style.paragraph),
    run: runOf(style.run),
  };
}

/**
 * Why `change` cannot be made to style `id` (null: a new one, of type `change.type`), or null
 * when it can.
 */
export function styleProblem(
  state: EditorState,
  id: string | null,
  change: Partial<StyleDefinition> & { type?: StyleInfo["type"] | "linked" },
): StyleProblem | null {
  const context = wordContext(state);
  const found = context && id !== null ? styleFor(state, id) : null;
  if (!context || (id !== null && !found)) return "unknown";
  const envelope = found?.envelope ?? context.envelope;
  const style = found?.style;
  if (change.name !== undefined || !style) {
    const name = change.name?.trim() ?? "";
    const was = style?.name ?? style?.id;
    if (!name) return "name-missing";
    if (name !== was) {
      // Signs Word refuses, and what no XML file can hold (a lone half of a pair too).
      if (name.length > 253 || /[{}\\;,\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(name))
        return "name-invalid";
      if ((style && isWords(style)) || wordStyle(name)) return "built-in";
      if (styleNameTaken(envelope.styles, name, style?.id)) return "name-taken";
    }
  }
  const type = style?.type ?? (change.type === "character" ? "character" : "paragraph");
  if (change.basedOn) {
    const base = byId(envelope, change.basedOn);
    if (base?.type !== type || (style && defaultParagraphStyleOf({ envelope }) === style.id))
      return "wrong-base";
    if (style && chainOf(envelope, base).includes(style)) return "loop";
  }
  if (change.next && byId(envelope, change.next)?.type !== "paragraph") return "unknown";
  return null;
}

/** `style` with `definition`'s values in place of its own. */
function written(envelope: WordEnvelope, style: StyleJSON, definition: StyleDefinition): StyleJSON {
  const { name, basedOn, next, quick, paragraph, run } = definition;
  const before = definitionOf(envelope, style);
  const out: StyleJSON = { ...style };
  const set = <K extends keyof StyleJSON>(key: K, value: StyleJSON[K] | undefined) => {
    if (value === undefined) delete out[key];
    else out[key] = value;
  };
  if (name !== before.name) out.name = name.trim();
  if (basedOn !== before.basedOn) {
    const font =
      style.type === "character" ? defaultParagraphStyleOf({ envelope }, "character") : null;
    set("basedOn", basedOn ?? font ?? undefined);
  }
  if (next !== before.next) set("next", next && next !== style.id ? next : undefined);
  if (!deepEqual(paragraph, before.paragraph)) {
    const kept = paragraphOf(paragraph);
    set("paragraph", Object.keys(kept).length ? kept : undefined);
  }
  if (!deepEqual(run, before.run)) {
    const kept = runOf(run);
    set("run", kept.length ? kept : undefined);
  }
  const listed = styleListing({ ...out, quick: undefined } as unknown as StyleJSON).quick;
  set("quick", quick === listed ? undefined : quick);
  return out;
}

/**
 * `envelope` with each linked character style looking as its paragraph style does, for the
 * paragraph styles whose text formatting is not what it was in `before`.
 * @internal
 */
export function linked(envelope: WordEnvelope, before: WordEnvelope): WordEnvelope {
  const text = new Map<string, MarkJSON[]>();
  for (const style of envelope.styles) {
    const own = linkedText(envelope, style);
    if (!own) continue;
    const { run } = wholeOf(envelope, style);
    if (!deepEqual(run, wholeOf(before, byId(before, style.id)).run)) text.set(own.id, run);
  }
  if (!text.size) return envelope;
  const styles = envelope.styles.map((s) => {
    const run = text.get(s.id);
    if (!run) return s;
    const { run: _was, ...rest } = s;
    return run.length ? { ...rest, run } : rest;
  });
  return { ...envelope, styles };
}

const replaced = (envelope: WordEnvelope, style: StyleJSON): WordEnvelope => {
  const at = envelope.styles.findIndex((s) => s.id === style.id);
  return { ...envelope, styles: envelope.styles.map((s, i) => (i === at ? style : s)) };
};

/**
 * Changes style `id` as `change` says: every paragraph or text in it, and in the styles based on
 * it, shows the change where it has no formatting of its own. One of Word's own the document
 * lacks is added. `from` is the definition the change was made from (a dialog's, when it opened):
 * only what differs from it is written, so what someone else changed since stays. Refused when
 * `styleProblem` says why, or when it changes nothing.
 */
export function changeStyle(
  id: string,
  change: Partial<StyleDefinition>,
  { from }: { from?: StyleDefinition } = {},
): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    const found = context && styleFor(state, id, !!dispatch);
    if (!found) return false;
    const now = definitionOf(found.envelope, found.style);
    const wanted = from
      ? (merge3(from, { ...from, ...change }, now) as StyleDefinition)
      : { ...now, ...change };
    // Lists that lost their last entry are left out of a merge.
    const next = { ...wanted, paragraph: wanted.paragraph ?? {}, run: wanted.run ?? [] };
    const changed = Object.fromEntries(
      Object.entries(next).filter(([key, v]) => !deepEqual(v, now[key as keyof StyleDefinition])),
    );
    if (styleProblem(state, id, changed)) return false;
    const envelope = replaced(found.envelope, written(found.envelope, found.style, next));
    const listed = deepEqual(next.paragraph.numbering, now.paragraph.numbering);
    return attempt(state, dispatch, (tr) => {
      const text = renamedText(linked(envelope, found.envelope), found.style);
      withEnvelope(tr, listed || !dispatch ? text : withLevelLink(state, text, found.style.id));
    });
  };
}

/** The name Word gives the character style linked to the paragraph style named `name`. */
const textName = (name: string) => `${name} Char`;

/** `envelope` with the character style linked to renamed style `was` named after it, as Word's. */
function renamedText(envelope: WordEnvelope, was: StyleJSON): WordEnvelope {
  const style = byId(envelope, was.id);
  const text = linkedText(envelope, style);
  if (!style?.name || !text || style.name === was.name || text.name !== textName(was.name ?? ""))
    return envelope;
  const name = freeStyleName(envelope.styles, { ...text, name: textName(style.name) }) as string;
  return replaced(envelope, { ...text, name });
}

/**
 * An id for a new style named `name`: free, named by no text (a deleted style's), and not one of
 * Word's own styles', by which they are asked for.
 */
function newId(state: EditorState, envelope: WordEnvelope, name: string): string {
  const taken = new Set([...namedStyles(state), ...envelope.styles.map((s) => s.id)]);
  const stem = name.replace(/[^\p{L}\p{N}]/gu, "").slice(0, 100) || "Style";
  // Someone else may be making one of the same name now.
  let id = isShared(state) ? `${stem}-${resourceNumber(state, 0)}` : stem;
  for (let n = 1; taken.has(id) || builtinName(id); n++) id = `${stem}${n}`;
  return id;
}

/** What `createStyle` makes: a name, a type and any of a definition's parts. */
export type NewStyle = Partial<StyleDefinition> & {
  name: string;
  /** `linked`, as Word's New Style: a paragraph style that text alone can be given too. */
  type: "paragraph" | "character" | "linked";
};

/**
 * Makes a style. What is left out: based on the default paragraph style (a character style on
 * none), followed by itself, shown in the gallery, no formatting. With `apply` the selection is
 * put in it, without the direct formatting the style gives (what it was made from). Refused when
 * `styleProblem` says why.
 */
export function createStyle(style: NewStyle, { apply = false } = {}): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    if (!context || styleProblem(state, null, style)) return false;
    const { envelope } = context;
    const name = style.name.trim();
    const id = newId(state, envelope, name);
    const type = style.type === "character" ? "character" : "paragraph";
    const base =
      style.basedOn === undefined && type === "paragraph"
        ? defaultParagraphStyleOf(context)
        : (style.basedOn ?? null);
    const font = defaultParagraphStyleOf(context, "character");
    // A character style on none is on the default one, as Word writes it.
    const under = type === "character" && base === null && font ? { basedOn: font } : {};
    const blank: StyleJSON = { id, type, name, ...under };
    const made = written(envelope, blank, {
      name,
      basedOn: base,
      next: style.next ?? null,
      quick: style.quick ?? true,
      paragraph: type === "paragraph" ? (style.paragraph ?? {}) : {},
      run: style.run ?? [],
    });
    let next: WordEnvelope = { ...envelope, styles: [...envelope.styles, made] };
    if (style.type === "linked") {
      const text: StyleJSON = { id: "", type: "character", name: textName(name) };
      text.name = freeStyleName(next.styles, text) as string;
      text.id = newId(state, next, text.name);
      text.link = id;
      if (font) text.basedOn = font;
      next = { ...next, styles: [...envelope.styles, { ...made, link: text.id }, text] };
      const { run } = wholeOf(next, byId(next, id));
      if (run.length) next = replaced(next, { ...text, run });
    }
    if (dispatch && made.paragraph?.numbering) next = withLevelLink(state, next, id);
    return attempt(state, dispatch, (tr) => {
      withEnvelope(tr, next);
      if (apply) putIn(state, tr, byId(next, id) as StyleJSON);
    });
  };
}

/**
 * Deletes style `id`, as Word does: its paragraphs and text are in the default style, with the
 * formatting of their own they have; the styles based on it keep their look, and those followed
 * by it are followed by the default one; its linked character style goes too. Refused for Word's own.
 *
 * The text goes on naming it (one small step whatever the document's size, undone at once and
 * everywhere); Foli and Word show text whose style is not there in the default one, and no
 * style made later gets its id.
 */
export function deleteStyle(id: string): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    const found = context && styleFor(state, id);
    if (!found || found.added || isWords(found.style) || found.style.isDefault) return false;
    const { envelope, style } = found;
    const gone = new Set([style.id, linkedText(envelope, style)?.id]);
    const normal = defaultParagraphStyleOf(context) ?? undefined;
    const styles = envelope.styles.flatMap((s) => {
      if (gone.has(s.id)) return [];
      let next = s;
      if (s.basedOn !== undefined && gone.has(s.basedOn)) {
        // What it took from the deleted one is its own now.
        const from = byId(envelope, s.basedOn) as StyleJSON;
        const { basedOn: _gone, paragraph: _p, run: _r, ...rest } = s;
        const paragraph = layerParagraph(paragraphOf(from.paragraph), paragraphOf(s.paragraph));
        const run = layerRun(runOf(from.run), runOf(s.run));
        next = {
          ...rest,
          ...(from.basedOn === undefined ? {} : { basedOn: from.basedOn }),
          ...(Object.keys(paragraph).length ? { paragraph } : {}),
          ...(run.length ? { run } : {}),
        };
      }
      if (next.next !== undefined && gone.has(next.next)) {
        const { next: _gone, ...rest } = next;
        next = normal ? { ...rest, next: normal } : rest;
      }
      if (next.link !== undefined && gone.has(next.link)) {
        const { link: _gone, ...rest } = next;
        next = rest;
      }
      return [next];
    });
    const { abstracts, instances } = envelope.numbering;
    const unnamed = <T extends { style?: string }>(level: T): T => {
      if (level.style === undefined || !gone.has(level.style)) return level;
      const { style: _gone, ...rest } = level;
      return rest as T;
    };
    const numbering = {
      abstracts: abstracts.map((a) => ({ ...a, levels: a.levels.map(unnamed) })),
      instances: instances.map((n) =>
        n.overrides
          ? {
              ...n,
              overrides: n.overrides.map((o) =>
                o.definition ? { ...o, definition: unnamed(o.definition) } : o,
              ),
            }
          : n,
      ),
    };
    return attempt(state, dispatch, (tr) => {
      withEnvelope(tr, { ...envelope, styles, numbering });
    });
  };
}

// ---------- the selection's formatting ----------

/** The value every one of `values` has, or undefined. */
const shared = <T>(values: readonly T[]): T | undefined =>
  values.length && values.every((v) => deepEqual(v, values[0])) ? values[0] : undefined;

/**
 * The marks on each piece of text in `ranges` (default: the selection), and its paragraph; where
 * there is none, as at a caret, those typed text gets.
 */
function textIn(
  state: EditorState,
  ranges?: Ranges,
): readonly { marks: readonly Mark[]; parent: Node }[] {
  const { selection } = state;
  const type = state.schema.marks.bold;
  const runs =
    (selection.empty && !ranges) || !type
      ? []
      : runsIn(state, type, ranges).filter((r) => r.node.isText);
  return runs.length
    ? runs.map((r) => ({ marks: r.node.marks, parent: r.parent }))
    : [
        {
          marks: state.storedMarks ?? marksAt(selection.$from),
          parent: selection.$from.parent,
        },
      ];
}

const words = new Intl.Segmenter(undefined, { granularity: "word" });
type Ranges = readonly { from: number; to: number }[] | undefined;
const textMarks = (state: EditorState, ranges?: Ranges) =>
  textIn(state, ranges).map(({ marks }) => marks);
const plainMarks = (marks: readonly Mark[]) => marks.map((m) => m.toJSON() as MarkJSON);

/** The character style all the selected text (or the text typed next) is in; null: none, or several. */
export function characterStyleAt(state: EditorState): string | null {
  const id = (marks: readonly Mark[]) =>
    (marks.find((m) => m.type.name === "characterStyle")?.attrs.id as string | undefined) ?? null;
  return shared(textMarks(state).map(id)) ?? null;
}

/** Formatting that is not a style's: what all of the selection has of it (text: of `ranges`). */
function directAt(state: EditorState, ranges?: Ranges): { paragraph: Paragraph; run: MarkJSON[] } {
  const [first, ...others] = paragraphsIn(state).map(({ node }) => node.attrs);
  const own = (first ?? {}) as Json;
  const paragraph = paragraphOf(
    Object.fromEntries(
      PARAGRAPH_KEYS.filter(
        (key) => isSet(own[key]) && others.every((attrs) => deepEqual(attrs[key], own[key])),
      ).map((key) => [key, own[key]]),
    ),
  );
  const [text = [], ...texts] = textMarks(state, ranges);
  const run = RUN_MARKS.flatMap((name) => {
    const mark = text.find((m) => m.type.name === name);
    return mark && texts.every((marks) => mark.isInSet(marks)) ? runOf(plainMarks([mark])) : [];
  });
  return { paragraph, run };
}

/** What is applied where the selection is, and by what (Word's Style Inspector). */
export interface AppliedFormatting {
  /**
   * The paragraphs' style (null: several), the formatting of their own they all have, and the
   * names of the properties only some of them have, or have otherwise.
   */
  paragraph: { style: string | null; direct: ParagraphPropertiesJSON; several: string[] };
  /**
   * The text's character style (null: none, or several), the formatting of its own it all has,
   * and the names of the marks only some of it has, or has otherwise (`characterStyle` too).
   */
  text: { style: string | null; direct: MarkJSON[]; several: string[] };
}

/**
 * The word a caret is in or at an edge of, its digits, accents and apostrophes with it: what its
 * formatting is asked of, and cleared from.
 */
function wordRange(state: EditorState): Ranges {
  const { empty, $from } = state.selection;
  if (!empty) return undefined;
  const { parent, parentOffset } = $from;
  const text = words.segment(parent.textBetween(0, parent.content.size, undefined, "\ufffc"));
  const word = [parentOffset, parentOffset - 1]
    .map((at) => text.containing(at))
    .find((segment) => segment?.isWordLike);
  if (!word) return undefined;
  const from = $from.start() + word.index;
  return [{ from, to: from + word.segment.length }];
}

/**
 * What the selection has from its styles and what is its own; null outside a document's text. At a
 * caret the text is the word it is in, and between words the text typed next.
 */
export function formattingAt(state: EditorState): AppliedFormatting | null {
  const paragraphs = paragraphsIn(state);
  if (!wordContext(state) || !paragraphs.length) return null;
  const ranges = wordRange(state);
  const { paragraph, run } = directAt(state, ranges);
  const texts = textMarks(state, ranges).map(plainMarks);
  const style = (marks: readonly MarkJSON[]) =>
    marks.find((m) => m.type === "characterStyle")?.attrs?.id as string | undefined;
  const styles = new Set(texts.map(style));
  return {
    paragraph: {
      style: paragraphStyleAt(state),
      direct: paragraph,
      several: PARAGRAPH_KEYS.filter(
        (key) => !(key in paragraph) && paragraphs.some(({ node }) => isSet(node.attrs[key])),
      ),
    },
    text: {
      style: styles.size === 1 ? ([...styles][0] ?? null) : null,
      direct: run,
      several: [
        ...(styles.size > 1 ? ["characterStyle"] : []),
        ...RUN_MARKS.filter(
          (type) =>
            !run.some((m) => m.type === type) &&
            texts.some((marks) => marks.some((m) => m.type === type)),
        ),
      ],
    },
  };
}

/**
 * A new style as the selection looks (Word's New Style): based on its paragraph's style, or for
 * a character style on its character style, with the formatting of its own that all of it has.
 */
export function styleFromSelection(
  state: EditorState,
  type: NewStyle["type"],
): Pick<StyleDefinition, "basedOn" | "paragraph" | "run"> | null {
  const context = wordContext(state);
  const first = paragraphsIn(state)[0]?.node;
  if (!context || !first) return null;
  const { paragraph, run } = directAt(state);
  if (type === "character") {
    const at = characterStyleAt(state);
    const known = byId(context.envelope, at)?.type === "character";
    return { basedOn: known ? at : null, paragraph: {}, run };
  }
  return { basedOn: context.resolver.paragraph(first.attrs).paragraph.style, paragraph, run };
}

/** What paragraph properties are when nothing says so. */
const PLAIN_PARAGRAPH: Paragraph = {
  justification: "left",
  indent: { left: 0, right: 0, firstLine: 0 },
  spacing: {
    before: 0,
    after: 0,
    line: 240,
    lineRule: "auto",
    beforeAutospacing: false,
    afterAutospacing: false,
  },
  keepNext: false,
  keepLines: false,
  widowControl: true,
  pageBreakBefore: false,
  contextualSpacing: false,
  suppressLineNumbers: false,
  suppressAutoHyphens: false,
  outlineLevel: 9,
  numbering: { id: 0 },
  shading: { pattern: "clear", color: "auto", fill: "auto" },
};
/** What text formatting is when nothing says so; toggles are off, a language is none. */
const PLAIN_RUN: readonly MarkJSON[] = Object.entries({
  ...Object.fromEntries(
    ["strike", "doubleStrike", "caps", "smallCaps", "hidden", "noProof"].map((type) => [
      type,
      { value: false },
    ]),
  ),
  bold: { value: false, complexScript: false },
  italic: { value: false, complexScript: false },
  underline: { style: "none" },
  font: Object.fromEntries(
    ["ascii", "hAnsi", "eastAsia", "cs"].map((script) => [script, "Times New Roman"]),
  ),
  fontSize: { value: 20, complexScript: 20 },
  color: { value: "auto" },
  highlight: { value: "none" },
  shading: { pattern: "clear", color: "auto", fill: "auto" },
  verticalAlign: { value: "baseline" },
  characterSpacing: { value: 0 },
  position: { value: 0 },
}).map(([type, attrs]) => ({ type, attrs }));

type Look = { paragraph: Paragraph; run: MarkJSON[] };

/** What shows in a document where no style says anything: its defaults, over Word's. */
function plainLook({ defaults: { paragraph = {}, run = [] } }: WordEnvelope): Look {
  return {
    paragraph: layerParagraph(PLAIN_PARAGRAPH, paragraphOf(paragraph)),
    run: layerRun(PLAIN_RUN, runOf(run)),
  };
}

/** `over` as it shows on `under`, in one form: a cleared tab and no border are none. */
function shownParagraph(under: Paragraph, over: Paragraph): Paragraph {
  const { indent, tabs, borders, ...shown } = layerParagraph(under, over);
  const { hanging, firstLine = 0, ...sides } = indent ?? {};
  const stops = tabs?.filter((tab) => tab.kind !== "clear");
  const lines = Object.entries((borders ?? {}) as Record<string, { style?: string } | null>).filter(
    ([, side]) => side && side.style !== "none" && side.style !== "nil",
  );
  return {
    ...shown,
    indent: { ...sides, ...(hanging ? { hanging } : { firstLine }) },
    ...(stops?.length ? { tabs: stops } : {}),
    ...(lines.length ? { borders: Object.fromEntries(lines) } : {}),
  };
}

const allEqual = (values: readonly unknown[]) => values.every((v) => deepEqual(v, values[0]));
const jsonOf = (value: unknown) => (value ?? {}) as Json;
const valuesAt = (keys: readonly string[]) => (value: Json) =>
  keys.map((key) => value[key] ?? null);

/** The keys of `values`, those that are one value together. */
function partsOf(values: readonly Json[]): string[][] {
  const parts = new Map<string, string[]>();
  for (const key of new Set(values.flatMap(Object.keys)))
    parts.set(partOf(key), [...(parts.get(partOf(key)) ?? []), key]);
  return [...parts.values()];
}

/**
 * What all of `said` say or, whether they say it or not, show (`shown`); `own` where they show
 * different things. With `parts`, each part of the value alone.
 */
function agreed(
  said: readonly unknown[],
  shown: readonly unknown[],
  own: unknown,
  parts: boolean,
): unknown {
  if (allEqual(said)) return said[0];
  if (allEqual(shown)) return shown[0];
  if (!parts) return own;
  const [all, looks, kept] = [said.map(jsonOf), shown.map(jsonOf), jsonOf(own)];
  const out: Json = {};
  for (const keys of partsOf([...all, ...looks, kept])) {
    const at = valuesAt(keys);
    const from = [all, looks].find((values) => allEqual(values.map(at)))?.[0] ?? kept;
    for (const key of keys) if (isSet(from[key])) out[key] = from[key];
  }
  return Object.keys(out).length ? out : undefined;
}

/** Each of `items` once, those that `keyOf` says are one. */
const distinct = <T>(items: readonly T[], keyOf: (item: T) => unknown): T[] => [
  ...new Map(items.map((item) => [JSON.stringify(keyOf(item)), item])).values(),
];

const markOf = (marks: readonly MarkJSON[], type: string) => marks.find((m) => m.type === type);
/** A mark's attributes, also those it leaves out; undefined for no mark. */
function attrsOf(marks: readonly MarkJSON[], type: string): Json | undefined {
  const mark = markOf(marks, type);
  const specs = Object.entries(schema.marks[type]?.spec.attrs ?? {});
  return (
    mark && { ...Object.fromEntries(specs.map(([k, spec]) => [k, spec.default])), ...mark.attrs }
  );
}
/** The mark that says `attrs` and no more. */
function markWith(type: string, attrs: Json): MarkJSON[] {
  const none = Object.keys(schema.marks[type]?.spec.attrs ?? {}).map((key) => [key, null]);
  return runOf([{ type, attrs: { ...Object.fromEntries(none), ...attrs } }]);
}

/** Of a list, not of a look: a style keeps its own unless a paragraph sets one (never a list's). */
const KEPT_KEYS = ["numbering", "outlineLevel"];

/**
 * How the selection looks, for a style that looks as `now`: what all its paragraphs, or all its
 * text, show of their styles and of their own; what they differ in stays as `now` has it. For a
 * character style (`text`) what its text does not say is not said: its paragraph gives it.
 * `same`: the text formatting that all of it shows.
 */
function lookAt(
  state: EditorState,
  envelope: WordEnvelope,
  now: Look,
  plain: Look,
  text: boolean,
): Look & { same: ReadonlySet<string> } {
  const styleOf = (node: Node) =>
    byId(envelope, node.attrs.style as string | null) ?? byId(envelope, indexOf(envelope).normal);
  const paragraph: Json = {};
  if (!text) {
    const { outlineLevel = now.paragraph.outlineLevel } = directAt(state).paragraph;
    // A long selection has few looks.
    const shown = distinct(paragraphsIn(state), ({ node }) => [
      node.attrs.style,
      PARAGRAPH_KEYS.map((key) => node.attrs[key]),
    ]).map(({ node }) => {
      const { paragraph } = wholeOf(envelope, styleOf(node));
      return shownParagraph(
        plain.paragraph,
        layerParagraph(paragraph, paragraphOf(node.attrs)),
      ) as Json;
    });
    for (const key of PARAGRAPH_KEYS) {
      const own = (now.paragraph as Json)[key];
      const values = shown.map((p) => p[key]);
      const value =
        key === "outlineLevel"
          ? outlineLevel
          : KEPT_KEYS.includes(key)
            ? own
            : agreed(values, values, own, PARTS.has(key));
      if (value !== undefined) paragraph[key] = value;
    }
  }
  const runs = distinct(textIn(state), ({ marks, parent }) => [parent.attrs.style, marks]).map(
    ({ marks, parent }) => {
      const id = marks.find((m) => m.type.name === "characterStyle")?.attrs.id as
        | string
        | undefined;
      const own = runOf(plainMarks(marks));
      const said = text ? layerRun(wholeOf(envelope, byId(envelope, id)).run, own) : own;
      const shown = layerRun(layerRun(plain.run, wholeOf(envelope, styleOf(parent)).run), said);
      return { said: text ? said : shown, shown };
    },
  );
  const same = new Set<string>();
  const run = RUN_MARKS.flatMap((type) => {
    const shown = runs.map((r) => attrsOf(r.shown, type));
    if (allEqual(shown)) same.add(type);
    const attrs = agreed(
      runs.map((r) => attrsOf(r.said, type)),
      shown,
      attrsOf(now.run, type),
      MARK_PARTS.has(type),
    );
    return attrs ? markWith(type, attrs as Json) : [];
  });
  return { paragraph, run, same };
}

/**
 * What a style that says `own`, and so looks as `now`, is to say on a base that looks as `base` to
 * look as `look`: what it says of what stays as it is, and what differs from its base.
 */
function toLookAs(look: Look, now: Look, own: Look, base: Look, plain: Look): Look {
  const inParts = (values: readonly unknown[], none: (key: string) => unknown): Json => {
    const [to, was, says, under] = values.map(jsonOf) as [Json, Json, Json, Json];
    const out: Json = {};
    for (const keys of partsOf([to, was, says, under])) {
      const at = valuesAt(keys);
      const kept = deepEqual(at(to), at(was));
      if (!kept && deepEqual(at(to), at(under))) continue;
      for (const key of keys) {
        const value = kept ? says[key] : (to[key] ?? (isSet(under[key]) ? none(key) : null));
        if (isSet(value)) out[key] = value;
      }
    }
    return out;
  };
  const paragraph: Json = {};
  for (const key of PARAGRAPH_KEYS) {
    const values = [look, now, own, base].map((l) => (l.paragraph as Json)[key]);
    const [to, was, says, under] = values;
    if (deepEqual(to, was)) {
      if (isSet(says)) paragraph[key] = says;
    } else if (deepEqual(to, under)) {
      // Its base gives it.
    } else if (key === "tabs") {
      const [mine, theirs] = [look.paragraph.tabs ?? [], base.paragraph.tabs ?? []];
      const cleared = theirs.filter((t) => !mine.some((m) => m.position === t.position));
      paragraph.tabs = [
        ...mine.filter((t) => !theirs.some((o) => deepEqual(o, t))),
        ...cleared.map((t) => ({ position: t.position, kind: "clear" })),
      ].sort((a, b) => a.position - b.position);
    } else if (PARTS.has(key)) {
      // A first line's indent and a hanging one are one value: saying one is not saying the other.
      const none = (part: string) =>
        key === "borders" ? { style: "none" } : partOf(part) === "firstLine" ? null : 0;
      paragraph[key] = inParts(values, none);
    } else paragraph[key] = to ?? (plain.paragraph as Json)[key];
  }
  const run = RUN_MARKS.flatMap((type) => {
    const says = markOf(own.run, type);
    const values = [look, now, own, base].map((l) => attrsOf(l.run, type));
    const [to, was, , under] = values;
    if (deepEqual(to, was)) return says ?? [];
    if (deepEqual(to, under)) return [];
    const none = attrsOf(plain.run, type) ?? {};
    const attrs = MARK_PARTS.has(type) ? inParts(values, (key) => none[key]) : (to ?? none);
    return Object.keys(attrs).length ? markWith(type, attrs) : [];
  });
  return { paragraph, run };
}

/**
 * Makes style `id` (the selection's paragraph style when left out) look as the selection does,
 * and puts the selection in it (Word's Update to Match Selection): what all of it shows goes to
 * the style and is no longer the selection's own.
 */
export function updateStyleToSelection(id?: string): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    const paragraphs = paragraphsIn(state);
    const at = id ?? paragraphStyleAt(state);
    const found = context && at !== null ? styleFor(state, at, !!dispatch) : null;
    if (!context || !found || !paragraphs.length) return false;
    const { envelope, style } = found;
    const text = style.type === "character";
    // Asked at each opening of a style's menu: paragraphs not in the style yet are answer enough.
    const target = defaultParagraphStyleOf(context) === style.id ? null : style.id;
    if (!dispatch && !text && paragraphs.some(({ node }) => (node.attrs.style ?? null) !== target))
      return true;
    const plain = plainLook(envelope);
    const shown = (of: StyleJSON | undefined): Look => {
      const { paragraph, run } = wholeOf(envelope, of);
      return text
        ? { paragraph: {}, run }
        : { paragraph: shownParagraph(plain.paragraph, paragraph), run: layerRun(plain.run, run) };
    };
    const now = shown(style);
    const { same, ...look } = lookAt(state, envelope, now, plain, text);
    const own = { paragraph: paragraphOf(style.paragraph), run: runOf(style.run) };
    const next = toLookAs(look, now, own, shown(byId(envelope, style.basedOn)), plain);
    const changed = replaced(
      envelope,
      written(envelope, style, { ...definitionOf(envelope, style), ...next }),
    );
    const made = byId(changed, style.id) as StyleJSON;
    if (!dispatch && !deepEqual(made, style)) return true;
    const run = layerRun(look.run, []);
    return attempt(state, dispatch, (tr) => {
      withEnvelope(tr, linked(changed, envelope));
      putIn(state, tr, made, {
        write: !!dispatch,
        // A list's numbers stay the paragraphs' own.
        paragraph: (key, value) =>
          key !== "numbering" &&
          deepEqual(shownParagraph(look.paragraph, { [key]: value }), look.paragraph),
        run: (mark) => same.has(mark.type) && deepEqual(layerRun(look.run, [mark]), run),
      });
    });
  };
}

/** The stretches of text `putIn` takes formatting off. */
const MAX_SPANS = 1000;

/** Whether a style gives a paragraph property, or text formatting, that is also the text's own. */
interface Gives {
  /** False: asked only whether there is something to take off. */
  write: boolean;
  paragraph: (key: string, value: unknown) => boolean;
  run: (mark: MarkJSON) => boolean;
}

/** `f`, worked out once for each `keyOf`: a long selection has the same few again and again. */
function once<T, R>(f: (of: T) => R, keyOf: (of: T) => unknown): (of: T) => R {
  const known = new Map<string, R>();
  return (of) => {
    const key = JSON.stringify(keyOf(of));
    if (!known.has(key)) known.set(key, f(of));
    return known.get(key) as R;
  };
}

/**
 * Puts the selection in `style` and takes off the formatting of its own that the style now gives:
 * as `gives` says, or what is equal to the style's.
 */
function putIn(
  state: EditorState,
  tr: Transaction,
  style: StyleJSON,
  gives: Gives = {
    write: true,
    paragraph: (key, value) => deepEqual(value, (paragraphOf(style.paragraph) as Json)[key]),
    run: (mark) => runOf(style.run).some((m) => deepEqual(m, mark)),
  },
): void {
  const { selection } = state;
  const characterStyle = state.schema.marks.characterStyle;
  const inText = style.type === "character";
  // From `at` on: the document, or a paragraph (from the document's start each would cost all before).
  const ranges: { within: Node; at: number; from: number; to: number }[] = [];
  if (inText)
    for (const { from, to } of selection.ranges)
      ranges.push({ within: state.doc, at: 0, from, to });
  else {
    const context = wordContext(state);
    const id = context && defaultParagraphStyleOf(context) === style.id ? null : style.id;
    const own = once(
      (attrs: Attrs) =>
        PARAGRAPH_KEYS.filter((key) => isSet(attrs[key]) && gives.paragraph(key, attrs[key])),
      (attrs) => PARAGRAPH_KEYS.map((key) => attrs[key]),
    );
    const steps = paragraphsIn(state).flatMap(({ node, pos }) => {
      ranges.push({ within: node, at: pos + 1, from: 0, to: node.content.size });
      const given = own(node.attrs);
      if (!given.length && (node.attrs.style ?? null) === id) return [];
      const cleared = Object.fromEntries(given.map((key) => [key, null]));
      return [new NodeMarkupStep(pos, node.type, { ...node.attrs, ...cleared, style: id })];
    });
    if (steps.length) tr.step(new NodeMarkupBatchStep(steps));
  }
  const same = once(
    (mark: Mark) => runOf([mark.toJSON() as MarkJSON]).some(gives.run),
    (mark) => mark,
  );
  // Text in a character style of its own keeps its marks: the two styles' could cancel out.
  const cleared = (marks: readonly Mark[]) =>
    !inText && characterStyle?.isInSet(marks) ? [] : marks.filter(same);
  // One step for text that follows, never into the next paragraph: someone else may write between.
  const spans: { from: number; to: number; mark: Mark }[] = [];
  let open: typeof spans = [];
  let last = 0;
  for (const { within, at, from, to } of ranges)
    within.nodesBetween(from, to, (node: Node, pos) => {
      if (!node.isInline) return true;
      const [start, end] = [at + Math.max(from, pos), at + Math.min(to, pos + node.nodeSize)];
      // A caret in the text: none of it is selected.
      if (start >= end) return false;
      const follows = start === last;
      last = end;
      open = cleared(node.marks).map((mark) => {
        const before = follows && open.find((span) => span.mark.eq(mark));
        if (before) {
          before.to = end;
          return before;
        }
        const span = { from: start, to: end, mark };
        spans.push(span);
        return span;
      });
      return false;
    });
  // shortcut: a step for each stretch of text; past these its own stays, equal to the style's, until
  // one step can hold many (40,000 of them run out of memory).
  if (spans.length <= MAX_SPANS)
    for (const { from, to, mark } of gives.write ? spans : spans.slice(0, 1))
      tr.step(new RemoveMarkStep(from, to, mark));
  if (inText && characterStyle) {
    const mark = characterStyle.create({ id: style.id });
    for (const { from, to } of ranges) if (from < to) tr.addMark(from, to, mark);
    if (selection.empty)
      tr.setStoredMarks(
        mark.addToSet((state.storedMarks ?? marksAt(selection.$from)).filter((m) => !same(m))),
      );
  } else if (selection.empty && state.storedMarks)
    tr.setStoredMarks(state.storedMarks.filter((m) => !same(m)));
}

/** Runs `command` with `envelope` in place of the document's, both in one transaction. */
const withStyles =
  (envelope: WordEnvelope, command: Command): Command =>
  (state, dispatch) =>
    command(
      state,
      dispatch &&
        ((tr) => {
          const marks = tr.storedMarks;
          withEnvelope(tr, envelope);
          // A step clears them.
          if (marks) tr.setStoredMarks(marks);
          dispatch(tr);
        }),
    );

/**
 * Gives the selected text (or the text typed next) character style `id`, or a linked style's
 * text formatting; null takes the character style off.
 */
export function setCharacterStyle(id: string | null): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    if (!context) return false;
    const found = id === null ? null : styleFor(state, id, !!dispatch);
    const text =
      found && (linkedText(found.envelope, found.style) ?? (found.style as StyleJSON | undefined));
    if (id !== null && text?.type !== "character") return false;
    const { characterStyle } = state.schema.marks;
    // One to add: any text is then put in it.
    if (found?.added && !dispatch && characterStyle)
      return state.selection.empty
        ? state.selection.$from.parent.type.allowsMarkType(characterStyle)
        : runsIn(state, characterStyle).length > 0;
    const command = setRunMark("characterStyle", (_existing, _inherited, type) =>
      text ? type.create({ id: text.id }) : null,
    );
    return (found?.added ? withStyles(found.envelope, command) : command)(state, dispatch);
  };
}

/**
 * Applies style `id` as Word does: a paragraph style to the selected paragraphs, a character
 * style to the selected text, a linked one to the text when part of one paragraph is selected.
 */
export function applyStyle(id: string): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    const found = context && styleFor(state, id);
    if (!found) return false;
    const { selection } = state;
    const { $from, $to } = selection;
    const part =
      selection instanceof TextSelection &&
      !selection.empty &&
      $from.sameParent($to) &&
      ($from.parentOffset > 0 || $to.parentOffset < $to.parent.content.size);
    const inText =
      found.style.type === "character" ||
      (part && linkedText(found.envelope, found.style) !== undefined);
    return (inText ? setCharacterStyle(id) : setParagraphStyle(found.added ? id : found.style.id))(
      state,
      dispatch,
    );
  };
}

/** What `clearFormattingOf` takes off: a style, or the formatting beside it. */
export type FormattingLevel = "paragraphStyle" | "paragraph" | "characterStyle" | "text";

/**
 * Takes one of the four things off the selection and leaves the others (Word's Style Inspector):
 * the paragraphs' style (they are then in the default one), the paragraphs' own formatting, the
 * text's character style, the text's own formatting. At a caret the text is the word it is in,
 * and between words the text typed next. Applies when there is any.
 */
export function clearFormattingOf(level: FormattingLevel): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    if (!context) return false;
    if (level === "text" || level === "characterStyle") {
      const { selection } = state;
      const ranges = wordRange(state);
      const names = level === "text" ? RUN_MARKS : [level];
      if (selection.empty && !ranges) {
        const marks = state.storedMarks ?? marksAt(selection.$from);
        const rest = marks.filter((m) => !names.includes(m.type.name));
        if (rest.length === marks.length) return false;
        dispatch?.(state.tr.setStoredMarks(rest));
        return true;
      }
      return attempt(state, dispatch, (tr) => {
        const { from, to } = ranges?.[0] ?? selection;
        for (const type of names.flatMap((name) => state.schema.marks[name] ?? []))
          for (const { node, pos } of runsIn(state, type, ranges))
            if (type.isInSet(node.marks))
              tr.removeMark(Math.max(from, pos), Math.min(to, pos + node.nodeSize), type);
      });
    }
    const keys = level === "paragraph" ? PARAGRAPH_KEYS : ["style"];
    return attempt(state, dispatch, (tr) => {
      for (const { node, pos } of paragraphsIn(state))
        if (keys.some((key) => isSet(node.attrs[key])))
          tr.setNodeMarkup(pos, node.type, {
            ...node.attrs,
            ...Object.fromEntries(keys.map((key) => [key, null])),
          });
    });
  };
}

/**
 * The text formatting style `id` shows in a list of styles, one of Word's the document lacks
 * included; null when there is no such style.
 */
export function styleLook(state: EditorState, id: string): RunFormat | null {
  const context = wordContext(state);
  const found = context && styleFor(state, id);
  if (!found) return null;
  const resolver = found.added ? new Resolver(found.envelope) : context.resolver;
  return found.style.type === "character"
    ? resolver.run(resolver.paragraph({}).run, [
        { type: "characterStyle", attrs: { id: found.style.id } },
      ])
    : resolver.run(resolver.paragraph({ style: found.style.id }).run, []);
}
