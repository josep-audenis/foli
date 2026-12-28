/**
 * Lists as Word's (Phase 51): the libraries, a list's levels changed, a number restarted, and the
 * numbers selected to format them. A list is a numbering instance (what paragraphs name) of a
 * definition (its nine levels), which several lists may share: a list changed alone gets a
 * definition of its own (docs/decisions/ADR-0027).
 */
import { deepEqual } from "../model/attrs.js";
import type { Attrs, Mark, MarkJSON, Node } from "../model/index.js";
import type {
  AbstractNumberingJSON,
  NumberingInstanceJSON,
  NumberingLevelJSON,
  StyleJSON,
} from "../v3/document.js";
import { Resolver, type RunFormat } from "../v3/resolve.js";
import { attempt } from "./attempt.js";
import { listNumber } from "./ids.js";
import { TextSelection } from "./selection.js";
import {
  type Command,
  EditorState,
  isRemote,
  Plugin,
  PluginKey,
  type Transaction,
} from "./state.js";
import {
  EnvelopeStep,
  merge3,
  namesOf,
  otherTrees,
  type WordContext,
  type WordEnvelope,
  withEnvelope,
  wordContext,
  wordPlugin,
} from "./word.js";
import {
  builtinName,
  defaultParagraphStyleOf,
  ensureStyle,
  levels,
  paragraphsIn,
  plain,
  startsApart,
  updateParagraphs,
  withoutNumbering,
} from "./wordformat.js";

// ---------- the libraries ----------

/** How one level's number or bullet looks, whatever level it is given to. */
export interface ListLook {
  /** `w:numFmt`: `bullet`, `decimal`, `lowerLetter`, `upperRoman`… */
  format: string;
  /** What is around the number, `%1` in its place (`(%1)`), or a bullet's character. */
  text: string;
  /** The number's own formatting; a bullet's font. */
  run?: MarkJSON[];
  justification?: NonNullable<NumberingLevelJSON["justification"]>;
}

const inFont = (font: string): MarkJSON[] => [
  { type: "font", attrs: { ascii: font, hAnsi: font, hint: "default" } },
];
const bullet = (text: string, font: string): ListLook => ({
  format: "bullet",
  text,
  run: inFont(font),
});
const number = (format: string, text: string): ListLook => ({ format, text });

/** The bullets a Bullets menu offers. */
export const BULLET_LIBRARY: readonly ListLook[] = [
  bullet("\uf0b7", "Symbol"),
  bullet("o", "Courier New"),
  bullet("\uf0a7", "Wingdings"),
  bullet("\uf075", "Wingdings"),
  bullet("\uf076", "Wingdings"),
  bullet("\uf0d8", "Wingdings"),
  bullet("\uf0fc", "Wingdings"),
];

/** The numbers a Numbering menu offers. */
export const NUMBER_LIBRARY: readonly ListLook[] = [
  number("decimal", "%1."),
  number("decimal", "%1)"),
  number("upperRoman", "%1."),
  number("upperLetter", "%1."),
  number("lowerLetter", "%1)"),
  number("lowerLetter", "%1."),
  number("lowerRoman", "%1."),
];

/** Nine levels, each a third of an inch further in; its number hangs `hanging` twips. */
function outline(
  texts: readonly (readonly [format: string, text: string])[],
  { headings = 0, step = 360 } = {},
): NumberingLevelJSON[] {
  return Array.from({ length: 9 }, (_, level) => {
    const [format, text] = texts[level] ?? (texts.at(-1) as readonly [string, string]);
    // A number of many parts takes more room.
    const hanging = text.split("%").length > 2 ? 432 + 144 * (text.split("%").length - 2) : 432;
    const left = headings && text.split("%").length > 2 ? hanging : step * level + hanging;
    return {
      level,
      start: 1,
      format,
      text,
      justification: "left" as const,
      ...(level < headings ? { style: `Heading${level + 1}` } : {}),
      paragraph: { indent: { left, hanging } },
    };
  });
}

const parts = (level: number) => Array.from({ length: level + 1 }, (_, i) => `%${i + 1}`).join(".");
const DECIMALS = Array.from({ length: 9 }, (_, i) => ["decimal", parts(i)] as const);
const own = (format: string, text: string) => (level: number) =>
  [format, text.replace("%1", `%${level + 1}`)] as const;
const each = (...looks: ((level: number) => readonly [string, string])[]) =>
  Array.from({ length: 9 }, (_, i) => (looks[i % looks.length] as (typeof looks)[number])(i));

/**
 * The lists of several levels a Multilevel List menu offers. A level's `style` is the one it
 * numbers: a heading of Word's, added to the document that lacks it.
 */
export const MULTILEVEL_LIBRARY: readonly (readonly NumberingLevelJSON[])[] = [
  outline(each(own("decimal", "%1)"), own("lowerLetter", "%1)"), own("lowerRoman", "%1)"))),
  outline(DECIMALS),
  outline(DECIMALS, { headings: 9 }),
  // A contract's clauses.
  outline(
    [
      ["decimal", "%1."],
      ["decimal", "%1.%2"],
      ["lowerLetter", "(%3)"],
      ["lowerRoman", "(%4)"],
      ["upperLetter", "(%5)"],
      ["decimal", "(%6)"],
      ["lowerLetter", "%7."],
      ["lowerRoman", "%8."],
      ["decimal", "%9."],
    ],
    { headings: 4 },
  ),
  outline(
    each(
      own("upperRoman", "%1."),
      own("upperLetter", "%1."),
      own("decimal", "%1."),
      own("lowerLetter", "%1)"),
    ),
    { headings: 9 },
  ),
];

/** `look` as level `level` of a list has it. */
const lookText = (look: ListLook, level: number) =>
  look.format === "bullet" ? look.text : look.text.replaceAll("%1", `%${level + 1}`);

/** The look of `level`, for any level; null when its number shows the levels above it too. */
export function lookOf({
  level,
  format = "decimal",
  text = "",
  run,
}: NumberingLevelJSON): ListLook | null {
  if (format !== "bullet") {
    const placed = [...text.matchAll(/%([1-9])/g)].map((m) => Number(m[1]));
    if (placed.length !== 1 || placed[0] !== level + 1) return null;
  }
  return {
    format,
    text: format === "bullet" ? text : text.replace(/%[1-9]/, "%1"),
    ...(run?.length ? { run } : {}),
  };
}

const font = (run: readonly MarkJSON[] | undefined) =>
  run?.find((m) => m.type === "font")?.attrs?.ascii ?? null;

const lookKey = ({ format, text, run }: ListLook) =>
  JSON.stringify([format, text, format === "bullet" ? font(run) : null]);
/** Whether two looks show the same number, whatever its color or size. */
export const sameLook = (a: ListLook | null, b: ListLook | null): boolean =>
  !!a && !!b && lookKey(a) === lookKey(b);

/** What XML 1.0 cannot hold (a control character, half of a character): a save would fail. @internal */
export const UNWRITABLE =
  // biome-ignore lint/suspicious/noControlCharactersInRegex: control characters are what is refused
  /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
/** Whether a file can hold what `level` says of its number. */
const writable = ({ format, text, run = [] }: NumberingLevelJSON) =>
  ![format, text, ...run.flatMap((m) => Object.values(m.attrs ?? {}))].some(
    (value) => typeof value === "string" && UNWRITABLE.test(value),
  );

/** A level's own keys, each said: what is left out is Word's default. */
const said = ({ ext: _ext, start = 0, restart, ...level }: NumberingLevelJSON) =>
  Object.fromEntries(
    Object.entries({
      ...level,
      start,
      format: level.format ?? "decimal",
      text: level.text ?? "",
      justification: level.justification ?? "left",
      suffix: level.suffix ?? "tab",
      legal: level.legal ?? false,
      restart: restart === level.level ? null : (restart ?? null),
      style: level.style ?? null,
      run: level.run ?? [],
      paragraph: level.paragraph ?? {},
    }),
  );
/** Whether two lists of levels number alike, whatever file each was read from. */
export const sameLevels = (
  a: readonly NumberingLevelJSON[],
  b: readonly NumberingLevelJSON[],
): boolean => a.length === b.length && deepEqual(a.map(said), b.map(said));
/** The same for two lists that `sameLevels` calls the same, whatever the order of their keys. */
const levelsKey = (levels: readonly NumberingLevelJSON[]) =>
  JSON.stringify(levels.map(said), (_, value) =>
    value && typeof value === "object" && !Array.isArray(value)
      ? Object.fromEntries(Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1)))
      : value,
  );

// ---------- reading ----------

interface Numbered {
  node: Node;
  pos: number;
  id: number;
  level: number;
  /** Whether it goes on from the paragraph before it, in the same list. */
  joined: boolean;
}

const walks = new WeakMap<Node, { context: WordContext; found: Numbered[] }>();

/** The numbered paragraphs of `state`'s tree, in order: a walk over it, once for each state. */
function numbered(state: EditorState, context: WordContext): Numbered[] {
  const known = walks.get(state.doc);
  if (known?.context === context) return known.found;
  const found: Numbered[] = [];
  let last: number | null = null;
  state.doc.descendants((node, pos) => {
    if (node.type.name !== "paragraph") return true;
    const at = context.resolver.numbering(node.attrs);
    if (at) found.push({ node, pos, ...at, joined: last === at.id });
    last = at?.id ?? null;
    return false;
  });
  walks.set(state.doc, { context, found });
  return found;
}

/** The list the selection is in: its number and the level of its first paragraph. */
export interface ListAt {
  /** The list (`numbering.id` of its paragraphs). */
  id: number;
  /** The level, 0 the first. */
  level: number;
  /** The list's levels as they apply. */
  levels: NumberingLevelJSON[];
}

/** The list the selection's first paragraph is in, or null. */
export function listAt(state: EditorState): ListAt | null {
  const context = wordContext(state);
  const first = paragraphsIn(state)[0];
  const at = context && first && context.resolver.numbering(first.node.attrs);
  const list = at && context.resolver.list(at.id);
  return list ? { ...at, levels: list.levels } : null;
}

const levelIn = (list: { levels: readonly NumberingLevelJSON[] }, level: number) =>
  list.levels.find((l) => l.level === level);
/**
 * What the selected paragraphs are in: each list and level once, and null when one is in none.
 * @internal
 */
export function selectedLists(state: EditorState): ({ id: number; level: number } | null)[] {
  const resolver = wordContext(state)?.resolver;
  const found = paragraphsIn(state).map(({ node }) => resolver?.numbering(node.attrs) ?? null);
  return [...new Map(found.map((at) => [at && `${at.id}/${at.level}`, at])).values()];
}

/** The deepest level of a list down to `level`: some files define fewer than nine. */
const nearest = (levels: readonly NumberingLevelJSON[], level: number): number =>
  levels.reduce((best, l) => (l.level <= level && l.level > best ? l.level : best), 0);
const isBullet = (level: NumberingLevelJSON | undefined) => level?.format === "bullet";
/** Whether `level` counts: neither a bullet nor nothing. */
const counts = (level: NumberingLevelJSON | undefined) =>
  !!level && !isBullet(level) && level.format !== "none";

/** The looks and the lists of several levels in use, each once, in the order they come. */
export interface DocumentLists {
  bullets: ListLook[];
  numbers: ListLook[];
  multilevel: NumberingLevelJSON[][];
}

/** The lists used in the document's text (Word's "document bullets"…): a walk over it. */
export function documentLists(state: EditorState): DocumentLists {
  const out: DocumentLists = { bullets: [], numbers: [], multilevel: [] };
  const context = wordContext(state);
  if (!context) return out;
  const seen = new Set<string>();
  const lists = new Set<number>();
  const keys = new Set<string>();
  /** Whether it is the first of its kind here. */
  const isNew = (key: string) => !keys.has(key) && !!keys.add(key);
  for (const { id, level } of numbered(state, context)) {
    if (seen.has(`${id}/${level}`)) continue;
    seen.add(`${id}/${level}`);
    const all = context.resolver.list(id)?.levels ?? [];
    const look = lookOf(levelIn({ levels: all }, level) as NumberingLevelJSON);
    const looks = look?.format === "bullet" ? out.bullets : out.numbers;
    if (look && look.format !== "none" && isNew(lookKey(look))) looks.push(look);
    if (lists.has(id)) continue;
    lists.add(id);
    // One whose numbers show the levels above, or number styles: the rest are plain lists.
    const several = all.some((l) => l.style || (!isBullet(l) && l.text && !lookOf(l)));
    if (several && isNew(levelsKey(all))) out.multilevel.push(all);
  }
  return out;
}

/** The number the selection's first paragraph shows, and whether it starts its list. */
export function listValueAt(
  state: EditorState,
): { value: number; format: string; first: boolean } | null {
  const context = wordContext(state);
  const at = context && place(state, context);
  if (!context || !at) return null;
  const { all, index } = at;
  const here = all[index] as Numbered;
  const { abstract } = context.resolver.list(here.id) as { abstract: AbstractNumberingJSON };
  const same = all
    .slice(0, index + 1)
    .filter((p) => context.resolver.list(p.id)?.abstract === abstract);
  const marker = context.resolver.markers(same.map((p) => p.node.attrs)).at(-1);
  const first = !all.slice(0, index).some((p) => p.id === here.id);
  return marker ? { value: marker.value, format: marker.format, first } : null;
}

/** The selection's first paragraph among the numbered ones; null for one that does not count. */
function place(state: EditorState, context: WordContext) {
  const pos = paragraphsIn(state)[0]?.pos;
  const at = listAt(state);
  if (!at || !counts(levelIn(at, at.level))) return null;
  const all = numbered(state, context);
  const index = all.findIndex((p) => p.pos === pos);
  return index < 0 ? null : { all, index };
}

// ---------- a list's definition ----------

/** `level` without what only repeats Word's default (Word shows no number for `restart` so said). */
function tidy(level: NumberingLevelJSON): NumberingLevelJSON {
  const { restart } = level;
  const kept = Object.entries(level).filter(
    ([key, value]) =>
      value !== undefined &&
      !(key === "restart" && restart === level.level) &&
      !(key === "run" && !level.run?.length),
  );
  return Object.fromEntries(kept) as unknown as NumberingLevelJSON;
}

/** The lists some style of the document numbers its paragraphs in. */
const styled = ({ styles }: WordEnvelope): Set<number | undefined> =>
  new Set(styles.map((s) => s.paragraph?.numbering?.id));

/** The instances whose numbers go on one from another, with `id`: up to one that starts again. */
function countedWith(envelope: WordEnvelope, users: readonly Numbered[], id: number): Set<number> {
  const listed = new Set<number>();
  let current = new Set<number>();
  let found = new Set([id]);
  for (const user of users) {
    if (listed.has(user.id)) continue;
    listed.add(user.id);
    const instance = envelope.numbering.instances.find((n) => n.id === user.id);
    if (instance?.overrides?.some((o) => o.level === 0 && o.start !== undefined))
      current = new Set();
    current.add(user.id);
    if (user.id === id) found = current;
  }
  return found;
}

/** The paragraphs around the one at `pos` that follow one another in its list. */
function stretch(all: readonly Numbered[], pos: number): Numbered[] {
  const at = all.findIndex((p) => p.pos === pos);
  let from = at;
  while (from > 0 && all[from]?.joined) from--;
  let to = at + 1;
  while (all[to]?.joined) to++;
  return at < 0 ? [] : all.slice(from, to);
}

/** Gives list `id` the levels `next` in place: in its own overrides, or in its definition. */
function inPlace(
  envelope: WordEnvelope,
  id: number,
  abstract: AbstractNumberingJSON,
  now: readonly NumberingLevelJSON[],
  next: readonly NumberingLevelJSON[],
): WordEnvelope {
  const { abstracts, instances } = envelope.numbering;
  const changed = next.filter((l) => !deepEqual(l, levelIn({ levels: now }, l.level)));
  const defined = new Set(
    instances
      .find((n) => n.id === id)
      ?.overrides?.flatMap((o) => (o.definition ? [o.level] : [])) ?? [],
  );
  const shared = changed.filter((l) => !defined.has(l.level));
  const kept = abstract.levels.filter((l) => !shared.some((s) => s.level === l.level));
  return {
    ...envelope,
    numbering: {
      abstracts: abstracts.map((a) =>
        a.id === abstract.id && shared.length
          ? { ...a, levels: [...kept, ...shared].sort((x, y) => x.level - y.level) }
          : a,
      ),
      instances: instances.map((n) => (n.id === id ? overridden(n, now, changed) : n)),
    },
  };
}

/** `instance` with its overrides as `changed` levels say: their definition, and their start. */
function overridden(
  instance: NumberingInstanceJSON,
  now: readonly NumberingLevelJSON[],
  changed: readonly NumberingLevelJSON[],
): NumberingInstanceJSON {
  if (!instance.overrides) return instance;
  const overrides = instance.overrides.map((o) => {
    const to = levelIn({ levels: changed }, o.level);
    if (!to) return o;
    const start = to.start !== levelIn({ levels: now }, o.level)?.start;
    return {
      ...o,
      ...(o.definition ? { definition: to } : {}),
      ...(o.start !== undefined && start ? { start: to.start ?? 0 } : {}),
    };
  });
  return { ...instance, overrides };
}

const max = (ids: readonly number[], none: number) => Math.max(none, ...ids);

/** `envelope` with a definition of `levels` more, and its number. */
function defined(
  state: EditorState,
  envelope: WordEnvelope,
  levels: readonly NumberingLevelJSON[],
): { envelope: WordEnvelope; abstract: number } {
  const { abstracts, instances } = envelope.numbering;
  const id = listNumber(
    state,
    max(
      abstracts.map((a) => a.id),
      -1,
    ),
  );
  const several = levels.some((l) => l.style || (!isBullet(l) && l.text && !lookOf(l)));
  const abstract: AbstractNumberingJSON = {
    id,
    multiLevelType: several ? "multilevel" : "hybridMultilevel",
    levels: [...levels],
  };
  return {
    abstract: id,
    envelope: { ...envelope, numbering: { abstracts: [...abstracts, abstract], instances } },
  };
}

/** `envelope` with an instance of definition `abstract` more, and its number. */
function instanced(
  state: EditorState,
  envelope: WordEnvelope,
  abstract: number,
  overrides: NonNullable<NumberingInstanceJSON["overrides"]>,
): { envelope: WordEnvelope; id: number } {
  const { abstracts, instances } = envelope.numbering;
  const id = listNumber(
    state,
    max(
      instances.map((n) => n.id),
      0,
    ),
  );
  const instance = { id, abstract, ...(overrides.length ? { overrides } : {}) };
  return {
    id,
    envelope: { ...envelope, numbering: { abstracts, instances: [...instances, instance] } },
  };
}

/** A paragraph's own numbering as `numbering` says, or none. */
function withNumbering(style: StyleJSON, numbering: { id: number; level: number } | null) {
  const { paragraph: { numbering: _was, ...rest } = {}, ...other } = style;
  const paragraph = numbering ? { ...rest, numbering } : rest;
  return Object.keys(paragraph).length ? { ...other, paragraph } : other;
}

/**
 * `envelope` with the links between list `id` and the styles it numbers right both ways: each
 * style its `levels` name is numbered there and by no other level, and one that they named
 * (`were`) and no longer do is numbered no more. Any other style in the list stays as it is.
 */
function linkedStyles(
  envelope: WordEnvelope,
  id: number,
  levels: readonly NumberingLevelJSON[],
  were: readonly NumberingLevelJSON[] = [],
): WordEnvelope {
  const { abstracts, instances } = envelope.numbering;
  // A list may go through a list style: the levels are in the definition that one uses.
  const resolver = new Resolver(envelope);
  const definitionOf = (list: number) => resolver.list(list)?.abstract.id;
  const definition = definitionOf(id);
  const own = instances.find((n) => n.id === id);
  const list =
    own?.abstract === definition ? own : instances.find((n) => n.abstract === definition);
  const named = new Map(levels.flatMap((l) => (l.style ? [[l.style, l.level] as const] : [])));
  const released = new Set(were.flatMap((l) => (l.style && !named.has(l.style) ? l.style : [])));
  const styles = envelope.styles.map((style) => {
    const now = style.paragraph?.numbering;
    const level = named.get(style.id);
    if (level !== undefined && list)
      return now?.id === list.id && now.level === level
        ? style
        : withNumbering(style, { id: list.id, level });
    return released.has(style.id) && now?.id && definitionOf(now.id) === definition
      ? withNumbering(style, null)
      : style;
  });
  const unnamed = <T extends NumberingLevelJSON>(l: T): T => {
    if (!l.style || !named.has(l.style)) return l;
    const { style: _gone, ...rest } = l;
    return rest as T;
  };
  return {
    ...envelope,
    styles,
    numbering: {
      abstracts: abstracts.map((a) =>
        a.id === definition || !a.levels.some((l) => l.style && named.has(l.style))
          ? a
          : { ...a, levels: a.levels.map(unnamed) },
      ),
      instances,
    },
  };
}

/** `levels` with the styles they name in the document: one of Word's it lacks is added. */
function withStyles(
  state: EditorState,
  envelope: WordEnvelope,
  levels: readonly NumberingLevelJSON[],
  write: boolean,
): { envelope: WordEnvelope; levels: NumberingLevelJSON[] } {
  let next = envelope;
  const taken = new Set<string>();
  const out = levels.map((level) => {
    const { style, ...rest } = level;
    if (!style) return level;
    const there = next.styles.some((s) => s.id === style && s.type === "paragraph");
    const name = there ? null : builtinName(style);
    const found = name ? ensureStyle(state, name, "paragraph", next, write) : null;
    if (found) next = found.envelope;
    const id = there ? style : found?.id;
    // A style is one level's.
    if (!id || taken.has(id)) return rest;
    taken.add(id);
    return { ...level, style: id };
  });
  return { envelope: next, levels: out };
}

const namesStyles = (levels: readonly NumberingLevelJSON[]) => levels.some((l) => l.style);

/** Options of `changeList`. */
export interface ChangeListOptions {
  /** The list (`ListAt.id`); the selection's when left out. */
  list?: number;
  /**
   * The levels the change was made from (a dialog's, when it opened): only what differs from
   * them is written, so what someone else changed since stays.
   */
  from?: readonly NumberingLevelJSON[];
}

/**
 * Gives levels of a list what `change` says (whole levels; those left out stay): all its
 * paragraphs show it, and those of another list with the same definition do not. A level's
 * `style` links it to a paragraph style, which then numbers its paragraphs; a style is one
 * level's. One that no level names any more numbers nothing, in the whole document, as in Word.
 * The definition is not a change Word tracks. Refused when it changes nothing, and for text that
 * no file can hold (a control character).
 */
export function changeList(
  change: readonly NumberingLevelJSON[],
  options: ChangeListOptions = {},
): Command {
  return changeLevels(change, options);
}

/** `changeList`; `apart`: as another list, whose styles are those it names: the old one keeps its. */
function changeLevels(
  change: readonly NumberingLevelJSON[],
  { list, from }: ChangeListOptions,
  apart = false,
): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    const here = listAt(state);
    const id = list ?? here?.id;
    const found = context && id !== undefined ? context.resolver.list(id) : null;
    if (!context || !found || id === undefined) return false;
    const now = found.levels;
    const wanted = change.map((to) => {
      const was = from && levelIn({ levels: from }, to.level);
      const current = levelIn({ levels: now }, to.level);
      return tidy((was && current ? merge3(was, to, current) : to) as NumberingLevelJSON);
    });
    const added = withStyles(state, context.envelope, wanted, !!dispatch);
    const names = new Set(added.levels.map((l) => l.style));
    // A style is one level's: the last one it was given to.
    const others = now.map((l): NumberingLevelJSON => {
      if (added.levels.some((to) => to.level === l.level) || !l.style || !names.has(l.style))
        return l;
      const { style: _gone, ...rest } = l;
      return rest;
    });
    const next = [
      ...others.filter((l) => !added.levels.some((to) => to.level === l.level)),
      ...added.levels,
    ].sort((a, b) => a.level - b.level);
    if (deepEqual(next, now) || !wanted.every(writable)) return false;
    if (!dispatch) return true;

    // Bullets share one list across a document: those that follow one another are changed.
    const pos = here?.id === id ? paragraphsIn(state)[0]?.pos : undefined;
    const bullets = isBullet(levelIn({ levels: now }, here?.level ?? 0));
    const made = apart
      ? parted(state, context, added.envelope, id, next)
      : relevelled(state, context, added.envelope, id, next, bullets ? pos : undefined);
    const styleOf = (l: readonly NumberingLevelJSON[], level: number) =>
      levelIn({ levels: l }, level)?.style;
    const relinked = next.some((l) => l.style !== styleOf(now, l.level));
    const envelope = relinked ? linkedStyles(made.envelope, made.id, next, now) : made.envelope;
    const paragraphs = made.apart ?? (relinked ? made.users : []);
    const places = new Map(paragraphs.map((p) => [p.node, p]));
    const place = (node: Node): Attrs => {
      const item = places.get(node) as Numbered;
      const { id: was, level } = item;
      const to = was === id ? made.id : was;
      const style = styleOf(next, level);
      // What its style numbers goes with its style, whatever level that has now, as in Word.
      if (!made.apart && (!style || style === styleOf(now, level) || !hasOwn(item)))
        return node.attrs;
      return style
        ? { ...node.attrs, style, numbering: to === made.id ? null : { id: to, level } }
        : { ...node.attrs, numbering: { id: to, level } };
    };
    return attempt(state, dispatch, (tr) => {
      const add = (own: Transaction) => {
        for (const step of own.steps) tr.step(step);
      };
      if (!updateParagraphs(state, add, place, envelope, paragraphs)) withEnvelope(tr, envelope);
      const numbers = selectedNumbers(state);
      if (numbers) tr.setMeta(numbersKey, { ...numbers, id: made.id });
    });
  };
}

/** `envelope` with a list of `next` more, for the paragraphs of list `id`. */
function parted(
  state: EditorState,
  context: WordContext,
  envelope: WordEnvelope,
  id: number,
  next: readonly NumberingLevelJSON[],
): ReturnType<typeof relevelled> {
  const users = numbered(state, context).filter((p) => p.id === id);
  const made = defined(state, envelope, next);
  return { ...instanced(state, made.envelope, made.abstract, []), users, apart: users };
}

/**
 * `envelope` with the levels of list `id` as `next` says: in its definition where no other list
 * has it, else in one of its own. `users`: the paragraphs its numbers count through. With `pos`,
 * only the ones that follow one another there are changed when the list is elsewhere too: they
 * are to go (`apart`) to the new list `id`.
 */
function relevelled(
  state: EditorState,
  context: WordContext,
  envelope: WordEnvelope,
  id: number,
  next: readonly NumberingLevelJSON[],
  pos?: number,
): { envelope: WordEnvelope; id: number; users: Numbered[]; apart?: Numbered[] } {
  const { abstract, levels: now } = context.resolver.list(id) as ReturnType<Resolver["list"]> & {};
  const all = numbered(state, context);
  const uses = (list: number) => context.resolver.list(list)?.abstract === abstract;
  const sharing = all.filter((p) => uses(p.id));
  const group = countedWith(envelope, sharing, id);
  const users = sharing.filter((p) => group.has(p.id));
  const inOthers = new Set(
    otherTrees(state).flatMap((tree) =>
      [...namesOf(tree)].flatMap((name) =>
        name.startsWith("numbering/instances/") ? Number(name.split("/")[2]) : [],
      ),
    ),
  );
  const named = styled(context.envelope);
  const { instances } = envelope.numbering;
  // One that styles number, or a numbering style's, is one list wherever it is used.
  const whole = !plain(abstract) || instances.some((n) => uses(n.id) && named.has(n.id));
  const run = !whole && pos !== undefined ? stretch(all, pos) : [];
  const apart = run.length > 0 && (sharing.length > run.length || inOthers.has(id));
  const alone =
    !apart &&
    users.length === sharing.length &&
    !instances.some((n) => uses(n.id) && inOthers.has(n.id));
  if (whole || alone) return { envelope: inPlace(envelope, id, abstract, now, next), id, users };
  const made = defined(state, envelope, next);
  if (apart) return { ...instanced(state, made.envelope, made.abstract, []), users, apart: run };
  const moved = made.envelope.numbering.instances.map((n) => {
    if (!group.has(n.id)) return n;
    const { overrides = [], ...rest } = n.id === id ? overridden(n, now, next) : n;
    // The levels of its own are the new definition's now.
    const kept = overrides.flatMap(({ definition, ...o }) =>
      n.id !== id && definition ? { ...o, definition } : o.start === undefined ? [] : o,
    );
    return { ...rest, abstract: made.abstract, ...(kept.length ? { overrides: kept } : {}) };
  });
  const numbering = { ...made.envelope.numbering, instances: moved };
  return { envelope: { ...made.envelope, numbering }, id, users };
}

/**
 * `envelope` with the level that style `style` numbers its paragraphs in naming it, as Word
 * writes a numbered style (a new one made from a list item): unless the level is another
 * style's, or a bullet. A style that numbers nothing is no level's.
 * @internal
 */
export function withLevelLink(
  state: EditorState,
  envelope: WordEnvelope,
  style: string,
): WordEnvelope {
  const context = wordContext(state);
  const { id, level: at = 0 } =
    envelope.styles.find((s) => s.id === style)?.paragraph?.numbering ?? {};
  const levels = id ? context?.resolver.list(id)?.levels : undefined;
  const level = levels && levelIn({ levels }, at);
  if (context && id && levels && level && !level.style && counts(level)) {
    const next = levels.map((l) => (l === level ? { ...l, style } : l));
    return linkedStyles(relevelled(state, context, envelope, id, next).envelope, id, next);
  }
  if (level?.style === style) return envelope;
  const unnamed = (l: NumberingLevelJSON) => {
    const { style: named, ...rest } = l;
    return named === style ? rest : l;
  };
  const { abstracts, instances } = envelope.numbering;
  if (!abstracts.some((a) => a.levels.some((l) => l.style === style))) return envelope;
  return {
    ...envelope,
    numbering: {
      abstracts: abstracts.map((a) => ({ ...a, levels: a.levels.map(unnamed) })),
      instances,
    },
  };
}

/**
 * Puts the selected paragraphs in a list of `levels`: one right before that looks the same goes
 * on, else a new one starts. In a level linked to a style they get that style, which numbers them.
 */
function putInList(levels: readonly NumberingLevelJSON[]): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    const paragraphs = paragraphsIn(state);
    const first = paragraphs[0];
    if (!context || !first || !levels.every(writable)) return false;
    const { resolver } = context;
    const added = withStyles(state, context.envelope, levels, !!dispatch);
    const next = added.levels;
    const normal = defaultParagraphStyleOf(context);
    const inNormal = (node: Node) => {
      const { style } = resolver.paragraph(node.attrs).paragraph;
      return style === normal || style === null;
    };
    const list = paragraphs.some(({ node }) => inNormal(node))
      ? ensureStyle(state, "List Paragraph", "paragraph", added.envelope, !!dispatch)
      : null;
    let envelope = list?.envelope ?? added.envelope;
    const { abstracts, instances } = envelope.numbering;
    const looks = (id: number | undefined) =>
      id !== undefined && sameLevels(resolver.list(id)?.levels ?? [], next);
    const before = first.pos > 0 ? state.doc.resolve(first.pos).nodeBefore : null;
    const previous =
      before?.type.name === "paragraph" ? resolver.numbering(before.attrs)?.id : undefined;
    const links = namesStyles(next);
    const bullets = next.every((l) => isBullet(l));
    let id = looks(previous)
      ? previous
      : links
        ? // Headings are numbered through the document: its list is the one its styles name.
          [...styled(envelope)].find(looks)
        : bullets
          ? instances.find((n) => !n.overrides?.length && looks(n.id))?.id
          : undefined;
    if (id === undefined) {
      const known = links
        ? undefined
        : abstracts.find((a) => plain(a) && startsApart(envelope, a) && sameLevels(a.levels, next));
      const made = known ? { envelope, abstract: known.id } : defined(state, envelope, next);
      const overrides = bullets || links ? [] : [{ level: 0, start: next[0]?.start ?? 1 }];
      ({ id, envelope } = instanced(state, made.envelope, made.abstract, overrides));
      if (links) envelope = linkedStyles(envelope, id, next);
    }
    const to = id;
    const place = (node: Node): Attrs => {
      const linked = next.find((l) => l.style && l.style === node.attrs.style)?.level;
      const level = linked ?? nearest(next, resolver.numbering(node.attrs)?.level ?? 0);
      const style = levelIn({ levels: next }, level)?.style;
      if (style) return { ...node.attrs, style, numbering: null };
      return {
        ...node.attrs,
        style: list && inNormal(node) ? list.id : node.attrs.style,
        numbering: { id: to, level },
      };
    };
    const changed = envelope === context.envelope ? undefined : envelope;
    if (updateParagraphs(state, dispatch, place, changed)) return true;
    // Headings already: their styles are what gets the list.
    if (!changed || !links) return false;
    return attempt(state, dispatch, (tr) => {
      withEnvelope(tr, changed);
    });
  };
}

/** Whether a change of the list's look is for the whole list, as in Word: nothing more is selected. */
const inOneItem = (state: EditorState) => paragraphsIn(state).length === 1;

/**
 * Gives the numbers or bullets of the selection `look` (a library's): with the caret in a list
 * of its kind, that level of the whole list; else the selected paragraphs are a list of it.
 */
export function setListLook(look: ListLook): Command {
  return (state, dispatch) => {
    const at = listAt(state);
    const level = at?.level ?? 0;
    const now = at && levelIn(at, level);
    const wantsBullet = look.format === "bullet";
    const same = !!now && isBullet(now) === wantsBullet;
    const fresh = levels(wantsBullet ? "bulletList" : "orderedList");
    // What the level had stays: its indents, a color.
    const { run: was = [], ...kept } = (same ? now : fresh[level]) as NumberingLevelJSON;
    // A bullet is its font's character: one that says no font is not the last one's.
    const under = wantsBullet ? was.filter((m) => m.type !== "font") : was;
    const run = layered(under, look.run ?? []);
    const next = tidy({
      ...kept,
      level,
      format: look.format,
      text: lookText(look, level),
      justification: look.justification ?? kept.justification,
      run: run.length ? run : undefined,
    } as NumberingLevelJSON);
    if (same && inOneItem(state)) return changeList([next])(state, dispatch);
    if (same && sameLook(lookOf(now), look) && !changesKind(state, at)) return false;
    return putInList(
      (same ? at.levels : fresh).map((l) => {
        const { ext: _ext, style: _style, ...rest } = l.level === level ? next : l;
        return rest;
      }),
    )(state, dispatch);
  };
}

/** Whether the selection has a paragraph that is not in `at`'s list. */
function changesKind(state: EditorState, at: ListAt): boolean {
  const resolver = wordContext(state)?.resolver;
  return paragraphsIn(state).some(({ node }) => resolver?.numbering(node.attrs)?.id !== at.id);
}

/**
 * Puts the selection in a list of these nine levels (Word's Multilevel List): with the caret in
 * a list, the whole list; else the selected paragraphs. A level's `style` links it to that
 * paragraph style (one of Word's, `Heading1`, is added), whose paragraphs it then numbers.
 */
export function setMultilevelList(wanted: readonly NumberingLevelJSON[]): Command {
  const next = wanted.map(({ ext: _ext, ...level }) => tidy(level));
  return (state, dispatch) => {
    const at = listAt(state);
    if (!at || !inOneItem(state) || changesAll(state, next))
      return putInList(next)(state, dispatch);
    // Headings of a list that the new one does not number keep it, in every header too.
    const kept = at.levels.some((l) => l.style && !next.some((to) => to.style === l.style));
    return changeLevels(next, {}, kept)(state, dispatch);
  };
}

/** Whether the headings already have the list `next`: the paragraph joins it. */
function changesAll(state: EditorState, next: readonly NumberingLevelJSON[]): boolean {
  const context = wordContext(state);
  if (!context || !namesStyles(next)) return false;
  return [...styled(context.envelope)].some(
    (id) => id !== undefined && sameLevels(context.resolver.list(id)?.levels ?? [], next),
  );
}

/** Takes the selected paragraphs out of their lists, of any kind (the menus' None). */
export const removeList: Command = (state, dispatch) => {
  const context = wordContext(state);
  if (!context) return false;
  return updateParagraphs(state, dispatch, (node) =>
    context.resolver.numbering(node.attrs) ? withoutNumbering(context, node) : null,
  );
};

// ---------- a list's numbers ----------

/** The largest number a list may start at, as Word's box takes. */
const MAX_START = 32_767;

/**
 * From the selection's first paragraph on, the paragraphs of its list that a new start there
 * counts: at a level under others, up to the next paragraph above it.
 */
function following(all: readonly Numbered[], index: number): Numbered[] {
  const { id, level } = all[index] as Numbered;
  const out: Numbered[] = [];
  for (const p of all.slice(index)) {
    if (p.id !== id) continue;
    if (p.level < level) break;
    out.push(p);
  }
  return out;
}

/**
 * Starts the list again at `value` from the selection's first paragraph on (Word's Restart at 1
 * and Set Numbering Value). Refused for a bullet, and for a paragraph that already starts there.
 */
export function restartNumbering(value = 1): Command {
  return (state, dispatch) => {
    const context = wordContext(state);
    const at = context && place(state, context);
    if (!context || !at || !Number.isInteger(value) || value < 0 || value > MAX_START) return false;
    if (listValueAt(state)?.value === value) return false;
    if (!dispatch) return true;
    const { all, index } = at;
    const { id, level, pos } = all[index] as Numbered;
    const moved = following(all, index);
    const { instances } = context.envelope.numbering;
    const instance = instances.find((n) => n.id === id) as NumberingInstanceJSON;
    const definitions = (instance.overrides ?? []).flatMap(({ definition, level }) =>
      definition ? [{ level, definition }] : [],
    );
    const start = (from: NonNullable<NumberingInstanceJSON["overrides"]>) =>
      [
        ...from.filter((o) => o.level !== level),
        { ...from.find((o) => o.level === level), level, start: value },
      ].sort((a, b) => a.level - b.level);
    // A list no paragraph before is in starts otherwise: nothing else counts on it.
    const elsewhere = otherTrees(state).some((tree) =>
      namesOf(tree).has(`numbering/instances/${id}`),
    );
    if (!elsewhere && all.filter((p) => p.id === id).length === moved.length) {
      const numbering = {
        ...context.envelope.numbering,
        instances: instances.map((n) =>
          n === instance ? { ...n, overrides: start(n.overrides ?? []) } : n,
        ),
      };
      return attempt(state, dispatch, (tr) => {
        withEnvelope(tr, { ...context.envelope, numbering });
      });
    }
    const made = instanced(state, context.envelope, instance.abstract, start(definitions));
    // Those their style numbers go on counting from this one.
    return moveTo(
      state,
      dispatch,
      moved.filter((p) => p.pos === pos || hasOwn(p)),
      made,
    );
  };
}

const hasOwn = (p: Numbered) => (p.node.attrs.numbering as { id?: number } | null)?.id != null;

function moveTo(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  paragraphs: Numbered[],
  { id, envelope }: { id: number; envelope?: WordEnvelope },
): boolean {
  const envelopeNow = envelope ?? wordContext(state)?.envelope;
  const levels = envelopeNow ? (new Resolver(envelopeNow).list(id)?.levels ?? []) : [];
  const at = new Map(paragraphs.map((p) => [p.node, nearest(levels, p.level)]));
  return updateParagraphs(
    state,
    dispatch,
    (node) => ({ ...node.attrs, numbering: { id, level: at.get(node) ?? 0 } }),
    envelope,
    paragraphs,
  );
}

/**
 * Makes the list that starts at the selection's first paragraph go on from the one before it that
 * numbers its level the same way (Word's Continue Numbering). Refused when it already does.
 */
export const continueNumbering: Command = (state, dispatch) => {
  const context = wordContext(state);
  const at = context && place(state, context);
  if (!context || !at) return false;
  const { all, index } = at;
  const here = all[index] as Numbered;
  const before = all.slice(0, index);
  if (before.some((p) => p.id === here.id)) return false;
  const list = (id: number) => context.resolver.list(id);
  const look = (id: number) => {
    const level = levelIn(list(id) ?? { levels: [] }, here.level);
    return level && [level.format ?? "decimal", level.text ?? ""];
  };
  const wanted = look(here.id);
  const previous = before.reverse().find((p) => p.id !== here.id && deepEqual(look(p.id), wanted));
  if (!previous) return false;
  const { instances } = context.envelope.numbering;
  const starts = instances
    .find((n) => n.id === here.id)
    ?.overrides?.some((o) => o.level === here.level && o.start !== undefined);
  // Of one definition and with no start of its own, it goes on already.
  if (!starts && list(here.id)?.abstract === list(previous.id)?.abstract) return false;
  return moveTo(state, dispatch, following(all, index), { id: previous.id });
};

// ---------- the numbers selected ----------

/** The numbers of one level of a list, selected to be formatted (Word's press on a number). */
export interface SelectedNumbers {
  id: number;
  level: number;
}

const numbersKey = new PluginKey<SelectedNumbers | null>("numbers");

/**
 * Keeps which numbers are selected. Someone else's change leaves them so; the user's own edit,
 * or the selection moved, does not.
 * @internal
 */
export function numbersPlugin(): Plugin<SelectedNumbers | null> {
  return new Plugin<SelectedNumbers | null>({
    key: numbersKey,
    // Escape leaves them, the caret where it is.
    keymap: {
      Escape: (state, dispatch) => {
        if (!selectedNumbers(state)) return false;
        dispatch?.(state.tr.setMeta(numbersKey, null));
        return true;
      },
    },
    state: {
      init: () => null,
      apply: (tr, value, before, after) => {
        const set = tr.getMeta(numbersKey) as SelectedNumbers | null | undefined;
        if (set !== undefined) return set;
        if (!value) return value;
        if (!isRemote(tr)) {
          if (tr.steps.some((step) => !(step instanceof EnvelopeStep))) return null;
          if (!after.selection.eq(before.selection)) return null;
        }
        // Its list gone, or its paragraph in another by then.
        const at = listAt(after);
        return at?.id === value.id && at.level === value.level ? value : null;
      },
    },
  });
}

/** The numbers selected, or null. */
export const selectedNumbers = (state: EditorState): SelectedNumbers | null =>
  numbersKey.getState(state) ?? null;

/**
 * Selects the numbers of the level the selection's first paragraph is in: formatting then goes
 * to them, until the selection moves, something is typed or Escape is pressed. Refused outside a list.
 */
export const selectNumbers: Command = (state, dispatch) => {
  const at = listAt(state);
  if (!at || numbersKey.getState(state) === undefined) return false;
  const now = selectedNumbers(state);
  if (now?.id === at.id && now.level === at.level) return false;
  const { from } = state.selection;
  const start = state.doc.resolve(paragraphsIn(state)[0]?.pos ?? from).pos + 1;
  dispatch?.(
    state.tr
      .setSelection(TextSelection.create(state.doc, start))
      .setMeta(numbersKey, { id: at.id, level: at.level }),
  );
  return true;
};

/** Gives `tr`, made of `from`'s steps among others, the numbers `from` selects. @internal */
export const keepNumbers = (tr: Transaction, from: Transaction): void => {
  const set = from.getMeta(numbersKey);
  if (set !== undefined) tr.setMeta(numbersKey, set);
};

const typeOf = (mark: MarkJSON) => mark.type;
/** `over`'s marks, and those of `under` it says nothing of. */
const layered = (under: readonly MarkJSON[], over: readonly MarkJSON[]) => [
  ...under.filter((m) => !over.some((o) => o.type === m.type)),
  ...over,
];

/** A document of one word formatted as the selected numbers are, or null: none is selected. */
function numbersDraft(state: EditorState, whole: boolean) {
  const numbers = selectedNumbers(state);
  const context = numbers && wordContext(state);
  const paragraph = paragraphsIn(state)[0]?.node;
  const at = context && listAt(state);
  const level = at && levelIn(at, at.level);
  if (!context || !paragraph || !level) return null;
  const { schema } = state;
  // The paragraph mark's formatting is the number's too, under the level's.
  const mark = (paragraph.attrs.markFormat as MarkJSON[] | null) ?? [];
  const under = mark.filter((m) => m.type in schema.marks);
  const shown = whole ? layered(under, level.run ?? []) : (level.run ?? []);
  const text = schema.text(
    "x",
    shown.map((m) => schema.markFromJSON(m)),
  );
  const attrs = { style: paragraph.attrs.style };
  const doc = schema.node("doc", null, [schema.node("paragraph", attrs, [text])]);
  const draft = EditorState.create({ doc, plugins: [wordPlugin(context.envelope, context)] });
  return {
    level,
    under,
    paragraph: context.resolver.paragraph(attrs).run,
    draft: draft.apply(draft.tr.setSelection(TextSelection.create(draft.doc, 1, 2))),
  };
}

/** The state to read formatting from: the selected numbers', or `state`. @internal */
export const formattedState = (state: EditorState): EditorState =>
  (selectedNumbers(state) && numbersDraft(state, true)?.draft) || state;

/** The mark that says `type` is as `run` has it: for numbers whose paragraph mark says otherwise. */
function explicit(type: string, run: RunFormat): MarkJSON | null {
  const value: Record<string, Record<string, unknown> | undefined> = {
    font: { ascii: run.font.ascii, hAnsi: run.font.hAnsi },
    fontSize: { value: run.size, complexScript: run.sizeCs },
    color: { value: run.color ?? "auto" },
    highlight: { value: run.highlight ?? "none" },
    underline: { style: run.underline ?? "none" },
    shading: { pattern: "clear", color: "auto", fill: run.shading ?? "auto" },
    verticalAlign: { value: run.verticalAlign ?? "baseline" },
    characterSpacing: { value: run.characterSpacing },
    position: { value: run.position },
  };
  const attrs = value[type];
  if (attrs) return { type, attrs };
  const toggle = (run as unknown as Record<string, unknown>)[type];
  return typeof toggle === "boolean" ? { type, attrs: { value: toggle } } : null;
}

/**
 * `command` (one that formats the selected text) on the selected numbers instead, when there are
 * any: their level then has its formatting. `own`: only what the level itself says is changed.
 * @internal
 */
export function orNumbers(command: Command, own = false): Command {
  return (state, dispatch) => {
    const at = selectedNumbers(state) && numbersDraft(state, !own);
    if (!at) return command(state, dispatch);
    let marks: readonly Mark[] | undefined;
    if (!command(at.draft, (tr) => (marks = tr.doc.nodeAt(1)?.marks)) || !marks) return false;
    const { run: was = [], ...rest } = at.level;
    const before = at.draft.doc.nodeAt(1)?.marks ?? [];
    const made = marks.map((m) => m.toJSON() as MarkJSON);
    // What the command left as it was stays as the level says it, or does not.
    const same = new Set(marks.filter((m) => before.some((b) => b.eq(m))).map((m) => m.type.name));
    const said = [
      ...was.filter((m) => same.has(typeOf(m))),
      ...made.filter((m) => !same.has(m.type)),
    ];
    const off = at.under.flatMap((m) =>
      own || made.some((x) => x.type === m.type) ? [] : (explicit(m.type, at.paragraph) ?? []),
    );
    const run = [...said, ...off];
    return changeList([{ ...rest, ...(run.length ? { run } : {}) }])(state, dispatch);
  };
}
