/**
 * Editing a schema v3 document as Word edits it (8.7). An editor holding a v3 document keeps
 * the document's envelope (styles, numbering, defaults, theme) in a plugin state field, and the
 * generic commands consult it: Enter splits a paragraph as Word does, the bold, italic,
 * underline and strike toggles act on the formatting text shows (a heading's style bold
 * included), and Backspace and Delete step over the invisible markers (bookmarks, comment
 * ranges) and select opaque content before deleting it.
 */
import { deepEqual } from "../model/attrs.js";
import { fail } from "../model/errors.js";
import type { Attrs, Mark, MarkType, Node, Schema } from "../model/index.js";
import { recognized } from "../transform/rearrange.js";
import { type Mappable, Mapping, StepMap } from "../transform/stepmap.js";
import {
  natural,
  ReplaceStep,
  record,
  Step,
  type StepJSON,
  StepResult,
} from "../transform/steps.js";
import type { Transform } from "../transform/transform.js";
import { text } from "../v3/check.js";
import type {
  AbstractNumberingJSON,
  CommentJSON,
  FoliDocument,
  StoryJSON,
  StyleJSON,
} from "../v3/document.js";
import {
  checkCommentJSON,
  circleIn,
  envelopeValueError,
  parseContent,
  parseStory,
  schemaVersionOf,
} from "../v3/document.js";
import { writeCustom } from "../v3/extensions.js";
import { Resolver, type RunFormat } from "../v3/resolve.js";
import { isShared } from "./ids.js";
import { MARK_ATTRS } from "./mark.js";
import { NodeSelection, type SelectionJSON, TextSelection } from "./selection.js";
import {
  type Command,
  EditorState,
  Plugin,
  PluginKey,
  stateBefore,
  type Transaction,
} from "./state.js";

/** A v3 document without its content: what the editor keeps beside the edited tree. */
export type WordEnvelope = Omit<FoliDocument, "content">;

/**
 * The document of an editor's `envelope` and tree `doc`, as apps get it (`getDocument`, React's
 * `onChange`): a copy, foreign nodes and marks written back as the custom types they stand for.
 */
export function documentJSON(envelope: WordEnvelope, doc: Node): FoliDocument {
  const { stories, comments, ...rest } = structuredClone(envelope);
  const out: FoliDocument = {
    ...rest,
    comments: comments.map((c) => ({ ...c, content: c.content.map(writeCustom) })),
    ...(stories && {
      stories: Object.fromEntries(
        Object.entries(stories).map(([id, s]) => [id, { ...s, content: writeCustom(s.content) }]),
      ),
    }),
    content: writeCustom(doc.toJSON()),
  };
  // Saved with the lowest schema its content needs now (ADR-0008).
  out.schemaVersion = schemaVersionOf(out);
  return out;
}

/** A story as the editor holds it: its tree, and what the envelope says beside it. */
export interface Story extends Omit<StoryJSON, "content"> {
  readonly doc: Node;
}

export interface WordContext {
  readonly envelope: WordEnvelope;
  readonly resolver: Resolver;
  /** The envelope's `stories` as trees: what `StoryStep`s hold and compare. */
  readonly stories: ReadonlyMap<string, Story>;
  /**
   * Made when the document is loaded and kept while it is edited: a copy carries it, so a paste
   * tells this document's lists from another's (Word's `w:nsid`; Foli makes equal definitions
   * in every document).
   */
  readonly id: string;
}

const key = new PluginKey<WordContext>("word");

/**
 * Sets, adds or removes the envelope's comment `id` (`comment` null removes it). A step, unlike
 * `withEnvelope`, so undo and redo take comments with the text they annotate. It leaves the
 * tree as it is; `index` is where an added comment goes in the list (a removed one's place).
 */
export class CommentStep extends Step {
  constructor(
    readonly id: number,
    readonly comment: CommentJSON | null,
    readonly previous: CommentJSON | null,
    readonly index: number,
  ) {
    super();
  }

  apply(doc: Node): StepResult {
    return StepResult.ok(doc);
  }

  invert(): Step {
    return new CommentStep(this.id, this.previous, this.comment, this.index);
  }

  map(): Step {
    return this;
  }

  override toJSON(): StepJSON {
    const { id, comment, previous, index } = this;
    return { stepType: "comment", id, comment, previous, index };
  }
}

// Registered when this module loads, which every editor does (`createEditor`, the word plugin).
Step.jsonID("comment", (schema, value) => {
  const json = record(value, "$", ["stepType", "id", "comment", "previous", "index"]);
  const id = natural(json, "id");
  const read = (key: "comment" | "previous"): CommentJSON | null => {
    const comment = json[key];
    if (comment === null) return null;
    checkCommentJSON(comment, schema, `$.${key}`);
    if ((comment as CommentJSON).id !== id) fail(`$.${key}.id`, "must be the step's id");
    return structuredClone(comment as CommentJSON);
  };
  const comment = read("comment");
  const previous = read("previous");
  if (!comment && !previous) fail("$", "a comment step changes a comment");
  return new CommentStep(id, comment, previous, natural(json, "index"));
});

/**
 * `comments` after the comment steps among `steps`.
 * @internal
 */
export function applyCommentSteps(
  comments: readonly CommentJSON[],
  steps: readonly Step[],
): readonly CommentJSON[] {
  let next = comments;
  for (const step of steps) {
    if (!(step instanceof CommentStep)) continue;
    const at = next.findIndex((c) => c.id === step.id);
    // A change made since (outside history) wins: undo does not bring back or overwrite it.
    if ((step.previous === null) !== at < 0) continue;
    const rest = at < 0 ? next : [...next.slice(0, at), ...next.slice(at + 1)];
    if (!step.comment) next = rest;
    else {
      // A new comment goes before the first with a larger id, whatever the list held when it was
      // made: the same place in every editor of the document (collaboration), the end for a
      // single editor's (its ids are the largest).
      const later = rest.findIndex((c) => c.id > (step.comment as CommentJSON).id);
      const index = at >= 0 ? at : later < 0 ? rest.length : later;
      next = [...rest.slice(0, index), step.comment, ...rest.slice(index)];
    }
  }
  return next;
}

/**
 * Makes `tr` change the comments from `from` (the state's) to `to`, one `CommentStep` per
 * comment added, changed or removed, after any comment steps `tr` already has. Comments kept
 * keep their order (a new one goes at its index in `to`).
 */
export function setComments(
  tr: Transaction,
  from: readonly CommentJSON[],
  to: readonly CommentJSON[],
): Transaction {
  let current = applyCommentSteps(from, tr.steps);
  const wanted = new Map(to.map((c) => [c.id, c]));
  for (const c of current)
    if (!wanted.has(c.id)) {
      tr.step(new CommentStep(c.id, null, c, current.indexOf(c)));
      current = applyCommentSteps(current, tr.steps.slice(-1));
    }
  to.forEach((c, index) => {
    const before = current.find((p) => p.id === c.id) ?? null;
    if (before === c || (before && JSON.stringify(before) === JSON.stringify(c))) return;
    tr.step(new CommentStep(c.id, c, before, index));
    current = applyCommentSteps(current, tr.steps.slice(-1));
  });
  return tr;
}

/**
 * The envelope's parts an `EnvelopeStep` changes (ADR-0012); comments and stories have steps of
 * their own.
 * @internal
 */
export const ENVELOPE_KEYS: readonly EnvelopeKey[] = [
  "section",
  "settings",
  "defaults",
  "theme",
  "styles",
  "numbering",
  "resources",
  "controls",
  "properties",
];
/** What `EnvelopeStep` can change (ADR-0012). */
export type EnvelopeKey =
  | "section"
  | "settings"
  | "defaults"
  | "theme"
  | "styles"
  | "numbering"
  | "resources"
  | "controls"
  | "properties";

/** How deep a step's path goes into each key: one setting, one style, one resource… */
const DEPTH: Readonly<Record<EnvelopeKey, number>> = {
  section: 0,
  settings: 1,
  defaults: 0,
  theme: 0,
  styles: 1,
  numbering: 2,
  resources: 1,
  controls: 1,
  properties: 1,
};
/** Keys the formatting resolver reads: a change rebuilds it. */
const FORMATTING = new Set<EnvelopeKey>(["defaults", "theme", "styles", "numbering", "settings"]);

/** Keys a document leaves out when they are empty, made and undone entry by entry. */
const NONE_IF_EMPTY = new Set<EnvelopeKey>(["settings", "resources"]);

const isObject = (v: unknown): v is Record<string, unknown> =>
  typeof v === "object" && v !== null && !Array.isArray(v);
const hasIds = (v: unknown): v is { id: unknown }[] =>
  Array.isArray(v) &&
  v.every((x) => isObject(x) && (typeof x.id === "string" || typeof x.id === "number"));

/** The value at `path` in `value`: an object's by key, a list's entry by id. @internal */
export function getIn(value: unknown, path: readonly string[]): unknown {
  let current = value;
  for (const segment of path) {
    if (Array.isArray(current))
      current = current.find((x) => isObject(x) && String(x.id) === segment);
    else if (isObject(current))
      current = Object.hasOwn(current, segment) ? current[segment] : undefined;
    else return undefined;
  }
  return current;
}

/**
 * `value` with `next` at `path` (undefined: removed; a list's new entry goes last, or at `place`).
 * A record or list is copied at its first change and joins `own`, the run's copies, which are
 * changed in place: a message of many steps must not copy a large document's records once for each.
 */
function setIn(
  value: unknown,
  path: readonly string[],
  next: unknown,
  own: Set<object>,
  place?: number,
): unknown {
  const [segment, ...rest] = path;
  if (segment === undefined) return next;
  const copied = <T extends object>(container: T, copy: () => T): T => {
    if (own.has(container)) return container;
    const made = copy();
    own.add(made);
    return made;
  };
  if (Array.isArray(value)) {
    const at = value.findIndex((x) => isObject(x) && String(x.id) === segment);
    const inner = setIn(at < 0 ? undefined : value[at], rest, next, own, place);
    if (at < 0 && inner === undefined) return value;
    const list = copied<unknown[]>(value, () => [...value]);
    if (at < 0) list.splice(place ?? list.length, 0, inner);
    else if (inner === undefined) list.splice(at, 1);
    else list[at] = inner;
    return list;
  }
  const given = isObject(value) ? value : {};
  const has = Object.hasOwn(given, segment);
  const inner = setIn(has ? given[segment] : undefined, rest, next, own, place);
  if (!has && inner === undefined) return given;
  const record = copied(given, () => ({ ...given }));
  if (inner === undefined) delete record[segment];
  else record[segment] = inner;
  return record;
}

/** `record` with `key` set to `value` (undefined: removed), keeping the order of its keys. */
function withKey<T extends object>(record: T, key: string, value: unknown): T {
  if (!Object.hasOwn(record, key))
    return value === undefined ? record : { ...record, [key]: value };
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(record)) {
    if (k !== key) out[k] = v;
    else if (value !== undefined) out[k] = value;
  }
  return out as T;
}

/** An envelope as a run of steps changes it, each record copied once (`setIn`). */
class EnvelopeRun {
  readonly #own = new Set<object>();
  readonly #changed = new Set<EnvelopeKey>();
  #envelope: WordEnvelope;

  constructor(envelope: WordEnvelope) {
    this.#envelope = envelope;
  }

  /**
   * `key` as it stands. Emptied by their last entry going (an undone first setting), settings
   * and resources are none again, as they were: `{}` would write a settings part the package
   * never had.
   */
  #whole(key: EnvelopeKey): unknown {
    const value = this.#envelope[key];
    return this.#changed.has(key) &&
      NONE_IF_EMPTY.has(key) &&
      isObject(value) &&
      Object.keys(value).length === 0
      ? undefined
      : value;
  }

  /** Where in its list the entry is that `step` takes away; undefined when it takes none away. */
  indexOf({ key, path, after }: EnvelopeStep): number | undefined {
    if (after !== undefined || !path.length) return undefined;
    const list = getIn(this.#envelope[key], path.slice(0, -1));
    const at = hasIds(list) ? list.findIndex((x) => String(x.id) === path.at(-1)) : -1;
    return at < 0 ? undefined : at;
  }

  /** What `step` would replace. */
  before(step: EnvelopeStep): unknown {
    return step.path.length ? getIn(this.#envelope[step.key], step.path) : this.#whole(step.key);
  }

  apply({ key, path, after, index }: EnvelopeStep): void {
    this.#changed.add(key);
    const next = setIn(this.#envelope[key], path, after, this.#own, index);
    if (next !== this.#envelope[key]) this.#envelope = withKey(this.#envelope, key, next);
  }

  /** The envelope after the run, which ends here. */
  end(): WordEnvelope {
    for (const key of this.#changed) {
      const value = this.#whole(key);
      if (value !== this.#envelope[key]) this.#envelope = withKey(this.#envelope, key, value);
    }
    return this.#envelope;
  }
}

/** The changes from `before` to `after`, one per entry down to `depth` levels. */
function entries(
  before: unknown,
  after: unknown,
  depth: number,
  path: readonly string[] = [],
): { path: readonly string[]; before: unknown; after: unknown }[] {
  if (deepEqual(before, after)) return [];
  const keys =
    depth === 0
      ? null
      : isObject(before) && isObject(after)
        ? new Set([...Object.keys(before), ...Object.keys(after)])
        : hasIds(before) && hasIds(after)
          ? new Set([...before, ...after].map((x) => String(x.id)))
          : null;
  if (!keys) return [{ path, before, after }];
  return [...keys].flatMap((k) =>
    entries(getIn(before, [k]), getIn(after, [k]), depth - 1, [...path, k]),
  );
}

/** What tells a list's entries apart: an id, a mark's type, a tab stop's position, a level. */
const ENTRY_KEYS = ["id", "type", "position", "level"];
/** Properties whose parts only mean something together: one side's, never a part of each. */
const WHOLE = new Set([
  ...["shading", "numbering"],
  // A theme's: never half a palette, nor headings of one pair of fonts and text of another.
  ...["colors", "fonts"],
  // A border's.
  ...["top", "bottom", "left", "right", "between", "bar", "insideH", "insideV", "tl2br", "tr2bl"],
]);
/**
 * The value that property `key` is a part of, beside others of its object: a line and its rule, a
 * first line's indent and a hanging one, a font and the theme's, a space and whether it is
 * automatic, and a list level's number: its format, its text, its font and what follows it (one
 * person's bullet in the other's font is a box).
 * @internal
 */
export const partOf = (key: string): string =>
  PART_OF[key] ?? key.replace(/(.)(Theme|Autospacing)$/, "$1");
const PART_OF: Readonly<Record<string, string>> = {
  lineRule: "line",
  hanging: "firstLine",
  // Beside `format`: a style's `run`, alone, is merged mark by mark.
  ...{ text: "format", run: "format", suffix: "format" },
};
/** The marks whose attributes are formatting of their own (a font per script); others are one. */
const MARKS_OF_PARTS = new Set(["font", "fontSize", "lang"]);

/**
 * `mine` (changed from `base`) moved over `theirs` (changed from `base` by someone else): where
 * one side changed something, that side's; where both did, key by key (lists: entry by entry),
 * mine winning a property both changed.
 * @internal
 */
export function merge3(base: unknown, mine: unknown, theirs: unknown): unknown {
  if (deepEqual(mine, base)) return theirs;
  if (deepEqual(theirs, base) || deepEqual(mine, theirs)) return mine;
  if (Array.isArray(mine) || Array.isArray(theirs)) {
    // A list one side emptied has no entries: what the other side did not touch goes with it.
    const [was = [], own = [], other = []] = [base, mine, theirs] as (unknown[] | undefined)[];
    const lists = [was, own, other];
    const by = ENTRY_KEYS.find((k) =>
      lists.every(
        (list) =>
          Array.isArray(list) &&
          list.every((x) => isObject(x) && x[k] !== undefined) &&
          new Set(list.map((x) => (x as Record<string, unknown>)[k])).size === list.length,
      ),
    );
    if (!by) return mine;
    const entry = (list: unknown[], id: unknown) =>
      list.find((x) => (x as Record<string, unknown>)[by] === id);
    const ids = new Set([...other, ...own].map((x) => (x as Record<string, unknown>)[by]));
    const out = [...ids]
      .map((id) => merge3(entry(was, id), entry(own, id), entry(other, id)))
      .filter((x) => x !== undefined);
    return out.length || (mine && theirs) ? out : undefined;
  }
  if (!isObject(mine) || !isObject(theirs)) return mine;
  if (isObject(mine.attrs) && !MARKS_OF_PARTS.has(mine.type as string)) return mine;
  const out: [string, unknown][] = [];
  const keys = [...new Set([...Object.keys(theirs), ...Object.keys(mine)])];
  // The values that mine changed a part of.
  const changed = new Set(
    [...keys, ...Object.keys(isObject(base) ? base : {})].flatMap((k) =>
      deepEqual(getIn(base, [k]), mine[k]) ? [] : partOf(k),
    ),
  );
  const parts = new Map<string, number>();
  for (const k of keys) parts.set(partOf(k), (parts.get(partOf(k)) ?? 0) + 1);
  for (const k of keys) {
    const [was, own, other] = [getIn(base, [k]), mine[k], theirs[k]];
    const whole = WHOLE.has(k) || parts.get(partOf(k)) !== 1;
    const value = whole ? (changed.has(partOf(k)) ? own : other) : merge3(was, own, other);
    if (value !== undefined) out.push([k, value]);
  }
  return Object.fromEntries(out);
}

/** `merge3` of `key`'s values. The document's spacing is one choice: one side's, whole. */
function mergedIn(key: EnvelopeKey, base: unknown, mine: unknown, theirs: unknown): unknown {
  const merged = merge3(base, mine, theirs);
  if (key !== "defaults") return merged;
  const { paragraph, ...rest } = merged as FoliDocument["defaults"];
  const of = (value: unknown) => (value as FoliDocument["defaults"]).paragraph?.spacing;
  const spacing = of(deepEqual(of(mine), of(base)) ? theirs : mine);
  if (deepEqual(paragraph?.spacing, spacing)) return merged;
  return { ...rest, paragraph: withKey(paragraph ?? {}, "spacing", spacing) };
}

/**
 * Whether `style`, in a document of `styles`, would be based on itself, through others or not.
 * @internal
 */
export function isBasedOnItself(styles: readonly StyleJSON[], style: StyleJSON): boolean {
  const seen = new Set<string>();
  let at = style.basedOn;
  while (at !== undefined && at !== style.id && !seen.has(at)) {
    seen.add(at);
    at = styles.find((s) => s.id === at)?.basedOn;
  }
  return at === style.id;
}

/** Whether a style of `styles` other than `id` is named `name`, whatever its case. @internal */
export function styleNameTaken(styles: readonly StyleJSON[], name: string, id?: string): boolean {
  const lower = name.toLowerCase();
  return styles.some((s) => s.id !== id && s.name?.toLowerCase() === lower);
}

/** `style`'s name when no other has it, else the name it had (`own`), or a number after it. @internal */
export function freeStyleName(
  styles: readonly StyleJSON[],
  { id, name }: StyleJSON,
  own?: string,
): string | undefined {
  if (name === undefined || !styleNameTaken(styles, name, id)) return name;
  if (own !== undefined) return own;
  let n = 1;
  while (styleNameTaken(styles, `${name} ${n}`, id)) n++;
  return `${name} ${n}`;
}

/**
 * `definition`, a list's, without the links its levels got to styles that `styles` lacks: someone
 * deleted one while someone else linked it. A link that was there (`now`) stays as it is.
 */
function withoutGoneStyles(styles: readonly StyleJSON[], definition: unknown, now: unknown) {
  const { levels = [], ...rest } = (definition ?? {}) as Partial<AbstractNumberingJSON>;
  const had = new Set((now as AbstractNumberingJSON | undefined)?.levels.map((l) => l.style));
  const gone = (style: string | undefined) =>
    style !== undefined && !had.has(style) && !styles.some((s) => s.id === style);
  if (!levels.some((l) => gone(l.style))) return definition;
  return {
    ...rest,
    levels: levels.map((l) => (gone(l.style) ? withKey(l, "style", undefined) : l)),
  };
}

/** What a style set gives a paragraph style, and its defaults; the rest a style keeps. */
const LOOK_KEYS = new Set([
  ...["spacing", "indent", "borders", "shading", "justification", "contextualSpacing"],
]);
/** The text formatting a style keeps when a set changes its look. */
const KEPT_MARKS = new Set(["lang", "noProof", "hidden"]);

type Looked = Pick<StyleJSON, "paragraph" | "run">;
/**
 * `style` (or the defaults) with the look of `look`, a style set's: its spacing, indents,
 * borders, shading, alignment and text formatting; numbering (and the indents that go with it),
 * outline level, tab stops, page breaks and language stay `style`'s.
 * @internal
 */
export function withLook<T extends Looked>(style: T, look: Looked): T {
  const { paragraph: was = {}, run = [], ...rest } = style;
  const listed = was.numbering !== undefined;
  const given = (key: string) => LOOK_KEYS.has(key) && !(listed && key === "indent");
  const paragraph = Object.fromEntries([
    ...Object.entries(was).filter(([key]) => !given(key)),
    ...Object.entries(look.paragraph ?? {}).filter(([key]) => given(key)),
  ]);
  const marks = [
    ...run.filter((m) => KEPT_MARKS.has(m.type)),
    ...(look.run ?? []).filter((m) => !KEPT_MARKS.has(m.type)),
  ];
  return {
    ...(rest as T),
    ...(Object.keys(paragraph).length ? { paragraph } : {}),
    ...(marks.length ? { run: marks } : {}),
  };
}

/**
 * Changes one part of the envelope (`key`; at `path` inside it: one setting, one style by id,
 * one resource…) from `before` to `after` (undefined: none). A step, so undo and redo take it with
 * the edit it belongs to and other editors receive it. It leaves the tree as it is; a transaction
 * whose `before` no longer holds is refused (the word plugin's filter), and history drops an undo
 * whose `before` no longer holds.
 */
export class EnvelopeStep extends Step {
  constructor(
    readonly key: EnvelopeKey,
    readonly before: unknown,
    readonly after: unknown,
    readonly path: readonly string[] = [],
    /** @internal Where a list's new entry goes, not last (`removedPlaces`): never sent. */
    readonly index?: number | undefined,
    /**
     * @internal The choice of a whole look (a theme, a style set) it is of. `whole`: one of those
     * the choice sets whatever they were (else what came with it: a theme for a document without
     * one); `undone`: it takes the choice back, or makes it again; `of`: the same object for all
     * the steps of one choice. Never sent: what it gives is.
     */
    readonly choice?:
      | { readonly whole: boolean; readonly undone: boolean; readonly of: object }
      | undefined,
  ) {
    super();
  }

  apply(doc: Node): StepResult {
    return StepResult.ok(doc);
  }

  /** `index`: where the entry it took from a list goes back to. */
  override invert(_doc?: Node, index?: number): EnvelopeStep {
    const choice = this.choice && { ...this.choice, undone: true };
    return new EnvelopeStep(this.key, this.after, this.before, this.path, index, choice);
  }

  /** This step with other values. @internal */
  with(before: unknown, after: unknown): EnvelopeStep {
    return new EnvelopeStep(this.key, before, after, this.path, undefined, this.choice);
  }

  map(): Step {
    return this;
  }

  /**
   * This step made from `envelope` instead: its change merged over what is there now. A style
   * taken away since stays away. One it would leave based on itself, through others' changes,
   * keeps the base it has there: a document with such a style does not open. A new name someone
   * gave another style meanwhile is not given: the style keeps its own, or a new one a number.
   */
  rebase(envelope: WordEnvelope): EnvelopeStep {
    const { key, path } = this;
    const current = getIn(envelope[key], path);
    const isStyle = key === "styles" && path.length === 1;
    if (isStyle && current === undefined && this.before !== undefined)
      return new EnvelopeStep(key, undefined, undefined, path);
    // Over someone else's change, a choice is this one whole, never a mix of the two.
    const { whole = false, undone = false } = this.choice ?? {};
    if (whole && !undone && isObject(current) && isObject(this.after))
      return this.with(
        current,
        key === "theme" ? this.after : withLook(current as Looked, this.after as Looked),
      );
    // A style both added is the one already there, whole, as when a paste finds its name in use.
    const theirs = key === "styles" && path.length > 0 && this.before === undefined;
    // A choice taken back leaves what others chose since; any other change goes over theirs.
    const merged = () =>
      undone
        ? mergedIn(key, this.before, current, this.after)
        : mergedIn(key, this.before, this.after, current);
    const step = deepEqual(current, this.before)
      ? this
      : this.with(current, theirs ? current : merged());
    if (key === "numbering" && path[0] === "abstracts") {
      const next = withoutGoneStyles(envelope.styles, step.after, current);
      return next === step.after ? step : this.with(current, next);
    }
    const after = step.after as StyleJSON | undefined;
    if (!isStyle || !after) return step;
    const now = current as StyleJSON | undefined;
    let next = after;
    if (isBasedOnItself(envelope.styles, after)) next = withKey(next, "basedOn", now?.basedOn);
    if (after.name !== now?.name)
      next = withKey(next, "name", freeStyleName(envelope.styles, after, now?.name));
    return next === after ? step : this.with(current, next);
  }

  override toJSON(): StepJSON {
    return {
      stepType: "envelope",
      key: this.key,
      ...(this.path.length ? { path: this.path } : {}),
      before: this.before,
      after: this.after,
    };
  }
}

/** The parts of the envelope that hold a look: what a theme or a style set is a choice of. */
const LOOKS: ReadonlySet<EnvelopeKey> = new Set(["theme", "defaults", "styles"]);

/** Whether `step` changes a look. @internal */
export const changesLook = (step: Step): step is EnvelopeStep =>
  step instanceof EnvelopeStep && LOOKS.has(step.key);

/**
 * The parts of a look (names, as `styles/Heading1`) that `steps` change; `whole`: only those that a
 * choice among them sets whatever they were.
 * @internal
 */
export const lookParts = (steps: readonly Step[], whole = false): ReadonlySet<string> =>
  new Set(steps.flatMap((s) => (changesLook(s) && (!whole || s.choice?.whole) ? [nameOf(s)] : [])));

/**
 * Whether `parts`, changed by someone else, are all that the choice in `steps` set: they chose
 * another since. False without a choice.
 * @internal
 */
export function coversLook(parts: ReadonlySet<string>, steps: readonly Step[]): boolean {
  const set = lookParts(steps, true);
  return set.size > 0 && [...set].every((part) => parts.has(part));
}

/**
 * A received transaction's meta: the parts of a look that others changed (`lookParts`).
 * @internal
 */
export const lookChanged = "lookChanged";

/**
 * A received transaction's meta: this editor's unsent changes of a look (the theme, the defaults, a
 * style) that it made again over others', each as `[its inverse as it was, the change now]`.
 * @internal
 */
export const remadeChanges = "remadeChanges";

/**
 * On a transaction a plugin of Foli's appends (true): it takes away or records what goes with the
 * edit before it (a comment, a note, a text box's text). What let the edit be made lets this be
 * made too, or half of it would stay.
 * @internal
 */
export const followsEdit = "followsEdit";

Step.jsonID("envelope", (_schema, value) => {
  const json = record(value, "$", ["stepType", "key", "path", "before", "after"]);
  const key = json.key as EnvelopeKey;
  if (!ENVELOPE_KEYS.includes(key)) fail("$.key", `unknown envelope key ${JSON.stringify(key)}`);
  const path = json.path ?? [];
  if (!Array.isArray(path) || !path.every((p) => typeof p === "string" && p))
    fail("$.path", "expected an array of names");
  for (const side of ["before", "after"]) {
    const error = envelopeValueError(key, path as string[], json[side]);
    if (error) fail(`$.${side}`, error);
  }
  return new EnvelopeStep(key, structuredClone(json.before), structuredClone(json.after), [
    ...(path as string[]),
  ]);
});

/**
 * Changes story `id` from `before` to `after` (null: no story), a step of the body's transaction
 * (ADR-0007): its inverse needs no document, it moves no position of the body. The selections are
 * the story's around the change, so undo can give it back.
 */
export class StoryStep extends Step {
  constructor(
    readonly id: string,
    readonly before: Story | null,
    readonly after: Story | null,
    readonly selectionBefore: SelectionJSON | null = null,
    readonly selectionAfter: SelectionJSON | null = null,
  ) {
    super();
  }

  apply(doc: Node): StepResult {
    return StepResult.ok(doc);
  }

  /** The story replaced whole: edits of it made before map to deleted. */
  override getMap(): StepMap {
    const size = (story: Story | null) => story?.doc.content.size ?? 0;
    return new StepMap([], false, {
      id: this.id,
      maps: [new StepMap([0, size(this.before), size(this.after)])],
    });
  }

  invert(): Step {
    return new StoryStep(
      this.id,
      this.after,
      this.before,
      this.selectionAfter,
      this.selectionBefore,
    );
  }

  map(): Step {
    return this;
  }

  override toJSON(): StepJSON {
    return {
      stepType: "story",
      id: this.id,
      before: this.before && storyJSON(this.before),
      after: this.after && storyJSON(this.after),
      selectionBefore: this.selectionBefore,
      selectionAfter: this.selectionAfter,
    };
  }

  /** This step followed by `next`, when `next` starts from what this one leaves. */
  merge(next: StoryStep): StoryStep | null {
    if (next.id !== this.id || !sameStory(this.after, next.before)) return null;
    return new StoryStep(
      this.id,
      this.before,
      next.after,
      this.selectionBefore,
      next.selectionAfter,
    );
  }
}

/** A selection's JSON, checked: a known type and two positions (clamped when restored). */
function selectionJSON(value: unknown, path: string): SelectionJSON | null {
  if (value === null) return null;
  const json = record(value, path, ["type", "anchor", "head"]);
  if (!["text", "node", "all", "cell"].includes(json.type as string))
    fail(`${path}.type`, "unknown selection type");
  return {
    type: json.type as SelectionJSON["type"],
    anchor: natural(json, "anchor", path),
    head: natural(json, "head", path),
  };
}

Step.jsonID("story", (schema, value) => {
  const json = record(value, "$", [
    "stepType",
    "id",
    "before",
    "after",
    "selectionBefore",
    "selectionAfter",
  ]);
  // As `parseDocument` reads the keys of `stories`: an own `__proto__` would be lost.
  const idError =
    typeof json.id !== "string"
      ? "expected a story id"
      : json.id === "__proto__"
        ? "is not a story id"
        : text()(json.id);
  if (idError) fail("$.id", idError);
  const read = (key: "before" | "after"): Story | null => {
    if (json[key] === null) return null;
    const doc = parseStory(json[key], schema, `$.${key}`);
    const { content: _content, ...rest } = structuredClone(json[key] as StoryJSON);
    return { ...rest, doc };
  };
  const before = read("before");
  const after = read("after");
  if (!before && !after) fail("$", "a story step changes a story");
  return new StoryStep(
    json.id as string,
    before,
    after,
    selectionJSON(json.selectionBefore ?? null, "$.selectionBefore"),
    selectionJSON(json.selectionAfter ?? null, "$.selectionAfter"),
  );
});

/** The story tree each `StoryEditStep` applies to, once known (made, or checked by the filter). */
const storyBases = new WeakMap<StoryEditStep, Node>();
/** The tree a `StoryEditStep` made from its base, when known: applied again, the same tree. */
const storyResults = new WeakMap<StoryEditStep, Node>();

/** The story's tree after `step`, from `doc`; null when its steps do not apply. */
function storyEditResult(step: StoryEditStep, doc: Node): Node | null {
  const known = storyResults.get(step);
  if (known && storyBases.get(step) === doc) return known;
  const result = applyAll(doc, step.steps);
  if (result) {
    storyBases.set(step, doc);
    storyResults.set(step, result);
  }
  return result;
}

/**
 * The stories `steps` change, each as it is in `stories` and as they leave it (null: none).
 * @internal
 */
export function changedStories(
  stories: ReadonlyMap<string, Story>,
  steps: readonly Step[],
): { before: Story | null; after: Story | null }[] {
  const now = new Map<string, Story | null>();
  for (const step of steps) {
    if (step instanceof StoryStep) now.set(step.id, step.after);
    else if (step instanceof StoryEditStep) {
      const story = now.has(step.id) ? now.get(step.id) : stories.get(step.id);
      const doc = story && storyEditResult(step, story.doc);
      if (story && doc) now.set(step.id, { ...story, doc });
    }
  }
  return [...now].map(([id, after]) => ({ before: stories.get(id) ?? null, after }));
}

/** `doc` after `steps`, or null when one does not apply. */
function applyAll(doc: Node, steps: readonly Step[]): Node | null {
  let current = doc;
  for (const step of steps) {
    const result = step.apply(current);
    if (!result.doc) return null;
    current = result.doc;
  }
  return current;
}

/** The step types a story's own edit is made of: what changes a tree (ADR-0012). */
const STORY_EDIT_STEPS = new Set([
  "replace",
  "replaceAround",
  "addMark",
  "removeMark",
  "nodeMarkup",
  "nodeMarkupBatch",
]);

/**
 * An edit inside existing story `id` (a header, footer or note), as the story's own `steps`, so
 * two edits of one story map over each other as edits of the body do (22.4, ADR-0012). Its map
 * moves no body position but carries the story's (`StepMap.storyMaps`). `StoryStep` creates, removes
 * or replaces a story whole. The selections are the story's around the change, for undo; they do
 * not travel (JSON).
 */
export class StoryEditStep extends Step {
  constructor(
    readonly id: string,
    readonly steps: readonly Step[],
    readonly selectionBefore: SelectionJSON | null = null,
    readonly selectionAfter: SelectionJSON | null = null,
    /** The story's tree the steps apply to, when known, and what they make of it. */
    base?: Node,
    result?: Node,
  ) {
    super();
    if (base) storyBases.set(this, base);
    if (base && result) storyResults.set(this, result);
  }

  apply(doc: Node): StepResult {
    return StepResult.ok(doc);
  }

  override getMap(): StepMap {
    return new StepMap([], false, { id: this.id, maps: this.steps.map((s) => s.getMap()) });
  }

  invert(): Step {
    const base = storyBases.get(this);
    // Its story is gone (removed by another editor): it changed nothing, nor does its inverse.
    if (!base) return new StoryEditStep(this.id, [], this.selectionAfter, this.selectionBefore);
    const inverted: Step[] = [];
    let doc = base;
    for (const step of this.steps) {
      inverted.unshift(step.invert(doc));
      doc = step.apply(doc).doc ?? doc;
    }
    return new StoryEditStep(this.id, inverted, this.selectionAfter, this.selectionBefore, doc);
  }

  map(mapping: Mappable): Step | null {
    const through = mapping.storyMapping?.(this.id);
    if (!through?.maps.length) return this;
    // Each step through: the ones before it taken back, the mapping, the ones before it again.
    const count = this.steps.length;
    const m = new Mapping();
    for (let i = count - 1; i >= 0; i--) m.appendMap((this.steps[i] as Step).getMap().invert());
    m.appendMapping(through);
    const steps: Step[] = [];
    this.steps.forEach((step, i) => {
      const mapped = step.map(m.slice(count - i));
      if (mapped) {
        steps.push(mapped);
        m.appendMap(mapped.getMap(), count - 1 - i);
      }
    });
    const map = (s: SelectionJSON | null): SelectionJSON | null =>
      s && { ...s, anchor: through.map(s.anchor, -1), head: through.map(s.head, -1) };
    return steps.length
      ? new StoryEditStep(this.id, steps, map(this.selectionBefore), map(this.selectionAfter))
      : null;
  }

  /** This edit followed by `next`, an edit of the same story. */
  merge(next: StoryEditStep): StoryEditStep | null {
    if (next.id !== this.id) return null;
    return new StoryEditStep(
      this.id,
      [...this.steps, ...next.steps],
      this.selectionBefore,
      next.selectionAfter,
      storyBases.get(this),
    );
  }

  override toJSON(): StepJSON {
    return { stepType: "storyEdit", id: this.id, steps: this.steps.map((s) => s.toJSON()) };
  }
}

/**
 * The edit `transactions` made to story `id`'s tree, from `before` to `after`: their steps of the
 * tree (comment and envelope steps are the body's), or a whole replace when there are none.
 * @internal
 */
export function storyEdit(
  id: string,
  story: Story,
  transactions: readonly Transform[],
  after: Node,
  selections: [SelectionJSON | null, SelectionJSON | null] = [null, null],
): Step {
  const steps = transactions.flatMap((t) =>
    t.steps.filter((s) => !(s instanceof CommentStep || s instanceof EnvelopeStep)),
  );
  return steps.length
    ? new StoryEditStep(id, steps, selections[0], selections[1], story.doc, after)
    : new StoryStep(id, story, { ...story, doc: after }, selections[0], selections[1]);
}

Step.jsonID("storyEdit", (schema, value) => {
  const json = record(value, "$", ["stepType", "id", "steps"]);
  const idError =
    typeof json.id !== "string"
      ? "expected a story id"
      : json.id === "__proto__"
        ? "is not a story id"
        : text()(json.id);
  if (idError) fail("$.id", idError);
  if (!Array.isArray(json.steps) || !json.steps.length)
    fail("$.steps", "expected a non-empty array");
  const steps = (json.steps as unknown[]).map((step, i) => {
    const type = (step as { stepType?: unknown } | null)?.stepType;
    if (typeof type !== "string" || !STORY_EDIT_STEPS.has(type))
      fail(`$.steps[${i}].stepType`, "not a step of a story's tree");
    return Step.fromJSON(schema, step);
  });
  return new StoryEditStep(json.id as string, steps);
});

/**
 * `step`, as another editor sent it after `before`, with what its steps only moved found again in
 * the story's tree (`recognized`).
 * @internal
 */
export function recognizedStoryEdit(
  step: StoryEditStep,
  stories: ReadonlyMap<string, Story> | undefined,
  before: readonly Step[],
): StoryEditStep {
  if (!step.steps.some((s) => s instanceof ReplaceStep && s.slice.content.firstChild?.isBlock))
    return step;
  let doc = stories?.get(step.id)?.doc ?? null;
  for (const s of before) {
    if (s instanceof StoryStep && s.id === step.id) doc = s.after?.doc ?? null;
    else if (s instanceof StoryEditStep && s.id === step.id && doc) doc = storyEditResult(s, doc);
  }
  const steps = step.steps.map((s) => {
    const known = doc ? recognized(s, doc) : s;
    doc = doc && known.apply(doc).doc;
    return known;
  });
  return new StoryEditStep(step.id, steps, step.selectionBefore, step.selectionAfter);
}

/**
 * Finds the tree each story step of `steps` applies to, given `stories` and the ones before it,
 * and whether every one applies (a `StoryEditStep`'s steps to its story; with `strict`, a
 * `StoryStep`'s `before` too). Gives each `StoryEditStep` its base, so it can be inverted.
 * @internal
 */
export function storyStepsApply(
  stories: ReadonlyMap<string, Story>,
  steps: readonly Step[],
  strict = false,
): boolean {
  const current = new Map<string, Story | null>();
  const at = (id: string) => (current.has(id) ? current.get(id) : (stories.get(id) ?? null));
  for (const step of steps) {
    if (step instanceof StoryStep) {
      if (strict && !sameStory(at(step.id), step.before)) return false;
      current.set(step.id, step.after);
    } else if (step instanceof StoryEditStep) {
      const story = at(step.id);
      // A story removed since (by another editor): the edit has nothing to change.
      if (!story) continue;
      const doc = storyEditResult(step, story.doc);
      if (!doc) return false;
      current.set(step.id, { ...story, doc });
    }
  }
  return true;
}

/**
 * Whether two stories are the same: identical trees are the usual case.
 * @internal
 */
export function sameStory(a: Story | null | undefined, b: Story | null | undefined): boolean {
  if (a === b || (!a && !b)) return true;
  return (
    !!a &&
    !!b &&
    a.kind === b.kind &&
    a.noteType === b.noteType &&
    a.ext === b.ext &&
    (a.doc === b.doc || a.doc.eq(b.doc))
  );
}

/** A story's JSON in the envelope. */
function storyJSON({ doc, ...rest }: Story): StoryJSON {
  return { ...rest, content: doc.toJSON() };
}

/**
 * `envelope` after the envelope steps among `steps`.
 * @internal
 */
export function afterEnvelopeSteps(envelope: WordEnvelope, steps: readonly Step[]): WordEnvelope {
  const run = new EnvelopeRun(envelope);
  for (const step of steps) if (step instanceof EnvelopeStep) run.apply(step);
  return run.end();
}

/**
 * For each of `steps` (from `envelope`), where in its list the style or list is that it takes
 * away; undefined for any other step.
 * @internal
 */
export function removedPlaces(
  envelope: WordEnvelope,
  steps: readonly Step[],
): (number | undefined)[] {
  const run = new EnvelopeRun(envelope);
  return steps.map((step) => {
    if (!(step instanceof EnvelopeStep)) return undefined;
    const index = run.indexOf(step);
    run.apply(step);
    return index;
  });
}

/**
 * Makes `tr` set the envelope's `key` to `value`, from what it holds after `tr` so far.
 * @internal
 */
export function setEnvelopeValue<K extends EnvelopeKey>(
  state: EditorState,
  tr: Transaction,
  key: K,
  value: WordEnvelope[K],
): Transaction {
  const envelope = wordContext(state)?.envelope;
  if (!envelope) return tr;
  const current = afterEnvelopeSteps(envelope, tr.steps);
  for (const step of envelopeChanges(key, current[key], value)) tr.step(step);
  return tr;
}

/**
 * The steps that change `key` from `now` to `value`: one per entry, or one for the whole value
 * when entries would not give it (a list reordered).
 */
function envelopeChanges(key: EnvelopeKey, now: unknown, value: unknown): EnvelopeStep[] {
  if (deepEqual(now, value)) return [];
  // The first setting (or resource) is a step of its own key, not of the whole settings: a later
  // one would leave a whole step's `before` behind, and undoing it would fail (38.3's review):
  // two people's first pictures (46.3).
  const from = NONE_IF_EMPTY.has(key) && now === undefined && isObject(value) ? {} : now;
  if (from !== now && deepEqual(from, value)) return [];
  let changes = entries(from, value, DEPTH[key]);
  let check: unknown = now;
  const own = new Set<object>();
  for (const c of changes) check = setIn(check, c.path, c.after, own);
  if (!deepEqual(check, value)) changes = [{ path: [], before: now, after: value }];
  return changes.map((c) => new EnvelopeStep(key, c.before, c.after, c.path));
}

/** Whether every envelope step of `steps` finds its `before`, given the ones before it. */
function envelopeStepsHold(envelope: WordEnvelope, steps: readonly Step[]): boolean {
  const run = new EnvelopeRun(envelope);
  for (const step of steps) {
    if (!(step instanceof EnvelopeStep)) continue;
    if (!deepEqual(run.before(step), step.before)) return false;
    run.apply(step);
  }
  return true;
}

/** Whether no style is based on itself after `steps`: a document with one does not open. */
function stylesEnd(envelope: WordEnvelope, steps: readonly Step[]): boolean {
  if (!steps.some((step) => step instanceof EnvelopeStep && step.key === "styles")) return true;
  const { styles } = afterEnvelopeSteps(envelope, steps);
  const circle = circleIn(
    styles,
    (s) => s.id,
    (s) => s.basedOn,
  );
  return circle === undefined;
}

/**
 * Whether stored `steps` can apply to `context`: every `EnvelopeStep` and `StoryStep` finds what
 * it expects, given the ones before it. A change made outside history makes them stale.
 * @internal
 */
export function storedStepsApply(context: WordContext, steps: readonly Step[]): boolean {
  return (
    envelopeStepsHold(context.envelope, steps) && storyStepsApply(context.stories, steps, true)
  );
}

/** What text and other definitions name by an id: an image, a style, a list or its definition. */
interface Definition {
  readonly key: EnvelopeKey;
  readonly path: readonly string[];
  readonly value: unknown;
}

/**
 * Definitions by name (`resources/image1`, `styles/Mine`, `numbering/instances/3`).
 * @internal
 */
export type Definitions = ReadonlyMap<string, Definition>;

/** Parts of the envelope with one value, whose undo goes over what others changed since. */
const MERGED = new Set<EnvelopeKey>(["theme", "defaults"]);

/**
 * Whether undo leaves `key`'s definitions to those who still use them. Styles and lists only in a
 * shared document: one person's undo takes back the uses before the definition.
 */
const isDefinition = (state: EditorState, key: EnvelopeKey): boolean =>
  key === "resources" || ((key === "styles" || key === "numbering") && isShared(state));

const nameOf = ({ key, path }: Pick<Definition, "key" | "path">): string =>
  [key, ...path].join("/");

/**
 * Stored `steps` as they can be done now. Left out: a definition already added or taken away
 * (kept or given back since, `missingDefinitions`), one to add where someone else's has its place
 * (that one is used), and one to take away that is someone else's or that they changed (it
 * stays). A style is not added based on itself. A style, a list, the theme or the defaults
 * changed since by someone else keeps their change: only what is still as these steps left it
 * goes back. A document that was put on a theme stays on it, its fonts with it, once someone
 * else changed that theme. Of a look someone else chose since (`covered`), nothing goes back.
 * @internal
 */
export function applicableSteps(
  state: EditorState,
  steps: readonly Step[],
  covered = false,
): readonly Step[] {
  const context = wordContext(state);
  if (!context) return steps;
  const run = new EnvelopeRun(context.envelope);
  const { theme } = context.envelope;
  const kept =
    covered ||
    steps.some(
      (step) =>
        step instanceof EnvelopeStep &&
        step.key === "theme" &&
        step.after === undefined &&
        !deepEqual(step.before, theme),
    );
  return steps.flatMap((step) => {
    if (!(step instanceof EnvelopeStep)) return [step];
    if (kept && changesLook(step)) return [];
    let next = step;
    const { key, path, before, after } = step;
    const one = (key === "styles" || key === "numbering") && path.length === DEPTH[key];
    const now = run.before(step);
    if (MERGED.has(key)) {
      if (!deepEqual(now, before)) {
        const mine = mergedIn(key, before, now, after);
        if (deepEqual(mine, now)) return [];
        next = step.with(now, mine);
      }
    } else if (one && before !== undefined && after !== undefined && !deepEqual(now, before)) {
      const mine = now === undefined ? now : merge3(before, now, after);
      if (deepEqual(mine, now)) return [];
      next = step.with(now, mine).rebase(run.end());
    } else if (isDefinition(state, key)) {
      if (deepEqual(now, after)) return [];
      if (one && !deepEqual(now, before)) return [];
      if (one) next = step.rebase(run.end());
    }
    run.apply(next);
    return [next];
  });
}

/** The keys that name a style. A border's `style` is no style's id: it names one not there. */
const STYLE_KEYS = ["style", "basedOn", "next", "link", "styleLink", "numStyleLink"];

/** Adds to `used` the names of the definitions that `value`, an object in some JSON, names. */
function addNamed(used: Set<string>, value: unknown): void {
  if (!isObject(value)) return;
  for (const key of STYLE_KEYS)
    if (typeof value[key] === "string") used.add(`styles/${value[key]}`);
  const { attrs, numbering, watermark, abstract } = value;
  if (value.type === "characterStyle" && isObject(attrs)) used.add(`styles/${attrs.id}`);
  if (isObject(numbering)) used.add(`numbering/instances/${numbering.id}`);
  if (typeof abstract === "number") used.add(`numbering/abstracts/${abstract}`);
  for (const key of [value.resource, isObject(watermark) ? watermark.picture : null])
    if (typeof key === "string") used.add(`resources/${key}`);
}

/** `addNamed` for `value` and all in it. */
function addAllNamed(used: Set<string>, value: unknown): void {
  if (typeof value !== "object" || value === null) return;
  addNamed(used, value);
  for (const inner of Object.values(value)) if (inner !== null) addAllNamed(used, inner);
}

const NO_NAMES: ReadonlySet<string> = new Set();
/** Each node's `namesOf`: undo asks for the whole document's, whose blocks are mostly the same. */
const nodeNames = new WeakMap<Node, ReadonlySet<string>>();

/** The names of the definitions that `node`, its marks and all in it name. @internal */
export function namesOf(node: Node): ReadonlySet<string> {
  const known = nodeNames.get(node);
  if (known) return known;
  const used = new Set<string>();
  addAllNamed(used, node.attrs);
  for (const mark of node.marks) {
    if (mark.type.name === "characterStyle") used.add(`styles/${mark.attrs.id}`);
    addAllNamed(used, mark.attrs);
  }
  node.forEach((child) => {
    for (const name of namesOf(child)) used.add(name);
  });
  const names = used.size ? used : NO_NAMES;
  if (!node.isLeaf) nodeNames.set(node, names);
  return names;
}

/** By state: asked for by each command that may add one of Word's styles. */
const stylesNamed = new WeakMap<EditorState, ReadonlySet<string>>();

/**
 * The ids of the styles that the document's text names: every tree's (headers, notes, boxes), its
 * comments' and tracked changes' too, whether the document has them or not.
 * @internal
 */
export function namedStyles(state: EditorState): ReadonlySet<string> {
  const known = stylesNamed.get(state);
  if (known) return known;
  const used = namedIn(wordContext(state)?.envelope.comments ?? []);
  for (const tree of [state.doc, ...otherTrees(state)])
    for (const name of namesOf(tree)) used.add(name);
  const prefix = "styles/";
  const names = new Set(
    [...used].flatMap((n) => (n.startsWith(prefix) ? n.slice(prefix.length) : [])),
  );
  stylesNamed.set(state, names);
  return names;
}

/** The names of the definitions `parts` (anything with a JSON form) name. */
function namedIn(parts: unknown): Set<string> {
  const used = new Set<string>();
  JSON.stringify(parts, (_key, value) => {
    addNamed(used, value);
    // Not written: an image's data can be megabytes.
    return typeof value === "string" ? undefined : value;
  });
  return used;
}

/**
 * The keys of the resources that the pictures and watermarks in `parts` (anything with a JSON
 * form: a document's content, comments, steps) name.
 */
export function usedResources(parts: unknown): Set<string> {
  const prefix = "resources/";
  const names = [...namedIn(parts)].filter((name) => name.startsWith(prefix));
  return new Set(names.map((name) => name.slice(prefix.length)));
}

/** Those of `definitions` in `used`, and what they name among them in turn (a style's base). */
function neededOf(definitions: Definitions, used: Set<string>): Definitions {
  const needed = new Map<string, Definition>();
  for (let found = true; found; ) {
    found = false;
    for (const [name, definition] of definitions) {
      if (needed.has(name) || !used.has(name)) continue;
      needed.set(name, definition);
      addAllNamed(used, definition.value);
      found = true;
    }
  }
  return needed;
}

/**
 * The definitions that `steps` add, change or take away, as `state` has them, else as the steps
 * do.
 * @internal
 */
export function stepDefinitions(state: EditorState, steps: readonly Step[]): Definitions {
  const out = new Map<string, Definition>();
  const envelope = wordContext(state)?.envelope;
  const add = (key: EnvelopeKey, path: readonly string[], value: unknown): void => {
    if (value === undefined) return;
    if (path.length === DEPTH[key]) {
      const now = getIn(envelope?.[key], path);
      out.set(nameOf({ key, path }), { key, path, value: now ?? value });
    } else if (hasIds(value)) for (const x of value) add(key, [...path, String(x.id)], x);
    else if (isObject(value)) for (const k of Object.keys(value)) add(key, [...path, k], value[k]);
  };
  for (const step of steps)
    if (step instanceof EnvelopeStep && isDefinition(state, step.key))
      for (const side of [step.before, step.after]) add(step.key, step.path, side);
  return out;
}

/**
 * Those of `known` the document has no more after `tr`, though its text (every tree, tracked
 * deletions too), a style or a list still needs them: two people's pictures can share one image,
 * their text one style, so whoever takes it away with their own (undo) must leave it for the
 * other's. With `brought`, only what `tr` itself brings: `known` were not needed before it.
 * @internal
 */
export function missingDefinitions(
  state: EditorState,
  tr: Transaction,
  known: Definitions | undefined,
  brought = false,
): Definitions {
  const context = wordContext(state);
  if (!context || !known?.size) return new Map();
  const now = afterEnvelopeSteps(context.envelope, tr.steps);
  const gone = new Map([...known].filter(([, d]) => getIn(now[d.key], d.path) === undefined));
  // The usual case: no tree is walked.
  if (!gone.size) return gone;
  if (brought) return neededOf(gone, namedIn(tr.steps));
  const used = namedIn([
    applyCommentSteps(context.envelope.comments, tr.steps),
    now.controls,
    now.styles,
    now.numbering,
  ]);
  const ids = new Set(context.stories.keys());
  for (const step of tr.steps) if (step instanceof StoryStep) ids.add(step.id);
  for (const tree of [tr.doc, ...[...ids].map((id) => storyAfter(state, tr, id)?.doc)])
    if (tree) for (const name of namesOf(tree)) used.add(name);
  return neededOf(gone, used);
}

/**
 * The names of those of `known` that are styles someone deleted: the text still names them after
 * `tr`, which undo, unlike `deleteStyle`, does not leave.
 * @internal
 */
export function deletedStyles(
  state: EditorState,
  tr: Transaction,
  known: Definitions,
): ReadonlySet<string> {
  const missing = missingDefinitions(state, tr, known);
  return new Set([...missing].flatMap(([name, d]) => (d.key === "styles" ? name : [])));
}

/**
 * `removed`, the definitions taken away that steps kept for later (`kept`: undo's, those not
 * sent) need, after `tr` too: such a step may show its picture or text again
 * (`missingDefinitions`).
 * @internal
 */
export function removedDefinitions(
  state: EditorState,
  tr: Transaction,
  removed: Definitions | undefined,
  kept: unknown,
): Definitions | undefined {
  const context = wordContext(state);
  if (!context) return removed;
  const changed = stepDefinitions(state, tr.steps);
  if (!changed.size) return removed;
  const now = afterEnvelopeSteps(context.envelope, tr.steps);
  const gone = [...changed].filter(([, d]) => getIn(now[d.key], d.path) === undefined);
  if (!gone.length) return removed;
  // A style deleted for good is not given back with the text that names it.
  const deleted = deletedStyles(state, tr, new Map(gone));
  return neededOf(
    new Map([...(removed ?? []), ...gone].filter(([name]) => !deleted.has(name))),
    namedIn([kept, now.styles, now.numbering]),
  );
}

/**
 * Whether `step` changes one of `definitions`.
 * @internal
 */
export const changesDefinition = (step: Step, definitions: Definitions): boolean =>
  step instanceof EnvelopeStep && definitions.has(nameOf(step));

/**
 * Makes `tr` (from `state`) add `definitions` to the document, which has none of them.
 * @internal
 */
export function addDefinitions(
  state: EditorState,
  tr: Transaction,
  definitions: Definitions,
): void {
  const envelope = wordContext(state)?.envelope;
  if (!envelope) return;
  for (const { key, path, value } of definitions.values())
    tr.step(
      new EnvelopeStep(key, undefined, value, path).rebase(afterEnvelopeSteps(envelope, tr.steps)),
    );
}

/**
 * The story as `tr` leaves it (`state`'s, after the story steps `tr` already has).
 * @internal
 */
export function storyAfter(state: EditorState, tr: Transaction, id: string): Story | null {
  let story = wordContext(state)?.stories.get(id) ?? null;
  for (const step of tr.steps) {
    if (step instanceof StoryStep && step.id === id) story = step.after;
    else if (step instanceof StoryEditStep && step.id === id && story)
      story = { ...story, doc: storyEditResult(step, story.doc) ?? story.doc };
  }
  return story;
}

/**
 * What a story's editor knows of the body's: undo, and the trees it allocates ids across.
 * @internal
 */
export interface StoryBody {
  readonly state: EditorState;
  dispatch(tr: Transaction): void;
  run(command: Command): boolean;
  can(command: Command): boolean;
}

/**
 * On the state of a story's editor: the body it belongs to.
 * @internal
 */
export const storyBodyKey = new PluginKey<StoryBody>("storyBody");

/**
 * The body of the story `state` edits; null when `state` is the body's.
 * @internal
 */
export const storyBody = (state: EditorState): StoryBody | null =>
  storyBodyKey.getState(state) ?? null;

/**
 * A state over a story's `doc` for working on it, with `state`'s word context (and `envelope`).
 * @internal
 */
export function storyState(state: EditorState, doc: Node, envelope?: WordEnvelope): EditorState {
  const context = wordContext(state) as WordContext;
  const given = envelope ? { ...context, envelope } : context;
  return EditorState.create({ doc, plugins: [wordPlugin(given.envelope, given)] });
}

/**
 * Every tree of the document but `state`'s own: ids are allocated across them (ADR-0007).
 * @internal
 */
export function otherTrees(state: EditorState): Node[] {
  const trees = [...(wordContext(state)?.stories.values() ?? [])].map((story) => story.doc);
  const body = storyBody(state)?.state.doc;
  return (body ? [body, ...trees] : trees).filter((tree) => tree !== state.doc);
}

/** The trees of `envelope`'s stories, in the editor's `schema`. */
function storyTrees(envelope: WordEnvelope, schema: Schema): Map<string, Story> {
  return new Map(
    Object.entries(envelope.stories ?? {}).map(([id, { content, ...rest }]) => [
      id,
      {
        ...rest,
        doc: parseContent(content, { path: `stories[${JSON.stringify(id)}].content`, schema }),
      },
    ]),
  );
}

/**
 * The plugin that gives commands a v3 document's envelope. Every change of it is a step:
 * comments through `CommentStep`s, stories through `StoryStep`s, the rest through
 * `EnvelopeStep`s (`withEnvelope` makes them), which undo takes back and other editors receive.
 * A transaction whose envelope step no longer finds its `before` is refused. A story's editor is
 * given its body's `context` as it stands.
 * @internal
 */
export function wordPlugin(envelope: WordEnvelope, context?: WordContext): Plugin<WordContext> {
  // Not a secret: only tells documents apart.
  const id = `${Date.now().toString(36)}${Math.random().toString(36).slice(2)}`;
  return new Plugin({
    key,
    filterTransaction: (tr, state) => {
      const current = wordContext(state);
      return (
        !current ||
        (envelopeStepsHold(current.envelope, tr.steps) &&
          stylesEnd(current.envelope, tr.steps) &&
          storyStepsApply(current.stories, tr.steps))
      );
    },
    state: {
      init: (state) =>
        context ?? {
          envelope,
          resolver: new Resolver(envelope),
          stories: storyTrees(envelope, state.schema),
          id,
        },
      apply: (tr, value) => {
        const adopted = tr.getMeta(ADOPT) as WordContext | undefined;
        if (adopted) return adopted;
        const comments = applyCommentSteps(value.envelope.comments, tr.steps);
        const changed = afterEnvelopeSteps(value.envelope, tr.steps);
        let { stories } = value;
        let storiesJSON = value.envelope.stories;
        let trees: Map<string, Story> | undefined;
        let json: Record<string, StoryJSON> | undefined;
        const changedStories = new Set<string>();
        for (const step of tr.steps) {
          let after: Story | null;
          if (step instanceof StoryStep) after = step.after;
          else if (step instanceof StoryEditStep) {
            const story = stories.get(step.id);
            // The filter found it applies; a story removed since takes nothing.
            const doc = story && storyEditResult(step, story.doc);
            if (!story || !doc) continue;
            after = { ...story, doc };
          } else continue;
          // Copied once, at the first step that changes them.
          if (!trees || !json) {
            trees = new Map(stories);
            json = { ...storiesJSON };
            stories = trees;
            storiesJSON = json;
          }
          if (after) {
            trees.set(step.id, after);
            changedStories.add(step.id);
          } else {
            trees.delete(step.id);
            delete json[step.id];
          }
        }
        // Written once each, as the steps leave them: not at every edit of a long story.
        for (const id of changedStories) {
          const story = trees?.get(id);
          if (json && story) json[id] = storyJSON(story);
        }
        if (
          changed === value.envelope &&
          comments === value.envelope.comments &&
          stories === value.stories
        )
          return value;
        const { stories: _stories, ...rest } = changed;
        const next: WordEnvelope = {
          ...rest,
          comments: comments as CommentJSON[],
          ...(storiesJSON && Object.keys(storiesJSON).length ? { stories: storiesJSON } : {}),
        };
        const formatting = tr.steps.some(
          (step) => step instanceof EnvelopeStep && FORMATTING.has(step.key),
        );
        // Comments, stories, the section, settings, controls and resources do not affect it.
        const resolver = formatting ? new Resolver(next) : value.resolver;
        return { envelope: next, resolver, stories, id: value.id };
      },
    },
  });
}

/**
 * Makes `tr` change the document's envelope to `envelope` (styles, numbering…): an
 * `EnvelopeStep` for each entry that differs from what it holds after `tr` so far. Its comments
 * and stories are ignored: those change through their own steps (`setComments`, `StoryStep`).
 */
export function withEnvelope(tr: Transaction, envelope: WordEnvelope): Transaction {
  const from = stateBefore(tr);
  const current = from && wordContext(from)?.envelope;
  if (!current) return tr;
  const now = afterEnvelopeSteps(current, tr.steps);
  for (const key of ENVELOPE_KEYS)
    for (const step of envelopeChanges(key, now[key], envelope[key])) tr.step(step);
  return tr;
}

const ADOPT = "adoptWordContext";

/**
 * Makes `tr` give a story's state the body's context as it now is.
 * @internal
 */
export const withContext = (tr: Transaction, context: WordContext): Transaction =>
  tr.setMeta(ADOPT, context);

/** The envelope and resolver of the v3 document in `state`, or null for a v2 editor. */
export function wordContext(state: EditorState): WordContext | null {
  return key.getState(state) ?? null;
}

/**
 * What the paragraph mark carries alone (`MARK_ATTRS`): a split leaves it on the second
 * paragraph, which keeps the original mark.
 */
const MARK_ONLY = Object.fromEntries(MARK_ATTRS.map((key) => [key, null]));

/** The id of the default paragraph style: the last one marked default, as `Resolver` reads it. */
function defaultParagraphStyle(envelope: WordEnvelope): string | undefined {
  let id: string | undefined;
  for (const style of envelope.styles)
    if (style.type === "paragraph" && style.isDefault) id = style.id;
  return id;
}

/**
 * The attributes of the two paragraphs Enter makes of `paragraph`. The first gets a new mark
 * with the same properties; the second keeps the original mark. At the end of a paragraph whose
 * style names another as the next (a heading: Normal), the second paragraph is in that style,
 * without the first's direct formatting. `before` is null when the first keeps every attribute.
 * @internal
 */
export function splitAttrs(
  context: WordContext,
  paragraph: Node,
  atEnd: boolean,
): { before: Attrs | null; after: Attrs } {
  const attrs = paragraph.attrs;
  const markOnly = Object.keys(MARK_ONLY).some((k) => attrs[k] !== null);
  const before = markOnly ? { ...attrs, ...MARK_ONLY } : null;
  if (!atEnd) return { before, after: attrs };
  const id = (attrs.style as string | null) ?? defaultParagraphStyle(context.envelope);
  const style = context.envelope.styles.find((s) => s.id === id);
  const next = style?.next;
  if (next === undefined || next === id) return { before, after: attrs };
  const mark = Object.fromEntries(Object.keys(MARK_ONLY).map((k) => [k, attrs[k] ?? null]));
  // The new paragraph is in the same content controls.
  return { before, after: { ...mark, controls: attrs.controls, style: next } };
}

/** Run toggles: whether text shows the property, from its resolved formatting. */
const TOGGLES: Record<string, (run: RunFormat) => boolean> = {
  bold: (run) => run.bold,
  italic: (run) => run.italic,
  underline: (run) => run.underline !== null,
  strike: (run) => run.strike,
  doubleStrike: (run) => run.doubleStrike,
  caps: (run) => run.caps,
  smallCaps: (run) => run.smallCaps,
  hidden: (run) => run.hidden,
};

/**
 * Whether `type` is a run property the toggles handle on a v3 document.
 * @internal
 */
export function isWordToggle(context: WordContext | null, type: MarkType): boolean {
  return context !== null && Object.hasOwn(TOGGLES, type.name);
}

/** Whether text with `marks` in `paragraph` shows the toggle `type` (marks included or not). */
function shows(
  context: WordContext,
  paragraph: Node,
  marks: readonly Mark[],
  type: MarkType,
  own = true,
): boolean {
  const { run } = context.resolver.paragraph(paragraph.attrs);
  const json = marks.filter((m) => own || m.type !== type).map((m) => m.toJSON());
  return (TOGGLES[type.name] as (run: RunFormat) => boolean)(context.resolver.run(run, json));
}

/**
 * The direct mark that makes text show the toggle `type` as `on`, given what it shows without
 * one (`inherited`); null when no mark is needed. Bold and italic keep their complex-script twin.
 */
function directMark(type: MarkType, on: boolean, inherited: boolean, existing?: Mark): Mark | null {
  const twin = existing?.attrs.complexScript ?? null;
  const hasTwin = Object.hasOwn(type.spec.attrs ?? {}, "complexScript");
  if (on === inherited)
    return hasTwin && twin !== null ? type.create({ value: null, complexScript: twin }) : null;
  if (type.name === "underline") return type.create({ style: on ? "single" : "none" });
  return type.create(hasTwin ? { value: on, complexScript: twin } : { value: on });
}

/**
 * The inline nodes a toggle formats in a range (not markers: nothing to format), and those it
 * judges: text nodes, or every one when there is none.
 */
function inlineIn(state: EditorState, from: number, to: number, type: MarkType) {
  const found: { node: Node; pos: number; parent: Node }[] = [];
  state.doc.nodesBetween(from, to, (node, pos, parent) => {
    if (!node.isInline || !parent?.type.allowsMarkType(type)) return undefined;
    if (MARKERS.has(node.type.name)) return false;
    found.push({ node, pos, parent });
    return false;
  });
  const text = found.filter((f) => f.node.isText);
  return text.length ? { all: found, judged: text } : { all: found, judged: found };
}

/**
 * Whether all the selected text (or the text typed at a caret) shows the toggle `type`.
 * @internal
 */
export function wordToggleActive(
  context: WordContext,
  state: EditorState,
  type: MarkType,
  caretMarks: readonly Mark[] | null,
): boolean {
  const { selection } = state;
  if (caretMarks) return shows(context, selection.$from.parent, caretMarks, type);
  const judged = selection.ranges.flatMap((r) => inlineIn(state, r.from, r.to, type).judged);
  return judged.length > 0 && judged.every((f) => shows(context, f.parent, f.node.marks, type));
}

/**
 * The stored marks for a toggle at a caret: what makes the next typed text show the opposite of
 * what text typed there would show now.
 * @internal
 */
export function toggledCaretMarks(
  context: WordContext,
  paragraph: Node,
  marks: readonly Mark[],
  type: MarkType,
): readonly Mark[] {
  const on = !shows(context, paragraph, marks, type);
  const existing = type.isInSet(marks);
  const rest = existing ? existing.removeFromSet(marks) : marks;
  const mark = directMark(type, on, shows(context, paragraph, marks, type, false), existing);
  return mark ? mark.addToSet(rest) : rest;
}

/**
 * The mark changes that make every inline node in `from..to` show the toggle `type` as `on`:
 * per node, a direct mark where its style does not already give that, none where it does.
 * @internal
 */
export function toggleRanges(
  context: WordContext,
  state: EditorState,
  from: number,
  to: number,
  type: MarkType,
  on: boolean,
): { from: number; to: number; mark: Mark | null }[] {
  return inlineIn(state, from, to, type).all.map(({ node, pos, parent }) => ({
    from: Math.max(from, pos),
    to: Math.min(to, pos + node.nodeSize),
    mark: directMark(
      type,
      on,
      shows(context, parent, node.marks, type, false),
      type.isInSet(node.marks),
    ),
  }));
}

/** Zero-width markers: nothing to see, so the caret and deletion step over them. */
const MARKERS = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "controlStart",
  "controlEnd",
  // A field's parts and a note's own number: deleting one alone would break what it belongs to.
  "fieldStart",
  "fieldCode",
  "fieldSeparator",
  "fieldEnd",
  "noteMark",
  // A comment's reference mark: deleting it would take the comment's anchor.
  "commentReference",
]);

/**
 * Whether `node` is an invisible marker of a v3 document.
 * @internal
 */
export function isMarker(context: WordContext | null, node: Node | null | undefined): boolean {
  return context !== null && !!node && MARKERS.has(node.type.name);
}

const OPAQUE = new Set([
  "opaqueInline",
  "opaqueBlock",
  "foreignInline",
  "foreignBlock",
  // An equation (35.5) is selected before it is deleted, as Word's.
  "equation",
]);

/**
 * Opaque content (and foreign nodes, ADR-0008): deleted only once selected, as Word selects a field before deleting it.
 * @internal
 */
export function isOpaque(context: WordContext | null, node: Node | null | undefined): boolean {
  return context !== null && !!node && OPAQUE.has(node.type.name);
}

/**
 * A node selection of the node at `pos`, or a text selection when it cannot be selected.
 * @internal
 */
export function selectionAt(state: EditorState, pos: number): NodeSelection | TextSelection {
  const node = state.doc.nodeAt(pos);
  return node && NodeSelection.isSelectable(node)
    ? NodeSelection.create(state.doc, pos)
    : TextSelection.create(state.doc, pos);
}
