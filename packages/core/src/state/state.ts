import {
  Fragment,
  type Mark,
  type Node,
  type NodeType,
  type Schema,
  Slice,
} from "../model/index.js";
import type { Step } from "../transform/steps.js";
import { Transform, TransformError } from "../transform/transform.js";
import { keepLastMark } from "./mark.js";
import { AllSelection, NodeSelection, Selection, TextSelection } from "./selection.js";

/**
 * A command: checks whether it applies to `state` and, given `dispatch`, performs it.
 * Calling without `dispatch` is a dry run (e.g. to enable or disable a toolbar button).
 */
export type Command = (state: EditorState, dispatch?: (tr: Transaction) => void) => boolean;

export class PluginKey<T> {
  constructor(readonly name: string) {}

  getState(state: EditorState): T | undefined {
    return state.pluginState(this);
  }
}

export interface PluginSpec<T> {
  key?: PluginKey<T>;
  /** A state field kept alongside the document. */
  state?: {
    init(state: EditorState): T;
    apply(tr: Transaction, value: T, oldState: EditorState, newState: EditorState): T;
  };
  /** Return false to drop a transaction. */
  filterTransaction?(tr: Transaction, state: EditorState): boolean;
  /** Runs after transactions are applied; may return a follow-up transaction. */
  appendTransaction?(
    transactions: readonly Transaction[],
    oldState: EditorState,
    newState: EditorState,
  ): Transaction | null | undefined;
  /**
   * Key name (e.g. "Mod-b", "Shift-Enter") → command. The view normalizes key events to these
   * names. A user plugin's keymap runs before the built-in ones, so it can take any key that is
   * not reserved (`docs/keyboard.md`).
   */
  keymap?: Readonly<Record<string, Command>>;
  /**
   * Named command factories: `editor.commands.<name>(...args)` runs `factory(...args)`. Typed by
   * augmenting `FoliCommands`. A name taken twice, or by a built-in command, throws in
   * `createEditor`.
   */
  commands?: Readonly<Record<string, (...args: never[]) => Command>>;
}

/** A plugin: state, transaction hooks, keys and commands. Built-in features use the same API. */
export class Plugin<T = unknown> {
  readonly key: PluginKey<T>;

  constructor(readonly spec: PluginSpec<T>) {
    this.key = spec.key ?? new PluginKey<T>("plugin");
  }
}

/**
 * Set this meta (true) on a transaction of steps another editor made, received as they are
 * (collaboration, ADR-0012): it is kept out of history and tracking, the filters let it through
 * (the sender's checks held; the authority applied it with its own) and the plugins that append
 * transactions add nothing (the sender already sent what they appended).
 */
export const remote = "remote";

/**
 * Whether `tr` is received (`remote`), or appended to a received one: a plugin that appends
 * transactions appends nothing to these (the sender's plugin already did).
 */
export const isRemote = (tr: Transaction): boolean =>
  tr.getMeta(remote) === true ||
  (tr.getMeta("appendedTransaction") as Transaction | undefined)?.getMeta(remote) === true;

/** The state each transaction started from (not a member: the class is public API). */
const origins = new WeakMap<Transaction, EditorState>();
/** @internal The state `tr` was made from. */
export const stateBefore = (tr: Transaction): EditorState | undefined => origins.get(tr);

/**
 * A transform created from a state: tracks the selection (mapped through every step), stored
 * marks and metadata. Metadata `addToHistory: false` keeps a change out of undo history.
 */
export class Transaction extends Transform {
  /** Creation time in ms; history groups changes by it. Writable for tests. */
  time = Date.now();
  storedMarks: readonly Mark[] | null;
  private currentSelection: Selection;
  private selectionStep = 0;
  private storedMarksSet = false;
  private readonly meta = new Map<unknown, unknown>();

  constructor(state: EditorState) {
    super(state.doc);
    origins.set(this, state);
    this.currentSelection = state.selection;
    this.storedMarks = state.storedMarks;
  }

  get selection(): Selection {
    // Mapped lazily: only through the steps added since it was last read or set.
    const pending = this.steps.length;
    if (this.selectionStep !== pending) {
      const since = this.mapping.slice(this.selectionStep);
      this.currentSelection = this.currentSelection.map(this.doc, since);
      this.selectionStep = pending;
    }
    return this.currentSelection;
  }

  setSelection(selection: Selection): this {
    if (selection.$anchor.doc !== this.doc) {
      throw new RangeError("Selection is not in this document");
    }
    // Marks toggled at a caret are for what is typed there: they do not follow the selection.
    const moved = !selection.eq(this.selection);
    if (moved && !this.storedMarksSet) this.storedMarks = null;
    this.currentSelection = selection;
    this.selectionStep = this.steps.length;
    return this;
  }

  setStoredMarks(marks: readonly Mark[] | null): this {
    this.storedMarks = marks;
    this.storedMarksSet = true;
    return this;
  }

  protected override addStep(step: Step, doc: Node): void {
    super.addStep(step, doc);
    if (!this.storedMarksSet) this.storedMarks = null;
  }

  setMeta(key: unknown, value: unknown): this {
    this.meta.set(key, value);
    return this;
  }

  getMeta(key: unknown): unknown {
    return this.meta.get(key);
  }

  /** @internal Takes `other`'s metadata and time: a transaction rebuilt from it (tracking). */
  copyMeta(other: Transaction): this {
    for (const [key, value] of other.meta) this.meta.set(key, value);
    this.time = other.time;
    return this;
  }

  /** False with the `addToHistory: false` meta, and for a received (`remote`) transaction. */
  get addToHistory(): boolean {
    return this.meta.get("addToHistory") !== false && this.meta.get(remote) !== true;
  }

  /** Deletes the selection; deleting everything leaves one empty default textblock. */
  deleteSelection(): this {
    const selection = this.selection;
    if (selection.empty) return this;
    if (selection instanceof AllSelection) {
      const type = defaultTextblockType(this.doc.type.schema);
      const only = this.doc.childCount === 1 ? this.doc.firstChild : null;
      // Already a single empty default block: nothing to delete (and nothing to record).
      if (!(only?.type === type && only.content.size === 0)) {
        this.replace(0, this.doc.content.size, new Slice(Fragment.from(type.create()), 0, 0));
      }
      return this.setSelection(Selection.atStart(this.doc));
    }
    const start = this.steps.length;
    const { $from } = selection;
    const index = $from.index();
    if (selection instanceof NodeSelection && !$from.parent.canReplace(index, index + 1)) {
      // The parent cannot lose its only (or a required) child: leave an empty default block.
      const type = $from.parent.contentMatchAt(index).defaultType;
      if (!type?.isTextblock) throw new TransformError("The selected node cannot be deleted");
      this.replace(selection.from, selection.to, new Slice(Fragment.from(type.create()), 0, 0));
      return this.setSelection(TextSelection.create(this.doc, selection.from + 1));
    }
    // Across paragraphs: the merged one ends with the last one's mark (schema v3: its section).
    const { $to } = selection;
    const last =
      $from.depth > 0 &&
      $from.parent !== $to.parent &&
      $from.parent.isTextblock &&
      $to.parent.isTextblock
        ? $to.parent
        : null;
    this.delete(selection.from, selection.to);
    if (last) keepLastMark(this, $from.before(), last, $to.parentOffset);
    const caret = this.mapping.slice(start).map(selection.from, -1);
    return this.setSelection(TextSelection.create(this.doc, caret));
  }

  /** Replaces the selection with a slice and puts the caret after it. */
  replaceSelection(slice: Slice): this {
    this.deleteSelection();
    const from = this.selection.from;
    const start = this.steps.length;
    this.replace(from, from, slice);
    const end = this.mapping.slice(start).map(from, 1);
    return this.setSelection(Selection.near(this.doc.resolve(end), -1));
  }
}

/**
 * The first textblock type of the schema (the "normal paragraph").
 * @internal
 */
export function defaultTextblockType(schema: Schema): NodeType {
  const type = Object.values(schema.nodes).find((t) => t.isTextblock);
  if (!type) throw new RangeError("Schema has no textblock type");
  return type;
}

export interface EditorStateConfig {
  doc: Node;
  selection?: Selection;
  storedMarks?: readonly Mark[] | null;
  plugins?: readonly Plugin[];
}

/** An immutable editor state: document, selection, stored marks and plugin state fields. */
export class EditorState {
  private constructor(
    readonly doc: Node,
    readonly selection: Selection,
    /** Marks to apply to the next typed text (set by toggling a mark at a caret). */
    readonly storedMarks: readonly Mark[] | null,
    readonly plugins: readonly Plugin[],
    private readonly fields: Map<Plugin, unknown>,
  ) {}

  static create(config: EditorStateConfig): EditorState {
    const state = new EditorState(
      config.doc,
      config.selection ?? Selection.atStart(config.doc),
      config.storedMarks ?? null,
      config.plugins ?? [],
      new Map(),
    );
    for (const plugin of state.plugins) {
      if (plugin.spec.state) state.fields.set(plugin, plugin.spec.state.init(state));
    }
    return state;
  }

  get schema(): Schema {
    return this.doc.type.schema;
  }

  get tr(): Transaction {
    return new Transaction(this);
  }

  pluginState<T>(key: PluginKey<T>): T | undefined {
    const plugin = this.plugins.find((p) => p.key === key);
    return plugin ? (this.fields.get(plugin) as T) : undefined;
  }

  apply(tr: Transaction): EditorState {
    return this.applyTransaction(tr).state;
  }

  /**
   * This state with `plugins` instead of its own: the document and selection stay, a plugin in
   * both lists (the same instance) keeps its state, a new one starts from `init` on this state,
   * one left out is dropped.
   */
  reconfigure(plugins: readonly Plugin[]): EditorState {
    const fields = new Map<Plugin, unknown>();
    const next = new EditorState(this.doc, this.selection, this.storedMarks, plugins, fields);
    for (const plugin of plugins) {
      const field = plugin.spec.state;
      if (field)
        fields.set(plugin, this.fields.has(plugin) ? this.fields.get(plugin) : field.init(next));
    }
    return next;
  }

  /** @internal This state over another tree (a story's, after undo): plugin states stay. */
  withDocument(doc: Node, selection: Selection): EditorState {
    return new EditorState(doc, selection, null, this.plugins, new Map(this.fields));
  }

  /** Applies `root` plus any transactions plugins append; returns all that were applied. */
  applyTransaction(root: Transaction): { state: EditorState; transactions: Transaction[] } {
    if (!this.passesFilters(root)) return { state: this, transactions: [] };
    const transactions = [root];
    let state = this.applyInner(root);
    // Per plugin: how many of the transactions it has been shown, and the state before the rest.
    const shown = this.plugins.map(() => ({ count: 0, before: this as EditorState }));
    for (let round = 0, appended = true; appended; round++) {
      // A plugin that appends on every round would otherwise hang the editor.
      if (round > 100) throw new RangeError("appendTransaction did not settle after 100 rounds");
      appended = false;
      for (let i = 0; i < this.plugins.length; i++) {
        const append = this.plugins[i]?.spec.appendTransaction;
        const seen = shown[i];
        if (!append || !seen) continue;
        const fresh = transactions.slice(seen.count);
        const tr = fresh.length ? append(fresh, seen.before, state) : null;
        if (tr && state.passesFilters(tr, i)) {
          tr.setMeta("appendedTransaction", root);
          transactions.push(tr);
          state = state.applyInner(tr);
          appended = true;
        }
        seen.count = transactions.length;
        seen.before = state;
      }
    }
    return { state, transactions };
  }

  private passesFilters(tr: Transaction, skip = -1): boolean {
    // Every plugin's filter but the one at `skip` (which appended `tr`) must let it through.
    for (let i = 0; i < this.plugins.length; i++) {
      if (i !== skip && this.plugins[i]?.spec.filterTransaction?.(tr, this) === false) return false;
    }
    return true;
  }

  /** @internal `tr` applied without what plugins append (one of `applyTransaction`'s steps). */
  applyAlone(tr: Transaction): EditorState {
    return this.applyInner(tr);
  }

  private applyInner(tr: Transaction): EditorState {
    if (tr.before !== this.doc) throw new RangeError("Transaction was not created from this state");
    const fields = new Map<Plugin, unknown>();
    const next = new EditorState(tr.doc, tr.selection, tr.storedMarks, this.plugins, fields);
    // Fields are computed in plugin order; a field's `apply` sees the new state as it fills.
    for (const plugin of this.plugins) {
      const field = plugin.spec.state;
      if (field) fields.set(plugin, field.apply(tr, this.fields.get(plugin), this, next));
    }
    return next;
  }
}
