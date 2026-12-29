/**
 * Editing a story (ADR-0007): a header, footer or note has an `EditorState` of its own (selection,
 * stored marks, tracking) but no history. **The body goes first:** a story's transaction is
 * computed without being kept, the body receives it as a `StoryStep`, and the story takes the new
 * state only if the body then holds its tree. A `StoryStep` arriving from the body (undo, another
 * editor of the story) replaces the state's document.
 */
import { FoliDocumentError, type Node } from "../model/index.js";
import type { StoryJSON } from "../v3/document.js";
import { storyRules } from "../v3/document.js";
import { changeName } from "./change.js";
import type { Editor, EditorListener } from "./editor.js";
import { closeHistory, joinHistory, type StoryEdit, storyEdit } from "./history.js";
import { Selection, type SelectionJSON } from "./selection.js";
import { EditorState, Plugin, type Transaction } from "./state.js";
import {
  maxRevisionIn,
  revisionFloor,
  type TrackState,
  trackState,
  trackTransaction,
  untracked,
  withTrackState,
} from "./track.js";
import {
  afterEnvelopeSteps,
  CommentStep,
  EnvelopeStep,
  type Story,
  type StoryBody,
  StoryEditStep,
  StoryStep,
  storyBody,
  storyBodyKey,
  type WordContext,
  withContext,
  wordContext,
} from "./word.js";

/**
 * Calls a listener; one that throws is reported (`console.error`) and the others still run.
 * @internal
 */
export function callListener(
  listener: EditorListener,
  state: EditorState,
  transactions: readonly Transaction[],
): void {
  try {
    listener(state, transactions);
  } catch (error) {
    console.error("Foli: an editor listener failed", error);
  }
}

/**
 * What a story's editor needs of the body's.
 * @internal
 */
export interface StoryHost extends StoryBody {
  /** The plugins of a story's state (keymaps, tracking, the word context). */
  plugins(context: WordContext, track: TrackState | null): Plugin[];
}

/** Puts on `bodyTr` what `transactions` did to story `id`, from `before` to `next`. */
function carryStoryChange(
  bodyTr: Transaction,
  bodyContext: WordContext,
  id: string,
  before: EditorState,
  next: EditorState,
  transactions: readonly Transaction[],
): { after: Story; patched: boolean } {
  const story = bodyContext.stories.get(id) as Story;
  let after = story;
  if (next.doc !== before.doc) {
    after = { ...story, doc: next.doc };
    // The story's own steps (22.4): another editor's edit of the story maps over them.
    const steps = transactions.flatMap((t) =>
      t.steps.filter((s) => !(s instanceof CommentStep || s instanceof EnvelopeStep)),
    );
    bodyTr.step(
      new StoryEditStep(
        id,
        steps,
        before.selection.toJSON(),
        next.selection.toJSON(),
        before.doc,
        next.doc,
      ),
    );
  }
  let patched = false;
  // What belongs to the document, not to the story (comments, the envelope): the body takes it.
  for (const t of transactions)
    for (const step of t.steps)
      if (step instanceof CommentStep) bodyTr.step(step);
      else if (step instanceof EnvelopeStep) {
        // Made from the story's copy, which may be behind what `bodyTr` holds (several trees).
        bodyTr.step(step.rebase(afterEnvelopeSteps(bodyContext.envelope, bodyTr.steps)));
        patched = true;
      }
  return { after, patched };
}

/**
 * What changes one tree of the document: its id (null: the body) and the edit.
 * @internal
 */
export type TreeEdits = ReadonlyMap<string | null, (tr: Transaction) => void>;

/**
 * Edits several trees as one transaction of the body, so one undo step. `tracked`: as tracked
 * changes when tracking is on. Returns the trees whose edit was refused; the others are made.
 * @internal
 */
export function editTrees(
  editor: Editor,
  edits: TreeEdits,
  { tracked }: { tracked: boolean },
): Set<string | null> {
  const host = storyBody(editor.state) ?? editor;
  const state = host.state;
  const context = wordContext(state) as WordContext;
  const failed = new Set<string | null>();
  const keep = (tr: Transaction) => (tracked ? trackTransaction(state, tr) : tr);
  let out = state.tr;
  const bodyEdit = edits.get(null);
  if (bodyEdit) {
    bodyEdit(out);
    const made = keep(out);
    if (made) out = made;
    else {
      failed.add(null);
      out = state.tr;
    }
  }
  let floor = tracked ? maxRevisionIn(out.doc) + 1 : 0;
  for (const [id, edit] of edits) {
    if (id === null) continue;
    const story = editor.story(id);
    if (!story) {
      failed.add(id);
      continue;
    }
    const before = story.state;
    const tr = before.tr;
    edit(tr);
    if (!tr.docChanged) continue;
    const made = tracked
      ? trackTransaction(before, tr.setMeta(revisionFloor, floor))
      : tr.setMeta(untracked, true);
    const result = made ? before.applyTransaction(made) : null;
    if (!result?.transactions.length) {
      failed.add(id);
      continue;
    }
    carryStoryChange(out, context, id, before, result.state, result.transactions);
    if (tracked) floor = Math.max(floor, maxRevisionIn(result.state.doc) + 1);
  }
  if (!out.docChanged) return failed;
  host.dispatch(out.setMeta(untracked, true).setMeta(closeHistory, true));
  // Refused by the body's filters: nothing happened, in any tree.
  if (wordContext(host.state) === context && host.state.doc === state.doc)
    for (const id of edits.keys()) failed.add(id);
  return failed;
}

/** @internal */
export type StoryListener = (state: EditorState, transactions: readonly Transaction[]) => void;

/** Where the body's plugins start in a story's (after `storyBodyKey`'s and the filter). */
const OWN_AT = 2;

/**
 * A story's editing state, kept in step with the body.
 * @internal
 */
export class StoryEditing {
  state: EditorState;
  /** Set while the story's own transaction goes through the body. */
  private own = false;
  /** Whether the story still exists: a removed one takes no more changes. */
  alive = true;
  readonly listeners = new Set<StoryListener>();

  constructor(
    readonly id: string,
    private readonly host: StoryHost,
  ) {
    const doc = this.tree()?.doc as Node;
    this.state = this.create(doc);
  }

  private tree(): Story | undefined {
    return wordContext(this.host.state)?.stories.get(this.id);
  }

  private create(doc: Node): EditorState {
    const { host, id } = this;
    const context = wordContext(host.state) as WordContext;
    const kind = context.stories.get(id)?.kind as StoryJSON["kind"];
    return EditorState.create({
      doc,
      selection: Selection.atStart(doc),
      plugins: [
        new Plugin<StoryBody>({
          key: storyBodyKey,
          state: { init: () => host, apply: () => host },
        }),
        // What a story may not hold (a section break, a comment) is never put in it.
        new Plugin({
          filterTransaction(tr) {
            if (!tr.docChanged) return true;
            try {
              storyRules(tr.doc, kind, "story");
              return true;
            } catch (error) {
              if (error instanceof FoliDocumentError) return false;
              throw error;
            }
          },
        }),
        ...host.plugins(context, trackState(host.state)),
      ],
    });
  }

  /** Its plugins, the body's own (after the two of the story's here) swapped by `swap`. */
  reconfigure(swap: (plugins: readonly Plugin[], at: number) => readonly Plugin[]): void {
    this.state = this.state.reconfigure(swap(this.state.plugins, OWN_AT));
    this.notify([]);
  }

  private notify(transactions: readonly Transaction[]): void {
    for (const listener of this.listeners) callListener(listener, this.state, transactions);
  }

  /** `state` with the body's context and tracking; its plugins keep their state. */
  private current(state: EditorState): EditorState {
    const context = wordContext(this.host.state) as WordContext;
    const track = trackState(this.host.state);
    if (wordContext(state) === context && trackState(state) === track) return state;
    const tr = withContext(state.tr, context);
    if (track) withTrackState(tr, track);
    return state.apply(tr);
  }

  dispatch = (tr: Transaction): void => {
    if (!this.alive) return;
    const { state: before } = this;
    const tracked = trackTransaction(before, tr);
    if (!tracked) return;
    const result = before.applyTransaction(tracked);
    const all = result.transactions;
    if (!all.length) return;
    // An appended change that closes history (AutoFormat's) is the body's undo step of its own.
    const cut = all.findIndex((t, i) => i > 0 && t.getMeta(closeHistory));
    if (cut > 0) {
      let middle = before;
      for (const t of all.slice(0, cut)) middle = middle.applyAlone(t);
      if (!this.carry(before, middle, all.slice(0, cut), tracked)) return;
      if (!this.carry(middle, result.state, all.slice(cut), all[cut] as Transaction)) {
        // The body took the typing, not what was appended: the story follows the body.
        this.state = this.current(middle);
        this.notify(all.slice(0, cut));
        return;
      }
    } else if (!this.carry(before, result.state, all, tracked)) return;
    this.state = this.current(result.state);
    this.notify(all);
  };

  /**
   * The story's change from `before` to `next` (by `transactions`, `tracked` first) as one body
   * transaction; false when the body refused it (the story then stays as it was).
   */
  private carry(
    before: EditorState,
    next: EditorState,
    transactions: readonly Transaction[],
    tracked: Transaction,
  ): boolean {
    const { host, id } = this;
    const bodyState = host.state;
    const bodyContext = wordContext(bodyState) as WordContext;
    const story = bodyContext.stories.get(id) as Story;
    const bodyTr = bodyState.tr;
    const { after, patched } = carryStoryChange(
      bodyTr,
      bodyContext,
      id,
      before,
      next,
      transactions,
    );
    const track = trackState(next);
    const trackChanged = !!track && track !== trackState(before);
    if (trackChanged) withTrackState(bodyTr, track);
    if (bodyTr.steps.length || patched || trackChanged) {
      bodyTr.setMeta(untracked, true);
      bodyTr.setMeta(storyEdit, { id, tr: tracked } satisfies StoryEdit);
      bodyTr.time = tracked.time;
      if (!tracked.addToHistory) bodyTr.setMeta("addToHistory", false);
      if (tracked.getMeta(closeHistory)) bodyTr.setMeta(closeHistory, true);
      if (tracked.getMeta(joinHistory)) bodyTr.setMeta(joinHistory, true);
      if (tracked.getMeta(changeName)) bodyTr.setMeta(changeName, tracked.getMeta(changeName));
      this.own = true;
      try {
        host.dispatch(bodyTr);
      } finally {
        this.own = false;
      }
      // Refused by the body: the story stays as it was.
      if (after !== story && wordContext(host.state)?.stories.get(id)?.doc !== after.doc)
        return false;
    }
    return true;
  }

  /** After a change of the body. */
  sync(transactions: readonly Transaction[]): void {
    if (this.own) return;
    const tree = this.tree();
    if (!tree) {
      this.retire();
      return;
    }
    const { state } = this;
    // The selection the change gives (undo, redo), else this one mapped through it (another
    // editor's edit of the story).
    let json = state.selection.toJSON();
    for (const tr of transactions) {
      let given: SelectionJSON | null = null;
      for (const step of tr.steps)
        if ((step instanceof StoryStep || step instanceof StoryEditStep) && step.id === this.id)
          given = step.selectionAfter;
      if (given) json = given;
      else {
        const mapping = tr.mapping.storyMapping(this.id);
        json = { ...json, anchor: mapping.map(json.anchor), head: mapping.map(json.head) };
      }
    }
    if (tree.doc !== state.doc) {
      this.state = this.current(state.withDocument(tree.doc, Selection.fromJSON(tree.doc, json)));
      this.notify([]);
      return;
    }
    const current = this.current(state);
    if (current === state) return;
    this.state = current;
    this.notify([]);
  }

  retire(): void {
    this.alive = false;
  }
}
