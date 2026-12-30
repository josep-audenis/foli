/**
 * The collaboration client (22.7, ADR-0012). An authority orders every step; this plugin keeps
 * the steps this editor made that the authority has not confirmed yet, gives them to send
 * (`sendableSteps`), and applies what the authority broadcasts (`receiveTransaction`): its own
 * steps confirmed, everyone else's applied with its unconfirmed steps taken back first and
 * applied again over them (mapped, with mirrored maps, so positions inside them come back).
 * Headless: the app moves the messages.
 */
import { deepEqual } from "../model/attrs.js";
import type { Node } from "../model/index.js";
import { recognized } from "../transform/rearrange.js";
import type { Mappable } from "../transform/stepmap.js";
import { AddMarkStep, RemoveMarkStep, Step, type StepJSON } from "../transform/steps.js";
import type { CommentJSON } from "../v3/document.js";
import { collabKey, idSlot } from "./ids.js";
import type { SelectionJSON } from "./selection.js";
import { type EditorState, isRemote, Plugin, remote, type Transaction } from "./state.js";
import {
  addDefinitions,
  afterEnvelopeSteps,
  applyCommentSteps,
  CommentStep,
  changesDefinition,
  changesLook,
  coversLook,
  type Definitions,
  deletedStyles,
  EnvelopeStep,
  lookChanged,
  lookParts,
  missingDefinitions,
  recognizedStoryEdit,
  remadeChanges,
  removedDefinitions,
  removedPlaces,
  StoryEditStep,
  StoryStep,
  stepDefinitions,
  storyStepsApply,
  type WordEnvelope,
  wordContext,
} from "./word.js";

export interface CollabOptions {
  /** The authority's version the document was loaded at. Default 0. */
  version?: number;
  /**
   * Who this editor is to the authority: unique among the live clients of one document. A small
   * integer also gives the editor's new ids their own class (ADR-0012); a string is hashed.
   */
  clientID: string | number;
}

/** A step not confirmed yet, and its inverse on the document it was applied to. */
interface Unconfirmed {
  readonly step: Step;
  /** What takes it back, in order: one step, or several for a mark step (below). */
  readonly inverted: readonly Step[];
}

interface CollabState {
  readonly slot: number;
  /** The highest number a list has had here (`listNumber`). */
  readonly lists?: number | undefined;
  readonly version: number;
  readonly clientID: string | number;
  readonly unconfirmed: readonly Unconfirmed[];
  /**
   * @internal The images, styles and lists others took away that an unconfirmed step needs
   * (`removedDefinitions`).
   */
  readonly removed?: Definitions | undefined;
  /** The others' presence, their selections mapped through every change since. */
  readonly peers: ReadonlyMap<string | number, Presence>;
  /** Presence sent from a version this editor has not reached yet, shown once it does. */
  readonly early: ReadonlyMap<string | number, PresenceMessage>;
}

/** Another client as this editor shows it (22.9): who, in what colour, where. */
export interface Presence {
  readonly clientID: string | number;
  readonly name: string;
  /** `#rgb` or `#rrggbb`. */
  readonly color: string;
  /** In this editor's document; null: nowhere (not editing the body). */
  readonly selection: SelectionJSON | null;
}

/** What a client sends the others about itself: its selection at the authority's `version`. */
export interface PresenceMessage extends Presence {
  readonly version: number;
}

/** On a transaction: a peer's presence set, or removed (its id). */
const PRESENCE = "collabPresence";

/** Steps to send: from `version` (the authority's last this editor has), made by `clientID`. */
export interface SendableSteps {
  readonly version: number;
  readonly steps: readonly Step[];
  readonly clientID: string | number;
}

/**
 * The steps that take `step` back on the document it made of `before`. A mark step's own inverse
 * is exact only on the document `Transform.addMark` built it for; mapped onto another (a mark of
 * the same type with other attributes there, which it replaced), it is not: there, the marks each
 * inline node lost are added back and those it gained removed, node by node (mark steps move no
 * position, so these map like the step).
 */
function inverseOf(
  step: Step,
  before: Node,
  comments: readonly CommentJSON[],
  place: number | undefined,
): Step[] {
  // A comment removed goes back where it was in the list, not where it was first added.
  if (step instanceof CommentStep && step.previous && !step.comment) {
    const at = comments.findIndex((c) => c.id === step.id);
    return [new CommentStep(step.id, step.previous, null, at < 0 ? step.index : at)];
  }
  // A style or list too: this editor's lists stay in the authority's order.
  if (step instanceof EnvelopeStep && place !== undefined) return [step.invert(before, place)];
  const inverted = step.invert(before);
  if (!(step instanceof AddMarkStep || step instanceof RemoveMarkStep)) return [inverted];
  const after = step.apply(before).doc;
  if (!after || inverted.apply(after).doc?.eq(before)) return [inverted];
  const removes: Step[] = [];
  const adds: Step[] = [];
  before.nodesBetween(step.from, step.to, (node, pos) => {
    if (!node.isInline) return true;
    const from = Math.max(pos, step.from);
    const to = Math.min(pos + node.nodeSize, step.to);
    // At `from`, not `pos`: a node starting before the step has its old marks at `pos` in
    // `after` too, and read there no mark would be taken back from its part in the step.
    const now = after.nodeAt(from);
    if (!now || from >= to) return false;
    for (const mark of now.marks)
      if (!mark.isInSet(node.marks)) removes.push(new RemoveMarkStep(from, to, mark));
    for (const mark of node.marks)
      if (!mark.isInSet(now.marks)) adds.push(new AddMarkStep(from, to, mark));
    return false;
  });
  return [...removes, ...adds];
}

/**
 * The inverse of each step of `tr`, in order (each against the document it was applied to, and
 * the comments and styles as the steps before it left them, from `envelope`).
 */
function inversesOf(
  steps: readonly Step[],
  docBefore: (index: number) => Node,
  envelope: WordEnvelope | undefined,
): Unconfirmed[] {
  let list: readonly CommentJSON[] = envelope?.comments ?? [];
  const places = envelope ? removedPlaces(envelope, steps) : [];
  return steps.map((step, i) => {
    const inverted = inverseOf(step, docBefore(i), list, places[i]);
    list = applyCommentSteps(list, [step]);
    return { step, inverted };
  });
}

/** The highest number of `lists` and of the lists that `steps` change. */
function highestList(lists: number | undefined, steps: readonly Step[]): number | undefined {
  let highest = lists;
  for (const step of steps) {
    if (!(step instanceof EnvelopeStep) || step.key !== "numbering") continue;
    const id = Number(step.path[1]);
    if (Number.isSafeInteger(id)) highest = Math.max(highest ?? 0, id);
  }
  return highest;
}

/**
 * The collaboration plugin: give it to `createEditor` (`plugins`) with the version the document
 * was loaded at and this editor's client id.
 */
export function collab({ version = 0, clientID }: CollabOptions): Plugin<CollabState> {
  return new Plugin<CollabState>({
    key: collabKey as never,
    state: {
      init: () => ({
        slot: idSlot(clientID),
        version,
        clientID,
        unconfirmed: [],
        peers: new Map(),
        early: new Map(),
      }),
      apply(tr, value, before) {
        let { peers, early } = value;
        if (tr.docChanged) peers = mapPeers(peers, tr.mapping, tr.doc.content.size);
        const change = tr.getMeta(PRESENCE) as
          | Presence
          | PresenceMessage
          | string
          | number
          | undefined;
        if (change !== undefined) {
          const next = new Map(peers);
          const later = new Map(early);
          if (typeof change !== "object") {
            next.delete(change);
            later.delete(change);
          } else if ("version" in change) later.set(change.clientID, change);
          else {
            next.set(change.clientID, change);
            later.delete(change.clientID);
          }
          peers = next;
          early = later;
        }
        const own = tr.getMeta(collabKey) as CollabState | undefined;
        if (own) {
          // Presence from the version now reached: shown, over this editor's unconfirmed steps.
          // A version reached or passed (a broadcast moves it by its steps); one passed is
          // from before what this editor now has: shown at its positions, as near as they go.
          const ready = [...early.values()].filter((m) => m.version <= own.version);
          if (ready.length) {
            const next = new Map(peers);
            const later = new Map(early);
            for (const m of ready) {
              next.set(m.clientID, placed(m, own.unconfirmed, tr.doc.content.size));
              later.delete(m.clientID);
            }
            peers = next;
            early = later;
          }
          return { ...own, lists: highestList(value.lists, tr.steps), peers, early };
        }
        if (!tr.docChanged || isRemote(tr))
          return peers === value.peers && early === value.early
            ? value
            : { ...value, peers, early };
        return {
          ...value,
          peers,
          early,
          lists: highestList(value.lists, tr.steps),
          unconfirmed: [
            ...value.unconfirmed,
            ...inversesOf(tr.steps, (i) => tr.docBefore(i), wordContext(before)?.envelope),
          ],
        };
      },
    },
  });
}

const stateOf = (state: EditorState): CollabState => {
  const value = collabKey.getState(state) as CollabState | undefined;
  if (!value || !("version" in value)) throw new RangeError("The editor has no collab plugin");
  return value;
};

/**
 * The authority's version this editor has received up to: how many of the authority's steps it
 * has applied. A broadcast fits when its `version` (the version before its steps) is this one.
 */
export const getVersion = (state: EditorState): number => stateOf(state).version;

/**
 * The steps to send the authority, or null when every step of this editor is confirmed. Their
 * `version` is this editor's (`getVersion`): the authority refuses them as `stale` when it has
 * moved on, and they go again after the editor catches up.
 */
export function sendableSteps(state: EditorState): SendableSteps | null {
  const { version, unconfirmed, clientID } = stateOf(state);
  return unconfirmed.length ? { version, steps: unconfirmed.map((u) => u.step), clientID } : null;
}

/**
 * The transaction that applies `steps` the authority broadcast (from this editor's version, in
 * its order, `clientIDs[i]` the author of `steps[i]`): dispatch it. This editor's own steps
 * among them are confirmed; the others are applied, its unconfirmed steps rebased over them.
 * It is `remote`: not undoable, not tracked, nothing appended; history maps over it. The version
 * is checked only when given (`version`, the broadcast's): a `RangeError` when it is not the
 * editor's. `receiveBroadcast` takes a broadcast as received and checks it.
 */
export function receiveTransaction(
  state: EditorState,
  steps: readonly Step[],
  clientIDs: readonly (string | number)[],
  from?: number,
): Transaction {
  return received(state, steps, clientIDs, from, new Map());
}

/** Whether `doc` has the reference of comment `id`. */
function refersTo(doc: Node, id: number): boolean {
  let found = false;
  doc.descendants((node) => {
    found ||= node.type.name === "commentReference" && node.attrs.id === id;
    return !found;
  });
  return found;
}

/**
 * A number for each of `docs`: equal ones have the same. Only what differs is read: they share the
 * nodes that no step between them touched.
 */
function numbered(docs: readonly Node[]): number[] {
  let parts = docs.map((doc) => doc.content.content);
  for (;;) {
    const [first = []] = parts;
    let start = 0;
    let end = 0;
    const shortest = Math.min(...parts.map((part) => part.length));
    while (start < shortest && parts.every((part) => part[start] === first[start])) start++;
    while (
      end < shortest - start &&
      parts.every((part) => part.at(-1 - end) === first.at(-1 - end))
    )
      end++;
    parts = parts.map((part) => part.slice(start, part.length - end));
    // One block, or one cell, that differs in what it holds: on inside it.
    const one = parts[0]?.[0];
    const inside = parts.every(
      (part) => part.length === 1 && !part[0]?.isText && one?.sameMarkup(part[0] as Node),
    );
    if (!inside) break;
    parts = parts.map((part) => (part[0] as Node).content.content);
  }
  const numbers = new Map<string, number>();
  const numberOf = (key: string) => {
    const found = numbers.get(key) ?? numbers.size;
    numbers.set(key, found);
    return found;
  };
  // What a step left alone is the same node in the document after it: written out once.
  const known = new WeakMap<Node, number>();
  const ofNode = (node: Node): number => {
    let found = known.get(node);
    if (found === undefined) {
      const { type, attrs, marks, text, content } = node;
      const own = [type.name, attrs, marks.map((mark) => mark.toJSON()), text];
      found = numberOf(JSON.stringify([own, content.content.map(ofNode)]));
      known.set(node, found);
    }
    return found;
  };
  return parts.map((part) => numberOf(part.map(ofNode).join()));
}

/** Whether `step` changes the document: a comment's, a style's or a story's own change does not. */
const ofDocument = (step: Step) =>
  !(
    step instanceof EnvelopeStep ||
    step instanceof CommentStep ||
    step instanceof StoryStep ||
    step instanceof StoryEditStep
  );

/**
 * The document before each of `unconfirmed`, and last `doc`, which they made; and those of them that
 * come to nothing together (a change and its undo): the document is the same without them.
 */
function undone(
  doc: Node,
  unconfirmed: readonly Unconfirmed[],
): { docs: Node[]; gone: Set<number> } {
  const docs = [doc];
  const sizes = new Set([doc.content.size]);
  let changes = 0;
  for (const { inverted } of [...unconfirmed].reverse()) {
    let before = docs[0] as Node;
    for (const inverse of inverted) before = inverse.apply(before).doc ?? before;
    if (before !== docs[0]) {
      changes++;
      sizes.add(before.content.size);
    }
    docs.unshift(before);
  }
  const gone = new Set<number>();
  // One change is not undone; typing makes each document longer than the last: none is there again.
  if (changes < 2 || sizes.size > changes) return { docs, gone };
  const numbers = numbered(docs);
  for (let i = 0; i < unconfirmed.length; i++) {
    const again = numbers.lastIndexOf(numbers[i] as number);
    for (; i < again; i++) if (ofDocument((unconfirmed[i] as Unconfirmed).step)) gone.add(i);
  }
  return { docs, gone };
}

/**
 * `receiveTransaction`, this editor's unconfirmed changes of the definitions in `keep` left out.
 */
function received(
  state: EditorState,
  steps: readonly Step[],
  clientIDs: readonly (string | number)[],
  from: number | undefined,
  keep: Definitions,
): Transaction {
  const current = stateOf(state);
  if (from !== undefined && from !== current.version)
    throw new RangeError(
      `receiveTransaction: steps from version ${from}, the editor is at ${current.version}`,
    );
  const version = current.version + steps.length;
  // The authority keeps one client's steps together, in order: ours come first.
  let ours = 0;
  // Compared as text: a transport may give `"1"` for `1`.
  const own = String(current.clientID);
  while (ours < clientIDs.length && String(clientIDs[ours]) === own) ours++;
  let unconfirmed = current.unconfirmed.slice(ours);
  const theirs = steps.slice(ours);
  const tr = state.tr.setMeta(remote, true);
  if (!theirs.length) return tr.setMeta(collabKey, { ...current, version, unconfirmed });
  const count = unconfirmed.length;
  // Ours taken back, last first; where each one's inverse ends in the mapping.
  const ends: number[] = [];
  // What this editor undid before it was sent: neither taken back nor made again, or the change could
  // be left out for what theirs did and its undo still put something there.
  const { docs, gone } = undone(tr.doc, unconfirmed);
  for (let i = count - 1; i >= 0; i--) {
    if (!gone.has(i))
      for (const inverse of (unconfirmed[i] as Unconfirmed).inverted) tr.step(inverse);
    ends[i] = tr.steps.length;
  }
  const context = wordContext(state);
  // What theirs only moved is found, so that this editor's own places and changes follow it.
  for (const step of theirs)
    tr.step(
      step instanceof StoryEditStep
        ? recognizedStoryEdit(step, context?.stories, tr.steps)
        : recognized(step, tr.doc),
    );
  // Styles that someone, or this editor, deleted while text uses them: they stay deleted.
  const taken = count
    ? new Map([...(current.removed ?? []), ...stepDefinitions(state, tr.steps)])
    : new Map();
  const deleted = [...deletedStyles(state, state.tr, taken), ...deletedStyles(state, tr, taken)];
  // Someone else has chosen a look: this editor's undo (or redo) of an earlier one is left out, as
  // is one that would take the theme they changed out of the document.
  const chosen = lookParts(theirs);
  const undoing = new Map<object, EnvelopeStep[]>();
  for (const { step } of unconfirmed)
    if (changesLook(step) && step.choice?.undone)
      undoing.set(step.choice.of, [...(undoing.get(step.choice.of) ?? []), step]);
  const covered = new Set<Step>(
    [...undoing.values()].flatMap((steps) =>
      coversLook(chosen, steps) ||
      (chosen.has("theme") && steps.some((s) => s.key === "theme" && s.after === undefined))
        ? steps
        : [],
    ),
  );
  const rebased: Step[] = [];
  const remade: [EnvelopeStep, EnvelopeStep][] = [];
  unconfirmed.forEach(({ step, inverted }, i) => {
    if (gone.has(i) || covered.has(step)) return;
    const end = ends[i] as number;
    let mapped: Step | null = changesDefinition(step, keep)
      ? null
      : step.map(tr.mapping.slice(end));
    if (context) {
      // An envelope change made from what the others changed since: merged over it.
      if (mapped instanceof EnvelopeStep) {
        const step = mapped.rebase(afterEnvelopeSteps(context.envelope, tr.steps));
        // An image someone else gave back first is not sent again, nor the change of a style they
        // took away.
        const done =
          (step.key === "resources" || step.after === undefined) &&
          deepEqual(step.before, step.after);
        const [inverse] = inverted;
        if (changesLook(step) && inverse instanceof EnvelopeStep && step.after !== undefined)
          remade.push([inverse, step]);
        mapped = done ? null : step;
      }
      // A comment changed since by someone else: this change goes on from theirs (undo then
      // gives theirs back, not what this editor saw).
      if (mapped instanceof CommentStep && mapped.comment) {
        const id = mapped.id;
        const now = applyCommentSteps(context.envelope.comments, tr.steps).find((c) => c.id === id);
        // A new comment whose text went with a step left out goes with it: nowhere to show it.
        mapped =
          !now && refersTo(docs[i] as Node, id) && !refersTo(tr.doc, id)
            ? null
            : new CommentStep(id, mapped.comment, now ?? null, mapped.index);
      }
      // A story edit whose steps no longer apply to the story: left out (an edit lost, as
      // typing into text someone deleted is), never a receive the word plugin would refuse.
      if (
        mapped instanceof StoryEditStep &&
        !storyStepsApply(context.stories, [...tr.steps, mapped])
      )
        mapped = null;
    }
    if (mapped && !tr.maybeStep(mapped).failed) {
      // Mirrored when its inverse was one step: a position it took back is found again.
      if (inverted.length === 1) tr.mapping.setMirror(end - 1, tr.steps.length - 1);
      rebased.push(mapped);
    }
  });
  const start = tr.steps.length - rebased.length;
  if (context && count) {
    // Two people's pictures can use one image, their text one style, and one of them undo theirs
    // before the other's is here: it stays when this editor's undo took it, and is given again
    // when theirs did.
    const known = new Map([...(current.removed ?? []), ...stepDefinitions(state, tr.steps)]);
    for (const name of deleted) known.delete(name);
    const missing = missingDefinitions(state, tr, known);
    if (
      [...missing.keys()].some((name) => !keep.has(name)) &&
      unconfirmed.some(({ step }) => changesDefinition(step, missing))
    )
      return received(state, steps, clientIDs, from, new Map([...keep, ...missing]));
    addDefinitions(state, tr, missing);
    rebased.push(...tr.steps.slice(start + rebased.length));
  }
  // Story edits learn the trees they apply to, so they can be inverted.
  if (context) storyStepsApply(context.stories, tr.steps);
  const earlier = tr.steps.slice(0, start);
  const envelope = context && {
    ...afterEnvelopeSteps(context.envelope, earlier),
    comments: [...applyCommentSteps(context.envelope.comments, earlier)],
  };
  unconfirmed = inversesOf(rebased, (i) => tr.docBefore(start + i), envelope ?? undefined);
  const removed = count ? removedDefinitions(state, tr, current.removed, unconfirmed) : undefined;
  if (remade.length) tr.setMeta(remadeChanges, remade);
  if (chosen.size) tr.setMeta(lookChanged, chosen);
  return tr.setMeta(collabKey, { ...current, version, unconfirmed, removed });
}

/** A broadcast as an authority sends it: steps from `version` (the version before them). */
export interface BroadcastJSON {
  readonly version: number;
  readonly steps: readonly StepJSON[];
  readonly clientIDs: readonly (string | number)[];
}

/**
 * What `receiveBroadcast` found. `applied`: dispatch `transaction`. `had`: the editor has all of
 * it (a duplicate, or a catch-up it already received). `gap`: steps between the editor's
 * `version` and the broadcast's `from` are missing: ask the authority for those since `version`.
 */
export type ReceivedBroadcast =
  | { readonly status: "applied"; readonly transaction: Transaction }
  | { readonly status: "had" }
  | { readonly status: "gap"; readonly version: number; readonly from: number };

/**
 * A broadcast (as received: JSON steps), checked against this editor's version: the part it
 * lacks applied, nothing applied twice, a gap said. Throws a `RangeError` on a broadcast that is
 * not one (a version that is not a non-negative integer, `steps` and `clientIDs` of different
 * lengths) and a `FoliDocumentError` on a step that is not one of this schema.
 */
export function receiveBroadcast(state: EditorState, broadcast: BroadcastJSON): ReceivedBroadcast {
  const version = stateOf(state).version;
  if (typeof broadcast !== "object" || broadcast === null)
    throw new RangeError("receiveBroadcast: not a broadcast");
  const { version: from, steps, clientIDs } = broadcast;
  if (!Number.isSafeInteger(from) || from < 0)
    throw new RangeError(`receiveBroadcast: version ${from} is not a version`);
  if (!Array.isArray(steps) || !Array.isArray(clientIDs) || steps.length !== clientIDs.length)
    throw new RangeError("receiveBroadcast: steps and clientIDs differ in length");
  if (from > version) return { status: "gap", version, from };
  const skip = version - from;
  if (skip >= steps.length) return { status: "had" };
  const parsed = steps.slice(skip).map((json) => Step.fromJSON(state.schema, json));
  return {
    status: "applied",
    transaction: receiveTransaction(state, parsed, clientIDs.slice(skip), version),
  };
}

/** `peers` with their selections moved through `mapping` (clamped into a document of `size`). */
function mapPeers(
  peers: ReadonlyMap<string | number, Presence>,
  mapping: Mappable,
  size: number,
): ReadonlyMap<string | number, Presence> {
  if (!peers.size) return peers;
  const out = new Map<string | number, Presence>();
  for (const [id, peer] of peers) {
    const s = peer.selection;
    const at = (pos: number) => Math.max(0, Math.min(size, mapping.map(pos, -1)));
    out.set(
      id,
      s ? { ...peer, selection: { ...s, anchor: at(s.anchor), head: at(s.head) } } : peer,
    );
  }
  return out;
}

const COLOR = /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i;

/** How many others an editor shows at most. */
const MAX_PEERS = 100;

/**
 * A name as shown: without control or bidirectional-override characters (a name that reorders
 * what is around it), at most 100 characters, whole code points.
 */
const cleanName = (name: string): string =>
  [...name.replace(/[\p{Cc}\u200e\u200f\u202a-\u202e\u2066-\u2069]/gu, "")]
    .slice(0, 100)
    .join("")
    .trim();

/**
 * What to send the others about this editor: `name`, `color` and its selection, mapped back to
 * the authority's version (out of this editor's unconfirmed steps). Send it when the selection
 * changes and after receiving steps.
 */
export function presenceMessage(
  state: EditorState,
  who: { name: string; color: string },
): PresenceMessage {
  const { version, clientID, unconfirmed } = stateOf(state);
  const json = state.selection.toJSON();
  // Out of this editor's unconfirmed steps, last first: a position they inserted goes to its edge.
  let { anchor, head } = json;
  for (let i = unconfirmed.length - 1; i >= 0; i--) {
    // Through the step's own map inverted: its inverse may be several mark steps (no positions).
    const map = (unconfirmed[i] as Unconfirmed).step.getMap().invert();
    anchor = map.map(anchor, -1);
    head = map.map(head, -1);
  }
  return {
    clientID,
    name: who.name,
    color: who.color,
    selection: { type: json.type === "node" ? "node" : "text", anchor, head },
    version,
  };
}

/**
 * The transaction that shows another client's presence (`message`, as untrusted input): dispatch
 * it. Its selection is moved over this editor's unconfirmed steps; one sent at another version
 * than this editor's is left out (its next one comes). Nothing in the document or its undo.
 */
export function receivePresence(state: EditorState, message: unknown): Transaction {
  const tr = state.tr.setMeta("addToHistory", false);
  const { version, clientID, unconfirmed } = stateOf(state);
  if (typeof message !== "object" || message === null) return tr;
  const m = message as Partial<PresenceMessage>;
  const id = m.clientID;
  const validID =
    (typeof id === "string" && id.length > 0 && id.length <= 256) ||
    (typeof id === "number" && Number.isSafeInteger(id));
  if (!validID || id === clientID || !Number.isSafeInteger(m.version)) return tr;
  if (typeof m.name !== "string" || typeof m.color !== "string" || !COLOR.test(m.color)) return tr;
  const s = m.selection as Partial<SelectionJSON> | null | undefined;
  const valid = s && Number.isSafeInteger(s.anchor) && Number.isSafeInteger(s.head) ? s : null;
  const read: PresenceMessage = {
    clientID: id as string | number,
    name: cleanName(m.name),
    color: m.color,
    selection: valid && {
      type: "text",
      anchor: valid.anchor as number,
      head: valid.head as number,
    },
    version: m.version as number,
  };
  // From an older version: its next one comes. From a later one: kept until this editor is there.
  if (read.version < version || !read.name) return tr;
  // One per client, and not without end: a relay that sends ever new ids is not followed.
  const known = stateOf(state);
  const count = new Set([...known.peers.keys(), ...known.early.keys()]).size;
  if (count >= MAX_PEERS && !known.peers.has(read.clientID) && !known.early.has(read.clientID))
    return tr;
  return tr.setMeta(
    PRESENCE,
    read.version > version ? read : placed(read, unconfirmed, state.doc.content.size),
  );
}

/** `message`'s presence in a document with `unconfirmed` on top of its version. */
function placed(
  message: PresenceMessage,
  unconfirmed: readonly Unconfirmed[],
  size: number,
): Presence {
  const { version: _version, selection, ...rest } = message;
  if (!selection) return { ...rest, selection: null };
  let { anchor, head } = selection;
  for (const { step } of unconfirmed) {
    const map = step.getMap();
    anchor = map.map(anchor, -1);
    head = map.map(head, -1);
  }
  const clamp = (pos: number) => Math.max(0, Math.min(size, pos));
  return { ...rest, selection: { type: "text", anchor: clamp(anchor), head: clamp(head) } };
}

/** The transaction that stops showing client `clientID` (it left): dispatch it. */
export const removePresence = (state: EditorState, clientID: string | number): Transaction =>
  state.tr.setMeta("addToHistory", false).setMeta(PRESENCE, clientID);

/** The other clients this editor shows, with their selections in its document. */
export function presence(state: EditorState): readonly Presence[] {
  const value = collabKey.getState(state) as CollabState | undefined;
  return value?.peers ? [...value.peers.values()] : [];
}
