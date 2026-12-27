/**
 * Ids unique across clients (22.5, ADR-0012). New revision, comment, note, control and numbering
 * ids and the numbers of generated bookmark names are the next free number after the largest in
 * the document, those of text boxes and pictures' keys a free one; with an id slot (the collab
 * plugin's, from its client id) only numbers of the client's own class are taken,
 * `id ≡ slot (mod ID_SPACE)`, so two editors of one document never give two changes one id.
 * Without a slot nothing changes.
 */
import { type EditorState, Plugin, PluginKey } from "./state.js";
import { storyBody } from "./word.js";

/** How many id classes there are: the live clients of one document each take one. */
export const ID_SPACE = 256;

/** @internal What gives an editor its id class: the collab plugin's state. */
export interface SlotState {
  readonly slot: number;
  /** The highest number a list has had here (`listNumber`). */
  readonly lists?: number | undefined;
}

/** @internal The collab plugin's key (`collab.ts`). */
export const collabKey = new PluginKey<SlotState>("collab");

/**
 * A 32-bit hash of `text` (FNV-1a over its code points).
 * @internal
 */
export function textHash(text: string): number {
  let hash = 0x811c9dc5;
  for (const char of text) {
    hash ^= char.codePointAt(0) as number;
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return hash;
}

/**
 * The class of `clientID`'s ids: an integer's remainder, a string's hash.
 * @internal
 */
export function idSlot(clientID: string | number): number {
  if (typeof clientID === "number" && Number.isSafeInteger(clientID))
    return ((clientID % ID_SPACE) + ID_SPACE) % ID_SPACE;
  const hash = textHash(String(clientID));
  // Folded: every byte of the hash counts, not only the low one.
  return (hash ^ (hash >>> 8) ^ (hash >>> 16) ^ (hash >>> 24)) & (ID_SPACE - 1);
}

/** Gives an editor's new ids `clientID`'s class (what `collab` does, without the rest). */
export const idSlotPlugin = (clientID: string | number): Plugin<{ readonly slot: number }> =>
  new Plugin({
    key: collabKey,
    state: { init: () => ({ slot: idSlot(clientID) }), apply: (_tr, value) => value },
  });

const slotState = (state: EditorState): SlotState | undefined =>
  collabKey.getState(storyBody(state)?.state ?? state);

/** The class of an editor of `state` (a story's: its body's), if it has one. */
const slotOf = (state: EditorState): number | undefined => slotState(state)?.slot;

/**
 * Whether others edit the document of `state`: a name free here may be one they are taking now,
 * so a new one ends with a `freshId`.
 * @internal
 */
export const isShared = (state: EditorState): boolean => slotOf(state) !== undefined;

/**
 * The next id after `after` an editor of `state` may take (a story's: its body's class).
 * @internal
 */
export function freshId(state: EditorState, after: number): number {
  const slot = slotOf(state);
  const next = Math.floor(after) + 1;
  return slot === undefined ? next : next + ((slot - (next % ID_SPACE) + ID_SPACE) % ID_SPACE);
}

/**
 * The number a new resource's key ends with, the first after `after`; in a shared document a
 * random one of the editor's class. A key that undo freed must not name another image: someone
 * else's picture, or a later undo, may still give the first one back under it.
 * @internal
 */
export const resourceNumber = (state: EditorState, after: number): number =>
  freshId(state, isShared(state) ? Math.floor(Math.random() * 2 ** 40) : after);

/**
 * The number a new list or list definition gets, the first after `after`; in a shared document
 * after every one there has been too. One that undo freed must not name another list, as a
 * resource's key must not (`resourceNumber`).
 * @internal
 */
export const listNumber = (state: EditorState, after: number): number =>
  freshId(state, Math.max(after, slotState(state)?.lists ?? after));

/**
 * `freshId` for `state`, for code that allocates without a state at hand.
 * @internal
 */
export const idsOf =
  (state: EditorState): ((after: number) => number) =>
  (after) =>
    freshId(state, after);
