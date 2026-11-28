/**
 * The document's properties (37.3, schema 14): Word's File ▸ Info, `docProps/core.xml` in a
 * `.docx`. Changed through the envelope (`EnvelopeStep`), so a change is one undo step and
 * reaches collaborators as any envelope change does.
 */
import { type DocumentPropertiesJSON, envelopeValueError } from "../v3/document.js";
import { closeHistory } from "./history.js";
import type { Command, EditorState } from "./state.js";
import { untracked } from "./track.js";
import { setEnvelopeValue, storyBody, wordContext } from "./word.js";

const NONE: DocumentPropertiesJSON = Object.freeze({});

/** The document's properties (empty when it has none): the body's, from a story's editor too. */
export function documentProperties(state: EditorState): DocumentPropertiesJSON {
  return wordContext(storyBody(state)?.state ?? state)?.envelope.properties ?? NONE;
}

/**
 * Sets properties of the document: each given one to its text (spaces around it dropped, line
 * ends as line feeds, as `core.xml` reads back), `""` or `null` taking it away; the others as
 * they are. One undo step, never a tracked change (Word does not track them).
 * False where nothing would change, or for a value the document cannot hold (a control
 * character, a date that is not ISO 8601: `parseDocument`'s rules).
 */
export function setDocumentProperties(
  changes: { [K in keyof DocumentPropertiesJSON]?: string | null },
): Command {
  const command: Command = (state, dispatch) => {
    const body = storyBody(state);
    if (body) return dispatch ? body.run(command) : body.can(command);
    const context = wordContext(state);
    if (!context) return false;
    const now = context.envelope.properties ?? {};
    const next: DocumentPropertiesJSON = { ...now };
    for (const [key, value] of Object.entries(changes) as [
      keyof DocumentPropertiesJSON,
      string | null | undefined,
    ][]) {
      if (value === undefined) continue;
      // As `core.xml` reads back: line ends as line feeds, no spaces around.
      const text = value?.replace(/\r\n?/g, "\n").trim();
      if (!text) delete next[key];
      else next[key] = text;
    }
    const keys = Object.keys({ ...now, ...next }) as (keyof DocumentPropertiesJSON)[];
    if (keys.every((k) => now[k] === next[k])) return false;
    if (envelopeValueError("properties", [], next)) return false;
    const tr = state.tr.setMeta(untracked, true).setMeta(closeHistory, true);
    setEnvelopeValue(state, tr, "properties", next);
    if (!tr.steps.length) return false;
    dispatch?.(tr);
    return true;
  };
  return command;
}
