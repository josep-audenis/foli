import { createDocument, SCHEMA_VERSION, type StyleJSON } from "../v3/document.js";
import { createEditor, type Editor } from "./editor.js";
import type { EditorState } from "./state.js";
import { formattingAt, type StyleDefinition } from "./styles.js";
import { wordContext } from "./word.js";

/** The style of a draft's own text: empty, on the chosen base. */
export const DRAFT_STYLE = "FoliDraftStyle";

/**
 * A small editor to set a style's formatting in, as a dialog and the agent do with the commands
 * the text has: one paragraph (or, for a character style, its text) in an empty style on `from`'s
 * base, `from`'s formatting as its own. It has `state`'s styles, lists, defaults and theme.
 * @internal
 */
export function styleDraft(
  state: EditorState,
  type: "paragraph" | "linked" | "character",
  from: Pick<StyleDefinition, "basedOn" | "paragraph" | "run">,
): Editor {
  const envelope = wordContext(state)?.envelope;
  const character = type === "character";
  const marks = [
    ...(character ? [{ type: "characterStyle", attrs: { id: DRAFT_STYLE } }] : []),
    ...from.run,
  ];
  const blank = createDocument({
    type: "doc",
    content: [
      {
        type: "paragraph",
        attrs: character ? {} : { ...from.paragraph, style: DRAFT_STYLE },
        content: [{ type: "text", text: "x", ...(marks.length ? { marks } : {}) }],
      },
    ],
  });
  const draft: StyleJSON = {
    id: DRAFT_STYLE,
    type: character ? "character" : "paragraph",
    name: DRAFT_STYLE,
    ...(from.basedOn ? { basedOn: from.basedOn } : {}),
  };
  const editor = createEditor({
    document: envelope
      ? {
          ...blank,
          schemaVersion: SCHEMA_VERSION,
          styles: [...envelope.styles, draft],
          numbering: envelope.numbering,
          defaults: envelope.defaults,
          ...(envelope.theme ? { theme: envelope.theme } : {}),
        }
      : blank,
  });
  editor.select(1, 2);
  return editor;
}

/** The formatting set in a draft, as a style's own. @internal */
export function draftLook(draft: Editor): Pick<StyleDefinition, "paragraph" | "run"> {
  const own = formattingAt(draft.state);
  return { paragraph: own?.paragraph.direct ?? {}, run: own?.text.direct ?? [] };
}
