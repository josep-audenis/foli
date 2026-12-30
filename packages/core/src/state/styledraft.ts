import { Fragment, type MarkJSON, Slice } from "../model/index.js";
import {
  createDocument,
  type ParagraphPropertiesJSON,
  SCHEMA_VERSION,
  type StyleJSON,
} from "../v3/document.js";
import { createEditor, type Editor } from "./editor.js";
import { type FindFormat, giveFormat, marksShown } from "./findformat.js";
import { TextSelection } from "./selection.js";
import type { EditorState } from "./state.js";
import { formattingAt, type StyleDefinition } from "./styles.js";
import { wordContext } from "./word.js";
import { paragraphFormatAt, runFormatAt } from "./wordformat.js";

/** The style of a draft's own text: empty, on the chosen base. */
export const DRAFT_STYLE = "FoliDraftStyle";

/**
 * A small editor to set a style's formatting in, as a dialog and the agent do with the commands
 * the text has: one paragraph (or, for a character style, its text) in an empty style on `from`'s
 * base, `from`'s formatting as its own. It has `state`'s styles, lists, defaults and theme.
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

/** The formatting set in a draft, as a style's own. */
export function draftLook(draft: Editor): Pick<StyleDefinition, "paragraph" | "run"> {
  const own = formattingAt(draft.state);
  return { paragraph: own?.paragraph.direct ?? {}, run: own?.text.direct ?? [] };
}

/** Two paragraphs that agree in nothing the Font and Paragraph dialogs show. */
const APART: readonly (readonly [paragraph: ParagraphPropertiesJSON, run: readonly MarkJSON[]])[] =
  [1, 2].map((n) => {
    const on = n === 1;
    const flag = (type: string) => ({ type, attrs: { value: on } });
    const value = (type: string, value: unknown) => ({ type, attrs: { value } });
    return [
      {
        justification: on ? "center" : "right",
        outlineLevel: n,
        indent: { left: n, right: n, ...(on ? { firstLine: 9 } : { hanging: 9 }) },
        spacing: { before: n, after: n, line: 200 + n, lineRule: on ? "auto" : "exact" },
        widowControl: on,
        keepNext: on,
        keepLines: on,
        pageBreakBefore: on,
        contextualSpacing: on,
        suppressLineNumbers: on,
        suppressAutoHyphens: on,
      },
      [
        ...["bold", "italic", "strike", "doubleStrike", "caps", "smallCaps", "hidden"].map(flag),
        { type: "font", attrs: { ascii: `Font ${n}`, hAnsi: `Font ${n}` } },
        value("fontSize", 20 + n),
        value("color", `${n}`.repeat(6)),
        value("highlight", on ? "red" : "blue"),
        value("verticalAlign", on ? "superscript" : "subscript"),
        value("characterSpacing", n),
        value("position", n),
        {
          type: "underline",
          attrs: { style: on ? "single" : "double", color: `${n}`.repeat(6) },
        },
        {
          type: "shading",
          attrs: { pattern: "clear", color: "auto", fill: `${n}`.repeat(6) },
        },
      ],
    ] as const;
  });

/**
 * A small editor to name formatting to find or to give in (54.3), with the dialogs the text has:
 * two paragraphs that agree in nothing but `format`, so all else shows as a blank box.
 */
export function formatDraft(state: EditorState, format: FindFormat): Editor {
  const editor = styleDraft(state, "paragraph", { basedOn: null, paragraph: {}, run: [] });
  const { schema, doc } = editor.state;
  const apart = APART.map(([paragraph, run]) =>
    schema.nodeFromJSON({
      type: "paragraph",
      attrs: paragraph,
      content: [{ type: "text", text: "x", marks: [...run] }],
    }),
  );
  const { tr } = editor.state;
  tr.replace(0, doc.content.size, new Slice(Fragment.from(apart), 0, 0));
  const context = wordContext(editor.state);
  const { paragraph } = format;
  // No dialog here shows it, and "any highlight" is none to give.
  const run = format.run?.filter((mark) => mark.type !== "highlight");
  if (context) giveFormat(tr, context, { paragraph, run }, 0, tr.doc.content.size);
  editor.dispatch(tr.setSelection(TextSelection.create(tr.doc, 1, 5)));
  return editor;
}

/** What the paragraphs of a `formatDraft` agree in: the formatting named there. */
export function draftFormat(draft: Editor): FindFormat {
  const shown = (paragraphFormatAt(draft.state) ?? {}) as Record<string, unknown>;
  const paragraph: Record<string, unknown> = {};
  for (const key of Object.keys(APART[0]?.[0] ?? {})) {
    const value = shown[key];
    if (value === undefined) continue;
    if (key === "outlineLevel") paragraph[key] = value ?? 9;
    else if (key !== "indent" && key !== "spacing") paragraph[key] = value;
    else {
      const names = [
        "left",
        "right",
        "firstLine",
        "hanging",
        "before",
        "after",
        "line",
        "lineRule",
      ];
      const parts = Object.fromEntries(
        Object.entries(value as object).filter(([part]) => names.includes(part)),
      );
      // Word reads one of the two: the one that is not zero.
      if (parts.hanging) delete parts.firstLine;
      else if (parts.firstLine !== undefined) delete parts.hanging;
      if (Object.keys(parts).length) paragraph[key] = parts;
    }
  }
  const run = runFormatAt(draft.state) ?? {};
  const marks = marksShown(run);
  if (run.hidden !== undefined) marks.push({ type: "hidden", attrs: { value: run.hidden } });
  return {
    ...(Object.keys(paragraph).length ? { paragraph } : {}),
    ...(marks.length ? { run: marks } : {}),
  };
}
