/**
 * Word's Create New Style and Modify Style (Phase 50): what a style is called, is based on and is
 * followed by, and its formatting, set with the same Font, Paragraph, Tabs, Borders and Language
 * dialogs the text has. They work on a small editor of the dialog's own: one paragraph in an empty
 * style on the chosen base, with the style's formatting as its own. OK reads it back.
 */
import {
  changeStyle,
  createDocument,
  createEditor,
  createStyle,
  documentStyles,
  type Editor,
  type EditorState,
  type FoliDocument,
  formattingAt,
  type NewStyle,
  SCHEMA_VERSION,
  type StyleDefinition,
  type StyleJSON,
  type StyleProblem,
  styleDefinition,
  styleFromSelection,
  styleProblem,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { paragraphPreview } from "@folijs/view";
import { type FormEvent, useEffect, useId, useRef, useState } from "react";
import { BordersShadingDialog } from "./DesignDialogs.js";
import { useEditorState } from "./editor.js";
import { type ToolbarMessage, useT } from "./messages.js";
import { styleName } from "./StyleGallery.js";
import type { LengthUnit } from "./units.js";
import { Field, FontDialog, LanguageDialog, ParagraphDialog, TabsDialog } from "./WordDialogs.js";

/** Why a style cannot be so, in the reader's words. */
const PROBLEMS = new Map<StyleProblem, ToolbarMessage>([
  ["name-missing", "Give the style a name."],
  [
    "name-invalid",
    "A style's name cannot have braces, backslashes, semicolons or commas, nor more than 253 characters.",
  ],
  ["name-taken", "Another style has that name."],
  ["built-in", "That name is one of Word's own styles'."],
  ["loop", "The style cannot be based on that one."],
  ["wrong-base", "The style cannot be based on that one."],
  ["unknown", "The style is no longer in the document."],
]);

/** The style of the dialog's own paragraph: empty, on the chosen base. */
const DRAFT = "FoliDraftStyle";

type Kind = NewStyle["type"];
type Part = "font" | "paragraph" | "tabs" | "borders" | "language";

/** The dialog's own editor: a paragraph (or, for a character style, its text) that looks so. */
function draftEditor(state: EditorState, kind: Kind, from: Omit<StyleDefinition, "name">): Editor {
  const envelope = wordContext(state)?.envelope;
  const character = kind === "character";
  const marks = [
    ...(character ? [{ type: "characterStyle", attrs: { id: DRAFT } }] : []),
    ...from.run,
  ];
  const blank = createDocument({
    type: "doc",
    content: [
      {
        type: "paragraph",
        attrs: character ? {} : { ...from.paragraph, style: DRAFT },
        content: [{ type: "text", text: "x", ...(marks.length ? { marks } : {}) }],
      },
    ],
  });
  const draft: StyleJSON = {
    id: DRAFT,
    type: character ? "character" : "paragraph",
    name: DRAFT,
    ...(from.basedOn ? { basedOn: from.basedOn } : {}),
  };
  const document: FoliDocument = envelope
    ? {
        ...blank,
        schemaVersion: SCHEMA_VERSION,
        styles: [...envelope.styles, draft],
        numbering: envelope.numbering,
        defaults: envelope.defaults,
        ...(envelope.theme ? { theme: envelope.theme } : {}),
      }
    : blank;
  const editor = createEditor({ document });
  editor.select(1, 2);
  return editor;
}

/** What a dialog offers the Font and Borders dialogs: the toolbar's own lists. */
interface Lists {
  fonts: readonly string[];
  sizes: readonly number[];
  colors: readonly { name: ToolbarMessage; color: string }[];
}

/**
 * The dialog: for style `style`, or for a new one from the selection (`style` null), which the
 * selection is then put in.
 * @internal
 */
export function StyleDialog({
  editor,
  style,
  unit,
  lists,
  onClose,
}: {
  editor: Editor;
  style: string | null;
  unit: LengthUnit;
  lists: Lists;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const all = useEditorState(documentStyles, { editor });
  /** A new style's starting point: the selection's formatting. */
  const start = (kind: Kind): Omit<StyleDefinition, "name"> => ({
    basedOn: null,
    paragraph: {},
    run: [],
    ...styleFromSelection(editor.state, kind),
    next: null,
    quick: true,
  });
  // The style as the dialog opened on it: only what is changed here is written over it.
  const [from] = useState<StyleDefinition | null>(() =>
    style === null ? null : styleDefinition(editor.state, style),
  );
  const [info] = useState(() =>
    style === null ? undefined : all.find((s) => s.name === from?.name),
  );
  const [kind, setKind] = useState<Kind>(
    info ? (info.type === "character" ? "character" : "paragraph") : "linked",
  );
  const [name, setName] = useState(() => {
    if (from) return styleName(t, from.name);
    for (let n = 1; ; n++) {
      const free = `${t("Style")}${n}`;
      if (styleProblem(editor.state, null, { name: free }) !== "name-taken") return free;
    }
  });
  const [draft, setDraft] = useState(() =>
    draftEditor(editor.state, kind, from ?? start("linked")),
  );
  const [opened, setOpened] = useState(() => draft.state.doc);
  const [basedOn, setBasedOn] = useState(() => (from ?? start("linked")).basedOn);
  const [next, setNext] = useState(from?.next ?? null);
  const [quick, setQuick] = useState(from?.quick ?? true);
  const [part, setPart] = useState<Part | null>(null);
  const [problem, setProblem] = useState<StyleProblem | null>(null);
  const shown = useEditorState((state) => state, { editor: draft });
  const nameInput = useRef<HTMLInputElement>(null);
  const partButtons = useRef<Partial<Record<Part, HTMLButtonElement | null>>>({});
  const preview = useRef<HTMLDivElement>(null);
  const character = kind === "character";
  const builtIn = info?.builtIn === true;

  useEffect(() => {
    nameInput.current?.focus();
    nameInput.current?.select();
  }, []);
  useEffect(() => {
    const sample = paragraphPreview(shown, t("The quick brown fox jumps over the lazy dog."));
    preview.current?.replaceChildren(...(sample ? [sample] : []));
  }, [shown, t]);

  const pickBase = (base: string | null) => {
    setBasedOn(base);
    setProblem(null);
    // The formatting stays; what it does not say is the new base's.
    draft.run(changeStyle(DRAFT, { basedOn: base }));
  };
  const pickKind = (kind: Kind) => {
    setKind(kind);
    setProblem(null);
    const made = start(kind);
    const run = formattingAt(draft.state)?.text.direct ?? made.run;
    const again = draftEditor(editor.state, kind, { ...made, run });
    setDraft(again);
    setOpened(again.state.doc);
    setBasedOn(made.basedOn);
  };

  const refused = (why: StyleProblem | null) => {
    setProblem(why ?? "unknown");
    nameInput.current?.focus();
  };
  const apply = (event: FormEvent) => {
    event.preventDefault();
    const own = formattingAt(draft.state);
    const look = { paragraph: own?.paragraph.direct ?? {}, run: own?.text.direct ?? [] };
    if (style === null || !from) {
      const made: NewStyle = { type: kind, name, basedOn, next, quick, ...look };
      const why = styleProblem(editor.state, null, made);
      if (why || !editor.run(createStyle(made, { apply: true }))) return refused(why);
      return onClose(true);
    }
    const change: Partial<StyleDefinition> = {
      // Word's own are shown in the reader's language, and keep their name.
      ...(builtIn || name.trim() === from.name ? {} : { name }),
      ...(basedOn === from.basedOn ? {} : { basedOn }),
      ...(next === from.next ? {} : { next }),
      ...(quick === from.quick ? {} : { quick }),
      ...(draft.state.doc.eq(opened) ? {} : look),
    };
    if (!Object.keys(change).length) return onClose(false);
    const why = styleProblem(editor.state, style, change);
    if (why) return refused(why);
    // Someone else may have made the very same change: nothing is left to do.
    onClose(editor.run(changeStyle(style, change, { from })));
  };

  const options = all.filter((s) => s.inDocument);
  const type = character ? "character" : "paragraph";
  const bases = options.filter(
    (s) =>
      s.type === type &&
      (style === null || styleProblem(editor.state, style, { basedOn: s.id }) === null),
  );
  const named = (s: { name: string }) => styleName(t, s.name);
  const closePart = () => {
    const was = part;
    setPart(null);
    if (was) requestAnimationFrame(() => partButtons.current[was]?.focus());
  };
  const parts: readonly (readonly [Part, ToolbarMessage])[] = character
    ? [
        ["font", "Font…"],
        ["language", "Language…"],
      ]
    : [
        ["font", "Font…"],
        ["paragraph", "Paragraph…"],
        ["tabs", "Tabs…"],
        ["borders", "Borders and Shading…"],
        ["language", "Language…"],
      ];
  return (
    <>
      <div
        role="dialog"
        hidden={part !== null}
        aria-label={style === null ? t("New Style") : t("Modify Style")}
        className="foli-link-dialog foli-word-dialog foli-style-dialog"
        onKeyDown={(event) => {
          if (event.key !== "Escape") return;
          event.preventDefault();
          onClose(false);
        }}
      >
        <form onSubmit={apply} noValidate>
          <div className="foli-dialog-panel">
            <Field id={`${id}-name`} label={t("Name")}>
              <input
                ref={nameInput}
                id={`${id}-name`}
                type="text"
                value={name}
                readOnly={builtIn}
                aria-invalid={problem !== null || undefined}
                aria-describedby={problem ? `${id}-problem` : undefined}
                onChange={(event) => {
                  setName(event.target.value);
                  setProblem(null);
                }}
              />
            </Field>
            {style === null && (
              <Field id={`${id}-type`} label={t("Style type")}>
                <select
                  id={`${id}-type`}
                  value={kind}
                  onChange={(event) => pickKind(event.target.value as Kind)}
                >
                  <option value="linked">{t("Paragraph and character")}</option>
                  <option value="paragraph">{t("Paragraph")}</option>
                  <option value="character">{t("Character")}</option>
                </select>
              </Field>
            )}
            <Field id={`${id}-base`} label={t("Style based on")}>
              <select
                id={`${id}-base`}
                value={basedOn ?? ""}
                disabled={info?.isDefault === true}
                onChange={(event) => pickBase(event.target.value || null)}
              >
                <option value="">{t("(no style)")}</option>
                {bases.map((s) => (
                  <option key={s.id} value={s.id}>
                    {named(s)}
                  </option>
                ))}
              </select>
            </Field>
            {!character && (
              <Field id={`${id}-next`} label={t("Style for following paragraph")}>
                <select
                  id={`${id}-next`}
                  value={next ?? ""}
                  onChange={(event) => setNext(event.target.value || null)}
                >
                  <option value="">{t("(the same style)")}</option>
                  {options
                    .filter((s) => s.type === "paragraph" && s.id !== style)
                    .map((s) => (
                      <option key={s.id} value={s.id}>
                        {named(s)}
                      </option>
                    ))}
                </select>
              </Field>
            )}
          </div>
          <fieldset className="foli-dialog-section">
            <legend>{t("Formatting")}</legend>
            {parts.map(([key, label]) => (
              <button
                key={key}
                ref={(element) => {
                  partButtons.current[key] = element;
                }}
                type="button"
                onClick={() => setPart(key)}
              >
                {t(label)}
              </button>
            ))}
          </fieldset>
          <div ref={preview} role="img" aria-label={t("Preview")} className="foli-style-preview" />
          <div className="foli-setup-field foli-setup-check">
            <input
              id={`${id}-quick`}
              type="checkbox"
              checked={quick}
              onChange={(event) => setQuick(event.target.checked)}
            />
            <label htmlFor={`${id}-quick`}>{t("Add to the Styles gallery")}</label>
          </div>
          <div className="foli-dialog-buttons">
            <button type="submit">{t("OK")}</button>
            <button type="button" onClick={() => onClose(false)}>
              {t("Cancel")}
            </button>
          </div>
          {problem && (
            <p id={`${id}-problem`} className="foli-link-error" role="alert">
              {t(PROBLEMS.get(problem) as ToolbarMessage)}
            </p>
          )}
        </form>
      </div>
      {part === "font" && (
        <FontDialog
          editor={draft}
          fonts={lists.fonts}
          sizes={lists.sizes}
          colors={lists.colors}
          onClose={closePart}
        />
      )}
      {part === "paragraph" && (
        <ParagraphDialog
          editor={draft}
          unit={unit}
          onClose={closePart}
          onTabs={() => setPart("tabs")}
        />
      )}
      {part === "tabs" && (
        <TabsDialog editor={draft} unit={unit} defaultStops={false} onClose={closePart} />
      )}
      {part === "borders" && (
        <BordersShadingDialog editor={draft} colors={lists.colors} onClose={closePart} />
      )}
      {part === "language" && <LanguageDialog editor={draft} onClose={closePart} />}
    </>
  );
}
