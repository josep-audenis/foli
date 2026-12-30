/**
 * What the find panel says of a query and of a replacement beside their text (Phase 54): special
 * characters to put in, and the formatting to look for or to give. The Font and Paragraph dialogs
 * are the text's own, on a small editor whose boxes start blank (`formatDraft`).
 */
import {
  documentStyles,
  type Editor,
  type FindFormat,
  HIGHLIGHT_HEX,
  type MarkJSON,
  type ParagraphPropertiesJSON,
} from "@folijs/core";
import { draftFormat, formatDraft } from "@folijs/core/internal";
import { useEffect, useId, useRef, useState } from "react";
import { useEditorState } from "./editor.js";
import type { navigationMessages } from "./FoliNavigation.js";
import { dialogLists, HIGHLIGHTS } from "./FoliToolbar.js";
import type { Translate } from "./messages.js";
import { styleName } from "./StyleGallery.js";
import type { LengthUnit } from "./units.js";
import { FontDialog, ParagraphDialog } from "./WordDialogs.js";

type NavigationMessage = (typeof navigationMessages)[number];
/** The panel's text in the reader's language. @internal */
export type NavigationT = (
  message: NavigationMessage,
  values?: Record<string, string | number>,
) => string;

type Special = readonly [code: string, label: NavigationMessage];

/** Codes a query and a replacement both take. */
const BOTH: readonly Special[] = [
  ["^p", "Paragraph mark"],
  ["^t", "Tab character"],
  ["^l", "Manual line break"],
  ["^m", "Page break"],
  ["^n", "Column break"],
  ["^s", "Nonbreaking space"],
  ["^~", "Nonbreaking hyphen"],
  ["^-", "Optional hyphen"],
  ["^+", "Em dash"],
  ["^=", "En dash"],
  ["^^", "Caret character"],
];
const OBJECTS: readonly Special[] = [
  ["^b", "Section break"],
  ["^f", "Footnote mark"],
  ["^e", "Endnote mark"],
  ["^g", "Picture or object"],
  ["^d", "Field"],
  ["^a", "Comment mark"],
];
const TO_FIND: readonly Special[] = [
  ["^?", "Any character"],
  ["^#", "Any digit"],
  ["^$", "Any letter"],
  ["^w", "White space"],
  ...BOTH,
  ...OBJECTS,
];
const PATTERNS: readonly Special[] = [
  ["?", "Any character"],
  ["*", "Any characters"],
  ["[-]", "One character of a range"],
  ["[!]", "No character of these"],
  ["<", "Beginning of a word"],
  [">", "End of a word"],
  ["()", "A part to keep"],
  ["@", "One or more of the last"],
  ["{,}", "A number of the last"],
  ...BOTH,
  ...OBJECTS,
];
const TO_WRITE: readonly Special[] = [["^&", "The text found"], ...BOTH];

/** The special characters for a field: which there are depends on what is typed in it. @internal */
export const specials = (give: boolean, wildcards: boolean): readonly Special[] =>
  give ? TO_WRITE : wildcards ? PATTERNS : TO_FIND;

const attrsOf = (mark: MarkJSON) => (mark.attrs ?? {}) as Record<string, unknown>;

/** Without what `keys` names; undefined when nothing is left. */
function trimmed(format: FindFormat): FindFormat | undefined {
  const { paragraph, run, style } = format;
  const out: FindFormat = {
    ...(paragraph && Object.keys(paragraph).length ? { paragraph } : {}),
    ...(run?.length ? { run } : {}),
    ...(style ? { style } : {}),
  };
  return Object.keys(out).length ? out : undefined;
}

const TOGGLES: Readonly<Record<string, NavigationMessage>> = {
  bold: "Bold",
  italic: "Italic",
  strike: "Strikethrough",
  doubleStrike: "Double strikethrough",
  caps: "All caps",
  smallCaps: "Small caps",
  hidden: "Hidden",
  underline: "Underline",
  highlight: "Highlight",
  shading: "Shading",
  verticalAlign: "Superscript or subscript",
  characterSpacing: "Character spacing",
  position: "Position",
};
const ALIGNMENTS: Readonly<Record<string, NavigationMessage>> = {
  left: "Align left",
  start: "Align left",
  center: "Align center",
  right: "Align right",
  end: "Align right",
  both: "Justify",
  distribute: "Justify",
};
const PARAGRAPH: Readonly<Record<string, NavigationMessage>> = {
  outlineLevel: "Outline level",
  indent: "Indent",
  spacing: "Spacing",
};

/**
 * `format` in the reader's words. `brief`: what the text has, not all it has not (a formatting read
 * from the text names everything).
 * @internal
 */
export function formatText(
  t: NavigationT,
  editor: Editor,
  format: FindFormat | undefined,
  brief = false,
): string {
  if (!format) return "";
  const out: string[] = [];
  const colorName = (hex: string) => {
    const named = dialogLists(editor.state).colors.find((c) => c.color === `#${hex.toLowerCase()}`);
    return named ? t(named.name as NavigationMessage) : `#${hex.toUpperCase()}`;
  };
  if (format.style) {
    const style = documentStyles(editor.state).find((s) => s.id === format.style);
    out.push(styleName(t as unknown as Translate, style?.name ?? format.style));
  }
  for (const mark of format.run ?? []) {
    const attrs = attrsOf(mark);
    const { value } = attrs;
    if (mark.type === "font") out.push(String(attrs.ascii ?? attrs.hAnsi ?? attrs.cs ?? ""));
    else if (mark.type === "fontSize") out.push(`${Number(value) / 2} pt`);
    else if (mark.type === "color") {
      if (value !== "auto") out.push(t("Font color: {color}", { color: colorName(String(value)) }));
      else if (!brief) out.push(t("Font color: {color}", { color: t("Automatic") }));
    } else {
      const label = TOGGLES[mark.type];
      if (!label) continue;
      const off = [value, attrs.style, attrs.fill].some(
        (v) => v === false || v === "none" || v === "baseline" || v === "auto" || v === 0,
      );
      const color = mark.type === "highlight" && !off && highlightName(String(value));
      if (mark.type === "highlight" && value === undefined) out.push(t("Highlighted"));
      else if (!off) out.push(color ? `${t(label)} (${t(color)})` : t(label));
      else if (!brief) out.push(t("Not: {formatting}", { formatting: t(label) }));
    }
  }
  const paragraph = (format.paragraph ?? {}) as ParagraphPropertiesJSON & Record<string, unknown>;
  const names = Object.keys(paragraph).map((key) =>
    key === "justification"
      ? (ALIGNMENTS[String(paragraph.justification)] ?? "Align left")
      : (PARAGRAPH[key] ?? "Line and page breaks"),
  );
  for (const name of new Set(names)) out.push(t(name));
  return out.join(", ");
}

const highlightName = (value: string): NavigationMessage | undefined => {
  const hex = (HIGHLIGHT_HEX as Readonly<Record<string, string>>)[value]?.toLowerCase();
  if (!hex) return undefined;
  // The text's own menu does not offer it, as Word's does not; a file may have it.
  if (value === "white") return "White";
  return HIGHLIGHTS.find((c) => c.color?.replace("#", "") === hex.replace("#", ""))
    ?.name as NavigationMessage;
};

/** One field's special characters and formatting: "Find what" or "Replace with". @internal */
export function FindFormatting({
  t,
  body,
  give,
  wildcards,
  format,
  onInsert,
  onFormat,
  onDialog,
}: {
  t: NavigationT;
  body: Editor;
  /** For what replaces the text. */
  give: boolean;
  wildcards: boolean;
  format: FindFormat | undefined;
  onInsert: (code: string) => void;
  onFormat: (format: FindFormat | undefined) => void;
  /** Opens the Font or Paragraph dialog; the focus comes back to `from`. */
  onDialog: (part: "font" | "paragraph", from: HTMLElement) => void;
}) {
  const id = useId();
  const [code, setCode] = useState("");
  const styles = useEditorState(documentStyles, { editor: body }).filter((s) => s.inDocument);
  const list = specials(give, wildcards);
  const highlight = format?.run?.find((m) => m.type === "highlight");
  const highlighted = !highlight ? "" : String(attrsOf(highlight).value ?? "any");
  const change = (next: FindFormat) => onFormat(trimmed(next));
  return (
    <fieldset className="foli-find-formatting">
      <legend>{t(give ? "Replace with" : "Find what")}</legend>
      <label htmlFor={`${id}-special`}>{t("Special characters")}</label>
      <select
        id={`${id}-special`}
        value={list.some(([key]) => key === code) ? code : ""}
        onChange={(event) => setCode(event.target.value)}
      >
        <option value="">{t("Choose a character")}</option>
        {list.map(([key, label]) => (
          <option key={key} value={key}>
            {`${t(label)} (${key})`}
          </option>
        ))}
      </select>
      <button
        type="button"
        disabled={!list.some(([key]) => key === code)}
        onClick={() => onInsert(code)}
      >
        {t("Insert")}
      </button>
      <label htmlFor={`${id}-style`}>{t("Style")}</label>
      <select
        id={`${id}-style`}
        value={format?.style ?? ""}
        onChange={(event) => change({ ...format, style: event.target.value || undefined })}
      >
        <option value="">{t(give ? "As it is" : "Any")}</option>
        {styles.map((style) => (
          <option key={style.id} value={style.id}>
            {styleName(t as unknown as Translate, style.name)}
          </option>
        ))}
      </select>
      <label htmlFor={`${id}-highlight`}>{t("Highlight")}</label>
      <select
        id={`${id}-highlight`}
        value={highlighted}
        onChange={(event) => {
          const { value } = event.target;
          const others = (format?.run ?? []).filter((m) => m.type !== "highlight");
          const own: MarkJSON[] = !value
            ? []
            : [value === "any" ? { type: "highlight" } : { type: "highlight", attrs: { value } }];
          change({ ...format, run: [...others, ...own] });
        }}
      >
        <option value="">{t(give ? "As it is" : "Any")}</option>
        {!give && <option value="any">{t("Highlighted")}</option>}
        <option value="none">{t("Not highlighted")}</option>
        {Object.keys(HIGHLIGHT_HEX).map((value) => (
          <option key={value} value={value}>
            {t(highlightName(value) ?? (value as NavigationMessage))}
          </option>
        ))}
      </select>
      <div className="foli-find-more">
        <button type="button" onClick={(event) => onDialog("font", event.currentTarget)}>
          {t("Font…")}
        </button>
        <button type="button" onClick={(event) => onDialog("paragraph", event.currentTarget)}>
          {t("Paragraph…")}
        </button>
        {/* It turns itself off: the focus stays on it. */}
        <button
          type="button"
          aria-disabled={!format || undefined}
          onClick={() => format && onFormat(undefined)}
        >
          {t("No formatting")}
        </button>
      </div>
    </fieldset>
  );
}

/**
 * The Font or Paragraph dialog on `format`; what is set there comes back when it closes.
 * @internal
 */
export function FormatDialog({
  part,
  body,
  format,
  unit,
  onClose,
}: {
  part: "font" | "paragraph";
  body: Editor;
  format: FindFormat | undefined;
  unit: LengthUnit;
  /** `away`: by a press outside it, which has the focus then. */
  onClose: (format: FindFormat | undefined, away: boolean) => void;
}) {
  const [draft] = useState(() => formatDraft(body.state, format ?? {}));
  const [opened] = useState(() => draft.state.doc);
  const card = useRef<HTMLDivElement>(null);
  const close = (outside = false) => {
    // Nothing set: the formatting stays as it was named.
    if (draft.state.doc.eq(opened)) return onClose(format, outside);
    const set = draftFormat(draft);
    const highlight = format?.run?.filter((m) => m.type === "highlight") ?? [];
    const run = [...(set.run ?? []).filter((m) => m.type !== "highlight"), ...highlight];
    onClose(trimmed({ ...set, run, style: format?.style }), outside);
  };
  // A press outside puts it away, as it does a dialog of the ribbon's.
  const away = useRef(close);
  away.current = close;
  useEffect(() => {
    const pressed = (event: PointerEvent) => {
      if (!card.current?.contains(event.target as Node | null)) away.current(true);
    };
    document.addEventListener("pointerdown", pressed);
    return () => document.removeEventListener("pointerdown", pressed);
  }, []);
  return (
    <div ref={card} className="foli-dialog-card foli-find-dialog">
      {part === "font" ? (
        <FontDialog editor={draft} {...dialogLists(body.state)} onClose={() => close()} />
      ) : (
        <ParagraphDialog editor={draft} unit={unit} onClose={() => close()} />
      )}
    </div>
  );
}
