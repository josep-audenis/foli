/** What a tracked change is in words: the Reviewing Pane's lines and the balloons' (Phase 56). */
import {
  type ChangedProperty,
  changedProperties,
  type EditorState,
  entryText,
  type ReviewEntry,
} from "@folijs/core";
import type { ToolbarMessage, Translate } from "./messages.js";

const ENTRY_LABELS: Readonly<Record<ReviewEntry["kind"], ToolbarMessage>> = {
  insertion: "Inserted",
  deletion: "Deleted",
  move: "Moved",
  formatting: "Formatted",
  paragraphInsertion: "Inserted",
  paragraphDeletion: "Deleted",
  paragraphFormatting: "Formatted",
  sectionFormatting: "Page setup changed",
  rowInsertion: "Inserted row",
  rowDeletion: "Deleted row",
  tableFormatting: "Formatted table",
};

/** What changed, by the document's name for it; one not here is said by no name. */
const PROPERTY_LABELS: Readonly<Record<string, ToolbarMessage>> = {
  characterStyle: "Style",
  bold: "Bold",
  italic: "Italic",
  underline: "Underline",
  strike: "Strikethrough",
  doubleStrike: "Double strikethrough",
  caps: "All caps",
  smallCaps: "Small caps",
  hidden: "Hidden",
  font: "Font",
  fontSize: "Font size",
  color: "Font color",
  highlight: "Highlight",
  shading: "Shading",
  verticalAlign: "Position",
  characterSpacing: "Spacing",
  position: "Position",
  lang: "Language",
  style: "Style",
  justification: "Alignment",
  indent: "Indentation",
  spacing: "Spacing",
  keepNext: "Keep with next",
  keepLines: "Keep lines together",
  pageBreakBefore: "Page break before",
  widowControl: "Widow/Orphan control",
  borders: "Borders",
  tabs: "Tabs",
  numbering: "Numbering",
  width: "Width",
  height: "Row height",
  layout: "Layout",
  margins: "Margins",
  cellMargins: "Margins",
  textDirection: "Text direction",
};

/** At most so many of them: a change of everything is not a list to read. */
const MOST = 6;

function property(t: Translate, { name, value }: ChangedProperty): string | null {
  const label = PROPERTY_LABELS[name];
  if (!label) return null;
  const attrs = (value ?? {}) as Record<string, unknown>;
  if (value === null || attrs.value === false || value === false)
    return t("{name}: off", { name: t(label) });
  if (name === "fontSize" && typeof attrs.value === "number")
    return `${t(label)}: ${attrs.value / 2} pt`;
  if (name === "font" && typeof attrs.ascii === "string") return `${t(label)}: ${attrs.ascii}`;
  return t(label);
}

/** @internal `Deleted: the text`, `Formatted: Bold, Font size: 14 pt`: an entry of `reviewList`. */
export function reviewText(t: Translate, state: EditorState, entry: ReviewEntry): string {
  const label = t(ENTRY_LABELS[entry.kind]);
  const formatting = entry.kind.endsWith("ormatting");
  const names = formatting
    ? [
        ...new Set(
          changedProperties(state, entry)
            .map((p) => property(t, p))
            .filter((p) => p !== null),
        ),
      ]
    : [];
  const text = formatting
    ? names.slice(0, MOST).join(", ") + (names.length > MOST ? "…" : "")
    : // A paragraph's end alone has no text: its mark says it.
      entryText(state, entry) || (entry.kind.startsWith("row") ? "" : "¶");
  return text ? `${label}: ${text}` : label;
}
