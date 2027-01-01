// `@folijs/core/internal` (ADR-0008): what the other Foli packages need from core that is not
// public (the Word context and envelope, the formatting resolver, clipboard fitting, layout
// helpers). No promise: any release may change it. The packages are installed at the same
// version (exact peer dependencies), so they always run with the core they were built with.

// The export formats' bullets (37.1): Symbol and Wingdings private-use characters as Unicode.
export { SYMBOL_BULLETS } from "./export/walk.js";
export { isCommentOnly, resolvedCommentIds } from "./state/comments.js";
// Word's equations (35.5): their characters, as find and the agent read them.
export { equationText, searchInComments } from "./state/find.js";
// Find's codes (54.1): a query that is plain text, and a text as a query.
export { plainQuery, withCodes } from "./state/findcodes.js";
// A language's separators and currency (53.5), as formulas are read and written.
export { type NumberStyle, numberStyle } from "./state/formula.js";
export { ID_SPACE, idSlotPlugin } from "./state/ids.js";
export {
  CommentStep,
  caretStop,
  controlSpot,
  copiedDefinitions,
  deleteSelectionKeepingTables,
  dismissAutoFormat,
  documentJSON,
  EnvelopeStep,
  editorCommand,
  editsStory,
  type FittedPaste,
  fitPaste,
  fitPastedV2,
  formStop,
  keepTablesApart,
  making,
  noteKindOf,
  onBody,
  type PasteLook,
  PROTECTION,
  protectionAttributes,
  protectionEntry,
  referencesIn,
  StoryEditStep,
  StoryStep,
  sameSpot,
  setComments,
  tabGoesToField,
  typedMarks,
  viewKeys,
  type WordContext,
  type WordDefinitions,
  type WordEnvelope,
  withEnvelope,
  wordContext,
} from "./state/index.js";
// What going to a place selects: an object, or text (54.5).
export { rangeSelection } from "./state/layout.js";
// What two lists have the same (Phase 51), for the list menus' tiles.
export { lookOf, sameLevels, sameLook, selectedLists, UNWRITABLE } from "./state/numbering.js";
export type { PasswordAlgorithm, PasswordHash } from "./state/passwordhash.js";
// What the balloons beside a page show (56.1).
export { balloonEntries, placeOfEntry } from "./state/reviewlist.js";
// How far a body's tables are from fitting their text (47.3), for the agent's read; the width of
// the text at a place, which pasted tables and pictures fit in (48.1).
export { type TableOverflow, textWidthAt, wideTables } from "./state/sections.js";
// The cells Sort goes by, for its dialog to follow (53.2).
export { sortedCells } from "./state/sort.js";
// A style's formatting set with the text's own commands (50.4, 50.8): the dialog and the agent.
// Formatting to find and to give, set the same way (54.3).
export {
  DRAFT_STYLE,
  draftFormat,
  draftLook,
  formatDraft,
  styleDraft,
} from "./state/styledraft.js";
export { styleLook } from "./state/styles.js";
// A cell around a position (36.5: the Border Painter finds the cell it paints); a table's cells on
// its grid (53.7: the cell a "+" is beside).
export { cellDepth, type GridCell, gridOf } from "./state/tables.js";
// Word's table style gallery (36.2): a style for a theme, a theme color's tint or shade.
export { galleryStyle } from "./state/tablestyles.js";
// The theme a document without one looks like, which `.docx` export writes for it, and which of
// Foli's own a theme is (Phase 55).
export { isTheme, namedTheme, ownTheme } from "./state/themes.js";
export {
  deletionHidden,
  inLine,
  type ReviewLook,
  reviewLook,
  shownAs,
  untracked,
  withTrackState,
} from "./state/track.js";
// …and their linear form's brackets, which the view's writer of it reads.
export { CLOSE, OPEN } from "./state/unicodemath.js";
export { type EnvelopeKey, type Story, usedResources } from "./state/word.js";
// The `lang` a run's text is in, for the view's DOM (42.8).
export { htmlLang, LANGUAGE_TAG } from "./state/wordformat.js";
// Numbers as a chart shows them (Phase 40): chart categories read, axis and data labels drawn.
export { formatChartNumber } from "./v3/chartnumbers.js";
export type { Check } from "./v3/check.js";
// The document's properties as `parseDocument` checks them (37.3): what `.docx` import keeps.
// A shape's outer shadow as its kept XML says (42.12): what `.docx` import and export read.
// What a document's images may weigh, and one resource's check (Phase 46).
export {
  checkProperties,
  checkResource,
  IMAGE_BUDGET,
  imageDataSize,
  outerShadowOf,
} from "./v3/document.js";
export {
  type CellFormat,
  type CellPlace,
  CUSTOM_TYPE,
  checkControl,
  checkSection,
  foreignTextOf,
  formatNumber,
  type ListMarker,
  type ParagraphFormat,
  Resolver,
  RUN_PROPERTY_MARKS,
  type RunFormat,
  schema,
  schemaWith,
  type TableFormat,
  tableConditions,
  withForeignText,
} from "./v3/index.js";
// DrawingML's preset geometries (Phase 34's shapes, Phase 40's SmartArt shapes read).
export { GEOMETRIES } from "./v3/schema.js";
export { styleListing, wordStyle } from "./v3/stylenames.js";
// A document's theme colors computed, the one place for all packages (Phase 55, ADR-0031).
export {
  COLOR_CHANGES,
  type ColorChangeJSON,
  type ColorLinkJSON,
  changedColor,
  drawingLink,
  hasLinks,
  LINK_NAMES,
  linkedColor,
  STANDARD_COLORS,
  THEME_SLOTS,
  themeAttrs,
  themeColor,
  themedBorder,
  themedBorders,
  themedColor,
  themedDrawing,
  themedShading,
  themeFill,
  themeSlot,
  tinted,
  withoutLinks,
} from "./v3/themecolor.js";
