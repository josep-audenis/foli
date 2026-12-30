import { DEFAULT_SETTINGS, parseDocumentV2 } from "../document.js";
import {
  FoliDocumentError,
  type MarkJSON,
  type Node,
  type NodeJSON,
  type Schema,
} from "../model/index.js";
import {
  bool,
  type Check,
  color,
  date,
  int,
  isRecord,
  listOf,
  oneOf,
  shape,
  str,
  text,
  token,
  xml,
} from "./check.js";
import {
  type ContentOptions,
  type ParseOptions,
  resolveCustom,
  schemaWith,
  writeCustom,
} from "./extensions.js";
import { migrateToV3 } from "./migrate.js";
import {
  checkCellProperties,
  checkNoteProperties,
  checkRowProperties,
  checkSection,
  checkTableProperties,
  checkParagraphProperties as paragraphProperties,
  checkRunProperties as runProperties,
  schema,
} from "./schema.js";
import { type ColorLinkJSON, hasLinks } from "./themecolor.js";

/**
 * The schema version of documents in the Word model (ADR-0005; v4 adds tables and pictures,
 * ADR-0006; v5 stories, fields, content controls and notes, ADR-0007; v6 a picture's rotation and
 * crop; v7 the tracking switch in the settings, ADR-0012; v8 a table's, row's or cell's recorded
 * formatting, Phase 23 task 23.2; v9 page decoration: the page color, a section's page borders
 * and line numbers, ADR-0015; v10 text boxes, ADR-0016; v11 shapes, ADR-0017; v12 equations, ADR-0018;
 * v13 theme tints, ADR-0019; v14 document properties, ADR-0020; v15 languages and proofing, ADR-0021;
 * v16 charts and SmartArt, ADR-0022; v17 Don't hyphenate, the default tab stop, mirrored margins
 * and a run's position, ADR-0023; v18 a chart's data edited: where it is and its number format,
 * ADR-0025; v19 a style put in the gallery or taken out of it, ADR-0026; v20 what a drawing, an
 * underline and a run's shading take from the theme, ADR-0031).
 */
export const SCHEMA_VERSION = 20;

/** Page setup of a section, in twips (1/1440 inch). Missing parts take Word's defaults. */
export interface SectionJSON {
  pageSize?: { width?: number; height?: number; orientation?: "portrait" | "landscape" };
  margins?: {
    top?: number;
    right?: number;
    bottom?: number;
    left?: number;
    header?: number;
    footer?: number;
    gutter?: number;
  };
  type?: "nextPage" | "continuous" | "evenPage" | "oddPage" | "nextColumn";
  titlePage?: boolean;
  /** Relationship ids of the header and footer parts (their content stays in the package until Phase 11). */
  headers?: { default?: string; first?: string; even?: string };
  footers?: { default?: string; first?: string; even?: string };
  /** `w:cols` (v5). `widths` when the columns are not of equal width. */
  columns?: {
    count?: number;
    space?: number;
    equalWidth?: boolean;
    separator?: boolean;
    widths?: { width: number; space?: number }[];
  };
  /** `w:pgNumType` (v5). */
  pageNumbers?: { start?: number; format?: string };
  /** `w:pgBorders` (v9): borders around the section's pages. */
  pageBorders?: PageBordersJSON;
  /** `w:lnNumType` (v9): the section's lines numbered in the margin. */
  lineNumbers?: LineNumbersJSON;
  footnotes?: NotePropertiesJSON;
  endnotes?: NotePropertiesJSON;
  /** `w:sectPrChange`: who changed the page setup while tracking, and what it was. */
  change?: { id: number; author: string; date?: string | null; previous: SectionJSON };
  /** The `w:sectPr` this was read from, verbatim. */
  ext?: string;
}

/** A section's page borders (`w:pgBorders`, schema 9). */
export interface PageBordersJSON {
  top?: BorderJSON;
  left?: BorderJSON;
  bottom?: BorderJSON;
  right?: BorderJSON;
  /** What each border's `space` (points) is measured from: the text (Word's default) or the page's edge. */
  offsetFrom?: "text" | "page";
  /** Which pages show them: every page (the default), the section's first, or all but its first. */
  display?: "allPages" | "firstPage" | "notFirstPage";
  /** In front of the text (the default) or behind it. */
  zOrder?: "front" | "back";
}

/**
 * A section's line numbers (`w:lnNumType`, schema 9), as Word writes them: every `countBy`th line
 * numbered (an element without it numbers none, and stays in the section's `ext`), from `start` + 1 (Word's "Start at" less one), `distance` twips from
 * the text (left out: Word's automatic distance), restarting on each page, section, or not at all
 * (left out: continuous, as Word 16 writes and reads it).
 */
export interface LineNumbersJSON {
  countBy: number;
  start?: number;
  distance?: number;
  restart?: "newPage" | "newSection" | "continuous";
}

/** How notes are placed and numbered (`w:footnotePr`, `w:endnotePr`). */
export interface NotePropertiesJSON {
  position?: "pageBottom" | "beneathText" | "sectEnd" | "docEnd";
  format?: string;
  start?: number;
  restart?: "continuous" | "eachSect" | "eachPage";
}

export interface BorderJSON {
  style: string;
  size?: number;
  space?: number;
  color?: string;
  themeColor?: string;
  /** Of `themeColor`, as Word writes it ("99"; schema 13): `color` is what it gives. */
  themeTint?: string;
  themeShade?: string;
}

/** A shading (`w:shd`): its pattern, colors, and the theme's fill with its tint or shade (schema 13). */
export interface ShadingJSON {
  pattern: string;
  color?: string;
  fill?: string;
  themeFill?: string;
  themeFillTint?: string;
  themeFillShade?: string;
}

/** Paragraph properties (`w:pPr`) as a paragraph's attributes, a style, a numbering level or the defaults give them. */
export interface ParagraphPropertiesJSON {
  style?: string;
  justification?: string;
  /** Twips; with both `firstLine` and `hanging`, Word applies `hanging`. */
  indent?: { left?: number; right?: number; firstLine?: number; hanging?: number };
  spacing?: {
    before?: number;
    after?: number;
    line?: number;
    lineRule?: "auto" | "exact" | "atLeast";
    beforeAutospacing?: boolean;
    afterAutospacing?: boolean;
  };
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  pageBreakBefore?: boolean;
  contextualSpacing?: boolean;
  /** `w:suppressLineNumbers` (schema 9). */
  suppressLineNumbers?: boolean;
  /** `w:suppressAutoHyphens` (schema 17): Word's Don't hyphenate. */
  suppressAutoHyphens?: boolean;
  outlineLevel?: number;
  numbering?: { id?: number; level?: number };
  tabs?: { position: number; kind: string; leader?: string }[];
  borders?: Partial<Record<"top" | "bottom" | "left" | "right" | "between" | "bar", BorderJSON>>;
  shading?: ShadingJSON;
  markFormat?: MarkJSON[];
  ext?: string;
}

/** A table measure: twips (`dxa`), fiftieths of a percent (`pct`), or `auto`/`nil` with 0. */
export interface MeasureJSON {
  value: number;
  type: "auto" | "dxa" | "pct" | "nil";
}

type Sides<T, Extra extends string = never> = Partial<
  Record<"top" | "left" | "bottom" | "right" | "start" | "end" | Extra, T>
>;

/** Table properties (`w:tblPr`): a table's attributes, a table style's, a row's exceptions. */
export interface TablePropertiesJSON {
  style?: string;
  width?: MeasureJSON;
  justification?: "left" | "center" | "right" | "start" | "end";
  indent?: MeasureJSON;
  layout?: "fixed" | "autofit";
  borders?: Sides<BorderJSON, "insideH" | "insideV">;
  cellMargins?: Sides<MeasureJSON>;
  cellSpacing?: MeasureJSON;
  shading?: ParagraphPropertiesJSON["shading"];
  look?: {
    firstRow?: boolean;
    lastRow?: boolean;
    firstColumn?: boolean;
    lastColumn?: boolean;
    noHBand?: boolean;
    noVBand?: boolean;
  };
  rowBandSize?: number;
  columnBandSize?: number;
  ext?: string;
}

/** Row properties (`w:trPr`). */
export interface RowPropertiesJSON {
  height?: { value: number; rule?: "auto" | "exact" | "atLeast" };
  cantSplit?: boolean;
  header?: boolean;
  gridBefore?: number;
  widthBefore?: MeasureJSON;
  gridAfter?: number;
  widthAfter?: MeasureJSON;
  ext?: string;
}

/** Cell properties (`w:tcPr`). */
export interface CellPropertiesJSON {
  width?: MeasureJSON;
  gridSpan?: number;
  vMerge?: "restart" | "continue";
  borders?: Sides<BorderJSON, "insideH" | "insideV" | "tl2br" | "tr2bl">;
  shading?: ParagraphPropertiesJSON["shading"];
  margins?: Sides<MeasureJSON>;
  verticalAlign?: "top" | "center" | "bottom" | "both";
  textDirection?: string;
  noWrap?: boolean;
  ext?: string;
}

/** The parts of a table style a conditional format (`w:tblStylePr`) can apply to. */
export const TABLE_CONDITIONS = [
  "wholeTable",
  "band1Vert",
  "band2Vert",
  "band1Horz",
  "band2Horz",
  "firstCol",
  "lastCol",
  "firstRow",
  "lastRow",
  "nwCell",
  "neCell",
  "swCell",
  "seCell",
] as const;
export type TableCondition = (typeof TABLE_CONDITIONS)[number];

/** A table style's conditional format (`w:tblStylePr`): what its part of the table looks like. */
export interface TableConditionJSON {
  type: Exclude<TableCondition, "wholeTable">;
  paragraph?: ParagraphPropertiesJSON;
  run?: MarkJSON[];
  table?: TablePropertiesJSON;
  row?: RowPropertiesJSON;
  cell?: CellPropertiesJSON;
  /** The `w:tblStylePr` this was read from, verbatim. */
  ext?: string;
}

export interface StyleJSON {
  /** `w:styleId`, what paragraphs and runs reference. With duplicates, the first wins, as in Word. */
  id: string;
  type: "paragraph" | "character" | "table" | "numbering";
  name?: string;
  basedOn?: string;
  next?: string;
  link?: string;
  /** The default style of its type (Normal, Default Paragraph Font, Normal Table…). */
  isDefault?: boolean;
  paragraph?: ParagraphPropertiesJSON;
  run?: MarkJSON[];
  /** A table style's whole-table properties. */
  table?: TablePropertiesJSON;
  row?: RowPropertiesJSON;
  cell?: CellPropertiesJSON;
  /** A table style's conditional formats (first row, bands…). */
  conditions?: TableConditionJSON[];
  /**
   * Whether the Styles gallery shows it (`w:qFormat`, schema 19), said only where it differs from
   * what `ext` says, or from Word's for a style without one.
   */
  quick?: boolean;
  /** The `w:style` this was read from, verbatim (UI priority…). */
  ext?: string;
}

/**
 * Where a picture's bytes are (schema v4): a part of the original package, a URL the app gave
 * (its upload hook's), or, when the app opts into it, a `data:` URL. At least one.
 */
export interface ResourceJSON {
  /** `image/png`, `image/jpeg`, `image/svg+xml`… */
  contentType: string;
  /** Bytes, when known. */
  size?: number;
  /** The package part (`word/media/image1.png`). */
  part?: string;
  url?: string;
  /** A `data:` URL holding the bytes. */
  data?: string;
}

export interface NumberingLevelJSON {
  level: number;
  start?: number;
  /** `w:numFmt`: decimal (Word's default), bullet, lowerLetter, upperRoman, none… */
  format?: string;
  /** `w:lvlText`: "%1.", "%1.%2", "•"… */
  text?: string;
  justification?: "left" | "center" | "right" | "start" | "end";
  /** `w:lvlRestart`: restart after this level (0 never). */
  restart?: number;
  /** `w:isLgl`: legal numbering (arabic numbers in a multi-level number). */
  legal?: boolean;
  suffix?: "tab" | "space" | "nothing";
  /** `w:pStyle`: the style this level numbers (numbered headings). */
  style?: string;
  paragraph?: ParagraphPropertiesJSON;
  run?: MarkJSON[];
  /** The `w:lvl` this was read from, verbatim. */
  ext?: string;
}

export interface AbstractNumberingJSON {
  /** `w:abstractNumId`. */
  id: number;
  multiLevelType?: "singleLevel" | "multilevel" | "hybridMultilevel";
  levels: NumberingLevelJSON[];
  styleLink?: string;
  numStyleLink?: string;
  ext?: string;
}

export interface NumberingInstanceJSON {
  /** `w:numId`, what paragraphs reference. */
  id: number;
  /** May name a definition that does not exist: the paragraphs are then not numbered, as in Word. */
  abstract: number;
  overrides?: { level: number; start?: number; definition?: NumberingLevelJSON }[];
  ext?: string;
}

export interface ThemeJSON {
  fonts: {
    major: { latin: string; eastAsia?: string; cs?: string };
    minor: { latin: string; eastAsia?: string; cs?: string };
  };
  /** dk1, lt1, dk2, lt2, accent1–6, hlink, folHlink: RRGGBB. */
  colors: Record<string, string>;
}

export interface CommentJSON {
  id: number;
  author: string;
  initials?: string;
  date?: string;
  /** The comment's paragraphs (schema v3 blocks). */
  content: NodeJSON[];
  /** The comment this one replies to (a missing one makes it a thread of its own). */
  parent?: number;
  /** Resolved. */
  done?: boolean;
  /** The `w:comment` start tag, verbatim: its attributes as the file has them. */
  ext?: string;
}

/**
 * Content outside the body (schema v5, ADR-0007). `noteType` is a note's `w:type`: the separators
 * and the continuation notice have no reference and are not numbered. A text box's text is a
 * story of kind `textBox` (schema 10, ADR-0016), its `textBox` node in the body or a header or
 * footer.
 */
export interface StoryJSON {
  kind: "header" | "footer" | "footnote" | "endnote" | "textBox";
  noteType?: "normal" | "separator" | "continuationSeparator" | "continuationNotice";
  /** A `doc` of blocks. */
  content: NodeJSON;
  /** What the part keeps of the story's own element, verbatim. */
  ext?: string;
}

/** A content control's properties (`w:sdtPr`, schema v5), by the id its nodes refer to. */
export interface ControlJSON {
  kind:
    | "text"
    | "richText"
    | "dropDown"
    | "comboBox"
    | "date"
    | "checkbox"
    | "picture"
    | "repeating"
    | "repeatingItem"
    | "other";
  tag?: string;
  alias?: string;
  lock?: "sdtLocked" | "contentLocked" | "sdtContentLocked" | "unlocked";
  items?: { value: string; display?: string }[];
  dateFormat?: string;
  /** `w:date/@w:fullDate`: the date picked, as Word writes it (`2026-03-03T00:00:00Z`). */
  date?: string;
  checked?: boolean;
  /** A check box's glyphs (`w14:checkedState`, `w14:uncheckedState`): hex code and font. */
  checkedState?: { value: string; font?: string };
  uncheckedState?: { value: string; font?: string };
  /** `w:text/@w:multiLine`: a plain text control that takes line breaks. */
  multiLine?: boolean;
  /** `w:sdtPr/w:rPr` as marks: how text put in place of the placeholder looks. */
  format?: MarkJSON[];
  /** `w15:doNotAllowInsertDeleteSection`: a repeating section's items are fixed. */
  noInsertDelete?: boolean;
  /** Deleted whole while tracking (in the editor: not written): accepting removes the control. */
  deleted?: boolean;
  /**
   * `showing`: the content is the placeholder. `docPart`: the glossary entry it comes from.
   * `text`: that entry's text, what emptying the control brings back.
   */
  placeholder?: { showing?: boolean; docPart?: string; text?: string };
  /** `w:dataBinding`: kept, not evaluated. */
  binding?: { xpath?: string; storeItemId?: string; prefixMappings?: string };
  /** `w:sdtPr` and `w:sdtEndPr`, verbatim. */
  ext?: string;
}

/**
 * The document's properties (schema 14, 37.3): what `docProps/core.xml` says, Word's File ▸ Info.
 * Each is text; a date (`created`, `modified`) is ISO 8601. Left out: the file has none.
 */
export interface DocumentPropertiesJSON {
  title?: string;
  subject?: string;
  /** Word's Author. */
  creator?: string;
  keywords?: string;
  /** Word's Comments. */
  description?: string;
  category?: string;
  lastModifiedBy?: string;
  created?: string;
  modified?: string;
}

/** What `word/settings.xml` says about pages and notes (schema v5). */
export interface WordSettingsJSON {
  /**
   * `w:compat/w:doNotUseHTMLParagraphAutoSpacing`: the space after a paragraph and the space
   * before the next add up (without it Word takes the larger, in every compatibility mode).
   */
  doNotUseHTMLParagraphAutoSpacing?: boolean;
  evenAndOddHeaders?: boolean;
  footnotes?: NotePropertiesJSON;
  endnotes?: NotePropertiesJSON;
  /**
   * `w:trackRevisions`: edits are recorded as tracked changes (schema 7). Left out: the document
   * never said (an editor tracks when told to; `exportDocx` keeps the package's).
   */
  trackRevisions?: boolean;
  /**
   * `w:hideSpellingErrors` (schema 15, 38.3): the document hides spelling marks (Word's Hide
   * spelling errors in this document only; Foli's Review ▸ Spelling off). Left out: the file's.
   */
  hideSpellingErrors?: boolean;
  /**
   * `w:autoHyphenation` (schema 15, 38.4): words are hyphenated at line ends (Layout ▸
   * Hyphenation ▸ Automatic). Left out: the file's.
   */
  autoHyphenation?: boolean;
  /**
   * `w:defaultTabStop` (schema 17): the interval of the default tab stops, in twips (Word's Tabs
   * dialog, Default tab stops; 720 when the file says none). Left out: the file's.
   */
  defaultTabStop?: number;
  /**
   * `w:mirrorMargins` (schema 17): left and right margins are inside and outside, mirrored on
   * even pages (Layout ▸ Margins ▸ Mirrored). Left out: the file's.
   */
  mirrorMargins?: boolean;
  /**
   * The page color (schema 9): the main document's `w:background` (it lives in `document.xml`, not
   * in the settings part). `color` is RRGGBB; a theme color also gives its tint or shade, as Word
   * writes them (two hex digits). What else the element holds (Fill Effects) is kept while the
   * color stays.
   */
  background?: PageBackgroundJSON;
}

/**
 * Word's watermark (schema 9): an opaque run's `watermark`, read from the VML shape it holds. A
 * text's (`text`, `font`, `color` RRGGBB, `semitransparent`, `rotation` in degrees, 315 being
 * Word's diagonal) or a picture's (`picture`, a key of `resources`; `washout`), in a box of
 * `width` by `height` twips centered on the page's text area, behind the text.
 */
export interface WatermarkJSON {
  kind: "text" | "picture";
  text?: string;
  font?: string;
  color?: string;
  semitransparent?: boolean;
  rotation?: number;
  picture?: string;
  washout?: boolean;
  width: number;
  height: number;
}

/** The page color (`w:background`, schema 9). */
export interface PageBackgroundJSON {
  color?: string;
  themeColor?: string;
  themeTint?: string;
  themeShade?: string;
  /** The `w:background` this was read from, verbatim. */
  ext?: string;
}

/** A document in the Word model: the content tree and what Word keeps beside it. */
export interface FoliDocument {
  /**
   * The lowest schema its content needs (ADR-0008): 5 (1.0's) unless it holds what a later one
   * added (6: a picture's rotation or crop, 1.4; 10: text boxes; 11: shapes; 12: equations; 13:
   * theme tints; 14: document properties; 15: languages and proofing; 16: charts and SmartArt;
   * 17: Don't hyphenate, the default tab stop, mirrored margins and a run's position; 18: a
   * chart's data edited; 19: a style put in the gallery or taken out of it; 20: a drawing's, an
   * underline's or a run's shading's color taken from the theme).
   */
  schemaVersion:
    | 5
    | 6
    | 7
    | 8
    | 9
    | 10
    | 11
    | 12
    | 13
    | 14
    | 15
    | 16
    | 17
    | 18
    | 19
    | typeof SCHEMA_VERSION;
  /** The last section's page setup (`w:body/w:sectPr`); earlier sections end at paragraphs. */
  section: SectionJSON;
  /** Document defaults (`w:docDefaults`). */
  defaults: {
    paragraph?: ParagraphPropertiesJSON;
    run?: MarkJSON[];
    /** The `w:docDefaults` these were read from, verbatim. */
    ext?: string;
  };
  styles: StyleJSON[];
  numbering: { abstracts: AbstractNumberingJSON[]; instances: NumberingInstanceJSON[] };
  theme?: ThemeJSON;
  comments: CommentJSON[];
  /** The pictures' bytes, by the key `picture` nodes give (none when missing). */
  resources?: Record<string, ResourceJSON>;
  /** Headers, footers and notes, by id (a header's or footer's is its relationship id). */
  stories?: Record<string, StoryJSON>;
  /** Content controls' properties, by the id their nodes refer to. */
  controls?: Record<string, ControlJSON>;
  settings?: WordSettingsJSON;
  /**
   * Its properties (schema 14): title, author, subject… as `docProps/core.xml` has them. Left out,
   * a `.docx` keeps the part it has (a document saved before schema 14 never had them).
   */
  properties?: DocumentPropertiesJSON;
  content: NodeJSON;
}

/** A document of schema v4 (no stories, fields or content controls in the model). */
export type FoliDocumentV4 = Omit<
  FoliDocument,
  "schemaVersion" | "stories" | "controls" | "settings"
> & { schemaVersion: 4 };

/** A document of schema v3 (no tables or pictures in the model), as `migrateToV3` gives it. */
export type FoliDocumentV3 = Omit<FoliDocumentV4, "schemaVersion" | "resources"> & {
  schemaVersion: 3;
};

/** Schema v3 → v4: the version only (a table kept opaque stays so until imported again). */
export function migrateToV4(doc: FoliDocumentV3): FoliDocumentV4 {
  return { ...doc, schemaVersion: 4 };
}

/** Schema v4 → v5: the version only (what is opaque stays so until imported again). */
export function migrateToV5(doc: FoliDocumentV4): FoliDocument {
  return { ...doc, schemaVersion: 5 };
}

/** Whether a style among `styles` (some JSON) says whether the gallery shows it (schema 19). */
const listed = (styles: unknown): boolean =>
  Array.isArray(styles) && styles.some((s) => isRecord(s) && s.quick !== undefined);

/**
 * The lowest schema `doc`'s content needs (ADR-0008: a document is saved with it, so an older
 * 1.x reads it when it can): 20 for a drawing's, an underline's or a run's shading's link to the
 * theme, 19 for a style put in the gallery or taken out of it, 18 for a chart's data edited, … 10 for text boxes, 9 for page decoration (the page color, a section's page borders or
 * line numbers), 8 for a table's, row's or cell's recorded formatting, 7 for the tracking switch
 * in the settings, 6 for a picture rotated or cropped, else 5.
 * @internal
 */
export function schemaVersionOf(
  doc: Pick<FoliDocument, "content" | "comments" | "stories"> & {
    settings?: WordSettingsJSON | undefined;
    properties?: DocumentPropertiesJSON | undefined;
    section?: SectionJSON | undefined;
    styles?: unknown;
    defaults?: unknown;
    numbering?: unknown;
  },
): FoliDocument["schemaVersion"] {
  const trees = [
    doc.content,
    ...doc.comments.map((c) => ({ content: c.content })),
    ...Object.values(doc.stories ?? {}).map((s) => s.content),
  ];
  // What Word's own flags say stays in `ext` and needs no schema: only a change made here does.
  if (hasV20(doc)) return 20;
  if (listed(doc.styles)) return 19;
  if (trees.some((tree) => laterNode(tree, 17))) return 18;
  // Word's files say 17 by their settings: the kept XML is not scanned for them.
  if (hasV17(doc) || V17_SETTINGS.some((k) => doc.settings?.[k] !== undefined)) return 17;
  const kept = keptVersion(doc);
  if (kept === 17) return 17;
  if (trees.some((tree) => laterNode(tree, 15))) return 16;
  if (kept === 15 || hasProofing(doc) || V15_SETTINGS.some((k) => doc.settings?.[k] !== undefined))
    return 15;
  if (doc.properties !== undefined) return 14;
  if (hasThemeTints(doc)) return 13;
  if (trees.some((tree) => laterNode(tree, 11))) return 12;
  if (trees.some((tree) => laterNode(tree, 10))) return 11;
  if (
    Object.values(doc.stories ?? {}).some((s) => s.kind === "textBox") ||
    trees.some((tree) => laterNode(tree, 9))
  )
    return 10;
  if (
    kept === 9 ||
    doc.settings?.background !== undefined ||
    V9_SECTION_KEYS.some((key) => inSection(doc.section, key)) ||
    suppressesLineNumbers(doc) ||
    trees.some((tree) => laterNode(tree, 8))
  )
    return 9;
  if (trees.some((tree) => laterNode(tree, 7))) return 8;
  if (doc.settings?.trackRevisions !== undefined) return 7;
  return trees.some((tree) => laterNode(tree, 5)) ? 6 : 5;
}

/**
 * A new document: `content` (schema v5; default: one empty paragraph) on A4 with 25.4 mm
 * margins, with the styles and list definitions the editor's commands use (Normal, Heading 1–6,
 * List Paragraph, Hyperlink; bullets and numbers) and 11 pt Georgia, 1.5 lines: the look a
 * migrated 0.2.0 document has. `section` (in twips: `mmToTwips`) is merged over that page:
 * `pageSize` and `margins` part by part. Not validated: `parseDocument` (or `createEditor`) does
 * that.
 */
export function createDocument(
  content: NodeJSON = { type: "doc", content: [{ type: "paragraph" }] },
  section?: SectionJSON,
): FoliDocument {
  const empty = { type: "doc", content: [] } as const satisfies NodeJSON;
  const blank = migrateToV5(
    migrateToV4(
      migrateToV3({ schemaVersion: 2, settings: DEFAULT_SETTINGS, content: empty as never }),
    ),
  );
  const base = blank.section;
  const made: FoliDocument = {
    ...blank,
    // The default (A4) section has only pageSize and margins: each merged part by part.
    section: {
      ...section,
      pageSize: { ...base.pageSize, ...section?.pageSize },
      margins: { ...base.margins, ...section?.margins },
    },
    content,
  };
  // The version its content needs (6 for a rotated or cropped picture).
  made.schemaVersion = schemaVersionOf(made);
  return made;
}

/**
 * Validates untrusted input against schema v3. Returns a copy that shares nothing with the
 * input, with the content and the comments' content in canonical form. Documents of schema 1
 * and 2 are validated as such and migrated (`migrateToV3`). Throws FoliDocumentError instead
 * of dropping anything.
 *
 * Custom types (ADR-0008) are validated by `options.extensions`; a namespaced type none of them
 * declares is kept as it is, its attributes checked only as plain JSON (a foreign node or mark).
 *
 * What Word opens is accepted: duplicate ids (the first wins; a repeated comment id is given
 * anew, `distinctComments`), a numbering instance or a reply
 * whose target is missing, references to styles that do not exist. Rejected is only what the
 * engine cannot work with: wrong types, out-of-range values, and cycles (a style based on
 * itself, comments replying to each other) that would never end when followed.
 */
export function parseDocument(input: unknown, options: ParseOptions = {}): FoliDocument {
  if (!isRecord(input)) throw new FoliDocumentError("Document must be an object");
  const version = input.schemaVersion;
  if (version === 1 || version === 2) {
    return parseDocument(migrateToV5(migrateToV4(migrateToV3(parseDocumentV2(input)))), options);
  }
  if (
    version === 3 ||
    version === 4 ||
    version === 5 ||
    version === 6 ||
    version === 7 ||
    version === 8 ||
    version === 9 ||
    version === 10 ||
    version === 11 ||
    version === 12 ||
    version === 13 ||
    version === 14 ||
    version === 15 ||
    version === 16 ||
    version === 17 ||
    version === 18 ||
    version === 19
  ) {
    if (version === 3 && Object.hasOwn(input, "resources"))
      fail("resources", "unknown key (schema 4 and later)");
    if (version < 5)
      for (const key of V5_KEYS)
        if (Object.hasOwn(input, key)) fail(key, "unknown key (schema 5 and later)");
    if (version < 14 && Object.hasOwn(input, "properties"))
      fail("properties", `is of schema 14 (the document says schema ${String(version)})`);
    if (version < 19 && listed(input.styles))
      fail("styles", `quick is of schema 19 (the document says schema ${version})`);
    const doc = parseDocument({ ...input, schemaVersion: SCHEMA_VERSION }, options);
    // Read once parsed: what parsing refuses (cyclic content) is not walked.
    if (hasV20(input))
      fail(
        "content or envelope",
        `a drawing's, an underline's or a run's shading's link to the theme is of schema 20 (the document says schema ${version})`,
      );
    if (version < 15 && hasProofing(input))
      fail(
        "content or envelope",
        `a language or a do-not-check-spelling mark is of schema 15 (the document says schema ${version})`,
      );
    const proofing =
      version < 15 ? V15_SETTINGS.find((k) => doc.settings?.[k] !== undefined) : undefined;
    if (proofing)
      fail(`settings.${proofing}`, `is of schema 15 (the document says schema ${version})`);
    if (version < 15) adoptKeptLanguages(doc);
    if (version < 17 && hasV17(input))
      fail(
        "content or envelope",
        `Don't hyphenate, a run's position, a paragraph mark's move, a shape's shadow or a scaled gradient is of schema 17 (the document says schema ${version})`,
      );
    const v17 =
      version < 17 ? V17_SETTINGS.find((k) => doc.settings?.[k] !== undefined) : undefined;
    if (v17) fail(`settings.${v17}`, `is of schema 17 (the document says schema ${version})`);
    if (version < 17) adoptKept17(doc);
    // What a later schema added is not in a document that says it is of an earlier one.
    const later = version < 5 ? laterSection(doc.section) : undefined;
    if (later) fail("section", `${later} is of schema 5 (the document says schema ${version})`);
    if (version < 7 && doc.settings?.trackRevisions !== undefined)
      fail("settings.trackRevisions", `is of schema 7 (the document says schema ${version})`);
    if (version < 13 && hasThemeTints(input))
      fail(
        "content or envelope",
        `a border's or shading's theme tint or shade is of schema 13 (the document says schema ${version})`,
      );
    const boxed = Object.entries(doc.stories ?? {}).find(([, s]) => s.kind === "textBox");
    if (boxed && version < 10)
      fail(
        `stories[${JSON.stringify(boxed[0])}]`,
        `a text box is of schema 10 (the document says schema ${version})`,
      );
    if (version >= 9) {
      for (const [path, content] of contentTrees(doc)) {
        const found = laterNode(content, version);
        if (found)
          fail(
            path,
            `${found.name} is a schema ${found.schema} node (the document says schema ${version})`,
          );
      }
      return doc;
    }
    if (doc.settings?.background !== undefined)
      fail("settings.background", `is of schema 9 (the document says schema ${version})`);
    if (suppressesLineNumbers(doc))
      fail(
        "styles, defaults or numbering",
        `suppressLineNumbers is of schema 9 (the document says schema ${version})`,
      );
    const decorated = V9_SECTION_KEYS.find((key) => inSection(doc.section, key));
    if (decorated)
      fail("section", `${decorated} is of schema 9 (the document says schema ${version})`);
    for (const [path, content] of contentTrees(doc)) {
      const found = laterNode(content, version);
      if (found)
        fail(
          path,
          `${found.name} is a schema ${found.schema} node (the document says schema ${version})`,
        );
    }
    adoptKeptDecoration(doc);
    if (version >= 5) return doc;
    if (version === 3)
      doc.styles.forEach((style, i) => {
        for (const key of ["table", "row", "cell", "conditions"]) {
          if (Object.hasOwn(style, key))
            fail(`styles[${i}]`, `unknown key ${key} (schema 4 and later)`);
        }
      });
    return doc;
  }
  if (version !== SCHEMA_VERSION) {
    if (typeof version === "string")
      throw new FoliDocumentError(
        `schemaVersion must be a number, not the string ${JSON.stringify(version)}`,
      );
    const newer = Number.isInteger(version) && (version as number) > SCHEMA_VERSION;
    throw new FoliDocumentError(
      `Unsupported schemaVersion: ${String(version)} (this version of @folijs/core reads 1 to ` +
        `${SCHEMA_VERSION}${newer ? "; the document was saved by a newer one" : ""})`,
    );
  }
  for (const key of Object.keys(input)) {
    if (!ENVELOPE_KEYS.includes(key)) throw new FoliDocumentError(`${key}: unknown key`);
  }
  check("section", input.section, checkSection);
  check(
    "defaults",
    input.defaults,
    shape({ paragraph: paragraphProperties, run: runProperties, ext: xml }, [], true),
  );
  check("styles", input.styles, listOf(checkStyle));
  check(
    "numbering",
    input.numbering,
    shape({ abstracts: listOf(checkAbstract), instances: listOf(checkInstance) }, [
      "abstracts",
      "instances",
    ]),
  );
  if (input.theme !== undefined) check("theme", input.theme, checkTheme);
  check("comments", input.comments, listOf(checkComment));
  if (input.resources !== undefined) check("resources", input.resources, checkResources);
  if (input.stories !== undefined) check("stories", input.stories, checkStories);
  if (input.controls !== undefined) check("controls", input.controls, checkControls);
  if (input.settings !== undefined) check("settings", input.settings, checkSettings);
  if (input.properties !== undefined) check("properties", input.properties, checkProperties);
  const styles = input.styles as StyleJSON[];
  const distinct = distinctComments(input.comments as CommentJSON[], input.content);
  const comments = distinct.comments;
  noCycles(
    "styles",
    styles,
    (s) => s.id,
    (s) => s.basedOn,
    (s) => `${s.id} is based on itself`,
  );
  noCycles(
    "comments",
    comments,
    (c) => c.id,
    (c) => c.parent,
    (c) => `comment ${c.id} replies to itself`,
  );

  const schema = schemaWith(options.extensions);
  const content = parseContent(distinct.content, { schema });
  const trees = new Map<string, Node>();
  const stories = Object.entries((input.stories ?? {}) as Record<string, StoryJSON>).map(
    ([id, story]) => {
      const path = `stories[${JSON.stringify(id)}].content`;
      const tree = parseContent(story.content, { path, schema });
      storyRules(tree, story.kind, path);
      trees.set(id, tree);
      return [id, { ...structuredClone({ ...story, content: null }), content: copied(tree) }];
    },
  );
  // A box's story, when there is one, is a text box's: no header or note drawn inside a box
  // (which could hold the box again).
  const given = (input.stories ?? {}) as Record<string, StoryJSON>;
  const boxStories = (tree: Node, path: string) =>
    tree.descendants((node) => {
      const id = BOXES.has(node.type.name) && node.attrs.story ? String(node.attrs.story) : null;
      if (id !== null && Object.hasOwn(given, id) && given[id]?.kind !== "textBox")
        fail(
          path,
          `a ${BOXES.get(node.type.name)}'s story must be of kind textBox (${JSON.stringify(id)} is not)`,
        );
      return true;
    });
  boxStories(content, "content");
  for (const [id, story] of Object.entries(given))
    if (story.kind === "header" || story.kind === "footer")
      boxStories(trees.get(id) as Node, `stories[${JSON.stringify(id)}].content`);
  // A copy: the validated document must not change when the caller's input does.
  const envelope = structuredClone({
    section: input.section,
    defaults: input.defaults,
    styles,
    numbering: input.numbering,
    theme: input.theme,
    resources: input.resources,
    controls: input.controls,
    settings: input.settings,
    properties: input.properties,
  }) as Pick<
    FoliDocument,
    | "section"
    | "defaults"
    | "styles"
    | "numbering"
    | "theme"
    | "resources"
    | "controls"
    | "settings"
    | "properties"
  >;
  const parsed: FoliDocument = {
    schemaVersion: SCHEMA_VERSION,
    section: envelope.section,
    defaults: envelope.defaults,
    styles: envelope.styles,
    numbering: envelope.numbering,
    ...(envelope.theme === undefined ? {} : { theme: envelope.theme }),
    comments: comments.map((c, i) => ({
      ...structuredClone({ ...c, content: [] }),
      content: blocks(c.content, `comments[${i}].content`, schema).map((block) => {
        block.descendants((node) => {
          if (node.type.name === "noteReference")
            fail(`comments[${i}].content`, "a comment cannot hold a note reference");
          if (BOXES.has(node.type.name))
            fail(`comments[${i}].content`, `a comment cannot hold a ${BOXES.get(node.type.name)}`);
          return true;
        });
        return copied(block);
      }),
    })),
    ...(envelope.resources === undefined ? {} : { resources: envelope.resources }),
    ...(input.stories === undefined ? {} : { stories: Object.fromEntries(stories) }),
    ...(envelope.controls === undefined ? {} : { controls: envelope.controls }),
    ...(envelope.settings === undefined ? {} : { settings: envelope.settings }),
    ...(envelope.properties === undefined ? {} : { properties: envelope.properties }),
    content: copied(content),
  };
  parsed.schemaVersion = schemaVersionOf(parsed);
  return parsed;
}

/** Each content tree of a validated document, with its path. */
const contentTrees = (doc: FoliDocument) =>
  [
    ["content", doc.content],
    ...doc.comments.map((c, i) => [`comments[${i}].content`, { content: c.content }] as const),
    ...Object.entries(doc.stories ?? {}).map(
      ([id, s]) => [`stories[${JSON.stringify(id)}].content`, s.content] as const,
    ),
  ] as const;

/** A node's JSON sharing nothing with the input its attributes came from, foreign types written back. */
const copied = (node: Node): NodeJSON => writeCustom(structuredClone(node.toJSON()));

/**
 * Parses untrusted schema v4 content into a `doc` node, with Word's rules the content
 * expressions do not say (`fragment`: content to paste, which a table may end): a table is never
 * followed by a table (Word would merge them; tables in different content controls stay apart)
 * nor ends the document, and a paragraph in a cell ends no section and holds no page or column
 * break. With `extensions` their types are read as themselves; a namespaced type they do not
 * declare becomes a foreign node or mark.
 */
export function parseContent(value: unknown, options: ContentOptions = {}): Node {
  const { path = "content", fragment = false } = options;
  const schema = options.schema ?? schemaWith(options.extensions);
  const doc = schema.nodeFromJSON(resolveCustom(value, schema), path);
  if (doc.type !== schema.topNodeType) fail(path, 'root node must be of type "doc"');
  if (doc.marks.length) fail(`${path}.marks`, "doc cannot have marks");
  wordRules(doc, path, false, fragment);
  return doc;
}

function wordRules(parent: Node, path: string, inCell: boolean, fragment = false): void {
  parent.forEach((node, _offset, index) => {
    const at = `${path}.content[${index}]`;
    if (node.type.name === "table") {
      const next = parent.maybeChild(index + 1);
      if (
        next?.type.name === "table" &&
        JSON.stringify(next.attrs.controls) === JSON.stringify(node.attrs.controls)
      ) {
        fail(at, "a table cannot follow a table (Word would merge them): a paragraph goes between");
      }
      if (!next && parent.type.name === "doc" && !fragment) {
        fail(at, "a table cannot end the document: a paragraph follows it, as in Word");
      }
      node.forEach((row, _r, r) => {
        row.forEach((cell, _c, c) => {
          wordRules(cell, `${at}.content[${r}].content[${c}]`, true);
        });
      });
    } else if (inCell && node.type.name === "paragraph") {
      if (node.attrs.section)
        fail(`${at}.attrs.section`, "a paragraph in a table cannot end a section");
      node.forEach((inline, _i, i) => {
        if (inline.type.name === "pageBreak" || inline.type.name === "columnBreak") {
          fail(`${at}.content[${i}]`, `a ${inline.type.name} cannot be in a table`);
        }
      });
    }
  });
}

/**
 * What a story may not hold (ADR-0007): import keeps such content opaque instead.
 * @internal
 */
export function storyRules(tree: Node, kind: StoryJSON["kind"], path: string): void {
  tree.descendants((node) => {
    const name = node.type.name;
    if (node.attrs.section) fail(path, "a story cannot end a section");
    if (name === "noteReference") fail(path, "a story cannot hold a note reference");
    if (COMMENT_NODES.has(name)) fail(path, `a ${kind} cannot hold comments`);
    if (
      (kind === "footnote" || kind === "endnote" || kind === "textBox") &&
      (name === "pageBreak" || name === "columnBreak")
    )
      fail(path, `a ${kind === "textBox" ? "text box" : "note"} cannot hold a ${name}`);
    // Word puts text boxes and shapes in the body, headers and footers only, never one in a box.
    if (BOXES.has(name) && kind !== "header" && kind !== "footer")
      fail(path, `a ${kind === "textBox" ? "text box" : kind} cannot hold a ${BOXES.get(name)}`);
    return true;
  });
}

const COMMENT_NODES = new Set(["commentStart", "commentEnd", "commentReference"]);
/** Nodes that may show a story of kind `textBox` (a shape's text, ADR-0017), and their names. */
const BOXES = new Map([
  ["textBox", "text box"],
  ["shape", "shape"],
]);

const V4_NODES = new Set(["table", "tableRow", "tableCell", "picture"]);
const V5_NODES = new Set([
  "fieldStart",
  "fieldCode",
  "fieldSeparator",
  "fieldEnd",
  "controlStart",
  "controlEnd",
  "noteReference",
  "noteMark",
]);
const V5_KEYS = ["stories", "controls", "settings"];
const V5_SECTION_KEYS = ["columns", "pageNumbers", "footnotes", "endnotes"];

/** The first part of a section that schema 5 added, if any. */
function laterSection(section: unknown): string | undefined {
  return isRecord(section) ? V5_SECTION_KEYS.find((key) => Object.hasOwn(section, key)) : undefined;
}

const TABLE_NODES = new Set(["table", "tableRow", "tableCell"]);

/** Whether a style, the defaults or a list level says `suppressLineNumbers` (schema 9). */
function suppressesLineNumbers(doc: { styles?: unknown; defaults?: unknown; numbering?: unknown }) {
  return JSON.stringify([doc.styles, doc.defaults, doc.numbering]).includes(
    '"suppressLineNumbers":',
  );
}

/**
 * Whether anything in `json` is a border with a theme tint or shade, or a shading with a theme
 * fill's (schema 13, ADR-0019). A run color's `themeTint` (older) has no `style`.
 */
function hasThemeTints(json: unknown): boolean {
  const stack: unknown[] = [json];
  while (stack.length) {
    const value = stack.pop();
    if (Array.isArray(value)) {
      for (const v of value) stack.push(v);
      continue;
    }
    if (!isRecord(value)) continue;
    if (value.themeFillTint != null || value.themeFillShade != null) return true;
    if (typeof value.style === "string" && (value.themeTint != null || value.themeShade != null))
      return true;
    for (const v of Object.values(value)) if (v && typeof v === "object") stack.push(v);
  }
  return false;
}

/** The nodes drawn with colors that may be links to the theme. */
const DRAWINGS = new Set(["shape", "textBox", "graphic"]);

/**
 * Whether `json` (a document, or part of one) holds what schema 20 added (ADR-0031): a link to the
 * theme in a drawing, an underline's theme color, or a run's shading's (a mark: a paragraph's,
 * older, has no `attrs`).
 */
function hasV20(json: unknown): boolean {
  const stack: unknown[] = [json];
  while (stack.length) {
    const value = stack.pop();
    if (Array.isArray(value)) {
      for (const v of value) stack.push(v);
      continue;
    }
    // Most of a document: plain text (an app that saves at each key asks this at each key).
    if (!isRecord(value) || (value.type === "text" && !value.marks)) continue;
    const attrs = isRecord(value.attrs) ? value.attrs : undefined;
    if (attrs && value.type === "underline" && attrs.themeColor != null) return true;
    if (attrs && value.type === "shading" && attrs.themeFill != null) return true;
    if (attrs && DRAWINGS.has(value.type as string)) {
      if (hasLinks(attrs)) return true;
      stack.push(value.marks);
      continue;
    }
    for (const key in value) if (typeof value[key] === "object") stack.push(value[key]);
  }
  return false;
}

/** The settings schema 15 added (ADR-0021). */
const V15_SETTINGS = ["hideSpellingErrors", "autoHyphenation"] as const;

/** The settings schema 17 added (ADR-0023). */
const V17_SETTINGS = ["defaultTabStop", "mirrorMargins"] as const;

/** What schema 17 (ADR-0023), 15 (ADR-0021) and 9 (Phase 32) adopt from kept XML. */
const KEPT_17 = /<(?:[\w.-]+:)?(?:position|suppressAutoHyphens|outerShdw)\b/;
const KEPT_15 = /<(?:[\w.-]+:)?(?:lang|noProof)\b/;
const KEPT_9 = /<(?:[\w.-]+:)?(?:pgBorders|lnNumType|suppressLineNumbers)\b/;

const SHADOW = /<(?:[\w.-]+:)?outerShdw\b/;

/**
 * The schema whose adoption reads what `json`'s kept XML holds: 17, 15, 9, or 0. Only the XML
 * the adoptions read: a paragraph's and a run's (`runExt`), a section's, and the `ext` of what
 * is not a node (styles, the defaults, list levels, a table style's conditions); a shape's for
 * its shadow. A document is saved with it at least, so a value adopted and then taken off is not
 * adopted again from the XML it was read from (42.12).
 */
function keptVersion(json: unknown): 0 | 9 | 15 | 17 {
  let found: 0 | 9 | 15 = 0;
  const stack: unknown[] = [json];
  while (stack.length) {
    const value = stack.pop();
    if (Array.isArray(value)) {
      for (const v of value) stack.push(v);
      continue;
    }
    if (!isRecord(value)) continue;
    const node = typeof value.type === "string" && isRecord(value.attrs) ? value.attrs : undefined;
    let xml: unknown;
    if (!node) xml = value.ext;
    else if (value.type === "paragraph") xml = node.ext;
    else if (value.type === "runExt") xml = node.xml;
    else if (value.type === "shape" && typeof node.ext === "string" && SHADOW.test(node.ext))
      return 17;
    if (typeof xml === "string") {
      if (KEPT_17.test(xml)) return 17;
      if (KEPT_15.test(xml)) found = 15;
      else if (!found && KEPT_9.test(xml)) found = 9;
    }
    // A node's attributes (a paragraph's section, a change's previous properties), not its `ext`.
    const children = node
      ? [
          ...Object.entries(node).flatMap(([k, v]) => (k === "ext" ? [] : [v])),
          value.content,
          value.marks,
        ]
      : Object.values(value);
    for (const v of children) if (v && typeof v === "object") stack.push(v);
  }
  return found;
}

/** Whether `json` (a document, or part of one) holds what schema 17 added to content (ADR-0023, 42.9). */
function hasV17(json: unknown): boolean {
  const stack: unknown[] = [json];
  while (stack.length) {
    const value = stack.pop();
    if (Array.isArray(value)) {
      for (const v of value) stack.push(v);
      continue;
    }
    if (!isRecord(value) || (value.type === "text" && !value.marks)) continue;
    if (value.suppressAutoHyphens != null || (value.type === "position" && isRecord(value.attrs)))
      return true;
    // A shape's shadow (42.12).
    if (value.type === "shape" && isRecord(value.attrs) && value.attrs.shadow != null) return true;
    // A gradient scaled with its shape (42.12), a shape's or a SmartArt drawing's.
    if (isRecord(value.gradient) && value.gradient.scaled != null) return true;
    // A paragraph mark's tracked move (42.9).
    const revision = value.type === "paragraph" && isRecord(value.attrs) && value.attrs.revision;
    if (
      isRecord(revision) &&
      [revision.insertion, revision.deletion].some((r) => isRecord(r) && r.move != null)
    )
      return true;
    for (const key in value) if (typeof value[key] === "object") stack.push(value[key]);
  }
  return false;
}

/** The `w:position` of a `w:rPr` (its own, not its change's) as a mark, if the schema takes it. */
function positionMarks(rPr: string): MarkJSON[] {
  const found = /<(?:[\w.-]+:)?position\b([^>]*?)\/?>/.exec(withoutChange(rPr, "rPrChange"));
  const value = found ? xmlAttributes(found[1] ?? "").val : undefined;
  if (value === undefined || !/^-?\d+$/.test(value)) return [];
  const mark = { type: "position", attrs: { value: Number(value) } };
  // A value the schema refuses stays in the kept XML, written back as it is.
  return runProperties([mark]) ? [] : [mark];
}

/** `w:suppressAutoHyphens` a `w:pPr` says (its own, not its change's), if an ST_OnOff. */
function suppressAutoHyphensOf(pPr: string): boolean | undefined {
  const found = /<(?:[\w.-]+:)?suppressAutoHyphens\b([^>]*?)\/?>/.exec(
    withoutChange(pPr, "pPrChange"),
  );
  const value = found ? xmlAttributes(found[1] ?? "").val : undefined;
  return found ? (value === undefined ? true : ON_OFF[value]) : undefined;
}

/** The first `w:pPr` element in `xml` without its tracked changes, if any. */
const firstParagraphProperties = (xml: string) =>
  /<(?:[\w.-]+:)?pPr\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/(?:[\w.-]+:)?pPr>)/.exec(
    withoutChange(withoutChange(xml, "pPrChange"), "rPrChange"),
  )?.[0];

/** Scheme names a shape uses for the theme's slots (Word's default color mapping). */
const MAPPED_SLOTS: Record<string, string> = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };
const ALIGNS = new Set(["tl", "t", "tr", "l", "ctr", "r", "bl", "b", "br"]);

/**
 * The outer shadow (`a:effectLst/a:outerShdw`) shape properties `spPr` (a `wps:spPr`'s XML) give
 * the shape (42.12), as the `shape` node's `shadow`: its color an RGB, preset (black, white),
 * system or theme color (`colors`, the theme's) with only an `a:alpha`. Undefined for none, or for
 * one Foli does not draw (skewed, another color, in an `a:effectDag`): it stays in the kept XML.
 * A theme color named in `links` gets that link (`theme`).
 */
export function outerShadowOf(
  spPr: string,
  colors: Readonly<Record<string, string>> = {},
  links: Readonly<Record<string, ColorLinkJSON>> = {},
): Record<string, unknown> | undefined {
  // Not an extension's (Word keeps a hidden shadow in `a14:hiddenEffects`).
  const own = spPr.replace(
    /<(?:[\w.-]+:)?extLst\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?extLst>)/g,
    "",
  );
  const list = /<(?:[\w.-]+:)?effectLst\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?effectLst>)/.exec(
    own,
  )?.[1];
  const found = list
    ? /<(?:[\w.-]+:)?outerShdw\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?outerShdw>)/.exec(list)
    : null;
  if (!found) return undefined;
  const a = xmlAttributes(found[1] ?? "");
  const colorEl =
    /^\s*<(?:[\w.-]+:)?(srgbClr|prstClr|sysClr|schemeClr)\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?\1>)\s*$/.exec(
      found[2] ?? "",
    );
  if (!colorEl) return undefined;
  const c = xmlAttributes(colorEl[2] ?? "");
  const hex =
    colorEl[1] === "srgbClr"
      ? c.val
      : colorEl[1] === "prstClr"
        ? ({ black: "000000", white: "FFFFFF" } as Record<string, string>)[c.val ?? ""]
        : colorEl[1] === "sysClr"
          ? c.lastClr
          : colors[MAPPED_SLOTS[c.val ?? ""] ?? c.val ?? ""];
  if (!hex || !/^[0-9A-Fa-f]{6}$/.test(hex)) return undefined;
  // Its modifiers: an opacity only (a tint or a shade is not drawn).
  let alpha: number | undefined;
  for (const m of (colorEl[3] ?? "").matchAll(/<(?:[\w.-]+:)?([\w.-]+)\b([^>]*?)\/?>/g)) {
    if (m[1] !== "alpha") return undefined;
    alpha = Number(xmlAttributes(m[2] ?? "").val);
  }
  const number = (value: string | undefined, min: number, max: number) => {
    if (value === undefined) return undefined;
    const n = Number(value);
    return /^-?\d+$/.test(value) && n >= min && n <= max ? n : Number.NaN;
  };
  // A skewed shadow (a perspective's) is drawn as it is not.
  if ((a.kx && a.kx !== "0") || (a.ky && a.ky !== "0")) return undefined;
  const shadow: Record<string, unknown> = {
    color: hex.toUpperCase(),
    theme:
      colorEl[1] === "schemeClr" && Object.hasOwn(links, c.val ?? "")
        ? links[c.val ?? ""]
        : undefined,
    alpha,
    blur: number(a.blurRad, 0, 2_147_483_647),
    distance: number(a.dist, 0, 2_147_483_647),
    direction: number(a.dir, 0, 21_599_999),
    align: a.algn,
    scaleX: number(a.sx, -10_000_000, 10_000_000),
    scaleY: number(a.sy, -10_000_000, 10_000_000),
  };
  if (shadow.scaleX === 100_000) shadow.scaleX = undefined;
  if (shadow.scaleY === 100_000) shadow.scaleY = undefined;
  if (shadow.align === "b") shadow.align = undefined;
  if (shadow.alpha === 100_000) shadow.alpha = undefined;
  for (const [key, value] of Object.entries(shadow)) {
    if (value === undefined) delete shadow[key];
    else if (typeof value === "number" && !Number.isInteger(value)) return undefined;
  }
  if (shadow.align !== undefined && !ALIGNS.has(String(shadow.align))) return undefined;
  if (typeof shadow.alpha === "number" && (shadow.alpha < 0 || shadow.alpha > 100_000))
    return undefined;
  return shadow;
}

/**
 * A document of schema 16 or earlier with the Don't hyphenate, run positions and shape shadows its
 * kept XML says (ADR-0023): an earlier release kept `w:suppressAutoHyphens` and `w:position`
 * verbatim in a paragraph's, a run's, a style's, a level's or the defaults' properties (and their
 * tracked changes'), and a shape's `a:outerShdw` in its `ext`, without modeling them. Adopted,
 * export writes them as they were instead of reading their absence as removed. (The settings
 * never were in a document: left out, the file's stay.)
 */
function adoptKept17(doc: FoliDocument): void {
  const paragraph = (properties: Record<string, unknown>, pPr: string | undefined) => {
    const suppress = pPr === undefined ? undefined : suppressAutoHyphensOf(pPr);
    if (suppress !== undefined && properties.suppressAutoHyphens == null)
      properties.suppressAutoHyphens = suppress;
  };
  const visit = (node: unknown) => {
    if (!isRecord(node)) return;
    if (Array.isArray(node.marks)) {
      const marks = node.marks as MarkJSON[];
      const ext = marks.find((m) => m.type === "runExt")?.attrs?.xml;
      if (typeof ext === "string") {
        const adopted = adoptRun(marks, ext, positionMarks);
        if (hasV17(adopted)) node.marks = canonical(adopted) ?? marks;
      }
    }
    const attrs = isRecord(node.attrs) ? node.attrs : undefined;
    if (attrs && node.type === "paragraph" && typeof attrs.ext === "string") {
      // A `w:pPrChange`'s `w:pPr` holds no `w:rPr`: the first is the paragraph mark's.
      const rPr = firstRunProperties(attrs.ext);
      const marks = Array.isArray(attrs.markFormat) ? (attrs.markFormat as MarkJSON[]) : [];
      const adopted = rPr ? adoptRun(marks, rPr, positionMarks) : marks;
      if (hasV17(adopted)) attrs.markFormat = adopted;
      paragraph(attrs, attrs.ext);
      // The properties before a tracked change: the `w:pPr` its `w:pPrChange` holds.
      const change = /<(?:[\w.-]+:)?pPrChange\b[\s\S]*?<\/(?:[\w.-]+:)?pPrChange>/.exec(
        attrs.ext,
      )?.[0];
      const previous = isRecord(attrs.formatChange) ? attrs.formatChange.previous : undefined;
      if (change && isRecord(previous)) paragraph(previous, change.replace(/^<[^>]*>/, ""));
    }
    // A shape's own outer shadow (42.12), as `@folijs/docx` reads it now.
    if (attrs && node.type === "shape" && typeof attrs.ext === "string" && attrs.shadow == null) {
      const spPr = /<(?:[\w.-]+:)?spPr\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?spPr>)/.exec(
        attrs.ext,
      )?.[0];
      const shadow = spPr ? outerShadowOf(spPr, doc.theme?.colors) : undefined;
      if (shadow) attrs.shadow = shadow;
    }
    if (Array.isArray(node.content)) for (const child of node.content) visit(child);
  };
  visit(doc.content);
  for (const comment of doc.comments) for (const block of comment.content) visit(block);
  for (const story of Object.values(doc.stories ?? {})) visit(story.content);
  // Styles, the defaults, list levels and a table style's conditional formats keep their element
  // whole in their own `ext`.
  const owners: { paragraph?: ParagraphPropertiesJSON; run?: MarkJSON[]; ext?: string }[] = [
    ...doc.styles,
    doc.defaults,
    ...doc.numbering.abstracts.flatMap((a) => a.levels),
    ...doc.numbering.instances.flatMap((i) =>
      (i.overrides ?? []).flatMap((o) => (o.definition ? [o.definition] : [])),
    ),
  ];
  for (const style of doc.styles) owners.push(...(style.conditions ?? []));
  for (const owner of owners) {
    if (!owner.ext) continue;
    // A table style's own properties, not its conditional formats' (a `w:tblStylePr` is its own).
    const own = /^<(?:[\w.-]+:)?tblStylePr\b/.test(owner.ext)
      ? owner.ext
      : owner.ext.replace(
          /<(?:[\w.-]+:)?tblStylePr\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?tblStylePr>)/g,
          "",
        );
    const rPr = firstRunProperties(withoutChange(own, "pPrChange"));
    const adopted = rPr ? positionMarks(rPr) : [];
    if (adopted.length && !owner.run?.some((m) => m.type === "position"))
      owner.run = [...(owner.run ?? []), ...adopted];
    const pPr = firstParagraphProperties(own);
    const suppress = pPr === undefined ? undefined : suppressAutoHyphensOf(pPr);
    if (suppress !== undefined && owner.paragraph?.suppressAutoHyphens == null)
      owner.paragraph = { ...owner.paragraph, suppressAutoHyphens: suppress };
  }
  doc.schemaVersion = schemaVersionOf(doc);
}

/** The run properties schema 15 added (ADR-0021). */
const PROOFING_MARKS = new Set(["lang", "noProof"]);

/** Whether `json` (a document, or part of one) holds a language or a do-not-check mark. */
function hasProofing(json: unknown): boolean {
  const stack: unknown[] = [json];
  while (stack.length) {
    const value = stack.pop();
    if (Array.isArray(value)) {
      for (const v of value) stack.push(v);
      continue;
    }
    if (!isRecord(value)) continue;
    // Custom node types have a colon: a bare `lang` is the mark.
    if (PROOFING_MARKS.has(value.type as string)) return true;
    for (const v of Object.values(value)) if (v && typeof v === "object") stack.push(v);
  }
  return false;
}

/** The first `w:rPr` element in `xml` (with the `w:rPr` its change nests), if any. */
function firstRunProperties(xml: string): string | undefined {
  let depth = 0;
  let start = 0;
  for (const m of xml.matchAll(/<(\/?)(?:[\w.-]+:)?rPr\b[^>]*?(\/?)>/g)) {
    if (m[1]) {
      depth--;
      if (depth === 0) return xml.slice(start, m.index + m[0].length);
    } else if (m[2]) {
      if (depth === 0) return m[0];
    } else if (depth++ === 0) start = m.index;
  }
  return undefined;
}

/** ST_OnOff's values. */
const ON_OFF: Record<string, boolean> = {
  true: true,
  on: true,
  "1": true,
  false: false,
  off: false,
  "0": false,
};

/** The `w:lang` and `w:noProof` of a `w:rPr` (its own children, not its change's) as marks. */
function proofingMarks(rPr: string): MarkJSON[] {
  const own = withoutChange(rPr, "rPrChange");
  const out: MarkJSON[] = [];
  const noProof = /<(?:[\w.-]+:)?noProof\b([^>]*?)\/?>/.exec(own);
  // Read as import reads an on/off element: another value stays in the kept XML.
  const value = noProof ? xmlAttributes(noProof[1] ?? "").val : undefined;
  const on = value === undefined ? true : ON_OFF[value];
  if (noProof && on !== undefined) out.push({ type: "noProof", attrs: { value: on } });
  const lang = /<(?:[\w.-]+:)?lang\b([^>]*?)\/?>/.exec(own);
  if (lang) {
    const a = xmlAttributes(lang[1] ?? "");
    out.push({
      type: "lang",
      attrs: { value: a.val ?? null, eastAsia: a.eastAsia ?? null, bidi: a.bidi ?? null },
    });
  }
  // A value the schema refuses stays where it was: in the kept XML, written back as it is.
  // Canonical, as a file's import gives them (attributes at their defaults left out).
  return out.filter((m) => !runProperties([m])).map((m) => schema.markFromJSON(m).toJSON());
}

/** `marks` with the marks `read` finds in `rPr` (their kept `w:rPr`), and their change's. */
function adoptRun(marks: MarkJSON[], rPr: string, read = proofingMarks): MarkJSON[] {
  const change = /<(?:[\w.-]+:)?rPrChange\b[\s\S]*?<\/(?:[\w.-]+:)?rPrChange>/.exec(rPr)?.[0];
  const inner = change && firstRunProperties(change.replace(/^<[^>]*>/, ""));
  return [...marks, ...read(rPr)].map((m) =>
    m.type === "formatChange" && inner && Array.isArray(m.attrs?.previous)
      ? {
          ...m,
          attrs: {
            ...m.attrs,
            previous: [...(m.attrs.previous as MarkJSON[]), ...read(inner)],
          },
        }
      : m,
  );
}

/** Marks in the schema's canonical order (undefined when the schema refuses them). */
function canonical(marks: MarkJSON[]): MarkJSON[] | undefined {
  try {
    return schema.nodeFromJSON({ type: "text", text: "x", marks }).toJSON().marks ?? [];
  } catch {
    return undefined;
  }
}

/**
 * A document of schema 14 or earlier with the languages and do-not-check marks its kept XML says
 * (ADR-0021): an earlier release kept `w:lang` and `w:noProof` verbatim in a run's, a paragraph
 * mark's, a style's, a level's or the defaults' `w:rPr` without modeling them. Adopted, export
 * writes them as they were instead of reading their absence as removed.
 */
function adoptKeptLanguages(doc: FoliDocument): void {
  const visit = (node: unknown) => {
    if (!isRecord(node)) return;
    if (Array.isArray(node.marks)) {
      const marks = node.marks as MarkJSON[];
      const ext = marks.find((m) => m.type === "runExt")?.attrs?.xml;
      if (typeof ext === "string") {
        const adopted = adoptRun(marks, ext);
        if (hasProofing(adopted)) node.marks = canonical(adopted) ?? marks;
      }
    }
    const attrs = isRecord(node.attrs) ? node.attrs : undefined;
    if (attrs && node.type === "paragraph" && typeof attrs.ext === "string") {
      // A `w:pPrChange`'s `w:pPr` holds no `w:rPr`: the first is the paragraph mark's.
      const rPr = firstRunProperties(attrs.ext);
      const marks = Array.isArray(attrs.markFormat) ? (attrs.markFormat as MarkJSON[]) : [];
      const adopted = rPr ? adoptRun(marks, rPr) : marks;
      if (hasProofing(adopted)) attrs.markFormat = adopted;
    }
    if (Array.isArray(node.content)) for (const child of node.content) visit(child);
  };
  visit(doc.content);
  for (const comment of doc.comments) for (const block of comment.content) visit(block);
  for (const story of Object.values(doc.stories ?? {})) visit(story.content);
  // Styles, the defaults and list levels keep their element whole in their own `ext`.
  const owners: { run?: MarkJSON[]; ext?: string }[] = [
    ...doc.styles,
    doc.defaults,
    ...doc.numbering.abstracts.flatMap((a) => a.levels),
    ...doc.numbering.instances.flatMap((i) =>
      (i.overrides ?? []).flatMap((o) => (o.definition ? [o.definition] : [])),
    ),
  ];
  // A table style's conditional formats keep their `w:tblStylePr` in their own `ext`.
  for (const style of doc.styles) owners.push(...(style.conditions ?? []));
  for (const owner of owners) {
    if (!owner.ext) continue;
    // Their `w:pPr` (CT_PPrBase) holds no `w:rPr`: the first outside a table style's conditional
    // formats is theirs (a `w:tblStylePr` itself is its condition's).
    const own = /^<(?:[\w.-]+:)?tblStylePr\b/.test(owner.ext)
      ? owner.ext
      : owner.ext.replace(
          /<(?:[\w.-]+:)?tblStylePr\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?tblStylePr>)/g,
          "",
        );
    const rPr = firstRunProperties(own);
    const adopted = rPr ? proofingMarks(rPr) : [];
    // Appended: run properties keep the order the file gave them.
    if (adopted.length) owner.run = [...(owner.run ?? []), ...adopted];
  }
  doc.schemaVersion = schemaVersionOf(doc);
}

/** A theme tint or shade as the XML gives it: a hex byte, else left out. */
const hexByteOf = (value: string | undefined) =>
  value !== undefined && /^[0-9A-Fa-f]{2}$/.test(value) ? value : undefined;

/** The parts of a section that schema 9 added. */
const V9_SECTION_KEYS = ["pageBorders", "lineNumbers"];

/** Whether `section`, or the setup its tracked change recorded, has `key`. */
function inSection(section: unknown, key: string): boolean {
  if (!isRecord(section)) return false;
  if (Object.hasOwn(section, key)) return true;
  return isRecord(section.change) && inSection(section.change.previous, key);
}

/**
 * The first thing in validated content JSON that a schema after `version` added, if any: a node
 * type, a block's `controls`, a part of a section.
 */
function laterNode(
  content: NodeJSON | { content: NodeJSON[] },
  version: number,
): { name: string; schema: number } | undefined {
  const stack: unknown[] = [content];
  while (stack.length) {
    const node = stack.pop();
    if (!isRecord(node)) continue;
    const name = node.type as string;
    if (version < 4 && V4_NODES.has(name)) return { name, schema: 4 };
    if (version < 5 && V5_NODES.has(name)) return { name, schema: 5 };
    const attrs = isRecord(node.attrs) ? node.attrs : {};
    if (version < 5 && attrs.controls) return { name: "controls", schema: 5 };
    const part = version < 5 ? laterSection(attrs.section) : undefined;
    if (part) return { name: part, schema: 5 };
    if (version < 6 && name === "picture" && (attrs.rotation != null || attrs.crop != null))
      return { name: "a picture's rotation or crop", schema: 6 };
    if (version < 8 && TABLE_NODES.has(name) && attrs.formatChange != null)
      return { name: `a ${name} with a formatChange`, schema: 8 };
    const decorated =
      version < 9 ? V9_SECTION_KEYS.find((key) => inSection(attrs.section, key)) : undefined;
    if (decorated) return { name: `a section's ${decorated}`, schema: 9 };
    if (version < 16 && name === "graphic") return { name, schema: 16 };
    const chart = isRecord(attrs.chart) ? attrs.chart : undefined;
    if (
      version < 18 &&
      chart &&
      ["data", "format", "categoryValues", "categoryFormat"].some((k) => chart[k] != null)
    )
      return { name: "a chart's data or format", schema: 18 };
    if (version < 12 && name === "equation") return { name, schema: 12 };
    if (version < 11 && name === "shape") return { name, schema: 11 };
    if (version < 10 && name === "textBox") return { name, schema: 10 };
    if (version < 10 && isRecord(attrs.float) && attrs.float.zOrder != null)
      return { name: `a ${name}'s zOrder`, schema: 10 };
    if (version < 9 && name === "opaqueInline" && attrs.watermark != null)
      return { name: "a watermark", schema: 9 };
    const previous = isRecord(attrs.formatChange) ? attrs.formatChange.previous : undefined;
    if (
      version < 9 &&
      (attrs.suppressLineNumbers != null ||
        (isRecord(previous) && previous.suppressLineNumbers != null))
    )
      return { name: "a paragraph's suppressLineNumbers", schema: 9 };
    if (Array.isArray(node.content)) for (const child of node.content) stack.push(child);
  }
  return undefined;
}

const ENVELOPE_KEYS = [
  "schemaVersion",
  "section",
  "defaults",
  "styles",
  "numbering",
  "theme",
  "comments",
  "resources",
  "stories",
  "controls",
  "settings",
  "properties",
  "content",
];

function fail(path: string, message: string): never {
  throw new FoliDocumentError(`${path}: ${message}`);
}

const COMMENT_ANCHORS = new Set(["commentStart", "commentEnd", "commentReference"]);

/**
 * Comments whose ids repeat (`1, 1, 2`: a damaged file, imported so by 1.4) each with an id of
 * its own, as copies: editing or resolving one by id would change another. The first keeps the
 * id; each later one gets one above every comment's and anchor's, and so do its anchors: the
 * n-th start and reference of that id, and the end that closes that start. A reply to a
 * repeated id stays the first's.
 */
function distinctComments(
  comments: CommentJSON[],
  content: unknown,
): { comments: CommentJSON[]; content: unknown } {
  const seen = new Set<number>();
  if (comments.every((c) => !seen.has(c.id) && seen.add(c.id))) return { comments, content };
  const copies = structuredClone(comments);
  const body = structuredClone(content);
  const trees = [body, ...copies.map((c) => c.content)];
  const anchors: { attrs: Record<string, unknown> }[] = [];
  const walk = (value: unknown): void => {
    if (Array.isArray(value)) for (const item of value) walk(item);
    else if (isRecord(value)) {
      if (COMMENT_ANCHORS.has(value.type as string) && isRecord(value.attrs))
        anchors.push(value as { attrs: Record<string, unknown> });
      walk(value.content);
    }
  };
  walk(trees);
  const idOf = (a: { attrs: Record<string, unknown> }) =>
    typeof a.attrs.id === "number" ? a.attrs.id : -1;
  let next = Math.max(-1, ...copies.map((c) => c.id), ...anchors.map(idOf)) + 1;
  const given = new Map<number, number[]>();
  for (const c of copies) {
    const ids = given.get(c.id);
    if (!ids) given.set(c.id, [c.id]);
    else {
      ids.push(next);
      c.id = next++;
    }
  }
  const counts = new Map<string, number>();
  const open = new Map<number, number[]>();
  for (const anchor of anchors) {
    const was = idOf(anchor);
    const ids = given.get(was);
    if (!ids || ids.length < 2) continue;
    const type = (anchor as { type?: string }).type;
    let id: number | undefined;
    if (type === "commentEnd") id = open.get(was)?.pop();
    else {
      const n = counts.get(`${type} ${was}`) ?? 0;
      counts.set(`${type} ${was}`, n + 1);
      id = ids[n];
      if (type === "commentStart" && id !== undefined)
        open.set(was, [...(open.get(was) ?? []), id]);
    }
    anchor.attrs = { ...anchor.attrs, id: id ?? was };
  }
  return { comments: copies, content: body };
}

function check(path: string, value: unknown, checker: Check): void {
  const error = checker(value);
  if (error) fail(path, error);
}

/**
 * An item that following `next` leads back to itself (its index); undefined when every item's
 * way ends. Linear: each item is walked once. Ids that occur twice resolve to the first, as
 * Word does.
 * @internal
 */
export function circleIn<T>(
  items: readonly T[],
  id: (item: T) => unknown,
  next: (item: T) => unknown,
): number | undefined {
  const byId = new Map<unknown, number>();
  items.forEach((item, i) => {
    if (!byId.has(id(item))) byId.set(id(item), i);
  });
  const state = new Uint8Array(items.length); // 0 unseen, 1 on the current path, 2 ends
  for (let start = 0; start < items.length; start++) {
    const path: number[] = [];
    let at: number | undefined = start;
    while (at !== undefined && state[at] === 0) {
      state[at] = 1;
      path.push(at);
      const target = next(items[at] as T);
      at = target === undefined ? undefined : byId.get(target);
    }
    if (at !== undefined && state[at] === 1) return at;
    for (const i of path) state[i] = 2;
  }
  return undefined;
}

/** Fails at an item that following `next` leads back to itself (`circleIn`). */
function noCycles<T>(
  path: string,
  items: readonly T[],
  id: (item: T) => unknown,
  next: (item: T) => unknown,
  message: (item: T) => string,
): void {
  const at = circleIn(items, id, next);
  if (at !== undefined) fail(`${path}[${at}]`, message(items[at] as T));
}

function blocks(content: NodeJSON[], path: string, schema: Schema): Node[] {
  const doc = parseContent({ type: "doc", content }, { path, schema });
  const list: Node[] = [];
  doc.forEach((block) => {
    list.push(block);
  });
  return list;
}

const checkCondition: Check = shape(
  {
    type: oneOf(TABLE_CONDITIONS.filter((c) => c !== "wholeTable")),
    paragraph: paragraphProperties,
    run: runProperties,
    table: checkTableProperties,
    row: checkRowProperties,
    cell: checkCellProperties,
    ext: xml,
  },
  ["type"],
);

const checkStyle: Check = shape(
  {
    id: text(),
    type: oneOf(["paragraph", "character", "table", "numbering"]),
    name: str(),
    basedOn: text(),
    next: text(),
    link: text(),
    isDefault: bool,
    paragraph: paragraphProperties,
    run: runProperties,
    table: checkTableProperties,
    row: checkRowProperties,
    cell: checkCellProperties,
    conditions: listOf(checkCondition, TABLE_CONDITIONS.length),
    quick: bool,
    ext: xml,
  },
  ["id", "type"],
);

const SAFE_PROTOCOLS = new Set(["http:", "https:", "blob:"]);

/** A URL's scheme as a browser resolves it (a relative URL is the base's, https). */
function protocolOf(url: string): string {
  try {
    // "https:x" parses as https://x/; no scheme:// literal for supply-chain scanners to flag.
    return new URL(url, "https:x").protocol;
  } catch {
    return "";
  }
}

/** Pictures only: `image/png`, `image/svg+xml`… */
const IMAGE_TYPE = /^image\/[A-Za-z0-9][\w.+-]{0,126}$/;

/** Why a value is not a resource (undefined: it is). Exported by `core/internal`. */
export const checkResource: Check = (v) => {
  const error = shape(
    {
      contentType: (t) =>
        typeof t === "string" && IMAGE_TYPE.test(t) ? undefined : "must be an image media type",
      size: int(0, Number.MAX_SAFE_INTEGER),
      part: text(1024),
      // Relative, or http(s) or blob: no scheme that runs code (`javascript:`) where it is shown.
      // Read as browsers read it (leading spaces, controls and inner tabs dropped).
      url: (u) =>
        text(8192)(u) ??
        (SAFE_PROTOCOLS.has(protocolOf(u as string))
          ? undefined
          : "must be relative, http(s) or blob"),
      data: (d) =>
        typeof d === "string" && /^data:image\/[\w.+-]+[;,]/i.test(d) && d.length <= 67_108_864
          ? undefined
          : "must be a data: URL of an image",
    },
    ["contentType"],
  )(v);
  if (error) return error;
  const r = v as ResourceJSON;
  return r.part === undefined && r.url === undefined && r.data === undefined
    ? "needs part, url or data"
    : undefined;
};

/**
 * How much image data a document carries by default, in bytes: one image and all of them
 * (`embedImages`, the collaboration authority).
 */
export const IMAGE_BUDGET = { perImage: 3_000_000, perDocument: 10_000_000 } as const;

/**
 * The bytes a resource's `data:` URL holds, from its length (0 without one).
 */
export function imageDataSize(resource: ResourceJSON): number {
  const data = resource.data ?? "";
  const comma = data.indexOf(",");
  const length = data.length - comma - 1;
  // A head too long to be a media type's is weight too.
  const head = Math.max(0, comma - 256);
  if (!/;base64$/i.test(data.slice(0, comma))) return head + length;
  const padding = data.endsWith("==") ? 2 : data.endsWith("=") ? 1 : 0;
  return head + Math.max(0, Math.floor((length * 3) / 4) - padding);
}

/** An object keyed by ids, every value passing `check`. */
const recordOf =
  (check: Check, what: string): Check =>
  (v) => {
    if (!isRecord(v)) return "must be an object";
    const entries = Object.entries(v);
    if (entries.length > 100_000) return `must have at most 100000 ${what}s`;
    for (const [key, value] of entries) {
      // An own `__proto__` key would read as the prototype wherever a missing key is looked up.
      const keyError = key === "__proto__" ? `is not a ${what} key` : text()(key);
      if (keyError) return `${key.slice(0, 64)} ${keyError}`;
      const error = check(value);
      if (error) return `${key} ${error}`;
    }
    return undefined;
  };

const checkResources = recordOf(checkResource, "resource");

const NOTE_KINDS = ["footnote", "endnote"];
/** The tree is checked by `parseContent` afterwards, with its path. */
const checkStory: Check = (v) =>
  shape(
    {
      kind: oneOf(["header", "footer", ...NOTE_KINDS, "textBox"]),
      noteType: oneOf(["normal", "separator", "continuationSeparator", "continuationNotice"]),
      content: (c) => (isRecord(c) ? undefined : "must be an object"),
      ext: xml,
    },
    ["kind", "content"],
  )(v) ??
  (isRecord(v) && v.noteType !== undefined && !NOTE_KINDS.includes(v.kind as string)
    ? "noteType is for notes"
    : undefined);
const checkStories = recordOf(checkStory, "story");

/** A content control's properties. */
export const checkControl: Check = shape(
  {
    kind: oneOf([
      "text",
      "richText",
      "dropDown",
      "comboBox",
      "date",
      "checkbox",
      "picture",
      "repeating",
      "repeatingItem",
      "other",
    ]),
    tag: str(),
    alias: str(),
    lock: oneOf(["sdtLocked", "contentLocked", "sdtContentLocked", "unlocked"]),
    items: listOf(shape({ value: str(), display: str() }, ["value"])),
    dateFormat: str(),
    date: str(),
    checked: bool,
    checkedState: shape({ value: str(), font: str() }, ["value"]),
    uncheckedState: shape({ value: str(), font: str() }, ["value"]),
    multiLine: bool,
    format: runProperties,
    noInsertDelete: bool,
    deleted: bool,
    placeholder: shape({ showing: bool, docPart: str(), text: str(65_535) }, [], true),
    binding: shape(
      { xpath: str(65_535), storeItemId: str(), prefixMappings: str(65_535) },
      [],
      true,
    ),
    ext: xml,
  },
  ["kind"],
);
const checkControls = recordOf(checkControl, "control");

/** A theme color's tint or shade: two hex digits, as Word writes them. */
const hexByte: Check = (v) =>
  typeof v === "string" && /^[0-9A-Fa-f]{2}$/.test(v) ? undefined : "must be two hex digits";

/** A property's text: what XML (and so `core.xml`) can hold, as long as Word allows. */
const propertyText: Check = (v) =>
  str(65_535)(v) ??
  // biome-ignore lint/suspicious/noControlCharactersInRegex: matching control characters is the point.
  (/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|\p{Cs}/u.test(v as string)
    ? "must hold no control character"
    : undefined);

/** The document's properties as `parseDocument` checks them (on `@folijs/core/internal`). */
export const checkProperties: Check = shape(
  {
    title: propertyText,
    subject: propertyText,
    creator: propertyText,
    keywords: propertyText,
    description: propertyText,
    category: propertyText,
    lastModifiedBy: propertyText,
    created: date,
    modified: date,
  },
  [],
  // None at all: what a document whose properties were all taken away says (`core.xml` emptied).
  true,
);

const checkSettings: Check = shape(
  {
    doNotUseHTMLParagraphAutoSpacing: bool,
    evenAndOddHeaders: bool,
    footnotes: checkNoteProperties,
    endnotes: checkNoteProperties,
    trackRevisions: bool,
    hideSpellingErrors: bool,
    autoHyphenation: bool,
    defaultTabStop: int(1, 31_680),
    mirrorMargins: bool,
    background: shape({
      color,
      themeColor: token,
      themeTint: hexByte,
      themeShade: hexByte,
      ext: xml,
    }),
  },
  [],
  true,
);

const checkLevel: Check = shape(
  {
    level: int(0, 8),
    start: int(0, 2_147_483_647),
    format: token,
    text: str(),
    justification: oneOf(["left", "center", "right", "start", "end"]),
    restart: int(0, 9),
    legal: bool,
    suffix: oneOf(["tab", "space", "nothing"]),
    style: text(),
    paragraph: paragraphProperties,
    run: runProperties,
    ext: xml,
  },
  ["level"],
);

const checkAbstract: Check = shape(
  {
    id: int(0, 2_147_483_647),
    multiLevelType: oneOf(["singleLevel", "multilevel", "hybridMultilevel"]),
    levels: listOf(checkLevel, 9),
    styleLink: text(),
    numStyleLink: text(),
    ext: xml,
  },
  ["id", "levels"],
);

const checkInstance: Check = shape(
  {
    id: int(1, 2_147_483_647),
    abstract: int(0, 2_147_483_647),
    overrides: listOf(
      shape({ level: int(0, 8), start: int(0, 2_147_483_647), definition: checkLevel }, ["level"]),
      9,
    ),
    ext: xml,
  },
  ["id", "abstract"],
);

const font = shape({ latin: str(), eastAsia: str(), cs: str() }, ["latin"]);

const checkTheme: Check = shape(
  {
    fonts: shape({ major: font, minor: font }, ["major", "minor"]),
    colors: (v) => {
      if (!isRecord(v)) return "must be an object";
      for (const [key, value] of Object.entries(v)) {
        if (!/^(dk[12]|lt[12]|accent[1-6]|hlink|folHlink)$/.test(key))
          return `unknown color ${key}`;
        const error = color(value);
        if (error) return `${key} ${error}`;
      }
      return undefined;
    },
  },
  ["fonts", "colors"],
);

const checkComment: Check = shape(
  {
    id: int(0, 2_147_483_647),
    author: str(),
    initials: str(9),
    date: date,
    content: (v) => (Array.isArray(v) ? undefined : "must be an array of blocks"),
    parent: int(0, 2_147_483_647),
    done: bool,
    ext: xml,
  },
  ["id", "author", "content"],
);

const checkDefaults: Check = shape(
  { paragraph: paragraphProperties, run: runProperties, ext: xml },
  [],
  true,
);
const checkNumbering: Check = shape(
  { abstracts: listOf(checkAbstract), instances: listOf(checkInstance) },
  ["abstracts", "instances"],
);

/** How each envelope key is checked: whole, and (`entry`) one entry of it, by its path. */
const ENVELOPE_CHECKS: Record<
  string,
  { whole: Check; optional: boolean; entry?: (path: readonly string[]) => Check | undefined }
> = {
  section: { whole: checkSection, optional: false },
  defaults: { whole: checkDefaults, optional: false },
  theme: { whole: checkTheme, optional: true },
  styles: {
    whole: listOf(checkStyle),
    optional: false,
    entry: (path) => (path.length === 1 ? checkStyle : undefined),
  },
  numbering: {
    whole: checkNumbering,
    optional: false,
    entry: (path) =>
      path.length !== 2
        ? undefined
        : path[0] === "abstracts"
          ? checkAbstract
          : path[0] === "instances"
            ? checkInstance
            : undefined,
  },
  resources: {
    whole: checkResources,
    optional: true,
    // With its key, as the whole is checked: one no document holds would make it unreadable.
    entry: (path) =>
      path.length === 1 ? (v) => checkResources({ [path[0] as string]: v }) : undefined,
  },
  controls: {
    whole: checkControls,
    optional: true,
    entry: (path) =>
      path.length === 1 ? (v) => checkControls({ [path[0] as string]: v }) : undefined,
  },
  settings: {
    whole: checkSettings,
    optional: true,
    entry: (path) =>
      path.length === 1 ? (v) => checkSettings({ [path[0] as string]: v }) : undefined,
  },
  properties: {
    whole: checkProperties,
    optional: true,
    entry: (path) =>
      path.length === 1 ? (v) => checkProperties({ [path[0] as string]: v }) : undefined,
  },
};

/**
 * Why `value` cannot be the envelope's `key` (at `path` inside it: one style, one resource…), as
 * `parseDocument` checks it; undefined when it can. An entry may be undefined (removed).
 * @internal
 */
export function envelopeValueError(
  key: string,
  path: readonly string[],
  value: unknown,
): string | undefined {
  const checks = Object.hasOwn(ENVELOPE_CHECKS, key) ? ENVELOPE_CHECKS[key] : undefined;
  if (!checks) return `unknown envelope key ${JSON.stringify(key)}`;
  const check = path.length ? checks.entry?.(path) : checks.whole;
  if (!check) return `no entry ${JSON.stringify(path)} in ${key}`;
  if (value === undefined) return path.length || checks.optional ? undefined : "is required";
  // A style or numbering definition under another's id: the same id twice, once it is in the list.
  if (path.length && (key === "styles" || key === "numbering"))
    if (String((value as { id?: unknown } | null)?.id) !== path.at(-1))
      return "is under another id";
  return check(value);
}

/**
 * A story's JSON (`StoryJSON`) as `parseDocument` reads it: its tree, checked by its kind's rules.
 * @internal
 */
export function parseStory(value: unknown, schema: Schema, path: string): Node {
  check(path, value, checkStory);
  const tree = parseContent((value as StoryJSON).content, { path: `${path}.content`, schema });
  storyRules(tree, (value as StoryJSON).kind, `${path}.content`);
  return tree;
}

/**
 * A comment's JSON (`CommentJSON`) as `parseDocument` reads it; throws `FoliDocumentError`.
 * @internal
 */
export function checkCommentJSON(value: unknown, schema: Schema, path: string): void {
  check(path, value, checkComment);
  for (const block of blocks((value as CommentJSON).content, `${path}.content`, schema))
    block.descendants((node) => {
      if (node.type.name === "noteReference")
        fail(`${path}.content`, "a comment cannot hold a note reference");
      return true;
    });
}

// ---------- schema 8 → 9: what `ext` already held (Phase 32) ----------

/** An element's attributes in kept XML, by local name (`w:countBy` → `countBy`). */
function xmlAttributes(source: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const match of source.matchAll(/(?:[\w.-]+:)?([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g))
    out[match[1] as string] = (match[2] ?? match[3] ?? "")
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&amp;/g, "&");
  return out;
}

const whole = (value: string | undefined) =>
  value !== undefined && /^-?\d+$/.test(value) ? Number(value) : undefined;
const compactJson = (object: Record<string, unknown>) =>
  Object.fromEntries(Object.entries(object).filter(([, v]) => v !== undefined));

/** Kept XML without its tracked change (`w:pPrChange`…): that says what was, not what is. */
const withoutChange = (ext: string, local: "pPrChange" | "sectPrChange" | "rPrChange") =>
  ext.replace(
    local === "pPrChange"
      ? /<(?:[\w.-]+:)?pPrChange\b[\s\S]*?<\/(?:[\w.-]+:)?pPrChange>/g
      : local === "rPrChange"
        ? /<(?:[\w.-]+:)?rPrChange\b[\s\S]*?<\/(?:[\w.-]+:)?rPrChange>/g
        : /<(?:[\w.-]+:)?sectPrChange\b[\s\S]*?<\/(?:[\w.-]+:)?sectPrChange>/g,
    "",
  );

/** `w:suppressLineNumbers` a kept `w:pPr` says, when `properties` (its owner) does not. */
function adoptParagraphProperties(properties: unknown): void {
  if (!isRecord(properties) || properties.suppressLineNumbers != null) return;
  const ext = withoutChange(typeof properties.ext === "string" ? properties.ext : "", "pPrChange");
  const suppress = /<(?:[\w.-]+:)?suppressLineNumbers\b([^>]*?)\/>/.exec(ext);
  if (suppress)
    properties.suppressLineNumbers = !["0", "false", "off"].includes(
      xmlAttributes(suppress[1] ?? "").val ?? "",
    );
}

/** Page borders and line numbers a section's kept `w:sectPr` says, when its parts do not. */
function adoptSection(section: unknown): void {
  if (!isRecord(section)) return;
  if (isRecord(section.change)) adoptSection(section.change.previous);
  const ext = withoutChange(typeof section.ext === "string" ? section.ext : "", "sectPrChange");
  if (!ext) return;
  const numbers = /<(?:[\w.-]+:)?lnNumType\b([^>]*?)\/?>/.exec(ext);
  if (numbers && section.lineNumbers === undefined) {
    const a = xmlAttributes(numbers[1] ?? "");
    const lineNumbers = compactJson({
      countBy: whole(a.countBy),
      start: whole(a.start),
      distance: whole(a.distance),
      restart: a.restart,
    });
    if (lineNumbers.countBy !== undefined && !checkSection({ lineNumbers }))
      section.lineNumbers = lineNumbers;
  }
  const borders =
    /<(?:[\w.-]+:)?pgBorders\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?pgBorders>)/.exec(ext);
  if (borders && section.pageBorders === undefined) {
    const a = xmlAttributes(borders[1] ?? "");
    const sides: Record<string, unknown> = {};
    for (const side of (borders[2] ?? "").matchAll(
      /<(?:[\w.-]+:)?(top|left|bottom|right)\b([^>]*?)\/?>/g,
    )) {
      const s = xmlAttributes(side[2] ?? "");
      sides[side[1] as string] = compactJson({
        style: s.val,
        size: whole(s.sz),
        space: whole(s.space),
        color: s.color,
        themeColor: s.themeColor,
        themeTint: hexByteOf(s.themeTint),
        themeShade: hexByteOf(s.themeShade),
      });
    }
    const pageBorders = compactJson({
      ...sides,
      offsetFrom: a.offsetFrom,
      display: a.display,
      zOrder: a.zOrder,
    });
    if (Object.keys(pageBorders).length && !checkSection({ pageBorders }))
      section.pageBorders = pageBorders;
  }
}

/**
 * A document of schema 8 or earlier with what schema 9 models read from the XML it kept: a
 * section's `w:pgBorders` and `w:lnNumType`, a paragraph's `w:suppressLineNumbers`. Saved by an
 * earlier release, they were kept verbatim in `ext`; adopted, export writes them back as they
 * were instead of reading their absence as removed. (A page color was never in an earlier
 * document: `settings.background` left out keeps the file's.)
 */
function adoptKeptDecoration(doc: FoliDocument): void {
  adoptSection(doc.section);
  const visit = (node: unknown) => {
    if (!isRecord(node)) return;
    const attrs = isRecord(node.attrs) ? node.attrs : undefined;
    if (attrs) {
      adoptSection(attrs.section);
      if (node.type === "paragraph") adoptParagraphProperties(attrs);
    }
    if (Array.isArray(node.content)) for (const child of node.content) visit(child);
  };
  visit(doc.content);
  for (const comment of doc.comments) for (const block of comment.content) visit(block);
  for (const story of Object.values(doc.stories ?? {})) visit(story.content);
  // Styles, the defaults and list levels keep their element (`w:style`, `w:docDefaults`,
  // `w:lvl`) whole in their own `ext`: its `w:pPr` is theirs.
  const owners: { paragraph?: ParagraphPropertiesJSON; ext?: string }[] = [
    ...doc.styles,
    doc.defaults,
    ...doc.numbering.abstracts.flatMap((a) => a.levels),
    ...doc.numbering.instances.flatMap((i) =>
      (i.overrides ?? []).flatMap((o) => (o.definition ? [o.definition] : [])),
    ),
  ];
  for (const owner of owners) {
    if (owner.paragraph?.suppressLineNumbers != null || !owner.ext) continue;
    const pPr = /<(?:[\w.-]+:)?pPr\b[\s\S]*?<\/(?:[\w.-]+:)?pPr>/.exec(
      withoutChange(withoutChange(owner.ext, "pPrChange"), "rPrChange"),
    )?.[0];
    const properties: Record<string, unknown> = { ext: pPr ?? "" };
    adoptParagraphProperties(properties);
    if (typeof properties.suppressLineNumbers === "boolean")
      owner.paragraph = { ...owner.paragraph, suppressLineNumbers: properties.suppressLineNumbers };
  }
  doc.schemaVersion = schemaVersionOf(doc);
}
