import {
  type Alignment,
  acceptAllChanges,
  acceptChange,
  acceptChangeAndNext,
  acceptShownChanges,
  accessibilityPaneShown,
  addComment,
  addRepeatingItem,
  alignAt,
  alignmentGuidesShown,
  alignObject,
  autoFitTable,
  autoFormatRules,
  autoHyphenation,
  CellSelection,
  type COVER_PAGES,
  type ColorLinkJSON,
  type Command,
  type ControlJSON,
  canOutdent,
  canSort,
  cellsHaveBorder,
  chainCommands,
  changeCase,
  changeIndent,
  clearFormatting,
  colorAt,
  columnAt,
  commentAt,
  commentsPaneShown,
  controlAt,
  controlProperties,
  convertNotes,
  copyFormat,
  coverPageId,
  croppingAt,
  crossReferenceTargets,
  type DocumentLook,
  deleteAllComments,
  deleteColumns,
  deleteComment,
  deleteRows,
  deleteTable,
  distributeColumns,
  distributeRows,
  documentLook,
  documentProtection,
  documentSections,
  type Editor,
  type EditorState,
  type Field,
  type FieldLayout,
  fieldCodesShown,
  fieldsIn,
  fontFamilyAt,
  fontSizeAt,
  formatPainterState,
  formattingMarksShown,
  gradientVariation,
  gridlinesShown,
  insertBlankPage,
  insertCaption,
  insertColumn,
  insertColumnBreak,
  insertControl,
  insertCoverPage,
  insertCrossReference,
  insertDate,
  insertEquation,
  insertHardBreak,
  insertHorizontalRule,
  insertNote,
  insertPageBreak,
  insertPageNumber,
  insertPicture,
  insertRow,
  insertSectionBreak,
  insertShape,
  insertSymbol,
  insertTable,
  insertTableOfContents,
  insertTableOfFigures,
  insertTextBox,
  isHeaderRow,
  isSafeHref,
  lineSpacingAt,
  linkAt,
  listKindAt,
  mergeCells,
  mirrorMargins,
  moveTable,
  type NamedTheme,
  type NavigationRequest,
  type NoteKind,
  type NotePropertiesJSON,
  named,
  nextChangeWrapping,
  nextComment,
  normalizeHref,
  noteAtSelection,
  noteProperties,
  OBJECT_WRAPS,
  type ObjectPosition,
  type ObjectWrap,
  objectMovesWithText,
  objectPosition,
  objectWrap,
  openLinkEditor,
  PASTE_MODES,
  pageColorOf,
  paragraphBordersAt,
  paragraphFormatAt,
  paragraphStyleAt,
  paragraphStyles,
  paragraphsHaveBorder,
  previousChangeWrapping,
  previousComment,
  type ReviewView,
  redo,
  redoDepth,
  rejectAllChanges,
  rejectChange,
  rejectChangeAndNext,
  rejectShownChanges,
  removeCoverPage,
  removeLink,
  removeSectionBreak,
  openDialog as requestDialog,
  requestedDialog,
  requestedStyle,
  requestsLinkEditor,
  resolveComment,
  restrictPaneShown,
  reviewingPaneShown,
  reviewList,
  rulerShown,
  type SectionJSON,
  type SectionSetup,
  type ShapeLook,
  type ShapeShadow,
  type StorySide,
  sectionAt,
  selectAll,
  selectedEquation,
  selectedObject,
  selectedPicture,
  selectedTextBox,
  selectTablePart,
  setAlign,
  setAutoFormatRule,
  setAutoHyphenation,
  setCellBorders,
  setCellShading,
  setColumnWidth,
  setControlProperties,
  setDifferentEvenPages,
  setDifferentFirstPage,
  setFocusMode,
  setFontFamily,
  setFontSize,
  setHighlight,
  setLineSpacing,
  setLink,
  setMirrorMargins,
  setNoteProperties,
  setObjectMovesWithText,
  setObjectOrder,
  setObjectPosition,
  setObjectSize,
  setObjectWrap,
  setPageColor,
  setParagraphBorder,
  setParagraphFlags,
  setParagraphShading,
  setParagraphStyle,
  setPictureAlt,
  setPictureCrop,
  setPictureRotation,
  setPictureSize,
  setReviewView,
  setSectionSetup,
  setShapeLook,
  setShownMarkup,
  setSpellingShown,
  setStoryLinked,
  setTableProperties,
  setTableStyle,
  setTableStyleOptions,
  setTextColor,
  setTextDirection,
  setTrackChanges,
  setUnderline,
  setViewLayout,
  setWatermark,
  spellingShown,
  splitCell,
  splitTable,
  stepFontSize,
  stopFormatPainter,
  stylesPaneShown,
  type TextCase,
  type ThemeColorJSON,
  type ThemeJSON,
  type Transaction,
  tableStyleAt,
  tableStyleOptions,
  tableStyles,
  textDirectionAt,
  toggleAccessibilityPane,
  toggleAlignmentGuides,
  toggleCommentsPane,
  toggleCrop,
  toggleFieldCodes,
  toggleFormattingMarks,
  toggleGridlines,
  toggleHeaderRow,
  toggleList,
  toggleMark,
  toggleRestrictPane,
  toggleReviewingPane,
  toggleRuler,
  toggleStylesPane,
  toggleVerticalAlign,
  trackState,
  type UNDERLINE_STYLES,
  type UpdateFieldsOptions,
  underlineAt,
  undo,
  undoDepth,
  undoSteps,
  undoTo,
  updateFields,
  type ViewLayout,
  verticalAlignAt,
  focusModeOn as viewFocusOn,
  viewLayout,
  watermarkOf,
} from "@folijs/core";
import {
  changedColor,
  themeColor as colorOfTheme,
  drawingLink,
  making,
  onBody,
  STANDARD_COLORS as STANDARD_THEME,
  themedColor,
  themedDrawing,
  themedShading,
  themeFill,
  themeSlot,
  wordContext,
} from "@folijs/core/internal";
import {
  type EditorViewOptions,
  EMU_PER_PX,
  measureImageFile,
  shownFont,
  textWidthEmu,
  unicodeMathToOmml,
} from "@folijs/view";
import {
  createContext,
  type FormEvent,
  Fragment,
  type KeyboardEvent,
  type MouseEvent,
  type ReactNode,
  useCallback,
  useContext,
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import { ChartDataDialog } from "./ChartDialog.js";
import { cutOrCopy, pasteClipboard } from "./clipboard.js";
import {
  BordersShadingDialog,
  LineNumbersDialog,
  PageBordersDialog,
  textWatermark,
  WatermarkDialog,
} from "./DesignDialogs.js";
import { rightStep } from "./direction.js";
import {
  development,
  sameItems,
  useActiveEditor,
  useEditorOrContext,
  useEditorState,
  useIsomorphicLayoutEffect,
} from "./editor.js";
import { FoliBackstage, type FoliBackstageProps } from "./FoliBackstage.js";
import {
  CaptionDialog,
  DateTimeDialog,
  displayHere,
  EQUATION_GALLERY,
  EquationDialog,
  insertingSymbol,
  recentSymbols,
  SymbolDialog,
  symbolCommand,
  TableOfFiguresDialog,
} from "./InsertDialogs.js";
import { toolbarIcons } from "./icons.js";
import {
  BulletDialog,
  ListIndentsDialog,
  MultilevelListDialog,
  NumberFormatDialog,
  NumberingValueDialog,
} from "./ListDialogs.js";
import { ListMenu, type ListMenuKind } from "./ListMenu.js";
import { loadLocalFonts, localFontFamilies, subscribeLocalFonts } from "./localFonts.js";
import { useMenuInWindow } from "./menu-in-window.js";
import {
  MessagesContext,
  type ToolbarMessage,
  type ToolbarMessages,
  translator,
  useLang,
  useMessages,
  useT,
} from "./messages.js";
import { PASTE_LABELS, PasteSpecialDialog } from "./PasteDialog.js";
import { type DialogColor, sameColor, shade, shadeLink, shadesOf } from "./palette.js";
import { closedBy, PROTECTED } from "./protection.js";
import {
  AltTextDialog,
  ClipboardDialog,
  CompareDialog,
  type ToolbarCompare,
  ToolbarContext,
  WordCountDialog,
} from "./ReviewDialogs.js";
import { ShapeGallery } from "./ShapeGallery.js";
import { ShortcutsDialog } from "./ShortcutsDialog.js";
import { StyleDialog } from "./StyleDialog.js";
import { StyleGallery, styleName } from "./StyleGallery.js";
import {
  BorderPainterButton,
  canDrawTable,
  DrawTableButton,
  EraserButton,
  TableCellSizeBox,
  TableOptionsDialog,
  TablePen,
  tablePen,
  tablePenMode,
  toggleTablePen,
} from "./TableBorders.js";
import { TablePropertiesDialog } from "./TableDialogs.js";
import { TableLayoutDialog, type TableLayoutDialogName } from "./TableLayoutDialogs.js";
import { TableStyleGallery } from "./TableStyleGallery.js";
import {
  SPACING_ACTIONS,
  STYLE_SET_ACTIONS,
  ThemeColorsDialog,
  ThemeFontsDialog,
  themeActions,
  usePreview,
} from "./Themes.js";
import { defaultUnit, formatLength, type LengthUnit, parseLength } from "./units.js";
import {
  FullScreenButton,
  MultiplePagesButton,
  OnePageButton,
  PageWidthButton,
  type ToolbarZoom,
  ZoomContext,
  ZoomFullButton,
} from "./ViewTab.js";
import {
  Field as DialogField,
  FontDialog,
  LanguageDialog,
  LayoutDialog,
  LIVE_DIALOG,
  ObjectSizeBox,
  ParagraphBox,
  ParagraphDialog,
  TabsDialog,
  UnitContext,
} from "./WordDialogs.js";

/**
 * A dialog as a card over the document, under the group of the button that opened it (`anchor`),
 * kept inside the toolbar's width. A press outside it (but on its button, which closes it itself)
 * dismisses it: what a live dialog applied stays, an OK one's changes are dropped.
 */
function DialogCard({
  anchor,
  onDismiss,
  children,
}: {
  anchor: HTMLElement | null;
  onDismiss: () => void;
  children: ReactNode;
}) {
  const card = useRef<HTMLDivElement>(null);
  const [place, setPlace] = useState<{ top: number; left: number } | null>(null);
  useIsomorphicLayoutEffect(() => {
    const element = card.current;
    const parent = element?.offsetParent;
    if (!element || !parent) return;
    const box = parent.getBoundingClientRect();
    const bar =
      anchor?.closest(".foli-toolbar") ?? element.parentElement?.querySelector(".foli-toolbar");
    const group = anchor?.closest(".foli-toolbar-group") ?? anchor;
    const top = (bar ?? element.parentElement ?? element).getBoundingClientRect().bottom - box.top;
    const want = group ? group.getBoundingClientRect().left - box.left : 8;
    const left = Math.max(8, Math.min(want, box.width - element.offsetWidth - 8));
    setPlace({ top, left });
  }, [anchor]);
  const dismiss = useRef(onDismiss);
  dismiss.current = onDismiss;
  useEffect(() => {
    const away = (event: PointerEvent) => {
      const target = event.target as Node | null;
      if (!target || card.current?.contains(target) || anchor?.contains(target)) return;
      dismiss.current();
    };
    document.addEventListener("pointerdown", away);
    return () => document.removeEventListener("pointerdown", away);
  }, [anchor]);
  return (
    <div ref={card} className="foli-dialog-card" style={place ?? undefined}>
      {children}
    </div>
  );
}

export interface FoliToolbarProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /**
   * Every button is disabled. Pass it whenever the canvas is `readOnly`: commands run through
   * the editor, which code may always change (`FoliEditor` does this for you).
   */
  disabled?: boolean | undefined;
  /**
   * Comment-only (`FoliEditor`'s `commentOnly`): every item is off but "New comment", undo and
   * redo, the review view and change navigation, Navigate, the navigation pane, the ruler and
   * field codes.
   */
  commentOnly?: boolean | undefined;
  /**
   * Called after a click ran a command, to show its result in the document (`FoliEditor`
   * focuses its canvas). Keyboard activation keeps the focus in the toolbar.
   */
  onClickCommand?: (() => void) | undefined;
  /** Accessible name of the toolbar (default "Formatting"). */
  label?: string | undefined;
  /**
   * Show "New comment": only where a comments pane (`FoliComments`) lets the comment be written
   * (`FoliEditor` passes it). Default false.
   */
  comments?: boolean | undefined;
  /**
   * Delete only the editor's author's comments (Review ▸ Delete, 49.5), as the pane's
   * `onlyOwnComments` (`FoliEditor` passes it). Default false; always so when `commentOnly`.
   */
  onlyOwnComments?: boolean | undefined;
  /**
   * Word's Review ▸ Compare (49.5): the app opens the other document and shows the result.
   * Without it, no Compare button.
   */
  compare?: ToolbarCompare | undefined;
  /**
   * Themes that Design ▸ Themes, Colors and Fonts list before Foli's own, by the names given: the
   * organization's, or the one a file came with (`packageTheme` of `@folijs/docx`).
   */
  themes?: readonly NamedTheme[] | undefined;
  /**
   * Word's Design ▸ Set as Default: gets the document's look (its theme, defaults and styles; plain
   * JSON) for the app to keep and give new documents (`withDocumentLook`). Foli stores nothing.
   * Without it, no such button.
   */
  onSetAsDefault?: ((look: DocumentLook) => void) | undefined;
  /**
   * The Font box also lists the fonts installed on the machine (Chromium browsers): opening it
   * the first time asks the browser's permission. Default true; false never asks.
   */
  localFonts?: boolean | undefined;
  /**
   * The unit of the dialogs' and boxes' lengths (Page setup, Paragraph, Tabs, column width,
   * Layout's Indent boxes): inches or centimetres. Default: the locale's, as Word's (inches in
   * the United States, Liberia and Myanmar, by `navigator.language`), else centimetres. Points
   * stay points where Word shows points (spacing, line spacing, character spacing). A box also
   * takes a length typed with its unit (`2 cm`, `1"`, `12 pt`). (1.11)
   */
  units?: LengthUnit | undefined;
  /**
   * Where an inserted picture's image file goes (`EditorViewOptions.upload`): with it, "Picture"
   * inserts one from a file; without it, it only edits a selected picture.
   */
  upload?: EditorViewOptions["upload"] | undefined;
  /**
   * The items, in groups (a separator between groups), in place of `defaultToolbarItems`: the
   * built-in ones from `toolbarItems`, and the app's own. "New comment" shows only with
   * `comments`; an empty group is left out.
   */
  items?: ToolbarGroups | undefined;
  /**
   * Tabs over the toolbar (a WAI-ARIA tab list with its own tab stop: arrow keys, Home and End
   * move between tabs and show each), each with its own groups of items, in place of `items`;
   * the first one shows at first. `defaultToolbarTabs` are Word's. Without tabs (or with none),
   * `items`. With tabs, `className` goes on the element around both (`.foli-ribbon`).
   */
  tabs?: readonly ToolbarTab[] | undefined;
  /**
   * The tab shown, by its key: with it the app decides (change it in `onTabChange`). A key that
   * is not among the tabs shown gives the first one.
   */
  tab?: string | undefined;
  /** The tab shown at first, while the app does not pass `tab` (default: the first one). */
  defaultTab?: string | undefined;
  /** Someone picked another tab (a click, or the arrow keys). */
  onTabChange?: ((key: string) => void) | undefined;
  /**
   * With tabs: the ribbon shows its tabs only, as Word's collapsed ribbon. A click on a tab (or
   * Enter, or ArrowDown) then shows its panel over the document until a command runs, Escape, or
   * a press or the focus goes elsewhere. A double-click on a tab, Ctrl+F1 and the ribbon's
   * collapse button toggle it. With it the app decides (change it in `onCollapsedChange`).
   */
  collapsed?: boolean | undefined;
  /** Collapsed at first, while the app does not pass `collapsed` (default false). */
  defaultCollapsed?: boolean | undefined;
  /** Someone collapsed or pinned the ribbon. */
  onCollapsedChange?: ((collapsed: boolean) => void) | undefined;
  /**
   * With tabs: Word's KeyTips. Alt pressed and released alone (the focus in the ribbon or the
   * document) shows a letter on each tab; a tab's letter shows that tab with a letter on each
   * of its items, an item's letter presses it (or focuses its box). Escape steps back; any other
   * key or a press puts them away. Default true.
   */
  keyTips?: boolean | undefined;
  /**
   * Not shown (Word's Focus, 37.6): its dialogs and the requests it answers (`openDialog`, the
   * link editor) still work; no KeyTips.
   */
  hidden?: boolean | undefined;
  /**
   * The pages' zoom, for the View tab's Zoom group (37.6: 100%, One Page, Multiple Pages, Page
   * Width): `FoliEditor` gives its own. Without it those buttons are disabled.
   */
  zoom?: ToolbarZoom | undefined;
  /**
   * With tabs: Word's File tab before the others (37.3), opening `FoliBackstage` over the page
   * with these props (the app's New, Open, Save, Save As and Close, Print's options); its KeyTip
   * is F. It stays usable when the toolbar is `disabled` or `commentOnly` (Print, Save As), the
   * properties then read-only. Without it, no File tab.
   */
  backstage?: Omit<FoliBackstageProps, "editor" | "onBack"> | undefined;
  /**
   * What happens to items that do not fit the toolbar's width: `"wrap"` (the default) puts
   * them on more rows; `"menu"` keeps one row and puts the groups that do not fit, whole, in a
   * panel under a "More" button at its end. The arrow keys go on into the panel (it opens) and
   * back; Escape closes it.
   */
  overflow?: "wrap" | "menu" | undefined;
  /**
   * The toolbar's strings in another language, each by its English text (`toolbarMessages`):
   * its items' names and tooltips, menus, colors, tabs, dialogs and their messages. A string not
   * given stays English. An app's own labels are its own to translate.
   */
  messages?: ToolbarMessages | undefined;
  className?: string | undefined;
}

/**
 * A group of toolbar items with a caption: a `role="group"` named by `label`, shown under it.
 * It has no `key` (a tab has: that tells them apart in `FoliEditor`'s `toolbar`).
 */
export interface ToolbarGroup {
  readonly label: string;
  readonly items: readonly ToolbarItem[];
  /**
   * Word's dialog launcher: an item shown as a small button in the caption's corner
   * (`.foli-toolbar-launcher`), named by its `label`, after the group's items for the arrow keys.
   * Usually a `ToolbarDialog` (`{ ...toolbarItems.pageSetup }`).
   */
  readonly launcher?: ToolbarItem | undefined;
  /**
   * The key of the item that starts the group's second row (Word's Font and Paragraph groups):
   * the items before it make the first row (1.11).
   */
  readonly wrapBefore?: string | undefined;
  /**
   * With `overflow="menu"`: its turn when the row is too narrow, 1 the first. Its large buttons
   * are drawn small, then the group becomes one button, before the next one's turn. Groups
   * without one come after, from the end of the row (49.8).
   */
  readonly shrink?: number | undefined;
}

/** A toolbar's groups, a separator between them: arrays of items, or groups with a caption. */
export type ToolbarGroups = readonly (readonly ToolbarItem[] | ToolbarGroup)[];

/** A tab of the toolbar: its items show while it is the selected one. */
export interface ToolbarTab {
  /** Unique among the tabs. */
  readonly key: string;
  /** The tab's text. */
  readonly label: string;
  /** Its items, in groups (as `FoliToolbarProps.items`); a key is unique within its tab. */
  readonly items: ToolbarGroups;
  /**
   * A tab that comes and goes with the selection (Word's Table tab): shown while this says so
   * (`editor` is the header, footer or note open on its page, else the body's, as for an item's
   * `enabled`). Runs after every transaction: keep it cheap. It is not selected for the user
   * when it comes (unless it is the `tab` or `defaultTab`); when the selected tab goes, the
   * first one shows (no `onTabChange`).
   */
  readonly visible?: ((state: EditorState, editor: Editor) => boolean) | undefined;
  /**
   * A tab of the selection, as Word's Table Design: drawn apart from the others
   * (`.foli-ribbon-tab-contextual`, in the accent color). Usually with `visible`.
   */
  readonly contextual?: boolean | undefined;
  /**
   * Its KeyTip, a letter or digit, or up to three (Word's "JT") (default: Word's for its key,
   * else one from its label; with its label translated, one from the translation).
   */
  readonly keyTip?: string | undefined;
}

/** What every toolbar item has. */
interface ToolbarItemBase {
  /** Unique in the toolbar (with tabs: in its tab); also its class, `foli-toolbar-<key>`. */
  readonly key: string;
  /** What it does: the tooltip, and the accessible name when an `icon` stands for the text. */
  readonly label: string;
  /** Visible text, which is then the accessible name (default `label`). */
  readonly text?: string | undefined;
  /** Shown instead of the text (a symbol or an SVG): `label` is then the accessible name. */
  readonly icon?: ReactNode | undefined;
  /**
   * `"large"`: as Word's large buttons, the group's height, its `icon` (if any) over its text,
   * which is then the accessible name (`.foli-toolbar-large`). Buttons, menus, color menus and
   * dialog buttons; a box or an app's control stays as it is. `"medium"`: as Word's small buttons
   * with a label, its `icon` beside its text, which names it (`.foli-toolbar-medium`). Both are
   * drawn small (the icon alone, else the text) when the row is too narrow.
   */
  readonly size?: "large" | "medium" | undefined;
  /**
   * Its KeyTip, a letter or digit, or up to three typed one after another (Word's "FP") (default:
   * one from its label that its tab has free). Ignored when `messages` translate its label: the
   * translation gives one (39.1).
   */
  readonly keyTip?: string | undefined;
  /**
   * Whether it can be used now. Default: a button's dry run of its `command` (`editor.can`); for
   * a menu, whether it has entries; any other kind, always (a box's `pick` is not dry-run).
   * Runs after every transaction: keep it cheap.
   */
  readonly enabled?: ((state: EditorState, editor: Editor) => boolean) | undefined;
}

/**
 * The other half of a button in two halves, as Word's Paste or Accept: the menu its arrow opens.
 * The two are one stop each for the arrow keys; ArrowDown on either opens the menu, and so does
 * the button's KeyTip, unless it is a toggle (Word's).
 */
export interface ToolbarSplitMenu {
  /** The arrow's name and the menu's (default: the button's, with "more options"). */
  readonly label?: string | undefined;
  /** Its entries, as a `ToolbarMenu`'s `actions`. */
  readonly actions: readonly ToolbarAction[] | ((editor: Editor) => readonly ToolbarAction[]);
  /** Whether the menu can be opened now (default: the button's `enabled`, else always). */
  readonly enabled?: ((state: EditorState, editor: Editor) => boolean) | undefined;
}

/** A toolbar button that runs a command. */
export interface ToolbarButton extends ToolbarItemBase {
  /**
   * What a press runs, on the editor of the header, footer or note open on its page, else the
   * body's (as the built-in buttons do).
   */
  readonly command: Command;
  /** A toggle: whether it shows as pressed (`aria-pressed`). Runs after every transaction. */
  readonly pressed?: ((state: EditorState, editor: Editor) => boolean) | undefined;
  /** A button in two halves: a press runs `command`, its arrow opens this menu (Word's Paste). */
  readonly menu?: ToolbarSplitMenu | undefined;
  readonly actions?: undefined;
  readonly select?: undefined;
  readonly colors?: undefined;
  readonly dialog?: undefined;
  readonly render?: undefined;
}

/** A toolbar menu button: a WAI-ARIA menu of its `actions`. */
export interface ToolbarMenu extends ToolbarItemBase {
  /**
   * Its entries, in order, or a function of the body's editor making them (as the built-in
   * menus do). Each entry is dry-run when the menu opens; without entries the button is disabled.
   */
  readonly actions: readonly ToolbarAction[] | ((editor: Editor) => readonly ToolbarAction[]);
  readonly command?: undefined;
  readonly select?: undefined;
  readonly colors?: undefined;
  readonly dialog?: undefined;
  readonly render?: undefined;
  readonly pressed?: undefined;
  readonly menu?: undefined;
}

/** An entry of a toolbar box. */
export interface ToolbarOption {
  /** What `pick` gets; unique in the box, and not "". */
  readonly value: string;
  readonly label: string;
}

/**
 * A toolbar box (a `select`), as the font box: Up and Down on a closed box apply each value
 * they pass. A built-in box with other entries is a copy:
 * `{ ...toolbarItems.size, select: { ...toolbarItems.size.select, options: () => mine } }`.
 */
export interface ToolbarSelect extends ToolbarItemBase {
  readonly select: {
    /** Its entries now. Runs after every transaction: keep it cheap. */
    readonly options: (state: EditorState) => readonly ToolbarOption[];
    /**
     * The entry shown: its `value`; null (or "") shows a blank entry (mixed, or nothing to
     * show), a value that is not among the options shows itself. Runs after every transaction.
     */
    readonly value: (state: EditorState) => string | null;
    /** What picking an entry runs. */
    readonly pick: (value: string) => Command;
  };
  readonly command?: undefined;
  readonly actions?: undefined;
  readonly colors?: undefined;
  readonly dialog?: undefined;
  readonly render?: undefined;
  readonly pressed?: undefined;
  readonly menu?: undefined;
}

/** A color of a toolbar color menu. */
export interface ToolbarColor {
  /** Its name in the menu (the accessible name); unique in the menu. */
  readonly name: string;
  /** Lowercase `#rrggbb`; null is the entry that removes the color. */
  readonly color: string | null;
  /**
   * A shade of the color `name` names, in percent: lighter above 0, darker below. Its
   * accessible name says so ("Accent 1, lighter 80%").
   */
  readonly shade?: number | undefined;
  /**
   * The color of the document's theme it is, when it is one: `pick` gets it, and what is given the
   * color then follows the theme.
   */
  readonly theme?: ThemeColorJSON | undefined;
}

/**
 * A toolbar color menu button (a WAI-ARIA menu of `menuitemradio`s, the current color checked
 * and shown on the button), as the text color's. A built-in one with another palette is a copy:
 * `{ ...toolbarItems.textColor, colors: { ...toolbarItems.textColor.colors, options: mine } }`.
 */
export interface ToolbarColorMenu extends ToolbarItemBase {
  readonly colors: {
    /** The palette, or one for the state (the document's theme colors, say). */
    readonly options: readonly ToolbarColor[] | ((state: EditorState) => readonly ToolbarColor[]);
    /**
     * The colors as swatches in a grid of this many columns, as Word's (the null entry a row
     * above it). Default: a list, each color by its name.
     */
    readonly columns?: number | undefined;
    /** The color at the selection (null: none, or mixed). Runs after every transaction. */
    readonly value: (state: EditorState) => string | null;
    /** What picking a color runs (null: the entry that removes it); `theme`: the entry's. */
    readonly pick: (color: string | null, theme?: ThemeColorJSON) => Command;
    /**
     * A last entry, "More colors…", that opens the browser's color field: `pick` then gets any
     * `#rrggbb`. Default false: the palette only.
     */
    readonly custom?: boolean | undefined;
    /**
     * With it the button is in two halves, as Word's: a press picks the color last picked here
     * (shown on the button; this one until then), its arrow opens the palette.
     */
    readonly press?: string | null | undefined;
  };
  readonly command?: undefined;
  readonly actions?: undefined;
  readonly select?: undefined;
  readonly dialog?: undefined;
  readonly render?: undefined;
  readonly pressed?: undefined;
  readonly menu?: undefined;
}

/**
 * The toolbar's own dialogs, for `ToolbarDialog.dialog`: `"link"` (as Mod-K), `"picture"`
 * (insert, or edit the selected one), `"insertTable"`, `"pageSetup"` (the caret's section),
 * `"crossReference"`, `"controlProperties"` (the content control at the caret), `"noteOptions"`,
 * `"columnWidth"` (the width of the selection's column, 19.4), `"paragraph"`, `"font"` and
 * `"tabs"` (Word's Paragraph, Font and Tabs dialogs for the selection, 1.11), `"pageBorders"`
 * (Word's Page Borders, the caret's section or the document), `"watermark"` (its Printed
 * Watermark dialog, every header), `"bordersShading"` (its Borders and Shading dialog for the
 * selected paragraphs), `"lineNumbers"` (its Line Numbers dialog, the caret's section),
 * `"symbol"` (its Symbol dialog: symbols by font and subset, special characters), `"dateTime"`
 * (its Date and Time dialog: the language's formats, as a field or as text), `"caption"` (its
 * Caption dialog), `"tableOfFigures"` (its Table of Figures dialog), `"equation"` (an
 * equation's linear form: a new one at the selection, or the selected one) and
 * `"tableProperties"` (Word's Table Properties for the selection's table, rows, columns and cells),
 * `"tableOptions"` (its Table Options: the table's default cell margins and spacing),
 * `"language"` (its Language dialog: Set Proofing Language for the selection, 38.2) and
 * `"chartData"` (its Edit Data for the selected chart: its data and title, 45.4), and
 * `"clipboard"` (the keys to cut, copy and paste with, 49.3), `"pasteSpecial"` (Word's Paste
 * Special, 52.4) and `"style"` (Word's Create New
 * Style from the selection, 50.4; `openStyleDialog` asks for the one that changes a style), and
 * the lists' (Phase 51): `"bullet"`, `"numberFormat"` and `"multilevelList"` (Word's Define New
 * Bullet, Number Format and Multilevel List), `"listIndents"` and `"numberingValue"`; the table's
 * (Phase 53): `"sort"` (paragraphs or a table's rows), `"textToTable"`, `"tableToText"`,
 * `"splitCells"`, `"insertCells"`, `"deleteCells"` and `"formula"`; and the theme's (Phase 55):
 * `"themeColors"` and `"themeFonts"`.
 */
export type ToolbarDialogName =
  | "sort"
  | "textToTable"
  | "tableToText"
  | "splitCells"
  | "insertCells"
  | "deleteCells"
  | "formula"
  | "bullet"
  | "numberFormat"
  | "multilevelList"
  | "listIndents"
  | "numberingValue"
  | "clipboard"
  | "pasteSpecial"
  | "style"
  | "shortcuts"
  | "chartData"
  | "language"
  | "tableProperties"
  | "tableOptions"
  | "symbol"
  | "equation"
  | "caption"
  | "tableOfFigures"
  | "dateTime"
  | "layout"
  | "layoutWrapping"
  | "layoutSize"
  | "bordersShading"
  | "lineNumbers"
  | "pageBorders"
  | "watermark"
  | "paragraph"
  | "font"
  | "tabs"
  | "link"
  | "picture"
  | "insertTable"
  | "pageSetup"
  | "crossReference"
  | "controlProperties"
  | "noteOptions"
  | "columnWidth"
  | "themeColors"
  | "themeFonts";

/** What an app's dialog gets. */
export interface ToolbarDialogProps {
  /** Where the toolbar's commands go: the header, footer or note open on its page, else the body. */
  readonly editor: Editor;
  /**
   * Closes the dialog. `applied`: it changed the document, so the focus goes there
   * (`onClickCommand`); otherwise back to the dialog's button.
   */
  readonly close: (applied?: boolean) => void;
}

/**
 * A toolbar button that opens the app's dialog under the toolbar, as Picture… does: a
 * `role="dialog"` named by `label` (classes `foli-toolbar-dialog` and
 * `foli-toolbar-<key>-dialog`). The focus goes to its first field or button; Escape closes it
 * back to its button; a disabled toolbar closes it.
 */
export interface ToolbarDialog extends ToolbarItemBase {
  /**
   * The dialog's content (rendered as a component's body: hooks are fine), or the name of one
   * of the toolbar's own dialogs, which the button then opens as its built-in item or menu
   * entry does. Such a button is enabled where that dialog applies, unless `enabled` says.
   */
  readonly dialog: ((props: ToolbarDialogProps) => ReactNode) | ToolbarDialogName;
  /** A toggle: whether the button shows as pressed. Runs after every transaction. */
  readonly pressed?: ((state: EditorState, editor: Editor) => boolean) | undefined;
  /** A button in two halves: a press opens the dialog, its arrow this menu (Word's Link). */
  readonly menu?: ToolbarSplitMenu | undefined;
  readonly command?: undefined;
  readonly actions?: undefined;
  readonly select?: undefined;
  readonly colors?: undefined;
  readonly render?: undefined;
}

/**
 * What an app's own control gets: `ref`, `tabIndex` and `onFocus` go on its focusable element
 * (a DOM element, or a component that passes them on: React 18 does not pass `ref` to a
 * function component).
 */
export interface ToolbarCustomProps {
  /** Where the toolbar's commands go: the header, footer or note open on its page, else the body. */
  readonly editor: Editor;
  /** The toolbar is disabled, or the item's `enabled` says no: stay focusable (`aria-disabled`). */
  readonly disabled: boolean;
  /** The toolbar has one tab stop: 0 on the item the arrow keys are on, else -1. */
  readonly tabIndex: 0 | -1;
  /** The element the toolbar's arrow keys focus. */
  readonly ref: (element: HTMLElement | null) => void;
  /** Moves the toolbar's tab stop here. */
  readonly onFocus: () => void;
}

/**
 * A toolbar item the app renders itself (a search field, a zoom slider, a button with a
 * popover). It must render one focusable element with the props' `ref`, `tabIndex` and
 * `onFocus`: without it the toolbar's tab stop can land on nothing. The control names itself
 * (`label` is not shown), shows `disabled` itself (`aria-disabled`) and decides what a click
 * does to the focus. The toolbar's ArrowLeft, ArrowRight, Home and End move between items: a
 * control that needs them stops their propagation. Enabled unless `enabled` says no.
 */
export interface ToolbarCustom extends ToolbarItemBase {
  /** The control. Rendered as a component's body: hooks (`useEditorState`) are fine. */
  readonly render: (props: ToolbarCustomProps) => ReactNode;
  readonly command?: undefined;
  readonly actions?: undefined;
  readonly select?: undefined;
  readonly colors?: undefined;
  readonly dialog?: undefined;
  readonly pressed?: undefined;
  readonly menu?: undefined;
}

/**
 * A toolbar item, built-in (`toolbarItems`) or the app's own: a button running a command, a
 * menu button, a box, a color menu, a button opening a dialog, or the app's own control
 * (`ToolbarCustom`, which does for itself what follows). The
 * toolbar keeps one tab stop for all its items (arrow keys, Home and End move
 * between them), gives toggles `aria-pressed` and an item that cannot apply now `aria-disabled`
 * (still focusable), and leaves the focus and selection in the document on click.
 */
export type ToolbarItem =
  | ToolbarButton
  | ToolbarMenu
  | ToolbarSelect
  | ToolbarColorMenu
  | ToolbarDialog
  | ToolbarCustom;

/** An entry of a toolbar menu (a `menuitem`, or a `menuitemcheckbox` when it has `checked`). */
export interface ToolbarAction {
  /** Unique in its menu. */
  readonly key: string;
  readonly label: string;
  /** What it runs; a dry run when the menu opens decides whether it is enabled. */
  readonly command: Command;
  /** A checkable entry: whether it is checked (with the same arguments as `pressed`). */
  readonly checked?: ((state: EditorState, editor: Editor) => boolean) | undefined;
}

/**
 * Any item, as the toolbar reads it; the dialogs are only the built-in items'. Each of those has its own
 * cheap `enabled`, not a dry run: that runs after every transaction, and a dry run builds the
 * whole transaction (for a block type over a large selection, quadratic in the number of blocks).
 */
interface Item extends ToolbarItemBase {
  command?: Command | undefined;
  pressed?: ((state: EditorState, editor: Editor) => boolean) | undefined;
  colors?: ToolbarColorMenu["colors"] | undefined;
  /** An action menu button (the table menu): its commands, in order. */
  actions?: readonly Action[] | ((editor: Editor) => readonly Action[]) | undefined;
  /** An action menu whose single-character entries show as a grid this wide (the symbols). */
  columns?: number | undefined;
  /** A button opening a dialog: the picture's, or an app's. */
  dialog?: ToolbarDialog["dialog"] | undefined;
  render?: ToolbarCustom["render"] | undefined;
  select?: ToolbarSelect["select"] | undefined;
  /**
   * A menu's entry as a button of its own (the ribbon's), made from the body's editor: a press
   * runs it as its menu does (its dialog, its focus). `command` is then only what applies
   * without the toolbar (no pages, no story to open).
   */
  entry?: ((body: Editor) => Action) | undefined;
  /** What a double-click runs instead (the format painter's: on until Escape). */
  double?: Command | undefined;
  /** Its arrow's menu (`ToolbarSplitMenu`): `halves` makes two items of it. */
  menu?: ToolbarSplitMenu | undefined;
  /** Which half of a button in two it is, once made two (`halves`). */
  half?: "press" | "arrow" | undefined;
}

/**
 * The items the toolbar draws and moves between: a button in two halves is two, its press and
 * then its arrow (a menu button of its own, `<key>-menu`).
 */
const halves = (item: Item): readonly Item[] => {
  if (!item.menu && item.colors?.press === undefined) return [item];
  const { menu, enabled } = item;
  const arrow: Item = {
    key: `${item.key}-menu`,
    label: menu?.label ?? item.label,
    text: menu?.label,
    enabled: menu?.enabled ?? enabled,
    half: "arrow",
    ...(menu ? { actions: menu.actions } : { colors: item.colors }),
  };
  return [{ ...item, menu: undefined, half: "press" }, arrow];
};
/** The item's key as the app gave it (an arrow's is its button's). */
const givenKey = (item: Item) =>
  item.half === "arrow" ? item.key.slice(0, -"-menu".length) : item.key;

/** Menus of things to insert or looks: "Continuous" or "Linear Down" alone would not say what. */
const NAMED_BY_ITEM: ReadonlySet<string> = new Set([
  "breaks",
  "changeCase",
  "coverPage",
  "equation",
  "shapeGradient",
  "shapeStyles",
  "symbol",
]);
/** Entries turned on and off in the menu of something else: they say what they are. */
const OWN_NAMES: ReadonlySet<string> = new Set([
  "headerRow",
  "firstPage",
  "evenPages",
  "linkPrevious",
]);
/**
 * What an entry's change is called in the list of undo steps (52.2): a choice of the item's (Landscape,
 * of Orientation) by the item, a deed (Insert row above) by itself.
 */
const changeOf = (item: Item, action: Action): string => {
  if (action.grid) return "Insert table";
  const of = givenKey(item);
  if (of === "fields" && action.key === "date") return "Date and time";
  const choice = action.checked
    ? !OWN_NAMES.has(action.key)
    : NAMED_BY_ITEM.has(of) && !action.key.startsWith("remove");
  return choice ? item.label : action.label;
};

/**
 * Runs a toggle (`on`: whether it is on) so that Repeat turns on what this turned on, or off, and
 * never back (ADR-0028).
 */
const runToggle = (
  editor: Editor,
  name: string,
  command: Command,
  on: (state: EditorState, editor: Editor) => boolean,
): void => {
  const was = on(editor.state, editor);
  let made: boolean | null = null;
  const repeat: Command = (state, dispatch) =>
    (made === null || on(state, editor) !== made) && command(state, dispatch);
  making({ name, repeat }, () => editor.run(command));
  const now = on(editor.state, editor);
  if (now !== was) made = now;
};

/** A built-in menu's entry: it may open a dialog or move the focus. @internal */
export interface Action extends ToolbarAction {
  /** With `dialog`, `command` says whether it applies: the dialog does the rest. */
  dialog?: Exclude<ToolbarDialogName, "link" | "picture">;
  /** It takes the focus where it belongs (into a story, or back to the body). */
  movesFocus?: boolean;
  /** Drawn in this font, which its name also says (a recent symbol's). */
  font?: string | undefined;
  /** A square of the table grid picker: the table its press inserts (`label` takes these). */
  grid?: { rows: number; columns: number } | undefined;
  /** The heading of the part of the menu it is in (Light Variations), over its first entry. */
  heading?: string | undefined;
  /** The pages show what it would do while the pointer or the keys rest on it (the body's state). */
  previews?: boolean | undefined;
  /** What it looks like, after its label; `state`: the body's. */
  sample?: ((state: EditorState) => ReactNode) | undefined;
  /** `label` is a name of the document's or the app's: shown as it is in every language. */
  verbatim?: boolean | undefined;
}

/** At most so many people to choose from in Show Markup. */
const MOST_PEOPLE = 40;

/** Show Markup's entries: what shows of the changes, where, and whose. */
function markupActions(body: Editor): readonly Action[] {
  const markup = (state: EditorState) => trackState(state)?.markup;
  const kinds = [
    ["comments", "Comments"],
    ["changes", "Insertions and deletions"],
    ["formatting", "Formatting"],
  ] as const;
  const balloons = [
    ["all", "Show revisions in balloons"],
    ["inline", "Show all revisions inline"],
    ["formatting", "Show only formatting in balloons"],
  ] as const;
  const { state } = body;
  const hidden = markup(state)?.hiddenAuthors ?? [];
  const people = [
    ...new Set([
      ...hidden,
      ...reviewList(state).map((entry) => entry.author),
      ...(wordContext(state)?.envelope.comments ?? []).map((comment) => comment.author),
    ]),
  ]
    .sort((a, b) => a.localeCompare(b))
    .slice(0, MOST_PEOPLE);
  return [
    ...kinds.map(
      ([key, label]): Action => ({
        key,
        label,
        checked: (now) => markup(now)?.[key] !== false,
        command: (now, dispatch) =>
          setShownMarkup({ [key]: markup(now)?.[key] === false })(now, dispatch),
      }),
    ),
    ...balloons.map(
      ([value, label]): Action => ({
        key: `balloons-${value}`,
        label,
        heading: "Balloons",
        checked: (now) => (markup(now)?.balloons ?? "inline") === value,
        command: setShownMarkup({ balloons: value }),
      }),
    ),
    {
      key: "everyone",
      label: "All reviewers",
      heading: "Specific people",
      checked: (now) => !markup(now)?.hiddenAuthors?.length,
      command: setShownMarkup({ hiddenAuthors: [] }),
    },
    ...people.map((author): Action => {
      const out = (now: EditorState) => markup(now)?.hiddenAuthors ?? [];
      return {
        key: `person:${author}`,
        label: author || "Unknown author",
        verbatim: author !== "",
        heading: "Specific people",
        checked: (now) => !out(now).includes(author),
        command: (now, dispatch) =>
          setShownMarkup({
            hiddenAuthors: out(now).includes(author)
              ? out(now).filter((name) => name !== author)
              : [...out(now), author],
          })(now, dispatch),
      };
    }),
  ];
}

/** The entries under each list menu's tiles (`ListMenu`), the menus told by them. */
const LIST_ACTIONS: Readonly<Record<ListMenuKind, readonly Action[]>> = {
  bullets: [
    {
      key: "defineBullet",
      label: "Define new bullet…",
      command: requestDialog("bullet"),
      dialog: "bullet",
    },
  ],
  numbers: [
    {
      key: "defineNumberFormat",
      label: "Define new number format…",
      command: requestDialog("numberFormat"),
      dialog: "numberFormat",
    },
    {
      key: "numberingValue",
      label: "Set numbering value…",
      command: requestDialog("numberingValue"),
      dialog: "numberingValue",
    },
  ],
  multilevel: [
    {
      key: "defineMultilevelList",
      label: "Define new multilevel list…",
      command: requestDialog("multilevelList"),
      dialog: "multilevelList",
    },
  ],
};

/** Word's theme columns, in its order: the color as text names it, and its name. */
const THEME_COLUMNS = [
  ["background1", "Background 1"],
  ["text1", "Text 1"],
  ["background2", "Background 2"],
  ["text2", "Text 2"],
  ["accent1", "Accent 1"],
  ["accent2", "Accent 2"],
  ["accent3", "Accent 3"],
  ["accent4", "Accent 4"],
  ["accent5", "Accent 5"],
  ["accent6", "Accent 6"],
] as const;
type ThemeColumn = (typeof THEME_COLUMNS)[number][0];
/** Word's standard colors, the row under the theme's. */
const STANDARD_COLORS: readonly ToolbarColor[] = [
  { name: "Dark red", color: "#c00000" },
  { name: "Red", color: "#ff0000" },
  { name: "Orange", color: "#ffc000" },
  { name: "Yellow", color: "#ffff00" },
  { name: "Light green", color: "#92d050" },
  { name: "Green", color: "#00b050" },
  { name: "Light blue", color: "#00b0f0" },
  { name: "Blue", color: "#0070c0" },
  { name: "Dark blue", color: "#002060" },
  { name: "Purple", color: "#7030a0" },
];

/** The theme's color `name` (RRGGBB) as the document shows it; the standard one without a theme. */
const themeColor = (state: EditorState, name: ThemeColumn) => slotColor(themeOf(state), name);
const slotColor = (theme: ThemeJSON | undefined, name: ThemeColumn) => {
  const value = colorOfTheme(theme, name);
  return (value ?? (STANDARD_THEME[themeSlot(name) as string] as string)).toUpperCase();
};

/** Word's color grid for a theme: each theme color and five shades, then the standard colors. */
const themeGrid = (theme: ThemeJSON | undefined): ToolbarColor[] => {
  const columns = THEME_COLUMNS.map(([slot, name]) => {
    const color = `#${slotColor(theme, slot).toLowerCase()}`;
    return { slot, name, color, shades: shadesOf(color) };
  });
  const rows: ToolbarColor[] = columns.map(({ slot, name, color }) => ({
    name,
    color,
    theme: { color: slot },
  }));
  for (let row = 0; row < 5; row++)
    for (const { slot, name, color, shades } of columns) {
      const percent = shades[row] as number;
      rows.push({
        name,
        color: shade(color, percent),
        shade: percent,
        theme: { color: slot, ...shadeLink(percent) },
      });
    }
  return [...rows, ...STANDARD_COLORS];
};
// One grid per theme: it is the same until the theme changes.
const grids = new WeakMap<object, ToolbarColor[]>();
const NO_THEME = {};
const themeOf = (state: EditorState) => wordContext(state)?.envelope.theme;
const themeColors = (state: EditorState): readonly ToolbarColor[] => {
  const theme = themeOf(state);
  let grid = grids.get(theme ?? NO_THEME);
  if (!grid) {
    grid = themeGrid(theme);
    grids.set(theme ?? NO_THEME, grid);
  }
  return grid;
};
/** The colors without their shades: what a dialog's box lists. */
const plainColors = (state: EditorState) =>
  themeColors(state).filter(
    (c): c is ToolbarColor & DialogColor => c.shade === undefined && c.color !== null,
  );
const TEXT_COLORS = (state: EditorState): readonly ToolbarColor[] => [
  { name: "Automatic", color: null },
  ...themeColors(state),
];
/** Word's highlight colors, in its order (a document opened in Word shows these exactly). @internal */
export const HIGHLIGHTS: readonly ToolbarColor[] = [
  { name: "None", color: null },
  { name: "Yellow", color: "#ffff00" },
  { name: "Bright green", color: "#00ff00" },
  { name: "Turquoise", color: "#00ffff" },
  { name: "Pink", color: "#ff00ff" },
  { name: "Blue", color: "#0000ff" },
  { name: "Red", color: "#ff0000" },
  { name: "Dark blue", color: "#000080" },
  { name: "Teal", color: "#008080" },
  { name: "Green", color: "#008000" },
  { name: "Violet", color: "#800080" },
  { name: "Dark red", color: "#800000" },
  { name: "Dark yellow", color: "#808000" },
  { name: "Gray 50%", color: "#808080" },
  { name: "Gray 25%", color: "#c0c0c0" },
  { name: "Black", color: "#000000" },
];
/** Page colors (Design ▸ Page Color): Word's grid, as the text color's. */
const PAGE_COLORS = (state: EditorState): readonly ToolbarColor[] => [
  { name: "No Color", color: null },
  ...themeColors(state),
];
/** Cell shadings: Word's grid, as the text color's. */
const SHADINGS = (state: EditorState): readonly ToolbarColor[] => [
  { name: "None", color: null },
  ...themeColors(state),
];

/** The cell around the selection's start, if any (cheap: the start's ancestors). */
function cellAt(state: EditorState) {
  const { $from } = state.selection;
  for (let d = $from.depth; d > 0; d--)
    if ($from.node(d).type.name === "tableCell") return $from.node(d);
  // A cell selection starts before its first cell.
  const after = $from.nodeAfter;
  return after?.type.name === "tableCell" ? after : null;
}
const inTable = (state: EditorState) => cellAt(state) !== null;
/** Column widths change only when not tracking (Foli does not record them; style, shading do). */
const canFormatTable = (state: EditorState) => inTable(state) && trackState(state)?.on !== true;

/** Word's table grid picker (Insert ▸ Table): ten columns by eight rows, row by row. */
const GRID_COLUMNS = 10;
const TABLE_GRID: readonly Action[] = Array.from({ length: 8 * GRID_COLUMNS }, (_, i) => {
  const rows = Math.floor(i / GRID_COLUMNS) + 1;
  const columns = (i % GRID_COLUMNS) + 1;
  return {
    key: `grid-${rows}-${columns}`,
    label: "{columns}x{rows} Table",
    command: insertTable(rows, columns),
    grid: { rows, columns },
  };
});

const TABLE_ACTIONS: readonly Action[] = [
  { key: "insertTable", label: "Insert table…", command: insertTable(1, 1), dialog: "insertTable" },
  { key: "rowAbove", label: "Insert row above", command: insertRow(-1) },
  { key: "rowBelow", label: "Insert row below", command: insertRow(1) },
  { key: "columnLeft", label: "Insert column left", command: insertColumn(-1) },
  { key: "columnRight", label: "Insert column right", command: insertColumn(1) },
  { key: "deleteRows", label: "Delete rows", command: deleteRows },
  { key: "deleteColumns", label: "Delete columns", command: deleteColumns },
  { key: "deleteTable", label: "Delete table", command: deleteTable },
  { key: "mergeCells", label: "Merge cells", command: mergeCells },
  { key: "splitCell", label: "Split cell", command: splitCell },
  { key: "splitCells", label: "Split cells…", command: canFormatTable, dialog: "splitCells" },
  {
    key: "textToTable",
    label: "Convert text to table…",
    dialog: "textToTable",
    command: (state) =>
      isWord(state) &&
      trackState(state)?.on !== true &&
      !state.selection.empty &&
      !(state.selection instanceof CellSelection),
  },
  {
    key: "columnWidth",
    label: "Column width…",
    dialog: "columnWidth",
    command: canFormatTable,
  },
  // Word's Table Properties (36.3).
  {
    key: "tableProperties",
    label: "Table properties…",
    dialog: "tableProperties",
    command: inTable,
  },
  {
    key: "headerRow",
    label: "Repeat as header row",
    command: toggleHeaderRow,
    checked: isHeaderRow,
  },
];

const SECTION_ACTIONS: readonly Action[] = [
  {
    key: "pageSetup",
    label: "Page setup…",
    command: (state) => sectionAt(state) !== null,
    dialog: "pageSetup",
  },
  { key: "breakNext", label: "Section break: next page", command: insertSectionBreak("nextPage") },
  {
    key: "breakContinuous",
    label: "Section break: continuous",
    command: insertSectionBreak("continuous"),
  },
  { key: "breakEven", label: "Section break: even page", command: insertSectionBreak("evenPage") },
  { key: "breakOdd", label: "Section break: odd page", command: insertSectionBreak("oddPage") },
  { key: "removeBreak", label: "Remove section break", command: removeSectionBreak },
  { key: "columnBreak", label: "Column break", command: insertColumnBreak },
];

// ---------- Word's Layout tab: Margins, Orientation, Size, Columns, Breaks (30.5) ----------

/** The caret's section's page as Word measures it (Letter when the file gives none). */
const pageOf = (state: EditorState) => {
  const setup = sectionAt(state)?.setup ?? {};
  const width = setup.pageSize?.width ?? 12_240;
  const height = setup.pageSize?.height ?? 15_840;
  const landscape =
    (setup.pageSize?.orientation ?? (width > height ? "landscape" : "portrait")) === "landscape";
  return { setup, width, height, landscape };
};
/** A command that sets the caret's section, checked where it already shows `shows`. */
const sectionEntry = (
  key: string,
  label: string,
  setup: (state: EditorState) => SectionSetup,
  shows: (state: EditorState) => boolean,
): ToolbarAction => ({
  key,
  label,
  // The one already shown stays enabled (Word's menus pick it again): it changes nothing.
  command: (state, dispatch) => {
    const at = sectionAt(state);
    if (!at) return false;
    if (shows(state)) return true;
    return setSectionSetup(refitted(at.setup, setup(state)))(state, dispatch);
  },
  checked: (state) => sectionAt(state) !== null && shows(state),
});

/**
 * Word's margin presets, in twips: top, bottom, left (inside when mirrored), right (outside).
 * Mirrored (42.5) mirrors the document's margins; the others turn that off, as Word's do.
 */
const MARGINS = [
  { key: "normal", label: "Normal", top: 1440, bottom: 1440, left: 1440, right: 1440 },
  { key: "narrow", label: "Narrow", top: 720, bottom: 720, left: 720, right: 720 },
  { key: "moderate", label: "Moderate", top: 1440, bottom: 1440, left: 1080, right: 1080 },
  { key: "wide", label: "Wide", top: 1440, bottom: 1440, left: 2880, right: 2880 },
  { key: "mirrored", label: "Mirrored", top: 1440, bottom: 1440, left: 1800, right: 1440 },
] as const;
const MARGIN_ACTIONS: readonly Action[] = [
  ...MARGINS.map(({ key, label, top, bottom, left, right }): Action => {
    const mirror = key === "mirrored";
    const shows = (state: EditorState) => {
      const m = pageOf(state).setup.margins ?? {};
      return (
        mirrorMargins(state) === mirror &&
        Math.abs(m.top ?? 1440) === top &&
        Math.abs(m.bottom ?? 1440) === bottom &&
        (m.left ?? 1440) === left &&
        (m.right ?? 1440) === right
      );
    };
    return {
      key: `margins-${key}`,
      label,
      // The one already shown stays enabled (Word's menus pick it again): it changes nothing.
      command: (state, dispatch) => {
        const at = sectionAt(state);
        if (!at) return false;
        if (shows(state)) return true;
        // The margins and the mirroring in one undo step, from an open header too.
        return onBody(
          chainCommands([
            setSectionSetup(refitted(at.setup, { margins: { top, bottom, left, right } })),
            setMirrorMargins(mirror),
          ]),
        )(state, dispatch);
      },
      checked: (state) => sectionAt(state) !== null && shows(state),
    };
  }),
  {
    key: "customMargins",
    label: "Custom margins…",
    command: (state) => sectionAt(state) !== null,
    dialog: "pageSetup",
  },
];

/** Word's Wrap Text options (33.4), in its menu's order and words. */
const WRAP_LABELS: Readonly<Record<ObjectWrap, { label: string }>> = {
  inline: { label: "In Line with Text" },
  square: { label: "Square" },
  tight: { label: "Tight" },
  through: { label: "Through" },
  topAndBottom: { label: "Top and Bottom" },
  behind: { label: "Behind Text" },
  inFront: { label: "In Front of Text" },
};

/** Word's Position presets (33.4), in its menu's order. */
const POSITION_LABELS: Readonly<Record<ObjectPosition, { label: string }>> = {
  topLeft: { label: "Top left" },
  topCenter: { label: "Top center" },
  topRight: { label: "Top right" },
  middleLeft: { label: "Middle left" },
  middleCenter: { label: "Middle center" },
  middleRight: { label: "Middle right" },
  bottomLeft: { label: "Bottom left" },
  bottomCenter: { label: "Bottom center" },
  bottomRight: { label: "Bottom right" },
};

/**
 * The selected object's place on its page, as the view draws it: the body's only (an object in an
 * open header, footer or box is not measured; its layout changes keep its offsets).
 */
const placementOf = (editor: Editor, pos: number) =>
  editor.storyView && !editor.storyView.open
    ? (editor.storyView.objectPlacement?.(pos) ?? undefined)
    : undefined;

/** Wrap Text (Layout ▸ Arrange, Picture Format, Layout Options): the selected object's wrapping. */
function wrapActions(editor: Editor): readonly Action[] {
  return [
    ...OBJECT_WRAPS.map(
      (wrap): Action => ({
        key: `wrap-${wrap}`,
        label: WRAP_LABELS[wrap].label,
        checked: (state) => {
          const object = selectedObject(state);
          return !!object && objectWrap(object.node) === wrap;
        },
        command: (state, dispatch) => {
          const object = selectedObject(state);
          if (!object || trackState(state)?.on === true) return false;
          // The current choice stays enabled, as Word's; measured only when it runs.
          if (objectWrap(object.node) === wrap) return true;
          if (!dispatch) return setObjectWrap(object.pos, wrap)(state);
          return setObjectWrap(object.pos, wrap, placementOf(editor, object.pos))(state, dispatch);
        },
      }),
    ),
    ...(
      [
        { key: "moveWithText", label: "Move with Text", moves: true },
        { key: "fixOnPage", label: "Fix Position on Page", moves: false },
      ] as const
    ).map(
      ({ key, label, moves }): Action => ({
        key,
        label,
        checked: (state) => {
          const object = selectedObject(state);
          return !!object?.node.attrs.float && objectMovesWithText(object.node) === moves;
        },
        command: (state, dispatch) => {
          const object = selectedObject(state);
          if (!object?.node.attrs.float || trackState(state)?.on === true) return false;
          if (objectMovesWithText(object.node) === moves) return true;
          if (!dispatch) return true;
          return setObjectMovesWithText(
            object.pos,
            moves,
            placementOf(editor, object.pos),
          )(state, dispatch);
        },
      }),
    ),
    {
      key: "wrapMore",
      label: "More Layout Options…",
      command: (state) => objectLayoutEnabled(state),
      dialog: "layoutWrapping",
    },
  ];
}

/** Position (Layout ▸ Arrange, Picture Format): in line, or one of Word's nine presets. */
function positionActions(editor: Editor): readonly Action[] {
  return [
    {
      key: "position-inline",
      label: "In Line with Text",
      checked: (state) => {
        const object = selectedObject(state);
        return !!object && !object.node.attrs.float;
      },
      command: (state, dispatch) => {
        const object = selectedObject(state);
        if (!object || trackState(state)?.on === true) return false;
        if (!object.node.attrs.float) return true;
        return setObjectWrap(object.pos, "inline")(state, dispatch);
      },
    },
    ...(Object.keys(POSITION_LABELS) as ObjectPosition[]).map(
      (position): Action => ({
        key: `position-${position}`,
        label: POSITION_LABELS[position].label,
        checked: (state) => {
          const object = selectedObject(state);
          return !!object && objectPosition(object.node) === position;
        },
        command: (state, dispatch) => {
          const object = selectedObject(state);
          if (!object || trackState(state)?.on === true) return false;
          if (objectPosition(object.node) === position) return true;
          return setObjectPosition(object.pos, position)(state, dispatch);
        },
      }),
    ),
    {
      key: "positionMore",
      label: "More Layout Options…",
      command: (state) => objectLayoutEnabled(state),
      dialog: "layout",
    },
  ];
}

/** Bring Forward (Picture Format ▸ Arrange, 33.6): Word's three entries. */
function forwardActions(editor: Editor): readonly Action[] {
  return [
    ...(
      [
        { key: "bringForward", label: "Bring Forward", order: "forward" },
        { key: "bringToFront", label: "Bring to Front", order: "front" },
      ] as const
    ).map(
      ({ key, label, order }): Action => ({
        key,
        label,
        command: (state, dispatch) => {
          const object = selectedObject(state);
          return !!object && setObjectOrder(object.pos, order)(state, dispatch);
        },
      }),
    ),
    {
      key: "bringInFront",
      label: "Bring in Front of Text",
      command: (state, dispatch) => {
        const object = selectedObject(state);
        if (!object || objectWrap(object.node) === "inFront") return false;
        if (!dispatch) return setObjectWrap(object.pos, "inFront")(state);
        return setObjectWrap(
          object.pos,
          "inFront",
          placementOf(editor, object.pos),
        )(state, dispatch);
      },
    },
  ];
}

/** Send Backward (Picture Format ▸ Arrange, 33.6): Word's three entries. */
function backwardActions(editor: Editor): readonly Action[] {
  return [
    ...(
      [
        { key: "sendBackward", label: "Send Backward", order: "backward" },
        { key: "sendToBack", label: "Send to Back", order: "back" },
      ] as const
    ).map(
      ({ key, label, order }): Action => ({
        key,
        label,
        command: (state, dispatch) => {
          const object = selectedObject(state);
          return !!object && setObjectOrder(object.pos, order)(state, dispatch);
        },
      }),
    ),
    {
      key: "sendBehind",
      label: "Send Behind Text",
      command: (state, dispatch) => {
        const object = selectedObject(state);
        if (!object || objectWrap(object.node) === "behind") return false;
        if (!dispatch) return setObjectWrap(object.pos, "behind")(state);
        return setObjectWrap(
          object.pos,
          "behind",
          placementOf(editor, object.pos),
        )(state, dispatch);
      },
    },
  ];
}

/** Align (Picture Format ▸ Arrange, 33.6): the object in the margins. */
const ALIGN_OBJECT_ACTIONS: readonly Action[] = (
  [
    { key: "alignObjectLeft", label: "Align Left", align: "left" },
    { key: "alignObjectCenter", label: "Align Center", align: "center" },
    { key: "alignObjectRight", label: "Align Right", align: "right" },
    { key: "alignObjectTop", label: "Align Top", align: "top" },
    { key: "alignObjectMiddle", label: "Align Middle", align: "middle" },
    { key: "alignObjectBottom", label: "Align Bottom", align: "bottom" },
  ] as const
)
  .map(
    ({ key, label, align }): Action => ({
      key,
      label,
      command: (state, dispatch) => {
        const object = selectedObject(state);
        return !!object && alignObject(object.pos, align)(state, dispatch);
      },
    }),
  )
  .concat({
    // Word's Use Alignment Guides (44.3): the guides a drag or a resize snaps to, on or off.
    key: "alignmentGuides",
    label: "Use Alignment Guides",
    command: toggleAlignmentGuides,
    checked: alignmentGuidesShown,
  });

/** Whether a picture or text box is selected and its layout can change (not while tracking). */
const objectLayoutEnabled = (state: EditorState) =>
  !!selectedObject(state) && trackState(state)?.on !== true;

// ---------- Shape Format (34.5): fill, outline, styles of a selected shape or text box ----------

/** The selected shape or text box that can change, and where it is. */
const selectedDrawing = (state: EditorState) => {
  const object = selectedObject(state);
  const name = object?.node.type.name;
  return object && (name === "shape" || name === "textBox") && trackState(state)?.on !== true
    ? object
    : null;
};
const drawingSelected = (state: EditorState) => selectedDrawing(state) !== null;
/** A selected shape (not a text box): what has dashes, ends, styles. */
const shapeSelected = (state: EditorState) => selectedDrawing(state)?.node.type.name === "shape";
/** Lines Word gives arrow ends (Shape Outline ▸ Arrows). */
const LINE_SHAPES = new Set(["line", "straightConnector1", "bentConnector3", "curvedConnector3"]);
const lineSelected = (state: EditorState) =>
  LINE_SHAPES.has(String(selectedDrawing(state)?.node.attrs.geometry));

/** `look` applied to the selected shape or text box. */
const looks =
  (look: ShapeLook): Command =>
  (state, dispatch) => {
    const object = selectedDrawing(state);
    return !!object && setShapeLook(object.pos, look)(state, dispatch);
  };
const outlineOf = (state: EditorState) =>
  selectedDrawing(state)?.node.attrs.outline as
    | {
        color?: string;
        theme?: ColorLinkJSON | null;
        width?: number;
        dash?: string;
        head?: unknown;
        tail?: unknown;
      }
    | null
    | undefined;
const hex = (color: string | null) => (color ? color.slice(1).toUpperCase() : null);

const SHAPE_FILLS = (state: EditorState): readonly ToolbarColor[] => [
  { name: "No Fill", color: null },
  ...themeColors(state),
];
const SHAPE_OUTLINES = (state: EditorState): readonly ToolbarColor[] => [
  { name: "No Outline", color: null },
  ...themeColors(state),
];

/** What a drawing's `color` is among the swatches: the one with its link, which rounds otherwise. */
const swatchOf = (state: EditorState, color: string, link: ColorLinkJSON | null | undefined) =>
  (link &&
    themeColors(state).find((c) => c.theme && sameLink(drawingLink(c.theme), link))?.color) ??
  `#${color.toLowerCase()}`;
const sameLink = (a: ColorLinkJSON, b: ColorLinkJSON) =>
  a.color === b.color && JSON.stringify(a.mods ?? []) === JSON.stringify(b.mods ?? []);

/** Shape Outline ▸ Weight: Word's widths, in points. */
const WEIGHT_ACTIONS: readonly Action[] = (
  [
    { points: 0.25, label: "0.25 pt" },
    { points: 0.5, label: "0.5 pt" },
    { points: 0.75, label: "0.75 pt" },
    { points: 1, label: "1 pt" },
    { points: 1.5, label: "1.5 pt" },
    { points: 2.25, label: "2.25 pt" },
    { points: 3, label: "3 pt" },
    { points: 4.5, label: "4.5 pt" },
    { points: 6, label: "6 pt" },
  ] as const
).map(({ points, label }) => ({
  key: `weight-${points}`,
  label,
  checked: (state) => outlineOf(state)?.width === Math.round(points * 12_700),
  command: looks({ outline: { width: Math.round(points * 12_700) } }),
}));

/** Shape Outline ▸ Dashes: Word's, by name (`a:prstDash`). */
const DASH_ACTIONS: readonly Action[] = (
  [
    { dash: "solid", label: "Solid" },
    { dash: "sysDot", label: "Round Dot" },
    { dash: "sysDash", label: "Square Dot" },
    { dash: "dash", label: "Dash" },
    { dash: "dashDot", label: "Dash Dot" },
    { dash: "lgDash", label: "Long Dash" },
    { dash: "lgDashDot", label: "Long Dash Dot" },
    { dash: "lgDashDotDot", label: "Long Dash Dot Dot" },
  ] as const
).map(({ dash, label }) => ({
  key: `dash-${dash}`,
  label,
  checked: (state) => (outlineOf(state)?.dash ?? "solid") === dash,
  command: (state, dispatch) =>
    shapeSelected(state) && looks({ outline: { dash } })(state, dispatch),
}));

/** Shape Outline ▸ Arrows: a line's ends. */
const ARROW = { type: "triangle" } as const;
const ARROW_ACTIONS: readonly Action[] = (
  [
    { key: "arrowsNone", label: "No Arrows", head: null, tail: null },
    { key: "arrowEnd", label: "Arrow at End", head: null, tail: ARROW },
    { key: "arrowStart", label: "Arrow at Start", head: ARROW, tail: null },
    { key: "arrowsBoth", label: "Arrows at Both Ends", head: ARROW, tail: ARROW },
  ] as const
).map(({ key, label, head, tail }) => ({
  key,
  label,
  checked: (state) => {
    const outline = outlineOf(state);
    return !!outline?.head === !!head && !!outline?.tail === !!tail;
  },
  command: (state, dispatch) =>
    lineSelected(state) && looks({ outline: { head, tail } })(state, dispatch),
}));

/**
 * Shape Styles: Word's gallery's first rows for the theme's dark text and six accents: Colored
 * Outline (white, the color's line, dark text) and Colored Fill (the color, its dark shade's line,
 * white text).
 */
const STYLE_ACTIONS: readonly Action[] = (
  [
    { kind: "outline", slot: "text1", label: "Colored Outline - Black, Dark 1" },
    { kind: "outline", slot: "accent1", label: "Colored Outline - Accent 1" },
    { kind: "outline", slot: "accent2", label: "Colored Outline - Accent 2" },
    { kind: "outline", slot: "accent3", label: "Colored Outline - Accent 3" },
    { kind: "outline", slot: "accent4", label: "Colored Outline - Accent 4" },
    { kind: "outline", slot: "accent5", label: "Colored Outline - Accent 5" },
    { kind: "outline", slot: "accent6", label: "Colored Outline - Accent 6" },
    { kind: "fill", slot: "text1", label: "Colored Fill - Black, Dark 1" },
    { kind: "fill", slot: "accent1", label: "Colored Fill - Accent 1" },
    { kind: "fill", slot: "accent2", label: "Colored Fill - Accent 2" },
    { kind: "fill", slot: "accent3", label: "Colored Fill - Accent 3" },
    { kind: "fill", slot: "accent4", label: "Colored Fill - Accent 4" },
    { kind: "fill", slot: "accent5", label: "Colored Fill - Accent 5" },
    { kind: "fill", slot: "accent6", label: "Colored Fill - Accent 6" },
  ] as const
).map(
  ({ kind, slot, label }): Action => ({
    key: `style-${kind}-${slot === "text1" ? "dk1" : slot}`,
    label,
    command: (state, dispatch) => {
      const color = themeColor(state, slot);
      const theme = drawingLink({ color: slot });
      // Its dark shade, in linear light, as Word's styles have it.
      const dark = [{ type: "shade" as const, value: 50_000 }];
      const link = (name: ThemeColumn) => ({
        color: themeColor(state, name),
        theme: drawingLink({ color: name }),
      });
      const [white, text] = [link("background1"), link("text1")];
      return looks(
        kind === "outline"
          ? {
              fill: white.color,
              fillTheme: white.theme,
              outline: { color, theme, width: 12_700, dash: "solid" },
              textColor: text.color,
              textColorTheme: text.theme,
            }
          : {
              fill: color,
              fillTheme: theme,
              outline: {
                color: changedColor(color, dark),
                theme: { ...theme, mods: dark },
                width: 12_700,
                dash: "solid",
              },
              textColor: white.color,
              textColorTheme: white.theme,
            },
      )(state, dispatch);
    },
  }),
);

/** Shape Fill ▸ Gradient's directions, in Word's gallery order: linear at an angle, or From Center. */
const GRADIENT_DIRECTIONS = [
  { label: "Linear Diagonal - Top Left to Bottom Right", angle: 2_700_000 },
  { label: "Linear Down", angle: 5_400_000 },
  { label: "Linear Diagonal - Top Right to Bottom Left", angle: 8_100_000 },
  { label: "Linear Right", angle: 0 },
  { label: "From Center", angle: null },
  { label: "Linear Left", angle: 10_800_000 },
  { label: "Linear Diagonal - Bottom Left to Top Right", angle: 18_900_000 },
  { label: "Linear Up", angle: 16_200_000 },
  { label: "Linear Diagonal - Bottom Right to Top Left", angle: 13_500_000 },
] as const;
/** Shape Fill ▸ Gradient (42.12): none, or Word's light and dark variations of the shape's color. */
const GRADIENT_ACTIONS: readonly Action[] = [
  {
    key: "gradient-none",
    label: "No Gradient",
    command: (state, dispatch) =>
      shapeSelected(state) && looks({ gradient: null })(state, dispatch),
  },
  ...(
    [
      { variation: "light", heading: "Light Variations" },
      { variation: "dark", heading: "Dark Variations" },
    ] as const
  ).flatMap(({ variation, heading }) =>
    GRADIENT_DIRECTIONS.map(
      ({ label, angle }): Action => ({
        key: `gradient-${variation}-${angle ?? "center"}`,
        label,
        heading,
        command: (state, dispatch) => {
          // Of the shape's color: none to vary, no gradient.
          const attrs = selectedDrawing(state)?.node.attrs;
          const fill = attrs && themedDrawing(attrs, themeOf(state)).fill;
          return (
            shapeSelected(state) &&
            typeof fill === "string" &&
            looks({
              gradient: gradientVariation(
                fill,
                variation,
                angle,
                attrs?.fillTheme as ColorLinkJSON | null,
              ),
            })(state, dispatch)
          );
        },
      }),
    ),
  ),
];

/** A shape's shadow (its kept effects aside). */
const shadowOf = (state: EditorState) =>
  selectedDrawing(state)?.node.attrs.shadow as ShapeShadow | null | undefined;
/** Word's Outer shadows (`msoShadow21`–`29` as Word saves them): black at 40%, 4 pt blur. */
const OUTER = { color: "000000", alpha: 40_000, blur: 50_800 } as const;
/** An Outer shadow `distance` EMU toward `direction`, aligned at `align` (missing: the bottom). */
const offset = (direction: number, align?: string): ShapeShadow => ({
  ...OUTER,
  distance: 38_100,
  direction,
  ...(align ? { align } : {}),
});
/** The same shadow, whatever the order of its keys. */
const sameShadow = (a: ShapeShadow | null | undefined, b: ShapeShadow | null) =>
  JSON.stringify(Object.entries(a ?? {}).sort()) === JSON.stringify(Object.entries(b ?? {}).sort());
/** Shape Effects ▸ Shadow (42.12): none, or Word's Outer presets in its gallery's order. */
const SHADOW_ACTIONS: readonly Action[] = (
  [
    { key: "none", label: "No Shadow", heading: "Shadow", shadow: null },
    {
      key: "bottomRight",
      label: "Offset: Bottom Right",
      heading: "Outer",
      shadow: offset(2_700_000, "tl"),
    },
    { key: "bottom", label: "Offset: Bottom", heading: "Outer", shadow: offset(5_400_000, "t") },
    {
      key: "bottomLeft",
      label: "Offset: Bottom Left",
      heading: "Outer",
      shadow: offset(8_100_000, "tr"),
    },
    { key: "right", label: "Offset: Right", heading: "Outer", shadow: offset(0, "l") },
    {
      key: "center",
      label: "Offset: Center",
      heading: "Outer",
      shadow: { ...OUTER, blur: 63_500, align: "ctr", scaleX: 102_000, scaleY: 102_000 },
    },
    { key: "left", label: "Offset: Left", heading: "Outer", shadow: offset(10_800_000, "r") },
    {
      key: "topRight",
      label: "Offset: Top Right",
      heading: "Outer",
      shadow: offset(18_900_000, "bl"),
    },
    { key: "top", label: "Offset: Top", heading: "Outer", shadow: offset(16_200_000) },
    {
      key: "topLeft",
      label: "Offset: Top Left",
      heading: "Outer",
      shadow: offset(13_500_000, "br"),
    },
  ] as { key: string; label: string; heading: string; shadow: ShapeShadow | null }[]
).map(
  ({ key, label, heading, shadow }): Action => ({
    key: `shadow-${key}`,
    label,
    heading,
    checked: (state) => sameShadow(shadowOf(state), shadow),
    command: (state, dispatch) => shapeSelected(state) && looks({ shadow })(state, dispatch),
  }),
);

/** Whether a floating picture or text box is selected and can change. */
const floatingObjectSelected = (state: EditorState) =>
  objectLayoutEnabled(state) && !!selectedObject(state)?.node.attrs.float;

/** Layout ▸ Line Numbers: Word's menu for the caret's section and paragraph. */
const LINE_NUMBER_ACTIONS: readonly Action[] = [
  sectionEntry(
    "lineNumbers-none",
    "None",
    () => ({ lineNumbers: undefined }),
    (state) => !sectionAt(state)?.setup.lineNumbers,
  ),
  ...(
    [
      ["continuous", "Continuous"],
      ["newPage", "Restart each page"],
      ["newSection", "Restart each section"],
    ] as const
  ).map(([restart, label]) =>
    sectionEntry(
      `lineNumbers-${restart}`,
      label,
      (state) => {
        const { restart: _old, ...numbers } = sectionAt(state)?.setup.lineNumbers ?? {};
        // Continuous as Word writes it: no restart.
        return {
          lineNumbers: {
            countBy: 1,
            ...numbers,
            ...(restart === "continuous" ? {} : { restart }),
          },
        };
      },
      (state) => {
        const numbers = sectionAt(state)?.setup.lineNumbers;
        return !!numbers && (numbers.restart ?? "continuous") === restart;
      },
    ),
  ),
  {
    key: "suppressLineNumbers",
    label: "Suppress for current paragraph",
    command: (state, dispatch) =>
      setParagraphFlags({
        suppressLineNumbers: !paragraphFormatAt(state)?.suppressLineNumbers,
      })(state, dispatch),
    checked: (state) => paragraphFormatAt(state)?.suppressLineNumbers === true,
  },
  {
    key: "lineNumberOptions",
    label: "Line numbering options…",
    command: (state) => sectionAt(state) !== null,
    dialog: "lineNumbers",
  },
];

/** Home ▸ Borders: Word's menu for the selected paragraphs. */
const BORDER_ACTIONS: readonly Action[] = [
  ...(
    [
      ["bottom", "Bottom border"],
      ["top", "Top border"],
      ["left", "Left border"],
      ["right", "Right border"],
      ["none", "No border"],
      ["all", "All borders"],
      ["outside", "Outside borders"],
      ["inside", "Inside horizontal border"],
    ] as const
  ).map(
    ([preset, label]): Action => ({
      key: `border-${preset}`,
      label,
      command: setParagraphBorder(preset),
      ...(preset === "none"
        ? {}
        : { checked: (state: EditorState) => paragraphsHaveBorder(state, preset) }),
    }),
  ),
  { key: "borderLine", label: "Horizontal line", command: insertHorizontalRule },
  {
    key: "bordersShading",
    label: "Borders and Shading…",
    command: (state) => paragraphBordersAt(state) !== null,
    dialog: "bordersShading",
  },
];

/** Table Design ▸ Borders (36.5): Word's Borders menu for cells, drawn with the pen. */
const CELL_BORDER_ACTIONS: readonly Action[] = (
  [
    ["bottom", "Bottom Border"],
    ["top", "Top Border"],
    ["left", "Left Border"],
    ["right", "Right Border"],
    ["none", "No Border"],
    ["all", "All Borders"],
    ["outside", "Outside Borders"],
    ["inside", "Inside Borders"],
    ["insideH", "Inside Horizontal Border"],
    ["insideV", "Inside Vertical Border"],
    ["diagonalDown", "Diagonal Down Border"],
    ["diagonalUp", "Diagonal Up Border"],
  ] as const
).map(
  ([preset, label]): Action => ({
    key: `cellBorder-${preset}`,
    label,
    command: (state, dispatch) => setCellBorders(preset, tablePen())(state, dispatch),
    ...(preset === "none"
      ? {}
      : { checked: (state: EditorState) => cellsHaveBorder(state, preset) }),
  }),
);

/** Design ▸ Watermark: Word's gallery (its diagonal ones), Custom…, Remove. */
const WATERMARK_ACTIONS: readonly Action[] = [
  ...(
    [
      ["CONFIDENTIAL", "Confidential"],
      ["DO NOT COPY", "Do not copy"],
      ["DRAFT", "Draft"],
      ["SAMPLE", "Sample"],
      ["ASAP", "ASAP"],
      ["URGENT", "Urgent"],
    ] as const
  ).map(
    ([text, label]): Action => ({
      key: `watermark-${text.toLowerCase().replace(/ /g, "-")}`,
      label,
      command: (state, dispatch) => setWatermark(textWatermark(state, { text }))(state, dispatch),
      checked: (state) => {
        const now = watermarkOf(state);
        return now?.kind === "text" && now.text === text;
      },
    }),
  ),
  {
    key: "customWatermark",
    label: "Custom watermark…",
    command: (state) => wordContext(state) !== null,
    dialog: "watermark",
  },
  { key: "removeWatermark", label: "Remove watermark", command: setWatermark(null) },
];

const ORIENTATION_ACTIONS: readonly Action[] = (
  [
    ["portrait", "Portrait"],
    ["landscape", "Landscape"],
  ] as const
).map(([orientation, label]) =>
  sectionEntry(
    orientation,
    label,
    (state) => {
      const { width, height, landscape } = pageOf(state);
      // The page turns: its sides swap when it changes orientation.
      const turn = landscape !== (orientation === "landscape");
      return {
        pageSize: { width: turn ? height : width, height: turn ? width : height, orientation },
      };
    },
    (state) => pageOf(state).landscape === (orientation === "landscape"),
  ),
);

/** Word's paper sizes (portrait), in twips. */
const PAPER = [
  { key: "letter", label: "Letter", width: 12_240, height: 15_840 },
  { key: "legal", label: "Legal", width: 12_240, height: 20_160 },
  { key: "a3", label: "A3", width: 16_838, height: 23_811 },
  { key: "a4", label: "A4", width: 11_906, height: 16_838 },
  { key: "a5", label: "A5", width: 8_391, height: 11_906 },
  { key: "executive", label: "Executive", width: 10_440, height: 15_120 },
] as const;
const SIZE_ACTIONS: readonly Action[] = [
  ...PAPER.map(({ key, label, width, height }) =>
    sectionEntry(
      `size-${key}`,
      label,
      (state) => {
        const { landscape } = pageOf(state);
        return landscape
          ? { pageSize: { width: height, height: width, orientation: "landscape" } }
          : { pageSize: { width, height, orientation: "portrait" } };
      },
      (state) => {
        const page = pageOf(state);
        const short = Math.min(page.width, page.height);
        const long = Math.max(page.width, page.height);
        // Within a millimetre: files round A sizes differently.
        return Math.abs(short - width) <= 57 && Math.abs(long - height) <= 57;
      },
    ),
  ),
  {
    key: "morePaperSizes",
    label: "More paper sizes…",
    command: (state) => sectionAt(state) !== null,
    dialog: "pageSetup",
  },
];

/** Word's space between columns (half an inch) and its Left and Right columns' narrow share. */
const COLUMN_SPACE = 720;
const NARROW = 0.305;
const COLUMN_ACTIONS: readonly Action[] = [
  ...(
    [
      { key: "one", label: "One", count: 1 },
      { key: "two", label: "Two", count: 2 },
      { key: "three", label: "Three", count: 3 },
    ] as const
  ).map(({ key, label, count }) =>
    sectionEntry(
      `columns-${key}`,
      label,
      (state) => {
        const separator = pageOf(state).setup.columns?.separator;
        return {
          columns:
            count === 1
              ? { count: 1, ...(separator ? { separator } : {}) }
              : { count, space: COLUMN_SPACE, ...(separator ? { separator } : {}) },
        };
      },
      (state) => {
        const columns = pageOf(state).setup.columns;
        return (columns?.count ?? 1) === count && columns?.equalWidth !== false;
      },
    ),
  ),
  ...(
    [
      ["left", "Left"],
      ["right", "Right"],
    ] as const
  ).map(([side, label]) =>
    sectionEntry(
      `columns-${side}`,
      label,
      (state) => {
        const { setup } = pageOf(state);
        const usable = textWidthOf(setup) - COLUMN_SPACE;
        const narrow = Math.round(usable * NARROW);
        const wide = usable - narrow;
        const [first, second] = side === "left" ? [narrow, wide] : [wide, narrow];
        return {
          columns: {
            count: 2,
            space: COLUMN_SPACE,
            equalWidth: false,
            widths: [{ width: first, space: COLUMN_SPACE }, { width: second }],
            ...(setup.columns?.separator ? { separator: true } : {}),
          },
        };
      },
      (state) => {
        const columns = pageOf(state).setup.columns;
        const [a, b] = columns?.widths ?? [];
        return (
          columns?.equalWidth === false &&
          columns.widths?.length === 2 &&
          !!a &&
          !!b &&
          (side === "left" ? a.width < b.width : a.width > b.width)
        );
      },
    ),
  ),
  {
    key: "moreColumns",
    label: "More columns…",
    command: (state) => sectionAt(state) !== null,
    dialog: "pageSetup",
  },
];

/** The width between the side margins, in twips. */
const textWidthOf = (setup: SectionJSON) =>
  (setup.pageSize?.width ?? 12_240) -
  (setup.margins?.left ?? 1440) -
  (setup.margins?.right ?? 1440) -
  (setup.margins?.gutter ?? 0);

/**
 * `change` with a section's unequal columns scaled to the text width it leaves, as Word does
 * when the page or its margins change (their widths are absolute).
 */
function refitted(current: SectionJSON, change: SectionSetup): SectionSetup {
  const columns = change.columns ?? current.columns;
  if (change.columns || columns?.equalWidth !== false || !columns.widths?.length) return change;
  const next: SectionJSON = {
    ...current,
    pageSize: { ...current.pageSize, ...change.pageSize },
    margins: { ...current.margins, ...change.margins },
  };
  const before = textWidthOf(current);
  const after = textWidthOf(next);
  if (before <= 0 || after <= 0 || before === after) return change;
  const scale = after / before;
  const widths = columns.widths.map((c) => ({
    // Rounded down: the columns and spaces still fit.
    width: Math.max(1, Math.floor(c.width * scale)),
    ...(c.space === undefined ? {} : { space: Math.floor(c.space * scale) }),
  }));
  // The columns' own space, for those without one, scales too.
  const space = columns.space === undefined ? {} : { space: Math.floor(columns.space * scale) };
  return { ...change, columns: { ...columns, ...space, widths } };
}

const BREAK_ACTIONS: readonly Action[] = [
  { key: "pageBreak", label: "Page", command: insertPageBreak },
  { key: "columnBreak", label: "Column", command: insertColumnBreak },
  { key: "textWrapping", label: "Text wrapping", command: insertHardBreak },
  { key: "breakNext", label: "Next page", command: insertSectionBreak("nextPage") },
  { key: "breakContinuous", label: "Continuous", command: insertSectionBreak("continuous") },
  { key: "breakEven", label: "Even page", command: insertSectionBreak("evenPage") },
  { key: "breakOdd", label: "Odd page", command: insertSectionBreak("oddPage") },
  { key: "removeBreak", label: "Remove section break", command: removeSectionBreak },
];

/**
 * The header and footer menu: opening them on the caret's page, and, for the one open (else the
 * caret's section), what a section does about them.
 */
function storyActions(body: Editor): readonly Action[] {
  const open = () => body.storyView?.open ?? null;
  const setup = (state: EditorState) => {
    const index = open()?.section ?? sectionAt(state)?.index ?? 0;
    return documentSections(state)[index]?.setup ?? {};
  };
  const edit =
    (side: StorySide): Command =>
    (_state, dispatch) => {
      const view = body.storyView;
      if (!view) return false;
      if (dispatch) view.edit(side);
      return true;
    };
  const linked = (state: EditorState) => {
    const story = open();
    if (!story) return false;
    if (story.side !== "header" && story.side !== "footer") return false;
    const references = story.side === "header" ? setup(state).headers : setup(state).footers;
    return !references?.[story.variant];
  };
  const evenPages = (state: EditorState) =>
    wordContext(state)?.envelope.settings?.evenAndOddHeaders === true;
  return [
    { key: "editHeader", label: "Edit header", command: edit("header"), movesFocus: true },
    { key: "editFooter", label: "Edit footer", command: edit("footer"), movesFocus: true },
    {
      key: "closeStory",
      label: "Close header and footer",
      movesFocus: true,
      command: (_state, dispatch) => {
        if (!open()) return false;
        if (dispatch) body.storyView?.close();
        return true;
      },
    },
    {
      key: "firstPage",
      label: "Different first page",
      checked: (state) => setup(state).titlePage === true,
      command: (state, dispatch) =>
        setDifferentFirstPage(setup(state).titlePage !== true, open()?.section)(state, dispatch),
    },
    {
      key: "evenPages",
      label: "Different odd and even pages",
      checked: evenPages,
      command: (state, dispatch) => setDifferentEvenPages(!evenPages(state))(state, dispatch),
    },
    {
      key: "linkPrevious",
      label: "Link to previous",
      checked: linked,
      command: (state, dispatch) => {
        const story = open();
        return story && (story.side === "header" || story.side === "footer")
          ? setStoryLinked(
              story.side,
              story.variant,
              !linked(state),
              story.section,
            )(state, dispatch)
          : false;
      },
    },
  ];
}

/**
 * Insert ▸ Table's Draw Table (53.6), out of a table too: a drag on the body's page draws one. The
 * keyboard's way is Insert table.
 */
function drawTableActions(body: Editor): readonly Action[] {
  return [
    {
      key: "drawTable",
      label: "Draw Table",
      checked: () => tablePenMode(body) === "draw",
      command: (state, dispatch) => {
        if (state.doc !== body.state.doc || !canDrawTable(body)) return false;
        if (dispatch) toggleTablePen(body, "draw");
        return true;
      },
    },
  ];
}

/**
 * Table Layout ▸ Cell Size's Distribute Rows (36.4): the rows even out at their heights as the
 * body's pages draw them; a table they do not draw (in a header, a footer or a note, or nested)
 * at the heights its rows set.
 */
function distributeRowsActions(body: Editor): readonly Action[] {
  return [
    {
      key: "distributeRows",
      label: "Distribute rows",
      command: (state, dispatch) => {
        const $at =
          state.selection instanceof CellSelection
            ? state.selection.$anchor
            : state.selection.$from;
        let depth = $at.depth;
        while (depth > 0 && $at.node(depth).type.name !== "table") depth--;
        if (depth <= 0 && $at.node(0).type.name !== "table") return false;
        const table = $at.node(depth);
        const pos = $at.before(depth);
        const measured =
          state.doc === body.state.doc && depth === 1
            ? (body.storyView?.rowHeights?.(pos) ?? {})
            : {};
        const heights: Record<number, number> = { ...measured };
        if (!Object.keys(measured).length)
          table.forEach((row, _offset, index) => {
            const own = (row.attrs.height as { value: number } | null)?.value;
            if (own) heights[index] = own;
          });
        return distributeRows(heights)(state, dispatch);
      },
    },
  ];
}

/**
 * Table Layout ▸ AutoFit (36.4). Contents fits the columns to their text as the body's view
 * measures it (42.11); without one (a nested table, headless) the grid stays as it is.
 */
function autoFitActions(body: Editor): readonly Action[] {
  return [
    {
      key: "autoFitContents",
      label: "AutoFit Contents",
      command: (state, dispatch) => {
        const $at =
          state.selection instanceof CellSelection
            ? state.selection.$anchor
            : state.selection.$from;
        let depth = $at.depth;
        while (depth > 0 && $at.node(depth).type.name !== "table") depth--;
        const widths =
          dispatch && depth === 1 && state.doc === body.state.doc
            ? body.storyView?.fitColumns?.($at.before(depth))
            : null;
        return autoFitTable("contents", widths)(state, dispatch);
      },
    },
    { key: "autoFitWindow", label: "AutoFit Window", command: autoFitTable("window") },
    { key: "autoFitFixed", label: "Fixed Column Width", command: autoFitTable("fixed") },
  ];
}

/** Insert ▸ Text Box (33.3): a new box, the caret in it. */
function textBoxActions(body: Editor): readonly Action[] {
  return [
    {
      key: "textBox",
      label: "Insert text box",
      movesFocus: true,
      command: (state, dispatch) => {
        if (!insertTextBox()(state)) return false;
        if (dispatch) {
          insertTextBox()(state, dispatch);
          const box = selectedTextBox(body.state);
          if (box) body.storyView?.editTextBox?.(String(box.attrs.story));
        }
        return true;
      },
    },
  ];
}

/**
 * The notes menu: a new note (the caret goes into it), between a reference and its note, the
 * conversions Word has, and the options dialog.
 */
function noteActions(body: Editor): readonly Action[] {
  const insert =
    (kind: NoteKind): Command =>
    (state, dispatch) => {
      if (!insertNote(kind)(state)) return false;
      if (dispatch) {
        insertNote(kind)(state, dispatch);
        body.storyView?.editNote();
      }
      return true;
    };
  return [
    { key: "footnote", label: "Insert footnote", command: insert("footnote"), movesFocus: true },
    { key: "endnote", label: "Insert endnote", command: insert("endnote"), movesFocus: true },
    {
      key: "goToNote",
      label: "Go to note or reference",
      movesFocus: true,
      command: (state, dispatch) => {
        const view = body.storyView;
        if (!view) return false;
        if (view.open?.side === "note") {
          if (dispatch) view.toReference();
          return true;
        }
        if (!noteAtSelection(state)) return false;
        if (dispatch) view.editNote();
        return true;
      },
    },
    {
      key: "toEndnotes",
      label: "Convert footnotes to endnotes",
      command: (_state, dispatch) => convertNotes("endnote")(body.state, dispatch && body.dispatch),
    },
    {
      key: "toFootnotes",
      label: "Convert endnotes to footnotes",
      command: (_state, dispatch) =>
        convertNotes("footnote")(body.state, dispatch && body.dispatch),
    },
    {
      key: "noteOptions",
      label: "Note options…",
      dialog: "noteOptions",
      command: (state) => wordContext(state) !== null,
    },
  ];
}

/** The control the selection is in. */
const selectedControl = (state: EditorState) => {
  const range = controlAt(state.doc, state.selection.from);
  const control = range && controlProperties(state, range.id);
  return range && control ? { id: range.id, control } : null;
};

/** The content controls menu: each kind to insert, then what applies to the one at the caret. */
const CONTROL_ACTIONS: readonly Action[] = [
  { key: "richText", label: "Rich text", command: insertControl("richText") },
  { key: "plainText", label: "Plain text", command: insertControl("text") },
  { key: "dropDown", label: "Drop-down list", command: insertControl("dropDown") },
  { key: "comboBox", label: "Combo box", command: insertControl("comboBox") },
  { key: "datePicker", label: "Date picker", command: insertControl("date") },
  { key: "checkBox", label: "Check box", command: insertControl("checkbox") },
  { key: "pictureControl", label: "Picture (selected)", command: insertControl("picture") },
  { key: "repeating", label: "Repeating section", command: insertControl("repeating") },
  { key: "repeatingItem", label: "Add repeating item", command: addRepeatingItem() },
  {
    key: "controlProperties",
    label: "Control properties…",
    dialog: "controlProperties",
    command: (state) => selectedControl(state) !== null,
  },
];

/**
 * The navigation menu: what `FoliNavigation` shows, with Word's keys. Nothing applies without it.
 */
function navigationActions(body: Editor): readonly Action[] {
  const open =
    (request: NavigationRequest): Command =>
    (_state, dispatch) => {
      if (!body.navigation) return false;
      if (dispatch) body.navigation(request);
      return true;
    };
  const item = (key: NavigationRequest, label: string): Action => ({
    key,
    label,
    command: open(key),
    movesFocus: true,
  });
  return [
    item("find", "Find\u2026"),
    item("replace", "Replace\u2026"),
    item("goTo", "Go to\u2026"),
    item("bookmarks", "Bookmarks\u2026"),
    item("outline", "Outline"),
    item("objects", "Find objects"),
    item("similar", "Find text with similar formatting"),
  ];
}

/** Home ▸ Clipboard (49.3): as the keys do; refused by the browser, a dialog says which. */
function clipboardActions(body: Editor): readonly Action[] {
  const does =
    (work: () => unknown): Command =>
    (_state, dispatch) => {
      if (dispatch) void work();
      return true;
    };
  return [
    {
      key: "paste",
      label: "Paste",
      movesFocus: true,
      command: does(() => pasteClipboard(body)),
    },
    ...PASTE_MODES.map(
      (mode): Action => ({
        key: mode === "text" ? "pasteText" : `paste-${mode}`,
        label: PASTE_LABELS[mode],
        movesFocus: true,
        command: does(() => pasteClipboard(body, mode)),
      }),
    ),
    {
      key: "pasteSpecial",
      label: "Paste Special…",
      command: () => true,
      dialog: "pasteSpecial",
    },
    { key: "cut", label: "Cut", movesFocus: true, command: does(() => cutOrCopy(body, "cut")) },
    { key: "copy", label: "Copy", movesFocus: true, command: does(() => cutOrCopy(body, "copy")) },
  ];
}
const someText = (state: EditorState) => !state.selection.empty;

/** The rules of AutoFormat as you type, as its menu calls them. */
const AUTO_FORMAT_ACTIONS: readonly Action[] = (
  [
    ["lists", "Bulleted and numbered lists"],
    ["borders", "Border lines"],
    ["quotes", "Curly quotes"],
    ["symbols", "Symbols"],
    ["dashes", "Dashes"],
  ] as const
).map(([rule, label]) => {
  const on = (state: EditorState) => autoFormatRules(state).some((r) => r.rule === rule && r.on);
  return {
    key: rule,
    label,
    checked: on,
    command: (state, dispatch) => setAutoFormatRule(rule, !on(state))(state, dispatch),
  };
});
/** Whether the editor has `autoFormat()`. @internal */
export const hasAutoFormat = (state: EditorState) => autoFormatRules(state).length > 0;

/** The comment at the body's caret, if any. */
const threadAt = (state: EditorState) => {
  const id = commentAt(state);
  return id === null
    ? undefined
    : wordContext(state)?.envelope.comments.find((comment) => comment.id === id);
};
const ownCommentAt = (state: EditorState) => threadAt(state)?.author === trackState(state)?.author;

/** Review ▸ Comments (49.5): the comment at the body's caret, and between them. */
function commentActions(body: Editor): readonly Action[] {
  const go =
    (command: Command): Command =>
    (_state, dispatch) => {
      if (!dispatch) return command(body.state);
      // They are in the body: an open header or note closes.
      if (body.storyView?.open) body.storyView.close();
      return body.run(command);
    };
  return [
    {
      key: "deleteComment",
      label: "Delete comment",
      command: (state, dispatch) => {
        const comment = threadAt(body.state);
        return !!comment && deleteComment(comment.id)(state, dispatch);
      },
    },
    {
      key: "deleteAllComments",
      label: "Delete all comments in the document",
      command: deleteAllComments,
    },
    { key: "previousComment", label: "Previous comment", command: go(previousComment) },
    { key: "nextComment", label: "Next comment", command: go(nextComment) },
    {
      key: "resolveComment",
      label: "Resolve comment",
      command: (_state, dispatch) => {
        const comment = threadAt(body.state);
        if (!comment) return false;
        return dispatch
          ? body.run(resolveComment(comment.id, !comment.done))
          : body.can(resolveComment(comment.id, !comment.done));
      },
    },
  ];
}

/** A table of figures (a TOC of captions: `\c`, or `\a` without their labels), and one of headings. */
const figuresCode = (field: Field | null) =>
  field?.name === "TOC" && /\\[ca]\b/i.test(field.instruction);
// With the page numbers in it.
const isFigures = (field: Field) => figuresCode(field) || figuresCode(field.parent);
const isContents = (field: Field) =>
  !isFigures(field) && (field.name === "TOC" || field.parent?.name === "TOC");

/**
 * The fields menu: what can be inserted at the selection, updating (the view's pages when there is
 * one) and the codes shown or hidden.
 */
function fieldActions(body: Editor): readonly Action[] {
  const layout = () => body.storyView?.fieldLayout ?? null;
  const active = () => {
    const open = body.storyView?.open;
    return (open && body.story(open.id)) || body;
  };
  const update = (editor: Editor, options: UpdateFieldsOptions) =>
    body.storyView ? body.storyView.updateFields(options, editor) : updateFields(editor, options);
  return [
    {
      key: "pageNumber",
      label: "Page number",
      command: (state, dispatch) => insertPageNumber({ layout: layout() })(state, dispatch),
    },
    { key: "date", label: "Date", command: insertDate() },
    {
      key: "crossReference",
      label: "Cross-reference…",
      dialog: "crossReference",
      command: (state) => {
        const { bookmarks, headings } = crossReferenceTargets(state);
        return insertHardBreak(state) && bookmarks.length + headings.length > 0;
      },
    },
    {
      key: "tableOfContents",
      label: "Table of contents",
      command: (state, dispatch) => {
        const done = insertTableOfContents({ layout: layout() })(state, dispatch);
        // Its own lines moved the headings: their page numbers follow, in the same undo step.
        if (done && dispatch)
          update(body, { only: (field) => field.parent?.name === "TOC", continues: true });
        return done;
      },
    },
    {
      key: "updateTable",
      label: "Update table of contents",
      command: (_state, dispatch) => {
        if (!fieldsIn(body.state.doc).some(isContents)) return false;
        if (dispatch) update(body, { only: isContents });
        return true;
      },
    },
    {
      key: "updateFigures",
      label: "Update tables of figures",
      command: (_state, dispatch) => {
        if (!fieldsIn(body.state.doc).some(isFigures)) return false;
        if (dispatch) update(body, { only: isFigures });
        return true;
      },
    },
    {
      key: "updateSelected",
      label: "Update selected fields",
      command: (state, dispatch) => {
        if (!fieldsIn(state.doc).length) return false;
        const { from, to } = state.selection;
        if (dispatch) update(active(), { only: { from, to } });
        return true;
      },
    },
    {
      key: "updateAll",
      label: "Update all fields",
      command: (_state, dispatch) => {
        if (dispatch) update(body, {});
        return true;
      },
    },
    {
      key: "fieldCodes",
      label: "Show field codes",
      checked: fieldCodesShown,
      command: toggleFieldCodes,
    },
  ];
}

/** Whether the selection holds a textblock (a caret's own block first; else it walks the range). */
function hasTextblock(state: EditorState): boolean {
  if (state.selection.$from.parent.isTextblock) return true;
  let found = false;
  state.doc.nodesBetween(state.selection.from, state.selection.to, (node) => {
    if (node.isTextblock) found = true;
    return !found;
  });
  return found;
}

/** Four bars, like the alignment they stand for (x and width per bar). */
const alignIcon = (bars: readonly [number, number][]) => (
  <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true" focusable="false">
    {bars.map(([x, width], i) => (
      // biome-ignore lint/suspicious/noArrayIndexKey: a fixed drawing.
      <rect key={i} x={x} y={2.5 + i * 3.5} width={width} height="1.5" fill="currentColor" />
    ))}
  </svg>
);

/** The ribbon's collapse button: a chevron up; pinned again: a pin. */
const COLLAPSE_ICON = (
  <svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true" focusable="false">
    <path d="M2 8l4-4 4 4" fill="none" stroke="currentColor" strokeWidth="1.5" />
  </svg>
);
const PIN_ICON = (
  <svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true" focusable="false">
    <path d="M4 1h4M5 1v4L3 7h6L7 5V1M6 7v4" fill="none" stroke="currentColor" strokeWidth="1.2" />
  </svg>
);

/** The arrow of a button in two halves. */
const ARROW_ICON = (
  <svg viewBox="0 0 8 8" width="8" height="8" aria-hidden="true" focusable="false">
    <path d="M1 2.5l3 3 3-3" fill="none" stroke="currentColor" strokeWidth="1.3" />
  </svg>
);

/** One step of a narrow toolbar's shrinking: group `g` drawn small, or as one button (`fold`). */
interface ShrinkStep {
  readonly g: number;
  readonly fold: boolean;
  /** Of the groups without a turn of their own. */
  readonly last?: boolean;
}
const NOT_SHRUNK: { readonly tried: number; readonly skipped: ReadonlySet<number> } = {
  tried: 0,
  skipped: new Set(),
};

/** Each step is a render in a row, and React stops at 50 of them: what is too wide then goes under More. */
const MOST_SHRINKS = 40;

/** Word's dialog launcher: a small arrow out of a corner. */
const LAUNCHER_ICON = (
  <svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true" focusable="false">
    <path d="M1 1h4M1 1v4M3 3l6 6M5 9h4V5" fill="none" stroke="currentColor" strokeWidth="1.2" />
  </svg>
);

/** A paragraph takes every mark and a page break: no need for a dry run after each change. */
const always = () => true;

const align = (value: Alignment, label: string, bars: readonly [number, number][]): Item => ({
  key: `align-${value}`,
  label,
  icon: alignIcon(bars),
  pressed: (state) => alignAt(state) === value,
  enabled: hasTextblock,
  command: setAlign(value),
});

const mark = (key: string, label: string, icon: string): Item => ({
  key,
  label,
  icon,
  pressed: (_state, editor) => editor.isMarkActive(key),
  enabled: always,
  command: toggleMark(key),
});

const capitalized = (name: string) => name.charAt(0).toUpperCase() + name.slice(1);

/**
 * The fonts the font box offers (with the document's theme fonts, and the one shown now):
 * Office's and the web's common ones. A font the machine lacks shows in a substitute; the
 * document keeps its name.
 */
const FONTS = [
  "Aptos",
  "Aptos Display",
  "Arial",
  "Arial Black",
  "Arial Narrow",
  "Bahnschrift",
  "Book Antiqua",
  "Bookman Old Style",
  "Calibri",
  "Calibri Light",
  "Cambria",
  "Candara",
  "Century Gothic",
  "Comic Sans MS",
  "Consolas",
  "Constantia",
  "Corbel",
  "Courier New",
  "Franklin Gothic Medium",
  "Garamond",
  "Georgia",
  "Gill Sans MT",
  "Helvetica",
  "Impact",
  "Lucida Console",
  "Lucida Sans Unicode",
  "Palatino Linotype",
  "Segoe UI",
  "Tahoma",
  "Times New Roman",
  "Trebuchet MS",
  "Verdana",
];
/** The Font box's entries: the theme's fonts, `FONTS`, and the machine's once it lets us read them. */
const fontOptions = (state: EditorState) => {
  const theme = wordContext(state)?.envelope.theme?.fonts;
  const minor = theme?.minor.latin;
  const major = theme?.major.latin;
  const families = localFontFamilies();
  // Read after every transaction: built again only when its inputs change (hundreds of fonts).
  const last = fontCache;
  if (
    last &&
    last.minor === minor &&
    last.major === major &&
    last.families === families &&
    last.shown === shownFonts
  )
    return last.options;
  const names = [minor, major, ...FONTS, ...families];
  const options = [...new Set(names.filter((n): n is string => !!n))]
    .sort(collator.compare)
    .map((name) => {
      const shown = shownIn(name);
      return { value: name, label: shown && shown !== name ? `${name} (${shown})` : name };
    });
  fontCache = { minor, major, families, shown: shownFonts, options };
  return options;
};
const collator = new Intl.Collator();
let fontCache: {
  minor: string | undefined;
  major: string | undefined;
  families: readonly string[];
  shown: typeof shownFonts;
  options: { value: string; label: string }[];
} | null = null;

/**
 * What each font is shown in on this page (`shownFont`), until its fonts change; null until a
 * toolbar is there (a server renders the names alone, and the first render matches it).
 */
let shownFonts: Map<string, string | null> | null = null;
/** The font `name` is shown in: itself, another, or null for one the browser chooses. */
function shownIn(name: string): string | null {
  if (!shownFonts) return name;
  let shown = shownFonts.get(name);
  if (shown === undefined) {
    shown = shownFont(name);
    shownFonts.set(name, shown);
  }
  return shown;
}
function subscribeShownFonts(listener: () => void): () => void {
  shownFonts ??= new Map();
  const changed = () => {
    shownFonts = new Map();
    listener();
  };
  const fonts = globalThis.document?.fonts;
  fonts?.addEventListener?.("loadingdone", changed);
  return () => fonts?.removeEventListener?.("loadingdone", changed);
}
/** The fonts, sizes and colors the Font dialog and its like offer. @internal */
export function dialogLists(state: EditorState) {
  return {
    fonts: fontOptions(state).map((option) => option.value),
    sizes: SIZES,
    colors: plainColors(state),
  };
}
/** Keys that open a box's list (not the arrows that step its value on Windows). */
const OPEN_KEYS = new Set([" ", "Enter", "F4"]);
const NO_FONTS: readonly string[] = [];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3];
const REVIEW_VIEWS = [
  { value: "markup", label: "All markup" },
  { value: "simple", label: "Simple markup" },
  { value: "final", label: "No markup" },
];

/** Word's controls. */
const GROUPS: Item[][] = [
  [
    {
      key: "style",
      label: "Paragraph style",
      text: "Style",
      enabled: hasTextblock,
      select: {
        options: (state) =>
          paragraphStyles(state).map((s) => ({ value: s.id, label: capitalized(s.name) })),
        value: paragraphStyleAt,
        pick: (id) => setParagraphStyle(id),
      },
    },
    {
      key: "font",
      label: "Font",
      text: "Font",
      enabled: hasTextblock,
      select: {
        options: fontOptions,
        value: fontFamilyAt,
        pick: (name) => setFontFamily(name),
      },
    },
    {
      key: "size",
      label: "Font size",
      text: "Size",
      enabled: hasTextblock,
      select: {
        options: () => SIZES.map((size) => ({ value: String(size), label: String(size) })),
        value: (state) => {
          const size = fontSizeAt(state);
          return size === null ? null : String(size);
        },
        pick: (size) => setFontSize(Number(size)),
      },
    },
  ],
  [
    mark("bold", "Bold", "B"),
    mark("italic", "Italic", "I"),
    mark("underline", "Underline", "U"),
    mark("strike", "Strikethrough", "S"),
    {
      key: "link",
      label: "Link",
      text: "Link",
      pressed: (state) => linkAt(state) !== null,
      enabled: (state) => openLinkEditor(state),
      // Asks for the link dialog, as Mod-K does: the toolbar listens for that request.
      command: openLinkEditor,
    },
    {
      key: "textColor",
      label: "Text color",
      icon: "A",
      enabled: hasTextblock,
      colors: {
        options: TEXT_COLORS,
        columns: 10,
        custom: true,
        value: (state) => colorAt(state, "textColor"),
        pick: setTextColor,
      },
    },
    {
      key: "highlight",
      label: "Highlight",
      icon: "H",
      enabled: hasTextblock,
      colors: {
        options: HIGHLIGHTS,
        columns: 5,
        value: (state) => colorAt(state, "highlight"),
        pick: setHighlight,
      },
    },
  ],
  [
    align("start", "Align left", [
      [1, 14],
      [1, 9],
      [1, 14],
      [1, 9],
    ]),
    align("center", "Center", [
      [1, 14],
      [3.5, 9],
      [1, 14],
      [3.5, 9],
    ]),
    align("end", "Align right", [
      [1, 14],
      [6, 9],
      [1, 14],
      [6, 9],
    ]),
    align("justify", "Justify", [
      [1, 14],
      [1, 14],
      [1, 14],
      [1, 14],
    ]),
    {
      key: "lineSpacing",
      label: "Line spacing",
      text: "Line spacing",
      enabled: hasTextblock,
      select: {
        options: () =>
          LINE_SPACINGS.map((n) => ({ value: String(n), label: n.toFixed(n % 1 ? 2 : 1) })),
        value: (state) => {
          const spacing = lineSpacingAt(state);
          return spacing === null ? null : String(spacing);
        },
        pick: (n) => setLineSpacing(Number(n)),
      },
    },
  ],
  [
    {
      key: "bulletList",
      label: "Bulleted list",
      icon: "•",
      pressed: (state) => listKindAt(state) === "bulletList",
      enabled: hasTextblock,
      command: toggleList("bulletList"),
    },
    {
      key: "orderedList",
      label: "Numbered list",
      // A symbol, not "1.": visible text that is not part of the name fails WCAG 2.5.3.
      icon: "№",
      pressed: (state) => listKindAt(state) === "orderedList",
      enabled: hasTextblock,
      command: toggleList("orderedList"),
    },
    {
      key: "outdent",
      label: "Decrease indent",
      icon: "⇤",
      enabled: canOutdent,
      command: changeIndent(-1),
    },
    {
      key: "indent",
      label: "Increase indent",
      icon: "⇥",
      enabled: hasTextblock,
      command: changeIndent(1),
    },
  ],
  [
    {
      key: "newComment",
      label: "New comment on the selection",
      text: "New comment",
      enabled: (state) => wordContext(state) !== null && hasTextblock(state),
      command: addComment(""),
    },
    {
      key: "trackChanges",
      label: "Track changes",
      text: "Track changes",
      pressed: (state) => trackState(state)?.on === true,
      enabled: (state) => trackState(state) !== null,
      command: (state, dispatch) => setTrackChanges(!trackState(state)?.on)(state, dispatch),
    },
    {
      key: "reviewView",
      label: "Show changes as",
      text: "Show",
      enabled: (state) => trackState(state) !== null,
      select: {
        options: () => REVIEW_VIEWS,
        value: (state) => trackState(state)?.view ?? "markup",
        pick: (view) => setReviewView(view as ReviewView),
      },
    },
    // Enabled while tracking can be used: whether there is a change to go to or resolve would
    // walk the whole document after every transaction.
    {
      key: "previousChange",
      label: "Previous change",
      text: "Previous change",
      enabled: (state) => trackState(state) !== null,
      command: previousChangeWrapping,
    },
    {
      key: "nextChange",
      label: "Next change",
      text: "Next change",
      enabled: (state) => trackState(state) !== null,
      command: nextChangeWrapping,
    },
    {
      key: "acceptChange",
      label: "Accept the change here, or the changes selected",
      text: "Accept",
      enabled: (state) => trackState(state) !== null,
      // Word's Accept: and on to the next change.
      command: acceptChangeAndNext,
    },
    {
      key: "rejectChange",
      label: "Reject the change here, or the changes selected",
      text: "Reject",
      enabled: (state) => trackState(state) !== null,
      command: rejectChangeAndNext,
    },
    {
      key: "acceptAll",
      label: "Accept all changes",
      text: "Accept all",
      enabled: (state) => trackState(state) !== null,
      command: acceptAllChanges(),
    },
    {
      key: "rejectAll",
      label: "Reject all changes",
      text: "Reject all",
      enabled: (state) => trackState(state) !== null,
      command: rejectAllChanges(),
    },
  ],
  [
    {
      key: "undo",
      label: "Undo",
      text: "Undo",
      enabled: (state) => undoDepth(state) > 0,
      command: undo,
    },
    {
      key: "redo",
      label: "Redo",
      text: "Redo",
      enabled: (state) => redoDepth(state) > 0,
      command: redo,
    },
  ],
  [
    {
      key: "table",
      label: "Table",
      text: "Table",
      enabled: (state) => wordContext(state) !== null && "table" in state.schema.nodes,
      columns: GRID_COLUMNS,
      actions: (body) => [...TABLE_GRID, ...TABLE_ACTIONS, ...drawTableActions(body)],
    },
    {
      key: "tableStyle",
      label: "Table style",
      text: "Table style",
      enabled: inTable,
      select: {
        options: (state) => tableStyles(state).map((name) => ({ value: name, label: name })),
        value: (state) => (inTable(state) ? (tableStyleAt(state) ?? "") : null),
        pick: (name) => setTableStyle(name),
      },
    },
    {
      key: "cellShading",
      label: "Cell shading",
      text: "Shading",
      enabled: inTable,
      colors: {
        options: SHADINGS,
        columns: 10,
        custom: true,
        value: (state) => {
          const shading = cellAt(state)?.attrs.shading as { fill?: string } | null | undefined;
          const fill = shading && themedShading(shading, themeOf(state)).fill;
          return fill && fill.toLowerCase() !== "auto" ? `#${fill.toLowerCase()}` : null;
        },
        pick: (color, theme) => setCellShading(hex(color), theme),
      },
    },
  ],
  [
    {
      key: "picture",
      label: "Insert a picture, or edit the selected one",
      text: "Picture…",
      enabled: (state) =>
        wordContext(state) !== null && (selectedPicture(state) !== null || hasTextblock(state)),
      // With a picture selected the dialog edits it.
      dialog: "picture",
    },
    {
      key: "pageBreak",
      label: "Page break",
      text: "Page break",
      // Not in a cell, which holds no page break (cheap: the selection's ancestors).
      enabled: (state) => !inTable(state),
      command: insertPageBreak,
    },
    {
      key: "horizontalRule",
      label: "Horizontal line",
      text: "Horizontal line",
      enabled: (state) => wordContext(state) !== null && hasTextblock(state),
      command: insertHorizontalRule,
    },
    {
      key: "section",
      label: "Section",
      text: "Section",
      enabled: (state) => wordContext(state) !== null,
      actions: SECTION_ACTIONS,
    },
    {
      key: "headerFooter",
      label: "Header and footer",
      text: "Header",
      enabled: (state) => wordContext(state) !== null,
      actions: storyActions,
    },
    {
      key: "fields",
      label: "Fields",
      text: "Fields",
      enabled: (state) => wordContext(state) !== null,
      // The tables' own updates are buttons of the ribbon (49.4), not entries here.
      actions: (body) =>
        fieldActions(body).filter(({ key }) => key !== "updateTable" && key !== "updateFigures"),
    },
    {
      key: "navigate",
      label: "Find and go to",
      text: "Navigate",
      enabled: (state) => wordContext(state) !== null,
      actions: navigationActions,
    },
    {
      key: "notes",
      label: "Footnotes and endnotes",
      text: "Notes",
      enabled: (state) => wordContext(state) !== null,
      actions: noteActions,
    },
    {
      key: "controls",
      label: "Content controls",
      text: "Controls",
      enabled: (state) => wordContext(state) !== null,
      actions: CONTROL_ACTIONS,
    },
  ],
];

/** A static menu's entry as a button of its own. */
const fromEntry = (
  actions: readonly Action[],
  key: string,
  item: Omit<Item, "key" | "label" | "command">,
): Item => {
  const action = actions.find((a) => a.key === key) as Action;
  return {
    key,
    label: action.label,
    ...(action.dialog ? { dialog: action.dialog } : { command: action.command }),
    ...(action.checked ? { pressed: action.checked } : {}),
    ...item,
  };
};

/** A menu's entry made from the body's editor, as a button of its own (see `Item.entry`). */
const bodyEntry = (
  actions: (body: Editor) => readonly Action[],
  entry: string,
  item: Omit<Item, "entry">,
): Item => ({
  ...item,
  entry: (body) => actions(body).find((a) => a.key === entry) as Action,
});

/** A quarter turn, in Word's unit (60,000ths of a degree). */
const QUARTER_TURN = 5_400_000;
const rotate =
  (by: number): Command =>
  (state, dispatch) => {
    const object = selectedObject(state);
    if (!object) return false;
    const { width, height, rotation } = object.node.attrs;
    const turned = Number(rotation ?? 0) + by;
    return object.node.type.name === "picture"
      ? setPictureRotation(object.pos, turned)(state, dispatch)
      : setObjectSize(object.pos, Number(width), Number(height), turned)(state, dispatch);
  };
const pictureSelected = (state: EditorState) => selectedPicture(state) !== null;
/** What Foli turns: a picture or a shape (not a text box, nor a chart). */
const canRotate = (state: EditorState) => {
  const name = selectedObject(state)?.node.type.name;
  return objectLayoutEnabled(state) && (name === "picture" || name === "shape");
};
/** Bring Forward and Send Backward: one step in the order, what their buttons' press does. */
const reorder =
  (order: "forward" | "backward"): Command =>
  (state, dispatch) => {
    const object = selectedObject(state);
    return !!object && setObjectOrder(object.pos, order)(state, dispatch);
  };

/** Table Layout ▸ Alignment: Word's nine places, down each column of the group. */
const CELL_PLACES = (
  [
    { key: "cellTopLeft", label: "Align top left", vertical: "top", across: "start" },
    { key: "cellCenterLeft", label: "Align center left", vertical: "center", across: "start" },
    { key: "cellBottomLeft", label: "Align bottom left", vertical: "bottom", across: "start" },
    { key: "cellTopCenter", label: "Align top center", vertical: "top", across: "center" },
    { key: "cellCenter", label: "Align center", vertical: "center", across: "center" },
    { key: "cellBottomCenter", label: "Align bottom center", vertical: "bottom", across: "center" },
    { key: "cellTopRight", label: "Align top right", vertical: "top", across: "end" },
    { key: "cellCenterRight", label: "Align center right", vertical: "center", across: "end" },
    { key: "cellBottomRight", label: "Align bottom right", vertical: "bottom", across: "end" },
  ] as const
).map(
  ({ key, label, vertical, across }): Item => ({
    key,
    label,
    enabled: inTable,
    pressed: (state) =>
      (cellAt(state)?.attrs.verticalAlign ?? "top") === vertical && alignAt(state) === across,
    // The cells' and their paragraphs', in one undo step.
    command: chainCommands([setTableProperties({ verticalAlign: vertical }), setAlign(across)]),
  }),
);
/** An equation with nothing in it: whether one may go at the selection. */
const EMPTY_EQUATION = "<m:oMath/>";
/** Where Insert ▸ Equation applies: a place for a new one, or a selected one to edit. */
const equationApplies = (state: EditorState) =>
  insertEquation(EMPTY_EQUATION)(state) || selectedEquation(state) !== null;

const isWord = (state: EditorState) => wordContext(state) !== null;

/** A View ▸ Views button (37.6): pressed while the editor shows `layout`. */
const layoutItem = ({
  key,
  label,
  layout,
}: {
  key: string;
  label: string;
  layout: ViewLayout;
}): ToolbarButton => ({
  key,
  label,
  pressed: (state) => viewLayout(state) === layout,
  enabled: isWord,
  command: (state, dispatch) =>
    viewLayout(state) === layout || setViewLayout(layout)(state, dispatch),
});
// The table entries' cheap checks: a dry run of an insertion would build it after every change.
const rowsOf = { enabled: inTable };
const columnsOf = { enabled: canFormatTable };

/** Word's underline styles, with Word's names. */
const UNDERLINES: readonly (readonly [(typeof UNDERLINE_STYLES)[number], string])[] = [
  ["single", "Single"],
  ["words", "Words only"],
  ["double", "Double"],
  ["thick", "Thick"],
  ["dotted", "Dotted"],
  ["dash", "Dashed"],
  ["dotDash", "Dot-dash"],
  ["dotDotDash", "Dot-dot-dash"],
  ["wave", "Wave"],
];

/**
 * Built-in items that are not in the default toolbar: menus' entries as buttons of their own,
 * for the ribbon (`wordRibbonTabs`) and an app's tabs.
 */
const RIBBON_ITEMS: readonly Item[] = [
  // Home ▸ Clipboard and Editing (49.3).
  bodyEntry(clipboardActions, "paste", { key: "paste", label: "Paste", text: "Paste" }),
  bodyEntry(clipboardActions, "cut", { key: "cut", label: "Cut", enabled: someText }),
  bodyEntry(clipboardActions, "copy", { key: "copy", label: "Copy", enabled: someText }),
  bodyEntry(navigationActions, "find", { key: "find", label: "Find", text: "Find" }),
  bodyEntry(navigationActions, "replace", { key: "replace", label: "Replace", text: "Replace" }),
  {
    // Not "select": its class would be a select box's.
    key: "selectMenu",
    label: "Select",
    text: "Select",
    actions: (body) => [
      { key: "selectAll", label: "Select all", command: selectAll },
      ...navigationActions(body).filter(({ key }) => key === "objects" || key === "similar"),
    ],
  },
  // Insert and References (49.4).
  bodyEntry(navigationActions, "bookmarks", {
    key: "bookmark",
    label: "Bookmark",
    text: "Bookmark",
  }),
  {
    key: "header",
    label: "Header",
    text: "Header",
    enabled: isWord,
    actions: (body) => storyActions(body).filter((action) => action.key !== "editFooter"),
  },
  {
    key: "footer",
    label: "Footer",
    text: "Footer",
    enabled: isWord,
    actions: (body) => storyActions(body).filter((action) => action.key !== "editHeader"),
  },
  bodyEntry(fieldActions, "updateTable", {
    key: "updateTable",
    label: "Update table of contents",
    text: "Update Table",
    enabled: isWord,
  }),
  bodyEntry(fieldActions, "updateFigures", {
    key: "updateFigures",
    label: "Update tables of figures",
    text: "Update Table",
    enabled: isWord,
  }),
  // Review (49.5).
  {
    key: "wordCount",
    label: "Word count",
    text: "Word Count",
    enabled: isWord,
    dialog: (props: ToolbarDialogProps) => <WordCountDialog {...props} />,
  },
  {
    ...bodyEntry(commentActions, "deleteComment", {
      key: "deleteComment",
      label: "Delete comment",
      text: "Delete",
    }),
    // Not its dry run, which reads the whole document, after every key.
    enabled: (state) => commentAt(state) !== null,
  },
  bodyEntry(commentActions, "previousComment", {
    key: "previousComment",
    label: "Previous comment",
    text: "Previous",
  }),
  bodyEntry(commentActions, "nextComment", {
    key: "nextComment",
    label: "Next comment",
    text: "Next",
  }),
  {
    ...bodyEntry(commentActions, "resolveComment", {
      key: "resolveComment",
      label: "Resolve comment",
      text: "Resolve",
    }),
    pressed: (state) => threadAt(state)?.done === true,
  },
  {
    key: "showComments",
    label: "Show comments",
    text: "Show Comments",
    enabled: isWord,
    pressed: commentsPaneShown,
    command: toggleCommentsPane,
  },
  {
    // Word's Review ▸ Accessibility ▸ Check Accessibility (56.6).
    key: "accessibility",
    label: "Check Accessibility",
    text: "Check Accessibility",
    enabled: isWord,
    pressed: accessibilityPaneShown,
    command: toggleAccessibilityPane,
  },
  {
    // Word's Review ▸ Tracking ▸ Reviewing Pane (56.2).
    key: "reviewingPane",
    label: "Reviewing Pane",
    text: "Reviewing Pane",
    enabled: isWord,
    pressed: reviewingPaneShown,
    command: toggleReviewingPane,
  },
  {
    // Word's Review ▸ Tracking ▸ Show Markup (56.1).
    key: "showMarkup",
    label: "Show Markup",
    text: "Show Markup",
    enabled: (state) => trackState(state) !== null,
    actions: markupActions,
  },
  {
    // Word's Review ▸ Protect (56.4).
    key: "restrictEditing",
    label: "Restrict Editing",
    text: "Restrict Editing",
    enabled: isWord,
    pressed: restrictPaneShown,
    command: toggleRestrictPane,
  },
  {
    key: "compare",
    label: "Compare",
    text: "Compare",
    enabled: isWord,
    dialog: (props: ToolbarDialogProps) => <CompareDialog {...props} />,
  },
  {
    // Word's Review ▸ Compare ▸ Combine (56.3).
    key: "combine",
    label: "Combine",
    text: "Combine",
    enabled: isWord,
    dialog: (props: ToolbarDialogProps) => <CompareDialog {...props} combine />,
  },
  // Table Layout, Picture Format and the Arrange groups (49.6).
  ...CELL_PLACES,
  {
    key: "tableDelete",
    label: "Delete",
    text: "Delete",
    enabled: inTable,
    actions: [
      { key: "deleteCells", label: "Delete cells…", command: inTable, dialog: "deleteCells" },
      ...["deleteColumns", "deleteRows", "deleteTable"].map(
        (key) => TABLE_ACTIONS.find((action) => action.key === key) as Action,
      ),
    ],
  },
  {
    key: "altText",
    label: "Alt text",
    text: "Alt Text",
    enabled: pictureSelected,
    dialog: (props: ToolbarDialogProps) => <AltTextDialog {...props} />,
  },
  {
    key: "rotate",
    label: "Rotate",
    text: "Rotate",
    enabled: canRotate,
    actions: [
      { key: "turnRight", label: "Rotate right 90°", command: rotate(QUARTER_TURN) },
      { key: "turnLeft", label: "Rotate left 90°", command: rotate(-QUARTER_TURN) },
    ],
  },
  fromEntry(TABLE_ACTIONS, "rowAbove", { text: "Insert above", ...rowsOf }),
  fromEntry(TABLE_ACTIONS, "rowBelow", { text: "Insert below", ...rowsOf }),
  fromEntry(TABLE_ACTIONS, "columnLeft", { text: "Insert left", ...columnsOf }),
  fromEntry(TABLE_ACTIONS, "columnRight", { text: "Insert right", ...columnsOf }),
  fromEntry(TABLE_ACTIONS, "deleteRows", rowsOf),
  fromEntry(TABLE_ACTIONS, "deleteColumns", columnsOf),
  fromEntry(TABLE_ACTIONS, "deleteTable", rowsOf),
  fromEntry(TABLE_ACTIONS, "mergeCells", {
    enabled: (state) => canFormatTable(state) && state.selection instanceof CellSelection,
  }),
  // A dry run returns before building anything: it only finds whether a cell is merged.
  fromEntry(TABLE_ACTIONS, "splitCell", {
    enabled: (state) => canFormatTable(state) && splitCell(state),
  }),
  fromEntry(TABLE_ACTIONS, "splitCells", { text: "Split Cells" }),
  fromEntry(TABLE_ACTIONS, "textToTable", { text: "Text to Table" }),
  // Table Layout (Phase 53).
  {
    key: "selectTable",
    label: "Select in table",
    text: "Select",
    enabled: inTable,
    actions: [
      { key: "selectCell", label: "Select Cell", command: selectTablePart("cell") },
      { key: "selectColumn", label: "Select Column", command: selectTablePart("column") },
      { key: "selectRow", label: "Select Row", command: selectTablePart("row") },
      { key: "selectWholeTable", label: "Select Table", command: selectTablePart("table") },
      // The keyboard's way to what the table's handle does on the page (53.7).
      { key: "moveTableUp", label: "Move table up", command: moveTable(-1) },
      { key: "moveTableDown", label: "Move table down", command: moveTable(1) },
    ],
  },
  {
    key: "gridlines",
    label: "View Gridlines",
    enabled: isWord,
    pressed: gridlinesShown,
    command: toggleGridlines,
  },
  {
    key: "drawTable",
    label: "Draw Table",
    // For its group folded into one button.
    icon: toolbarIcons.drawTable,
    enabled: canFormatTable,
    render: DrawTableButton,
  },
  { key: "eraser", label: "Eraser", enabled: canFormatTable, render: EraserButton },
  {
    key: "splitTable",
    label: "Split table",
    text: "Split Table",
    enabled: canFormatTable,
    command: splitTable,
  },
  {
    key: "tableRowHeight",
    label: "Table row height",
    enabled: inTable,
    render: (props) => <TableCellSizeBox {...props} side="height" label="Height" />,
  },
  {
    key: "tableColumnWidth",
    label: "Table column width",
    enabled: canFormatTable,
    render: (props) => <TableCellSizeBox {...props} side="width" label="Width" />,
  },
  { key: "insertCells", label: "Insert cells…", text: "Insert Cells", dialog: "insertCells" },
  { key: "deleteCells", label: "Delete cells…", text: "Delete Cells", dialog: "deleteCells" },
  { key: "sort", label: "Sort", text: "Sort", dialog: "sort" },
  {
    key: "tableToText",
    label: "Convert table to text…",
    text: "Convert to Text",
    dialog: "tableToText",
  },
  { key: "formula", label: "Formula", text: "Formula", dialog: "formula" },
  fromEntry(TABLE_ACTIONS, "columnWidth", {}),
  fromEntry(TABLE_ACTIONS, "tableProperties", { text: "Properties" }),
  fromEntry(TABLE_ACTIONS, "headerRow", { text: "Repeat Header Rows", ...rowsOf }),
  fromEntry(SECTION_ACTIONS, "pageSetup", {}),
  // Word's Paragraph group's launcher (Home and Layout).
  { key: "paragraphSettings", label: "Paragraph settings", dialog: "paragraph", enabled: isWord },
  // Word's Font group's launcher (Home).
  { key: "fontSettings", label: "Font settings", dialog: "font", enabled: isWord },
  fromEntry(CONTROL_ACTIONS, "controlProperties", { text: "Properties…" }),
  bodyEntry(distributeRowsActions, "distributeRows", {
    key: "distributeRows",
    label: "Distribute rows",
    text: "Distribute Rows",
    enabled: inTable,
    command: (state) => inTable(state),
  }),
  {
    key: "distributeColumns",
    label: "Distribute columns",
    text: "Distribute Columns",
    enabled: canFormatTable,
    command: distributeColumns,
  },
  {
    key: "autoFit",
    label: "AutoFit",
    text: "AutoFit",
    enabled: canFormatTable,
    actions: autoFitActions,
  },
  bodyEntry(textBoxActions, "textBox", {
    key: "textBox",
    label: "Insert text box",
    text: "Text Box",
    command: insertTextBox(),
  }),
  bodyEntry(noteActions, "footnote", {
    key: "footnote",
    label: "Insert footnote",
    text: "Footnote",
    command: insertNote("footnote"),
  }),
  bodyEntry(noteActions, "endnote", {
    key: "endnote",
    label: "Insert endnote",
    text: "Endnote",
    command: insertNote("endnote"),
  }),
  bodyEntry(noteActions, "goToNote", {
    key: "goToNote",
    label: "Go to note or reference",
    text: "Show notes",
    command: (state) => noteAtSelection(state) !== null,
  }),
  { key: "noteOptions", label: "Note options…", dialog: "noteOptions" },
  bodyEntry(fieldActions, "tableOfContents", {
    key: "tableOfContents",
    label: "Table of contents",
    enabled: (state) => isWord(state) && insertHardBreak(state),
    command: insertTableOfContents({ layout: null }),
  }),
  bodyEntry(fieldActions, "updateAll", {
    key: "updateFields",
    label: "Update all fields",
    text: "Update fields",
    enabled: isWord,
    command: () => true,
  }),
  bodyEntry(fieldActions, "pageNumber", {
    key: "pageNumber",
    label: "Page number",
    enabled: (state) => isWord(state) && insertHardBreak(state),
    command: insertPageNumber({ layout: null }),
  }),
  {
    key: "date",
    label: "Date",
    enabled: (state) => isWord(state) && insertHardBreak(state),
    command: insertDate(),
  },
  { key: "crossReference", label: "Cross-reference…", dialog: "crossReference" },
  {
    key: "fieldCodes",
    label: "Show field codes",
    text: "Field codes",
    enabled: isWord,
    pressed: fieldCodesShown,
    command: toggleFieldCodes,
  },
  bodyEntry(navigationActions, "outline", {
    key: "navigationPane",
    label: "Navigation pane",
    command: () => false,
  }),
  // Shape Format (34.5): a selected shape's or text box's fill, line and style.
  {
    key: "shapeStyles",
    label: "Shape styles",
    text: "Shape Styles",
    // Not a line's (Word fills none).
    enabled: (state) => shapeSelected(state) && !lineSelected(state),
    actions: STYLE_ACTIONS,
  },
  {
    key: "shapeFill",
    label: "Shape fill",
    text: "Shape Fill",
    enabled: (state) => drawingSelected(state) && !lineSelected(state),
    colors: {
      options: SHAPE_FILLS,
      columns: 10,
      custom: true,
      value: (state) => {
        const attrs = selectedDrawing(state)?.node.attrs;
        const fill = attrs && themedDrawing(attrs, themeOf(state)).fill;
        return typeof fill === "string"
          ? swatchOf(state, fill, attrs?.fillTheme as ColorLinkJSON | null)
          : null;
      },
      pick: (color, theme) =>
        looks({ fill: hex(color), ...(theme ? { fillTheme: drawingLink(theme) } : {}) }),
    },
  },
  {
    key: "shapeGradient",
    label: "Gradient",
    text: "Gradient",
    // A shape's (a text box's fill is a color).
    enabled: (state) => shapeSelected(state) && !lineSelected(state),
    actions: GRADIENT_ACTIONS,
  },
  {
    key: "shapeOutline",
    label: "Shape outline",
    text: "Shape Outline",
    enabled: drawingSelected,
    colors: {
      options: SHAPE_OUTLINES,
      columns: 10,
      custom: true,
      value: (state) => {
        const line = outlineOf(state);
        const color = line && themedDrawing(line, themeOf(state)).color;
        return color ? swatchOf(state, color, line.theme) : null;
      },
      pick: (color, theme) =>
        looks({
          outline: color
            ? { color: hex(color) as string, ...(theme ? { theme: drawingLink(theme) } : {}) }
            : null,
        }),
    },
  },
  {
    key: "outlineWeight",
    label: "Outline weight",
    text: "Weight",
    enabled: (state) => drawingSelected(state) && !!outlineOf(state),
    actions: WEIGHT_ACTIONS,
  },
  {
    key: "outlineDashes",
    label: "Outline dashes",
    text: "Dashes",
    enabled: (state) => shapeSelected(state) && !!outlineOf(state),
    actions: DASH_ACTIONS,
  },
  {
    key: "outlineArrows",
    label: "Arrows",
    text: "Arrows",
    enabled: (state) => lineSelected(state) && !!outlineOf(state),
    actions: ARROW_ACTIONS,
  },
  {
    key: "shapeEffects",
    label: "Shape effects",
    text: "Shape Effects",
    enabled: shapeSelected,
    actions: SHADOW_ACTIONS,
  },
  {
    key: "wrapText",
    label: "Wrap Text",
    text: "Wrap Text",
    enabled: objectLayoutEnabled,
    actions: wrapActions,
  },
  {
    key: "layoutOptions",
    label: "Layout Options",
    enabled: objectLayoutEnabled,
    actions: wrapActions,
  },
  {
    key: "position",
    label: "Position",
    text: "Position",
    enabled: objectLayoutEnabled,
    actions: positionActions,
  },
  {
    key: "objectHeight",
    label: "Shape height",
    enabled: objectLayoutEnabled,
    render: (props) => <ObjectSizeBox {...props} side="height" label="Height" />,
  },
  {
    key: "objectWidth",
    label: "Shape width",
    enabled: objectLayoutEnabled,
    render: (props) => <ObjectSizeBox {...props} side="width" label="Width" />,
  },
  {
    key: "bringForward",
    label: "Bring Forward",
    text: "Bring Forward",
    enabled: floatingObjectSelected,
    actions: forwardActions,
  },
  {
    key: "sendBackward",
    label: "Send Backward",
    text: "Send Backward",
    enabled: floatingObjectSelected,
    actions: backwardActions,
  },
  {
    key: "alignObject",
    label: "Align",
    text: "Align",
    enabled: floatingObjectSelected,
    actions: ALIGN_OBJECT_ACTIONS,
  },
  {
    key: "crop",
    label: "Crop",
    text: "Crop",
    enabled: (state) => toggleCrop(state),
    pressed: (state) => croppingAt(state) !== null,
    command: toggleCrop,
  },
  {
    key: "objectSize",
    label: "Size…",
    enabled: objectLayoutEnabled,
    dialog: "layoutSize",
  },
  // Chart Design ▸ Edit Data (45.4): the selected chart's data and title.
  { key: "editChartData", label: "Edit data…", text: "Edit Data", dialog: "chartData" },
  {
    key: "rotateLeft",
    label: "Rotate left 90°",
    enabled: (state) => pictureSelected(state) && trackState(state)?.on !== true,
    command: rotate(-QUARTER_TURN),
  },
  {
    key: "rotateRight",
    label: "Rotate right 90°",
    enabled: (state) => pictureSelected(state) && trackState(state)?.on !== true,
    command: rotate(QUARTER_TURN),
  },
  {
    key: "formatPainter",
    label: "Format painter",
    pressed: (state) => formatPainterState(state).armed !== null,
    enabled: hasTextblock,
    // A click copies for the next selection; a second click puts it away; a double-click keeps
    // it on until Escape.
    command: (state, dispatch) =>
      formatPainterState(state).armed
        ? stopFormatPainter(state, dispatch)
        : copyFormat("once")(state, dispatch),
    double: copyFormat("sticky"),
  },
  {
    key: "formattingMarks",
    label: "Show formatting marks",
    pressed: formattingMarksShown,
    enabled: isWord,
    command: toggleFormattingMarks,
  },
  {
    key: "ruler",
    label: "Ruler",
    pressed: rulerShown,
    enabled: isWord,
    command: toggleRuler,
  },
  // View ▸ Views (37.6): the editor's layout (`viewLayout`), Focus and the window full screen.
  { ...layoutItem({ key: "readMode", label: "Read Mode", layout: "read" }), keyTip: "F" },
  { ...layoutItem({ key: "printLayout", label: "Print Layout", layout: "print" }), keyTip: "P" },
  { ...layoutItem({ key: "webLayout", label: "Web Layout", layout: "web" }), keyTip: "L" },
  { ...layoutItem({ key: "outlineView", label: "Outline", layout: "outline" }), keyTip: "U" },
  {
    key: "focusMode",
    label: "Focus",
    pressed: viewFocusOn,
    enabled: isWord,
    command: setFocusMode(null),
  },
  { key: "fullScreen", label: "Full Screen", render: FullScreenButton },
  // View ▸ Zoom (37.6): the toolbar's `zoom` (the app's), the pages side by side.
  { key: "zoom100", label: "100%", render: ZoomFullButton, keyTip: "J" },
  { key: "onePage", label: "One Page", render: OnePageButton, keyTip: "1" },
  { key: "multiplePages", label: "Multiple Pages", render: MultiplePagesButton },
  { key: "pageWidth", label: "Page Width", render: PageWidthButton, keyTip: "I" },
  // Home ▸ Paragraph (51.4): Word's gallery of lists of several levels.
  {
    key: "multilevelList",
    label: "Multilevel list",
    icon: "⋮≡",
    enabled: hasTextblock,
    actions: LIST_ACTIONS.multilevel,
  },
  {
    key: "styleGallery",
    label: "Styles",
    enabled: hasTextblock,
    render: StyleGallery,
  },
  // Word's Styles group's launcher, and its Style Inspector (Shift+F1), beside the pages.
  {
    key: "stylesPane",
    label: "Styles pane",
    enabled: isWord,
    pressed: stylesPaneShown,
    command: toggleStylesPane,
  },
  // Table Design ▸ Table Styles (36.2): Word's gallery, each style drawn on a sample.
  {
    key: "tableStyleGallery",
    label: "Table Styles",
    enabled: inTable,
    render: TableStyleGallery,
  },
  // Table Design ▸ Borders (36.5): Word's pen, its Borders menu for cells, the Border Painter.
  { key: "tablePen", label: "Pen", enabled: inTable, render: TablePen },
  {
    key: "cellBorders",
    label: "Cell borders",
    text: "Borders",
    enabled: inTable,
    actions: CELL_BORDER_ACTIONS,
  },
  { key: "borderPainter", label: "Border Painter", enabled: inTable, render: BorderPainterButton },
  // Table Layout ▸ Alignment (36.5): Text Direction (Word's three, in turn) and Cell Margins.
  {
    key: "textDirection",
    label: "Text direction",
    text: "Text Direction",
    enabled: inTable,
    command: (state, dispatch) => {
      const now = textDirectionAt(state);
      const next = now === "lrTb" || now === undefined ? "tbRl" : now === "tbRl" ? "btLr" : "lrTb";
      return setTextDirection(next)(state, dispatch);
    },
  },
  { key: "cellMargins", label: "Cell margins", text: "Cell Margins", dialog: "tableOptions" },
  // Table Design ▸ Table Style Options (36.2): which of the style's parts apply (`w:tblLook`).
  ...(
    [
      { key: "styleHeaderRow", option: "headerRow", label: "Header Row" },
      { key: "totalRow", option: "totalRow", label: "Total Row" },
      { key: "bandedRows", option: "bandedRows", label: "Banded Rows" },
      { key: "firstColumn", option: "firstColumn", label: "First Column" },
      { key: "lastColumn", option: "lastColumn", label: "Last Column" },
      { key: "bandedColumns", option: "bandedColumns", label: "Banded Columns" },
    ] as const
  ).map(({ key, option, label }) => ({
    key,
    label,
    enabled: inTable,
    pressed: (state: EditorState) => tableStyleOptions(state)?.[option] === true,
    command: ((state, dispatch) =>
      setTableStyleOptions({ [option]: !tableStyleOptions(state)?.[option] })(
        state,
        dispatch,
      )) satisfies Command,
  })),
  // Insert ▸ Pages (35.6): Word's Cover Page gallery (Foli's own designs) and Blank Page.
  {
    key: "coverPage",
    label: "Cover page",
    text: "Cover Page",
    enabled: (state) => insertCoverPage("Simple")(state) || removeCoverPage(state),
    actions: [
      ...(
        [
          ["Banded", "Banded"],
          ["Sidebar", "Sidebar"],
          ["Simple", "Simple"],
        ] as const satisfies readonly (readonly [(typeof COVER_PAGES)[number], string])[]
      ).map(([design, label]) => ({
        key: `cover-${design}`,
        label,
        command: insertCoverPage(design),
      })),
      { key: "removeCoverPage", label: "Remove Current Cover Page", command: removeCoverPage },
    ],
  },
  {
    key: "blankPage",
    label: "Blank page",
    text: "Blank Page",
    enabled: (state) => insertBlankPage(state),
    command: insertBlankPage,
  },
  // Insert ▸ Equation (35.5): Word's gallery, a new equation or the selected one in its linear form.
  {
    key: "equation",
    label: "Equation",
    text: "Equation",
    enabled: equationApplies,
    actions: () => [
      ...EQUATION_GALLERY.map(({ name, linear }, i) => ({
        key: `equation-${i}`,
        label: name,
        command: ((state, dispatch) =>
          insertEquation(unicodeMathToOmml(linear, displayHere(state)))(
            state,
            dispatch,
          )) as Command,
      })),
      {
        key: "newEquation",
        label: "Insert New Equation…",
        command: (state: EditorState) => insertEquation(EMPTY_EQUATION)(state),
        dialog: "equation" as const,
      },
      {
        key: "editEquation",
        label: "Edit Equation…",
        command: (state: EditorState) => selectedEquation(state) !== null,
        dialog: "equation" as const,
      },
    ],
  },
  // References ▸ Captions (35.3): Word's Caption and Table of Figures dialogs.
  {
    key: "caption",
    label: "Insert caption",
    text: "Insert Caption",
    dialog: "caption",
  },
  {
    key: "tableOfFigures",
    label: "Insert table of figures",
    text: "Insert Table of Figures",
    dialog: "tableOfFigures",
  },
  // Review ▸ Proofing (38.3): the browser's spelling marks on or off for the document, saved as
  // Word's Hide spelling errors in this document (Foli has no spelling pass of its own).
  {
    key: "spelling",
    label: "Check spelling as you type",
    text: "Spelling",
    pressed: (state) => spellingShown(state),
    enabled: isWord,
    command: (state, dispatch) => setSpellingShown(!spellingShown(state))(state, dispatch),
  },
  // Review ▸ AutoFormat (52.5): what is changed as it is typed, each kind on or off.
  {
    key: "autoFormat",
    label: "AutoFormat as you type",
    text: "AutoFormat",
    enabled: hasAutoFormat,
    actions: AUTO_FORMAT_ACTIONS,
  },
  // Review ▸ Language (38.2): Word's Set Proofing Language dialog.
  {
    key: "language",
    label: "Set proofing language",
    text: "Language",
    dialog: "language",
  },
  // Help ▸ Keyboard Shortcuts (39.2): every key the editor handles, searchable.
  {
    key: "keyboardShortcuts",
    label: "Keyboard shortcuts",
    text: "Keyboard Shortcuts",
    dialog: "shortcuts",
  },
  // Insert ▸ Date & Time (35.2): Word's dialog of the language's formats.
  {
    key: "dateTime",
    label: "Date and time",
    text: "Date & Time",
    dialog: "dateTime",
  },
  // Insert ▸ Symbol (35.1): Word's recent symbols, then its Symbol dialog.
  {
    key: "symbol",
    label: "Symbol",
    text: "Symbol",
    enabled: (state) => isWord(state) && insertSymbol(" ")(state),
    columns: 10,
    actions: () => [
      ...recentSymbols().map((symbol) => ({
        key: `symbol-${symbol.font ?? ""}-${symbol.text}`,
        label: symbol.text,
        font: symbol.font ?? undefined,
        command: symbolCommand(symbol),
      })),
      {
        key: "moreSymbols",
        label: "More Symbols…",
        command: (state) => isWord(state) && insertSymbol(" ")(state),
        dialog: "symbol",
      },
    ],
  },
  // Insert ▸ Shapes (34.3): Word's gallery; a shape is drawn on the pages.
  {
    key: "shapes",
    label: "Shapes",
    text: "Shapes",
    // In the body only (a story's editor refuses one).
    enabled: (state) => insertShape("rect")(state),
    render: ShapeGallery,
  },
  // Word's Design tab: its Document Formatting group (Phase 55).
  {
    key: "themes",
    label: "Themes",
    text: "Themes",
    enabled: isWord,
    actions: themeActions("themes"),
  },
  {
    key: "styleSets",
    label: "Style Set",
    text: "Style Set",
    enabled: isWord,
    actions: STYLE_SET_ACTIONS,
  },
  {
    key: "themeColors",
    label: "Theme Colors",
    text: "Colors",
    enabled: isWord,
    actions: themeActions("themeColors"),
  },
  {
    key: "themeFonts",
    label: "Theme Fonts",
    text: "Fonts",
    enabled: isWord,
    actions: themeActions("themeFonts"),
  },
  {
    key: "documentSpacing",
    label: "Paragraph spacing",
    text: "Paragraph Spacing",
    enabled: isWord,
    actions: SPACING_ACTIONS,
  },
  {
    key: "setAsDefault",
    label: "Set as Default",
    text: "Set as Default",
    enabled: isWord,
    // Shown only with the app's `onSetAsDefault`, which the toolbar gives it.
    command: () => false,
  },
  // …and its Page Background group (Phase 32).
  {
    key: "pageColor",
    label: "Page color",
    text: "Page Color",
    enabled: isWord,
    colors: {
      options: PAGE_COLORS,
      columns: 10,
      custom: true,
      value: (state) => {
        const color = pageColorOf(state);
        return color ? `#${color.toLowerCase()}` : null;
      },
      pick: (color, theme) => setPageColor(hex(color), theme),
    },
  },
  // Layout ▸ Page Setup ▸ Hyphenation (38.4): Word's None and Automatic, for the document.
  {
    key: "hyphenation",
    label: "Hyphenation",
    text: "Hyphenation",
    enabled: isWord,
    actions: [
      {
        key: "hyphenation-none",
        label: "None",
        command: (state, dispatch) =>
          !autoHyphenation(state) || setAutoHyphenation(false)(state, dispatch),
        checked: (state) => !autoHyphenation(state),
      },
      {
        key: "hyphenation-automatic",
        label: "Automatic",
        command: (state, dispatch) =>
          autoHyphenation(state) || setAutoHyphenation(true)(state, dispatch),
        checked: autoHyphenation,
      },
    ],
  },
  {
    key: "lineNumbers",
    label: "Line numbers",
    text: "Line Numbers",
    enabled: isWord,
    actions: LINE_NUMBER_ACTIONS,
  },
  // Home's Paragraph group (32.4): Shading and Borders.
  {
    key: "shading",
    label: "Shading",
    enabled: (state) => isWord(state) && hasTextblock(state),
    colors: {
      options: SHADINGS,
      columns: 10,
      custom: true,
      value: (state) => {
        const shading = paragraphBordersAt(state)?.shading;
        const fill = shading && themedShading(shading, themeOf(state)).fill;
        return fill && fill.toLowerCase() !== "auto" ? `#${fill.toLowerCase()}` : null;
      },
      pick: (color, theme) =>
        setParagraphShading(
          color
            ? {
                pattern: "clear",
                color: "auto",
                fill: hex(color) as string,
                ...(theme ? themeFill(theme) : {}),
              }
            : null,
        ),
    },
  },
  {
    key: "borders",
    label: "Borders",
    enabled: (state) => isWord(state) && hasTextblock(state),
    actions: BORDER_ACTIONS,
  },
  {
    key: "watermark",
    label: "Watermark",
    text: "Watermark",
    enabled: isWord,
    actions: WATERMARK_ACTIONS,
  },
  {
    key: "pageBorders",
    label: "Page borders",
    text: "Page Borders",
    enabled: isWord,
    dialog: "pageBorders",
  },
  // Word's Layout tab (30.5): its page menus and its Paragraph group's boxes.
  { key: "margins", label: "Margins", text: "Margins", enabled: isWord, actions: MARGIN_ACTIONS },
  {
    key: "orientation",
    label: "Orientation",
    text: "Orientation",
    enabled: isWord,
    actions: ORIENTATION_ACTIONS,
  },
  { key: "pageSize", label: "Size", text: "Size", enabled: isWord, actions: SIZE_ACTIONS },
  { key: "columns", label: "Columns", text: "Columns", enabled: isWord, actions: COLUMN_ACTIONS },
  { key: "breaks", label: "Breaks", text: "Breaks", enabled: isWord, actions: BREAK_ACTIONS },
  {
    key: "indentLeft",
    label: "Indent left",
    enabled: isWord,
    render: (props) => <ParagraphBox {...props} field="left" label="Indent left" />,
  },
  {
    key: "indentRight",
    label: "Indent right",
    enabled: isWord,
    render: (props) => <ParagraphBox {...props} field="right" label="Indent right" />,
  },
  {
    key: "spaceBefore",
    label: "Spacing before",
    enabled: isWord,
    render: (props) => <ParagraphBox {...props} field="before" label="Spacing before" />,
  },
  {
    key: "spaceAfter",
    label: "Spacing after",
    enabled: isWord,
    render: (props) => <ParagraphBox {...props} field="after" label="Spacing after" />,
  },
  // Word's Font group (29.3).
  {
    key: "superscript",
    label: "Superscript",
    pressed: (state) => verticalAlignAt(state) === "superscript",
    enabled: hasTextblock,
    command: toggleVerticalAlign("superscript"),
  },
  {
    key: "subscript",
    label: "Subscript",
    pressed: (state) => verticalAlignAt(state) === "subscript",
    enabled: hasTextblock,
    command: toggleVerticalAlign("subscript"),
  },
  {
    key: "growFont",
    label: "Increase font size",
    enabled: hasTextblock,
    command: stepFontSize(1),
  },
  {
    key: "shrinkFont",
    label: "Decrease font size",
    enabled: hasTextblock,
    command: stepFontSize(-1),
  },
  {
    key: "clearFormatting",
    label: "Clear all formatting",
    enabled: hasTextblock,
    command: clearFormatting({ all: true }),
  },
  {
    key: "changeCase",
    label: "Change case",
    enabled: isWord,
    actions: (
      [
        ["sentence", "Sentence case."],
        ["lower", "lowercase"],
        ["upper", "UPPERCASE"],
        ["title", "Capitalize Each Word"],
        ["toggle", "tOGGLE cASE"],
      ] as const
    ).map(
      ([kind, label]): ToolbarAction => ({
        key: kind,
        label,
        command: changeCase(kind as TextCase),
      }),
    ),
  },
  {
    key: "underlineStyle",
    label: "Underline style",
    enabled: isWord,
    actions: [
      ...UNDERLINES.map(
        ([style, label]): ToolbarAction => ({
          key: style,
          label,
          command: setUnderline(style),
          checked: (state) => underlineAt(state) === style,
        }),
      ),
      { key: "none", label: "No underline", command: setUnderline(null) },
    ],
  },
];

/** The names of the built-in items in `toolbarItems`. */
export type ToolbarItemName =
  | "style"
  | "font"
  | "size"
  | "bold"
  | "italic"
  | "underline"
  | "strike"
  | "link"
  | "textColor"
  | "highlight"
  | "alignStart"
  | "alignCenter"
  | "alignEnd"
  | "alignJustify"
  | "lineSpacing"
  | "bulletList"
  | "orderedList"
  | "multilevelList"
  | "outdent"
  | "indent"
  | "newComment"
  | "spelling"
  | "autoFormat"
  | "language"
  | "keyboardShortcuts"
  | "trackChanges"
  | "reviewView"
  | "previousChange"
  | "nextChange"
  | "acceptChange"
  | "rejectChange"
  | "acceptAll"
  | "rejectAll"
  | "undo"
  | "redo"
  | "table"
  | "tableStyle"
  | "cellShading"
  | "picture"
  | "pageBreak"
  | "horizontalRule"
  | "section"
  | "headerFooter"
  | "fields"
  | "navigate"
  | "notes"
  | "controls"
  | "rowAbove"
  | "rowBelow"
  | "columnLeft"
  | "columnRight"
  | "deleteRows"
  | "deleteColumns"
  | "deleteTable"
  | "mergeCells"
  | "splitCell"
  | "splitCells"
  | "textToTable"
  | "tableToText"
  | "selectTable"
  | "gridlines"
  | "drawTable"
  | "eraser"
  | "splitTable"
  | "tableRowHeight"
  | "tableColumnWidth"
  | "insertCells"
  | "deleteCells"
  | "sort"
  | "formula"
  | "columnWidth"
  | "tableProperties"
  | "headerRow"
  | "pageSetup"
  | "controlProperties"
  | "textBox"
  | "shapes"
  | "shapeStyles"
  | "shapeFill"
  | "shapeGradient"
  | "shapeOutline"
  | "outlineWeight"
  | "outlineDashes"
  | "outlineArrows"
  | "shapeEffects"
  | "footnote"
  | "endnote"
  | "goToNote"
  | "noteOptions"
  | "tableOfContents"
  | "updateFields"
  | "pageNumber"
  | "date"
  | "coverPage"
  | "blankPage"
  | "equation"
  | "dateTime"
  | "caption"
  | "tableOfFigures"
  | "symbol"
  | "crossReference"
  | "fieldCodes"
  | "navigationPane"
  | "crop"
  | "objectSize"
  | "editChartData"
  | "objectHeight"
  | "objectWidth"
  | "bringForward"
  | "sendBackward"
  | "alignObject"
  | "wrapText"
  | "layoutOptions"
  | "position"
  | "rotateLeft"
  | "rotateRight"
  | "superscript"
  | "subscript"
  | "growFont"
  | "shrinkFont"
  | "clearFormatting"
  | "changeCase"
  | "underlineStyle"
  | "formatPainter"
  | "formattingMarks"
  | "ruler"
  | "readMode"
  | "printLayout"
  | "webLayout"
  | "outlineView"
  | "focusMode"
  | "fullScreen"
  | "zoom100"
  | "onePage"
  | "multiplePages"
  | "pageWidth"
  | "styleGallery"
  | "stylesPane"
  | "tableStyleGallery"
  | "tablePen"
  | "cellBorders"
  | "borderPainter"
  | "textDirection"
  | "cellMargins"
  | "autoFit"
  | "distributeRows"
  | "distributeColumns"
  | "styleHeaderRow"
  | "totalRow"
  | "bandedRows"
  | "firstColumn"
  | "lastColumn"
  | "bandedColumns"
  | "paragraphSettings"
  | "fontSettings"
  | "margins"
  | "orientation"
  | "pageSize"
  | "columns"
  | "breaks"
  | "indentLeft"
  | "indentRight"
  | "spaceBefore"
  | "spaceAfter"
  | "pageColor"
  | "pageBorders"
  | "watermark"
  | "shading"
  | "borders"
  | "lineNumbers"
  | "hyphenation"
  | "paste"
  | "cut"
  | "copy"
  | "find"
  | "replace"
  | "selectMenu"
  | "bookmark"
  | "header"
  | "footer"
  | "updateTable"
  | "updateFigures"
  | "wordCount"
  | "deleteComment"
  | "previousComment"
  | "nextComment"
  | "resolveComment"
  | "showComments"
  | "restrictEditing"
  | "accessibility"
  | "reviewingPane"
  | "showMarkup"
  | "compare"
  | "combine"
  | "cellTopLeft"
  | "cellCenterLeft"
  | "cellBottomLeft"
  | "cellTopCenter"
  | "cellCenter"
  | "cellBottomCenter"
  | "cellTopRight"
  | "cellCenterRight"
  | "cellBottomRight"
  | "tableDelete"
  | "altText"
  | "rotate"
  | "themes"
  | "styleSets"
  | "themeColors"
  | "themeFonts"
  | "documentSpacing"
  | "setAsDefault";

/** The built-in menu buttons of `actions`. */
type ToolbarMenuName =
  | "themes"
  | "styleSets"
  | "themeColors"
  | "themeFonts"
  | "documentSpacing"
  | "selectTable"
  | "selectMenu"
  | "header"
  | "footer"
  | "tableDelete"
  | "rotate"
  | "hyphenation"
  | "autoFit"
  | "cellBorders"
  | "coverPage"
  | "equation"
  | "symbol"
  | "lineNumbers"
  | "watermark"
  | "borders"
  | "margins"
  | "orientation"
  | "pageSize"
  | "columns"
  | "breaks"
  | "changeCase"
  | "underlineStyle"
  | "table"
  | "section"
  | "headerFooter"
  | "fields"
  | "navigate"
  | "notes"
  | "controls";
type ToolbarSelectName = "style" | "font" | "size" | "lineSpacing" | "reviewView" | "tableStyle";
type ToolbarColorName = "textColor" | "highlight" | "cellShading" | "pageColor" | "shading";
type ToolbarDialogItemName =
  | "splitCells"
  | "textToTable"
  | "tableToText"
  | "insertCells"
  | "deleteCells"
  | "sort"
  | "formula"
  | "wordCount"
  | "compare"
  | "combine"
  | "altText"
  | "language"
  | "keyboardShortcuts"
  | "dateTime"
  | "caption"
  | "tableOfFigures"
  | "pageBorders"
  | "paragraphSettings"
  | "fontSettings"
  | "columnWidth"
  | "tableProperties"
  | "cellMargins"
  | "editChartData"
  | "pageSetup"
  | "controlProperties"
  | "noteOptions"
  | "crossReference";

/**
 * The built-in items by name, to place in `FoliToolbarProps.items` (an item's `key` is its name,
 * except the alignments: `align-start`, `align-center`, `align-end`, `align-justify`). A copy
 * with another `label` or `icon` keeps what the built-in does.
 */
export const toolbarItems = Object.fromEntries(
  [...GROUPS.flat(), ...RIBBON_ITEMS].map((item) => [
    item.key.replace(/-(\w)/, (_, c: string) => c.toUpperCase()),
    item,
  ]),
) as unknown as {
  readonly [Name in ToolbarItemName]: Name extends ToolbarMenuName
    ? ToolbarMenu
    : Name extends ToolbarSelectName
      ? ToolbarSelect
      : Name extends ToolbarColorName
        ? ToolbarColorMenu
        : Name extends ToolbarDialogItemName
          ? ToolbarDialog
          : Name extends
                | "styleGallery"
                | "stylesPane"
                | "tableStyleGallery"
                | "tablePen"
                | "drawTable"
                | "eraser"
                | "tableRowHeight"
                | "tableColumnWidth"
                | "borderPainter"
                | "fullScreen"
                | "zoom100"
                | "onePage"
                | "multiplePages"
                | "pageWidth"
            ? ToolbarCustom
            : ToolbarButton;
};

/** The default toolbar: groups of `toolbarItems`, a separator between groups. */
export const defaultToolbarItems = GROUPS as unknown as readonly (readonly ToolbarItem[])[];

/** The boxes whose entries are the document's names (styles, fonts, table styles) or numbers. */
const DATA_BOXES = new Set(["style", "font", "size", "lineSpacing", "tableStyle"]);

/** A group's items, with or without a caption. */
const itemsOf = (group: ToolbarGroups[number]): readonly ToolbarItem[] =>
  Array.isArray(group) ? group : (group as ToolbarGroup).items;
const labelOf = (group: ToolbarGroups[number]): string | undefined =>
  Array.isArray(group) ? undefined : (group as ToolbarGroup).label;
const launcherOf = (group: ToolbarGroups[number]): ToolbarItem | undefined =>
  Array.isArray(group) ? undefined : (group as ToolbarGroup).launcher;
const wrapOf = (group: ToolbarGroups[number]): string | undefined =>
  Array.isArray(group) ? undefined : (group as ToolbarGroup).wrapBefore;
const shrinkOf = (group: ToolbarGroups[number]): number | undefined =>
  Array.isArray(group) ? undefined : (group as ToolbarGroup).shrink;

/**
 * The built-in items in tabs, after Word's ribbon: Home, Insert, Layout, Review. For
 * `FoliToolbarProps.tabs` (or `FoliEditor`'s `toolbar`), whole or as a start for an app's own.
 */
export const defaultToolbarTabs: readonly (ToolbarTab & {
  /** Arrays only, no captioned groups: `tab.items.map((group) => group.filter(…))` works. */
  readonly items: readonly (readonly ToolbarItem[])[];
})[] = (() => {
  const t = toolbarItems;
  return [
    {
      key: "home",
      label: "Home",
      items: [
        [t.undo, t.redo],
        [t.style, t.font, t.size],
        [t.bold, t.italic, t.underline, t.strike, t.textColor, t.highlight],
        [t.alignStart, t.alignCenter, t.alignEnd, t.alignJustify, t.lineSpacing],
        [t.bulletList, t.orderedList, t.outdent, t.indent],
        [t.navigate],
      ],
    },
    {
      key: "insert",
      label: "Insert",
      items: [
        [t.table, t.picture, t.link],
        [t.pageBreak, t.horizontalRule],
        [t.fields, t.notes, t.controls],
      ],
    },
    {
      key: "layout",
      label: "Layout",
      items: [
        [t.section, t.headerFooter],
        [t.tableStyle, t.cellShading],
      ],
    },
    {
      key: "review",
      label: "Review",
      items: [
        [t.newComment],
        [t.trackChanges, t.reviewView],
        [t.previousChange, t.nextChange, t.acceptChange, t.rejectChange, t.acceptAll, t.rejectAll],
      ],
    },
  ];
})();

/** Whether a chart is selected: Word's Chart Design tab shows then. */
const selectedChart = (state: EditorState): boolean => {
  const node = selectedObject(state)?.node;
  return node?.type.name === "graphic" && node.attrs.kind === "chart";
};

/** Whether the selection is in a table (a cell selection included): Word's Table tabs show then. */
export const selectionInTable = (state: EditorState): boolean => inTable(state);

/** Word's KeyTips for the ribbon's items, after their tab's (Alt H F P): by tab, `key:tip`. */
const ITEM_TIPS: Readonly<Record<string, string>> = {
  home:
    "paste:V cut:X copy:C formatPainter:FP font:FF size:FS growFont:FG shrinkFont:FK " +
    "changeCase:7 clearFormatting:E bold:1 italic:2 underline:3 strike:4 subscript:5 " +
    "superscript:6 highlight:I textColor:FC fontSettings:FN bulletList:U orderedList:N multilevelList:M " +
    "outdent:AO indent:AI formattingMarks:8 align-start:AL align-center:AC align-end:AR " +
    "align-justify:AJ lineSpacing:K shading:H borders:B sort:SO paragraphSettings:PG styleGallery:L stylesPane:FY " +
    "find:FD replace:R selectMenu:SL",
  insert:
    "coverPage:V blankPage:NP pageBreak:B table:T picture:P shapes:SH link:I bookmark:K " +
    "crossReference:RF newComment:L header:H footer:O pageNumber:NU textBox:X fields:Q " +
    "dateTime:D equation:E symbol:U",
  design:
    "themes:TH styleSets:S themeColors:TC themeFonts:TF documentSpacing:PS setAsDefault:D " +
    "watermark:PW pageColor:PC pageBorders:PB",
  layout:
    "margins:M orientation:O pageSize:SZ columns:J breaks:B lineNumbers:LN hyphenation:H " +
    "pageSetup:SP indentLeft:IL indentRight:IR spaceBefore:SB spaceAfter:SA " +
    "paragraphSettings:PG position:PO wrapText:TW bringForward:AF sendBackward:AE " +
    "alignObject:AA rotate:AY",
  references:
    "tableOfContents:T updateTable:U footnote:F endnote:E goToNote:H noteOptions:Q caption:P " +
    "tableOfFigures:G updateFigures:V crossReference:RF",
  review:
    "spelling:Q wordCount:W newComment:C2 deleteComment:D previousComment:V nextComment:N " +
    "showComments:P1 reviewView:TD compare:M combine:B restrictEditing:PE " +
    "showMarkup:TM reviewingPane:TP accessibility:A1",
  view:
    "readMode:F printLayout:P webLayout:L1 outlineView:U focusMode:O ruler:R navigationPane:K " +
    "zoom100:J onePage:1 multiplePages:2 pageWidth:I",
  developer: "controlProperties:L",
  tableDesign:
    "styleHeaderRow:A totalRow:T bandedRows:R firstColumn:M lastColumn:N bandedColumns:U " +
    "tableStyleGallery:S cellShading:H cellBorders:B borderPainter:P",
  tableLayout:
    "tableProperties:O tableDelete:D rowAbove:A rowBelow:BE columnLeft:L columnRight:R " +
    "selectTable:K gridlines:TG drawTable:E eraser:X insertCells:I " +
    "mergeCells:M splitCells:P splitTable:Q autoFit:F tableRowHeight:H tableColumnWidth:W " +
    "distributeRows:UR distributeColumns:UC " +
    "cellTopLeft:TL cellTopCenter:TC cellTopRight:TR cellCenterLeft:CL cellCenter:CC " +
    "cellCenterRight:CR cellBottomLeft:BL cellBottomCenter:BC cellBottomRight:BR " +
    "textDirection:G cellMargins:N sort:SO headerRow:J tableToText:V formula:UL",
  pictureFormat:
    "picture:E2 altText:AT position:PO wrapText:TW bringForward:AF sendBackward:AE " +
    "alignObject:AA rotate:AY crop:V objectHeight:H objectWidth:W objectSize:SZ",
  shapeFormat:
    "shapes:SH shapeStyles:SS shapeFill:SF shapeOutline:SO shapeEffects:SE position:PO " +
    "wrapText:TW bringForward:AF sendBackward:AE alignObject:AA rotate:AY objectHeight:H " +
    "objectWidth:W objectSize:SZ",
};

const PASTE_ACTIONS = (body: Editor) =>
  clipboardActions(body).filter(({ key }) => key.startsWith("paste"));
/** Undo's arrow (52.2): the user's own steps, the last first; a pick undoes back to it. */
const UNDO_ACTIONS = (body: Editor): readonly Action[] =>
  undoSteps(body.state).map(({ id, name }) => ({
    key: `undo-${id}`,
    label: name,
    command: undoTo(id),
  }));
/** Undo with the list of its steps: the ribbon's and quick access's. @internal */
export const undoItem = (): ToolbarButton => ({
  ...(toolbarItems.undo as ToolbarButton),
  menu: { label: "Undo back to", actions: UNDO_ACTIONS },
});
const FIND_ACTIONS = (body: Editor) =>
  navigationActions(body).filter((action) => action.key === "find" || action.key === "goTo");
const DELETE_COMMENT_ACTIONS = (body: Editor) => commentActions(body).slice(0, 2);
const ACCEPT_ACTIONS: readonly Action[] = [
  { key: "acceptNext", label: "Accept and move to next", command: acceptChangeAndNext },
  { key: "acceptThis", label: "Accept change", command: acceptChange },
  { key: "acceptShown", label: "Accept all changes shown", command: acceptShownChanges },
  { key: "acceptAll", label: "Accept all changes", command: acceptAllChanges() },
];
const REJECT_ACTIONS: readonly Action[] = [
  { key: "rejectNext", label: "Reject and move to next", command: rejectChangeAndNext },
  { key: "rejectThis", label: "Reject change", command: rejectChange },
  { key: "rejectShown", label: "Reject all changes shown", command: rejectShownChanges },
  { key: "rejectAll", label: "Reject all changes", command: rejectAllChanges() },
];

const RIBBON: readonly ToolbarTab[] = (() => {
  const t = toolbarItems;
  // Word's ribbon draws icons: alone for formatting, Undo and Redo; beside the text for the
  // rest; over it for the large ones. Boxes keep theirs.
  const iconOnly = new Set([
    ...["undo", "redo", "bold", "italic", "underline", "strike", "textColor", "highlight"],
    ...["superscript", "subscript", "growFont", "shrinkFont", "clearFormatting", "changeCase"],
    "underlineStyle",
    ...["cut", "copy", "formatPainter", "formattingMarks"],
    ...CELL_PLACES.map((item) => item.key),
    ...["align-start", "align-center", "align-end", "align-justify"],
    ...["bulletList", "orderedList", "multilevelList", "outdent", "indent"],
  ]);
  const withIcon = (given: ToolbarItem, tips: Readonly<Record<string, string>>): ToolbarItem => {
    // The tab's first: the item's own is for a tab without the map's.
    const keyTip = tips[given.key] ?? given.keyTip;
    const item = keyTip === given.keyTip ? given : { ...given, keyTip };
    const icon = toolbarIcons[item.key];
    if (!icon || item.select || item.render) return item;
    const size = item.size ?? (iconOnly.has(item.key) ? undefined : "medium");
    return { ...item, icon, size } as ToolbarItem;
  };
  // The turns of a tab's groups when the window narrows, the everyday ones last, as Word's (49.8).
  const turns: Readonly<Record<string, readonly string[]>> = {
    home: ["Editing", "Paragraph", "Font", "Clipboard"],
    insert: ["Links", "Pages", "Text", "Symbols", "Illustrations", "Header & Footer", "Tables"],
    layout: ["Arrange", "Paragraph", "Page Setup"],
    review: ["Language", "Accessibility", "Protect", "Comments", "Compare", "Tracking", "Proofing"],
    tableLayout: ["Draw", "Data", "Table", "Merge", "Cell Size", "Alignment", "Rows & Columns"],
  };
  const drawIcons = (tab: ToolbarTab): ToolbarTab => {
    const order = turns[tab.key] ?? [];
    const tips = Object.fromEntries(
      (ITEM_TIPS[tab.key] ?? "").split(" ").map((tip) => tip.split(":") as [string, string]),
    );
    return {
      ...tab,
      items: tab.items.map((group) =>
        "label" in group
          ? {
              ...group,
              shrink: order.indexOf(group.label) + 1 || undefined,
              items: group.items.map((item) => withIcon(item, tips)),
              // A launcher is drawn as Word's corner arrow whatever its size.
              launcher: group.launcher && {
                ...group.launcher,
                icon: toolbarIcons[group.launcher.key],
                keyTip: tips[group.launcher.key],
              },
            }
          : group.map((item) => withIcon(item, tips)),
      ),
    };
  };
  const group = (label: string, ...items: ToolbarItem[]): ToolbarGroup => ({ label, items });
  // Word's large buttons: copies, so the default toolbar's items stay as they are.
  const large = (item: ToolbarItem): ToolbarItem => ({ ...item, size: "large" });
  // Word's buttons in two halves: a press picks the last color, the arrow another.
  const press = (item: ToolbarColorMenu, color: string | null): ToolbarColorMenu => ({
    ...item,
    colors: { ...item.colors, press: color },
  });
  /** `menu`'s entries under the arrow of a button that runs `command`, or opens the item's own. */
  const split = (item: ToolbarButton, menu: ToolbarSplitMenu): ToolbarButton => ({ ...item, menu });
  const picks = (item: ToolbarMenu, command: Command): ToolbarButton => {
    const { actions, ...rest } = item;
    return { ...rest, command, actions: undefined, menu: { actions } };
  };
  const forward = picks(t.bringForward as unknown as ToolbarMenu, reorder("forward"));
  const backward = picks(t.sendBackward as unknown as ToolbarMenu, reorder("backward"));
  /** Arrange, the same on every tab that has it. */
  const arrange = (sized: (item: ToolbarItem) => ToolbarItem = (item) => item) =>
    group(
      "Arrange",
      large(t.position),
      large(t.wrapText),
      sized(forward),
      sized(backward),
      t.alignObject,
      t.rotate,
    );
  const size = (...items: ToolbarItem[]): ToolbarGroup => ({
    ...group("Size", ...items, t.objectHeight, t.objectWidth),
    launcher: t.objectSize,
  });
  return [
    {
      key: "developer",
      label: "Developer",
      items: [
        group("Controls", large(t.controls), t.controlProperties),
        group("Fields", large(t.fieldCodes)),
      ],
    },
    {
      key: "home",
      label: "Home",
      items: [
        group("Undo", undoItem(), t.redo),
        group(
          "Clipboard",
          large(split(t.paste, { label: "Paste options", actions: PASTE_ACTIONS })),
          t.cut,
          t.copy,
          t.formatPainter,
        ),
        {
          ...group(
            "Font",
            t.font,
            t.size,
            t.growFont,
            t.shrinkFont,
            t.changeCase,
            t.clearFormatting,
            t.bold,
            t.italic,
            split(t.underline, {
              label: t.underlineStyle.label,
              actions: t.underlineStyle.actions,
            }),
            t.strike,
            t.subscript,
            t.superscript,
            press(t.highlight, "#ffff00"),
            press(t.textColor, "#ff0000"),
          ),
          wrapBefore: "bold",
          launcher: t.fontSettings,
        },
        {
          ...group(
            "Paragraph",
            split(t.bulletList, { actions: LIST_ACTIONS.bullets }),
            split(t.orderedList, { actions: LIST_ACTIONS.numbers }),
            t.multilevelList,
            t.outdent,
            t.indent,
            t.formattingMarks,
            t.alignStart,
            t.alignCenter,
            t.alignEnd,
            t.alignJustify,
            t.lineSpacing,
            press(t.shading, null),
            t.borders,
            t.sort,
          ),
          wrapBefore: "align-start",
          launcher: t.paragraphSettings,
        },
        { ...group("Styles", t.styleGallery), launcher: t.stylesPane },
        group("Editing", split(t.find, { actions: FIND_ACTIONS }), t.replace, t.selectMenu),
      ],
    },
    {
      key: "insert",
      label: "Insert",
      items: [
        group("Pages", t.coverPage, t.blankPage, t.pageBreak),
        group("Tables", large(t.table)),
        group("Illustrations", large(t.picture), large(t.shapes)),
        group("Links", t.link, t.bookmark, t.crossReference),
        group("Comments", large(t.newComment)),
        group("Header & Footer", t.header, t.footer, t.pageNumber),
        group(
          "Text",
          large(t.textBox),
          // Word's Quick Parts: today its fields.
          { ...t.fields, label: "Quick Parts", text: "Quick Parts" },
          t.dateTime,
        ),
        group("Symbols", t.equation, t.symbol),
      ],
    },
    {
      key: "design",
      label: "Design",
      items: [
        group(
          "Document Formatting",
          large(t.themes),
          large(t.styleSets),
          large(t.themeColors),
          large(t.themeFonts),
          t.documentSpacing,
          t.setAsDefault,
        ),
        group("Page Background", large(t.watermark), large(t.pageColor), large(t.pageBorders)),
      ],
    },
    {
      key: "layout",
      label: "Layout",
      items: [
        {
          ...group(
            "Page Setup",
            large(t.margins),
            large(t.orientation),
            large(t.pageSize),
            large(t.columns),
            t.breaks,
            t.lineNumbers,
            t.hyphenation,
          ),
          launcher: t.pageSetup,
        },
        {
          ...group("Paragraph", t.indentLeft, t.indentRight, t.spaceBefore, t.spaceAfter),
          wrapBefore: "spaceBefore",
          launcher: t.paragraphSettings,
        },
        arrange(large),
      ],
    },
    {
      key: "references",
      label: "References",
      items: [
        group("Table of Contents", large(t.tableOfContents), t.updateTable),
        {
          ...group("Footnotes", large(t.footnote), t.endnote, t.goToNote, t.notes),
          launcher: t.noteOptions,
        },
        group("Captions", large(t.caption), t.tableOfFigures, t.updateFigures, t.crossReference),
      ],
    },
    {
      key: "review",
      label: "Review",
      items: [
        group("Proofing", large(t.spelling), t.wordCount, t.autoFormat),
        group("Accessibility", large(t.accessibility)),
        group("Language", large(t.language)),
        group(
          "Comments",
          large(t.newComment),
          split(t.deleteComment, {
            label: "Delete comments",
            actions: DELETE_COMMENT_ACTIONS,
            enabled: (_state, body) => body.can(deleteAllComments),
          }),
          t.previousComment,
          t.nextComment,
          t.resolveComment,
          t.showComments,
        ),
        group("Markup", t.reviewView, t.showMarkup, t.reviewingPane),
        group(
          "Tracking",
          large(t.trackChanges),
          // Word's: the change, and on to the next one; its menu has the rest.
          large({
            ...t.acceptChange,
            command: acceptChangeAndNext,
            menu: { label: "Accept changes", actions: ACCEPT_ACTIONS },
          } as ToolbarItem),
          large({
            ...t.rejectChange,
            command: rejectChangeAndNext,
            menu: { label: "Reject changes", actions: REJECT_ACTIONS },
          } as ToolbarItem),
          t.previousChange,
          t.nextChange,
        ),
        group("Compare", large(t.compare), t.combine),
        group("Protect", large(t.restrictEditing)),
      ],
    },
    {
      key: "view",
      label: "View",
      items: [
        group("Views", large(t.readMode), large(t.printLayout), large(t.webLayout), t.outlineView),
        group("Immersive", large(t.focusMode), t.fullScreen),
        group("Show", t.ruler, t.navigationPane),
        group("Zoom", t.zoom100, t.onePage, t.multiplePages, t.pageWidth),
      ],
    },
    // Word's Help tab (39.2): here its keyboard shortcuts.
    { key: "help", label: "Help", items: [group("Help", large(t.keyboardShortcuts))] },
    {
      key: "tableDesign",
      label: "Table Design",
      contextual: true,
      visible: inTable,
      items: [
        group(
          "Table Style Options",
          t.styleHeaderRow,
          t.totalRow,
          t.bandedRows,
          t.firstColumn,
          t.lastColumn,
          t.bandedColumns,
        ),
        group("Table Styles", t.tableStyleGallery, t.cellShading),
        group("Borders", t.tablePen, t.cellBorders, t.borderPainter),
      ],
    },
    {
      key: "tableLayout",
      label: "Table Layout",
      contextual: true,
      visible: inTable,
      items: [
        group("Table", t.selectTable, t.gridlines, t.tableProperties),
        group("Draw", t.drawTable, t.eraser),
        {
          ...group(
            "Rows & Columns",
            large(t.tableDelete),
            large(t.rowAbove),
            large(t.rowBelow),
            large(t.columnLeft),
            large(t.columnRight),
          ),
          launcher: t.insertCells,
        },
        group("Merge", t.mergeCells, t.splitCells, t.splitTable),
        group(
          "Cell Size",
          large(t.autoFit),
          t.tableRowHeight,
          t.tableColumnWidth,
          t.distributeRows,
          t.distributeColumns,
        ),
        group(
          "Alignment",
          ...CELL_PLACES.map((item) => item as unknown as ToolbarItem),
          large(t.textDirection),
          large(t.cellMargins),
        ),
        group("Data", t.sort, t.headerRow, t.tableToText, t.formula),
      ],
    },
    {
      key: "pictureFormat",
      label: "Picture Format",
      contextual: true,
      visible: pictureSelected,
      items: [
        group("Adjust", t.picture),
        group("Accessibility", large(t.altText)),
        arrange(),
        size(large(t.crop)),
      ],
    },
    {
      key: "shapeFormat",
      label: "Shape Format",
      contextual: true,
      // A text box (33.6) or a shape (34.5).
      visible: (state: EditorState) => {
        const name = selectedObject(state)?.node.type.name;
        return name === "textBox" || name === "shape";
      },
      items: [
        group("Insert Shapes", large(t.shapes)),
        group(
          "Shape Styles",
          large(t.shapeStyles),
          t.shapeFill,
          t.shapeGradient,
          t.shapeOutline,
          t.outlineWeight,
          t.outlineDashes,
          t.outlineArrows,
          t.shapeEffects,
        ),
        arrange(),
        size(),
      ],
    },
    {
      // A chart (45.4): Word's Chart Design tab, its Edit Data (the data and the title).
      key: "chartDesign",
      label: "Chart Design",
      contextual: true,
      visible: (state: EditorState) => selectedChart(state),
      items: [group("Data", large(t.editChartData))],
    },
    {
      // A chart or SmartArt graphic (Phase 40): Word's Format tab, laid out as a picture is; a
      // chart's data and title are edited from Chart Design.
      key: "graphicFormat",
      label: "Format",
      contextual: true,
      visible: (state: EditorState) => selectedObject(state)?.node.type.name === "graphic",
      items: [arrange(), size()],
    },
  ].map(drawIcons);
})();

/**
 * Word's Developer tab (49.4): content controls with their properties, and field codes. Off
 * unless the app shows it, as in Word, where Word has it, before Help:
 * `wordRibbonTabs.flatMap((tab) => (tab.key === "help" ? [developerTab, tab] : [tab]))`.
 */
export const developerTab = RIBBON[0] as ToolbarTab;

/**
 * Word's ribbon: its tabs, their groups and the commands in them in Word's order (49), then the
 * Table Design and Table Layout tabs while the selection is in a table and Picture Format while
 * a picture is selected. Content controls are in `developerTab`. For `FoliToolbarProps.tabs` (or
 * `FoliEditor`'s `toolbar`); a tab, a group or an item is left out or added as with any tabs.
 */
export const wordRibbonTabs: readonly ToolbarTab[] = RIBBON.slice(1);

/** Every item Foli makes, as it is in its toolbars. */
const FOLI_ITEMS = [
  ...Object.values(toolbarItems),
  ...RIBBON.flatMap((tab) =>
    tab.items.flatMap((group) => {
      const launcher = launcherOf(group);
      return [...itemsOf(group), ...(launcher ? [launcher] : [])];
    }),
  ),
] as readonly Item[];
const FOLI_KEYS: ReadonlySet<string> = new Set(FOLI_ITEMS.map((item) => item.key));
/** Why the document's protection turns `item` off; an app's own is the app's to turn off. */
const protectedFrom = (item: Item, state: EditorState) => {
  const key = givenKey(item);
  return FOLI_KEYS.has(key) ? closedBy(state, key) : null;
};
/**
 * Whether `item` is Foli's own, a copy with another label or icon too: it does what that does.
 * `menu`: whether the menu of its arrow is.
 */
const isFoliItem = (item: Item, menu = false): boolean =>
  FOLI_ITEMS.some(
    (made) =>
      made.key === item.key &&
      made.command === item.command &&
      made.actions === item.actions &&
      made.entry === item.entry &&
      made.dialog === item.dialog &&
      made.render === item.render &&
      made.select?.pick === item.select?.pick &&
      made.colors?.pick === item.colors?.pick &&
      (!menu || made.menu?.actions === item.menu?.actions),
  );

interface LinkDialogState {
  /** The link at the selection when the dialog opened ("" for none). */
  href: string;
  selection: EditorState["selection"];
  /** Where the focus goes back to on close. */
  restore: HTMLElement | null;
  request: number;
}

interface ItemState {
  pressed: boolean | undefined;
  enabled: boolean;
  /** A menu button's current value (a color, or null). */
  value: string | null | undefined;
  /** A box's entries: the toolbar renders again when they change, not only with its value. */
  options: readonly ToolbarOption[] | undefined;
}

const sameOptions = (a: readonly ToolbarOption[] = [], b: readonly ToolbarOption[] = []) =>
  a.length === b.length &&
  a.every((option, i) => option.value === b[i]?.value && option.label === b[i]?.label);

const sameStates = (a: ItemState[], b: ItemState[]) =>
  a.length === b.length &&
  a.every(
    (item, i) =>
      item.pressed === b[i]?.pressed &&
      item.enabled === b[i]?.enabled &&
      item.value === b[i]?.value &&
      sameOptions(item.options, b[i]?.options),
  );

/** Where each built-in dialog applies (cheap: these run after every transaction). */
const DIALOG_APPLIES: Record<ToolbarDialogName, (state: EditorState) => boolean> = {
  // The keyboard shortcuts' help (39.2): always.
  shortcuts: () => true,
  clipboard: () => true,
  pasteSpecial: () => true,
  style: (state) => requestDialog("style")(state),
  bullet: isWord,
  numberFormat: isWord,
  multilevelList: isWord,
  listIndents: (state) => requestDialog("listIndents")(state),
  numberingValue: (state) => requestDialog("numberingValue")(state),
  link: (state) => openLinkEditor(state),
  picture: (state) =>
    wordContext(state) !== null && (selectedPicture(state) !== null || hasTextblock(state)),
  insertTable: (state) => wordContext(state) !== null && state.selection.$from.parent.isTextblock,
  // A Word document has a section everywhere.
  pageSetup: (state) => wordContext(state) !== null,
  // Whether there is something to refer to is asked when it opens (that reads the document).
  crossReference: (state) => wordContext(state) !== null && insertHardBreak(state),
  controlProperties: (state) => selectedControl(state) !== null,
  noteOptions: (state) => wordContext(state) !== null,
  columnWidth: canFormatTable,
  tableProperties: inTable,
  tableOptions: inTable,
  sort: canSort,
  textToTable: (state) =>
    TABLE_ACTIONS.find((action) => action.key === "textToTable")?.command(state) === true,
  tableToText: canFormatTable,
  splitCells: canFormatTable,
  insertCells: inTable,
  deleteCells: inTable,
  // Where a field goes: the caret, or a formula to change.
  formula: (state) => isWord(state) && insertHardBreak(state),
  chartData: (state) => selectedChart(state),
  paragraph: isWord,
  font: isWord,
  tabs: isWord,
  pageBorders: isWord,
  watermark: isWord,
  bordersShading: (state) => paragraphBordersAt(state) !== null,
  lineNumbers: (state) => sectionAt(state) !== null,
  symbol: (state) => isWord(state) && insertSymbol(" ")(state),
  dateTime: (state) => isWord(state) && insertHardBreak(state),
  language: isWord,
  equation: (state) => equationApplies(state),
  caption: (state) => insertCaption()(state),
  tableOfFigures: (state) => insertTableOfFigures()(state),
  layout: (state) => objectLayoutEnabled(state),
  layoutWrapping: (state) => objectLayoutEnabled(state),
  layoutSize: (state) => objectLayoutEnabled(state),
  themeColors: isWord,
  themeFonts: isWord,
};

type ListDialogName =
  | "bullet"
  | "numberFormat"
  | "multilevelList"
  | "listIndents"
  | "numberingValue";
/** The dialogs of the selection's list (Phase 51). */
const LIST_DIALOGS: ReadonlySet<string> = new Set<ListDialogName>([
  "bullet",
  "numberFormat",
  "multilevelList",
  "listIndents",
  "numberingValue",
]);
const isListDialog = (name: string): name is ListDialogName => LIST_DIALOGS.has(name);
/** Table Layout's (Phase 53): each acts on the selection as it is when OK is pressed. */
const TABLE_DIALOGS: ReadonlySet<string> = new Set<TableLayoutDialogName>([
  "sort",
  "textToTable",
  "tableToText",
  "splitCells",
  "insertCells",
  "deleteCells",
  "formula",
]);
const isThemeDialog = (name: string): name is "themeColors" | "themeFonts" =>
  name === "themeColors" || name === "themeFonts";
const isTableDialog = (name: string): name is TableLayoutDialogName => TABLE_DIALOGS.has(name);

/** What there is only with a comments pane. */
const COMMENT_ITEMS: ReadonlySet<string> = new Set(["newComment", "showComments"]);

/**
 * Whether a toolbar has what the item of `key` needs: a comments pane, the app's `compare`, the
 * editor's `autoFormat()`, the app's `onSetAsDefault`. @internal
 */
export const itemShown = (
  key: string,
  comments: boolean,
  comparable: boolean,
  autoFormats: boolean,
  defaults = false,
) =>
  (defaults || key !== "setAsDefault") &&
  (comments || !COMMENT_ITEMS.has(key)) &&
  (comparable || (key !== "compare" && key !== "combine")) &&
  (autoFormats || key !== "autoFormat");

/** The built-in items a comment-only toolbar keeps: commenting, review navigation, the view. */
const COMMENT_ONLY_ITEMS: ReadonlySet<string> = new Set([
  // The title bar's (49.7).
  "quickSave",
  "quickAccessMenu",
  "keyboardShortcuts",
  "newComment",
  "deleteComment",
  "previousComment",
  "nextComment",
  "resolveComment",
  "showComments",
  "wordCount",
  "reviewingPane",
  "showMarkup",
  "accessibility",
  "copy",
  "find",
  "selectMenu",
  "bookmark",
  "undo",
  "redo",
  "reviewView",
  "previousChange",
  "nextChange",
  "navigate",
  "navigationPane",
  "ruler",
  "fieldCodes",
]);

/**
 * Runs after every transaction: the built-ins' checks are O(selection), no transactions built;
 * an app's item without `enabled` gets a dry run of its command.
 */
const statesOf =
  (items: readonly Item[], body: Editor, commentOnly: boolean, ownComments: boolean) =>
  (state: EditorState, editor: Editor): ItemState[] =>
    items.map((item) => ({
      pressed: item.pressed?.(state, editor),
      enabled:
        (commentOnly && !COMMENT_ONLY_ITEMS.has(givenKey(item))) ||
        protectedFrom(item, state) !== null ||
        ((commentOnly || ownComments) &&
          givenKey(item) === "deleteComment" &&
          // Of the thread at the caret, when it is the author's; not every comment at once.
          (item.half === "arrow" || !ownCommentAt(body.state)))
          ? false
          : item.enabled
            ? item.enabled(state, editor)
            : item.entry
              ? // A menu's entry: its own dry run, as its menu does (theirs are cheap).
                item.entry(body).command(state)
              : typeof item.dialog === "string"
                ? DIALOG_APPLIES[item.dialog](state)
                : item.actions
                  ? actionsOf(item, body).length > 0
                  : !item.command || editor.can(item.command),
      value:
        item.colors?.value(state) ??
        item.select?.value(state) ??
        (item.dialog === "picture" ? (selectedPicture(state) ? "edit" : "insert") : undefined),
      options: item.select?.options(state),
    }));

/** A menu button's entries (made from the body's editor when a function). */
/** Which of the list menus (tiles over its entries) `item` opens, if one: an app's own entries, none. */
const listMenuOf = (item: Item | undefined): ListMenuKind | undefined =>
  (Object.keys(LIST_ACTIONS) as ListMenuKind[]).find(
    (kind) => LIST_ACTIONS[kind] === item?.actions,
  );

const actionsOf = (item: Item, body: Editor): readonly Action[] =>
  typeof item.actions === "function" ? item.actions(body) : (item.actions ?? []);

/** Word's KeyTips for its tabs. */
const TAB_TIPS: Readonly<Record<string, string>> = {
  home: "H",
  insert: "N",
  design: "G",
  layout: "P",
  references: "S",
  review: "R",
  view: "W",
  developer: "L",
  help: "Y",
  tableDesign: "JT",
  tableLayout: "JL",
  pictureFormat: "JP",
  shapeFormat: "JD",
};
/** What a KeyTip made for an item may be, in the order tried. */
const TIP_KEYS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ123456789";

/**
 * One KeyTip each, none the start of another: the one asked for, else the first letter of the name
 * that is free, else any free letter, else a digit; with more to name than those, two letters
 * ("" for none: an arrow's, whose button has it).
 */
function keyTipsFor(
  entries: readonly { tip?: string | undefined; name: string; none?: boolean }[],
): string[] {
  const taken: string[] = [];
  const take = (keys: string | undefined) => {
    const tip = keys?.toUpperCase();
    if (!tip || !/^[A-Z0-9]{1,3}$/.test(tip)) return null;
    if (taken.some((t) => t.startsWith(tip) || tip.startsWith(t))) return null;
    taken.push(tip);
    return tip;
  };
  const tips: (string | null)[] = entries.map((e) => (e.none ? "" : take(e.tip)));
  const free = [...TIP_KEYS].filter((c) => !taken.some((t) => t.startsWith(c)));
  // Not enough of them: the last one is kept for the start of the two-letter ones.
  const lead = tips.filter((tip) => tip === null).length > free.length ? free.at(-1) : undefined;
  return tips.map((tip, i) => {
    if (tip !== null) return tip;
    for (const c of [...(entries[i]?.name ?? ""), ...TIP_KEYS]) {
      const found = c.toUpperCase() === lead ? null : take(c);
      if (found) return found;
    }
    for (const first of lead ? [lead] : TIP_KEYS)
      for (const second of TIP_KEYS) {
        const found = take(first + second);
        if (found) return found;
      }
    return "";
  });
}

/** What has the focus, for a dialog to give it back to. */
const focusedElement = () => {
  const active = document.activeElement;
  return active instanceof HTMLElement ? active : null;
};

/** The mounted ribbons, in order: Ctrl+F1 is the focused one's, else the first one's. */
const ribbons: { holds: (node: Node | null) => boolean }[] = [];

/** The mounted, enabled toolbars of each editor, in order: one of them opens its link dialog. */
const linkOwners = new WeakMap<Editor, LinkOwner[]>();
/**
 * Whether a toolbar is the title bar's quick access (49.7): with another toolbar on its editor, the
 * dialogs its buttons ask for open there, where there is room for them. "alone": a button of its
 * own (`FoliChangeOptions`), which opens no dialog and is not where commands are. "passing": one
 * beside the selection (the mini toolbar, Layout Options), which is only not that. @internal
 */
export const QuickAccessContext = createContext<boolean | "alone" | "passing">(false);
/** `selection` moved through `transactions`; null once a paragraph it started or ended in went. */
function followed(
  selection: EditorState["selection"],
  transactions: readonly Transaction[],
): EditorState["selection"] | null {
  let at = selection;
  for (const { doc, mapping } of transactions) {
    const { $from, $to } = at;
    if ($from.depth && $to.depth) {
      const [start, end] = [$from.start(), $to.end()];
      const empty = mapping.map(start, 1) >= mapping.map(end, -1);
      const opening = mapping.map(start - 1, 1) < mapping.map(start, -1);
      const closing = mapping.map(end, 1) < mapping.map(end + 1, -1);
      if (empty && !(opening && closing)) return null;
      const next = at.map(doc, mapping);
      // On to a paragraph beside them.
      if (next.from < mapping.map(start, -1) || next.to > mapping.map(end, 1)) return null;
      at = next;
    } else at = at.map(doc, mapping);
  }
  return at;
}

/** Who may open a dialog that was asked for: quick access only when it is alone. */
const ownersOf = (editor: Editor): readonly LinkOwner[] => {
  const all = (linkOwners.get(editor) ?? []).filter((owner) => !owner.disabled);
  const others = all.filter((owner) => !owner.quick);
  return others.length ? others : all;
};
/** An item of the toolbar, or an entry of one's menu, as the search for a command shows it (52.1). @internal */
export interface ToolbarCommand {
  /** Unique in its toolbar. */
  readonly id: string;
  /** Its item's key, and its own in a menu. */
  readonly key: string;
  /** Foli's own: its key where it is, which the keyboard's keys are found by. */
  readonly foli?: string | undefined;
  readonly label: string;
  /** Another name of it, to find it by (the ribbon's shorter text). */
  readonly text?: string | undefined;
  /** Where it is: its tab, group and menu. */
  readonly where: readonly string[];
  /** Whether it applies now; read when it is shown, not for all of them. */
  enabled(): boolean;
  /** A toggle's or a choice's: whether it is on now. */
  on?(): boolean;
  /** Does what a press of it does; what opens only in its place, there. */
  run(): void;
}
/**
 * What the search for a command finds in `editor`'s toolbar (the one its dialogs open in), made
 * when asked: nothing is kept for it. @internal
 */
export const commandsOf = (editor: Editor): readonly ToolbarCommand[] => {
  const all = (linkOwners.get(editor) ?? []).filter((owner) => !owner.passing);
  const first = (owners: readonly LinkOwner[]) => owners.find((o) => !o.quick) ?? owners[0];
  // One that cannot be used now too: its commands say so.
  return (first(all.filter((o) => !o.disabled)) ?? first(all))?.commands() ?? [];
};

const toolbarListeners = new Set<() => void>();
/** Calls `tell` when a toolbar comes, or what one allows changes. @internal */
export const onToolbarChange = (tell: () => void): (() => void) => {
  toolbarListeners.add(tell);
  return () => void toolbarListeners.delete(tell);
};

type LinkOwner = {
  /** Every item and menu entry it has (`commandsOf`). */
  commands: () => readonly ToolbarCommand[];
  readonly quick: boolean;
  /** Beside the selection for a moment: its dialogs open there, but commands are not looked for in it. */
  readonly passing: boolean;
  holds: (node: Node | null) => boolean;
  disabled: boolean;
  /** Comment-only: it opens no formatting dialog (`openDialog`). */
  commentOnly: boolean;
  /** Its link dialog is open. */
  open: boolean;
  /** Its own button is asking for the link dialog now. */
  here: boolean;
};

/** The same groups of the same items (an inline `items` array is not a change). */
const sameGroups = (a: ToolbarGroups | undefined, b: ToolbarGroups | undefined) =>
  a === b ||
  (!!a &&
    !!b &&
    a.length === b.length &&
    a.every((group, i) => {
      const other = b[i] as ToolbarGroups[number];
      return (
        labelOf(group) === labelOf(other) &&
        launcherOf(group) === launcherOf(other) &&
        wrapOf(group) === wrapOf(other) &&
        shrinkOf(group) === shrinkOf(other) &&
        sameItems(itemsOf(group), itemsOf(other))
      );
    }));

/**
 * Word's formatting controls for an editor (`defaultToolbarItems`, or `items`): paragraph
 * style, font and size boxes, marks, link (a dialog, also on Mod-K in the document), text color
 * and highlight menus, alignment and line spacing, lists (bulleted, numbered, decrease and
 * increase indent), undo, redo, tables (a Table menu with an insert table dialog, a table style
 * box, a cell shading menu), page break.
 * One tab stop (arrow keys, Home and End move between buttons); toggles carry
 * `aria-pressed`; a button whose command cannot run now is `aria-disabled` (still focusable).
 * Clicks leave the focus and selection in the document.
 */
const IS_APPLE = typeof navigator !== "undefined" && /Mac|iP(hone|[oa]d)/.test(navigator.platform);

/** Keys that step a closed select box through its values. */
const STEP_KEYS = new Set(["ArrowUp", "ArrowDown", "Home", "End", "PageUp", "PageDown"]);

export function FoliToolbar({
  editor: given,
  disabled = false,
  commentOnly = false,
  onClickCommand: givenClickCommand,
  label: givenLabel,
  className,
  comments = false,
  onlyOwnComments = false,
  compare,
  themes,
  onSetAsDefault,
  localFonts = true,
  units,
  upload,
  items: givenGroups,
  tabs: allTabs,
  tab: givenTab,
  defaultTab,
  onTabChange,
  collapsed: givenCollapsed,
  defaultCollapsed = false,
  onCollapsedChange,
  keyTips = true,
  backstage,
  zoom,
  hidden = false,
  overflow = "wrap",
  messages: ownMessages,
}: FoliToolbarProps) {
  const messages = useMessages(ownMessages);
  const unit = units ?? defaultUnit();
  // A collapsed ribbon's panel shown over the document: a command run from it puts it away.
  const [floating, setFloating] = useState(false);
  // A collapsed group's panel open (39.6), by the group's index: a command run from it closes it.
  const [openGroup, setOpenGroup] = useState<number | null>(null);
  const onClickCommand = () => {
    setFloating(false);
    setOpenGroup(null);
    givenClickCommand?.();
  };
  const tr = translator(messages);
  /** A label that may be one of the toolbar's messages (a built-in item's, a tab's…). */
  const trLabel = (text: string) => tr(text as ToolbarMessage);
  // An app's own label is shown as it is; a built-in one (the mini toolbar's) is a message.
  const label = givenLabel === undefined ? tr("Formatting") : trLabel(givenLabel);
  const lang = useLang();
  const id = useId();
  const body = useEditorOrContext(given, "FoliToolbar");
  // Word's File tab (37.3): the backstage over the page while open, the focus back on File after.
  const [backstageOpen, setBackstageOpen] = useState(false);
  const fileButton = useRef<HTMLButtonElement>(null);
  const closeBackstage = () => {
    setBackstageOpen(false);
    fileButton.current?.focus();
  };
  // A story open on its page takes the formatting commands; the body otherwise.
  const editor = useActiveEditor(body);
  // Drawn again when it changes: what is off says why.
  const protection = useEditorState(documentProtection, { editor });
  /** What a pointer over `item` shows: its name, and why it is off when the document's protection is. */
  const why = (item: Item, name: string) => {
    const kind = protection && protectedFrom(item, editor.state);
    return kind ? `${name}. ${tr(PROTECTED[kind])}` : name;
  };
  // The tabs shown now (a tab with `visible` comes and goes with the selection), as their keys.
  const shownKeys = useEditorState(
    (state, active) =>
      (allTabs ?? []).filter((t) => !t.visible || t.visible(state, active)).map((t) => t.key),
    { editor, isEqual: sameItems },
  );
  const shownTabs = new Set(shownKeys);
  const tabs = allTabs?.filter((t) => shownTabs.has(t.key));
  // The tab shown: the app's, else the one picked while it is still there, else the first.
  const [tabKey, setTabKey] = useState(defaultTab ?? null);
  const wanted = givenTab ?? tabKey;
  const tab = tabs?.find((t) => t.key === wanted) ?? tabs?.[0];
  // A collapsed ribbon: the tabs only, the panel over the document while `floating`.
  const [collapsedState, setCollapsedState] = useState(defaultCollapsed);
  const collapsed = !!tab && (givenCollapsed ?? collapsedState);
  const panelShown = !collapsed || floating;
  useEffect(() => {
    if (!collapsed) setFloating(false);
  }, [collapsed]);
  const setCollapsed = (next: boolean) => {
    const panelNow = ribbon.current?.querySelector(".foli-ribbon-panel");
    if (next && panelNow?.contains(document.activeElement)) focusTab();
    if (givenCollapsed === undefined) setCollapsedState(next);
    setFloating(false);
    onCollapsedChange?.(next);
  };
  // A pick taken out of `tabs` is forgotten: it is not selected again when the app adds it back
  // (one hidden by its `visible` stays wanted).
  // Only a key seen before: a `defaultTab` that arrives later is still wanted.
  const seenTabs = useRef(new Set<string>());
  for (const t of allTabs ?? []) seenTabs.current.add(t.key);
  const pickGone =
    tabKey !== null && seenTabs.current.has(tabKey) && !allTabs?.some((t) => t.key === tabKey);
  useEffect(() => {
    if (pickGone) setTabKey(null);
  }, [pickGone]);
  const itemGroups = tab ? tab.items : givenGroups;
  const tabButtons = useRef<(HTMLButtonElement | null)[]>([]);
  // Without "New comment" where no comments pane lets a comment be written.
  const lastGroups = useRef(itemGroups);
  if (!sameGroups(lastGroups.current, itemGroups)) lastGroups.current = itemGroups;
  const stableGroups = lastGroups.current;
  const comparable = compare !== undefined;
  const autoFormats = useEditorState(hasAutoFormat, { editor });
  const defaults = onSetAsDefault !== undefined;
  const setAsDefault = useRef(onSetAsDefault);
  setAsDefault.current = onSetAsDefault;
  const lastThemes = useRef(themes);
  if (!sameItems(lastThemes.current, themes)) lastThemes.current = themes;
  const ownThemes = lastThemes.current;
  /** A built-in item with what the app gives it: its themes, where a default look goes. */
  const equipped = useCallback(
    (item: Item): Item => {
      const { key } = item;
      if (key === "setAsDefault")
        return {
          ...item,
          command: (state, dispatch) => {
            const look = documentLook(state);
            if (look && dispatch) setAsDefault.current?.(look);
            return look !== null;
          },
        };
      if (!ownThemes?.length || !isFoliItem(item)) return item;
      return key === "themes" || key === "themeColors" || key === "themeFonts"
        ? { ...item, actions: themeActions(key, ownThemes) }
        : item;
    },
    [ownThemes],
  );
  const { groups, items, selectStates } = useMemo(() => {
    const groups = ((stableGroups ?? GROUPS) as ToolbarGroups)
      .map((group) => {
        const launcher = launcherOf(group) as Item | undefined;
        const own = (itemsOf(group) as readonly Item[])
          .filter((item) => itemShown(item.key, comments, comparable, autoFormats, defaults))
          .map(equipped);
        // The launcher is the group's last item, for the arrow keys and the More panel.
        return {
          label: labelOf(group),
          wrapBefore: wrapOf(group),
          shrink: shrinkOf(group),
          launcher: own.length > 0 && launcher ? launcher : null,
          items: [...own.flatMap(halves), ...(own.length > 0 && launcher ? [launcher] : [])],
        };
      })
      .filter((group) => group.items.length > 0);
    const items = groups.flatMap((group) => group.items);
    if (development()) {
      const keys = items.map((item) => item.key);
      const twice = keys.find((key, i) => keys.indexOf(key) !== i);
      if (twice !== undefined)
        console.warn(`FoliToolbar: two items have the key "${twice}"; each needs its own`);
    }
    return { groups, items, selectStates: statesOf(items, body, commentOnly, onlyOwnComments) };
  }, [
    stableGroups,
    comments,
    comparable,
    onlyOwnComments,
    body,
    commentOnly,
    autoFormats,
    defaults,
    equipped,
  ]);
  const [menu, setMenu] = useState<string | null>(null);
  const states = useEditorState(selectStates, { editor, isEqual: sameStates });
  // While the list of undo steps is open: drawn again when they change (others' changes come).
  useEditorState(
    (state) =>
      menu === "undo-menu"
        ? undoSteps(state)
            .map((s) => s.id)
            .join()
        : "",
    {
      editor: body,
    },
  );
  // The Font box lists the machine's fonts once read: at once when already allowed.
  // The server renders none (hydration matches); the client re-renders when they come.
  useSyncExternalStore(subscribeLocalFonts, localFontFamilies, () => NO_FONTS);
  // And says which are shown in another, again as the page's fonts load.
  useSyncExternalStore(
    subscribeShownFonts,
    () => shownFonts,
    () => null,
  );
  useEffect(() => {
    if (localFonts) void loadLocalFonts(false);
  }, [localFonts]);
  const [focused, setActive] = useState(0);
  const buttons = useRef<(HTMLElement | null)[]>([]);
  // `overflow="menu"`: how many groups fit the row (null: not known yet, or `"wrap"`); the rest
  // are in the More panel. Measured with every group in the row, again when the width changes.
  const overflowing = overflow === "menu";
  const bar = useRef<HTMLDivElement>(null);
  const moreButton = useRef<HTMLButtonElement>(null);
  const morePanel = useRef<HTMLDivElement>(null);
  const [fit, setFit] = useState<number | null>(null);
  const [moreOpen, setMoreOpen] = useState(false);
  const largeGroups = useMemo(
    // Groups with a button whose small form is narrower: large, or medium with an icon.
    () =>
      groups.flatMap((group, g) =>
        group.items.some(
          (i) =>
            i !== group.launcher &&
            (i.size === "large" || (i.size === "medium" && i.icon !== undefined)),
        )
          ? [g]
          : [],
      ),
    [groups],
  );
  // Groups of two items or more with one wider than an icon: a group of icons alone (Undo and
  // Redo) is about as narrow as its button would be, and Word does not fold it.
  const collapsible = useMemo(
    () =>
      groups.flatMap((group, g) => {
        const items = group.items.filter((i) => i !== group.launcher && i.half !== "arrow");
        const wide = items.some(
          (i) =>
            i.size === "large" ||
            i.size === "medium" ||
            i.select !== undefined ||
            i.render !== undefined ||
            i.icon === undefined,
        );
        return group.label !== undefined && items.length > 1 && wide ? [g] : [];
      }),
    [groups],
  );
  // Before groups go under More they shrink, a step at a time: a group's large buttons drawn
  // small, a group as one button that opens it (39.6). First the groups with a `shrink`, both
  // steps of one before the next's, as Word; then the others from the end of the row, all of them
  // small before any is a button.
  const steps = useMemo(() => {
    const ofGroup = (g: number): ShrinkStep[] => [
      ...(largeGroups.includes(g) ? [{ g, fold: false }] : []),
      ...(collapsible.includes(g) ? [{ g, fold: true }] : []),
    ];
    const turn = (g: number) => groups[g]?.shrink ?? 0;
    const all = groups.map((_group, g) => g).reverse();
    const rest = all.filter((g) => !turn(g)).flatMap(ofGroup);
    return [
      ...all
        .filter(turn)
        .sort((a, b) => turn(a) - turn(b))
        .flatMap(ofGroup),
      ...rest.filter((step) => !step.fold).map((step) => ({ ...step, last: true })),
      ...rest.filter((step) => step.fold),
    ];
  }, [groups, largeGroups, collapsible]);
  /** How many steps were tried, and which of them did not narrow the row: not taken. */
  const [shrunk, setShrunk] = useState(NOT_SHRUNK);
  const taken = steps.slice(0, shrunk.tried).filter((_step, i) => !shrunk.skipped.has(i));
  const smallGroups = new Set(taken.flatMap((step) => (step.fold ? [] : [step.g])));
  const collapsedGroups = new Set(taken.flatMap((step) => (step.fold ? [step.g] : [])));
  /** While measuring: the row's width before the last step. */
  const shrinking = useRef<number | null>(null);
  /** While measuring: the renders it took so far. */
  const shrinks = useRef(0);
  /** Each group's first item, by group. */
  const groupStarts = useMemo(() => {
    let at = 0;
    return groups.map((group) => {
      const start = at;
      at += group.items.length;
      return start;
    });
  }, [groups]);
  /** The group of item `i`. */
  const groupOf = (i: number) => {
    let g = 0;
    while (g + 1 < groupStarts.length && (groupStarts[g + 1] as number) <= i) g++;
    return g;
  };
  /** The row's width when it was last measured: another width measures again. */
  const measuredWidth = useRef<number | null>(null);
  const rowGroups = overflowing && fit !== null ? Math.min(fit, groups.length) : groups.length;
  /** The first item in the More panel (the number of items when all are in the row). */
  const firstInMore = groups.slice(0, rowGroups).reduce((n, group) => n + group.items.length, 0);
  /** Where each group ended with all of them in the row, and what More takes. */
  const measured = useRef<{ ends: number[]; more: number } | null>(null);
  /** The toolbar's inner width, and how many groups it takes. */
  const fitNow = (element: HTMLElement) => {
    const sizes = measured.current;
    if (!sizes) return null;
    const style = getComputedStyle(element);
    const room =
      element.getBoundingClientRect().width -
      (Number.parseFloat(style.paddingInlineStart) || 0) -
      (Number.parseFloat(style.paddingInlineEnd) || 0);
    if ((sizes.ends.at(-1) ?? 0) <= room + 0.5) return sizes.ends.length;
    const past = sizes.ends.findIndex((edge) => edge > room - sizes.more + 0.5);
    return past < 0 ? sizes.ends.length : past;
  };
  // biome-ignore lint/correctness/useExhaustiveDependencies: measured again when the groups change.
  useIsomorphicLayoutEffect(() => {
    if (!overflowing) return;
    measured.current = null;
    setShrunk(NOT_SHRUNK);
    shrinking.current = null;
    setOpenGroup(null);
    setFit(null);
  }, [overflowing, groups, panelShown]);
  // biome-ignore lint/correctness/useExhaustiveDependencies: `fitNow` reads what this effect measures.
  useIsomorphicLayoutEffect(() => {
    const element = bar.current;
    if (!overflowing || fit !== null || !element) return;
    // Too wide: the next step, kept only if it narrowed the row (a large button with text only is
    // often the narrower: its text wraps under the icon), else taken back and the one after it
    // tried. Of the groups without a turn, one drawn small in vain stops the others' trying.
    // (More is in the row while measuring, hidden: not counted, the groups may fit without it.)
    const more = moreButton.current?.getBoundingClientRect().width ?? 0;
    const before = shrinking.current;
    shrinking.current = null;
    const { tried, skipped } = shrunk;
    if (before !== null && element.scrollWidth >= before - 0.5) {
      shrinks.current++;
      const out = new Set([...skipped, tried - 1]);
      let next = tried;
      if (steps[tried - 1]?.last) while (steps[next]?.last) out.add(next++);
      setShrunk({ tried: next, skipped: out });
      return;
    }
    if (
      tried < steps.length &&
      shrinks.current < MOST_SHRINKS &&
      element.scrollWidth - more > element.clientWidth + 0.5
    ) {
      shrinks.current++;
      shrinking.current = element.scrollWidth;
      setShrunk({ tried: tried + 1, skipped });
      return;
    }
    shrinks.current = 0;
    measuredWidth.current = element.clientWidth;
    // Every group is in the row now: where each ends, from where the row starts.
    const box = element.getBoundingClientRect();
    const style = getComputedStyle(element);
    const start = Number.parseFloat(style.paddingInlineStart) || 0;
    const rtl = style.direction === "rtl";
    let at = 0;
    let edge = 0;
    const ends = groups.map((group) => {
      at += group.items.length;
      // The group's last item that has an element (an app's control may give none: the group
      // then ends where the one before it does). A captioned group is as wide as its caption.
      for (let i = at - 1; i >= at - group.items.length; i--) {
        const item = buttons.current[i];
        if (!item) continue;
        const rect = (
          item.closest<HTMLElement>(".foli-toolbar-collapsed") ??
          item.closest<HTMLElement>(".foli-toolbar-group") ??
          item
        ).getBoundingClientRect();
        edge = Math.max(edge, rtl ? box.right - start - rect.left : rect.right - box.left - start);
        break;
      }
      return edge;
    });
    measured.current = {
      ends,
      more: (moreButton.current?.getBoundingClientRect().width ?? 0) + 4,
    };
    setFit(fitNow(element));
  }, [overflowing, fit, groups, steps, shrunk]);
  // biome-ignore lint/correctness/useExhaustiveDependencies: `fitNow` reads refs only.
  useEffect(() => {
    const element = bar.current;
    if (!overflowing || !element || typeof ResizeObserver === "undefined") return;
    // Another width: the groups are counted again from what was measured (they stay where
    // they are, with their state and the focus, unless they change sides).
    const observer = new ResizeObserver(() => {
      const next = fitNow(element);
      // With large buttons, measured again only when they may change size: wider with some
      // drawn small, or narrower with groups to put under More and some still large. Otherwise
      // (a scrollbar coming) the groups stay where they are, as without large buttons.
      const width = element.clientWidth;
      const was = measuredWidth.current;
      if (
        measured.current !== null &&
        was !== null &&
        ((width > was && shrinkNow.current.taken) ||
          (width < was &&
            shrinkNow.current.left &&
            next !== null &&
            next < measured.current.ends.length))
      ) {
        measured.current = null;
        setShrunk(NOT_SHRUNK);
        shrinking.current = null;
        setOpenGroup(null);
        setFit(null);
        return;
      }
      if (next !== null) setFit((current) => (current === null ? current : next));
    });
    observer.observe(element);
    return () => observer.disconnect();
  }, [overflowing]);
  /** Whether anything is shrunk now, and whether anything is left to shrink. */
  const shrinkNow = useRef({ taken: false, left: false });
  shrinkNow.current = { taken: taken.length > 0, left: shrunk.tried < steps.length };
  /** Whether group `g` is drawn as its button now: collapsed and in the row (not under More). */
  const folded = (g: number) => collapsedGroups.has(g) && g < rowGroups;
  // The open group's panel closes with a press outside it, and when the group opens again.
  useEffect(() => {
    if (openGroup === null) return;
    if (!folded(openGroup)) {
      setOpenGroup(null);
      return;
    }
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node | null;
      const box = groupBoxes.current[openGroup];
      if (box?.contains(target)) return;
      const button = box?.querySelector<HTMLElement>(".foli-toolbar-collapse");
      if (box?.contains(document.activeElement)) button?.focus();
      setMenu(null);
      setOpenGroup(null);
    };
    document.addEventListener("pointerdown", onPointerDown);
    return () => document.removeEventListener("pointerdown", onPointerDown);
  });
  /** Each collapsed group's box (its button and its panel), by group. */
  const groupBoxes = useRef<(HTMLDivElement | null)[]>([]);
  /** Opens collapsed group `g`, the focus on its first item. */
  const openFolded = (g: number) => {
    const first = groupStarts[g] as number;
    focusNext.current = first;
    setActive(first);
    setMoreOpen(false);
    setOpenGroup(g);
  };
  // An open group's panel stays in the toolbar's width: moved back from its end (the groups that
  // fold are the row's last), as wide as the toolbar at most.
  useIsomorphicLayoutEffect(() => {
    const panel =
      openGroup === null
        ? null
        : groupBoxes.current[openGroup]?.querySelector<HTMLElement>(
            ".foli-toolbar-collapsed-panel",
          );
    const row = bar.current;
    if (!panel || !row) return;
    const edge = row.getBoundingClientRect();
    panel.style.maxWidth = `${edge.width}px`;
    panel.style.translate = "";
    const box = panel.getBoundingClientRect();
    const shift =
      box.right > edge.right
        ? Math.max(edge.right - box.right, edge.left - box.left)
        : box.left < edge.left
          ? edge.left - box.left
          : 0;
    if (shift) panel.style.translate = `${shift}px 0`;
  }, [openGroup]);
  const inMore = overflowing && firstInMore < items.length;
  // The panel closes with a press outside it (a click in it keeps the document's focus, so
  // there is no blur to hear), and when nothing is in it any more.
  useEffect(() => {
    if (!moreOpen) return;
    if (!inMore) {
      setMoreOpen(false);
      return;
    }
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node | null;
      if (morePanel.current?.contains(target) || moreButton.current?.contains(target)) return;
      // What is open or focused in it goes with it: its menu, and the focus (to More).
      if (morePanel.current?.contains(document.activeElement)) moreButton.current?.focus();
      setMenu(null);
      setMoreOpen(false);
    };
    document.addEventListener("pointerdown", onPointerDown);
    return () => document.removeEventListener("pointerdown", onPointerDown);
  }, [moreOpen, inMore]);
  // An item in the panel that the arrow keys moved to before the panel was open.
  const focusNext = useRef<number | null>(null);
  useEffect(() => {
    if (focusNext.current === null || (!moreOpen && openGroup === null)) return;
    buttons.current[focusNext.current]?.focus();
    focusNext.current = null;
  }, [moreOpen, openGroup]);
  // The tab stop stays on the toolbar when items are taken away, and out of a closed panel.
  /** Whether item `i` can take the focus now: not in a closed panel (More's, a group's). */
  const reachable = (i: number) =>
    (i < firstInMore || moreOpen || !inMore) && (!folded(groupOf(i)) || openGroup === groupOf(i));
  // Else the first that can (with every group folded, More holds the rest), else the first.
  const active =
    focused < items.length && reachable(focused)
      ? focused
      : Math.max(
          0,
          items.findIndex((_item, i) => reachable(i)),
        );
  /** The focus back to a dialog's button: to More when the button is in the closed panel. */
  const giveBack = (element: HTMLElement | null | undefined) => {
    if (element?.closest<HTMLElement>(".foli-ribbon-panel")?.hidden) {
      focusTab();
      return;
    }
    // In a collapsed group's closed panel: its button.
    const folding = element?.closest<HTMLElement>(".foli-toolbar-collapsed-panel");
    if (folding?.hidden) {
      folding.parentElement?.querySelector<HTMLElement>(".foli-toolbar-collapse")?.focus();
      return;
    }
    const closed = morePanel.current?.hidden && morePanel.current.contains(element ?? null);
    (closed ? moreButton.current : element)?.focus();
  };
  /**
   * A dialog closed: applied, the focus goes to the document (`onClickCommand`) and a panel shown
   * over it goes away (without `onClickCommand`, the focus then goes to its tab); otherwise back
   * to `restore`, its button.
   */
  const closed = (applied: boolean | undefined, restore: HTMLElement | null | undefined) => {
    if (applied && givenClickCommand) onClickCommand();
    else if (applied && floating) {
      setFloating(false);
      focusTab();
    } else giveBack(restore);
  };
  /** The focus to the selected tab (a ribbon's). */
  function focusTab() {
    tabButtons.current[tabs?.findIndex((t) => t.key === tab?.key) ?? -1]?.focus();
  }
  /** The items as last rendered: where a dialog closed later finds its button. */
  const shown = useRef(items);
  shown.current = items;
  // Whether a select box was last used with the pointer (its pick then goes back to the document).
  const pointer = useRef(false);
  // A select box's value picked with the keyboard (Up and Down on a closed box): applied on
  // Enter or when the box loses the focus, not on each value passed; Escape drops it.
  const [pending, setPending] = useState<{ key: string; value: string } | null>(null);
  // The last key on a select box steps through its values (Up, Down…): a change then is held.
  const stepped = useRef(false);
  // The open menu (a menu button's key), if any.
  // The color fields behind "More colors…" (by item key), and what the last one opened on.
  const colorFields = useRef<Record<string, HTMLInputElement | null>>({});
  const customColor = useRef<{ pointer: boolean; editor: Editor; state: EditorState } | null>(null);
  // Nor does it come back with its item, once that has left the toolbar.
  // Nor stays open once its item's `enabled` says no (read-only, another selection).
  const menuGone =
    menu !== null && !items.some((item, i) => item.key === menu && states[i]?.enabled !== false);
  useEffect(() => {
    if (disabled || menuGone) setMenu(null);
  }, [disabled, menuGone]);

  // The color last picked from each color button in two halves, which its press picks again.
  type Picked = Pick<ToolbarColor, "color" | "theme">;
  const [lastColors, setLastColors] = useState<Readonly<Record<string, Picked>>>({});
  const pressColor = (item: Item): Picked => {
    const last = lastColors[givenKey(item)] ?? { color: item.colors?.press ?? null };
    if (!last.color || !last.theme) return last;
    // One of the theme's: as the theme has it now.
    const { color, theme } = last;
    const now = themedColor(color.slice(1).toUpperCase(), theme, themeOf(editor.state));
    return { color: `#${now.toLowerCase()}`, theme };
  };
  const picked = (item: Item, { color, theme }: Picked) => {
    if (item.half) setLastColors((colors) => ({ ...colors, [givenKey(item)]: { color, theme } }));
  };

  /** A command took the focus elsewhere: what is shown over the document goes, as after a click. */
  const putAway = () => {
    setFloating(false);
    setOpenGroup(null);
  };
  /**
   * What a press of `item` does wherever it is shown, `restore` taking the focus back from a dialog;
   * undefined when it does nothing by itself (it opens a menu, a palette or the app's own dialog).
   */
  const pressItem = (item: Item, restore: HTMLElement | null, double = false) => {
    const action = item.entry?.(body);
    const opens = action ? action.dialog : item.dialog;
    if (typeof opens === "string") {
      openBuiltIn(opens, restore);
      return "opened";
    }
    const last = pressColor(item);
    const command =
      item.colors && item.half === "press"
        ? item.colors.pick(last.color, last.theme)
        : (action?.command ?? (double && item.double ? item.double : item.command));
    if (!command || item.actions || typeof opens === "function") return;
    runHere(command, item.label, item.pressed ?? action?.checked);
    return action?.movesFocus ? "moved" : "done";
  };
  const run = (index: number, event: MouseEvent) => {
    const item = items[index];
    if (!item || disabled || !states[index]?.enabled) return;
    const done = pressItem(item, buttons.current[index] ?? null, event.detail === 2);
    if (done) {
      if (done === "moved") putAway();
      // `detail` counts pointer clicks; Enter and Space on a button give 0.
      else if (done === "done" && event.detail > 0) onClickCommand?.();
      return;
    }
    if (typeof item.dialog === "function") {
      closeDialogs();
      setAppDialog({ key: item.key });
      return;
    }
    if (item.actions && !actionsOf(item, body).length) return;
    if (item.colors && !paletteOf(item.colors, editor.state).length) return;
    if (item.colors || item.actions) {
      if (menu !== item.key) {
        setMenu(item.key);
        return;
      }
      // Closing by its button: the focus was in the menu, which goes away.
      setMenu(null);
      if (event.detail > 0 && givenClickCommand) givenClickCommand();
      else buttons.current[index]?.focus();
    }
  };
  /** An entry of `item`'s menu picked: "moved" when it took the focus, or opened a dialog. */
  const pickAction = (item: Item, action: Action, restore: HTMLElement | null) => {
    if (action.dialog) openBuiltIn(action.dialog, restore);
    else runHere(action.command, changeOf(item, action), action.checked);
    return Boolean(action.dialog || action.movesFocus);
  };
  /** Presses the item at `index`, or focuses it, in the More panel or a collapsed group too. */
  const pressAt = (index: number, click = true) => {
    const { firstInMore: inMoreFrom, moreOpen: open, foldedGroupOf } = tipsNow.current;
    const press = () => {
      const element = buttons.current[index];
      if (!element) return;
      element.focus();
      if (click && !(element instanceof HTMLSelectElement)) element.click();
    };
    const fold = foldedGroupOf(index);
    if (index >= inMoreFrom && !open) {
      setMoreOpen(true);
      setTimeout(press);
    } else if (fold !== null) {
      setOpenGroup(fold);
      setTimeout(press);
    } else press();
  };
  const pressAtNow = useRef(pressAt);
  pressAtNow.current = pressAt;
  /** Shows the item of `key` in its tab and presses it there, or focuses it: a box, the app's own. */
  const reveal = (to: ToolbarTab | undefined, key: string, click: boolean) => {
    if (to) {
      showTabNow.current(to);
      if (collapsed) setFloating(true);
    }
    // Once the tab is drawn.
    setTimeout(() => {
      const index = shown.current.findIndex((item) => item.key === key);
      if (index >= 0) pressAtNow.current(index, click);
    });
  };
  /** For the search for a command (52.1): all the tabs' items and their menus', by their names. */
  const commands = (): readonly ToolbarCommand[] => {
    const found = new Map<string, ToolbarCommand>();
    const add = (command: ToolbarCommand) => {
      if (!found.has(command.id)) found.set(command.id, command);
    };
    // An app's item in two tabs is one; two of its items may have the same key there.
    const seen = new Set<Item>();
    const places: readonly (readonly [ToolbarTab | undefined, ToolbarGroups])[] = allTabs
      ? allTabs.map((t) => [t, t.items] as const)
      : [[undefined, (stableGroups ?? GROUPS) as ToolbarGroups]];
    // The tabs that show now first: an item another one has too is found there.
    const here = ([t]: (typeof places)[number]) => !t?.visible || t.visible(editor.state, editor);
    for (const place of [...places.filter(here), ...places.filter((p) => !here(p))]) {
      const [to, inTab] = place;
      for (const group of inTab) {
        const launcher = launcherOf(group);
        const caption = labelOf(group);
        const where = [to?.label, caption].flatMap((name) => (name ? [trLabel(name)] : []));
        for (const whole of [...itemsOf(group), ...(launcher ? [launcher] : [])] as Item[]) {
          // Quick access's own menu is of its buttons: not commands.
          if (whole.key === "quickAccessMenu") continue;
          if (!itemShown(whole.key, comments, comparable, autoFormats, defaults)) continue;
          const ours = isFoliItem(whole);
          if (!ours && seen.has(whole)) continue;
          const menuOurs = isFoliItem(whole, true);
          seen.add(whole);
          // Foli's in two places (Delete rows, of two menus) is one, where it shows first; an app's
          // menus may each have an Address.
          const named = (key: string, label: string, foli = ours) => {
            const own = key.slice(key.lastIndexOf("/") + 1);
            return foli
              ? { key, label, foli: own, id: `${own}/${label.replace("…", "")}` }
              : { key, label, id: `${to?.key ?? ""}:${key}` };
          };
          for (const item of halves(equipped(whole))) {
            const state = () =>
              statesOf(
                [item],
                body,
                commentOnly,
                onlyOwnComments,
              )(editor.state, editor)[0] as ItemState;
            const enabled = () => {
              if (linkOwner.current.disabled || !here(place)) return false;
              const now = state();
              return (
                now.enabled && !(item.dialog === "picture" && now.value === "insert" && !upload)
              );
            };
            const arrow = item.half === "arrow";
            // An app's item may have come without one.
            const label = trLabel(item.label ?? item.key);
            // Undo's arrow lists steps, not commands.
            const actions = whole.key === "undo" && arrow ? [] : actionsOf(item, body);
            // An arrow is found by its entries, unless its menu has more than those.
            if (!arrow || item.colors || listMenuOf(item))
              add({
                ...named(
                  item.key,
                  arrow && !item.text ? tr("{name}, more options", { name: label }) : label,
                ),
                text: item.text && trLabel(item.text),
                where,
                enabled,
                ...(item.pressed ? { on: () => Boolean(state().pressed) } : {}),
                run: () => {
                  if (item.render || item.select) reveal(to, item.key, false);
                  else if (!pressItem(item, focusedElement())) reveal(to, item.key, true);
                },
              });
            const { select } = item;
            for (const option of select?.options(editor.state) ?? [])
              add({
                ...named(`${item.key}/${option.value}`, `${label}: ${trLabel(option.label)}`),
                // A style or a font: whatever it is called, no command.
                foli: undefined,
                where,
                enabled,
                on: () => state().value === option.value,
                run: () => select && runHere(select.pick(option.value), item.label),
              });
            for (const action of actions) {
              // The table picker's squares and the last symbols are for the pointer.
              if (action.grid || action.key.startsWith("symbol-")) continue;
              const { checked } = action;
              add({
                ...named(
                  `${givenKey(item)}/${action.key}`,
                  action.verbatim ? action.label : trLabel(action.label ?? action.key),
                  arrow ? menuOurs : ours,
                ),
                where: [...where, label, ...(action.heading ? [trLabel(action.heading)] : [])],
                enabled: () => enabled() && action.command(editor.state),
                ...(checked ? { on: () => checked(editor.state, editor) } : {}),
                run: () => void pickAction(item, action, focusedElement()),
              });
            }
          }
        }
      }
    }
    return [...found.values()];
  };

  // The link dialog opens on a request from the link button or Mod-K in the document, and
  // gives the focus back to where it was (the document, or the button) when it closes. It is
  // for the selection it opened on: a change to the document or the selection (a click in the
  // document) closes it. A second request while it is open focuses it again.
  const [dialog, setDialog] = useState<LinkDialogState | null>(null);
  // Several toolbars on one editor open one link dialog: the one already open, else the toolbar's
  // whose button asked, else the one that has the focus, else the first enabled one mounted's.
  const quick = useContext(QuickAccessContext);
  const linkOwner = useRef<LinkOwner>({
    commands: () => [],
    quick: quick === true,
    passing: quick === "passing",
    holds: (node: Node | null) => !!(ribbon.current ?? bar.current)?.contains(node),
    disabled,
    commentOnly,
    open: false,
    here: false,
  });
  linkOwner.current.commands = commands;
  linkOwner.current.disabled = disabled;
  linkOwner.current.commentOnly = commentOnly || closedBy(editor.state, "fontSettings") !== null;
  linkOwner.current.open = dialog !== null;
  /** `name`: what its undo step is called (52.2), Repeat making it again; `on`: a toggle's state. */
  const runHere = (
    command: Command,
    name?: string,
    on?: (state: EditorState, editor: Editor) => boolean,
  ) => {
    linkOwner.current.here = true;
    try {
      if (name !== undefined && on) runToggle(editor, name, command, on);
      else editor.run(name === undefined ? command : named(name, command));
    } finally {
      linkOwner.current.here = false;
    }
  };
  // Registered once per editor: the mount order survives `disabled` flips.
  useEffect(() => {
    const owner = linkOwner.current;
    if (quick === "alone") return;
    linkOwners.set(editor, [...(linkOwners.get(editor) ?? []), owner]);
    return () => {
      linkOwners.set(
        editor,
        (linkOwners.get(editor) ?? []).filter((o) => o !== owner),
      );
    };
  }, [editor, quick]);
  // biome-ignore lint/correctness/useExhaustiveDependencies: what an open search for a command shows.
  useEffect(() => {
    for (const tell of toolbarListeners) tell();
  }, [
    editor,
    disabled,
    commentOnly,
    onlyOwnComments,
    comments,
    comparable,
    stableGroups,
    shownKeys,
  ]);
  /** The document the dialogs were last told of. */
  const seenDoc = useRef(editor.state.doc);
  // biome-ignore lint/correctness/useExhaustiveDependencies: `openBuiltIn` only sets state and reads the editor.
  useEffect(
    () =>
      editor.subscribe((state, transactions) => {
        // No transaction and another document: it was replaced (`setDocument`). No transaction
        // and the same one (`markSaved`, a story opened): the dialogs stay (39.3).
        const replaced = !transactions.length && state.doc !== seenDoc.current;
        seenDoc.current = state.doc;
        if (disabled) return;
        // `openDialog`: one toolbar opens it, as one opens the link dialog.
        const asked = transactions.map(requestedDialog).find((name) => name !== null);
        if (asked) {
          const active = typeof document === "undefined" ? null : document.activeElement;
          // The help is for comment-only mode too (39.2).
          const owners = ownersOf(editor).filter(
            (owner) => asked === "shortcuts" || asked === "clipboard" || !owner.commentOnly,
          );
          const owner =
            owners.find((o) => o.here) ?? owners.find((o) => o.holds(active)) ?? owners[0];
          if (owner === linkOwner.current)
            openBuiltIn(
              asked,
              active instanceof HTMLElement ? active : null,
              transactions.map(requestedStyle).find((id) => id !== null) ?? null,
            );
          return;
        }
        if (!transactions.some(requestsLinkEditor)) {
          // The picture dialog too: what it edits or inserts at may have gone (another
          // document, set with no transaction, included).
          setPictureDialog((current) =>
            current &&
            (replaced ||
              transactions.some((tr) => tr.docChanged) ||
              !state.selection.eq(current.selection))
              ? null
              : current,
          );
          // The cross-reference dialog inserts at the selection it opened on.
          setReferenceDialog((current) =>
            current &&
            (replaced ||
              transactions.some((tr) => tr.docChanged) ||
              !state.selection.eq(current.selection))
              ? null
              : current,
          );
          setNoteDialog((current) =>
            current && (replaced || transactions.some((tr) => tr.docChanged)) ? null : current,
          );
          // The control properties dialog is for the control it opened on.
          setControlDialog((current) =>
            current &&
            (replaced ||
              transactions.some((tr) => tr.docChanged) ||
              !state.selection.eq(current.selection))
              ? null
              : current,
          );
          // So is the paragraph dialog: its paragraphs may have changed. The Symbol dialog stays
          // open over its own inserts, as Word's, for the selection they leave.
          const symbolInsert = insertingSymbol();
          // Font and Paragraph apply as they change: they stay open over their own changes.
          const live = transactions.some((tr) => tr.getMeta(LIVE_DIALOG));
          setWordDialog((current) => {
            // A new style is for the text it was opened on, wherever others' writing moves it.
            // A list's dialog too: it writes only what was changed in it (`changeList`).
            const kept =
              current &&
              ((current.name === "style" && typeof current.style !== "string") ||
                current.name === "pasteSpecial" ||
                LIST_DIALOGS.has(current.name) ||
                TABLE_DIALOGS.has(current.name)) &&
              !replaced
                ? followed(current.selection, transactions)
                : null;
            return (current?.name === "symbol" && symbolInsert) ||
              // The clipboard's keys are not about the selection.
              (!replaced && current?.name === "clipboard") ||
              // Nor are the theme's: they set only what was changed in them.
              (!replaced && current && isThemeDialog(current.name)) ||
              // Nor is the change of a style: what others write meanwhile stays (`changeStyle`).
              (!replaced && current?.name === "style" && typeof current.style === "string") ||
              (current && kept?.eq(state.selection)) ||
              (live && (current?.name === "font" || current?.name === "paragraph"))
              ? { ...current, selection: state.selection }
              : current &&
                  (replaced ||
                    transactions.some((tr) => tr.docChanged) ||
                    !state.selection.eq(current.selection))
                ? null
                : current;
          });
          // So is the page setup dialog: its section may have changed.
          setSetupDialog((current) =>
            current &&
            (replaced ||
              transactions.some((tr) => tr.docChanged) ||
              !state.selection.eq(current.selection))
              ? null
              : current,
          );
          // The insert table dialog is for the caret it opened on, as the link dialog is.
          setTableDialog((current) =>
            current &&
            (replaced ||
              transactions.some((tr) => tr.docChanged) ||
              !state.selection.eq(current.selection))
              ? null
              : current,
          );
          setDialog((current) =>
            current &&
            (replaced ||
              transactions.some((tr) => tr.docChanged) ||
              !state.selection.eq(current.selection))
              ? null
              : current,
          );
          return;
        }
        const active = typeof document === "undefined" ? null : document.activeElement;
        const owners = ownersOf(editor);
        const owner =
          owners.find((o) => o.open) ??
          owners.find((o) => o.here) ??
          owners.find((o) => o.holds(active)) ??
          owners[0];
        if (owner !== linkOwner.current) return;
        setTableDialog(null);
        setPictureDialog(null);
        setSetupDialog(null);
        setReferenceDialog(null);
        setControlDialog(null);
        setNoteDialog(null);
        setWordDialog(null);
        setDialog((current) =>
          current
            ? { ...current, request: current.request + 1 }
            : {
                href: linkAt(state) ?? "",
                selection: state.selection,
                restore: active instanceof HTMLElement ? active : null,
                request: 0,
              },
        );
      }),
    [editor, disabled],
  );
  // A dialog never outlives a disabled toolbar (it would come back when enabled again).
  useEffect(() => {
    if (disabled) setDialog(null);
  }, [disabled]);
  const closeDialog = () => {
    const restore = dialog?.restore;
    // What had the focus went (an app's or the picture dialog, closed for this one): the Link
    // button, else the document.
    if (restore && !restore.isConnected) {
      const link = buttons.current[shown.current.findIndex((item) => item.key === "link")];
      if (link) giveBack(link);
      else onClickCommand?.();
    } else giveBack(restore);
    setDialog(null);
  };
  // The insert table dialog (from the table menu): the focus goes back to the menu's button.
  const [tableDialog, setTableDialog] = useState<{
    restore: HTMLElement | null;
    selection: EditorState["selection"];
    request: number;
  } | null>(null);
  useEffect(() => {
    if (disabled) setTableDialog(null);
  }, [disabled]);
  // The page setup dialog (from the section menu), for the section of the caret it opened on.
  const [setupDialog, setSetupDialog] = useState<{
    restore: HTMLElement | null;
    selection: EditorState["selection"];
  } | null>(null);
  useEffect(() => {
    if (disabled) setSetupDialog(null);
  }, [disabled]);
  // The cross-reference dialog (from the fields menu).
  const [referenceDialog, setReferenceDialog] = useState<{
    restore: HTMLElement | null;
    selection: EditorState["selection"];
  } | null>(null);
  useEffect(() => {
    if (disabled) setReferenceDialog(null);
  }, [disabled]);
  // The control properties dialog (from the content controls menu).
  const [controlDialog, setControlDialog] = useState<{
    restore: HTMLElement | null;
    selection: EditorState["selection"];
  } | null>(null);
  useEffect(() => {
    if (disabled) setControlDialog(null);
  }, [disabled]);
  // Word's Paragraph or Font dialog, for the selection it opened on.
  const [wordDialog, setWordDialog] = useState<{
    name:
      | "shortcuts"
      | "clipboard"
      | "pasteSpecial"
      | "style"
      | ListDialogName
      | TableLayoutDialogName
      | "language"
      | "symbol"
      | "equation"
      | "caption"
      | "tableOfFigures"
      | "tableProperties"
      | "tableOptions"
      | "chartData"
      | "dateTime"
      | "paragraph"
      | "font"
      | "tabs"
      | "pageBorders"
      | "watermark"
      | "bordersShading"
      | "lineNumbers"
      | "layout"
      | "layoutWrapping"
      | "layoutSize"
      | "themeColors"
      | "themeFonts";
    restore: HTMLElement | null;
    selection: EditorState["selection"];
    /** The style the style dialog changes, its document, and the editor it opened on. */
    style?: string | null;
    document?: string | undefined;
    editor?: Editor;
  } | null>(null);
  useEffect(() => {
    if (disabled) setWordDialog(null);
  }, [disabled]);
  // The style dialog is for the document it opened in, not for another editor's; a new style also
  // for the text it opened on: a header's is not the body's. So is a list's dialog.
  const documentId = wordContext(editor.state)?.id;
  useEffect(() => {
    setWordDialog((current) =>
      current &&
      (current.name === "style"
        ? current.document !== documentId || (!current.style && current.editor !== editor)
        : isThemeDialog(current.name)
          ? current.document !== documentId
          : (isListDialog(current.name) ||
              isTableDialog(current.name) ||
              current.name === "pasteSpecial") &&
            current.editor !== editor)
        ? null
        : current,
    );
  }, [documentId, editor]);
  // The note options dialog (from the notes menu).
  const [noteDialog, setNoteDialog] = useState<{ restore: HTMLElement | null } | null>(null);
  const [columnDialog, setColumnDialog] = useState<{ restore: HTMLElement | null } | null>(null);
  useEffect(() => {
    if (disabled) setColumnDialog(null);
  }, [disabled]);
  useEffect(() => {
    if (disabled) setNoteDialog(null);
  }, [disabled]);
  // The picture dialog: inserts at (or edits the picture at `pos`) the selection it opened on.
  const [pictureDialog, setPictureDialog] = useState<{
    pos: number | null;
    selection: EditorState["selection"];
    restore: HTMLElement | null;
  } | null>(null);
  useEffect(() => {
    if (disabled) setPictureDialog(null);
  }, [disabled]);

  const dialogContext = useMemo(() => ({ body, compare: compare ?? null }), [body, compare]);
  // An app's dialog (a `ToolbarDialog` item's): it closes itself, and with a disabled toolbar.
  const [appDialog, setAppDialog] = useState<{ key: string } | null>(null);
  // One dialog at a time: a built-in one that opens (Mod-K's, a menu's) takes its place.
  const builtInDialog = Boolean(
    dialog ||
      tableDialog ||
      pictureDialog ||
      setupDialog ||
      referenceDialog ||
      controlDialog ||
      noteDialog ||
      columnDialog ||
      wordDialog,
  );
  // A dialog opens under the toolbar, where the More panel is: the panel closes for it.
  const anyDialog = builtInDialog || appDialog !== null;
  useEffect(() => {
    if (anyDialog) setMoreOpen(false);
  }, [anyDialog]);
  const appDialogItem = appDialog && items.find((item) => item.key === appDialog.key);
  // Nor does it come back with its item, once that has left the toolbar.
  const appDialogGone = !appDialogItem;
  useEffect(() => {
    if (disabled || builtInDialog || appDialogGone) setAppDialog(null);
  }, [disabled, builtInDialog, appDialogGone]);
  // A built-in dialog closed by the editor (an edit or a selection from elsewhere), not by its
  // own buttons: the focus it held went with it, back to where it came from.
  const openDialog =
    dialog ??
    tableDialog ??
    pictureDialog ??
    setupDialog ??
    referenceDialog ??
    controlDialog ??
    noteDialog ??
    columnDialog ??
    wordDialog;
  const lastRestore = useRef<HTMLElement | null | undefined>(undefined);
  useEffect(() => {
    const was = lastRestore.current;
    lastRestore.current = openDialog ? openDialog.restore : undefined;
    if (openDialog || was === undefined || typeof document === "undefined") return;
    const active = document.activeElement;
    if (active && active !== document.body) return;
    if (was?.isConnected) giveBack(was);
    else onClickCommand?.();
  });

  // One dialog at a time: opening one closes the rest (`keep` reopens itself, counting requests).
  // A built-in dialog, from its menu entry or from an item that names it; the focus goes back
  // to `restore` when it closes.
  // `style`: the one to change (none: a new one).
  function openBuiltIn(
    name: ToolbarDialogName,
    restore: HTMLElement | null,
    style: string | null = null,
  ) {
    const { selection } = editor.state;
    // The launchers' dialogs are cards under their launcher: pressed again, it closes them.
    const shownCard =
      wordDialog?.name ?? (setupDialog ? "pageSetup" : noteDialog ? "noteOptions" : null);
    if (
      shownCard === name &&
      (name === "font" ||
        name === "paragraph" ||
        name === "pageSetup" ||
        name === "noteOptions" ||
        name === "layoutSize")
    ) {
      closeDialogs();
      return;
    }
    if (name === "link") {
      // As Mod-K: the toolbar hears the request (and keeps the focus to give back).
      runHere(openLinkEditor);
    } else if (name === "picture") {
      const selected = selectedPicture(editor.state);
      // Inserting needs the app's upload; editing a selected picture does not.
      if (!selected && !upload) return;
      closeDialogs();
      setPictureDialog({ pos: selected?.pos ?? null, selection, restore });
    } else if (name === "insertTable") {
      closeDialogs("table");
      setTableDialog((current) => ({
        restore,
        selection,
        request: (current?.request ?? -1) + 1,
      }));
    } else {
      // Nothing to refer to: no dialog (its menu entry is disabled then).
      if (name === "crossReference") {
        const { bookmarks, headings } = crossReferenceTargets(editor.state);
        if (bookmarks.length + headings.length === 0) return;
      }
      closeDialogs();
      if (name === "noteOptions") setNoteDialog({ restore });
      else if (
        name === "shortcuts" ||
        name === "clipboard" ||
        name === "pasteSpecial" ||
        name === "style" ||
        isListDialog(name) ||
        isTableDialog(name) ||
        name === "language" ||
        name === "symbol" ||
        name === "equation" ||
        name === "caption" ||
        name === "tableOfFigures" ||
        name === "tableProperties" ||
        name === "tableOptions" ||
        name === "chartData" ||
        name === "dateTime" ||
        name === "paragraph" ||
        name === "font" ||
        name === "tabs" ||
        name === "pageBorders" ||
        name === "watermark" ||
        name === "bordersShading" ||
        name === "lineNumbers" ||
        name === "layout" ||
        name === "layoutWrapping" ||
        name === "layoutSize" ||
        isThemeDialog(name)
      )
        setWordDialog({
          name,
          restore,
          selection,
          style,
          document: wordContext(editor.state)?.id,
          editor,
        });
      else if (name === "columnWidth") setColumnDialog({ restore });
      else if (name === "controlProperties") setControlDialog({ restore, selection });
      else if (name === "crossReference") setReferenceDialog({ restore, selection });
      else setSetupDialog({ restore, selection });
    }
  }

  /** The open dialog of the selection's list (Phase 51). */
  function listDialog({ name, restore }: NonNullable<typeof wordDialog>) {
    const props = {
      editor,
      onClose: (applied: boolean) => {
        setWordDialog(null);
        closed(applied, restore);
      },
    };
    if (name === "bullet") return <BulletDialog {...props} lists={dialogLists(editor.state)} />;
    if (name === "numberFormat")
      return <NumberFormatDialog {...props} lists={dialogLists(editor.state)} />;
    if (name === "multilevelList")
      return <MultilevelListDialog {...props} unit={unit} lists={dialogLists(editor.state)} />;
    if (name === "listIndents") return <ListIndentsDialog {...props} unit={unit} />;
    return <NumberingValueDialog {...props} />;
  }

  /** The open dialog of the theme's colors or fonts (Phase 55). */
  function themeDialog({ name, restore }: NonNullable<typeof wordDialog>) {
    const props = {
      editor,
      body,
      onClose: (applied: boolean) => {
        setWordDialog(null);
        closed(applied, restore);
      },
    };
    return (
      <DialogCard anchor={restore} onDismiss={() => setWordDialog(null)}>
        {name === "themeColors" ? (
          <ThemeColorsDialog {...props} />
        ) : (
          <ThemeFontsDialog
            {...props}
            fonts={fontOptions(editor.state).map((font) => font.value)}
          />
        )}
      </DialogCard>
    );
  }

  function closeDialogs(keep?: "table") {
    setDialog(null);
    if (keep !== "table") setTableDialog(null);
    setPictureDialog(null);
    setSetupDialog(null);
    setReferenceDialog(null);
    setControlDialog(null);
    setNoteDialog(null);
    setColumnDialog(null);
    setWordDialog(null);
  }

  // Another tab: its items from the first, and nothing of the last tab's left open.
  // A pick: the app's to follow when it passes `tab`. Picking the tab that shows only because
  // the wanted one went (a tab with `visible`) is a pick too.
  const showTab = (next: ToolbarTab, open = false) => {
    // Collapsed: a click (Enter, ArrowDown) shows the tab's panel over the document, or puts the
    // shown one away; the arrow keys between tabs only pick.
    if (collapsed && open) setFloating(!(floating && next.key === tab?.key));
    if (next.key === tab?.key && (wanted === null || wanted === next.key)) return;
    if (givenTab === undefined) setTabKey(next.key);
    onTabChange?.(next.key);
  };
  // Another tab shows (picked, the app's `tab`, or the selected one went): its items from the
  // first, and nothing of the last tab's left open (a dialog's button goes with its tab).
  const tabNow = tab?.key;
  const lastTab = useRef(tabNow);
  // biome-ignore lint/correctness/useExhaustiveDependencies: only a change of tab; `closeDialogs` sets state.
  useEffect(() => {
    if (lastTab.current === tabNow) return;
    lastTab.current = tabNow;
    setActive(0);
    setMenu(null);
    setAppDialog(null);
    closeDialogs();
  }, [tabNow]);
  // The focus was in the ribbon and what had it is gone (a tab or an item that went with the
  // selection): the selected tab takes it, not the page.
  const ribbon = useRef<HTMLDivElement>(null);
  const ribbonFocused = useRef(false);
  useEffect(() => {
    const element = ribbon.current;
    const focused = document.activeElement;
    // Only when the focus is lost (on the body): a dialog an item opened has it (Phase 35's
    // finding: its first field lost the focus to the tab).
    // The backstage over the page keeps it while open (a box remade loses it to the body).
    if (
      backstageOpen ||
      !ribbonFocused.current ||
      !element ||
      (focused && focused !== document.body)
    )
      return;
    tabButtons.current[tabs?.findIndex((t) => t.key === tabNow) ?? -1]?.focus();
  });
  // The tab list's keys (WAI-ARIA tabs, automatic activation: the tab focused is the one shown).
  const onTabKeyDown = (event: KeyboardEvent) => {
    if (!tabs || !tab || event.altKey || event.ctrlKey || event.metaKey) return;
    const count = tabs.length;
    // From the tab that has the focus: the selected one, unless the app kept its `tab`.
    const focusedTab = tabButtons.current.indexOf(event.target as HTMLButtonElement);
    const at = focusedTab >= 0 ? focusedTab : tabs.findIndex((t) => t.key === tab.key);
    const right = rightStep(event.currentTarget);
    const moves: Record<string, number> = {
      ArrowRight: (at + right + count) % count,
      ArrowLeft: (at - right + count) % count,
      Home: 0,
      End: count - 1,
    };
    if (event.key === "ArrowDown") {
      // Into the panel (Word's): a collapsed ribbon shows it first.
      event.preventDefault();
      if (panelShown) buttons.current[active]?.focus();
      else {
        focusInto.current = true;
        setFloating(true);
      }
      return;
    }
    const next = tabs[moves[event.key] ?? -1];
    if (!next) return;
    event.preventDefault();
    showTab(next);
    tabButtons.current[tabs.indexOf(next)]?.focus();
  };
  // The panel a key opened over the document takes the focus.
  const focusInto = useRef(false);
  // biome-ignore lint/correctness/useExhaustiveDependencies: only when the panel shows.
  useEffect(() => {
    if (!floating || !focusInto.current) return;
    focusInto.current = false;
    buttons.current[active]?.focus();
  }, [floating]);
  // The panel over the document goes with a press elsewhere (a dialog of the toolbar's is not
  // elsewhere: it comes from the panel).
  useEffect(() => {
    if (!floating) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Element | null;
      if (ribbon.current?.contains(target) || target?.closest?.(".foli-link-dialog")) return;
      setFloating(false);
    };
    document.addEventListener("pointerdown", onPointerDown);
    return () => document.removeEventListener("pointerdown", onPointerDown);
  }, [floating]);
  // Ctrl+F1 collapses or pins the ribbon that has the focus, else the first one mounted.
  const toggleCollapsed = useRef(() => {});
  toggleCollapsed.current = () => setCollapsed(!collapsed);
  const hasRibbon = !!tab;
  const ribbonOwner = useRef<(typeof ribbons)[number] | null>(null);
  useEffect(() => {
    if (!hasRibbon) return;
    const owner = { holds: (node: Node | null) => !!ribbon.current?.contains(node) };
    ribbons.push(owner);
    ribbonOwner.current = owner;
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "F1" || !event.ctrlKey || event.altKey || event.shiftKey || event.metaKey)
        return;
      const focused = document.activeElement;
      if ((ribbons.find((o) => o.holds(focused)) ?? ribbons[0]) !== owner) return;
      event.preventDefault();
      toggleCollapsed.current();
    };
    document.addEventListener("keydown", onKeyDown);
    return () => {
      document.removeEventListener("keydown", onKeyDown);
      ribbons.splice(ribbons.indexOf(owner), 1);
    };
  }, [hasRibbon]);
  // KeyTips: none, the tabs', the shown tab's items' (and its collapsed groups'), or those of the
  // collapsed group open (Word's).
  const [tips, setTips] = useState<null | "tabs" | "items" | "group">(null);
  const withFile = !!backstage;
  // Word's letters are its English names': a translated name gives its own (39.1), as Word's
  // KeyTips in another language follow its names.
  const wordTip = (name: string, tip: string | undefined) =>
    trLabel(name) === name ? tip : undefined;
  const headTips =
    tips && tabs
      ? keyTipsFor([
          ...(withFile ? [{ tip: wordTip("File", "F"), name: tr("File") }] : []),
          ...tabs.map((t) => ({
            tip: t.keyTip ?? wordTip(t.label, TAB_TIPS[t.key]),
            name: trLabel(t.label),
          })),
        ])
      : [];
  const fileTip = withFile ? (headTips[0] ?? "") : "";
  const tabTips = withFile ? headTips.slice(1) : headTips;
  /** The collapsed groups' buttons in the row, by group. */
  const foldedGroups = groups.flatMap((group, g) => (folded(g) ? [g] : []));
  // A collapsed group's letter is one its items leave free: theirs stay as when it is open.
  const allItemTips =
    tips === "items" || tips === "group"
      ? keyTipsFor([
          ...items.map((i) => ({
            tip: wordTip(i.text ?? i.label, i.keyTip),
            name: trLabel(i.text ?? i.label),
            none: i.half === "arrow",
          })),
          ...foldedGroups.map((g) => ({ name: trLabel(groups[g]?.label ?? "") })),
        ])
      : [];
  const itemTips = allItemTips.slice(0, items.length);
  const groupTips = allItemTips.slice(items.length);
  // The first letters typed of a KeyTip of two or three.
  const [typed, setTyped] = useState("");
  // biome-ignore lint/correctness/useExhaustiveDependencies: other letters show.
  useEffect(() => setTyped(""), [tips]);
  /**
   * The item a KeyTip presses: a button in two halves opens its menu, unless it is a toggle
   * (Bullets and Numbering do open theirs, as Word's).
   */
  const pressedByTip = (i: number) =>
    items[i]?.half === "press" &&
    (!items[i]?.pressed || listMenuOf(items[i + 1])) &&
    states[i + 1]?.enabled
      ? i + 1
      : i;
  /** What the keys see, as rendered last. */
  const tipsNow = useRef({
    tips,
    typed,
    pressedByTip,
    backstageOpen,
    fileTip,
    tabTips,
    itemTips,
    groupTips,
    foldedGroups,
    openGroup,
    openFolded,
    groupOf,
    tabs,
    firstInMore,
    moreOpen,
    foldedGroupOf: (i: number): number | null => {
      const g = groupOf(i);
      return folded(g) && openGroup !== g ? g : null;
    },
    disabled,
    collapsed,
  });
  tipsNow.current = {
    tips,
    typed,
    pressedByTip,
    backstageOpen,
    fileTip,
    tabTips,
    itemTips,
    groupTips,
    foldedGroups,
    openGroup,
    openFolded,
    groupOf,
    tabs,
    firstInMore,
    moreOpen,
    foldedGroupOf: (i: number): number | null => {
      const g = groupOf(i);
      return folded(g) && openGroup !== g ? g : null;
    },
    disabled,
    collapsed,
  };
  const showTabNow = useRef(showTab);
  showTabNow.current = showTab;
  const useTips = hasRibbon && keyTips && !hidden;
  useEffect(() => {
    if (!useTips) return;
    // Alt pressed and released with nothing between: armed by its keydown.
    let armed = false;
    const mine = () => {
      const focused = document.activeElement;
      // The ribbon that has the focus, else (the focus in a document) the first one mounted.
      const editable =
        focused === document.body || (focused instanceof HTMLElement && focused.isContentEditable);
      const owner = ribbons.find((o) => o.holds(focused)) ?? (editable ? ribbons[0] : undefined);
      return owner !== undefined && owner === ribbonOwner.current;
    };
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      const now = tipsNow.current;
      // The backstage is modal: no KeyTips for the ribbon behind it.
      if (now.backstageOpen) return;
      if (!now.tips) {
        // Not a held Alt's repeats (an Alt drag of a picture, 44.3, would re-arm it).
        armed =
          event.key === "Alt" &&
          !event.repeat &&
          !event.ctrlKey &&
          !event.metaKey &&
          !event.shiftKey &&
          !now.disabled;
        return;
      }
      armed = false;
      const key = event.key.length === 1 ? event.key.toUpperCase() : event.key;
      const plain = !event.ctrlKey && !event.metaKey && !event.altKey;
      if (key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        // The first letters of one typed: none is, again.
        if (now.typed) {
          setTyped("");
          return;
        }
        // From a collapsed group's letters: the group closes, its button's letter shows again.
        setTips(now.tips === "group" ? "items" : now.tips === "items" ? "tabs" : null);
        return;
      }
      if (!plain || !/^[A-Z0-9]$/.test(key)) {
        // The arrow keys go on in an open group (the focus in it), as Word's; other keys close it.
        keepGroup.current =
          /^(Arrow|Home$|End$)/.test(key) &&
          !!groupBoxes.current[now.openGroup ?? -1]?.contains(document.activeElement);
        setTips(null);
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      const keys = now.typed + key;
      const shown =
        now.tips === "tabs"
          ? [now.fileTip, ...now.tabTips]
          : now.tips === "items"
            ? [...now.groupTips, ...now.itemTips]
            : now.itemTips.filter((_tip, i) => now.groupOf(i) === now.openGroup);
      if (!shown.includes(keys)) {
        if (shown.some((tip) => tip.startsWith(keys))) setTyped(keys);
        return;
      }
      if (now.tips === "tabs") {
        if (keys === now.fileTip) {
          setTips(null);
          setBackstageOpen(true);
          return;
        }
        const t = now.tabs?.[now.tabTips.indexOf(keys)];
        if (!t) return;
        // Its panel shows (over the document when collapsed), also when it already did.
        showTabNow.current(t);
        if (now.collapsed) setFloating(true);
        setTips("items");
        return;
      }
      const fold = now.tips === "items" ? now.foldedGroups[now.groupTips.indexOf(keys)] : undefined;
      if (fold !== undefined) {
        // Open, the focus on its first item (Word's): the arrow keys go on from there.
        now.openFolded(fold);
        setTips("group");
        return;
      }
      const index = now.itemTips.indexOf(keys);
      if (index < 0) return;
      keepGroup.current = true;
      setTips(null);
      pressAtNow.current(now.pressedByTip(index));
    };
    const onKeyUp = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Alt" || !armed) return;
      armed = false;
      if (!mine()) return;
      // Firefox would open its menu bar on this Alt.
      event.preventDefault();
      setTips((current) => (current ? null : "tabs"));
    };
    const off = (event: Event) => {
      armed = false;
      // A press: the group's own handler closes it when outside it (a click in it is a click).
      keepGroup.current = event.type === "pointerdown";
      if (tipsNow.current.tips) setTips(null);
    };
    document.addEventListener("keydown", onKeyDown, true);
    document.addEventListener("keyup", onKeyUp, true);
    // Alt held through a drag (no snapping to the alignment guides, 44.3) is not a KeyTip.
    const dragging = (event: PointerEvent) => {
      if (event.buttons) armed = false;
    };
    document.addEventListener("pointerdown", off, true);
    document.addEventListener("pointermove", dragging, true);
    window.addEventListener("blur", off);
    return () => {
      document.removeEventListener("pointermove", dragging, true);
      setTips(null);
      document.removeEventListener("keydown", onKeyDown, true);
      document.removeEventListener("keyup", onKeyUp, true);
      document.removeEventListener("pointerdown", off, true);
      window.removeEventListener("blur", off);
    };
  }, [useTips]);
  useEffect(() => {
    if (disabled) setTips(null);
  }, [disabled]);
  // The group a KeyTip opened closes when its letters go (Escape, Alt, another key, the window
  // left), unless one of its items was pressed, the arrow keys go on in it, or the pointer decides.
  const keepGroup = useRef(false);
  const tipsBefore = useRef(tips);
  // biome-ignore lint/correctness/useExhaustiveDependencies: on the letters' change only.
  useEffect(() => {
    const was = tipsBefore.current;
    tipsBefore.current = tips;
    const keep = keepGroup.current;
    keepGroup.current = false;
    if (was !== "group" || tips === "group" || keep || openGroup === null) return;
    const box = groupBoxes.current[openGroup];
    if (box?.contains(document.activeElement)) {
      box.querySelector<HTMLElement>(".foli-toolbar-collapse")?.focus();
    }
    setOpenGroup(null);
  }, [tips]);
  // The group whose letters show closed another way (a press, a new width): its tab's letters.
  useEffect(() => {
    if (tips === "group" && openGroup === null) setTips("items");
  }, [tips, openGroup]);
  // The letters over the tabs and items they press (positions read after layout).
  const [badges, setBadges] = useState<{ tip: string; x: number; y: number }[]>([]);
  // biome-ignore lint/correctness/useExhaustiveDependencies: placed again whenever they show.
  useIsomorphicLayoutEffect(() => {
    const root = ribbon.current;
    if (!tips || !root) {
      setBadges((current) => (current.length ? [] : current));
      return;
    }
    const box = root.getBoundingClientRect();
    const place = (element: HTMLElement | null | undefined, tip: string) => {
      const rect = element?.getBoundingClientRect();
      // Not shown (in a closed More panel): no letter to see.
      if (!rect || !tip?.startsWith(typed) || !tip) return [];
      if (rect.width === 0 && rect.height === 0) return [];
      return [{ tip, x: rect.left - box.left + rect.width / 2, y: rect.bottom - box.top }];
    };
    setBadges(
      tips === "tabs"
        ? [
            ...place(fileButton.current, fileTip),
            ...tabTips.flatMap((tip, n) => place(tabButtons.current[n], tip)),
          ]
        : tips === "group"
          ? itemTips.flatMap((tip, i) =>
              groupOf(i) === openGroup ? place(buttons.current[i], tip) : [],
            )
          : [
              ...itemTips.flatMap((tip, i) => place(buttons.current[i], tip)),
              ...groupTips.flatMap((tip, n) =>
                place(
                  groupBoxes.current[foldedGroups[n] as number]?.querySelector<HTMLElement>(
                    ".foli-toolbar-collapse",
                  ),
                  tip,
                ),
              ),
            ],
    );
  }, [tips, typed, tab?.key, floating, items, fit, shrunk, openGroup]);
  // With tabs, a ribbon: the tab list and the selected tab's panel, which holds the toolbar.
  const panel = (bar: ReactNode) =>
    tabs && tab ? (
      // biome-ignore lint/a11y/noStaticElementInteractions: it only notes whether the focus is inside.
      <div
        ref={ribbon}
        lang={lang}
        hidden={hidden || undefined}
        className={[
          "foli-ribbon",
          collapsed && "foli-ribbon-collapsed",
          collapsed && floating && "foli-ribbon-floating",
          className,
        ]
          .filter(Boolean)
          .join(" ")}
        onFocus={() => {
          ribbonFocused.current = true;
        }}
        onBlur={(event) => {
          const to = event.relatedTarget as Element | null;
          // Not fired when the focused element is removed: the flag then stays.
          if (!event.currentTarget.contains(to)) {
            ribbonFocused.current = false;
            // Tabbing out puts the panel over the document away (not into its own dialog).
            if (to && !to.closest(".foli-link-dialog")) setFloating(false);
          }
        }}
        onKeyDown={(event) => {
          if (event.key !== "Escape" || event.defaultPrevented || !floating) return;
          event.preventDefault();
          setFloating(false);
          tabButtons.current[tabs.findIndex((t) => t.key === tab.key)]?.focus();
        }}
      >
        {badges.length > 0 && (
          <div className="foli-keytips" aria-hidden="true">
            {badges.map((b) => (
              <span key={b.tip} className="foli-keytip" style={{ left: b.x, top: b.y }}>
                {b.tip}
              </span>
            ))}
          </div>
        )}
        <div className="foli-ribbon-head">
          {backstage && (
            <button
              ref={fileButton}
              type="button"
              className="foli-ribbon-file"
              aria-haspopup="dialog"
              aria-expanded={backstageOpen}
              onClick={() => setBackstageOpen(true)}
            >
              {tr("File")}
            </button>
          )}
          <div
            role="tablist"
            aria-label={label}
            className="foli-ribbon-tabs"
            onKeyDown={onTabKeyDown}
          >
            {tabs.map((t, n) => (
              <button
                key={t.key}
                ref={(element) => {
                  tabButtons.current[n] = element;
                }}
                type="button"
                role="tab"
                id={`${id}-tab-${n}`}
                className={`foli-ribbon-tab foli-ribbon-tab-${t.key}${t.contextual ? " foli-ribbon-tab-contextual" : ""}`}
                aria-selected={t.key === tab.key}
                aria-controls={`${id}-panel`}
                tabIndex={t.key === tab.key ? 0 : -1}
                // Keep the focus (and the selection) in the document on click.
                onMouseDown={(event) => event.preventDefault()}
                onClick={() => showTab(t, true)}
                onDoubleClick={() => setCollapsed(!collapsed)}
              >
                {trLabel(t.label)}
              </button>
            ))}
          </div>
        </div>
        <div
          role="tabpanel"
          id={`${id}-panel`}
          aria-labelledby={`${id}-tab-${tabs.findIndex((t) => t.key === tab.key)}`}
          className="foli-ribbon-panel"
          hidden={!panelShown}
          // A tab without items has nothing to focus: the panel takes the tab stop.
          tabIndex={items.length ? undefined : 0}
        >
          {bar}
        </div>
        {/* After the panel: Tab goes from the tabs into the toolbar, then here. */}
        <button
          type="button"
          className="foli-ribbon-collapse"
          aria-label={collapsed ? tr("Pin the ribbon") : tr("Collapse the ribbon")}
          title={collapsed ? tr("Pin the ribbon") : tr("Collapse the ribbon")}
          aria-expanded={panelShown}
          aria-controls={`${id}-panel`}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => setCollapsed(!collapsed)}
        >
          {collapsed ? PIN_ICON : COLLAPSE_ICON}
        </button>
        {backstage && backstageOpen && (
          <FoliBackstage
            {...backstage}
            readOnly={
              backstage.readOnly ||
              disabled ||
              commentOnly ||
              closedBy(body.state, "documentProperties") !== null
            }
            editor={body}
            onBack={closeBackstage}
          />
        )}
      </div>
    ) : (
      bar
    );

  const onKeyDown = (event: KeyboardEvent) => {
    // Alt+Left (back) and other shortcuts are the browser's.
    if (event.altKey || event.ctrlKey || event.metaKey) return;
    const count = items.length;
    const right = rightStep(event.currentTarget);
    // From a collapsed group's button (39.6): ArrowDown opens it on its first item; the other
    // arrows go past the group, from the button's place in the row.
    const button = (event.target as Element).closest?.<HTMLElement>(".foli-toolbar-collapse");
    const from = button ? Number(button.dataset.group) : null;
    if (from !== null && event.key === "ArrowDown") {
      event.preventDefault();
      openFolded(from);
      return;
    }
    const step = (delta: number) => {
      const start = from === null ? active : (groupStarts[from] as number);
      const base =
        from === null || delta < 0
          ? start
          : start + (groups[from] as { items: readonly unknown[] }).items.length - 1;
      return (base + delta + count) % count;
    };
    const moves: Record<string, number> = {
      ArrowRight: step(right),
      ArrowLeft: step(-right),
      Home: 0,
      End: count - 1,
    };
    const next = moves[event.key];
    if (next === undefined) {
      // Escape in the More panel closes it, the focus on its button.
      // (Not an Escape a control in it took for itself.)
      if (
        event.key === "Escape" &&
        !event.defaultPrevented &&
        moreOpen &&
        morePanel.current?.contains(event.target as Node)
      ) {
        event.preventDefault();
        setMoreOpen(false);
        setActive(0);
        moreButton.current?.focus();
      }
      // Escape in a collapsed group's panel closes it, the focus on its button.
      const box = openGroup === null ? null : groupBoxes.current[openGroup];
      if (
        event.key === "Escape" &&
        !event.defaultPrevented &&
        box?.contains(event.target as Node)
      ) {
        event.preventDefault();
        setOpenGroup(null);
        setActive(0);
        box.querySelector<HTMLElement>(".foli-toolbar-collapse")?.focus();
      }
      return;
    }
    event.preventDefault();
    setActive(next);
    if (inMore && next >= firstInMore && !moreOpen) {
      // Into the panel: it opens, then the item takes the focus.
      focusNext.current = next;
      setOpenGroup(null);
      setMoreOpen(true);
      return;
    }
    if (inMore && next < firstInMore && moreOpen) setMoreOpen(false);
    // Into a collapsed group: its panel opens, then the item takes the focus (39.6).
    const into = groupOf(next);
    if (folded(into) && openGroup !== into) {
      focusNext.current = next;
      setOpenGroup(into);
      return;
    }
    if (openGroup !== null && into !== openGroup) setOpenGroup(null);
    buttons.current[next]?.focus();
  };
  // `overflow="menu"`: the groups that fit, then More and its panel with the others.
  const overflowed = (nodes: ReactNode[]) => {
    if (!overflowing) return nodes;
    const more = (
      <button
        ref={moreButton}
        type="button"
        className="foli-toolbar-button foli-toolbar-more"
        aria-expanded={moreOpen}
        aria-controls={`${id}-more`}
        // The items in the panel are reached with the arrow keys: this is the pointer's way.
        tabIndex={-1}
        // While it measures: there for its width only. When everything fits: not there, or its
        // width would push the page wider than the window (48.6).
        style={fit === null ? { visibility: "hidden" } : inMore ? undefined : { display: "none" }}
        aria-hidden={inMore && fit !== null ? undefined : true}
        onMouseDown={(event) => event.preventDefault()}
        // Also on a disabled toolbar, whose items stay there to be found.
        onClick={() => setMoreOpen((open) => !open)}
      >
        {tr("More")}
      </button>
    );
    return (
      <>
        {nodes.slice(0, rowGroups)}
        {more}
        {inMore && fit !== null && (
          // biome-ignore lint/a11y/useSemanticElements: a fieldset cannot be a flex row in every browser.
          <div
            ref={morePanel}
            id={`${id}-more`}
            role="group"
            aria-label={tr("More")}
            className="foli-toolbar-more-panel"
            hidden={!moreOpen}
          >
            {nodes.slice(rowGroups)}
          </div>
        )}
      </>
    );
  };

  let index = 0;
  return (
    <MessagesContext.Provider value={messages}>
      <UnitContext.Provider value={unit}>
        <ZoomContext.Provider value={zoom ?? null}>
          <ToolbarContext.Provider value={dialogContext}>
            {panel(
              <div
                role="toolbar"
                aria-label={label}
                lang={lang}
                ref={bar}
                hidden={(hidden && !tabs) || undefined}
                // With tabs, `className` is the ribbon's.
                className={[
                  "foli-toolbar",
                  overflowing && "foli-toolbar-overflow",
                  // Measuring: every group in the row, what does not fit cut off for now.
                  overflowing && fit === null && "foli-toolbar-measuring",
                  !tab && className,
                ]
                  .filter(Boolean)
                  .join(" ")}
                onKeyDown={onKeyDown}
              >
                {overflowed(
                  groups.map((group, g) => {
                    const controls = group.items.map((item) => {
                      const arrow = item.half === "arrow";
                      // The press of a color button in two halves opens nothing.
                      const opens = item.half !== "press" && Boolean(item.colors || item.actions);
                      const i = index++;
                      const state = states[i];
                      const launcher = item === group.launcher;
                      // Small to fit the row; a collapsed group's panel shows it as it is (Word's).
                      const drawn = smallGroups.has(g) && !folded(g) ? undefined : item.size;
                      const large = drawn === "large";
                      const medium = drawn === "medium" && item.icon !== undefined;
                      // Inserting a picture needs the app's upload; editing a selected one does not.
                      // A menu without entries (or colors) cannot open, whatever its `enabled` says.
                      const off =
                        disabled ||
                        !state?.enabled ||
                        (item.dialog === "picture" && state?.value === "insert" && !upload) ||
                        (item.actions !== undefined && actionsOf(item, body).length === 0) ||
                        (item.colors !== undefined &&
                          paletteOf(item.colors, editor.state).length === 0);
                      if (item.render) {
                        return (
                          <CustomItem
                            key={item.key}
                            render={item.render}
                            editor={editor}
                            disabled={off}
                            tabIndex={i === active ? 0 : -1}
                            setRef={(element) => {
                              buttons.current[i] = element;
                            }}
                            onFocus={() => setActive(i)}
                          />
                        );
                      }
                      if (item.select) {
                        const { select } = item;
                        const value = state?.value ?? "";
                        const held = pending?.key === item.key ? pending.value : null;
                        const apply = () => {
                          setPending(null);
                          if (held !== null && held !== value && !off)
                            editor.run(named(item.label, select.pick(held)));
                        };
                        // Read now: the list may come from outside the editor (the state's copy of it
                        // only makes the toolbar render again when it changes with the document).
                        const options = select.options(editor.state);
                        const drawn =
                          select.options === fontOptions && value ? shownIn(value) : value;
                        return (
                          <select
                            key={item.key}
                            ref={(element) => {
                              buttons.current[i] = element;
                            }}
                            className={`foli-toolbar-select foli-toolbar-${item.key}`}
                            aria-label={trLabel(item.label)}
                            title={
                              drawn === value || off
                                ? why(item, trLabel(item.label))
                                : drawn === null
                                  ? tr("{font} is not on this device: shown in another font", {
                                      font: value,
                                    })
                                  : tr("{font} is not on this device: shown in {substitute}", {
                                      font: value,
                                      substitute: drawn,
                                    })
                            }
                            // Still focusable when it cannot apply, like the buttons.
                            aria-disabled={off || undefined}
                            tabIndex={i === active ? 0 : -1}
                            value={held ?? value}
                            onFocus={() => setActive(i)}
                            // Leaving it another way than Tab (a click in the document) drops it: the
                            // selection it was stepped on may be gone.
                            onBlur={() => setPending(null)}
                            onMouseDown={() => {
                              pointer.current = true;
                              stepped.current = false;
                              // Opening the built-in Font box asks for the machine's fonts (a gesture).
                              if (localFonts && select.options === fontOptions)
                                void loadLocalFonts(true);
                            }}
                            onKeyDown={(event) => {
                              pointer.current = false;
                              // Keys that open the list (Alt+Down too), not the arrows that step it: a
                              // prompt taking the focus would drop the stepped value.
                              if (
                                localFonts &&
                                select.options === fontOptions &&
                                (OPEN_KEYS.has(event.key) ||
                                  (event.altKey && event.key === "ArrowDown"))
                              )
                                void loadLocalFonts(true);
                              // Alt+Down opens the list, and on Apple platforms the arrows do: a pick
                              // there is a pick, applied at once.
                              stepped.current =
                                STEP_KEYS.has(event.key) && !event.altKey && !IS_APPLE;
                              if (event.key === "Tab") apply();
                              if (event.key === "Escape" && held !== null) {
                                event.preventDefault();
                                event.stopPropagation();
                                setPending(null);
                              }
                            }}
                            // After the change an open list's Enter makes.
                            onKeyUp={(event) => {
                              if (event.key === "Enter") apply();
                            }}
                            onChange={(event) => {
                              if (off) return;
                              if (stepped.current) {
                                setPending({ key: item.key, value: event.target.value });
                                return;
                              }
                              setPending(null);
                              editor.run(named(item.label, select.pick(event.target.value)));
                              if (pointer.current) onClickCommand?.();
                            }}
                          >
                            {/* Mixed (or nothing to show): a blank entry; a value not offered: itself. */}
                            {value === "" && <option value="" />}
                            {value !== "" && !options.some((o) => o.value === value) && (
                              <option value={value}>
                                {drawn && drawn !== value ? `${value} (${drawn})` : value}
                              </option>
                            )}
                            {options.map((o) => (
                              <option key={o.value} value={o.value}>
                                {item.key === "style"
                                  ? styleName(tr, o.label)
                                  : DATA_BOXES.has(item.key)
                                    ? o.label
                                    : trLabel(o.label)}
                              </option>
                            ))}
                          </select>
                        );
                      }
                      // An arrow without a name of its own: its button's.
                      const name =
                        arrow && item.text === undefined
                          ? tr("{name}, more options", { name: trLabel(item.label) })
                          : trLabel(item.label);
                      const button = (
                        <button
                          key={item.key}
                          ref={(element) => {
                            buttons.current[i] = element;
                          }}
                          type="button"
                          className={`foli-toolbar-button foli-toolbar-${item.key}${arrow ? " foli-toolbar-arrow" : launcher ? " foli-toolbar-launcher" : large ? " foli-toolbar-large" : medium ? " foli-toolbar-medium" : ""}`}
                          // Speech input users say what they see: "H1", "Undo"; symbols get a name.
                          // A large button shows its text, which names it.
                          aria-label={
                            launcher || arrow || (item.icon !== undefined && !large && !medium)
                              ? name
                              : undefined
                          }
                          title={why(item, name)}
                          aria-pressed={item.pressed ? Boolean(state?.pressed) : undefined}
                          aria-haspopup={opens ? "menu" : item.dialog ? "dialog" : undefined}
                          aria-expanded={opens ? menu === item.key : undefined}
                          aria-disabled={off || undefined}
                          tabIndex={i === active ? 0 : -1}
                          // Keep the focus (and the selection) in the document on click.
                          onMouseDown={(event) => event.preventDefault()}
                          onFocus={() => setActive(i)}
                          onClick={(event) => run(i, event)}
                          onKeyDown={(event) => {
                            // ArrowDown opens a menu (the WAI-ARIA menu button pattern), its arrow's
                            // too.
                            const other = item.half === "press" ? items[i + 1] : undefined;
                            if (event.key !== "ArrowDown" || !(opens ? !off : other)) return;
                            if (other && (disabled || !states[i + 1]?.enabled)) return;
                            event.preventDefault();
                            setMenu((other ?? item).key);
                          }}
                        >
                          {/* A letter for an icon (B for bold) is a message too. */}
                          {launcher ? (
                            LAUNCHER_ICON
                          ) : arrow ? (
                            ARROW_ICON
                          ) : large ? (
                            <>
                              {item.icon !== undefined && (
                                <span className="foli-toolbar-large-icon" aria-hidden="true">
                                  {typeof item.icon === "string" ? trLabel(item.icon) : item.icon}
                                </span>
                              )}
                              <span className="foli-toolbar-large-text">
                                {trLabel(item.text ?? item.label)}
                              </span>
                            </>
                          ) : medium ? (
                            <>
                              <span className="foli-toolbar-medium-icon" aria-hidden="true">
                                {typeof item.icon === "string" ? trLabel(item.icon) : item.icon}
                              </span>
                              <span className="foli-toolbar-medium-text">
                                {trLabel(item.text ?? item.label)}
                              </span>
                            </>
                          ) : typeof item.icon === "string" ? (
                            trLabel(item.icon)
                          ) : (
                            (item.icon ?? trLabel(item.text ?? item.label))
                          )}
                          {item.colors && !arrow && (
                            <span
                              className="foli-toolbar-swatch"
                              aria-hidden="true"
                              style={{
                                background:
                                  (item.half ? pressColor(item).color : state?.value) ??
                                  "transparent",
                              }}
                            />
                          )}
                        </button>
                      );
                      if (!opens) return button;
                      if (item.actions) {
                        const actions = actionsOf(item, body);
                        const lists = listMenuOf(item);
                        const onPick = (action: Action, pointer: boolean) => {
                          setMenu(null);
                          const moved = pickAction(item, action, buttons.current[i] ?? null);
                          if (action.dialog) return;
                          if (moved) putAway();
                          else if (pointer) onClickCommand?.();
                          else buttons.current[i]?.focus();
                        };
                        const onClose = (refocus: boolean) => {
                          setMenu(null);
                          if (refocus) buttons.current[i]?.focus();
                        };
                        return (
                          <span key={item.key} className="foli-toolbar-menu">
                            {button}
                            {menu === item.key &&
                              !disabled &&
                              actions.length > 0 &&
                              (lists ? (
                                <ListMenu
                                  kind={lists}
                                  label={name}
                                  actions={actions}
                                  editor={editor}
                                  onPick={onPick}
                                  onClose={onClose}
                                />
                              ) : (
                                <ActionMenu
                                  kind={item.key}
                                  label={name}
                                  actions={actions}
                                  columns={item.columns}
                                  editor={editor}
                                  body={body}
                                  state={editor.state}
                                  onPick={onPick}
                                  onClose={onClose}
                                />
                              ))}
                          </span>
                        );
                      }
                      const options = item.colors && paletteOf(item.colors, editor.state);
                      if (!options || !item.colors) return button;
                      const { pick } = item.colors;
                      return (
                        <span key={item.key} className="foli-toolbar-menu">
                          {button}
                          {menu === item.key && !disabled && (
                            <ColorMenu
                              label={name}
                              options={options}
                              columns={item.colors.columns}
                              current={state?.value ?? null}
                              onPick={(option, pointer) => {
                                editor.run(named(item.label, pick(option.color, option.theme)));
                                picked(item, option);
                                setMenu(null);
                                if (pointer) onClickCommand?.();
                                else buttons.current[i]?.focus();
                              }}
                              onClose={(refocus) => {
                                setMenu(null);
                                if (refocus) buttons.current[i]?.focus();
                              }}
                              onCustom={
                                item.colors.custom
                                  ? (pointer) => {
                                      setMenu(null);
                                      // The entry goes with the menu: its button keeps the focus, also
                                      // when the user leaves the field without choosing.
                                      buttons.current[i]?.focus();
                                      const field = colorFields.current[item.key];
                                      if (!field) return;
                                      customColor.current = {
                                        pointer,
                                        editor,
                                        state: editor.state,
                                      };
                                      // It opens on the color at the selection.
                                      field.value = state?.value ?? "#000000";
                                      try {
                                        field.showPicker();
                                      } catch {
                                        // No `showPicker` (older browsers), or it refused: a click opens it.
                                        field.click();
                                      }
                                    }
                                  : undefined
                              }
                            />
                          )}
                          {item.colors.custom && !disabled && (
                            <ColorField
                              setRef={(element) => {
                                colorFields.current[item.key] = element;
                              }}
                              onPick={(color) => {
                                const opened = customColor.current;
                                // The color is for the selection the field opened on: a click in the
                                // document that closed the field may have moved it since.
                                if (
                                  opened?.editor === editor &&
                                  opened.state.doc === editor.state.doc &&
                                  !opened.state.selection.eq(editor.state.selection)
                                )
                                  editor.dispatch(
                                    editor.state.tr.setSelection(opened.state.selection),
                                  );
                                editor.run(named(item.label, pick(color)));
                                picked(item, { color });
                                if (opened?.pointer) onClickCommand?.();
                              }}
                            />
                          )}
                        </span>
                      );
                    });
                    // A button in two halves: drawn as one.
                    const drawn: ReactNode[] = [];
                    for (const [n, item] of group.items.entries()) {
                      if (item.half !== "arrow") {
                        drawn.push(controls[n]);
                        continue;
                      }
                      const press = group.items[n - 1] as Item;
                      const large = press.size === "large" && !(smallGroups.has(g) && !folded(g));
                      drawn[drawn.length - 1] = (
                        <span
                          key={press.key}
                          className={`foli-toolbar-split${large ? " foli-toolbar-split-large" : ""}`}
                        >
                          {controls[n - 1]}
                          {controls[n]}
                        </span>
                      );
                    }
                    // Word's two-row groups: the items before `wrapBefore`, then the rest (the
                    // launcher stays last, in the caption's corner).
                    const wrap = group.items
                      .filter((item) => item.half !== "arrow")
                      .findIndex((item) => item.key === group.wrapBefore);
                    const rows = (row: ReactNode[]) =>
                      wrap > 0 ? (
                        <>
                          <div className="foli-toolbar-row">{row.slice(0, wrap)}</div>
                          <div className="foli-toolbar-row">{row.slice(wrap)}</div>
                        </>
                      ) : (
                        row
                      );
                    const box =
                      group.label === undefined ? (
                        drawn
                      ) : group.launcher ? (
                        // biome-ignore lint/a11y/useSemanticElements: a fieldset cannot be a flex row in every browser.
                        <div
                          role="group"
                          aria-label={trLabel(group.label)}
                          className="foli-toolbar-group"
                        >
                          <div
                            className={`foli-toolbar-group-items${wrap > 0 ? " foli-toolbar-group-rows" : ""}`}
                          >
                            {rows(drawn.slice(0, -1))}
                          </div>
                          <div className="foli-toolbar-group-foot">
                            <div className="foli-toolbar-group-label" aria-hidden="true">
                              {trLabel(group.label)}
                            </div>
                            {drawn.at(-1)}
                          </div>
                        </div>
                      ) : (
                        // biome-ignore lint/a11y/useSemanticElements: a fieldset cannot be a flex row in every browser.
                        <div
                          role="group"
                          aria-label={trLabel(group.label)}
                          className="foli-toolbar-group"
                        >
                          <div
                            className={`foli-toolbar-group-items${wrap > 0 ? " foli-toolbar-group-rows" : ""}`}
                          >
                            {rows(drawn)}
                          </div>
                          <div className="foli-toolbar-group-label" aria-hidden="true">
                            {trLabel(group.label)}
                          </div>
                        </div>
                      );
                    // Word's collapsed group (39.6): one button, the group's icon and caption, that
                    // opens the group under it. Its items stay mounted in the closed panel (the
                    // arrow keys open it on the way, as More's).
                    const icon = group.items.find(
                      (item) => item !== group.launcher && item.icon !== undefined,
                    )?.icon;
                    return (
                      <Fragment key={group.items[0]?.key}>
                        {g > 0 && (
                          <hr className="foli-toolbar-separator" aria-orientation="vertical" />
                        )}
                        {folded(g) && group.label !== undefined ? (
                          <div
                            ref={(element) => {
                              groupBoxes.current[g] = element;
                            }}
                            className="foli-toolbar-collapsed"
                          >
                            <button
                              type="button"
                              className="foli-toolbar-button foli-toolbar-large foli-toolbar-collapse"
                              aria-expanded={openGroup === g}
                              aria-controls={`${id}-group-${g}`}
                              data-group={g}
                              // The items are reached with the arrow keys: this is the pointer's way
                              // (and the focus's after Escape in the group). The toolbar's tab stop
                              // when every group in the row is folded: no item shows.
                              tabIndex={!reachable(active) && groupOf(active) === g ? 0 : -1}
                              onMouseDown={(event) => event.preventDefault()}
                              onClick={(event) => {
                                // Enter or Space: open, the focus on its first item (Word's).
                                if (event.detail === 0 && openGroup !== g) openFolded(g);
                                else setOpenGroup((open) => (open === g ? null : g));
                              }}
                            >
                              {icon !== undefined && (
                                <span className="foli-toolbar-large-icon" aria-hidden="true">
                                  {typeof icon === "string" ? trLabel(icon) : icon}
                                </span>
                              )}
                              <span className="foli-toolbar-large-text">
                                {trLabel(group.label)}
                              </span>
                            </button>
                            <div
                              id={`${id}-group-${g}`}
                              className="foli-toolbar-collapsed-panel"
                              hidden={openGroup !== g}
                            >
                              {box}
                            </div>
                          </div>
                        ) : (
                          box
                        )}
                      </Fragment>
                    );
                  }),
                )}
              </div>,
            )}
            {appDialog &&
              typeof appDialogItem?.dialog === "function" &&
              !disabled &&
              !builtInDialog && (
                <AppDialog
                  // Each item's dialog is its own component: its hooks are not another dialog's.
                  key={appDialogItem.key}
                  label={trLabel(appDialogItem.label)}
                  name={appDialogItem.key}
                  content={appDialogItem.dialog}
                  editor={editor}
                  close={(applied) => {
                    setAppDialog(null);
                    // Its button as it is now: the items may have changed while it was open.
                    closed(
                      applied,
                      buttons.current[
                        shown.current.findIndex((item) => item.key === appDialogItem.key)
                      ],
                    );
                  }}
                />
              )}
            {pictureDialog && !disabled && (
              <PictureDialog
                editor={editor}
                pos={pictureDialog.pos}
                upload={upload}
                onClose={(done) => {
                  const { restore } = pictureDialog;
                  setPictureDialog(null);
                  closed(done, restore);
                }}
              />
            )}
            {setupDialog && !disabled && (
              <DialogCard anchor={setupDialog.restore} onDismiss={() => setSetupDialog(null)}>
                <PageSetupDialog
                  editor={editor}
                  unit={unit}
                  onClose={(applied) => {
                    const { restore } = setupDialog;
                    setSetupDialog(null);
                    closed(applied, restore);
                  }}
                />
              </DialogCard>
            )}
            {wordDialog?.name === "paragraph" && !disabled && (
              <DialogCard anchor={wordDialog.restore} onDismiss={() => setWordDialog(null)}>
                <ParagraphDialog
                  editor={editor}
                  unit={unit}
                  onClose={(applied) => {
                    const { restore } = wordDialog;
                    setWordDialog(null);
                    closed(applied, restore);
                  }}
                  onTabs={() =>
                    // After this dialog's changes: the Tabs dialog, for the same focus.
                    setWordDialog({
                      ...wordDialog,
                      name: "tabs",
                      selection: editor.state.selection,
                    })
                  }
                />
              </DialogCard>
            )}
            {wordDialog?.name === "tabs" && !disabled && (
              <TabsDialog
                editor={editor}
                unit={unit}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "pageBorders" && !disabled && (
              <PageBordersDialog
                editor={editor}
                colors={plainColors(editor.state)}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {(wordDialog?.name === "layout" ||
              wordDialog?.name === "layoutWrapping" ||
              wordDialog?.name === "layoutSize") &&
              !disabled && (
                <DialogCard anchor={wordDialog.restore} onDismiss={() => setWordDialog(null)}>
                  <LayoutDialog
                    editor={editor}
                    unit={unit}
                    initialTab={
                      wordDialog.name === "layout"
                        ? "position"
                        : wordDialog.name === "layoutSize"
                          ? "size"
                          : "wrapping"
                    }
                    onClose={(applied) => {
                      const { restore } = wordDialog;
                      setWordDialog(null);
                      closed(applied, restore);
                    }}
                  />
                </DialogCard>
              )}
            {wordDialog?.name === "symbol" && !disabled && (
              <SymbolDialog
                editor={editor}
                fonts={fontOptions(editor.state).map((option) => option.value)}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "equation" && !disabled && (
              <EquationDialog
                editor={editor}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "caption" && !disabled && (
              <CaptionDialog
                editor={editor}
                layout={() => editor.storyView?.fieldLayout ?? null}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "tableOfFigures" && !disabled && (
              <TableOfFiguresDialog
                editor={editor}
                onInsert={(options) => {
                  const view = editor.storyView;
                  const done = editor.run(
                    named(
                      "Table of Figures",
                      insertTableOfFigures({ ...options, layout: view?.fieldLayout ?? null }),
                    ),
                  );
                  // Its own lines moved the captions: their page numbers follow, in the same step.
                  const only = {
                    only: (field: Field) => field.parent?.name === "TOC",
                    continues: true,
                  };
                  if (done) view ? view.updateFields(only, editor) : updateFields(editor, only);
                  return done;
                }}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "shortcuts" && (
              <ShortcutsDialog
                editor={editor}
                onClose={() => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(false, restore);
                }}
              />
            )}
            {wordDialog?.name === "clipboard" && !disabled && (
              <ClipboardDialog
                onClose={() => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(false, restore);
                }}
              />
            )}
            {wordDialog?.name === "pasteSpecial" && !disabled && (
              <PasteSpecialDialog
                body={body}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "style" && !disabled && (
              <StyleDialog
                // Asked for another style, it starts again.
                key={wordDialog.style ?? ""}
                editor={editor}
                style={wordDialog.style ?? null}
                unit={unit}
                lists={dialogLists(editor.state)}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog && isListDialog(wordDialog.name) && !disabled && listDialog(wordDialog)}
            {wordDialog?.name === "language" && !disabled && (
              <LanguageDialog
                editor={editor}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "dateTime" && !disabled && (
              <DateTimeDialog
                editor={editor}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "chartData" && !disabled && (
              <ChartDataDialog
                editor={editor}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog && isTableDialog(wordDialog.name) && !disabled && (
              <TableLayoutDialog
                key={wordDialog.name}
                name={wordDialog.name}
                editor={editor}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "tableOptions" && !disabled && (
              <TableOptionsDialog
                editor={editor}
                unit={unit}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "tableProperties" && !disabled && (
              <TablePropertiesDialog
                editor={editor}
                unit={unit}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog && isThemeDialog(wordDialog.name) && !disabled && themeDialog(wordDialog)}
            {wordDialog?.name === "lineNumbers" && !disabled && (
              <LineNumbersDialog
                editor={editor}
                unit={unit}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "bordersShading" && !disabled && (
              <BordersShadingDialog
                editor={editor}
                colors={plainColors(editor.state)}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "watermark" && !disabled && (
              <WatermarkDialog
                editor={editor}
                fonts={fontOptions(editor.state).map((option) => option.value)}
                colors={plainColors(editor.state)}
                upload={upload ?? undefined}
                onClose={(applied) => {
                  const { restore } = wordDialog;
                  setWordDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {wordDialog?.name === "font" && !disabled && (
              <DialogCard anchor={wordDialog.restore} onDismiss={() => setWordDialog(null)}>
                <FontDialog
                  editor={editor}
                  {...dialogLists(editor.state)}
                  onClose={(applied) => {
                    const { restore } = wordDialog;
                    setWordDialog(null);
                    closed(applied, restore);
                  }}
                />
              </DialogCard>
            )}
            {referenceDialog && !disabled && (
              <CrossReferenceDialog
                editor={editor}
                layout={() => body.storyView?.fieldLayout ?? null}
                onClose={(inserted) => {
                  const { restore } = referenceDialog;
                  setReferenceDialog(null);
                  closed(inserted, restore);
                }}
              />
            )}
            {columnDialog && !disabled && (
              <ColumnWidthDialog
                editor={editor}
                unit={unit}
                onClose={(applied) => {
                  const { restore } = columnDialog;
                  setColumnDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {noteDialog && !disabled && (
              <DialogCard anchor={noteDialog.restore} onDismiss={() => setNoteDialog(null)}>
                <NoteOptionsDialog
                  editor={body}
                  onClose={(applied) => {
                    const { restore } = noteDialog;
                    setNoteDialog(null);
                    closed(applied, restore);
                  }}
                />
              </DialogCard>
            )}
            {controlDialog && !disabled && (
              <ControlDialog
                editor={editor}
                onClose={(applied) => {
                  const { restore } = controlDialog;
                  setControlDialog(null);
                  closed(applied, restore);
                }}
              />
            )}
            {tableDialog && !disabled && (
              <InsertTableDialog
                editor={editor}
                request={tableDialog.request}
                onClose={(inserted) => {
                  const { restore } = tableDialog;
                  setTableDialog(null);
                  closed(inserted, restore);
                }}
              />
            )}
            {dialog && !disabled && (
              <LinkDialog
                editor={editor}
                href={dialog.href}
                request={dialog.request}
                onClose={closeDialog}
              />
            )}
          </ToolbarContext.Provider>
        </ZoomContext.Provider>
      </UnitContext.Provider>
    </MessagesContext.Provider>
  );
}

/** An app's own control: a component, so that its `render` may use hooks. */
function CustomItem({
  render,
  setRef,
  ...props
}: Omit<ToolbarCustomProps, "ref"> & {
  render: ToolbarCustom["render"];
  setRef: ToolbarCustomProps["ref"];
}) {
  return <>{render({ ...props, ref: setRef })}</>;
}

/** An app's dialog: the focus goes into it on open; Escape closes it. */
function AppDialog({
  label,
  name,
  content,
  editor,
  close,
}: {
  label: string;
  name: string;
  content: (props: ToolbarDialogProps) => ReactNode;
  editor: Editor;
  close: ToolbarDialogProps["close"];
}) {
  const box = useRef<HTMLDivElement>(null);
  // A `close` kept by the app (called after an await) does nothing once this dialog is gone.
  const open = useRef(true);
  useEffect(() => {
    open.current = true;
    const element = box.current;
    // Its first field or button, else the dialog itself (Escape works from there).
    if (element && !element.contains(document.activeElement))
      (
        element.querySelector<HTMLElement>(
          'input, select, textarea, button, [tabindex]:not([tabindex="-1"])',
        ) ?? element
      ).focus();
    return () => {
      open.current = false;
    };
  }, []);
  const closeOnce: typeof close = (applied) => {
    if (!open.current) return;
    open.current = false;
    close(applied);
  };
  return (
    <div
      ref={box}
      role="dialog"
      aria-label={label}
      tabIndex={-1}
      className={`foli-link-dialog foli-toolbar-dialog foli-toolbar-${name}-dialog`}
      onKeyDown={(event) => {
        // An Escape the content took (its own pop-up) is not the dialog's.
        if (event.key !== "Escape" || event.defaultPrevented) return;
        event.preventDefault();
        closeOnce(false);
      }}
    >
      {content({ editor, close: closeOnce })}
    </div>
  );
}

/** A color menu's palette for `state`. */
const paletteOf = (colors: ToolbarColorMenu["colors"], state: EditorState) =>
  typeof colors.options === "function" ? colors.options(state) : colors.options;

/**
 * A color menu (WAI-ARIA menu with radio items): the current color checked and focused on
 * open; arrow keys, Home and End move (in a grid, Left and Right along a row, Up and Down along
 * a column); Enter or Space (or a click) picks; Escape closes it back to its button, Tab closes
 * it and moves on; leaving it (a click elsewhere) closes it.
 */
function ColorMenu({
  label,
  options,
  columns,
  current,
  onPick,
  onClose,
  onCustom,
}: {
  label: string;
  options: readonly ToolbarColor[];
  /** With it, the colors are swatches in a grid this wide, under the null entries. */
  columns?: number | undefined;
  current: string | null;
  onPick: (option: ToolbarColor, pointer: boolean) => void;
  onClose: (refocus: boolean) => void;
  /** With it, a last entry that asks for any color. */
  onCustom?: ((pointer: boolean) => void) | undefined;
}) {
  const t = useT();
  const items = useRef<(HTMLButtonElement | null)[]>([]);
  const menu = useMenuInWindow();
  // One entry checked, also when two swatches have the same color.
  const exact = options.findIndex((option) => option.color === current);
  const checked =
    exact < 0 ? options.findIndex((option) => sameColor(option.color, current)) : exact;
  const grid = columns !== undefined && columns > 0;
  const rows = options.flatMap((option, i) => (grid && option.color === null ? [i] : []));
  const swatches = options.flatMap((option, i) => (grid && option.color === null ? [] : [i]));
  // The entries in the order shown: the rows, the swatches, "More colors…".
  const order = [...rows, ...swatches, ...(onCustom ? [options.length] : [])];
  // biome-ignore lint/correctness/useExhaustiveDependencies: focus once, on open.
  useEffect(() => {
    items.current[checked >= 0 ? checked : (order[0] ?? 0)]?.focus();
  }, []);

  const nameOf = (option: ToolbarColor) => {
    const name = t(option.name as ToolbarMessage);
    if (option.shade === undefined) return name;
    const percent = Math.abs(option.shade);
    return `${name}, ${option.shade > 0 ? t("Lighter {percent}%", { percent }) : t("Darker {percent}%", { percent })}`;
  };

  const onKeyDown = (event: KeyboardEvent) => {
    const count = order.length;
    const at = order.indexOf(items.current.indexOf(event.target as HTMLButtonElement));
    const step = (by: number) => (at + by + count) % count;
    const first = rows.length;
    const end = rows.length + swatches.length;
    const inGrid = grid && at >= first && at < end;
    // Up and Down in the grid: the swatch above or below, or out of the grid at its edge.
    const vertical = (by: number) => {
      const to = at + by;
      if (to >= first && to < end) return to;
      if (to >= end) return end % count;
      return first > 0 ? first - 1 : count - 1;
    };
    const moves: Record<string, number | undefined> = {
      ArrowDown: inGrid ? vertical(columns as number) : step(1),
      ArrowUp: inGrid ? vertical(-(columns as number)) : step(-1),
      ArrowRight: inGrid ? step(1) : undefined,
      ArrowLeft: inGrid ? step(-1) : undefined,
      Home: 0,
      End: count - 1,
    };
    const next = moves[event.key];
    // The toolbar's own arrow keys must not see these.
    event.stopPropagation();
    if (next !== undefined) {
      event.preventDefault();
      items.current[order[next] as number]?.focus();
    } else if (event.key === "Escape") {
      event.preventDefault();
      onClose(true);
    } else if (event.key === "Tab") {
      // Back to the button, then the browser's Tab moves on from it (out of the toolbar).
      onClose(true);
    }
  };

  const entry = (i: number) => {
    const option = options[i] as ToolbarColor;
    const name = nameOf(option);
    const cell = grid && option.color !== null;
    return (
      <button
        key={i}
        ref={(element) => {
          items.current[i] = element;
        }}
        type="button"
        role="menuitemradio"
        aria-checked={i === checked}
        aria-label={cell ? name : undefined}
        title={cell ? name : undefined}
        tabIndex={-1}
        className={cell ? "foli-menu-cell" : "foli-menu-item"}
        onMouseDown={(event) => event.preventDefault()}
        onClick={(event) => onPick(option, event.detail > 0)}
      >
        <span
          className="foli-menu-swatch"
          aria-hidden="true"
          style={{ background: option.color ?? "transparent" }}
        />
        {!cell && name}
      </button>
    );
  };

  return (
    <div
      role="menu"
      aria-label={label}
      ref={menu}
      className="foli-menu"
      onKeyDown={onKeyDown}
      onBlur={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) onClose(false);
      }}
    >
      {grid ? (
        <>
          {rows.map(entry)}
          <div
            role="none"
            className="foli-menu-grid"
            style={{ gridTemplateColumns: `repeat(${columns}, auto)` }}
          >
            {swatches.map(entry)}
          </div>
        </>
      ) : (
        swatches.map(entry)
      )}
      {onCustom && (
        <button
          ref={(element) => {
            items.current[options.length] = element;
          }}
          type="button"
          role="menuitem"
          aria-haspopup="dialog"
          tabIndex={-1}
          className="foli-menu-item foli-menu-custom"
          onMouseDown={(event) => event.preventDefault()}
          onClick={(event) => onCustom(event.detail > 0)}
        >
          {t("More colors…")}
        </button>
      )}
    </div>
  );
}

/**
 * The browser's color field behind a color menu's "More colors…": not shown (the entry opens
 * it), and heard on `change` (the color chosen), not while the user is still choosing.
 */
function ColorField({
  setRef,
  onPick,
}: {
  setRef: (element: HTMLInputElement | null) => void;
  onPick: (color: string) => void;
}) {
  const field = useRef<HTMLInputElement | null>(null);
  const pick = useRef(onPick);
  pick.current = onPick;
  useEffect(() => {
    const element = field.current;
    if (!element) return;
    const onChange = () => pick.current(element.value.toLowerCase());
    element.addEventListener("change", onChange);
    return () => element.removeEventListener("change", onChange);
  }, []);
  return (
    <input
      ref={(element) => {
        field.current = element;
        setRef(element);
      }}
      type="color"
      className="foli-toolbar-color-input"
      // Only its picker is for people: the entry in the menu is what they find and use.
      aria-hidden="true"
      tabIndex={-1}
      defaultValue="#000000"
    />
  );
}

/**
 * The link dialog: a URL field (prefilled with the link at the selection), Apply, Remove link
 * (for an existing link) and Cancel; Escape cancels. An unsafe or invalid URL is not applied:
 * the field is marked invalid and the message is announced.
 */
function LinkDialog({
  editor,
  href,
  request,
  onClose,
}: {
  editor: Editor;
  href: string;
  /** Counts the open requests: each one focuses the field. */
  request: number;
  onClose: () => void;
}) {
  const t = useT();
  const [value, setValue] = useState(href);
  const [invalid, setInvalid] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  const id = useId();

  // biome-ignore lint/correctness/useExhaustiveDependencies: each request focuses the field again.
  useEffect(() => {
    input.current?.focus();
    input.current?.select();
  }, [request]);

  const apply = (event: FormEvent) => {
    event.preventDefault();
    // The same link again changes nothing (the command does not apply): that is not an error.
    const normalized = normalizeHref(value);
    const unchanged = isSafeHref(normalized) && linkAt(editor.state) === normalized;
    if (unchanged || editor.run(named("Link", setLink(value)))) onClose();
    else {
      setInvalid(true);
      input.current?.focus();
    }
  };
  const remove = () => {
    editor.run(named("Remove link", removeLink));
    onClose();
  };

  return (
    <div
      role="dialog"
      aria-label={href ? t("Edit link") : t("Add link")}
      className="foli-link-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose();
      }}
    >
      <form onSubmit={apply} noValidate>
        <label htmlFor={`${id}-url`}>{t("URL")}</label>
        <input
          ref={input}
          id={`${id}-url`}
          type="text"
          inputMode="url"
          autoComplete="off"
          spellCheck={false}
          value={value}
          aria-invalid={invalid || undefined}
          aria-describedby={invalid ? `${id}-error` : undefined}
          onChange={(event) => {
            setValue(event.target.value);
            setInvalid(false);
          }}
        />
        <button type="submit">{t("Apply")}</button>
        {href && (
          <button type="button" onClick={remove}>
            {t("Remove link")}
          </button>
        )}
        <button type="button" onClick={onClose}>
          {t("Cancel")}
        </button>
        {invalid && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {t("Enter a web or email address, or a link starting with http, https, mailto or tel.")}
          </p>
        )}
      </form>
    </div>
  );
}

/**
 * An action menu (WAI-ARIA menu: menuitems, a menuitemcheckbox for a toggle): the first item
 * focused on open; arrow keys, Home and End move; Enter or Space (or a click) runs an item;
 * Escape closes it back to its button, Tab closes it and moves on; leaving it closes it. An item
 * that cannot apply here is `aria-disabled` (still focusable, as in the toolbar).
 */
function ActionMenu({
  kind,
  label,
  actions,
  columns,
  editor,
  body,
  state,
  onPick,
  onClose,
}: {
  /** Its item's key, for its class. */
  kind: string;
  label: string;
  actions: readonly Action[];
  /** Its leading single-character entries as a grid this wide (the symbols), the arrows moving in it. */
  columns?: number | undefined;
  /** For `checked`, with `state`. */
  editor: Editor;
  /** The body's editor: its pages show what an entry would do. */
  body: Editor;
  state: EditorState;
  onPick: (action: Action, pointer: boolean) => void;
  onClose: (refocus: boolean) => void;
}) {
  const t = useT();
  const preview = usePreview(body);
  /** The pointer or the keys rest on entry `i`: the pages show it, or nothing more. */
  const rest = (i: number) => {
    const action = actions[i];
    if (actions.some((a) => a.previews))
      preview(action?.previews && enabled[i] ? action.command : null);
  };
  const items = useRef<(HTMLButtonElement | null)[]>([]);
  const menu = useMenuInWindow();
  // The grid square under the pointer or focus (the table picker lights the squares up to it).
  const [hot, setHot] = useState<{ rows: number; columns: number } | null>(null);
  // Dry runs, once per opening (not after every transaction); the table picker's squares
  // share one (they apply in the same places).
  // biome-ignore lint/correctness/useExhaustiveDependencies: the actions are a constant list.
  const enabled = useMemo(() => {
    const square = actions.find((action) => action.grid);
    const grid = square ? square.command(state) : false;
    return actions.map((action) => (action.grid ? grid : action.command(state)));
  }, [state]);
  // biome-ignore lint/correctness/useExhaustiveDependencies: focus once, on open.
  useEffect(() => {
    items.current[0]?.focus();
  }, []);

  let cells = 0;
  if (columns)
    while (
      cells < actions.length &&
      (actions[cells]?.grid || [...(actions[cells]?.label ?? "")].length === 1)
    )
      cells++;
  const picker = cells > 0 && actions[0]?.grid !== undefined;
  const onKeyDown = (event: KeyboardEvent) => {
    const count = actions.length;
    const at = items.current.indexOf(event.target as HTMLButtonElement);
    const moves: Record<string, number> = {
      ArrowDown: (at + 1) % count,
      ArrowUp: (at - 1 + count) % count,
      Home: 0,
      End: count - 1,
    };
    if (columns && at < cells) {
      moves.ArrowRight = Math.min(cells - 1, at + 1);
      moves.ArrowLeft = Math.max(0, at - 1);
      moves.ArrowDown = Math.min(at + columns, cells) % count;
      if (at >= columns) moves.ArrowUp = at - columns;
      if (picker) {
        // Word's size picker stops at its edges: no wrapping to the next or last row.
        const start = at - (at % columns);
        moves.ArrowRight = Math.min(start + columns - 1, cells - 1, at + 1);
        moves.ArrowLeft = Math.max(start, at - 1);
        if (at < columns) moves.ArrowUp = at;
      }
    } else if (columns && at === cells) moves.ArrowUp = Math.max(0, cells - 1);
    const next = moves[event.key];
    event.stopPropagation();
    if (next !== undefined) {
      event.preventDefault();
      items.current[next]?.focus();
      rest(next);
    } else if (event.key === "Escape") {
      event.preventDefault();
      onClose(true);
    } else if (event.key === "Tab") onClose(true);
  };

  return (
    <div
      role="menu"
      aria-label={label}
      ref={menu}
      className={`foli-menu foli-menu-of-${kind}`}
      onKeyDown={onKeyDown}
      onBlur={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) onClose(false);
      }}
      onMouseLeave={() => rest(-1)}
    >
      {(cells ? [actions.slice(0, cells), actions.slice(cells)] : [actions]).map((part, p) => {
        const entries = part.map((action, j) => {
          const i = p ? cells + j : j;
          const props = {
            ref: (element: HTMLButtonElement | null) => {
              items.current[i] = element;
            },
            type: "button" as const,
            "aria-disabled": enabled[i] ? undefined : true,
            tabIndex: -1,
            className: "foli-menu-item",
            ...(action.font
              ? {
                  style: { fontFamily: `"${action.font}"` },
                  title: action.font,
                  "aria-label": `${action.label} ${action.font}`,
                }
              : {}),
            onMouseDown: (event: MouseEvent) => event.preventDefault(),
            onClick: (event: MouseEvent) => {
              if (enabled[i]) onPick(action, event.detail > 0);
            },
            onFocus: () => setHot(action.grid ?? null),
            onMouseEnter: () => rest(i),
          };
          const { grid } = action;
          if (grid) {
            const lit = hot && grid.rows <= hot.rows && grid.columns <= hot.columns;
            return (
              <button
                key={action.key}
                {...props}
                role="menuitem"
                className={`foli-menu-cell foli-table-square${lit ? " foli-table-square-on" : ""}`}
                aria-label={t(action.label as ToolbarMessage, grid)}
                // The pointer moves the focus: what is lit is what Enter inserts.
                onMouseEnter={(event: MouseEvent<HTMLButtonElement>) => event.currentTarget.focus()}
                // A press, or a drag over the grid, inserts where the button is let go (Word's).
                onMouseUp={(event: MouseEvent) => {
                  if (event.button === 0 && enabled[i]) onPick(action, true);
                }}
                onClick={(event: MouseEvent) => {
                  if (event.detail === 0 && enabled[i]) onPick(action, false);
                }}
              />
            );
          }
          // A part's heading (Light Variations) over its first entry; each entry's name says it.
          const heading = action.heading && t(action.heading as ToolbarMessage);
          const named = heading
            ? { "aria-label": `${t(action.label as ToolbarMessage)}, ${heading}` }
            : {};
          const label = action.verbatim ? action.label : t(action.label as ToolbarMessage);
          const button = action.checked ? (
            <button
              key={action.key}
              {...props}
              {...named}
              role="menuitemcheckbox"
              aria-checked={action.checked(state, editor)}
            >
              {label}
              {action.sample && " "}
              {action.sample?.(body.state)}
            </button>
          ) : (
            <button key={action.key} {...props} {...named} role="menuitem">
              {label}
              {action.sample && " "}
              {action.sample?.(body.state)}
            </button>
          );
          return heading && part[j - 1]?.heading !== action.heading ? (
            <Fragment key={action.key}>
              <div className="foli-menu-heading" aria-hidden="true">
                {heading}
              </div>
              {button}
            </Fragment>
          ) : (
            button
          );
        });
        return cells && !p ? (
          <Fragment key="grid">
            {picker && (
              // Word's caption over its grid: the size the squares lit up give. Each square's
              // name says it too.
              <div className="foli-table-picker-caption" aria-hidden="true">
                {hot ? t("{columns}x{rows} Table", hot) : t("Insert Table")}
              </div>
            )}
            <div
              role="none"
              className="foli-menu-grid"
              style={{ gridTemplateColumns: `repeat(${columns}, auto)` }}
            >
              {entries}
            </div>
          </Fragment>
        ) : (
          entries
        );
      })}
    </div>
  );
}

/** Word's limits for a new table. */
const MAX_TABLE_ROWS = 1000;
const MAX_TABLE_COLUMNS = 63;

/**
 * The insert table dialog: rows and columns (whole numbers within Word's limits; an invalid one
 * is marked and announced), Insert and Cancel; Escape cancels.
 */
function InsertTableDialog({
  editor,
  request,
  onClose,
}: {
  editor: Editor;
  /** Counts the open requests: each one focuses the first field. */
  request: number;
  /** `inserted`: a table was inserted (the focus may go to the document). */
  onClose: (inserted: boolean) => void;
}) {
  const t = useT();
  const [rows, setRows] = useState("2");
  const [columns, setColumns] = useState("3");
  // What is wrong: a field out of range, or the place (the caret is not in a paragraph).
  const [error, setError] = useState<"rows" | "columns" | "place" | null>(null);
  const rowsField = useRef<HTMLInputElement>(null);
  const columnsField = useRef<HTMLInputElement>(null);
  const id = useId();
  // biome-ignore lint/correctness/useExhaustiveDependencies: each request focuses the field again.
  useEffect(() => {
    rowsField.current?.focus();
    rowsField.current?.select();
  }, [request]);

  const parse = (value: string, max: number) => {
    const n = Number(value);
    return Number.isInteger(n) && n >= 1 && n <= max ? n : null;
  };
  const insert = (event: FormEvent) => {
    event.preventDefault();
    const r = parse(rows, MAX_TABLE_ROWS);
    const c = parse(columns, MAX_TABLE_COLUMNS);
    const wrong = r === null ? "rows" : c === null ? "columns" : null;
    if (!wrong && editor.run(named("Insert table", insertTable(r as number, c as number)))) {
      onClose(true);
      return;
    }
    setError(wrong ?? "place");
    (wrong === "columns" ? columnsField : rowsField).current?.focus();
  };
  const messages = {
    rows: t("Enter a number of rows from 1 to {max}.", { max: MAX_TABLE_ROWS }),
    columns: t("Enter a number of columns from 1 to {max}.", { max: MAX_TABLE_COLUMNS }),
    place: t("A table cannot be inserted here: put the caret in a paragraph."),
  };
  const field = (
    name: "rows" | "columns",
    label: string,
    value: string,
    set: (value: string) => void,
    max: number,
    ref: typeof rowsField,
  ) => (
    <>
      <label htmlFor={`${id}-${name}`}>{label}</label>
      <input
        ref={ref}
        id={`${id}-${name}`}
        type="number"
        min={1}
        max={max}
        step={1}
        value={value}
        aria-invalid={error === name || undefined}
        aria-describedby={error === name ? `${id}-error` : undefined}
        onChange={(event) => {
          set(event.target.value);
          setError(null);
        }}
      />
    </>
  );

  return (
    <div
      role="dialog"
      aria-label={t("Insert table")}
      className="foli-link-dialog foli-table-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={insert} noValidate>
        {field("rows", t("Rows"), rows, setRows, MAX_TABLE_ROWS, rowsField)}
        {field("columns", t("Columns"), columns, setColumns, MAX_TABLE_COLUMNS, columnsField)}
        <button type="submit">{t("Insert")}</button>
        <button type="button" onClick={() => onClose(false)}>
          {t("Cancel")}
        </button>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {messages[error]}
          </p>
        )}
      </form>
    </div>
  );
}

/**
 * The cross-reference dialog: what to refer to (the document's bookmarks and headings), what to
 * show of it, whether it links there; Insert and Cancel; Escape cancels.
 */
function CrossReferenceDialog({
  editor,
  layout,
  onClose,
}: {
  editor: Editor;
  layout: () => FieldLayout | null;
  onClose: (inserted: boolean) => void;
}) {
  const t = useT();
  const [{ bookmarks, headings }] = useState(() => crossReferenceTargets(editor.state));
  const options = [
    ...headings.map((h) => ({
      value: `h${h.pos}`,
      label: `${"\u00a0".repeat((h.level - 1) * 2)}${h.number ? `${h.number} ` : ""}${h.text}`,
    })),
    ...bookmarks.map((b) => ({
      value: `b${b.name}`,
      label: t("Bookmark: {name}", { name: b.name }),
    })),
  ];
  const [target, setTarget] = useState(options[0]?.value ?? "");
  const [show, setShow] = useState<"text" | "page" | "number">("text");
  const [link, setLink] = useState(true);
  const [failed, setFailed] = useState(false);
  const first = useRef<HTMLSelectElement>(null);
  const id = useId();
  useEffect(() => {
    first.current?.focus();
  }, []);
  const insert = (event: FormEvent) => {
    event.preventDefault();
    const to = target[0] === "h" ? Number(target.slice(1)) : target.slice(1);
    if (
      editor.run(
        named("Cross-reference", insertCrossReference({ to, show, link, layout: layout() }), {
          // A heading is given by its position, which is another's once the text changes.
          repeat: typeof to === "string",
        }),
      )
    )
      onClose(true);
    else setFailed(true);
  };
  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={t("Insert cross-reference")}
      className="foli-link-dialog foli-table-dialog"
      onKeyDown={(event) => {
        if (event.key === "Escape") {
          event.preventDefault();
          onClose(false);
        }
        if (event.key !== "Tab") return;
        // Tab goes round inside the dialog.
        const stops = [
          ...event.currentTarget.querySelectorAll<HTMLElement>("select, input, button"),
        ];
        const at = stops.indexOf(event.target as HTMLElement);
        const next = (at + (event.shiftKey ? -1 : 1) + stops.length) % stops.length;
        event.preventDefault();
        stops[next]?.focus();
      }}
    >
      <form onSubmit={insert} noValidate>
        <label htmlFor={`${id}-target`}>{t("Refer to")}</label>
        <select
          ref={first}
          id={`${id}-target`}
          value={target}
          onChange={(event) => {
            setTarget(event.target.value);
            setFailed(false);
          }}
        >
          {options.map((option) => (
            <option key={option.value} value={option.value}>
              {option.label}
            </option>
          ))}
        </select>
        <label htmlFor={`${id}-show`}>{t("Show")}</label>
        <select
          id={`${id}-show`}
          value={show}
          onChange={(event) => setShow(event.target.value as typeof show)}
        >
          <option value="text">{t("Its text")}</option>
          <option value="page">{t("Its page number")}</option>
          <option value="number">{t("Its paragraph number")}</option>
        </select>
        <label>
          <input
            type="checkbox"
            checked={link}
            onChange={(event) => setLink(event.target.checked)}
          />
          {t("Link to it")}
        </label>
        <button type="submit">{t("Insert")}</button>
        <button type="button" onClick={() => onClose(false)}>
          {t("Cancel")}
        </button>
        {failed && (
          <p className="foli-link-error" role="alert">
            {t("A cross-reference cannot be inserted here.")}
          </p>
        )}
      </form>
    </div>
  );
}

/** Word's number formats for notes. */
const NOTE_FORMATS = [
  ["decimal", "1, 2, 3"],
  ["lowerLetter", "a, b, c"],
  ["upperLetter", "A, B, C"],
  ["lowerRoman", "i, ii, iii"],
  ["upperRoman", "I, II, III"],
  ["chicago", "*, †, ‡"],
] as const;

/** The width of the selection's table column (19.4), in the toolbar's unit: what dragging its border sets. */
function ColumnWidthDialog({
  editor,
  unit,
  onClose,
}: {
  editor: Editor;
  unit: LengthUnit;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const [at] = useState(() => columnAt(editor.state));
  const [width, setWidth] = useState(() => (at ? formatLength(at.width, unit) : ""));
  const [invalid, setInvalid] = useState(false);
  const field = useRef<HTMLInputElement>(null);
  const id = useId();
  useEffect(() => {
    field.current?.focus();
    field.current?.select();
  }, []);
  const apply = (event: FormEvent) => {
    event.preventDefault();
    // The width shown, unchanged: nothing to do (the unit rounds to a few twips).
    if (at && width === formatLength(at.width, unit)) {
      onClose(false);
      return;
    }
    const twips = at && toTwips(width, at.min, unit);
    if (
      !at ||
      twips === null ||
      twips > at.max ||
      !editor.run(
        named("Column width", setColumnWidth(at.pos, at.column, twips), { repeat: false }),
      )
    ) {
      setInvalid(true);
      field.current?.focus();
      return;
    }
    onClose(true);
  };
  return (
    <div
      role="dialog"
      aria-label={t("Column width")}
      className="foli-link-dialog foli-table-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <label htmlFor={`${id}-width`}>{t("Column width")}</label>
        <input
          ref={field}
          id={`${id}-width`}
          type="text"
          inputMode="decimal"
          value={width}
          aria-invalid={invalid || undefined}
          aria-describedby={invalid ? `${id}-error` : undefined}
          onChange={(event) => {
            setWidth(event.target.value);
            setInvalid(false);
          }}
        />
        <button type="submit">{t("Apply")}</button>
        <button type="button" onClick={() => onClose(false)}>
          {t("Cancel")}
        </button>
        {invalid && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {at && at.max >= at.min
              ? t("Enter a width from {min} to {max}.", {
                  // Rounded inwards: each end, typed back, is in range.
                  min: formatLength(at.min, unit, "up"),
                  max: formatLength(at.max, unit, "down"),
                })
              : t("This column cannot be made wider or narrower.")}
          </p>
        )}
      </form>
    </div>
  );
}

/**
 * How notes are placed and numbered, for the whole document as Word's dialog applies it: where
 * they go, the number format, where numbers start and when they restart; Escape cancels.
 */
function NoteOptionsDialog({
  editor,
  onClose,
}: {
  editor: Editor;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const [kind, setKind] = useState<NoteKind>("footnote");
  const valuesOf = (of: NoteKind) => {
    const envelope = wordContext(editor.state)?.envelope;
    const section = sectionAt(editor.state)?.setup;
    return noteProperties(envelope ?? {}, of, section);
  };
  const [values, setValues] = useState(() => valuesOf("footnote"));
  const [start, setStart] = useState(String(values.start));
  const first = useRef<HTMLSelectElement>(null);
  const id = useId();
  useEffect(() => {
    first.current?.focus();
  }, []);
  const set = (change: Partial<typeof values>) => setValues((v) => ({ ...v, ...change }));
  const restarts = values.restart !== "continuous";
  const number = Number(start);
  const invalid = !restarts && (!Number.isInteger(number) || number < 1 || number > 16383);
  const apply = (event: FormEvent) => {
    event.preventDefault();
    if (invalid) return;
    const properties: NotePropertiesJSON = {
      position: values.position,
      format: values.format,
      restart: values.restart,
      start: restarts ? 1 : number,
    };
    onClose(
      editor.run(named("Note options", setNoteProperties(kind, properties), { repeat: false })),
    );
  };
  return (
    <div
      role="dialog"
      aria-label={t("Note options")}
      className="foli-link-dialog foli-note-options-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <DialogField id={`${id}-kind`} label={t("Notes")}>
          <select
            ref={first}
            id={`${id}-kind`}
            value={kind}
            onChange={(event) => {
              const next = event.target.value as NoteKind;
              const shown = valuesOf(next);
              setKind(next);
              setValues(shown);
              setStart(String(shown.start));
            }}
          >
            <option value="footnote">{t("Footnotes")}</option>
            <option value="endnote">{t("Endnotes")}</option>
          </select>
        </DialogField>
        <DialogField id={`${id}-position`} label={t("Position")}>
          <select
            id={`${id}-position`}
            value={values.position}
            onChange={(event) =>
              set({ position: event.target.value as NonNullable<NotePropertiesJSON["position"]> })
            }
          >
            {kind === "footnote" ? (
              <>
                <option value="pageBottom">{t("Bottom of page")}</option>
                <option value="beneathText">{t("Below text")}</option>
              </>
            ) : (
              <>
                <option value="docEnd">{t("End of document")}</option>
                <option value="sectEnd">{t("End of section")}</option>
              </>
            )}
          </select>
        </DialogField>
        <DialogField id={`${id}-format`} label={t("Number format")}>
          <select
            id={`${id}-format`}
            value={values.format}
            onChange={(event) => set({ format: event.target.value })}
          >
            {NOTE_FORMATS.map(([value, label]) => (
              <option key={value} value={value}>
                {t(label)}
              </option>
            ))}
          </select>
        </DialogField>
        <DialogField id={`${id}-start`} label={t("Start at")}>
          <input
            id={`${id}-start`}
            type="number"
            min={1}
            value={restarts ? "1" : start}
            disabled={restarts}
            aria-invalid={invalid || undefined}
            onChange={(event) => setStart(event.target.value)}
          />
        </DialogField>
        <DialogField id={`${id}-restart`} label={t("Numbering")}>
          <select
            id={`${id}-restart`}
            value={values.restart}
            onChange={(event) =>
              set({ restart: event.target.value as NonNullable<NotePropertiesJSON["restart"]> })
            }
          >
            <option value="continuous">{t("Continuous")}</option>
            <option value="eachSect">{t("Restart each section")}</option>
            {kind === "footnote" && <option value="eachPage">{t("Restart each page")}</option>}
          </select>
        </DialogField>
        <div className="foli-dialog-buttons">
          <button type="submit">{t("Apply")}</button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
        {invalid && (
          <p className="foli-link-error" role="alert">
            {t("The start must be a whole number from 1.")}
          </p>
        )}
      </form>
    </div>
  );
}

/** A list's items as the dialog shows them: one a line, `shown | value` where they differ. */
const itemsText = (items: ControlJSON["items"]) =>
  (items ?? [])
    .map((item) =>
      item.display === undefined || item.display === item.value
        ? item.value
        : `${item.display} | ${item.value}`,
    )
    .join("\n");

function parseItems(text: string): NonNullable<ControlJSON["items"]> {
  const seen = new Set<string>();
  return text.split("\n").flatMap((line) => {
    const [shown = "", value = shown] = line.split("|").map((part) => part.trim());
    // Word refuses two items of one value.
    if (!shown || seen.has(value)) return [];
    seen.add(value);
    return [{ value, display: shown }];
  });
}

/**
 * The properties of the control at the caret: title, tag, locks and what its kind has (list items,
 * date format, line breaks); OK and Cancel; Escape cancels.
 */
function ControlDialog({
  editor,
  onClose,
}: {
  editor: Editor;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const [selected] = useState(() => selectedControl(editor.state));
  const control = selected?.control;
  const [title, setTitle] = useState(control?.alias ?? "");
  const [tag, setTag] = useState(control?.tag ?? "");
  const [noDelete, setNoDelete] = useState(
    control?.lock === "sdtLocked" || control?.lock === "sdtContentLocked",
  );
  const [noEdit, setNoEdit] = useState(
    control?.lock === "contentLocked" || control?.lock === "sdtContentLocked",
  );
  const [items, setItems] = useState(itemsText(control?.items));
  const [dateFormat, setDateFormat] = useState(control?.dateFormat ?? "d MMMM yyyy");
  const [multiLine, setMultiLine] = useState(control?.multiLine === true);
  const first = useRef<HTMLInputElement>(null);
  const id = useId();
  useEffect(() => {
    first.current?.focus();
  }, []);
  if (!selected || !control) return null;
  const { kind } = control;
  const hasList = kind === "dropDown" || kind === "comboBox";
  const apply = (event: FormEvent) => {
    event.preventDefault();
    const lock = noDelete
      ? noEdit
        ? "sdtContentLocked"
        : "sdtLocked"
      : noEdit
        ? "contentLocked"
        : "unlocked";
    onClose(
      editor.run(
        named(
          "Content control",
          setControlProperties(selected.id, {
            title,
            tag,
            lock,
            // Unedited items are left alone: the text form cannot carry a value with a `|` in it.
            ...(hasList && items !== itemsText(control?.items) ? { items: parseItems(items) } : {}),
            ...(kind === "date" ? { dateFormat } : {}),
            ...(kind === "text" ? { multiLine } : {}),
          }),
          { repeat: false },
        ),
      ),
    );
  };
  return (
    <div
      role="dialog"
      aria-label={t("Content control properties")}
      className="foli-link-dialog foli-table-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <label htmlFor={`${id}-title`}>{t("Title")}</label>
        <input
          ref={first}
          id={`${id}-title`}
          value={title}
          onChange={(event) => setTitle(event.target.value)}
        />
        <label htmlFor={`${id}-tag`}>{t("Tag")}</label>
        <input id={`${id}-tag`} value={tag} onChange={(event) => setTag(event.target.value)} />
        <label>
          <input
            type="checkbox"
            checked={noDelete}
            onChange={(event) => setNoDelete(event.target.checked)}
          />
          {t("The control cannot be deleted")}
        </label>
        <label>
          <input
            type="checkbox"
            checked={noEdit}
            onChange={(event) => setNoEdit(event.target.checked)}
          />
          {t("The contents cannot be edited")}
        </label>
        {hasList && (
          <>
            <label htmlFor={`${id}-items`}>{t("List items, one per line (shown | value)")}</label>
            <textarea
              id={`${id}-items`}
              rows={4}
              value={items}
              onChange={(event) => setItems(event.target.value)}
            />
          </>
        )}
        {kind === "date" && (
          <>
            <label htmlFor={`${id}-format`}>{t("Date format")}</label>
            <input
              id={`${id}-format`}
              value={dateFormat}
              onChange={(event) => setDateFormat(event.target.value)}
            />
          </>
        )}
        {kind === "text" && (
          <label>
            <input
              type="checkbox"
              checked={multiLine}
              onChange={(event) => setMultiLine(event.target.checked)}
            />
            {t("Allow line breaks")}
          </label>
        )}
        <button type="submit">{t("OK")}</button>
        <button type="button" onClick={() => onClose(false)}>
          {t("Cancel")}
        </button>
      </form>
    </div>
  );
}

const MAX_TWIPS = 31_680;
/** Word's limit on a section's columns. */
const MAX_SECTION_COLUMNS = 45;
/** A length typed in `unit` (or with a unit of its own) as twips, or null when not one in range. */
function toTwips(text: string, min: number, unit: LengthUnit): number | null {
  const twips = parseLength(text, unit);
  return twips !== null && twips >= min && twips <= MAX_TWIPS ? twips : null;
}

const SECTION_STARTS = [
  ["nextPage", "Next page"],
  ["continuous", "Continuous"],
  ["evenPage", "Even page"],
  ["oddPage", "Odd page"],
  ["nextColumn", "Next column"],
] as const;
type SetupField =
  | "width"
  | "height"
  | "top"
  | "bottom"
  | "left"
  | "right"
  | "count"
  | "space"
  | "widths";
const SETUP_LABELS: Record<SetupField, ToolbarMessage> = {
  width: "Page width",
  height: "Page height",
  top: "Top margin",
  bottom: "Bottom margin",
  left: "Left margin",
  right: "Right margin",
  count: "Columns",
  space: "Space between columns",
  widths: "Set column widths (separated by ;)",
};

/**
 * The page setup dialog, for the caret's section: how it starts, its page size and orientation,
 * margins and columns (equal, or set widths; the line between them), in centimetres. Only what
 * was changed is applied. Apply and Cancel; Escape cancels; a wrong field is marked and announced.
 */
function PageSetupDialog({
  editor,
  unit,
  onClose,
}: {
  editor: Editor;
  unit: LengthUnit;
  /** `applied`: the setup changed (the focus may go to the document). */
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const [initial] = useState(() => {
    const setup = sectionAt(editor.state)?.setup ?? {};
    const width = setup.pageSize?.width ?? 12_240;
    const height = setup.pageSize?.height ?? 15_840;
    const m = setup.margins ?? {};
    const set = setup.columns?.equalWidth === false ? (setup.columns.widths ?? []) : [];
    return {
      start: setup.type ?? "nextPage",
      orientation: setup.pageSize?.orientation ?? (width > height ? "landscape" : "portrait"),
      separator: setup.columns?.separator === true,
      columns: setup.columns,
      width,
      height,
      fields: {
        width: formatLength(width, unit),
        height: formatLength(height, unit),
        top: formatLength(Math.abs(m.top ?? 1440), unit),
        bottom: formatLength(Math.abs(m.bottom ?? 1440), unit),
        left: formatLength(m.left ?? 1440, unit),
        right: formatLength(m.right ?? 1440, unit),
        count: String(set.length || (setup.columns?.count ?? 1)),
        space: formatLength(setup.columns?.space ?? 720, unit),
        widths: set.map((column) => formatLength(column.width, unit)).join("; "),
      } satisfies Record<SetupField, string>,
    };
  });
  const [mirrored] = useState(() => mirrorMargins(editor.state));
  const [mirror, setMirror] = useState(mirrored);
  /** A field's label: Word's Inside and Outside for the left and right margins when mirrored. */
  const labelOf = (name: SetupField) =>
    mirror && name === "left"
      ? t("Inside margin")
      : mirror && name === "right"
        ? t("Outside margin")
        : t(SETUP_LABELS[name]);
  const [start, setStart] = useState<string>(initial.start);
  const [orientation, setOrientation] = useState<string>(initial.orientation);
  const [separator, setSeparator] = useState(initial.separator);
  const [fields, setFields] = useState(initial.fields);
  const [error, setError] = useState<SetupField | "setup" | "mismatch" | null>(null);
  const first = useRef<HTMLSelectElement>(null);
  useEffect(() => first.current?.focus(), []);

  const apply = (event: FormEvent) => {
    event.preventDefault();
    const wrong = (field: SetupField) => {
      setError(field);
      document.getElementById(`${id}-${field}`)?.focus();
    };
    const changed = (field: SetupField) => fields[field] !== initial.fields[field];
    const setup: SectionSetup = {};
    if (start !== initial.start)
      setup.type = start === "nextPage" ? undefined : (start as SectionJSON["type"]);
    const lengths: Partial<Record<SetupField, number>> = {};
    for (const field of ["width", "height", "top", "bottom", "left", "right"] as const) {
      if (!changed(field)) continue;
      // A side swapped by the orientation, untouched: its exact twips, not the rounded text.
      const other = field === "width" ? "height" : field === "height" ? "width" : null;
      if (other && fields[field] === initial.fields[other]) {
        lengths[field] = other === "width" ? initial.width : initial.height;
        continue;
      }
      const twips = toTwips(fields[field], field === "width" || field === "height" ? 1 : 0, unit);
      if (twips === null) return wrong(field);
      lengths[field] = twips;
    }
    if (
      lengths.width !== undefined ||
      lengths.height !== undefined ||
      orientation !== initial.orientation
    )
      setup.pageSize = {
        ...(lengths.width !== undefined ? { width: lengths.width } : {}),
        ...(lengths.height !== undefined ? { height: lengths.height } : {}),
        orientation: orientation as "portrait" | "landscape",
      };
    const margins = {
      top: lengths.top,
      bottom: lengths.bottom,
      left: lengths.left,
      right: lengths.right,
    };
    const given = Object.entries(margins).filter(([, value]) => value !== undefined);
    if (given.length) setup.margins = Object.fromEntries(given);
    if (
      changed("count") ||
      changed("space") ||
      changed("widths") ||
      separator !== initial.separator
    ) {
      // What was not changed stays exactly as it is, each column's own space included.
      const before = initial.columns;
      const set = before?.equalWidth === false ? (before.widths ?? []) : [];
      const space = changed("space") ? toTwips(fields.space, 0, unit) : (before?.space ?? 720);
      if (space === null) return wrong("space");
      let widths: (number | null)[] = set.map((column) => column.width);
      if (changed("widths"))
        widths = fields.widths.trim()
          ? fields.widths
              .trim()
              .split(";")
              .map((width) => width.trim())
              .filter(Boolean)
              .map((width) => toTwips(width, 1, unit))
          : [];
      if (widths.includes(null)) return wrong("widths");
      const asked = Number(fields.count);
      if (widths.length && changed("count") && asked !== widths.length) {
        setError("mismatch");
        document.getElementById(`${id}-count`)?.focus();
        return;
      }
      const count = widths.length || asked;
      if (!Number.isInteger(count) || count < 1 || count > MAX_SECTION_COLUMNS)
        return wrong("count");
      const { separator: _line, equalWidth: _equal, widths: _widths, ...rest } = before ?? {};
      setup.columns = {
        ...rest,
        count,
        ...(changed("space") || before?.space === undefined ? { space } : {}),
        ...(separator ? { separator } : {}),
        ...(widths.length
          ? {
              equalWidth: false,
              widths: widths.map((width, i) => {
                const own = changed("space") ? undefined : set[i]?.space;
                const gap = own ?? (i < widths.length - 1 ? space : undefined);
                return { width: width as number, ...(gap === undefined ? {} : { space: gap }) };
              }),
            }
          : {}),
      };
    }
    const commands: Command[] = [];
    if (Object.keys(setup).length) {
      if (!setSectionSetup(setup)(editor.state)) return setError("setup");
      commands.push(setSectionSetup(setup));
    }
    if (mirror !== mirrored) commands.push(setMirrorMargins(mirror));
    // The setup and Multiple pages in one undo step.
    onClose(
      commands.length > 0 && editor.run(named("Page setup", onBody(chainCommands(commands)))),
    );
  };
  const setOrientationSwapping = (next: string) => {
    if (next !== orientation)
      setFields((current) => ({ ...current, width: current.height, height: current.width }));
    setOrientation(next);
    setError(null);
  };
  const marked = (name: SetupField) => error === name || (name === "count" && error === "mismatch");
  const field = (name: SetupField) => (
    <div key={name} className="foli-setup-field">
      <label htmlFor={`${id}-${name}`}>{labelOf(name)}</label>
      <input
        id={`${id}-${name}`}
        type="text"
        inputMode={name === "widths" ? "text" : "decimal"}
        value={fields[name]}
        aria-invalid={marked(name) || undefined}
        aria-describedby={marked(name) ? `${id}-error` : undefined}
        onChange={(event) => {
          setFields((current) => ({ ...current, [name]: event.target.value }));
          setError(null);
        }}
      />
    </div>
  );

  return (
    <div
      role="dialog"
      aria-label={t("Page setup")}
      className="foli-link-dialog foli-setup-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <div className="foli-setup-field">
          <label htmlFor={`${id}-start`}>{t("Section starts")}</label>
          <select
            ref={first}
            id={`${id}-start`}
            value={start}
            onChange={(event) => setStart(event.target.value)}
          >
            {SECTION_STARTS.map(([value, label]) => (
              <option key={value} value={value}>
                {t(label)}
              </option>
            ))}
          </select>
        </div>
        <div className="foli-setup-field">
          <label htmlFor={`${id}-orientation`}>{t("Orientation")}</label>
          <select
            id={`${id}-orientation`}
            value={orientation}
            onChange={(event) => setOrientationSwapping(event.target.value)}
          >
            <option value="portrait">{t("Portrait")}</option>
            <option value="landscape">{t("Landscape")}</option>
          </select>
        </div>
        {(["width", "height", "top", "bottom", "left", "right"] as const).map(field)}
        <div className="foli-setup-field">
          <label htmlFor={`${id}-pages`}>{t("Multiple pages")}</label>
          <select
            id={`${id}-pages`}
            value={mirror ? "mirror" : "normal"}
            onChange={(event) => setMirror(event.target.value === "mirror")}
          >
            <option value="normal">{t("Normal")}</option>
            <option value="mirror">{t("Mirror margins")}</option>
          </select>
        </div>
        {(["count", "space"] as const).map(field)}
        <div className="foli-setup-field foli-setup-check">
          <input
            id={`${id}-separator`}
            type="checkbox"
            checked={separator}
            onChange={(event) => setSeparator(event.target.checked)}
          />
          <label htmlFor={`${id}-separator`}>{t("Line between columns")}</label>
        </div>
        {field("widths")}
        <button type="submit">{t("Apply")}</button>
        <button type="button" onClick={() => onClose(false)}>
          {t("Cancel")}
        </button>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {error === "setup"
              ? t("This setup leaves no room for text, or its columns do not fit the page.")
              : error === "mismatch"
                ? t(
                    "The number of columns differs from the set widths: list one width per column, or clear them for equal columns.",
                  )
                : t("Check this value: {field}.", { field: labelOf(error) })}
          </p>
        )}
      </form>
    </div>
  );
}

/** The largest picture side the schema takes, in px (2^31 - 1 EMU). */
const MAX_PICTURE_PX = Math.floor(2_147_483_647 / EMU_PER_PX);

/**
 * The picture dialog. Inserting (`pos` null): an image file, its alt text (required unless the
 * picture is marked decorative), Insert and Cancel; the file goes through `upload`, the picture
 * in at the file's natural size no wider than the page's text. Editing the picture at `pos`:
 * its alt text, decorative, and its width and height in px (proportions kept unless unchecked;
 * not while tracking changes), Apply and Cancel. Escape cancels; a field that is wrong is marked
 * and announced.
 */
type CropSide = "left" | "top" | "right" | "bottom";
const CROP_SIDES: readonly CropSide[] = ["left", "top", "right", "bottom"];

function PictureDialog({
  editor,
  pos,
  upload,
  onClose,
}: {
  editor: Editor;
  pos: number | null;
  upload: EditorViewOptions["upload"] | undefined;
  /** `done`: a picture was inserted or changed (the focus may go to the document). */
  onClose: (done: boolean) => void;
}) {
  const t = useT();
  const picture = pos === null ? null : editor.state.doc.nodeAt(pos);
  const attrs = picture?.attrs ?? {};
  const px = (emu: unknown) => String(Math.round(Number(emu) / EMU_PER_PX));
  const [file, setFile] = useState<File | null>(null);
  const [alt, setAlt] = useState(String(attrs.alt ?? ""));
  const [decorative, setDecorative] = useState(attrs.decorative === true);
  const [width, setWidth] = useState(picture ? px(attrs.width) : "");
  const [height, setHeight] = useState(picture ? px(attrs.height) : "");
  const [keep, setKeep] = useState(true);
  // Rotation in degrees, crop in percent (19.5): the model's 60 000ths and 1000ths shown plainly.
  const shownRotation = String(Number(((Number(attrs.rotation) || 0) / 60_000).toFixed(2)));
  const [rotation, setRotation] = useState(shownRotation);
  const cropAttr = (attrs.crop ?? {}) as Record<string, number | undefined>;
  const percent = (side: string) => String((cropAttr[side] ?? 0) / 1000);
  // A file's crop or rotation the model does not hold (a JSON document of 1.0 to 1.3: only in
  // the drawing's XML): not edited here, where it would show as none and be lost.
  const ext = typeof attrs.ext === "string" ? attrs.ext : "";
  const fileCrops = attrs.crop == null && /<(?:\w+:)?srcRect\b/.test(ext);
  const fileTurns = attrs.rotation == null && /<(?:\w+:)?xfrm\b[^>]*\brot="/.test(ext);
  /** The picture's size (px) once cropped as `sides` say (percent), the image's scale kept. */
  const croppedSize = (sides: Record<CropSide, string>) => {
    const n = (side: CropSide) => Number(sides[side].trim().replace(",", ".") || "0");
    const was = (a: CropSide, b: CropSide) =>
      100 - ((cropAttr[a] ?? 0) + (cropAttr[b] ?? 0)) / 1000;
    const across = 100 - n("left") - n("right");
    const down = 100 - n("top") - n("bottom");
    if (!(across > 0 && down > 0)) return null;
    return {
      width: Math.round((Number(attrs.width) / EMU_PER_PX / was("left", "right")) * across),
      height: Math.round((Number(attrs.height) / EMU_PER_PX / was("top", "bottom")) * down),
    };
  };
  const [crop, setCrop] = useState<Record<CropSide, string>>(() => ({
    left: percent("left"),
    top: percent("top"),
    right: percent("right"),
    bottom: percent("bottom"),
  }));
  const [error, setError] = useState<
    "file" | "alt" | "size" | "rotation" | "crop" | "failed" | null
  >(null);
  const rotationField = useRef<HTMLInputElement>(null);
  const cropField = useRef<HTMLInputElement>(null);
  const cropLabels: Record<CropSide, string> = {
    left: t("Left"),
    top: t("Top"),
    right: t("Right"),
    bottom: t("Bottom"),
  };
  /** The rotation field turned by `by` degrees, kept from 0 to 360. */
  const rotateBy = (by: number) => {
    const now = Number(rotation.trim().replace(",", ".") || "0");
    if (!Number.isFinite(now)) {
      fail("rotation");
      return;
    }
    setRotation(String(Number(((((now + by) % 360) + 360) % 360).toFixed(2))));
    setError(null);
  };
  const [busy, setBusy] = useState(false);
  const fileField = useRef<HTMLInputElement>(null);
  const altField = useRef<HTMLInputElement>(null);
  const decorativeField = useRef<HTMLInputElement>(null);
  const widthField = useRef<HTMLInputElement>(null);
  const id = useId();
  const tracking = trackState(editor.state)?.on === true;
  // What keeps its proportions: the size the fields show (after a crop typed in, its own).
  const ratio = Number(width) > 0 && Number(height) > 0 ? Number(height) / Number(width) : 1;
  // The first field that can take the focus (a decorative picture's alt text cannot).
  // biome-ignore lint/correctness/useExhaustiveDependencies: focus once, on open.
  useEffect(() => {
    (pos === null
      ? fileField.current
      : decorative
        ? decorativeField.current
        : altField.current
    )?.focus();
  }, []);
  // A dialog closed while an upload runs: what the upload finds then is not inserted. Set in
  // the effect too: StrictMode runs effects twice (setup, cleanup, setup).
  const open = useRef(true);
  useEffect(() => {
    open.current = true;
    return () => {
      open.current = false;
    };
  }, []);

  const messages = {
    file: t("Choose an image file."),
    alt: t("Describe the picture, or mark it as decorative."),
    size: t("Enter a width and height in pixels, from 1 to {max}.", { max: MAX_PICTURE_PX }),
    rotation: t("Enter a rotation in degrees."),
    crop: t("Enter what to crop in percent, leaving some of the picture."),
    failed: t("The picture could not be inserted: the file could not be read or uploaded here."),
  };
  const invalid = (field: string) => (error === field ? true : undefined);
  const described = (field: string) => (error === field ? `${id}-error` : undefined);
  /** Marks `field` wrong and puts the focus on it. */
  const fail = (field: NonNullable<typeof error>) => {
    setError(field);
    const target = {
      file: fileField,
      alt: altField,
      size: widthField,
      rotation: rotationField,
      crop: cropField,
      failed: fileField,
    }[field].current;
    target?.focus();
  };

  const submit = async (event: FormEvent) => {
    event.preventDefault();
    if (busy) return;
    if (!decorative && !alt.trim()) {
      fail("alt");
      return;
    }
    if (pos !== null) {
      // The picture is gone (the dialog closes on a change; this is a guard).
      if (!picture) {
        onClose(false);
        return;
      }
      const w = Math.round(Number(width));
      const h = Math.round(Number(height));
      const cropChanged =
        !tracking && !fileCrops && CROP_SIDES.some((side) => crop[side] !== percent(side));
      // The size a crop gives is what the fields follow: only a size typed besides is applied.
      const fromCrop = cropChanged ? croppedSize(crop) : null;
      const sizeChanged = fromCrop
        ? w !== fromCrop.width || h !== fromCrop.height
        : w !== Number(px(attrs.width)) || h !== Number(px(attrs.height));
      const valid = (n: number) => Number.isFinite(n) && n >= 1 && n <= MAX_PICTURE_PX;
      if (sizeChanged && !tracking && !(valid(w) && valid(h))) {
        fail("size");
        return;
      }
      const turned = Number(rotation.trim().replace(",", "."));
      // Against what the field showed: an untouched field changes nothing.
      const rotationChanged = !tracking && !fileTurns && rotation.trim() !== shownRotation;
      if (rotationChanged && (!rotation.trim() || !Number.isFinite(turned))) {
        fail("rotation");
        return;
      }
      const cut = Object.fromEntries(
        CROP_SIDES.map((side) => [side, Number(crop[side].trim().replace(",", ".") || "0")]),
      ) as Record<CropSide, number>;
      // Negative sides add space around the image, as Word's do.
      const cropValid =
        CROP_SIDES.every((side) => Number.isFinite(cut[side]) && cut[side] > -1000) &&
        cut.left + cut.right < 100 &&
        cut.top + cut.bottom < 100;
      if (cropChanged && !cropValid) {
        fail("crop");
        return;
      }
      // Crop first, refused as a whole (too small or too large a picture would come of it).
      if (
        cropChanged &&
        !editor.run(
          named(
            "Crop",
            setPictureCrop(
              pos,
              Object.fromEntries(CROP_SIDES.map((side) => [side, cut[side] * 1000])),
            ),
            { repeat: false },
          ),
        )
      ) {
        fail("crop");
        return;
      }
      editor.run(named("Alt text", setPictureAlt(pos, alt, decorative), { repeat: false }));
      if (rotationChanged)
        editor.run(named("Rotate", setPictureRotation(pos, turned * 60_000), { repeat: false }));
      if (sizeChanged && !tracking)
        editor.run(
          named(
            "Size",
            setPictureSize(pos, Math.round(w * EMU_PER_PX), Math.round(h * EMU_PER_PX)),
            { repeat: false },
          ),
        );
      onClose(true);
      return;
    }
    if (!file || !upload || !file.type.startsWith("image/")) {
      fail("file");
      return;
    }
    setBusy(true);
    try {
      const size = await measureImageFile(file, document);
      const answer = size ? await upload(file) : null;
      const src = typeof answer === "string" ? answer : answer?.src;
      if (!open.current) return;
      if (!size || !src) throw new Error("no image");
      const scale = Math.min(1, textWidthEmu(editor.state) / (size.width * EMU_PER_PX));
      const type = /^data:([^;,]+)/i.exec(src)?.[1]?.toLowerCase() ?? file.type;
      const done = editor.run(
        named(
          "Insert image",
          insertPicture({
            contentType: type,
            ...(src.startsWith("data:") ? { data: src } : { url: src }),
            width: Math.max(1, Math.round(size.width * EMU_PER_PX * scale)),
            height: Math.max(1, Math.round(size.height * EMU_PER_PX * scale)),
            ...(decorative ? { decorative: true } : { alt }),
          }),
          { repeat: false },
        ),
      );
      if (!done) throw new Error("not inserted");
      onClose(true);
    } catch {
      if (!open.current) return;
      setBusy(false);
      fail("failed");
    }
  };

  const changeWidth = (value: string) => {
    setWidth(value);
    setError(null);
    if (keep && Number(value) > 0)
      setHeight(String(Math.max(1, Math.round(Number(value) * ratio))));
  };
  const changeHeight = (value: string) => {
    setHeight(value);
    setError(null);
    if (keep && Number(value) > 0) setWidth(String(Math.max(1, Math.round(Number(value) / ratio))));
  };
  const sizeNote = tracking ? `${id}-tracking` : undefined;
  const sizeDescribed = [described("size"), sizeNote].filter(Boolean).join(" ") || undefined;

  return (
    <div
      role="dialog"
      aria-label={pos === null ? t("Insert picture") : t("Edit picture")}
      className="foli-link-dialog foli-picture-dialog"
      aria-busy={busy || undefined}
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={submit} noValidate>
        {pos === null && (
          <>
            <label htmlFor={`${id}-file`}>{t("Image")}</label>
            <input
              ref={fileField}
              id={`${id}-file`}
              type="file"
              accept="image/*"
              required
              aria-invalid={invalid("file")}
              aria-describedby={described("file")}
              onChange={(event) => {
                setFile(event.target.files?.[0] ?? null);
                setError(null);
              }}
            />
          </>
        )}
        <label htmlFor={`${id}-alt`}>{t("Alt text")}</label>
        <input
          ref={altField}
          id={`${id}-alt`}
          type="text"
          maxLength={65_535}
          value={decorative ? "" : alt}
          disabled={decorative}
          required={!decorative}
          aria-invalid={invalid("alt")}
          aria-describedby={described("alt")}
          onChange={(event) => {
            setAlt(event.target.value);
            setError(null);
          }}
        />
        <label>
          <input
            ref={decorativeField}
            type="checkbox"
            checked={decorative}
            onChange={(event) => {
              setDecorative(event.target.checked);
              setError(null);
            }}
          />
          {t("Decorative (no alt text)")}
        </label>
        {pos !== null && (
          <>
            <label htmlFor={`${id}-width`}>{t("Width (px)")}</label>
            <input
              ref={widthField}
              id={`${id}-width`}
              type="number"
              min={1}
              max={MAX_PICTURE_PX}
              step={1}
              value={width}
              disabled={tracking}
              aria-invalid={invalid("size")}
              aria-describedby={sizeDescribed}
              onChange={(event) => changeWidth(event.target.value)}
            />
            <label htmlFor={`${id}-height`}>{t("Height (px)")}</label>
            <input
              id={`${id}-height`}
              type="number"
              min={1}
              max={MAX_PICTURE_PX}
              step={1}
              value={height}
              disabled={tracking}
              aria-invalid={invalid("size")}
              aria-describedby={sizeDescribed}
              onChange={(event) => changeHeight(event.target.value)}
            />
            <label>
              <input
                type="checkbox"
                checked={keep}
                disabled={tracking}
                aria-describedby={sizeNote}
                onChange={(event) => setKeep(event.target.checked)}
              />
              {t("Keep proportions")}
            </label>
            <label htmlFor={`${id}-rotation`}>{t("Rotation (degrees)")}</label>
            <input
              ref={rotationField}
              id={`${id}-rotation`}
              type="text"
              inputMode="decimal"
              value={rotation}
              disabled={tracking || fileTurns}
              aria-invalid={invalid("rotation")}
              aria-describedby={
                [described("rotation"), sizeNote].filter(Boolean).join(" ") || undefined
              }
              onChange={(event) => {
                setRotation(event.target.value);
                setError(null);
              }}
            />
            <button
              type="button"
              disabled={tracking || fileTurns}
              aria-describedby={sizeNote}
              onClick={() => rotateBy(-90)}
            >
              {t("Rotate left 90°")}
            </button>
            <button
              type="button"
              disabled={tracking || fileTurns}
              aria-describedby={sizeNote}
              onClick={() => rotateBy(90)}
            >
              {t("Rotate right 90°")}
            </button>
            <fieldset
              className="foli-picture-crop"
              disabled={tracking || fileCrops}
              aria-describedby={sizeNote ?? (fileCrops ? `${id}-file-crop` : undefined)}
            >
              <legend>{t("Crop (%)")}</legend>
              {CROP_SIDES.map((side, i) => (
                <span key={side}>
                  <label htmlFor={`${id}-crop-${side}`}>{cropLabels[side]}</label>
                  <input
                    ref={i === 0 ? cropField : undefined}
                    id={`${id}-crop-${side}`}
                    type="text"
                    inputMode="decimal"
                    value={crop[side]}
                    aria-invalid={invalid("crop")}
                    aria-describedby={described("crop")}
                    onChange={(event) => {
                      const next = { ...crop, [side]: event.target.value };
                      setCrop(next);
                      setError(null);
                      // The size follows what shows, the image's scale kept.
                      const size = croppedSize(next);
                      if (size) {
                        setWidth(String(size.width));
                        setHeight(String(size.height));
                      }
                    }}
                  />
                </span>
              ))}
            </fieldset>
            {tracking && (
              <p id={sizeNote}>
                {t("The size, rotation and crop do not change while changes are tracked.")}
              </p>
            )}
            {(fileCrops || fileTurns) && (
              <p id={`${id}-file-crop`}>
                {t("This picture's crop or rotation is the file's: import it again to change it.")}
              </p>
            )}
          </>
        )}
        {/* Not `disabled` while uploading: the focus stays on it (Escape still cancels). */}
        <button type="submit" aria-disabled={busy || undefined}>
          {pos === null ? t("Insert") : t("Apply")}
        </button>
        <button type="button" onClick={() => onClose(false)}>
          {t("Cancel")}
        </button>
        <p role="status" className="foli-picture-status">
          {busy ? t("Inserting the picture…") : ""}
        </p>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {messages[error]}
          </p>
        )}
      </form>
    </div>
  );
}
