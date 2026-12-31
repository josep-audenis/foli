import type { Editor } from "@folijs/core";
import {
  type ReactNode,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import { type SaveResult, saveWith, useEditorOrContext, useEditorState } from "./editor.js";
import { FoliCommandSearch } from "./FoliCommandSearch.js";
import {
  FoliToolbar,
  type FoliToolbarProps,
  hasAutoFormat,
  itemShown,
  QuickAccessContext,
  type ToolbarItem,
  type ToolbarMenu,
  toolbarItems,
  undoItem,
} from "./FoliToolbar.js";
import { toolbarIcons } from "./icons.js";
import { type ToolbarMessage, translator, useLang, useMessages } from "./messages.js";
import type { ToolbarCompare } from "./ReviewDialogs.js";

export interface FoliTitleBarProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** The document's name, in the middle. */
  name?: string | undefined;
  /**
   * Saves the document (the app's): with it the bar has Save and says whether it is saved
   * (`editor.dirty`). As `FoliEditor`'s `onSaveRequest`, which it is there by default: unless it
   * answers false, what it was asked to save counts as saved.
   */
  onSave?: ((editor: Editor) => SaveResult) | undefined;
  /**
   * The quick access buttons, by their items' keys, in order: with it the app keeps the choice
   * (change it in `onQuickAccessChange`: a setting of the user's, in the app's storage).
   */
  quickAccess?: readonly string[] | undefined;
  /** The ones at first, while the app does not pass `quickAccess` (default: Save, Undo, Redo). */
  defaultQuickAccess?: readonly string[] | undefined;
  /** The user chose what is in quick access (its menu). */
  onQuickAccessChange?: ((keys: readonly string[]) => void) | undefined;
  /**
   * What the user can choose from: built-in items (`toolbarItems`), drawn with their icons, and
   * the app's own buttons and menus. Default: `defaultQuickAccessItems`.
   */
  quickAccessItems?: readonly ToolbarItem[] | undefined;
  /** The app's own, before quick access (its logo) and at the end (Share, the account). */
  start?: ReactNode;
  end?: ReactNode;
  /** Nothing can be pressed in quick access (a read-only document). */
  disabled?: boolean | undefined;
  /** As the toolbar's: quick access keeps what does not change the text. */
  commentOnly?: boolean | undefined;
  /** As the toolbar's, for the items that need them (`newComment`, `compare`, a picture…). */
  comments?: boolean | undefined;
  onlyOwnComments?: boolean | undefined;
  compare?: ToolbarCompare | undefined;
  themes?: FoliToolbarProps["themes"];
  upload?: FoliToolbarProps["upload"];
  /** After a click ran a command (`FoliEditor` focuses the document). */
  onClickCommand?: (() => void) | undefined;
  /** Its strings in another language, by their English text (`toolbarMessages`). */
  messages?: Partial<Readonly<Record<ToolbarMessage, string>>> | undefined;
  className?: string | undefined;
  /** The search for a command (`FoliCommandSearch`, 52.1; Alt+Q). Default true. */
  search?: boolean | undefined;
  /** Not shown, but kept: what the user chose stays (Focus). */
  hidden?: boolean | undefined;
}

/** With its icon alone, as Word's (one without an icon shows its text). */
const drawn = (item: ToolbarItem): ToolbarItem =>
  ({
    ...item,
    icon: item.icon ?? toolbarIcons[item.key],
    size: undefined,
    keyTip: undefined,
  }) as ToolbarItem;

/**
 * What the quick access menu offers besides Save, unless the app says (`quickAccessItems`): Undo,
 * Redo and the everyday commands Word's own list has, where Foli has them.
 */
export const defaultQuickAccessItems: readonly ToolbarItem[] = [
  undoItem(),
  toolbarItems.redo,
  toolbarItems.paste,
  toolbarItems.formatPainter,
  toolbarItems.find,
  toolbarItems.spelling,
  toolbarItems.trackChanges,
  toolbarItems.table,
];

/** Quick access as it is until the user chooses. */
const DEFAULT_KEYS = ["save", "undo", "redo"] as const;

/**
 * Word's title bar (49.7), over the ribbon: quick access with a menu to choose what is in it, the
 * document's name and whether it is saved, and places for the app's own buttons. Optional: an app
 * with a header of its own leaves it out. In `FoliEditor`: `titleBar={{ name, … }}`.
 */
export function FoliTitleBar({
  editor: given,
  name,
  onSave,
  quickAccess,
  defaultQuickAccess = DEFAULT_KEYS,
  onQuickAccessChange,
  quickAccessItems = defaultQuickAccessItems,
  start,
  end,
  disabled = false,
  commentOnly = false,
  comments = false,
  onlyOwnComments = false,
  compare,
  themes,
  upload,
  onClickCommand,
  messages: ownMessages,
  className,
  search = true,
  hidden = false,
}: FoliTitleBarProps) {
  const messages = useMessages(ownMessages);
  const lang = useLang();
  const t = translator(messages);
  const editor = useEditorOrContext(given, "FoliTitleBar");
  const dirty = useSyncExternalStore(
    useCallback((notify) => editor.subscribe(notify), [editor]),
    () => editor.dirty,
    () => false,
  );
  const [chosen, setChosen] = useState(defaultQuickAccess);
  const wanted = Array.isArray(quickAccess) ? quickAccess : chosen;
  // From the app's storage: whatever is no list of keys is as none given.
  const keys = useMemo<readonly string[]>(
    () => (Array.isArray(wanted) ? wanted : DEFAULT_KEYS).filter((key) => typeof key === "string"),
    [wanted],
  );
  // Being saved: how many saves of this editor's have not answered yet.
  const [saving, setSaving] = useState<{ editor: Editor; count: number }>({ editor, count: 0 });
  const busy = saving.editor === editor && saving.count > 0;
  const latest = useRef({ onSave, keys, onQuickAccessChange });
  useEffect(() => {
    latest.current = { onSave, keys, onQuickAccessChange };
  });
  const canSave = onSave !== undefined;
  const comparable = compare !== undefined;
  const autoFormats = useEditorState(hasAutoFormat, { editor });
  const groups = useMemo(() => {
    const save: ToolbarItem = {
      key: SAVE,
      label: "Save",
      icon: toolbarIcons.save,
      enabled: () => true,
      command: (_state, dispatch) => {
        const { onSave: saves } = latest.current;
        if (!saves) return false;
        if (dispatch) {
          const count = (by: number) =>
            setSaving((now) =>
              now.editor === editor
                ? { editor, count: now.count + by }
                : by > 0
                  ? { editor, count: by }
                  : now,
            );
          count(1);
          void saveWith(editor, saves).finally(() => count(-1));
        }
        return true;
      },
    };
    // The app's keys are the user's choice: ones it does not know, or no longer, are left out.
    const offered = [
      ...(canSave ? [save] : []),
      ...quickAccessItems
        .filter((item) => itemShown(item.key, comments, comparable, autoFormats))
        .map(drawn),
    ];
    const is = (item: ToolbarItem, key: string) =>
      item.key === key || (item.key === SAVE && key === "save");
    const menu: ToolbarMenu = {
      key: "quickAccessMenu",
      label: "Customize quick access",
      icon: toolbarIcons.quickAccessMenu,
      enabled: () => true,
      actions: offered.map((item) => ({
        key: `quick-${item.key}`,
        label: item.label,
        checked: () => latest.current.keys.some((key) => is(item, key)),
        command: (_state, dispatch) => {
          if (!dispatch) return true;
          const now = latest.current.keys;
          const next = now.some((key) => is(item, key))
            ? now.filter((key) => !is(item, key))
            : [...now, item.key === SAVE ? "save" : item.key];
          setChosen(next);
          latest.current.onQuickAccessChange?.(next);
          return true;
        },
      })),
    };
    const shown = new Set(keys.flatMap((key) => offered.find((item) => is(item, key)) ?? []));
    return [[...shown, menu]];
  }, [editor, canSave, comments, comparable, autoFormats, quickAccessItems, keys]);
  return (
    // biome-ignore lint/a11y/useSemanticElements: a group of controls, no form's fieldset.
    <div
      role="group"
      hidden={hidden}
      aria-label={t("Title bar")}
      lang={lang}
      className={className ? `foli-title-bar ${className}` : "foli-title-bar"}
    >
      {start !== undefined && <div className="foli-title-start">{start}</div>}
      <QuickAccessContext.Provider value={true}>
        <FoliToolbar
          editor={editor}
          items={groups}
          label={t("Quick access")}
          className="foli-quick-access"
          disabled={disabled}
          commentOnly={commentOnly}
          comments={comments}
          onlyOwnComments={onlyOwnComments}
          compare={compare}
          themes={themes}
          upload={upload}
          onClickCommand={onClickCommand}
          messages={ownMessages}
        />
      </QuickAccessContext.Provider>
      <div className="foli-title-document">
        {name !== undefined && (
          <span className="foli-title-name" title={name}>
            {name}
          </span>
        )}
        {canSave && (
          <span className="foli-title-saved" role="status" data-dirty={dirty || undefined}>
            {busy ? t("Saving…") : dirty ? t("Unsaved changes") : t("Saved")}
          </span>
        )}
      </div>
      {search && (
        <FoliCommandSearch editor={editor} messages={ownMessages} onClickCommand={onClickCommand} />
      )}
      {end !== undefined && <div className="foli-title-end">{end}</div>}
    </div>
  );
}

/** Not `save`: an app's own item of that key stays off in a comment-only toolbar. */
const SAVE = "quickSave";
