import {
  type BookmarkInfo,
  type CommentMatch,
  commentAnchors,
  deleteBookmark,
  documentOutline,
  type Editor,
  type EditorState,
  type FindFormat,
  type FindMatch,
  type FindOptions,
  type FindPlace,
  type FindProblem,
  type FindRange,
  fieldCodesShown,
  findAll,
  goTo,
  insertBookmark,
  listBookmarks,
  type NavigationRequest,
  nextMatch,
  type OutlineEntry,
  type ReplaceRefusal,
  type ReplaceReport,
  renameBookmark,
  replace,
  replaceAll,
  replaceInComments,
  search,
  similarFormat,
  type Transaction,
  trackState,
} from "@folijs/core";
import { StoryStep, searchInComments, withCodes, wordContext } from "@folijs/core/internal";
import { keyName } from "@folijs/view";
import {
  createContext,
  type FormEvent,
  type KeyboardEvent,
  useCallback,
  useContext,
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
} from "react";
import {
  useActiveEditor,
  useEditorOrContext,
  useEditorState,
  useIsomorphicLayoutEffect,
} from "./editor.js";
import { FindFormatting, FormatDialog, formatText } from "./FindFormatting.js";
import {
  MessagesContext,
  type ToolbarMessages,
  translate,
  useLang,
  useMessages,
} from "./messages.js";
import { defaultUnit, type LengthUnit } from "./units.js";

/** Every string the find panel, Go to, the bookmarks and the outline show, in English (39.1). */
export const navigationMessages = [
  "Find and replace",
  "What to do",
  "Find",
  "Replace",
  "Go to",
  "Close",
  "Find what",
  "Replace with",
  "Match case",
  "Whole words",
  "Previous",
  "Next",
  "Replace all",
  "No results",
  "{count} found",
  "{position} of {count}",
  "{position} of {count}, in a header",
  "{position} of {count}, in a footer",
  "{position} of {count}, in a footnote",
  "{position} of {count}, in an endnote",
  "{position} of {count}, in a text box",
  "{status}, {count} in comments",
  "This match is in a header no page shows.",
  "This match is in a footer no page shows.",
  "This match is in a footnote no page shows.",
  "This match is in an endnote no page shows.",
  "This match is in a text box no page shows.",
  "This comment is on no text the pages show.",
  "Replaced {count}.",
  "{count} left as they are: {reasons}.",
  "Replaced {count} in comments.",
  "Replaced {count} in comments. {refused} left as they are.",
  "locked content",
  "a content control",
  "across a field's edge",
  "a field code",
  "deleted text",
  "changed text",
  "could not be changed",
  "Found in comments",
  "{count} in comments",
  "Replace in comments",
  "Go to what",
  "Page",
  "Bookmark",
  "Heading",
  "Page number",
  "There is no such place.",
  "Bookmarks",
  "Bookmark name",
  "Hidden bookmarks",
  "Add",
  "Rename",
  "Delete",
  "No page shows that bookmark.",
  "A bookmark's name starts with a letter and has only letters, digits and underscores (40 at most).",
  "A bookmark cannot go here.",
  "That bookmark is gone.",
  "Another bookmark has that name.",
  "The content here cannot change.",
  "Document outline",
  "Outline",
  "No headings.",
  // Special characters, formatting and places (Phase 54).
  "More",
  "Wildcards",
  "Match prefix",
  "Match suffix",
  "Ignore punctuation",
  "Ignore spaces",
  "Look in",
  "Everywhere",
  "Main text",
  "Headers and footers",
  "Footnotes and endnotes",
  "Text boxes",
  "Selection",
  "Use the text selected now",
  "Select the text to look in first.",
  "Similar formatting: {formatting}",
  "Special characters",
  "Choose a character",
  "Insert",
  "Style",
  "Highlight",
  "Highlighted",
  "White",
  "Not highlighted",
  "Any",
  "As it is",
  "Font…",
  "Paragraph…",
  "No formatting",
  "Not: {formatting}",
  "Font color: {color}",
  "Automatic",
  "Paragraph mark",
  "Tab character",
  "Manual line break",
  "Page break",
  "Column break",
  "Nonbreaking space",
  "Nonbreaking hyphen",
  "Optional hyphen",
  "Em dash",
  "En dash",
  "Caret character",
  "Section break",
  "Footnote mark",
  "Endnote mark",
  "Picture or object",
  "Field",
  "Comment mark",
  "Any character",
  "Any characters",
  "Any digit",
  "Any letter",
  "White space",
  "One character of a range",
  "No character of these",
  "Beginning of a word",
  "End of a word",
  "A part to keep",
  "One or more of the last",
  "A number of the last",
  "The text found",
  "Bold",
  "Italic",
  "Strikethrough",
  "Double strikethrough",
  "All caps",
  "Small caps",
  "Hidden",
  "Underline",
  "Shading",
  "Superscript or subscript",
  "Character spacing",
  "Position",
  "Align left",
  "Align center",
  "Align right",
  "Justify",
  "Outline level",
  "Indent",
  "Spacing",
  "Line and page breaks",
  "a picture, a note or another object",
  "a paragraph mark that has to stay",
  "{status}. The search stopped early: there may be more.",
  "Nothing was replaced: the search takes too much work. Make it simpler, or look in less.",
  "There is no such special character.",
  "A bracket is missing or empty.",
  "A range goes from the first character to the last, as in [a-z].",
  "There is nothing there to repeat, or its numbers are wrong.",
  "There is no such part in parentheses.",
  "The text to find is not complete.",
] as const;

type NavigationMessage = (typeof navigationMessages)[number];

/** Translations of the navigation's strings, by their English text (`navigationMessages`). */
export type NavigationMessages = Partial<Readonly<Record<NavigationMessage, string>>>;

type T = (message: NavigationMessage, values?: Record<string, string | number>) => string;
/** The panels' translator, from `FoliNavigation`. */
const NavigationT = createContext<T>((message, values) => translate(undefined, message, values));

export interface FoliNavigationProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** No replacing, and no changing bookmarks. */
  readOnly?: boolean | undefined;
  /** Its strings in another language, by their English text (`navigationMessages`). */
  messages?: NavigationMessages | undefined;
  /** The unit its Paragraph dialog shows, as `FoliToolbar`'s. Default: the reader's region's. */
  units?: LengthUnit | undefined;
}

type PanelMode = "find" | "replace" | "goTo";

/** What each refusal is called in the panel's report. */
const REFUSALS: Record<ReplaceRefusal, NavigationMessage> = {
  locked: "locked content",
  control: "a content control",
  field: "across a field's edge",
  "field-code": "a field code",
  deleted: "deleted text",
  object: "a picture, a note or another object",
  mark: "a paragraph mark that has to stay",
  stale: "changed text",
  refused: "could not be changed",
};

/** Why a query or a replacement cannot be read. */
const PROBLEMS: Record<FindProblem, NavigationMessage> = {
  code: "There is no such special character.",
  bracket: "A bracket is missing or empty.",
  range: "A range goes from the first character to the last, as in [a-z].",
  repeat: "There is nothing there to repeat, or its numbers are wrong.",
  group: "There is no such part in parentheses.",
  pattern: "The text to find is not complete.",
};

/** What the panel looks for, and how. */
interface Settings {
  query: string;
  matchCase: boolean;
  wholeWord: boolean;
  wildcards: boolean;
  matchPrefix: boolean;
  matchSuffix: boolean;
  ignorePunctuation: boolean;
  ignoreSpace: boolean;
  place: "all" | "selection" | FindPlace;
  /** With `place` "selection": what was selected when it was picked. */
  within?: FindRange | undefined;
  format?: FindFormat | undefined;
  /** `format` was read from the text, not named by the user. */
  similar?: boolean;
}
const PLAIN: Settings = {
  query: "",
  matchCase: false,
  wholeWord: false,
  wildcards: false,
  matchPrefix: false,
  matchSuffix: false,
  ignorePunctuation: false,
  ignoreSpace: false,
  place: "all",
};
/** What is ticked only without wildcards, as in Word: a pattern says these itself. */
const WORDS = [
  ["matchPrefix", "Match prefix"],
  ["matchSuffix", "Match suffix"],
  ["ignorePunctuation", "Ignore punctuation"],
  ["ignoreSpace", "Ignore spaces"],
] as const;
const PLACES = [
  ["all", "Everywhere"],
  ["body", "Main text"],
  ["headers", "Headers and footers"],
  ["notes", "Footnotes and endnotes"],
  ["textBoxes", "Text boxes"],
  ["selection", "Selection"],
] as const;

/** The settings as core's options; `within` is where the selection picked is by now. */
function optionsOf(settings: Settings, within: FindRange | null): FindOptions {
  const { wildcards, place, format } = settings;
  const words = wildcards
    ? {}
    : {
        matchCase: settings.matchCase,
        wholeWord: settings.wholeWord,
        ...Object.fromEntries(WORDS.filter(([key]) => settings[key]).map(([key]) => [key, true])),
      };
  return {
    codes: true,
    ...words,
    ...(wildcards ? { wildcards } : {}),
    ...(format ? { format } : {}),
    ...(place === "selection"
      ? { within: within ?? { story: null, ranges: [] } }
      : place === "all"
        ? {}
        : { in: [place] }),
  };
}
const looks = (settings: Settings) => !!settings.query || !!settings.format;

/** `range` where `transactions` leave it: what is typed at its ends is in it. */
function mapRange(range: FindRange, transactions: readonly Transaction[]): FindRange {
  let { ranges } = range;
  for (const tr of transactions) {
    if (!tr.docChanged) continue;
    // A story's positions through the change: core's, not in its published types.
    const inStory = tr.mapping as unknown as { storyMapping(id: string): typeof tr.mapping };
    const mapping = range.story === null ? tr.mapping : inStory.storyMapping(range.story);
    ranges = ranges.map(([from, to]) => [mapping.map(from, -1), mapping.map(to, 1)] as const);
  }
  return ranges === range.ranges ? range : { ...range, ranges };
}

type Where = "header" | "footer" | "footnote" | "endnote" | "textBox";
const WHERE: Record<string, Where> = {
  header: "header",
  footer: "footer",
  footnote: "footnote",
  endnote: "endnote",
  textBox: "textBox",
};

const POSITION_IN: Record<Where, NavigationMessage> = {
  header: "{position} of {count}, in a header",
  footer: "{position} of {count}, in a footer",
  footnote: "{position} of {count}, in a footnote",
  endnote: "{position} of {count}, in an endnote",
  textBox: "{position} of {count}, in a text box",
};

const NOT_SHOWN: Record<Where, NavigationMessage> = {
  header: "This match is in a header no page shows.",
  footer: "This match is in a footer no page shows.",
  footnote: "This match is in a footnote no page shows.",
  endnote: "This match is in an endnote no page shows.",
  textBox: "This match is in a text box no page shows.",
};

/** The text selected now, in the story open or the body. */
function activeState(body: Editor): { story: string | null; state: EditorState } {
  const open = body.storyView?.open?.id ?? null;
  const story = open ? body.story(open) : null;
  return story ? { story: open, state: story.state } : { story: null, state: body.state };
}

function isSelected(body: Editor, match: FindMatch): boolean {
  const { story, state } = activeState(body);
  const { from, to } = state.selection;
  return story === match.story && from === match.from && to === match.to;
}

/**
 * `match` where `transactions` leave it, or null when they changed it or its story: until the next
 * search the marks follow the text and Enter goes where they are.
 */
function mapMatch(
  match: FindMatch,
  transactions: readonly Transaction[],
  stories: ReadonlySet<string>,
): FindMatch | null {
  if (match.story !== null) return stories.has(match.story) ? null : match;
  let { from, to } = match;
  for (const tr of transactions)
    for (const map of tr.mapping.maps) {
      // Anything a step changes inside it (an edit of the same length too) ends it as a match.
      let touched = false;
      map.forEach((start, end) => {
        if (start < to && end > from) touched = true;
      });
      if (touched) return null;
      from = map.map(from, 1);
      to = map.map(to, -1);
    }
  return from === match.from ? match : { ...match, from, to };
}

/** What the document shows has changed: another search is due. */
function searchKey(state: EditorState): readonly unknown[] {
  const envelope = wordContext(state)?.envelope;
  return [
    state.doc,
    envelope?.stories,
    envelope?.controls,
    envelope?.comments,
    // What formatting is looked for in is what they give.
    envelope?.styles,
    envelope?.defaults,
    envelope?.theme,
    trackState(state)?.view,
    trackState(state)?.markup,
    fieldCodesShown(state),
  ];
}

function reportText(t: T, { replaced, refused, stopped, problem }: ReplaceReport): string {
  if (problem) return t(PROBLEMS[problem]);
  if (stopped)
    return t(
      "Nothing was replaced: the search takes too much work. Make it simpler, or look in less.",
    );
  const done = t("Replaced {count}.", { count: replaced });
  if (!refused.length) return done;
  const reasons = [...new Set(refused.map((r) => t(REFUSALS[r.reason])))].join(", ");
  return `${done} ${t("{count} left as they are: {reasons}.", { count: refused.length, reasons })}`;
}

/**
 * Word's navigation for an editor: the find and replace panel (Ctrl+F, Ctrl+H, with Go to on
 * Ctrl+G; F3 and Shift+F3 go to the next and previous match), the bookmarks dialog (Ctrl+Shift+F5)
 * and the outline. The keys are taken only while the focus is in the document or in these panels:
 * elsewhere on the page Ctrl+F stays the browser's. The toolbar's Navigate menu opens them too.
 */
export function FoliNavigation({
  editor: given,
  readOnly = false,
  messages: ownMessages,
  units,
}: FoliNavigationProps) {
  const messages = useMessages(ownMessages);
  const lang = useLang();
  const t = useCallback<T>((message, values) => translate(messages, message, values), [messages]);
  const body = useEditorOrContext(given, "FoliNavigation");
  const active = useActiveEditor(body);
  const [panel, setPanel] = useState<PanelMode | null>(null);
  const [request, setRequest] = useState(0);
  const [bookmarks, setBookmarks] = useState(false);
  const [outline, setOutline] = useState(false);
  const [settings, setSettings] = useState(PLAIN);
  /** Where the focus goes back to. */
  const restore = useRef<HTMLElement | null>(null);
  const live = useRef(settings);
  live.current = settings;
  /** Where the selection picked to look in is by now: the open panel moves it with the text. */
  const within = useRef<FindRange | null>(null);

  const remember = useCallback(() => {
    const element = typeof document === "undefined" ? null : document.activeElement;
    // Inside the panels the focus already has a place to go back to.
    if (
      element instanceof HTMLElement &&
      element !== document.body &&
      !element.closest("[data-foli-navigation]")
    )
      restore.current = element;
  }, []);
  const giveBack = useCallback(() => {
    const element = restore.current;
    restore.current = null;
    if (element?.isConnected && !element.closest("[aria-readonly=true]")) element.focus();
    else body.storyView?.focus();
  }, [body]);

  useEffect(() => {
    const step = (backward: boolean) => {
      const current = live.current;
      if (!looks(current)) return false;
      const matches = findAll(body, current.query, optionsOf(current, within.current));
      const target = nextMatch(body, matches, backward);
      if (target) goTo(body, target, { focus: true });
      return true;
    };
    const handler = (asked: NavigationRequest, query?: string): boolean => {
      if (asked === "next" || asked === "previous") {
        // With the panel open its own buttons' logic runs through the keys it handles.
        if (step(asked === "previous")) return true;
        remember();
        setPanel("find");
        setRequest((n) => n + 1);
        return true;
      }
      const similar = asked === "similar" ? similarFormat(activeState(body).state) : null;
      remember();
      if (asked === "bookmarks") {
        setBookmarks(true);
        setRequest((n) => n + 1);
      } else if (asked === "outline") setOutline((open) => !open);
      else {
        // What is selected is what to find, as in Word.
        const { state } = activeState(body);
        const { from, to, empty } = state.selection;
        const text = empty ? "" : state.doc.textBetween(from, to, "\n");
        // The formatting "similar" looked for is that search's: another one starts without it.
        setSettings((current) =>
          current.similar && asked !== "goTo"
            ? { ...current, format: undefined, similar: false }
            : current,
        );
        if (similar) setSettings({ ...PLAIN, format: similar, similar: true });
        else if (asked === "objects") setSettings({ ...PLAIN, query: "^g" });
        else {
          const wanted =
            query ?? (text && text.length < 256 && !text.includes("\n") ? text : undefined);
          // Text to find is itself: a `^` or a `*` in it stands for nothing.
          const typed = (current: Settings) => {
            const codes = withCodes(wanted ?? "");
            return current.wildcards ? codes.replace(/[\\()[\]{}<>?*@]/g, "\\$&") : codes;
          };
          if (wanted !== undefined)
            setSettings((current) => ({ ...current, query: typed(current) }));
        }
        setPanel(
          asked === "similar" || asked === "objects" || (asked === "replace" && readOnly)
            ? "find"
            : asked,
        );
        setRequest((n) => n + 1);
      }
      return true;
    };
    body.navigation = handler;
    return () => {
      if (body.navigation === handler) body.navigation = null;
    };
  }, [body, readOnly, remember]);

  return (
    <NavigationT.Provider value={t}>
      <MessagesContext.Provider value={messages as ToolbarMessages | undefined}>
        <div className="foli-navigation" data-foli-navigation="" lang={lang}>
          {panel && (
            <FindPanel
              body={body}
              mode={panel}
              request={request}
              readOnly={readOnly}
              settings={settings}
              within={within}
              units={units}
              onSettings={setSettings}
              onMode={setPanel}
              onBookmarks={() => {
                setBookmarks(true);
                setRequest((n) => n + 1);
              }}
              onClose={() => {
                setPanel(null);
                // Nothing follows the selection picked while the panel is away.
                within.current = null;
                if (settings.place === "selection")
                  setSettings({ ...settings, place: "all", within: undefined });
                giveBack();
              }}
            />
          )}
          {bookmarks && (
            <BookmarksDialog
              body={body}
              active={active}
              readOnly={readOnly}
              request={request}
              onClose={(moved) => {
                setBookmarks(false);
                if (!moved) giveBack();
                else restore.current = null;
              }}
            />
          )}
          {outline && (
            <OutlinePanel
              body={body}
              onClose={() => {
                setOutline(false);
                giveBack();
              }}
            />
          )}
        </div>
      </MessagesContext.Provider>
    </NavigationT.Provider>
  );
}

interface FindPanelProps {
  body: Editor;
  mode: PanelMode;
  request: number;
  readOnly: boolean;
  settings: Settings;
  within: React.RefObject<FindRange | null>;
  units: LengthUnit | undefined;
  onSettings(change: (settings: Settings) => Settings): void;
  onMode(mode: PanelMode): void;
  onBookmarks(): void;
  onClose(): void;
}

interface Found {
  matches: readonly FindMatch[];
  current: FindMatch | null;
  /** Whether the view goes to `current`: not when the document changed under the search. */
  scroll: boolean;
  /** The document changed since `matches` were found: only `current` is known to be right. */
  stale?: boolean;
  /** The search took too much work: `matches` may not be all. */
  stopped?: boolean;
  problem?: FindProblem | null;
}

/** How long typing in the document pauses before the matches are looked for again, in ms. */
const RESEARCH_DELAY = 300;

/** The find, replace and go to panel: not modal, the document stays usable beside it. */
function FindPanel({
  body,
  mode: asked,
  request,
  readOnly,
  settings,
  within,
  units,
  onSettings,
  onMode,
  onBookmarks,
  onClose,
}: FindPanelProps) {
  const t = useContext(NavigationT);
  // Replace is not offered once the editor turns read-only under an open panel.
  const mode = readOnly && asked === "replace" ? "find" : asked;
  const id = useId();
  const input = useRef<HTMLInputElement>(null);
  const replaceInput = useRef<HTMLInputElement>(null);
  const { query, format } = settings;
  const searching = looks(settings);
  const set = useCallback(
    (change: Partial<Settings>) => onSettings((current) => ({ ...current, ...change })),
    [onSettings],
  );
  const [replacement, setReplacement] = useState("");
  /** Formatting for what replaces the text. */
  const [give, setGive] = useState<FindFormat | undefined>();
  const [more, setMore] = useState(false);
  const [dialog, setDialog] = useState<{
    part: "font" | "paragraph";
    give: boolean;
    from: HTMLElement;
  } | null>(null);
  const [found, setFound] = useState<Found>({ matches: [], current: null, scroll: false });
  const [message, setMessage] = useState("");
  const [version, setVersion] = useState(0);
  const picked = useRef<FindRange | undefined>(undefined);
  if (picked.current !== settings.within) {
    picked.current = settings.within;
    within.current = settings.within ?? null;
  }
  const options = useCallback(() => optionsOf(settings, within.current), [settings, within]);
  const lookFor = useCallback(() => search(body, query, options()), [body, query, options]);
  // Comments are searched apart, as Word's "Main document" leaves them out (19.2).
  // biome-ignore lint/correctness/useExhaustiveDependencies: `version` stands for the document
  const comments = useMemo(
    // A comment is in no place to look in but the whole, and has no formatting to compare.
    () =>
      query && settings.place === "all" && !format
        ? searchInComments(body, query, options())
        : { matches: [], stopped: false },
    [body, settings, version],
  );
  const inComments = comments.matches;

  const [focusing, setFocusing] = useState(0);
  // biome-ignore lint/correctness/useExhaustiveDependencies: each request focuses the panel again
  useEffect(() => {
    input.current?.focus();
    input.current?.select();
  }, [request, focusing]);

  // Searched again when what the document shows changes, once typing there pauses.
  useEffect(() => {
    let key = searchKey(body.state);
    let timer: ReturnType<typeof setTimeout> | undefined;
    const unsubscribe = body.subscribe((state, transactions) => {
      const next = searchKey(state);
      if (within.current) {
        if (transactions.length) within.current = mapRange(within.current, transactions);
        // Another document: nothing of the old one's selection is in it.
        else if (next[0] !== key[0]) set({ place: "all", within: undefined });
      }
      if (transactions.some((tr) => tr.docChanged)) {
        const stories = new Set<string>();
        for (const tr of transactions)
          for (const step of tr.steps) if (step instanceof StoryStep) stories.add(step.id);
        // Only the current match follows the text at once: the rest waits for the search, and
        // meanwhile is not marked where it no longer is.
        setFound((found) => {
          if (!found.matches.length) return found;
          const current = found.current && mapMatch(found.current, transactions, stories);
          if (found.stale && current === found.current) return found;
          return { ...found, current, scroll: false, stale: true };
        });
      }
      if (next.some((value, i) => value !== key[i])) {
        clearTimeout(timer);
        timer = setTimeout(() => setVersion((n) => n + 1), RESEARCH_DELAY);
      }
      key = next;
    });
    return () => {
      clearTimeout(timer);
      unsubscribe();
    };
  }, [body, set, within]);

  // A new search goes to the match at or after the selection.
  useEffect(() => {
    const { matches, stopped, problem } = lookFor();
    setFound({
      matches,
      stopped,
      problem,
      current: matches.find((m) => isSelected(body, m)) ?? nextMatch(body, matches),
      scroll: true,
    });
  }, [body, lookFor]);
  // The document changed: the same search again, the current match kept if it is still there,
  // and the view left where the person typing has it.
  // biome-ignore lint/correctness/useExhaustiveDependencies: `version` stands for the document
  useEffect(() => {
    if (!version) return;
    const { matches, stopped, problem } = lookFor();
    setFound(({ current }) => ({
      matches,
      stopped,
      problem,
      current:
        (current &&
          matches.find(
            (m) => m.story === current.story && m.from === current.from && m.to === current.to,
          )) ??
        null,
      scroll: false,
    }));
  }, [version]);
  // biome-ignore lint/correctness/useExhaustiveDependencies: a new search says nothing of the last
  useEffect(() => setMessage(""), [settings]);

  // With the count shown, in the same frame.
  useIsomorphicLayoutEffect(() => {
    const { stale, current, scroll } = found;
    const matches = stale ? (current ? [current] : []) : found.matches;
    body.storyView?.showMatches(
      searching ? { query, ...options(), current, scroll, matches } : null,
    );
  }, [body, query, searching, options, found]);
  useEffect(() => () => body.storyView?.showMatches(null), [body]);

  const show = (now: Omit<Found, "current" | "scroll">, current: FindMatch | null) => {
    setFound({ ...now, stale: false, current, scroll: true });
    if (current && !goTo(body, current)) setMessage(t(NOT_SHOWN[storyName(body, current)]));
    else setMessage("");
  };
  /** The matches as the document is now, and the current one among them. */
  const now = (): Found => {
    if (!found.stale) return found;
    const { matches, stopped, problem } = lookFor();
    const was = found.current;
    const current =
      (was &&
        matches.find((m) => m.story === was.story && m.from === was.from && m.to === was.to)) ??
      null;
    return { matches, stopped, problem, current, scroll: false };
  };
  const step = (backward: boolean) => {
    const fresh = now();
    const { matches, current } = fresh;
    const first = !backward && current && !isSelected(body, current);
    show(fresh, first ? current : nextMatch(body, matches, backward));
  };
  const replaceCurrent = () => {
    const there = now();
    const { current } = there;
    if (!current) return;
    if (!isSelected(body, current)) {
      show(there, current);
      return;
    }
    const report = replace(body, current, replacement, { ...options(), give, query });
    if (report.problem) return setMessage(reportText(t, report));
    const fresh = lookFor();
    show(fresh, nextMatch(body, fresh.matches));
    setMessage(reportText(t, report));
  };
  const all = () => {
    const report = replaceAll(body, query, replacement, { ...options(), give });
    if (report.problem || report.stopped) return setMessage(reportText(t, report));
    // What is left at once, as after Replace: not the replaced text for a moment.
    const { matches, stopped, problem } = lookFor();
    setFound({ matches, stopped, problem, current: nextMatch(body, matches), scroll: false });
    setMessage(reportText(t, report));
  };

  /** Selects the text comment `id` (or the comment it replies to) is on. */
  const toComment = (id: number) => {
    const byId = new Map((wordContext(body.state)?.envelope.comments ?? []).map((c) => [c.id, c]));
    let root = byId.get(id);
    const seen = new Set<number>();
    while (root?.parent !== undefined && byId.has(root.parent) && !seen.has(root.id)) {
      seen.add(root.id);
      root = byId.get(root.parent);
    }
    const a = root && commentAnchors(body.state.doc).get(root.id);
    const from = a?.start ?? a?.reference;
    const to = a?.end ?? a?.reference;
    if (from === undefined || to === undefined || !goTo(body, { story: null, from, to }))
      setMessage(t("This comment is on no text the pages show."));
    else setMessage("");
  };
  const allInComments = () => {
    const report = replaceInComments(body, query, replacement, { ...options(), give });
    const { replaced, refused } = report;
    if (report.problem || report.stopped)
      return setMessage(reportText(t, { ...report, refused: [] }));
    setMessage(
      refused
        ? t("Replaced {count} in comments. {refused} left as they are.", {
            count: replaced,
            refused,
          })
        : t("Replaced {count} in comments.", { count: replaced }),
    );
    // The list goes once nothing is left to find: the focus stays in the panel.
    replaceInput.current?.focus();
  };

  const onKeyDown = (event: KeyboardEvent) => {
    const name = keyName(event.nativeEvent);
    const modes: Record<string, PanelMode> = { "Mod-f": "find", "Mod-g": "goTo" };
    if (!readOnly) modes["Mod-h"] = "replace";
    const next = Object.hasOwn(modes, name) ? modes[name] : undefined;
    if (name === "Escape") onClose();
    else if (next) {
      onMode(next);
      setFocusing((n) => n + 1);
    } else if (name === "F3" || name === "Shift-F3") step(name !== "F3");
    else if (name === "Shift-Enter" && (event.target as Element).tagName === "INPUT") step(true);
    else if (name === "Mod-Shift-F5") onBookmarks();
    else return;
    event.preventDefault();
  };

  const onTabKey = (event: KeyboardEvent) => {
    const step = event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0;
    if (!step) return;
    event.preventDefault();
    const at = tabs.findIndex(([value]) => value === mode);
    const [next] = tabs[(at + step + tabs.length) % tabs.length] as [PanelMode, string];
    onMode(next);
    (event.currentTarget.querySelector(`[id$="-tab-${next}"]`) as HTMLElement | null)?.focus();
  };

  /** Puts a special character in a field, where the caret was. */
  const insert = (code: string, into: "find" | "with") => {
    const field = (into === "find" ? input : replaceInput).current;
    const value = into === "find" ? query : replacement;
    const from = field?.selectionStart ?? value.length;
    const to = field?.selectionEnd ?? from;
    const next = value.slice(0, from) + code + value.slice(to);
    if (into === "find") set({ query: next });
    else setReplacement(next);
    field?.focus();
    // Inside what is to be filled in: `[-]`, `()`.
    const caret = from + (/^[[({]/.test(code) ? 1 : code.length);
    requestAnimationFrame(() => field?.setSelectionRange(caret, caret));
  };
  const pickPlace = (place: Settings["place"]) => {
    if (place !== "selection") return set({ place, within: undefined });
    const { story, state } = activeState(body);
    if (state.selection.empty) return setMessage(t("Select the text to look in first."));
    const ranges = state.selection.ranges.map(({ from, to }) => [from, to] as const);
    set({ place, within: { story, ranges } });
  };
  /** What is on that the closed part of the panel would hide. */
  const summary = [
    ...(settings.wildcards ? [t("Wildcards")] : []),
    ...(settings.wildcards ? [] : WORDS.filter(([key]) => settings[key]).map(([, l]) => t(l))),
    ...(settings.place === "all"
      ? []
      : PLACES.filter(([key]) => key === settings.place).map(([, l]) => t(l))),
    ...(format
      ? [
          settings.similar
            ? t("Similar formatting: {formatting}", {
                formatting: formatText(t, body, format, true),
              })
            : formatText(t, body, format),
        ]
      : []),
  ].join(", ");
  const given = formatText(t, body, give);
  const none = !found.matches.length;
  const check = (
    key: "matchCase" | "wholeWord" | "wildcards" | (typeof WORDS)[number][0],
    label: NavigationMessage,
    disabled = false,
  ) => (
    <label key={key} className="foli-find-option">
      <input
        type="checkbox"
        checked={settings[key] && !disabled}
        disabled={disabled}
        onChange={(event) => set({ [key]: event.target.checked })}
      />
      {t(label)}
    </label>
  );

  const position = found.current ? found.matches.indexOf(found.current) + 1 : 0;
  const counted =
    message ||
    (!searching
      ? ""
      : found.problem
        ? t(PROBLEMS[found.problem])
        : found.matches.length && !position
          ? t("{count} found", { count: found.matches.length })
          : found.matches.length
            ? t(
                found.current?.story
                  ? POSITION_IN[storyName(body, found.current)]
                  : "{position} of {count}",
                {
                  position,
                  count: found.matches.length,
                },
              )
            : t("No results"));
  // A part of the count must not read as all of it.
  const status =
    !message && (found.stopped || comments.stopped)
      ? t("{status}. The search stopped early: there may be more.", { status: counted })
      : counted;
  // Comments are counted in the status too: it is what a screen reader hears.
  const statusText =
    !message && inComments.length
      ? t("{status}, {count} in comments", { status, count: inComments.length })
      : status;
  const tabs: [PanelMode, string][] = [
    ["find", t("Find")],
    ...(readOnly ? [] : ([["replace", t("Replace")]] as [PanelMode, string][])),
    ["goTo", t("Go to")],
  ];

  const panel = (
    // biome-ignore lint/a11y/noStaticElementInteractions: the dialog's own keys, as the toolbar's
    <div
      role="dialog"
      hidden={dialog !== null}
      aria-label={t("Find and replace")}
      className="foli-link-dialog foli-find-panel"
      onKeyDown={onKeyDown}
    >
      <div className="foli-find-modes">
        <div role="tablist" aria-label={t("What to do")} onKeyDown={onTabKey}>
          {tabs.map(([value, label]) => (
            <button
              key={value}
              id={`${id}-tab-${value}`}
              type="button"
              role="tab"
              aria-selected={mode === value}
              aria-controls={`${id}-panel`}
              tabIndex={mode === value ? 0 : -1}
              onClick={() => onMode(value)}
            >
              {label}
            </button>
          ))}
        </div>
        <button type="button" onClick={onClose}>
          {t("Close")}
        </button>
      </div>
      <div role="tabpanel" id={`${id}-panel`} aria-labelledby={`${id}-tab-${mode}`}>
        {mode === "goTo" ? (
          <GoToForm body={body} first={input} onDone={onClose} />
        ) : (
          <form
            className="foli-find-form"
            noValidate
            onSubmit={(event: FormEvent) => {
              event.preventDefault();
              step(false);
            }}
          >
            <label htmlFor={`${id}-find`}>{t("Find what")}</label>
            <input
              ref={input}
              id={`${id}-find`}
              type="text"
              value={query}
              aria-invalid={!!found.problem || undefined}
              aria-describedby={summary ? `${id}-find-more` : undefined}
              onChange={(event) => set({ query: event.target.value })}
            />
            {summary && (
              <p id={`${id}-find-more`} className="foli-find-summary">
                {summary}
              </p>
            )}
            {mode === "replace" && (
              <>
                <label htmlFor={`${id}-with`}>{t("Replace with")}</label>
                <input
                  ref={replaceInput}
                  id={`${id}-with`}
                  type="text"
                  value={replacement}
                  aria-describedby={given ? `${id}-with-more` : undefined}
                  onChange={(event) => setReplacement(event.target.value)}
                />
                {given && (
                  <p id={`${id}-with-more`} className="foli-find-summary">
                    {given}
                  </p>
                )}
              </>
            )}
            {check("matchCase", "Match case", settings.wildcards)}
            {check("wholeWord", "Whole words", settings.wildcards)}
            <button
              type="button"
              aria-expanded={more}
              aria-controls={more ? `${id}-more` : undefined}
              onClick={() => setMore(!more)}
            >
              {t("More")}
            </button>
            {more && (
              <div id={`${id}-more`} className="foli-find-more">
                {check("wildcards", "Wildcards")}
                {WORDS.map(([key, label]) => check(key, label, settings.wildcards))}
                <div className="foli-find-more">
                  <label htmlFor={`${id}-place`}>{t("Look in")}</label>
                  <select
                    id={`${id}-place`}
                    value={settings.place}
                    onChange={(event) => pickPlace(event.target.value as Settings["place"])}
                  >
                    {PLACES.map(([key, label]) => (
                      <option key={key} value={key}>
                        {t(label)}
                      </option>
                    ))}
                  </select>
                  {settings.place === "selection" && (
                    <button type="button" onClick={() => pickPlace("selection")}>
                      {t("Use the text selected now")}
                    </button>
                  )}
                </div>
                {(mode === "replace" ? [false, true] : [false]).map((forGive) => (
                  <FindFormatting
                    key={String(forGive)}
                    t={t}
                    body={body}
                    give={forGive}
                    wildcards={settings.wildcards}
                    format={forGive ? give : format}
                    onInsert={(code) => insert(code, forGive ? "with" : "find")}
                    onFormat={(next) =>
                      forGive ? setGive(next) : set({ format: next, similar: false })
                    }
                    onDialog={(part, from) => setDialog({ part, give: forGive, from })}
                  />
                ))}
              </div>
            )}
            {/* Off they keep the focus: the last match replaced turns them off under it. */}
            <button
              type="button"
              aria-disabled={none || undefined}
              onClick={() => none || step(true)}
            >
              {t("Previous")}
            </button>
            <button type="submit" aria-disabled={none || undefined}>
              {t("Next")}
            </button>
            {mode === "replace" && (
              <>
                <button
                  type="button"
                  aria-disabled={!found.current || undefined}
                  onClick={() => found.current && replaceCurrent()}
                >
                  {t("Replace")}
                </button>
                <button
                  type="button"
                  aria-disabled={none || undefined}
                  onClick={() => none || all()}
                >
                  {t("Replace all")}
                </button>
              </>
            )}
            <p role="status" className="foli-find-status">
              {statusText}
            </p>
            {inComments.length > 0 && (
              <CommentMatches
                body={body}
                matches={inComments}
                onGo={toComment}
                onReplace={mode === "replace" ? allInComments : null}
              />
            )}
          </form>
        )}
      </div>
    </div>
  );
  return (
    <>
      {panel}
      {dialog && (
        <FormatDialog
          part={dialog.part}
          body={body}
          format={dialog.give ? give : format}
          unit={units ?? defaultUnit()}
          onClose={(next, away) => {
            if (dialog.give) setGive(next);
            else if (next !== format) set({ format: next, similar: false });
            setDialog(null);
            // After a press elsewhere the focus is there.
            if (!away) requestAnimationFrame(() => dialog.from.focus());
          }}
        />
      )}
    </>
  );
}

/** The comments a search found text in: one button each, going to the text it is on. */
function CommentMatches({
  body,
  matches,
  onGo,
  onReplace,
}: {
  body: Editor;
  matches: readonly CommentMatch[];
  onGo(id: number): void;
  onReplace: (() => void) | null;
}) {
  const t = useContext(NavigationT);
  const comments = wordContext(body.state)?.envelope.comments ?? [];
  const ids = [...new Set(matches.map((m) => m.comment))];
  return (
    <section className="foli-find-comments" aria-label={t("Found in comments")}>
      <p aria-hidden="true">{t("{count} in comments", { count: matches.length })}</p>
      <ul>
        {ids.map((id) => {
          const comment = comments.find((c) => c.id === id);
          const text = (comment?.content ?? [])
            .map((b) => (b.content ?? []).map((n) => n.text ?? "").join(""))
            .join(" ");
          return (
            <li key={id}>
              <button type="button" onClick={() => onGo(id)}>
                {`${comment?.author ?? ""}: ${text.length > 60 ? `${text.slice(0, 59)}…` : text}`}
              </button>
            </li>
          );
        })}
      </ul>
      {onReplace && (
        <button type="button" onClick={onReplace}>
          {t("Replace in comments")}
        </button>
      )}
    </section>
  );
}

const storyName = (body: Editor, match: FindMatch): Where =>
  WHERE[wordContext(body.state)?.stories.get(match.story ?? "")?.kind ?? ""] ?? "textBox";

/** Go to a page, a bookmark or a heading. */
function GoToForm({
  body,
  first,
  onDone,
}: {
  body: Editor;
  first: React.RefObject<HTMLInputElement | null>;
  onDone(): void;
}) {
  const t = useContext(NavigationT);
  const id = useId();
  const [kind, setKind] = useState<"page" | "bookmark" | "heading">("page");
  const [page, setPage] = useState("1");
  const [failed, setFailed] = useState(false);
  const [marks] = useState(() => listBookmarks(body));
  const [headings] = useState(() => documentOutline(body.state));
  const [picked, setPicked] = useState("0");
  const go = (event: FormEvent) => {
    event.preventDefault();
    const view = body.storyView;
    const at = Number(picked);
    const mark = marks[at];
    const heading = headings[at];
    const done =
      kind === "page"
        ? !!view?.goToPage(Number(page), { focus: true })
        : kind === "bookmark"
          ? !!mark && goTo(body, mark, { focus: true })
          : !!heading &&
            goTo(
              body,
              { story: null, from: heading.pos + 1, to: heading.pos + 1 },
              { focus: true },
            );
    if (done) onDone();
    else setFailed(true);
  };
  const options =
    kind === "bookmark" ? marks.map((m) => m.name) : headings.map((entry) => entry.text);
  return (
    <form noValidate onSubmit={go}>
      <label htmlFor={`${id}-kind`}>{t("Go to what")}</label>
      <select
        id={`${id}-kind`}
        value={kind}
        onChange={(event) => {
          setKind(event.target.value as typeof kind);
          setPicked("0");
          setFailed(false);
        }}
      >
        <option value="page">{t("Page")}</option>
        <option value="bookmark">{t("Bookmark")}</option>
        <option value="heading">{t("Heading")}</option>
      </select>
      {kind === "page" ? (
        <>
          <label htmlFor={`${id}-page`}>{t("Page number")}</label>
          <input
            ref={first}
            id={`${id}-page`}
            type="text"
            inputMode="numeric"
            value={page}
            onChange={(event) => {
              setPage(event.target.value);
              setFailed(false);
            }}
          />
        </>
      ) : (
        <>
          <label htmlFor={`${id}-target`}>{t(kind === "bookmark" ? "Bookmark" : "Heading")}</label>
          <select
            id={`${id}-target`}
            value={picked}
            onChange={(event) => setPicked(event.target.value)}
          >
            {options.map((label, i) => (
              // biome-ignore lint/suspicious/noArrayIndexKey: two headings can read the same
              <option key={i} value={String(i)}>
                {label}
              </option>
            ))}
          </select>
        </>
      )}
      <button type="submit">{t("Go to")}</button>
      {failed && (
        <p className="foli-link-error" role="alert">
          {t("There is no such place.")}
        </p>
      )}
    </form>
  );
}

const BOOKMARK_ERRORS: Record<string, NavigationMessage> = {
  "invalid-name":
    "A bookmark's name starts with a letter and has only letters, digits and underscores (40 at most).",
  "no-place": "A bookmark cannot go here.",
  missing: "That bookmark is gone.",
  exists: "Another bookmark has that name.",
  refused: "The content here cannot change.",
};

/** The bookmarks: add (a name used moves it, as in Word), go to, rename, delete. */
function BookmarksDialog({
  body,
  active,
  readOnly,
  request,
  onClose,
}: {
  body: Editor;
  active: Editor;
  readOnly: boolean;
  request: number;
  onClose(moved: boolean): void;
}) {
  const t = useContext(NavigationT);
  const id = useId();
  const input = useRef<HTMLInputElement>(null);
  const [name, setName] = useState("");
  const [hidden, setHidden] = useState(false);
  const [error, setError] = useState("");
  const [list, setList] = useState<BookmarkInfo[]>(() => listBookmarks(body));
  const [picked, setPicked] = useState("");
  // biome-ignore lint/correctness/useExhaustiveDependencies: each request focuses it again
  useEffect(() => {
    input.current?.focus();
  }, [request]);
  // The list follows the document: the dialog is not modal, bookmarks change under it.
  useEffect(() => {
    setList(listBookmarks(body, { hidden }));
    let { doc } = body.state;
    let context = wordContext(body.state);
    return body.subscribe((state) => {
      if (state.doc === doc && wordContext(state) === context) return;
      doc = state.doc;
      context = wordContext(state);
      setList(listBookmarks(body, { hidden }));
    });
  }, [body, hidden]);
  const refresh = () => setList(listBookmarks(body, { hidden }));
  const outcome = (result: { ok: boolean; reason?: string }) => {
    const error = BOOKMARK_ERRORS[result.reason ?? ""];
    setError(result.ok || !error ? "" : t(error));
    refresh();
    return result.ok;
  };
  const chosen = list.find((b) => b.name === picked) ?? null;
  return (
    // biome-ignore lint/a11y/noStaticElementInteractions: Escape, as in the toolbar's dialogs
    <div
      role="dialog"
      aria-label={t("Bookmarks")}
      className="foli-link-dialog foli-find-panel foli-bookmarks"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form
        noValidate
        onSubmit={(event) => {
          event.preventDefault();
          if (!readOnly && outcome(insertBookmark(active, name.trim()))) {
            setPicked(name.trim());
            setName("");
          }
        }}
      >
        <label htmlFor={`${id}-name`}>{t("Bookmark name")}</label>
        <input
          ref={input}
          id={`${id}-name`}
          type="text"
          value={name}
          aria-invalid={error ? true : undefined}
          onChange={(event) => {
            setName(event.target.value);
            setError("");
          }}
        />
        <label htmlFor={`${id}-list`}>{t("Bookmarks")}</label>
        <select
          id={`${id}-list`}
          size={6}
          value={picked}
          onChange={(event) => {
            setPicked(event.target.value);
            setName(event.target.value);
            setError("");
          }}
        >
          {list.map((bookmark) => (
            <option key={bookmark.name} value={bookmark.name}>
              {bookmark.name}
              {bookmark.text ? `: ${bookmark.text.slice(0, 40)}` : ""}
            </option>
          ))}
        </select>
        <label className="foli-find-option">
          <input
            type="checkbox"
            checked={hidden}
            onChange={(event) => setHidden(event.target.checked)}
          />
          {t("Hidden bookmarks")}
        </label>
        {!readOnly && <button type="submit">{t("Add")}</button>}
        <button
          type="button"
          disabled={!chosen}
          onClick={() => {
            if (chosen && goTo(body, chosen, { focus: true })) onClose(true);
            else setError(t("No page shows that bookmark."));
          }}
        >
          {t("Go to")}
        </button>
        {!readOnly && (
          <>
            <button
              type="button"
              disabled={!chosen}
              onClick={() => {
                if (chosen && outcome(renameBookmark(body, chosen.name, name.trim())))
                  setPicked(name.trim());
              }}
            >
              {t("Rename")}
            </button>
            <button
              type="button"
              disabled={!chosen}
              onClick={() => {
                if (!chosen) return;
                // Refused (locked content): the bookmark stays picked, and the dialog says so.
                if (outcome({ ok: deleteBookmark(body, chosen.name), reason: "refused" })) {
                  setPicked("");
                  setName("");
                }
              }}
            >
              {t("Delete")}
            </button>
          </>
        )}
        <button type="button" onClick={() => onClose(false)}>
          {t("Close")}
        </button>
        {error && (
          <p className="foli-link-error" role="alert">
            {error}
          </p>
        )}
      </form>
    </div>
  );
}

/** The headings of the document; a press goes there. Up and Down move between them. */
function OutlinePanel({ body, onClose }: { body: Editor; onClose(): void }) {
  const t = useContext(NavigationT);
  const [entries, setEntries] = useState<OutlineEntry[]>([]);
  const list = useRef<HTMLOListElement>(null);
  const caret = useEditorState((state) => state.selection.from, { editor: body });
  useEffect(() => {
    const read = () => setEntries(documentOutline(body.state, body.storyView?.fieldLayout ?? null));
    read();
    let timer: ReturnType<typeof setTimeout> | undefined;
    let doc = body.state.doc;
    const unsubscribe = body.subscribe((state) => {
      if (state.doc === doc) return;
      doc = state.doc;
      clearTimeout(timer);
      // After the pages have settled: the entries show their numbers.
      timer = setTimeout(read, 150);
    });
    return () => {
      clearTimeout(timer);
      unsubscribe();
    };
  }, [body]);
  let current = -1;
  entries.forEach((entry, i) => {
    if (entry.pos < caret) current = i;
  });
  const onKeyDown = (event: KeyboardEvent) => {
    const step = event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0;
    if (event.key === "Escape") {
      // Its own: not Focus's too (37.6).
      event.preventDefault();
      onClose();
    } else if (step) {
      const buttons = [...(list.current?.querySelectorAll("button") ?? [])];
      const at = buttons.indexOf(document.activeElement as HTMLButtonElement);
      buttons[Math.max(0, Math.min(at + step, buttons.length - 1))]?.focus();
    } else return;
    event.preventDefault();
  };
  return (
    // biome-ignore lint/a11y/noNoninteractiveElementInteractions: the panel's keys
    <nav aria-label={t("Document outline")} className="foli-outline" onKeyDown={onKeyDown}>
      <div className="foli-outline-head">
        <h2>{t("Outline")}</h2>
        <button type="button" onClick={onClose}>
          {t("Close")}
        </button>
      </div>
      {entries.length ? (
        <ol ref={list}>
          {entries.map((entry, i) => (
            <li key={entry.pos} style={{ paddingInlineStart: `${(entry.level - 1) * 12}px` }}>
              <button
                type="button"
                aria-current={i === current ? "location" : undefined}
                onClick={() =>
                  goTo(
                    body,
                    { story: null, from: entry.pos + 1, to: entry.pos + 1 },
                    { focus: true },
                  )
                }
              >
                <span>
                  {entry.number ? `${entry.number} ` : ""}
                  {entry.text}
                </span>
                {entry.page && <span className="foli-outline-page">{entry.page}</span>}
              </button>
            </li>
          ))}
        </ol>
      ) : (
        <p>{t("No headings.")}</p>
      )}
    </nav>
  );
}
