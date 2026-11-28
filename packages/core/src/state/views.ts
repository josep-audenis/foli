/**
 * Word's views (37.4, ADR-0020): how the app shows the document (Print Layout, Web Layout, Read
 * Mode), kept as a built-in plugin's state as the ruler's switch is: a setting, not a change of
 * the document (no step, nothing to undo). The view (`EditorView`'s `layout`) draws it; React's
 * `FoliCanvas` makes the view again for another layout on the same editor, so the document, its
 * history and the selection go on.
 */
import { type Command, type EditorState, Plugin, PluginKey } from "./state.js";
import { storyBody } from "./word.js";

/**
 * Print Layout (the pages), Web Layout (one flow at the window's width), Read Mode, Outline (the
 * body's headings and text as a tree, React's `FoliOutline`, 37.5).
 */
export type ViewLayout = "print" | "web" | "read" | "outline";

const LAYOUTS: readonly ViewLayout[] = ["print", "web", "read", "outline"];
const key = new PluginKey<ViewLayout>("viewLayout");

/** @internal The layout the document is shown in (built in; a story asks its body's). */
export const viewLayoutPlugin = (): Plugin<ViewLayout> =>
  new Plugin<ViewLayout>({
    key,
    state: {
      init: () => "print",
      apply: (tr, value) => (tr.getMeta(key) as ViewLayout | undefined) ?? value,
    },
  });

/** The layout the app shows the document in: the View tab's Views (`setViewLayout`). */
export const viewLayout = (state: EditorState): ViewLayout =>
  key.getState(storyBody(state)?.state ?? state) ?? "print";

/** Shows the document in `layout` (Word's View ▸ Views). False when it already is. */
export const setViewLayout =
  (layout: ViewLayout): Command =>
  (state, dispatch) => {
    const body = storyBody(state);
    if (body) return dispatch ? body.run(setViewLayout(layout)) : body.can(setViewLayout(layout));
    const now = key.getState(state);
    if (now === undefined || now === layout || !LAYOUTS.includes(layout)) return false;
    dispatch?.(state.tr.setMeta(key, layout));
    return true;
  };

/** A switch of how the app shows the document, kept as the layout is (no step, nothing to undo). */
function viewSetting(name: string) {
  const switchKey = new PluginKey<boolean>(name);
  const plugin = (): Plugin<boolean> =>
    new Plugin<boolean>({
      key: switchKey,
      state: {
        init: () => false,
        apply: (tr, value) => (tr.getMeta(switchKey) as boolean | undefined) ?? value,
      },
    });
  const on = (state: EditorState): boolean =>
    switchKey.getState(storyBody(state)?.state ?? state) === true;
  const set =
    (value: boolean | null): Command =>
    (state, dispatch) => {
      const body = storyBody(state);
      if (body) return dispatch ? body.run(set(value)) : body.can(set(value));
      const now = switchKey.getState(state);
      if (now === undefined || now === value) return false;
      dispatch?.(state.tr.setMeta(switchKey, value ?? !now));
      return true;
    };
  return { plugin, on, set };
}

const focus = viewSetting("focusMode");
const sideBySide = viewSetting("pagesSideBySide");

/** @internal Word's Focus (built in; a story asks its body's). */
export const focusModePlugin = focus.plugin;
/** @internal Multiple Pages (built in; a story asks its body's). */
export const sideBySidePlugin = sideBySide.plugin;

/**
 * Word's View ▸ Focus (37.6): the app shows the document alone, its toolbars, rulers and status
 * bar hidden, until it is turned off (Escape, in `FoliEditor`).
 */
export const focusModeOn = focus.on;
/** Turns Focus on (true), off (false) or over (null). False when it already is. */
export const setFocusMode = (on: boolean | null): Command => focus.set(on);
/** Word's View ▸ Zoom ▸ Multiple Pages (37.6): the pages side by side, as many as fit a row. */
export const pagesSideBySide = sideBySide.on;
/** Shows the pages side by side (true), one under another (false) or over (null). */
export const setPagesSideBySide = (on: boolean | null): Command => sideBySide.set(on);
