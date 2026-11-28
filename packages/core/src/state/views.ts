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
