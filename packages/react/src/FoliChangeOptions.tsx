import {
  type AutoFormatRule,
  autoFormatted,
  type Command,
  type Editor,
  type PasteOffer,
  setAutoFormatRule,
  undoAutoFormat,
} from "@folijs/core";
import { dismissAutoFormat } from "@folijs/core/internal";
import { type ReactNode, useEffect, useRef, useState } from "react";
import { useActiveEditor, useEditorState, useIsomorphicLayoutEffect } from "./editor.js";
import { type Action, FoliToolbar, QuickAccessContext, type ToolbarMenu } from "./FoliToolbar.js";
import { toolbarIcons } from "./icons.js";
import type { ToolbarMessage, ToolbarMessages } from "./messages.js";
import { PASTE_LABELS } from "./PasteDialog.js";

export interface FoliChangeOptionsProps {
  /** The document's editor (the body's). */
  editor: Editor;
  messages?: ToolbarMessages | undefined;
  /** Only shown when the document can change. */
  disabled?: boolean | undefined;
}

/** By value: a new object at every change of the document. */
const same = <T extends object | null | undefined>(a: T, b: T) =>
  JSON.stringify(a) === JSON.stringify(b);

const STOP_LABELS: Readonly<Record<AutoFormatRule, ToolbarMessage>> = {
  lists: "Stop making lists automatically",
  borders: "Stop drawing border lines automatically",
  quotes: "Stop making curly quotes automatically",
  symbols: "Stop making symbols automatically",
  dashes: "Stop making dashes automatically",
};

/** Its button, as long as there is one: `onGone` just before it goes. */
function Shown({ onGone, children }: { onGone: () => void; children: ReactNode }) {
  const gone = useRef(onGone);
  gone.current = onGone;
  useIsomorphicLayoutEffect(() => () => gone.current(), []);
  return children;
}

/**
 * Word's button beside what was just changed (Phase 52, `.foli-change-options`): Paste Options after
 * a paste (how it looks, switched in place), AutoCorrect Options after an automatic change (take it
 * back, or stop doing it). Alt+Shift+F10 opens it from the document; Escape puts it away. It goes
 * with the next change of the user's.
 */
export function FoliChangeOptions({ editor: body, messages, disabled }: FoliChangeOptionsProps) {
  const editor = useActiveEditor(body);
  // In a story too: its own changes are told there, an offer made or put away at the body's.
  const offer = () => body.storyView?.pasteOffer ?? null;
  useEditorState(offer, { editor: body, isEqual: same });
  useEditorState(offer, { editor, isEqual: same });
  const paste = offer();
  const made = useEditorState((state) => autoFormatted(state), { editor, isEqual: same });
  const auto = paste ? null : made;
  const pos = disabled ? null : (paste?.pos ?? auto?.to ?? null);
  const box = useRef<HTMLDivElement>(null);
  /** The document's element, whose pages it is on. */
  const pages = useRef<Element | null>(null);
  const [at, setAt] = useState<{ x: number; y: number } | null>(null);
  useEffect(() => {
    if (pos === null) {
      setAt(null);
      return;
    }
    const doc = box.current?.ownerDocument ?? document;
    let frame = 0;
    const place = () => {
      frame = 0;
      const rect = body.storyView?.caretRect?.(pos);
      const width = doc.defaultView?.innerWidth ?? Number.POSITIVE_INFINITY;
      // Not over what covers the pages there (the ribbon, once it is scrolled under it).
      const hit = rect && doc.elementFromPoint?.(rect.left, (rect.top + rect.bottom) / 2);
      const page = hit?.closest(".foli-page");
      if (page) pages.current = page.closest("[role=textbox]");
      const seen = hit === undefined || !!page || !!box.current?.contains(hit);
      setAt((old) => {
        const next =
          rect && seen ? { x: Math.min(rect.right + 4, width - 48), y: rect.bottom + 4 } : null;
        return old && next && old.x === next.x && old.y === next.y ? old : next;
      });
    };
    const later = () => {
      if (!frame) frame = requestAnimationFrame(place);
    };
    later();
    const unsubscribe = editor.subscribe(later);
    doc.addEventListener("scroll", later, true);
    doc.defaultView?.addEventListener("resize", later);
    return () => {
      if (frame) cancelAnimationFrame(frame);
      unsubscribe();
      doc.removeEventListener("scroll", later, true);
      doc.defaultView?.removeEventListener("resize", later);
    };
  }, [body, editor, pos]);
  // With the button on the screen, not a moment after it.
  useIsomorphicLayoutEffect(() => {
    if (!at) return;
    const doc = box.current?.ownerDocument ?? document;
    // Word's key for it, from the document (not one another editor on the page has).
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "F10" || !event.altKey || !event.shiftKey || event.ctrlKey || event.metaKey)
        return;
      const text = (event.target as Element | null)?.closest?.("[role=textbox]");
      if (!text || (pages.current && !pages.current.contains(text))) return;
      const button = box.current?.querySelector("button");
      if (!button) return;
      event.preventDefault();
      button.focus();
      button.click();
    };
    doc.addEventListener("keydown", onKeyDown);
    return () => doc.removeEventListener("keydown", onKeyDown);
  }, [at]);
  const focus = () => body.storyView?.focus();
  // The button gone with the focus in it (its menu open while someone else changes that text): the
  // document has it, not nothing.
  const had = useRef(false);
  useIsomorphicLayoutEffect(() => {
    if (!had.current) return;
    had.current = false;
    focus();
  });
  /** The document takes the focus back: the button may go with what it did. */
  const pick = (work: () => unknown) => ({
    movesFocus: true,
    command: ((_state, dispatch) => {
      if (dispatch) {
        work();
        focus();
      }
      return true;
    }) satisfies Command,
  });
  const view = body.storyView;
  const looks = (paste: PasteOffer): readonly Action[] => {
    const usual: Action = {
      ...pick(() => view?.setPasteMode?.(paste.mode)),
      key: "default",
      label: "Use as default",
    };
    const other = view?.pasteMode !== undefined && view.pasteMode !== paste.mode;
    return [
      ...paste.modes.map((mode) => ({
        ...pick(() => view?.switchPaste?.(mode)),
        key: mode,
        label: PASTE_LABELS[mode],
        checked: () => view?.pasteOffer?.mode === mode,
      })),
      other ? usual : { ...usual, command: () => false },
    ];
  };
  const item: ToolbarMenu = paste
    ? {
        key: "pasteOptions",
        label: "Paste options",
        icon: toolbarIcons.paste,
        enabled: () => true,
        actions: looks(paste),
      }
    : {
        key: "autoFormatOptions",
        label: "AutoFormat options",
        icon: toolbarIcons.autoFormat,
        enabled: () => true,
        actions: auto
          ? [
              {
                ...pick(() => editor.run(undoAutoFormat)),
                key: "undoAutoFormat",
                label: "Undo automatic formatting",
              },
              {
                ...pick(() => editor.run(setAutoFormatRule(auto.rule, false))),
                key: "stop",
                label: STOP_LABELS[auto.rule],
              },
            ]
          : [],
      };
  return (
    // biome-ignore lint/a11y/noStaticElementInteractions: Escape at its button.
    <div
      ref={box}
      className="foli-change-options"
      style={{
        position: "fixed",
        left: at?.x ?? 0,
        top: at?.y ?? 0,
        display: at ? undefined : "none",
      }}
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        if (paste) view?.dismissPaste?.();
        else editor.run(dismissAutoFormat);
        focus();
      }}
    >
      {at && (paste || auto) && (
        <Shown
          key={item.key}
          onGone={() => {
            had.current = !!box.current?.contains(box.current.ownerDocument.activeElement);
          }}
        >
          {/* It opens no dialogs of the document's. */}
          <QuickAccessContext.Provider value="alone">
            <FoliToolbar editor={body} items={[[item]]} label={item.label} messages={messages} />
          </QuickAccessContext.Provider>
        </Shown>
      )}
    </div>
  );
}
