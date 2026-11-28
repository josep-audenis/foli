/**
 * Word's View tab (37.6): Full Screen and the Zoom group's buttons, custom items because what
 * they change is the app's (the window, the zoom), not the document.
 */
import { setPagesSideBySide } from "@folijs/core";
import { createContext, useContext, useEffect, useState } from "react";
import type { ToolbarCustomProps } from "./FoliToolbar.js";
import { type ToolbarMessage, useT } from "./messages.js";

/**
 * The zoom the View tab's Zoom group sets (`FoliToolbarProps.zoom`): the pages' zoom now, how to
 * change it, and the zoom that fits a page's width or the whole page (`FoliCanvasHandle.fitZoom`).
 */
export interface ToolbarZoom {
  readonly value: number;
  readonly onChange: (zoom: number) => void;
  readonly fit?: ((kind: "width" | "page") => number) | undefined;
}

/** The toolbar's zoom (none: the Zoom group's buttons are disabled). @internal */
export const ZoomContext = createContext<ToolbarZoom | null>(null);

/** `t` for the labels below, as the messages script collects them. */
const tr = (message: string) => message as ToolbarMessage;

/** The button that leaves Focus (`FoliEditor` draws it while Focus is on). @internal */
export const LEAVE_FOCUS = tr("Leave Focus");

/** A plain toolbar button of the View tab, its props from the toolbar. */
function ViewButton({
  props,
  className,
  label,
  pressed,
  enabled,
  onClick,
}: {
  props: ToolbarCustomProps;
  className: string;
  label: ToolbarMessage;
  pressed?: boolean | undefined;
  enabled: boolean;
  onClick: () => void;
}) {
  const t = useT();
  const off = props.disabled || !enabled;
  return (
    <button
      ref={props.ref}
      type="button"
      tabIndex={props.tabIndex}
      onFocus={props.onFocus}
      className={`foli-toolbar-button ${className}`}
      aria-pressed={pressed}
      aria-disabled={off || undefined}
      title={t(label)}
      onMouseDown={(event) => event.preventDefault()}
      onClick={() => {
        if (!off) onClick();
      }}
    >
      {t(label)}
    </button>
  );
}

/** Whether the page is shown full screen (the Fullscreen API), followed. */
function useFullScreen(): boolean {
  const [on, setOn] = useState(false);
  useEffect(() => {
    const update = () => setOn(!!document.fullscreenElement);
    update();
    document.addEventListener("fullscreenchange", update);
    return () => document.removeEventListener("fullscreenchange", update);
  }, []);
  return on;
}

/** View ▸ Full Screen: the page full screen (the browser's), or back. @internal */
export function FullScreenButton(props: ToolbarCustomProps) {
  const on = useFullScreen();
  const can = typeof document !== "undefined" && !!document.documentElement.requestFullscreen;
  return (
    <ViewButton
      props={props}
      className="foli-toolbar-fullScreen"
      label={tr("Full Screen")}
      pressed={on}
      enabled={can}
      onClick={() => {
        if (document.fullscreenElement) void document.exitFullscreen();
        else void document.documentElement.requestFullscreen().catch(() => undefined);
      }}
    />
  );
}

/** View ▸ Zoom ▸ 100%. @internal */
export function ZoomFullButton(props: ToolbarCustomProps) {
  const zoom = useContext(ZoomContext);
  return (
    <ViewButton
      props={props}
      className="foli-toolbar-zoom100"
      label={tr("100%")}
      enabled={!!zoom}
      onClick={() => zoom?.onChange(1)}
    />
  );
}

/** View ▸ Zoom ▸ One Page, Multiple Pages, Page Width: the zoom and the pages' arrangement. */
function ZoomFitButton({
  props,
  kind,
}: {
  props: ToolbarCustomProps;
  kind: "page" | "multiple" | "width";
}) {
  const zoom = useContext(ZoomContext);
  const fit = zoom?.fit;
  const label =
    kind === "page"
      ? tr("One Page")
      : kind === "multiple"
        ? tr("Multiple Pages")
        : tr("Page Width");
  return (
    <ViewButton
      props={props}
      className={`foli-toolbar-zoom-${kind}`}
      label={label}
      enabled={!!zoom && !!fit}
      onClick={() => {
        if (!zoom || !fit) return;
        props.editor.run(setPagesSideBySide(kind === "multiple"));
        // Two pages a row: half the width that fits one (the gap between them taken off).
        const next =
          kind === "width" ? fit("width") : kind === "page" ? fit("page") : fit("width") * 0.48;
        zoom.onChange(Math.max(0.1, Math.min(5, Math.round(next * 100) / 100)));
      }}
    />
  );
}

/** @internal */
export const OnePageButton = (props: ToolbarCustomProps) => (
  <ZoomFitButton props={props} kind="page" />
);
/** @internal */
export const MultiplePagesButton = (props: ToolbarCustomProps) => (
  <ZoomFitButton props={props} kind="multiple" />
);
/** @internal */
export const PageWidthButton = (props: ToolbarCustomProps) => (
  <ZoomFitButton props={props} kind="width" />
);
