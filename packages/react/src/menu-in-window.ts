import { useRef } from "react";
import { useIsomorphicLayoutEffect } from "./editor.js";

/** For a menu's element: under its button, but not past the window's edges. @internal */
export function useMenuInWindow() {
  const menu = useRef<HTMLDivElement>(null);
  useIsomorphicLayoutEffect(() => {
    const element = menu.current;
    if (!element) return;
    const { left, right } = element.getBoundingClientRect();
    const past = right + 8 - element.ownerDocument.documentElement.clientWidth;
    // Wider than the window: its left edge shows.
    const shift = Math.max(8 - left, Math.min(0, -past));
    if (shift) element.style.translate = `${shift}px 0`;
  }, []);
  return menu;
}
