import { useRef } from "react";
import { useIsomorphicLayoutEffect } from "./editor.js";

/**
 * For a menu's element: under its button, but not past the window's edges. `open` is for a
 * component that stays while its menu comes and goes: each opening is measured.
 * @internal
 */
export function useMenuInWindow(open = true) {
  const menu = useRef<HTMLDivElement>(null);
  useIsomorphicLayoutEffect(() => {
    const element = menu.current;
    if (!open || !element) return;
    const { left, right } = element.getBoundingClientRect();
    const past = right + 8 - element.ownerDocument.documentElement.clientWidth;
    // Wider than the window: its left edge shows.
    const shift = Math.max(8 - left, Math.min(0, -past));
    if (shift) element.style.translate = `${shift}px 0`;
  }, [open]);
  return menu;
}
