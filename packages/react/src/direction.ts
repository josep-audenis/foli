/** ArrowRight's step (WAI-ARIA): mirrored right to left, where it goes to the previous one. @internal */
export const rightStep = (element: Element) =>
  // The `dir` attribute only where `direction` is not computed (no layout: jsdom).
  (getComputedStyle(element).direction ||
    element.closest("[dir]")?.getAttribute("dir")?.toLowerCase()) === "rtl"
    ? -1
    : 1;
