// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { layoutTabs, nextStop, STOPS_ATTR, stopsAttr, TAB_ATTR } from "./tabs.js";

const stop = (position: number, kind = "left", leader = "none") => ({ position, kind, leader });

describe("nextStop", () => {
  it("goes to the first of the paragraph's stops after the tab", () => {
    const stops = [stop(1440), stop(4320, "right", "dot")];
    expect(nextStop(100, stops, 720)).toEqual(stop(1440));
    expect(nextStop(1500, stops, 720)).toEqual(stop(4320, "right", "dot"));
    // A tab ending on a stop goes on to the next.
    expect(nextStop(1440, stops, 720)).toEqual(stop(4320, "right", "dot"));
  });

  it("after the paragraph's last stop, to the next default stop", () => {
    expect(nextStop(4400, [stop(4320)], 720)).toEqual(stop(5040));
    expect(nextStop(0, [], 720)).toEqual(stop(720));
    expect(nextStop(719.5, [], 720)).toEqual(stop(1440));
    expect(nextStop(800, [], 1440)).toEqual(stop(1440));
    // Default stops are cleared before a stop of the paragraph's (Word's rule).
    expect(nextStop(100, [stop(2000)], 720)).toEqual(stop(2000));
  });

  it("on the first line of a hanging indent, to the indent", () => {
    expect(nextStop(300, [], 720, 1080)).toEqual(stop(1080));
    // A number wider than the hanging indent: the next stop.
    expect(nextStop(1100, [], 720, 1080)).toEqual(stop(1440));
    // A stop of the paragraph's before the indent comes first.
    expect(nextStop(300, [stop(500, "center")], 720, 1080)).toEqual(stop(500, "center"));
  });
});

describe("stopsAttr", () => {
  it("lists the stops, not bar or clear ones, and the hanging indent", () => {
    const tabs = [
      { position: 720, kind: "bar", leader: null },
      { position: 1440, kind: "right", leader: "dot" },
      { position: 2000, kind: "clear", leader: null },
    ];
    expect(stopsAttr(tabs, null)).toBe("1440:right:dot");
    expect(stopsAttr([], 720)).toBe("|720");
  });
});

describe("layoutTabs", () => {
  afterEach(() => {
    vi.restoreAllMocks();
    Reflect.deleteProperty(Range.prototype, "getClientRects");
    document.body.replaceChildren();
  });

  /** A rect `left`..`right` on the line 0..20. */
  const rect = (left: number, right = left) =>
    ({ left, right, top: 0, bottom: 20, width: right - left, height: 20 }) as DOMRect;

  /**
   * A paragraph at x = 10 (`stops` its STOPS_ATTR): `before` text, a tab, `after` text. The
   * tab is laid out at `x` (+ its width once set), the text after it from there, 6 px a char.
   */
  function paragraph(stops: string, x: number, after: string) {
    const p = document.createElement("p");
    p.setAttribute(STOPS_ATTR, stops);
    const tab = document.createElement("span");
    tab.setAttribute(TAB_ATTR, "");
    tab.textContent = "\t";
    const rest = document.createElement("span");
    rest.textContent = after;
    p.append("a", tab, rest);
    document.body.append(p);
    vi.spyOn(p, "getBoundingClientRect").mockReturnValue(rect(10, 610));
    const width = () => Number.parseFloat(tab.style.width) || 0;
    vi.spyOn(tab, "getClientRects").mockImplementation(
      () => [rect(10 + x, 10 + x + width())] as unknown as DOMRectList,
    );
    // The text after the tab, as a range sees it (jsdom has no range rects).
    Object.defineProperty(Range.prototype, "getClientRects", {
      configurable: true,
      value(this: Range) {
        const start = 10 + x + width();
        if (this.startContainer.nodeType === Node.TEXT_NODE) {
          const left = start + this.startOffset * 6;
          return [rect(left, left + 6)];
        }
        return [rect(start, start + after.length * 6)];
      },
    });
    return { p, tab, width };
  }

  it("widens a tab to its left stop (twips from the paragraph's edge)", () => {
    const { tab, width } = paragraph("1440:left:none", 30, "Left");
    layoutTabs([document.body], 720);
    // 1440 twips = 96 px from the edge, the tab at 30.
    expect(width()).toBeCloseTo(66);
    expect(tab.style.display).toBe("inline-block");
    expect(tab.style.tabSize).toBe(tab.style.width);
    expect(tab.textContent).toBe("\t");
  });

  it("ends the text at a right stop, centres it on a centre stop", () => {
    const right = paragraph("1440:right:none", 30, "12");
    layoutTabs([right.p], 720);
    // 96 − 30 − 12 (two chars).
    expect(right.width()).toBeCloseTo(54);
    vi.restoreAllMocks();
    right.p.remove();
    const centre = paragraph("1440:center:none", 30, "1234");
    layoutTabs([centre.p], 720);
    expect(centre.width()).toBeCloseTo(96 - 30 - 12);
  });

  it("aligns a decimal stop on the separator", () => {
    const { p, width } = paragraph("1440:decimal:none", 30, "12.5");
    layoutTabs([p], 720);
    // "12" before the point: 12 px.
    expect(width()).toBeCloseTo(96 - 30 - 12);
  });

  it("goes to the default stop, and draws a leader", () => {
    const plain = paragraph("", 30, "x");
    layoutTabs([plain.p], 1440);
    expect(plain.width()).toBeCloseTo(96 - 30);
    vi.restoreAllMocks();
    plain.p.remove();
    const dots = paragraph("2880:right:dot", 30, "7");
    layoutTabs([dots.p], 720);
    expect(dots.tab.style.backgroundImage).toContain("radial-gradient");
    expect(dots.tab.style.backgroundRepeat).toBe("repeat-x");
  });

  it("leaves a tab not laid out (or not in a paragraph) as it is", () => {
    const tab = document.createElement("span");
    tab.setAttribute(TAB_ATTR, "");
    tab.textContent = "\t";
    document.body.append(tab);
    layoutTabs([document.body], 720);
    expect(tab.style.display).toBe("");
    tab.remove();
  });
});
