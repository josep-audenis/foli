import { describe, expect, it } from "vitest";
import { sameColor, shade, shadeLink, shadesOf } from "./palette.js";

describe("Word's color grid", () => {
  it("lightens and darkens by luminance, as Word's theme shades", () => {
    // Office 2013's Accent 1 (#4472c4) and what Word writes beside its tints and shades.
    expect(shade("#4472c4", 80)).toBe("#d9e2f3");
    expect(shade("#4472c4", 40)).toBe("#8eaadb");
    expect(shade("#4472c4", -25)).toBe("#2f5496");
    expect(shade("#000000", 50)).toBe("#7f7f7f");
    expect(shade("#ffffff", -5)).toBe("#f2f2f2");
  });

  it("names a shade by the tint or shade a file has for it", () => {
    const bytes = [80, 60, 40, -25, -50, -5].map((percent) => shadeLink(percent));
    expect(bytes).toEqual([
      { tint: "33" },
      { tint: "66" },
      { tint: "99" },
      { shade: "BF" },
      { shade: "80" },
      { shade: "F2" },
    ]);
  });

  it("knows a color again that was rounded another way", () => {
    expect(sameColor("#dae3f3", "#d9e2f3")).toBe(true);
    expect(sameColor("#dbe3f3", "#d9e2f3")).toBe(false);
    expect(sameColor(null, "#d9e2f3")).toBe(false);
    expect(sameColor(null, null)).toBe(true);
  });

  it("picks the shades by how light the color is", () => {
    expect(shadesOf("#000000")).toEqual([50, 35, 25, 15, 5]);
    expect(shadesOf("#ffffff")).toEqual([-5, -15, -25, -35, -50]);
    expect(shadesOf("#0e2841")).toEqual([90, 75, 50, 25, 10]);
    expect(shadesOf("#e8e8e8")).toEqual([-10, -25, -50, -75, -90]);
    expect(shadesOf("#4472c4")).toEqual([80, 60, 40, -25, -50]);
  });
});
