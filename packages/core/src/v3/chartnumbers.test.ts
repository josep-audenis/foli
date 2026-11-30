import { describe, expect, it } from "vitest";
import { formatChartNumber } from "./chartnumbers.js";

describe("numbers as a chart shows them (Phase 40)", () => {
  it("formats Excel's number codes charts use", () => {
    expect(formatChartNumber(4.4000000000000004, "General")).toBe("4.4");
    expect(formatChartNumber(3.5, "General", "es-ES")).toBe("3,5");
    expect(formatChartNumber(0.25, "0%")).toBe("25%");
    expect(formatChartNumber(1234.5, "#,##0.00")).toBe("1,234.50");
    expect(formatChartNumber(1234.5, "#,##0", "de-DE")).toBe("1.235");
    expect(formatChartNumber(37377, "m/d/yyyy")).toBe("5/1/2002");
    expect(formatChartNumber(37377, "mmm-yy")).toBe("May-02");
    expect(formatChartNumber(37377, "d mmmm yyyy")).toBe("1 May 2002");
    expect(formatChartNumber(-2, "0.0;(0.0)")).toBe("(2.0)");
    expect(formatChartNumber(1e12, "General")).toBe("1E+12");
    expect(formatChartNumber(2.5e-10, "General")).toBe("2.5E-10");
  });

  it("keeps quoted text and leaves colors out", () => {
    expect(formatChartNumber(12, '0.0 "km"')).toBe("12.0 km");
    expect(formatChartNumber(-3, "0;[Red]-0")).toBe("-3");
    expect(formatChartNumber(5, "$0")).toBe("$5");
    // Quoted letters are text, never a date's.
    expect(formatChartNumber(5, '0" days"')).toBe("5 days");
    expect(formatChartNumber(2.5, '0.0" mm"')).toBe("2.5 mm");
    expect(formatChartNumber(3, '0 "yrs"')).toBe("3 yrs");
  });

  it("scales by trailing commas, takes the zero section, and shows times and weekdays", () => {
    expect(formatChartNumber(1234, '#,##0,"K"')).toBe("1K");
    expect(formatChartNumber(2_500_000, '#,##0.0,,"M"')).toBe("2.5M");
    expect(formatChartNumber(0, '0;-0;"none"')).toBe("none");
    expect(formatChartNumber(37377.25, "h:mm")).toBe("6:00");
    expect(formatChartNumber(37377, "dddd")).toBe("Wednesday");
    expect(formatChartNumber(1.5e-7, "General")).toBe("1.5E-07");
  });

  it("shows 12-hour times, minutes before seconds and elapsed hours, scientific codes as General", () => {
    expect(formatChartNumber(0.75, "h:mm AM/PM")).toBe("6:00 PM");
    expect(formatChartNumber(0.25 + 90 / 86_400, "mm:ss")).toBe("01:30");
    expect(formatChartNumber(0.5, "[h]:mm")).toBe("12:00");
    expect(formatChartNumber(1234, "0.00E+00")).toBe("1234");
  });

  it("never throws, whatever the code or the value", () => {
    expect(formatChartNumber(1.5, `0.${"0".repeat(150)}`)).toMatch(/^1\.50{19}$/);
    expect(formatChartNumber(1e300, "ddd")).toBe("1E+300");
    expect(formatChartNumber(1e300, "dddd mmm d")).toBe("1E+300");
    expect(formatChartNumber(Number.NaN, "0")).toBe("NaN");
  });

  it("takes any language tag without throwing", () => {
    for (const lang of ["a", "12345", "root", "x-none", "en-US"])
      expect(formatChartNumber(1.5, "General", lang)).toMatch(/^1[.,]5$/);
  });
});
