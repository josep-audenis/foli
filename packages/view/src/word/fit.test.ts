/**
 * Word's column widths (47.2) against what Word 16 gave (2026-12-19, probes on a Letter page with
 * 1 inch margins: 9360 twips of text, 9350 within half-point borders; Arial 10 pt, a digit 111.23
 * twips wide, cell margins of 108 left and right). Each within 4 twips (Word's own rounding).
 */
import { describe, expect, it } from "vitest";
import { fitAttr, type TableFit, wordColumns } from "./fit.js";

const TEXT = 9350;
const PAD = 216;
const z = (digits: number) => digits * 111.23 + PAD;
const word = (digits: number, width: { value: number; type: "dxa" | "pct" } | null = null) => ({
  pad: PAD,
  width,
  min: z(digits),
  max: z(digits),
});
/** Text of `n` two-digit words. */
const text = (n: number, width: { value: number; type: "dxa" | "pct" } | null = null) => ({
  pad: PAD,
  width,
  min: z(2),
  max: n * 2 * 111.23 + (n - 1) * 55.6 + PAD,
});
const dxa = (value: number) => ({ value, type: "dxa" as const });
const pct = (percent: number) => ({ value: percent * 50, type: "pct" as const });
const times = <T>(n: number, value: T): T[] => Array.from({ length: n }, () => value);

function close(found: number[], expected: number[], within = 4) {
  expect(found).toHaveLength(expected.length);
  found.forEach((w, i) => {
    expect(Math.abs(w - (expected[i] as number)), `${i}: ${found}`).toBeLessThanOrEqual(within);
  });
}
const total = (widths: number[]) => widths.reduce((a, b) => a + b, 0);

describe("wordColumns: as Word 16 lays an autofit table out", () => {
  it("shares the text's width by content when the widest words do not fit, the margins kept", () => {
    close(wordColumns(times(20, word(8)), null, TEXT), times(20, 467.5));
    close(wordColumns([word(12), ...times(19, word(8))], null, TEXT), [585, ...times(19, 461.5)]);
    close(wordColumns([word(40), ...times(19, word(4))], null, TEXT), [1951, ...times(19, 389.5)]);
    close(wordColumns([word(1), word(100), word(1)], null, TEXT), [302, 8746, 302]);
    // Whatever widths its cells asked for.
    close(wordColumns(times(20, word(8, dxa(800))), null, TEXT), times(20, 467.5));
  });

  it("runs past the text only where the margins alone do", () => {
    expect(total(wordColumns(times(43, word(1)), null, TEXT))).toBe(TEXT);
    close(wordColumns(times(50, word(8)), null, TEXT), times(50, 216));
  });

  it("grows the columns from their widest word towards their text", () => {
    close(wordColumns([text(60), text(30), text(15)], null, TEXT), [5086, 2723, 1541]);
    close(wordColumns([text(60), ...times(5, word(12))], null, TEXT), [1595, ...times(5, 1551)]);
    // All of it when it fits.
    close(wordColumns(times(3, word(4)), null, TEXT), times(3, 661));
  });

  it("gives percentages first, then lengths, then the others", () => {
    const widths = [dxa(3000), dxa(3000), dxa(6000)];
    const texts = [60, 30, 15];
    close(
      wordColumns(
        texts.map((n, i) => text(n, widths[i])),
        null,
        TEXT,
      ),
      [2364, 2365, 4621],
    );
    close(wordColumns([text(60, dxa(6000)), text(60), text(30)], null, TEXT), [6000, 2096, 1254]);
    close(
      wordColumns([text(60, dxa(6000)), text(60, dxa(6000)), text(60)], null, TEXT),
      [4456, 4455, 439],
    );
    close(
      wordColumns([text(60, pct(50)), text(60, dxa(6000)), text(60)], null, TEXT),
      [4675, 4236, 439],
    );
    close(wordColumns([text(60, pct(80)), text(60), text(60)], null, TEXT), [7480, 935, 935]);
    // More than 100 % in all.
    close(wordColumns(times(20, word(1, pct(10))), pct(100), TEXT), [
      ...times(10, 607),
      ...times(10, 328),
    ]);
  });

  it("gives a table the width it asks for, and lets one asking for more than the text run past", () => {
    close(wordColumns(times(3, text(60, dxa(5000))), dxa(9000), TEXT), times(3, 3000));
    // Grown for its words, up to the text's width.
    close(wordColumns(times(8, word(8)), dxa(5000), TEXT), times(8, 1106));
    close(wordColumns(times(20, word(8)), dxa(5000), TEXT), times(20, 467.5));
    // Past it, with no limit.
    close(wordColumns(times(20, word(2)), dxa(12000), TEXT), times(20, 600));
    close(wordColumns(times(20, word(8)), dxa(9360), TEXT), times(20, 1106));
    close(wordColumns(times(20, word(8)), pct(150), TEXT), times(20, 1106));
  });
});

describe("fitAttr", () => {
  const cell = (column: number, span: number, width: unknown, left = 108) => ({
    column,
    span,
    width,
    margins: { left, right: 108 },
    borders: { left: { style: "single", size: 4 }, right: { style: "single", size: 12 } },
  });
  it("reads each column's widest preferred width and margins, and the table's own", () => {
    const fit = JSON.parse(
      fitAttr([100, 200, 300], { layout: "fixed", width: pct(100), indent: dxa(500) }, [
        [cell(0, 1, dxa(700)), cell(1, 2, dxa(9000))],
        [cell(0, 1, dxa(800), 300), cell(1, 1, { value: 0, type: "auto" }), cell(2, 1, null)],
      ]),
    ) as TableFit;
    expect(fit).toEqual({
      grid: [100, 200, 300],
      fixed: true,
      width: pct(100),
      indent: 500,
      border: 20,
      columns: [
        { pad: 408, width: dxa(800) },
        { pad: 216, width: null },
        { pad: 216, width: null },
      ],
    });
  });
  it("leaves a centered table's indent out", () => {
    const of = (justification: string) =>
      (JSON.parse(fitAttr([1], { indent: dxa(500), justification }, [])) as TableFit).indent;
    expect([of("center"), of("left")]).toEqual([0, 500]);
  });
});
