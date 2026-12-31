import { describe, expect, it } from "vitest";
import type { ThemeJSON } from "./document.js";
import { Resolver } from "./resolve.js";
import {
  type ColorChangeJSON,
  changedColor,
  linkedColor,
  themeColor,
  themedBorders,
  themedColor,
  themedShading,
  tinted,
} from "./themecolor.js";

/** A theme of the tests' own, drawn by Word 16 (hidden, exported to PDF): what follows is its. */
const COLORS = {
  dk1: "1A1A2E",
  lt1: "FDFBF7",
  dk2: "2B4C3F",
  lt2: "E9DFC7",
  accent1: "B8433A",
  accent2: "D9A441",
  accent3: "3F7D58",
  accent4: "2E6F9E",
  accent5: "7A4E9C",
  accent6: "C2577E",
  hlink: "1D5FA8",
  folHlink: "7B3F8C",
};
const theme: ThemeJSON = {
  colors: COLORS,
  fonts: { major: { latin: "Georgia" }, minor: { latin: "Verdana" } },
};
const NAMES = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "text1"];
NAMES.push("background1", "text2", "background2", "hyperlink", "followedHyperlink");

/** DrawingML's changes, and the colors Word drew of accent1, accent4, tx1 and bg2. */
const DRAWN: [[ColorChangeJSON["type"], number][], string][] = [
  [[["tint", 40000]], "E6CFCE CDD5DF CCCCCD F7F3EB"],
  [[["tint", 75000]], "CD9391 8EA4BD 8B8B8E EFE8D7"],
  [[["shade", 50000]], "862F28 1F5073 10101F ABA492"],
  [[["shade", 15000]], "4C1713 0D2B40 05050D 625D53"],
  [[["shade", 80000]], "A63C34 29648F 161629 D3CAB4"],
  [[["lumMod", 75000]], "8A322C 235376 131323 CBB379"],
  [[["lumMod", 50000]], "5C221D 17374F 0D0D17 9B7F3D"],
  [
    [
      ["lumMod", 40000],
      ["lumOff", 60000],
    ],
    "E5B1AD A0C7E3 8F8FC0 F6F2E9",
  ],
  [
    [
      ["lumMod", 20000],
      ["lumOff", 80000],
    ],
    "F2D8D6 D0E3F1 C7C7DF FBF9F4",
  ],
  [
    [
      ["lumMod", 110000],
      ["satMod", 105000],
      ["tint", 67000],
    ],
    "DCA5A3 A0B5CF 9D9DA0 F9F6EE",
  ],
  [
    [
      ["tint", 67000],
      ["satMod", 105000],
      ["lumMod", 110000],
    ],
    "E0BBBA B5C3D3 ADADAF FEFDFC",
  ],
  [[["satMod", 150000]], "D8281A 1274BA 151533 F2E2BE"],
  [[["satMod", 50000]], "985E59 4A6A82 1F1F29 E1DCCF"],
  [[["satMod", 300000]], "FF0000 0081FF 060642 FFEDA5"],
  [[["hueMod", 94000]], "B8423A 2E869E 1A1F2E E9DEC7"],
  [
    [
      ["hueMod", 50000],
      ["satMod", 120000],
    ],
    "C5332D 4AA923 183018 ECD2C4",
  ],
  [
    [
      ["shade", 63000],
      ["lumMod", 80000],
    ],
    "772A24 1C4766 0F0F1C A19578",
  ],
  [
    [
      ["lumMod", 80000],
      ["shade", 63000],
    ],
    "772A24 1C4766 0F0F1C AA986F",
  ],
  [[["lumMod", 150000]], "DC958F 61A2D1 272745 FFFFFF"],
  [[["satOff", -20000]], "A05852 426C8A 212127 E1DCCF"],
  [[["hueOff", 2400000]], "B8973A 382E9E 271A2E DCE9C7"],
  [[["lumOff", -10000]], "91352E 235376 08080D DBCAA2"],
  [
    [
      ["hueOff", -1800000],
      ["satOff", 10000],
      ["lumOff", 5000],
    ],
    "D13A7B 28BDB1 1E3143 F3DCD7",
  ],
  [[["alpha", 50000]], "B8433A 2E6F9E 1A1A2E E9DFC7"],
  [
    [
      ["shade", 95000],
      ["satMod", 105000],
    ],
    "B73F35 2A6D9D 19192D E5DAC2",
  ],
  [
    [
      ["tint", 95000],
      ["satMod", 170000],
    ],
    "E13A30 2F7EC3 424251 F5E5BF",
  ],
];

/** Tint and shade, and the colors Word drew of `NAMES`. */
const TINTS: [string | null, string | null, string][] = [
  [
    "99",
    null,
    "D88A84 E8C88C 7EBE97 70AAD5 AF90C7 DA9AB1 59599D FDFCFA 69AA90 F1EBDD 5E9DE3 B67FC5",
  ],
  [
    "66",
    null,
    "E5B1AD EFDAB2 A9D3BA 9FC6E3 C9B5DA E6BBCB 8E8EBF FEFDFB 9AC6B5 F6F2E8 94BEEC CEAAD8",
  ],
  [
    "33",
    null,
    "F2D8D6 F7ECD8 D4E9DC CFE2F1 E4DAEC F2DDE4 C6C6DF FEFEFD CCE2DA FAF8F3 C9DEF5 E6D4EC",
  ],
  [
    "BF",
    null,
    "CE6D66 E2BA70 5EAE7E 4D95CB 9B75BA D1819D 414174 FDFBF8 4E8A72 EEE6D4 3685DC A460B7",
  ],
  [
    "F2",
    null,
    "C2463D DBA84A 44875F 3176A9 8152A5 C55F84 22223C FDFBF7 325849 EAE0C9 1F66B5 844396",
  ],
  [
    "0D",
    null,
    "FBF5F4 FDFAF5 F3F9F6 F2F7FB F8F5FA FBF6F8 F0F0F7 FFFEFE F2F7F5 FEFDFC F1F6FC F8F4FA",
  ],
  [
    null,
    "BF",
    "89322B AF7E23 2F5D41 225276 5B3A74 9A385B 131322 E4C892 20382F CAB279 15477D 5B2F68",
  ],
  [
    null,
    "80",
    "5C211D 755417 1F3E2C 17374F 3D274E 67253D 0D0D17 C89632 15261F 9B7F3D 0E2F54 3D1F46",
  ],
  [
    null,
    "7F",
    "5B211D 745417 1F3E2B 17364E 3C264D 66253C 0D0D16 C79531 15251F 9A7E3C 0E2F53 3D1F45",
  ],
  [
    null,
    "F2",
    "AE3F37 D69E34 3B7653 2B6895 734A94 BE4C75 18182B F8F0E2 28473B E2D5B6 1B599F 743B84",
  ],
  [
    null,
    "40",
    "2E100E 3A2A0B 0F1F15 0B1B27 1E1327 33121E 06060B 644B19 0A120F 4D3F1E 07172A 1E0F22",
  ],
  [
    "99",
    "BF",
    "D88A84 E8C88C 7EBE97 70AAD5 AF90C7 DA9AB1 59599D FDFCFA 69AA90 F1EBDD 5E9DE3 B67FC5",
  ],
];

const levels = (hex: string) => [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));
const apart = (a: string, b: string) =>
  Math.max(...levels(a).map((n, i) => Math.abs(n - (levels(b)[i] as number))));

describe("theme colors as Word draws them", () => {
  it("applies DrawingML's changes in their order", () => {
    for (const [mods, colors] of DRAWN) {
      const changes = mods.map(([type, value]) => ({ type, value }));
      // A level apart where a channel comes to half a level.
      for (const [i, name] of ["accent1", "accent4", "tx1", "bg2"].entries()) {
        const got = changedColor(themeColor(theme, name) as string, changes);
        const word = colors.split(" ")[i] as string;
        expect([mods, name, got, apart(got, word) <= 1]).toEqual([mods, name, got, true]);
      }
    }
  });

  it("gives a tint or shade within a level of Word's", () => {
    for (const [tint, shade, colors] of TINTS)
      for (const [i, color] of colors.split(" ").entries()) {
        const got = tinted(themeColor(theme, NAMES[i] as string) as string, tint, shade);
        expect([tint, shade, NAMES[i], got, apart(got, color) <= 1]).toEqual([
          tint,
          shade,
          NAMES[i],
          got,
          true,
        ]);
      }
  });
});

describe("the color drawn", () => {
  it("is the stored one where rounding is all that differs, else the theme's", () => {
    const link = { color: "accent1", tint: "99" };
    const computed = tinted("B8433A", "99");
    expect(themedColor("D88A84", link, theme)).toBe("D88A84");
    expect(themedColor("123456", link, theme)).toBe(computed);
    expect(themedColor("auto", link, theme)).toBe(computed);
    expect(themedColor(undefined, { color: "text1" }, theme)).toBe("1A1A2E");
    const mods = [{ type: "lumMod" as const, value: 75_000 }];
    expect(linkedColor("8A322D", { color: "accent1", mods }, theme)).toBe("8A322D");
    expect(linkedColor("000000", { color: "accent1", mods }, theme)).toBe("8A322C");
  });

  it("is the stored one without a theme, a link, or a slot the theme has", () => {
    expect(themedColor("123456", { color: "accent1" }, undefined)).toBe("123456");
    expect(themedColor("123456", {}, theme)).toBe("123456");
    expect(themedColor("123456", { color: "none" }, theme)).toBe("123456");
    expect(themedColor("123456", { color: "constructor" }, theme)).toBe("123456");
    expect(linkedColor("123456", { color: "accent9" }, theme)).toBe("123456");
    // A file may have anything there.
    const odd = { ...theme, colors: { ...theme.colors, accent1: "auto" } };
    expect(themedColor("123456", { color: "accent1", tint: "99" }, odd)).toBe("123456");
    expect(themedColor("123456", { color: "accent1" }, odd)).toBe("123456");
    expect(linkedColor(null, null, theme)).toBeNull();
  });

  it("leaves borders and shadings without a link the same objects", () => {
    const borders = { top: { style: "single", color: "112233" } };
    expect(themedBorders(borders, theme)).toBe(borders);
    const shading = { pattern: "clear", fill: "112233" };
    expect(themedShading(shading, theme)).toBe(shading);
  });
});

describe("the resolver with tinted theme colors", () => {
  const border = { style: "single", color: "000000", themeColor: "accent1", themeTint: "99" };
  const shading = {
    pattern: "clear",
    fill: "000000",
    themeFill: "accent4",
    themeFillShade: "BF",
  };
  const resolver = new Resolver({
    defaults: {},
    numbering: { abstracts: [], instances: [] },
    theme,
    styles: [
      {
        id: "T",
        type: "table",
        name: "T",
        table: { borders: { top: border, insideH: border } },
        conditions: [{ type: "firstRow", cell: { shading, borders: { bottom: border } } }],
      },
      { id: "P", type: "paragraph", name: "P", paragraph: { shading, borders: { top: border } } },
    ],
  });
  const line = tinted("B8433A", "99");
  const fill = tinted("2E6F9E", null, "BF");

  it("computes text, highlight-like shading and paragraphs", () => {
    const { paragraph, run } = resolver.paragraph({ style: "P" });
    expect(paragraph.borders?.top?.color).toBe(line);
    expect(paragraph.shading?.fill).toBe(fill);
    const marks = [
      { type: "color", attrs: { value: "000000", themeColor: "accent1", themeTint: "99" } },
      { type: "shading", attrs: shading },
    ];
    expect(resolver.run(run, marks)).toMatchObject({ color: line, shading: fill });
  });

  it("computes tables, their styles' conditions and a cell's own", () => {
    const table = { style: "T", look: { firstRow: true } };
    expect(resolver.table(table).borders?.top?.color).toBe(line);
    const place = { row: 0, rows: 2, cell: 0, cells: 1 };
    expect(resolver.cell(table, {}, {}, place)).toMatchObject({
      shading: fill,
      borders: { top: { color: line }, bottom: { color: line } },
    });
    const own = { shading: { ...shading, themeFill: "accent1", themeFillShade: undefined } };
    expect(resolver.cell(table, {}, own, { ...place, row: 1 }).shading).toBe("B8433A");
  });
});
