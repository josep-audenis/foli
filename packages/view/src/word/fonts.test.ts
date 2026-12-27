// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  fontStack,
  knownLineRatio,
  loadSubstituteFonts,
  shownFont,
  substituteFontFaces,
} from "./fonts.js";

afterEach(() => vi.restoreAllMocks());

describe("fontStack", () => {
  it("names the font, its substitutes and a generic family", () => {
    expect(fontStack("Calibri")).toBe('"Calibri", "Carlito", sans-serif');
    expect(fontStack("Times New Roman")).toBe(
      '"Times New Roman", "Liberation Serif", "Tinos", serif',
    );
    expect(fontStack("Courier New")).toBe('"Courier New", "Liberation Mono", "Cousine", monospace');
    expect(fontStack("Aptos")).toBe('"Aptos", "Foli Aptos", "Roboto", sans-serif');
    expect(fontStack("APTOS DISPLAY")).toBe(
      '"APTOS DISPLAY", "Foli Aptos Display", "Roboto", sans-serif',
    );
    expect(fontStack(null)).toBe('"Times New Roman", "Liberation Serif", "Tinos", serif');
    expect(fontStack('Evil"Font\\')).toBe('"EvilFont", sans-serif');
    expect(fontStack("constructor")).toBe('"constructor", sans-serif');
    expect(fontStack("__proto__")).toBe('"__proto__", sans-serif');
  });

  it("knows the line height of a font whose stand-in has another", () => {
    expect(knownLineRatio(fontStack("Aptos"))).toBeCloseTo(1.2207, 4);
    expect(knownLineRatio(fontStack("aptos narrow"))).toBeCloseTo(1.2207, 4);
    expect(knownLineRatio(fontStack("Calibri"))).toBeUndefined();
    expect(knownLineRatio(fontStack("Verdana"))).toBeUndefined();
  });
});

describe("shownFont", () => {
  /** A canvas whose text is as wide as in the first of `installed` its font names. */
  const machine = (...installed: string[]) => {
    vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockImplementation((() => {
      const context = {
        font: "",
        measureText: () => {
          const families = context.font.slice(5).split(", ");
          const found = families.find(
            (f) => installed.includes(f.replaceAll('"', "")) || !f.startsWith('"'),
          ) as string;
          return { width: [...found].reduce((sum, c) => sum * 31 + c.charCodeAt(0), 7) };
        },
      };
      return context;
    }) as never);
    return document.implementation.createHTMLDocument();
  };

  it("is the font itself, the one standing in for it, or null for the browser's choice", () => {
    const doc = machine("Calibri", "Roboto", "Tinos");
    expect(shownFont("Calibri", doc)).toBe("Calibri");
    expect(shownFont("Aptos", doc)).toBe("Roboto");
    expect(shownFont("Times New Roman", doc)).toBe("Tinos");
    expect(shownFont("Arial", doc)).toBeNull();
    expect(shownFont("Nobody's Font", doc)).toBeNull();
  });

  it("counts the fonts the page loads, by the name of the one loaded", () => {
    const doc = machine();
    const fonts = [
      { family: '"Foli Aptos"', status: "unloaded" },
      { family: "Carlito", status: "error" },
    ];
    Object.defineProperty(doc, "fonts", { value: fonts });
    expect(shownFont("Aptos", doc)).toBe("Roboto");
    expect(shownFont("Calibri", doc)).toBeNull();
  });

  it("answers the font where nothing can be measured", () => {
    vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(null);
    expect(shownFont("Aptos")).toBe("Aptos");
    expect(shownFont("Aptos", undefined)).toBe("Aptos");
  });
});

describe("substituteFontFaces", () => {
  it("asks for each file of each free font, and leaves out those without an address", () => {
    const files: string[] = [];
    const css = substituteFontFaces((file) => {
      files.push(file);
      return file.includes("caladea") ? null : `/fonts/${file}`;
    });
    expect(new Set(files).size).toBe(4 * (4 * 5 + 2 * 2));
    expect(files).toContain("@fontsource/gelasio/files/gelasio-latin-ext-700-italic.woff2");
    expect(files.some((file) => /(?:caladea|gelasio)-(?:greek|cyrillic)/.test(file))).toBe(false);
    expect(css).not.toContain("Caladea");
    expect(css).toContain(
      '@font-face{font-family:"Carlito";font-weight:400;font-style:normal;font-display:swap;src:url("/fonts/@fontsource/carlito/files/carlito-latin-400-normal.woff2") format("woff2");unicode-range:U+20-7E',
    );
    // Aptos' ascent and descent, over the scale they are drawn at.
    expect(css).toContain(
      'font-family:"Foli Aptos";font-weight:400;font-style:normal;font-display:swap;size-adjust:96.62%;ascent-override:97.18%;descent-override:29.16%;line-gap-override:0%;',
    );
  });

  it("keeps an address inside its rule", () => {
    const css = substituteFontFaces((file) =>
      file.includes("roboto-latin-400-normal") ? 'x")}body{color:red}\n' : null,
    );
    expect(css).toContain('src:url("x%22)}body{color:red}%0A")');
  });

  it("are added to a page once and taken away", () => {
    const remove = loadSubstituteFonts((file) => `/${file}`);
    const added = () =>
      [...document.querySelectorAll("style")].some((s) => s.textContent?.includes("Foli Aptos")) ||
      (document.adoptedStyleSheets ?? []).length > 0;
    expect(added()).toBe(true);
    remove();
    expect(added()).toBe(false);
  });
});
