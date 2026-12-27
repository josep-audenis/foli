/**
 * Fonts Word documents ask for and the free ones shown in their place (48.4): the stack a run is
 * drawn in, the font a page really draws, and the `@font-face` rules of an app that wants the
 * free ones loaded. Foli ships no font and loads none by itself.
 */

/** A free font and the files `@fontsource` keeps of it. */
interface Free {
  readonly name: string;
  /** Its npm package under `@fontsource`. */
  readonly pack: string;
  /** Whether that has Greek and Cyrillic. */
  readonly greekCyrillic: boolean;
}

const free = (name: string, greekCyrillic = true): Free => ({
  name,
  pack: name.toLowerCase(),
  greekCyrillic,
});
const ROBOTO = free("Roboto");

/** A Word font's stand-in. */
interface Substitute {
  /** Tried after the font itself, in order. */
  readonly stack: readonly string[];
  /** The one of them the app can load. */
  readonly free: Free;
  /**
   * For a stand-in of other widths: what its text is scaled by to be as wide as the font's, for
   * regular, bold, italic and bold italic, in percent. Loaded, it is a family of its own.
   */
  readonly scale?: readonly [number, number, number, number];
}

/** The family the scaled faces for `font` (a Word font's name) are loaded under. */
const scaled = (font: string) => `Foli ${font}`;

const metric = (first: Free, ...others: string[]): Substitute => ({
  stack: [...others, first.name],
  free: first,
});

/**
 * Metric-compatible fonts where there are: the same advance widths and line heights, so text
 * breaks into the same lines. Aptos has none. Of 30 free fonts Roboto's widths are the nearest:
 * scaled so, the lines of the corpus's text come out within 1% of Aptos' (one standard deviation;
 * regular 0.5%), measured against Office's own fonts on 2026-12-27.
 */
const SUBSTITUTES: Readonly<Record<string, Substitute>> = {
  aptos: {
    stack: [scaled("Aptos"), ROBOTO.name],
    free: ROBOTO,
    scale: [96.62, 100.14, 99.18, 103.03],
  },
  "aptos display": {
    stack: [scaled("Aptos Display"), ROBOTO.name],
    free: ROBOTO,
    scale: [90.3, 93.57, 92.82, 96.45],
  },
  "aptos narrow": {
    stack: [scaled("Aptos Narrow"), ROBOTO.name],
    free: ROBOTO,
    scale: [88.89, 90.66, 91.01, 92.42],
  },
  calibri: metric(free("Carlito")),
  cambria: metric(free("Caladea", false)),
  arial: metric(free("Arimo"), "Liberation Sans"),
  "times new roman": metric(free("Tinos"), "Liberation Serif"),
  "courier new": metric(free("Cousine"), "Liberation Mono"),
  georgia: metric(free("Gelasio", false)),
};
/** The names the scaled ones are given in Word. */
const SCALED_NAMES = ["Aptos", "Aptos Display", "Aptos Narrow"];

/** Aptos' ascent and descent, in ems: what Word sets its lines by. The three share them. */
const APTOS_ASCENT = 0.939;
const APTOS_DESCENT = 0.2817;

const SERIF = new Set(["cambria", "times new roman", "georgia", "garamond", "book antiqua"]);
const MONOSPACE = new Set(["courier new", "consolas", "courier"]);

const substituteOf = (font: string): Substitute | undefined => {
  const key = font.toLowerCase();
  return Object.hasOwn(SUBSTITUTES, key) ? SUBSTITUTES[key] : undefined;
};
const quoted = (font: string) => `"${font.replace(/["\\]/g, "")}"`;

/**
 * A CSS font-family list for a Word font name: the font, its substitutes, a generic family.
 * @internal
 */
export function fontStack(name: string | null): string {
  const font = name ?? "Times New Roman";
  const key = font.toLowerCase();
  const generic = SERIF.has(key) ? "serif" : MONOSPACE.has(key) ? "monospace" : "sans-serif";
  return [font, ...(substituteOf(font)?.stack ?? [])].map(quoted).concat(generic).join(", ");
}

/**
 * The line height, in ems, of a `fontStack` whose stand-ins have another than its font: the
 * font's own whichever is drawn. Undefined for the others, measured in the page.
 * @internal
 */
export function knownLineRatio(stack: string): number | undefined {
  const font = /^"([^"]*)"/.exec(stack)?.[1];
  return font && substituteOf(font)?.scale ? APTOS_ASCENT + APTOS_DESCENT : undefined;
}

const canvases = new WeakMap<Document, CanvasRenderingContext2D | null>();
/** A canvas to measure text with, one a document; null where there is none. */
function canvasOf(doc: Document): CanvasRenderingContext2D | null {
  let context = canvases.get(doc);
  if (context === undefined) {
    try {
      context = doc.createElement("canvas").getContext("2d");
    } catch {
      context = null;
    }
    canvases.set(doc, context);
  }
  return context;
}

/** Whether a page in `doc` can draw `font`: loaded or to be loaded by the page, or installed. */
function available(font: string, doc: Document, context: CanvasRenderingContext2D): boolean {
  for (const face of doc.fonts ?? [])
    if (face.status !== "error" && face.family.replace(/^["']|["']$/g, "") === font) return true;
  // One that is not falls to the next family: the text is then as wide as in that alone.
  const width = (family: string) => {
    context.font = `72px ${family}`;
    return context.measureText("mmmmmmmmmmlliWMQ10@&").width;
  };
  return ["monospace", "serif"].some(
    (generic) => width(`${quoted(font)}, ${generic}`) !== width(generic),
  );
}

/**
 * The font `font`, a Word font's name, is drawn in on a page: its own name when the machine or the
 * page has it, else the name of the free font standing in for it ("Roboto" for Aptos), or null
 * for one the browser chooses. It measures: keep what it answers until the page's fonts change
 * (`document.fonts`' `loadingdone`). Without a canvas (a server) it answers `font`.
 */
export function shownFont(
  font: string,
  doc: Document | undefined = globalThis.document,
): string | null {
  const canvas = doc && canvasOf(doc);
  if (!doc || !canvas) return font;
  if (available(font, doc, canvas)) return font;
  const substitute = substituteOf(font);
  const found = substitute?.stack.find((family) => available(family, doc, canvas));
  if (!substitute || !found) return null;
  return found.startsWith("Foli ") ? substitute.free.name : found;
}

/** The parts of a font `@fontsource` keeps in files of their own, and the text each is for. */
const SUBSETS: readonly (readonly [name: string, range: string])[] = [
  [
    "latin",
    "U+20-7E, U+A0-FF, U+131, U+152-153, U+2C6, U+2DA, U+2DC, U+2013-2014, U+2018-201A, U+201C-201E, U+2022, U+2026, U+2032-2033, U+2039-203A, U+2044, U+20AC, U+2122, U+2212",
  ],
  [
    "latin-ext",
    "U+100-130, U+132-151, U+154-17F, U+192, U+218-21B, U+2C7, U+2DD, U+1E80-1E85, U+1E9E, U+1EF2-1EF3, U+2020-2021",
  ],
  ["greek", "U+384-38A, U+38C, U+38E-3A1, U+3A3-3CE"],
  ["cyrillic", "U+400-45F, U+490-491, U+2116"],
];
const STYLES = [
  ["400", "normal"],
  ["700", "normal"],
  ["400", "italic"],
  ["700", "italic"],
] as const;

/**
 * `@font-face` rules for the free fonts that stand in for Word's (Roboto for Aptos, scaled to its
 * widths and given its line height; Carlito, Caladea, Arimo, Tinos, Cousine and Gelasio for
 * Calibri, Cambria, Arial, Times New Roman, Courier New and Georgia, whose widths they have). A
 * browser gets a file only when text needs it: not where the font itself is installed.
 *
 * `url` gives the address of each file, named as in its npm package
 * (`@fontsource/roboto/files/roboto-latin-400-normal.woff2`), or null to leave it out. The app
 * keeps the files, from those packages; all are under the SIL Open Font License 1.1.
 */
export function substituteFontFaces(url: (file: string) => string | null | undefined): string {
  const rules: string[] = [];
  const add = (family: string, { pack, greekCyrillic }: Free, scale?: Substitute["scale"]) => {
    STYLES.forEach(([weight, style], i) => {
      const by = scale?.[i];
      // Both overrides are scaled with the text.
      const own = by
        ? `size-adjust:${by}%;ascent-override:${((APTOS_ASCENT * 1e4) / by).toFixed(2)}%;descent-override:${((APTOS_DESCENT * 1e4) / by).toFixed(2)}%;line-gap-override:0%;`
        : "";
      for (const [subset, range] of greekCyrillic ? SUBSETS : SUBSETS.slice(0, 2)) {
        const address = url(`@fontsource/${pack}/files/${pack}-${subset}-${weight}-${style}.woff2`);
        if (address)
          rules.push(
            `@font-face{font-family:${quoted(family)};font-weight:${weight};font-style:${style};font-display:swap;${own}src:url("${address.replace(/["\\\n]/g, encodeURIComponent)}") format("woff2");unicode-range:${range}}`,
          );
      }
    });
  };
  for (const font of SCALED_NAMES) add(scaled(font), ROBOTO, substituteOf(font)?.scale);
  for (const { free: font, scale } of Object.values(SUBSTITUTES)) if (!scale) add(font.name, font);
  return rules.join("\n");
}

/**
 * Adds `substituteFontFaces(url)` to a page; returns what takes them away. Call it once, before or
 * after the editor is made: pages are laid out again as the fonts come.
 */
export function loadSubstituteFonts(
  url: (file: string) => string | null | undefined,
  doc: Document = globalThis.document,
): () => void {
  const css = substituteFontFaces(url);
  // A constructed stylesheet: a Content Security Policy without 'unsafe-inline' allows it.
  const View = doc.defaultView as (Window & typeof globalThis) | null;
  if (View?.CSSStyleSheet && Array.isArray(doc.adoptedStyleSheets)) {
    const sheet = new View.CSSStyleSheet();
    sheet.replaceSync(css);
    doc.adoptedStyleSheets = [...doc.adoptedStyleSheets, sheet];
    return () => {
      doc.adoptedStyleSheets = doc.adoptedStyleSheets.filter((other) => other !== sheet);
    };
  }
  const style = doc.createElement("style");
  style.textContent = css;
  doc.head.append(style);
  return () => style.remove();
}
