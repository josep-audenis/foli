/**
 * `exportPdf` (11.12, ADR-0007): a document printed to PDF by a Chromium page the app supplies,
 * from Foli's own layout. The page is given the read-only renderer (`dist/renderer.js`, bundled
 * with `@folijs/core` and `@folijs/view`), which lays the document out on pages, updates its
 * fields from them and adds the editor's print rules; then Chromium prints it. No browser
 * dependency: Playwright's and Puppeteer's pages fit `PdfPage`.
 */
import { readFile } from "node:fs/promises";
import {
  type FieldsReport,
  type FoliDocument,
  parseDocument,
  type ResourceJSON,
  type ReviewView,
  type ShownMarkup,
} from "@folijs/core";

/**
 * What `exportPdf` uses of a page: Playwright's `Page` (1.42+ for the outline and tags) and
 * Puppeteer's `Page` have these. The page is the app's: `exportPdf` replaces its content.
 */
export interface PdfPage {
  setContent(html: string): Promise<unknown>;
  addScriptTag(options: { content: string }): Promise<unknown>;
  // Not generic: Playwright's and Puppeteer's typings of `evaluate` both fit this one.
  evaluate(fn: (arg: RenderInput) => Promise<Rendered>, arg: RenderInput): Promise<unknown>;
  pdf(options: PdfPrintOptions): Promise<Uint8Array>;
}

/** The options `exportPdf` gives `page.pdf`. */
export interface PdfPrintOptions {
  /** Each sheet the size of its section's pages (the print rules' `@page`). */
  preferCSSPageSize: true;
  printBackground: true;
  /** PDF bookmarks from the headings (Chromium; Playwright 1.42+). */
  outline: true;
  /** A tagged PDF (Chromium; Playwright 1.42+). */
  tagged: true;
}

/**
 * A picture's image: bytes with their type (a `.docx` package part is one), an image `data:` URL,
 * `null` for the picture's box, `undefined` for the resource's own `data:` URL. The page loads
 * nothing from the network: a web URL, given here or in the resource, prints the picture's box.
 */
export type PdfImage = { data: Uint8Array; contentType: string } | string | null | undefined;

export interface ExportPdfOptions {
  /** The page that prints: the app's Chromium page (headless), with the document's fonts. */
  page: PdfPage;
  /**
   * The images of the document's pictures, by resource, as bytes or `data:` URLs (for a `.docx`:
   * `(key, r) => (r.part ? pkg.part(`/${r.part}`) : undefined)`).
   */
  resources?: ((key: string, resource: ResourceJSON) => PdfImage) | undefined;
  /** How tracked changes print: `markup` (default), `simple` or `final` (as if accepted). */
  review?: ReviewView | undefined;
  /** What prints of them (Word's Show Markup); balloons never do: changes print in the line. */
  markup?: ShownMarkup | undefined;
  /**
   * The language (`en-US`) of text the document gives none (no `w:lang` in its defaults, styles
   * or runs, as `createDocument`'s), which Chromium hyphenates in (Layout ▸ Hyphenation): the
   * page's `navigator.language` when left out. The document's default language comes first.
   */
  lang?: string | undefined;
  /**
   * CSS added to the page before the document is laid out: `@font-face` rules for fonts the
   * machine does not have, their `src` as `data:` URLs (the page loads nothing from the network).
   * Each face declared is loaded first.
   */
  styles?: string | undefined;
  /**
   * A script run in the page before the document is laid out, which sets
   * `globalThis.foliPdfExtensions` to the editor's extensions (an array): custom nodes and marks
   * then print with their node and mark views (19.3), else as their `.docx` text. The page has
   * no `@folijs/*` module: bundle the extensions' own code into it. It is the app's code, run
   * with the renderer's rights; never build it from a document. A script that fails leaves the
   * views out without an error; a custom node whose attributes its spec refuses throws in the page.
   */
  extensions?: string | undefined;
  /** Stops the export: the call rejects with the signal's reason. */
  signal?: AbortSignal | undefined;
  /**
   * Milliseconds after which the export stops, as `signal` does (a `TimeoutError`): counted from
   * the call, the wait for earlier exports on the page included.
   */
  timeout?: number | undefined;
}

export interface ExportedPdf {
  /** The PDF file. */
  pdf: Uint8Array<ArrayBuffer>;
  /** Its pages. */
  pages: number;
  /** The fields updated before printing, and those left as they were and why. */
  fields: FieldsReport;
  /**
   * The tables printed past their text's edge, perhaps cut off at the page's, as Word prints
   * them: their place in the content of the document given, the page (0-based) and how far, in points.
   */
  wideTables: { index: number; page: number; by: number }[];
}

/** What the page's renderer is given (`renderer.ts`). */
export interface RenderInput {
  document: FoliDocument;
  /** Image URLs by resource key; `null`: the picture's box. */
  images: Record<string, string | null>;
  review: ReviewView;
  markup?: ShownMarkup | undefined;
  styles: string;
  lang: string | undefined;
}

/** What the page's renderer gives back. */
export interface Rendered {
  pages: number;
  fields: FieldsReport;
  wideTables: { index: number; page: number; by: number }[];
}

/** Image types Chromium shows in an `img`; others (EMF, WMF, TIFF) print as the picture's box. */
const SHOWN = new Set([
  "image/png",
  "image/jpeg",
  "image/jpg",
  "image/gif",
  "image/webp",
  "image/bmp",
  "image/svg+xml",
]);

const DATA_IMAGE = /^data:image\//i;

/**
 * Every resource's image as the page shows it: a `data:` URL, or null for the picture's box.
 * Never a web URL: a document could make the server exporting it fetch any address, its own
 * network's included. An SVG is an `img`'s `data:` URL: its scripts never run.
 */
function images(
  document: FoliDocument,
  resources: ExportPdfOptions["resources"],
): Record<string, string | null> {
  const out: Record<string, string | null> = {};
  for (const [key, resource] of Object.entries(document.resources ?? {})) {
    // null from the app is the picture's box; only undefined falls back to the resource's own data.
    const given = resources?.(key, resource);
    const image = given === undefined ? (resource.data ?? null) : given;
    if (image === null || typeof image === "string")
      out[key] = image && DATA_IMAGE.test(image) ? image : null;
    else if (!SHOWN.has(image.contentType.toLowerCase())) out[key] = null;
    else {
      const { data, contentType } = image;
      const base64 = Buffer.from(data.buffer, data.byteOffset, data.byteLength).toString("base64");
      out[key] = `data:${contentType};base64,${base64}`;
    }
  }
  return out;
}

/**
 * The page's document. Its policy keeps everything inside the page: images and fonts from
 * `data:` URLs only, no other request, inline scripts (the renderer) and styles.
 */
const PAGE =
  '<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" ' +
  `content="default-src 'none'; img-src data:; font-src data:; style-src 'unsafe-inline'; ` +
  `script-src 'unsafe-inline'"></head><body></body></html>`;

let bundle: Promise<string> | null = null;

/** The page's renderer, built with the package (`dist/renderer.js`). */
function rendererBundle(): Promise<string> {
  // From src/ (the source condition) and dist/ alike.
  bundle ??= readFile(new URL("../dist/renderer.js", import.meta.url), "utf8").catch(
    (error: unknown) => {
      bundle = null;
      throw new Error("@folijs/pdf: dist/renderer.js is missing; build the package", {
        cause: error,
      });
    },
  );
  return bundle;
}

/**
 * The export each page is running, if any: exports on one page run one after another, never
 * mixed (the second `setContent` would replace the first's document while it prints).
 */
const running = new WeakMap<PdfPage, Promise<unknown>>();

/**
 * Prints `document` to PDF with `options.page`: laid out on Foli's pages, fields updated from
 * them (`PAGE`, `NUMPAGES`, `PAGEREF`, tables of contents…), headers, footers, notes, columns
 * and sections as the editor shows them; each sheet its section's page size; links kept and
 * headings as PDF bookmarks. The page's content is replaced. `document` is validated first
 * (`parseDocument`): an invalid one throws before the page is touched.
 *
 * Exports given one page run one after another, never mixed. `signal` and `timeout` reject the
 * call; the export on the page stops at its next step, and the page is free once it has.
 */
export async function exportPdf(
  document: FoliDocument,
  options: ExportPdfOptions,
): Promise<ExportedPdf> {
  const valid = parseDocument(document);
  const { page } = options;
  if (!page || typeof page.pdf !== "function" || typeof page.evaluate !== "function")
    throw new TypeError("@folijs/pdf: options.page must be a Playwright or Puppeteer page");
  const { timeout } = options;
  if (timeout !== undefined && !(Number.isInteger(timeout) && timeout > 0 && timeout < 2 ** 31))
    throw new TypeError("@folijs/pdf: options.timeout must be a whole number of milliseconds");
  const signals = [options.signal, timeout ? AbortSignal.timeout(timeout) : null].filter(
    (s): s is AbortSignal => !!s,
  );
  // One signal is used as it is: `any` of an app's long-lived signal on every call is avoided.
  const stop = signals.length === 1 ? (signals[0] as AbortSignal) : AbortSignal.any(signals);
  stop.throwIfAborted();
  const input: RenderInput = {
    document: valid,
    images: images(valid, options.resources),
    review: options.review ?? "markup",
    ...(options.markup ? { markup: options.markup } : {}),
    styles: options.styles ?? "",
    lang: options.lang,
  };
  const before = running.get(page) ?? Promise.resolve();
  const work = before.then(() => print(page, input, options.extensions, stop));
  // The page stays taken until this export is done with it, even one its caller gave up on.
  const done = work.catch(() => {});
  running.set(page, done);
  void done.then(() => {
    if (running.get(page) === done) running.delete(page);
  });
  return new Promise((resolve, reject) => {
    const abort = () => reject(stop.reason);
    stop.addEventListener("abort", abort, { once: true });
    work.then(resolve, reject).finally(() => stop.removeEventListener("abort", abort));
  });
}

/** One export on `page`, which no other export uses meanwhile; `stop` checked between steps. */
async function print(
  page: PdfPage,
  input: RenderInput,
  extensions: string | undefined,
  stop: AbortSignal,
): Promise<ExportedPdf> {
  stop.throwIfAborted();
  const script = await rendererBundle();
  stop.throwIfAborted();
  await page.setContent(PAGE);
  stop.throwIfAborted();
  if (extensions) await page.addScriptTag({ content: extensions });
  await page.addScriptTag({ content: script });
  stop.throwIfAborted();
  const rendered = (await page.evaluate(
    (arg: RenderInput) =>
      (
        window as unknown as { foliPdf: { render(input: RenderInput): Promise<Rendered> } }
      ).foliPdf.render(arg),
    input,
  )) as Rendered;
  stop.throwIfAborted();
  const pdf = await page.pdf({
    preferCSSPageSize: true,
    printBackground: true,
    outline: true,
    tagged: true,
  });
  // Playwright's Buffer and Puppeteer's Uint8Array are never over a SharedArrayBuffer.
  return {
    pdf: pdf as Uint8Array<ArrayBuffer>,
    pages: rendered.pages,
    fields: rendered.fields,
    wideTables: rendered.wideTables,
  };
}
