// @vitest-environment jsdom
import { createDocument, createEditor, type FoliDocument, type SectionJSON } from "@folijs/core";
import { withEnvelope, wordContext } from "@folijs/core/internal";
import { afterEach, describe, expect, it } from "vitest";
import { EditorView } from "../index.js";
import {
  PAGE_BORDERS_ATTR,
  pageBordersElement,
  pageColor,
  showsPageBorders,
} from "./decoration.js";
import { renderDocument } from "./pages.js";

/** Page decoration drawn (32.1): the page color and a section's page borders. */

const BOX = { width: 800, height: 1000, top: 96, right: 96, bottom: 96, left: 120 };
const line = { style: "single", size: 12, space: 24, color: "FF0000" };

describe("page borders", () => {
  it("are placed from the page's edge or outside the text", () => {
    const fromPage = pageBordersElement(
      document,
      { offsetFrom: "page", top: line, left: { ...line, space: 12 } },
      BOX,
      true,
    ) as HTMLElement;
    expect(fromPage.style.top).toBe("32px");
    expect(fromPage.style.left).toBe("16px");
    expect(fromPage.style.borderTop).toBe("2px solid rgb(255, 0, 0)");
    expect(fromPage.style.zIndex).toBe("1");
    expect(fromPage.getAttribute("aria-hidden")).toBe("true");
    // From the text (Word's default): space and the border's width outside the margins.
    const fromText = pageBordersElement(
      document,
      { bottom: { ...line, space: 4 }, zOrder: "back" },
      BOX,
      true,
    ) as HTMLElement;
    expect(fromText.style.bottom).toBe(`${96 - (4 * 96) / 72 - 2}px`);
    expect(fromText.style.zIndex).toBe("-1");
    expect(pageBordersElement(document, { top: { style: "none" } }, BOX, true)).toBeNull();
  });

  it("show on the pages `display` names", () => {
    expect(showsPageBorders({}, false)).toBe(true);
    expect(showsPageBorders({ display: "firstPage" }, true)).toBe(true);
    expect(showsPageBorders({ display: "firstPage" }, false)).toBe(false);
    expect(showsPageBorders({ display: "notFirstPage" }, true)).toBe(false);
    expect(pageColor({ background: { color: "auto" } }, undefined)).toBeUndefined();
    expect(pageColor({ background: { color: "FFF2CC" } }, undefined)).toBe("#FFF2CC");
    // A theme color is the document's theme's, whatever was written beside it.
    const { theme } = createDocument();
    const named = { background: { color: "FFF2CC", themeColor: "accent2" } };
    expect(pageColor(named, theme)).toBe(theme ? `#${theme.colors.accent2}` : "#FFF2CC");
    const own = {
      fonts: { major: { latin: "A" }, minor: { latin: "A" } },
      colors: { accent2: "112233" },
    };
    expect(pageColor(named, own)).toBe("#112233");
  });
});

const decorated = (section: SectionJSON = {}): FoliDocument => {
  const doc = createDocument(
    { type: "doc", content: [{ type: "paragraph", content: [{ type: "text", text: "Hi" }] }] },
    { pageBorders: { offsetFrom: "page", top: line, left: line }, ...section },
  );
  return { ...doc, schemaVersion: 9, settings: { background: { color: "DEEAF6" } } };
};

let cleanup: (() => void)[] = [];
afterEach(() => {
  for (const done of cleanup) done();
  cleanup = [];
});

describe("renderDocument", () => {
  it("draws the page color and borders on each page", () => {
    const container = document.createElement("div");
    document.body.append(container);
    cleanup.push(() => container.remove());
    const { pages } = renderDocument(decorated(), container);
    const page = pages[0] as HTMLElement;
    expect(page.style.background).toContain("rgb(222, 234, 246)");
    expect(page.style.getPropertyValue("print-color-adjust")).toBe("exact");
    expect(page.querySelector(`[${PAGE_BORDERS_ATTR}]`)).not.toBeNull();
    const plain = renderDocument(createDocument(), container).pages[0] as HTMLElement;
    expect(plain.style.background).toContain("rgb(255, 255, 255)");
    expect(plain.querySelector(`[${PAGE_BORDERS_ATTR}]`)).toBeNull();
  });

  it("hyphenates headers, footers and notes with the body; Don't hyphenate stays (42.7)", () => {
    const container = document.createElement("div");
    document.body.append(container);
    cleanup.push(() => container.remove());
    // jsdom measures no lines (the notes' layout asks a range for them).
    const range = Range.prototype as { getClientRects?: (() => unknown) | undefined };
    const had = range.getClientRects;
    range.getClientRects ??= () => [];
    cleanup.push(() => {
      range.getClientRects = had;
    });
    const story = (kind: "header" | "footer" | "footnote", text: string) => ({
      kind,
      content: {
        type: "doc",
        content: [
          {
            type: "paragraph",
            content: [
              ...(kind === "footnote" ? [{ type: "noteMark" }] : []),
              { type: "text", text },
            ],
          },
        ],
      },
    });
    const hyphenated = (on: boolean): FoliDocument => {
      const doc = createDocument({
        type: "doc",
        content: [
          {
            type: "paragraph",
            content: [
              { type: "text", text: "Body" },
              { type: "noteReference", attrs: { story: "footnote:1" } },
            ],
          },
          {
            type: "paragraph",
            attrs: { suppressAutoHyphens: true },
            content: [{ type: "text", text: "Kept" }],
          },
        ],
      });
      return {
        ...doc,
        schemaVersion: 17,
        settings: { ...doc.settings, autoHyphenation: on },
        section: { ...doc.section, headers: { default: "rIdH" }, footers: { default: "rIdF" } },
        stories: {
          rIdH: story("header", "Header"),
          rIdF: story("footer", "Footer"),
          "footnote:1": story("footnote", "Note"),
        },
      };
    };
    const hyphensOf = (text: string) => {
      let element: HTMLElement | null =
        [...container.querySelectorAll("p")].find((p) => p.textContent?.includes(text)) ?? null;
      // `hyphens` is inherited: the nearest element that sets it.
      while (element && !element.style.getPropertyValue("hyphens")) element = element.parentElement;
      return element?.style.getPropertyValue("hyphens") ?? "";
    };
    const on = renderDocument(hyphenated(true), container);
    for (const text of ["Body", "Header", "Footer", "Note"])
      expect(hyphensOf(text), text).toBe("auto");
    expect(hyphensOf("Kept")).toBe("manual");
    on.destroy();
    renderDocument(hyphenated(false), container);
    for (const text of ["Body", "Header", "Footer", "Note"]) expect(hyphensOf(text), text).toBe("");
  });

  it("names the language of text with none on its container: the document's, else the option's", () => {
    const container = document.createElement("div");
    document.body.append(container);
    cleanup.push(() => container.remove());
    const pages = renderDocument(createDocument(), container, { lang: "de-DE" });
    expect(container.lang).toBe("de-DE");
    pages.destroy();
    expect(container.hasAttribute("lang")).toBe(false);
    const english = createDocument();
    english.defaults.run = [{ type: "lang", attrs: { value: "en-GB" } }];
    renderDocument(english, container, { lang: "de-DE" });
    expect(container.lang).toBe("en-GB");
    // The app's own language for the container stays.
    const own = document.createElement("div");
    own.lang = "ca";
    document.body.append(own);
    cleanup.push(() => own.remove());
    renderDocument(english, own, { lang: "de-DE" }).destroy();
    expect(own.lang).toBe("ca");
    // Left out, nothing: the web page's language.
    const plain = document.createElement("div");
    document.body.append(plain);
    cleanup.push(() => plain.remove());
    renderDocument(createDocument(), plain);
    expect(plain.hasAttribute("lang")).toBe(false);
  });
});

describe("EditorView", () => {
  it("draws them, and again when they change", () => {
    const host = document.createElement("div");
    document.body.append(host);
    const editor = createEditor({ document: decorated() });
    const view = new EditorView(host, editor);
    cleanup.push(() => {
      view.destroy();
      host.remove();
    });
    const page = () => host.querySelector(".foli-page") as HTMLElement;
    expect(page().style.backgroundColor).toBe("rgb(222, 234, 246)");
    expect(page().querySelector(`[${PAGE_BORDERS_ATTR}]`)).not.toBeNull();
    // A change of the envelope alone: the color goes, the borders too.
    const envelope = wordContext(editor.state)?.envelope;
    if (!envelope) throw new Error("no envelope");
    const { pageBorders: _gone, ...section } = envelope.section;
    editor.dispatch(withEnvelope(editor.state.tr, { ...envelope, settings: {}, section }));
    expect(page().style.backgroundColor).toBe("");
    expect(page().querySelector(`[${PAGE_BORDERS_ATTR}]`)).toBeNull();
  });
});
