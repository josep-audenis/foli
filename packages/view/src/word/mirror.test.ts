// @vitest-environment jsdom
import { createDocument, createEditor, type FoliDocument, setMirrorMargins } from "@folijs/core";
import { afterEach, describe, expect, it } from "vitest";
import { EditorView } from "../index.js";
import { renderDocument } from "./pages.js";

/** Mirrored margins (42.5): an even page's left and right margins swapped, its text as wide. */

const MARGINS = { left: 1800, right: 1440 };
/** Two pages (a next-page section break), margins mirrored or not. */
const twoPages = (mirror: boolean): FoliDocument => {
  const doc = createDocument(
    {
      type: "doc",
      content: [
        {
          type: "paragraph",
          attrs: { section: { margins: MARGINS } },
          content: [{ type: "text", text: "Odd" }],
        },
        { type: "paragraph", content: [{ type: "text", text: "Even" }] },
      ],
    },
    { margins: MARGINS },
  );
  return { ...doc, schemaVersion: 17, settings: mirror ? { mirrorMargins: true } : {} };
};
const sides = (page: HTMLElement | undefined) => [
  page?.style.paddingLeft,
  page?.style.paddingRight,
];

let cleanup: (() => void)[] = [];
afterEach(() => {
  for (const done of cleanup) done();
  cleanup = [];
});

describe("mirrored margins", () => {
  it("swap an even page's sides in renderDocument", () => {
    const container = document.createElement("div");
    document.body.append(container);
    cleanup.push(() => container.remove());
    const { pages } = renderDocument(twoPages(true), container);
    expect(pages).toHaveLength(2);
    expect(sides(pages[0])).toEqual(["120px", "96px"]);
    expect(sides(pages[1])).toEqual(["96px", "120px"]);
    const plain = renderDocument(twoPages(false), container).pages;
    expect(sides(plain[1])).toEqual(["120px", "96px"]);
  });

  it("swap them in the editing view, and back when turned off", () => {
    const host = document.createElement("div");
    document.body.append(host);
    const editor = createEditor({ document: twoPages(true) });
    const view = new EditorView(host, editor);
    cleanup.push(() => {
      view.destroy();
      host.remove();
    });
    const page = (p: number) => host.querySelectorAll<HTMLElement>(".foli-page")[p];
    const left = (p: number) => Number.parseFloat(page(p)?.style.paddingLeft ?? "");
    expect(left(0)).toBeCloseTo(31.75);
    expect(left(1)).toBeCloseTo(25.4);
    expect(Number.parseFloat(page(1)?.style.paddingRight ?? "")).toBeCloseTo(31.75);
    expect(editor.run(setMirrorMargins(false))).toBe(true);
    expect(left(1)).toBeCloseTo(31.75);
  });
});
