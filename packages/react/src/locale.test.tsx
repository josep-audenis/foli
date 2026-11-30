// @vitest-environment jsdom
import type { FoliDocument } from "@folijs/core";
import { act, cleanup, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import {
  type CompleteLocale,
  FoliEditor,
  type FoliEditorHandle,
  type FoliLocale,
  foliMessages,
  wordRibbonTabs,
} from "./index.js";
import { languageName } from "./languages.js";
import { ca } from "./locales/ca.js";
import { de } from "./locales/de.js";
import { es } from "./locales/es.js";
import { fr } from "./locales/fr.js";
import { it as italian } from "./locales/it.js";
import { pt } from "./locales/pt.js";
import { styleName } from "./StyleGallery.js";

afterEach(cleanup);

const SHIPPED: Record<string, CompleteLocale> = { es, ca, fr, de, it: italian, pt };

const placeholders = (text: string) => (text.match(/\{\w+\}/g) ?? []).sort();

describe("the shipped locales (39.1)", () => {
  for (const [name, locale] of Object.entries(SHIPPED))
    it(`${name} translates every message once, keeping its {values}`, () => {
      expect(Object.keys(locale.messages).sort()).toEqual([...foliMessages].sort());
      for (const message of foliMessages) {
        const text = locale.messages[message];
        expect(text.trim(), message).not.toBe("");
        expect(placeholders(text), message).toEqual(placeholders(message));
      }
    });

  it("lists every component's messages once", () => {
    expect(new Set(foliMessages).size).toBe(foliMessages.length);
    for (const message of ["Bold", "Words", "Find what", "Resolve", "Document", "Close"])
      expect(foliMessages).toContain(message);
  });
});

/** Every message marked: text shown without the mark did not go through the locale. */
const marked: FoliLocale = {
  lang: "en",
  messages: Object.fromEntries(foliMessages.map((message) => [message, `⟦${message}⟧`])),
};

/** Text shown or announced outside the pages that is not a marked message. */
function untranslated(): string[] {
  const found = new Set<string>();
  const check = (text: string | null | undefined) => {
    const trimmed = text?.trim();
    if (trimmed && /[A-Za-z]{2}/.test(trimmed) && !trimmed.includes("⟦")) found.add(trimmed);
  };
  // The document's own text (its pages, the boxes listing its styles and fonts, the language
  // of the selection: named by `lang`, below) is not a message.
  const skip =
    ".foli-page, .foli-toolbar-style, .foli-toolbar-font, .foli-style-gallery, .foli-status-language";
  const walker = document.createTreeWalker(
    document.body,
    NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT,
  );
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const element = node instanceof Text ? node.parentElement : (node as Element);
    if (element?.closest(skip)) continue;
    if (node instanceof Text) check(node.data);
    else
      for (const name of ["aria-label", "title", "placeholder", "alt"])
        check(element?.getAttribute(name));
  }
  return [...found];
}

const doc: FoliDocument = {
  schemaVersion: 15,
  section: {},
  defaults: { run: [{ type: "lang", attrs: { value: "en-GB" } }] },
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [
    {
      id: 1,
      author: "⟦Ana⟧",
      date: "2026-11-30T10:00:00Z",
      content: [{ type: "paragraph", content: [{ type: "text", text: "⟦A note⟧" }] }],
    },
  ],
  content: {
    type: "doc",
    content: [
      {
        type: "paragraph",
        content: [
          { type: "commentStart", attrs: { id: 1 } },
          { type: "text", text: "Hello" },
          { type: "commentEnd", attrs: { id: 1 } },
          { type: "commentReference", attrs: { id: 1 } },
        ],
      },
    ],
  },
};

describe("FoliEditor's locale (39.1)", () => {
  it("speaks the locale in every component it shows, and another locale at once", () => {
    const ref = { current: null as FoliEditorHandle | null };
    const view = (locale: FoliLocale) => (
      <FoliEditor
        ref={(handle) => {
          ref.current = handle;
        }}
        initialContent={doc}
        locale={locale}
        statusBar
        ruler
        comments
        toolbar={wordRibbonTabs}
      />
    );
    const { rerender } = render(view(marked));
    // The find panel and the navigation outline, open.
    act(() => {
      ref.current?.editor.navigation?.("find");
      ref.current?.editor.navigation?.("outline");
    });
    expect(untranslated()).toEqual([]);

    rerender(view(es));
    expect(screen.getByRole("tab", { name: "Inicio" })).toBeTruthy();
    // Its own language for screen readers, whatever the page's.
    expect(screen.getByRole("toolbar", { name: es.messages.Formatting }).getAttribute("lang")).toBe(
      "es",
    );
    expect(
      screen.getByRole("complementary", { name: es.messages.Comments }).getAttribute("lang"),
    ).toBe("es");
    expect(screen.getByRole("dialog", { name: es.messages["Find and replace"] })).toBeTruthy();
    expect(screen.getByRole("complementary", { name: es.messages.Comments })).toBeTruthy();
    // The language of the selection, named in the locale's language.
    expect(screen.getByRole("button", { name: "Inglés (Reino Unido)" })).toBeTruthy();
    rerender(view(de));
    expect(screen.getByRole("tab", { name: de.messages.Home })).toBeTruthy();
    expect(screen.getByRole("button", { name: "Englisch (Vereinigtes Königreich)" })).toBeTruthy();
  });

  it("names Word's built-in styles in the locale's language, whatever their case", () => {
    const t = (message: string) => es.messages[message as keyof typeof es.messages] ?? message;
    expect(styleName(t, "Heading 1")).toBe("Título 1");
    expect(styleName(t, "Footnote text")).toBe(es.messages["Footnote Text"]);
    expect(styleName(t, "My style")).toBe("My style");
  });

  it("names languages in the locale's language", () => {
    expect(languageName("en-GB")).toBe("English (United Kingdom)");
    expect(languageName("en-GB", "es")).toBe("Inglés (Reino Unido)");
    expect(languageName("de-DE", "fr")).toBe("Allemand (Allemagne)");
  });
});
