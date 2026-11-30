// The localisation guide's samples (docs/guides/localization.md): typechecked with the site.
import type { Editor } from "@folijs/core";
import {
  FoliEditor,
  type FoliLocale,
  FoliLocaleProvider,
  FoliStatusBar,
  FoliToolbar,
  wordRibbonTabs,
} from "@folijs/react";
import { de } from "@folijs/react/locales/de"; // or es, ca, fr, it, pt
import { es } from "@folijs/react/locales/es";
import { useState } from "react";

export function GermanEditor() {
  return <FoliEditor locale={de} toolbar={wordRibbonTabs} statusBar contextMenu />;
}

const LOCALES = {
  de: () => import("@folijs/react/locales/de"),
  fr: () => import("@folijs/react/locales/fr"),
};

export function PickedLanguage() {
  const [locale, setLocale] = useState<FoliLocale>();
  const pick = async (name: keyof typeof LOCALES) => setLocale((await LOCALES[name]()).default);
  return (
    <>
      <button type="button" onClick={() => void pick("de")}>
        Deutsch
      </button>
      <FoliEditor locale={locale} />
    </>
  );
}

export function Composed({ editor }: { editor: Editor }) {
  return (
    <FoliLocaleProvider locale={es}>
      <FoliToolbar editor={editor} tabs={wordRibbonTabs} />
      <FoliStatusBar editor={editor} />
    </FoliLocaleProvider>
  );
}

// Made once, outside the component: the same object on every render.
const fewWordsProps = { messages: { Comments: "Notas" } };
export const fewWords = <FoliEditor locale={es} toolbarProps={fewWordsProps} />;

export const myEs: FoliLocale = { ...es, messages: { ...es.messages, Comments: "Notas" } };

export const gl: FoliLocale = {
  lang: "gl",
  messages: {
    Bold: "Negra",
    "Page {page} of {pages}": "Páxina {page} de {pages}",
  },
};
