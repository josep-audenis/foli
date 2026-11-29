/** The languages Set Proofing Language offers (38.2), besides the document's own. @internal */
export const LANGUAGES: readonly string[] =
  "af-ZA ar-SA bg-BG ca-ES cs-CZ cy-GB da-DK de-AT de-CH de-DE el-GR en-AU en-CA en-GB en-IE en-IN en-NZ en-US en-ZA es-ES es-MX es-US et-EE eu-ES fa-IR fi-FI fr-BE fr-CA fr-CH fr-FR ga-IE gl-ES he-IL hi-IN hr-HR hu-HU id-ID is-IS it-IT ja-JP ko-KR lt-LT lv-LV mt-MT nb-NO nl-BE nl-NL nn-NO pl-PL pt-BR pt-PT ro-RO ru-RU sk-SK sl-SI sr-Latn-RS sv-SE th-TH tr-TR uk-UA vi-VN zh-CN zh-TW".split(
    " ",
  );

/**
 * `tag` as a language to show: canonical (`en-gb` is `en-GB`), null for none or no language
 * (`x-none`, an older file's LCID).
 * @internal
 */
export function shownLanguage(tag: string | null): string | null {
  if (!tag || !/^[A-Za-z]{2,3}(?:-|$)/.test(tag)) return null;
  try {
    return Intl.getCanonicalLocales(tag)[0] ?? null;
  } catch {
    return null;
  }
}

let names: Intl.DisplayNames | null | undefined;

/**
 * A language's name as Word's lists show it ("English (United Kingdom)"); the tag where the
 * platform has none.
 * shortcut: names are in English, as the components' other strings; follow the components'
 * language when they have one (Phase 39).
 * @internal
 */
export function languageName(tag: string): string {
  if (names === undefined) {
    try {
      names = new Intl.DisplayNames(["en"], { type: "language", languageDisplay: "standard" });
    } catch {
      names = null;
    }
  }
  try {
    return names?.of(tag) ?? tag;
  } catch {
    return tag;
  }
}
