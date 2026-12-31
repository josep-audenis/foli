import type { NamedTheme } from "@folijs/core";
import { DocxError, type DocxPackage } from "../package.js";

import { THEME_COLORS, theme } from "./parts.js";
import type { Context } from "./properties.js";

const THEME_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

/**
 * The theme a file came with, by its own name, for `FoliToolbar`'s `themes`: it stays on offer once
 * the document has another. Undefined where the file has none, or one without all its colors.
 */
export function packageTheme(pkg: DocxPackage): NamedTheme | undefined {
  const name = pkg
    .relationships(pkg.mainDocument)
    .find((r) => r.type === THEME_REL && !r.external)?.partName;
  if (!name || !pkg.part(name)) return undefined;
  try {
    const { root } = pkg.xml(name);
    // What it leaves out, `importDocx` has reported.
    const report = { unmodeled: () => {} } as unknown as Context["report"];
    const read = theme(root, { report } as Context);
    if (!read || THEME_COLORS.some((slot) => !read.colors[slot])) return undefined;
    const own = root.attributes.find((a) => a.name === "name")?.value.trim();
    return {
      id: "file",
      name: own || read.fonts.major.latin,
      colors: read.colors as NamedTheme["colors"],
      fonts: read.fonts,
    };
  } catch (error) {
    if (!(error instanceof DocxError)) throw error;
    return undefined;
  }
}
