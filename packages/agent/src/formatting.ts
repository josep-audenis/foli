/**
 * Text formatting (23.4, 43.2): bold, italic, underline (and its styles), strike, font, size,
 * color, highlight, links and the Font dialog's effects, spacing, position, case, language and
 * proofing on a paragraph or on text in it, each through core's command for it, so every change
 * is tracked as the editor tracks it (a formatting change; a link or a case change as the text
 * deleted and inserted again, 23.2).
 */
import {
  changeCase,
  clearFormatting,
  type FindFormat,
  HIGHLIGHT_HEX,
  isMarkActive,
  isSafeHref,
  type MarkJSON,
  normalizeHref,
  type RunEffects,
  removeLink,
  setCharacterSpacing,
  setCharacterStyle,
  setFontFamily,
  setFontSize,
  setHighlight,
  setLanguage,
  setLink,
  setNoProof,
  setRunEffects,
  setRunPosition,
  setTextColor,
  setUnderline,
  setVerticalAlign,
  type TextCase,
  toggleMark,
  UNDERLINE_STYLES,
} from "@folijs/core";
import { LANGUAGE_TAG } from "@folijs/core/internal";
import {
  type Changed,
  type Context,
  changed,
  paragraphAt,
  placesIn,
  quote,
  styleCalled,
} from "./operations.js";
import { type Refusal, type Result, refuse } from "./result.js";

/** What to change of the text; what is left out stays as it is. */
export interface TextFormat {
  bold?: boolean;
  italic?: boolean;
  /** On or off, or one of Word's underline styles ("double", "thick", "dotted", "wave"…). */
  underline?: boolean | (typeof UNDERLINE_STYLES)[number];
  strike?: boolean;
  doubleStrike?: boolean;
  /** All caps. */
  caps?: boolean;
  smallCaps?: boolean;
  hidden?: boolean;
  /** Superscript or subscript; "baseline" puts the text back on the line. */
  script?: "superscript" | "subscript" | "baseline";
  /** Space between the characters in points: positive expands, negative condenses; null: the style's. */
  spacing?: number | null;
  /** Raised (positive) or lowered (negative) in points, the size kept; null: the style's. */
  position?: number | null;
  /** Word's Change Case, tracked as a deletion and an insertion. */
  case?: Exclude<TextCase, "cycle">;
  /** A character style, or a paragraph style that text can be put in, by name; null: none. */
  style?: string | null;
  /** Takes the text's own character formatting off first (Ctrl+Space). */
  clear?: true;
  /** The proofing language, a BCP 47 tag ("en-GB", "fr-FR"); null: the style's. */
  language?: string | null;
  /** Do not check spelling or grammar. */
  noProof?: boolean;
  /** A font's name ("Arial"); null: the style's. */
  font?: string | null;
  /** In points (11, 10.5); null: the style's. */
  size?: number | null;
  /** RRGGBB ("1F3864"); null: the style's. */
  color?: string | null;
  /** One of Word's highlight colors by name ("yellow"); null: none. */
  highlight?: string | null;
  /** A link's address; null takes the link off. */
  link?: string | null;
}

export interface FormatOptions {
  /** Text of the paragraph, as read shows it: only there. Default: the whole paragraph. */
  on?: string;
  /** With `on`: every place it is in the paragraph. */
  all?: boolean;
}

const TOGGLES = ["bold", "italic", "underline", "strike"] as const;
const EFFECTS = ["doubleStrike", "caps", "smallCaps", "hidden"] as const;
/** @internal `case`'s values, for the tool's schema. */
export const CASES = ["sentence", "lower", "upper", "title", "toggle"];
/** @internal `script`'s values, for the tool's schema. */
export const SCRIPTS = ["superscript", "subscript", "baseline"];
const KEYS = new Set<string>([
  ...TOGGLES,
  ...EFFECTS,
  "script",
  "spacing",
  "position",
  "font",
  "size",
  "color",
  "highlight",
  "link",
  "case",
  "clear",
  "style",
  "language",
  "noProof",
]);
const HIGHLIGHTS = Object.keys(HIGHLIGHT_HEX);
const points = (v: unknown) => v === null || (typeof v === "number" && v >= -1584 && v <= 1584);

/** Why `format` cannot be applied as given, or null. */
function wrong(format: unknown): string | null {
  if (!format || typeof format !== "object" || Array.isArray(format))
    return 'format is an object of what to change: { "bold": true, "color": "1F3864" }.';
  const f = format as Record<string, unknown>;
  const keys = Object.keys(f);
  if (!keys.length) return "format names nothing to change.";
  const unknown = keys.find((k) => !KEYS.has(k));
  if (unknown) return `format has no ${quote(unknown)}: it takes ${[...KEYS].join(", ")}.`;
  for (const k of ["bold", "italic", "strike", ...EFFECTS, "noProof"])
    if (f[k] !== undefined && typeof f[k] !== "boolean") return `${k} is true or false.`;
  if (
    f.underline !== undefined &&
    typeof f.underline !== "boolean" &&
    !UNDERLINE_STYLES.includes(f.underline as never)
  )
    return `underline is true or false, or a style: ${UNDERLINE_STYLES.join(", ")}.`;
  if (f.script !== undefined && !SCRIPTS.includes(f.script as string))
    return `script is ${SCRIPTS.join(", ")}.`;
  if (f.spacing !== undefined && !points(f.spacing))
    return "spacing is in points, -1584 to 1584 (negative condenses), or null.";
  if (f.position !== undefined && !points(f.position))
    return "position is in points, -1584 to 1584 (negative lowers), or null.";
  if (f.case !== undefined && !CASES.includes(f.case as string))
    return `case is ${CASES.join(", ")}.`;
  if (f.case !== undefined && f.link !== undefined)
    return "case and link both change the text: give them in two calls.";
  if (f.clear !== undefined && f.clear !== true)
    return "clear is true: it takes the text's own formatting off.";
  if (
    f.language !== undefined &&
    f.language !== null &&
    !(typeof f.language === "string" && LANGUAGE_TAG.test(f.language))
  )
    return 'language is a language tag ("en-GB", "fr-FR"), or null.';
  if (f.font !== undefined && f.font !== null && (typeof f.font !== "string" || !f.font.trim()))
    return "font is a font's name, or null.";
  if (
    f.size !== undefined &&
    f.size !== null &&
    !(typeof f.size === "number" && f.size >= 1 && f.size <= 1638)
  )
    return "size is in points, 1 to 1638, or null.";
  if (
    f.color !== undefined &&
    f.color !== null &&
    !(typeof f.color === "string" && /^#?[0-9A-Fa-f]{6}$/.test(f.color.trim()))
  )
    return 'color is RRGGBB ("1F3864"), or null.';
  if (
    f.highlight !== undefined &&
    f.highlight !== null &&
    !(typeof f.highlight === "string" && HIGHLIGHTS.includes(f.highlight.trim().toLowerCase()))
  )
    return `highlight is one of Word's: ${HIGHLIGHTS.join(", ")}; or null.`;
  if (f.link !== undefined && f.link !== null) {
    if (typeof f.link !== "string" || !isSafeHref(normalizeHref(f.link)))
      return "link is an address (https://…, mailto:…), or null to take a link off.";
  }
  return null;
}

/** What text looks like, to find it by or to give it, in `TextFormat`'s names (54.6). */
export type TextLook = Pick<
  TextFormat,
  "bold" | "italic" | "underline" | "strike" | "doubleStrike" | "caps" | "smallCaps" | "script"
> & {
  font?: string;
  /** In points. */
  size?: number;
  /** RRGGBB. */
  color?: string;
  /** One of Word's highlight colors by name; "none"; to look for, "any" too. */
  highlight?: string;
  /** A paragraph or character style, by name. */
  style?: string;
};

const LOOK = [
  ...TOGGLES,
  "doubleStrike",
  "caps",
  "smallCaps",
  "script",
  "font",
  "size",
  "color",
  "highlight",
  "style",
] as const;

/** @internal `look` as core's find takes it, or why not. `name`: the option it came in. */
export function lookOf(
  context: Context,
  look: unknown,
  name: "format" | "give",
): Refusal | { format: FindFormat } {
  const invalid = (why: string) => refuse("invalid", `${name}: ${why}`);
  if (!look || typeof look !== "object" || Array.isArray(look))
    return invalid('it is an object: { "bold": true, "color": "1F3864" }.');
  const f = look as Record<string, unknown>;
  const other = Object.keys(f).find((k) => !(LOOK as readonly string[]).includes(k));
  if (other) return invalid(`it has no ${quote(other)}: it takes ${LOOK.join(", ")}.`);
  const empty = Object.keys(f).find((k) => f[k] === null);
  if (empty) return invalid(`${empty} needs a value.`);
  const { style, highlight, ...rest } = f;
  const shades = [...HIGHLIGHTS, "none", ...(name === "format" ? ["any"] : [])];
  const shade = shades.find((s) => s.toLowerCase() === String(highlight).trim().toLowerCase());
  if (highlight !== undefined && !shade) return invalid(`highlight is ${shades.join(", ")}.`);
  const why = Object.keys(rest).length || !Object.keys(f).length ? wrong(rest) : null;
  if (why) return invalid(why);
  const run: MarkJSON[] = [];
  const add = (type: string, attrs?: Record<string, unknown>) =>
    run.push(attrs ? { type, attrs } : { type });
  for (const key of ["bold", "italic", "strike", "doubleStrike", "caps", "smallCaps"] as const)
    if (f[key] !== undefined) add(key, { value: f[key] });
  if (f.underline !== undefined)
    add("underline", {
      style: f.underline === true ? "single" : f.underline === false ? "none" : f.underline,
    });
  if (f.script !== undefined) add("verticalAlign", { value: f.script });
  if (f.font !== undefined) {
    const font = (f.font as string).trim();
    add("font", { ascii: font, hAnsi: font });
  }
  // Word's sizes are in half points.
  if (f.size !== undefined) add("fontSize", { value: Math.round((f.size as number) * 2) });
  if (f.color !== undefined)
    add("color", { value: (f.color as string).trim().replace(/^#/, "").toUpperCase() });
  if (highlight !== undefined) add("highlight", shade === "any" ? undefined : { value: shade });
  if (style === undefined) return { format: { run } };
  const found = styleCalled(context, style);
  if ("ok" in found) return found;
  if (found.type !== "paragraph" && found.type !== "character")
    return invalid(`${quote(String(style))} is not a style of paragraphs or text.`);
  return { format: { run, style: found.id } };
}

/** @internal */
export function formatText(
  context: Context,
  handle: string,
  format: TextFormat,
  options: FormatOptions = {},
): Result<Changed> {
  const { editor } = context;
  const why = wrong(format);
  if (why) return refuse("invalid", why);
  const target = paragraphAt(context, handle, "text is formatted in paragraphs");
  if ("ok" in target) return target;
  const places = placesIn(context, handle, target, options.on, options.all === true);
  if (!Array.isArray(places)) return places;
  let style: string | null = null;
  if (format.style != null) {
    const found = styleCalled(context, format.style);
    if ("ok" in found) return found;
    style = found.type === "character" ? found.id : found.linked;
    if (style === null)
      return refuse(
        "invalid",
        `${quote(format.style)} is a style of whole paragraphs: put the paragraph in it with set_style.`,
      );
  }
  const before = editor.state.doc;
  // From the last place: a link while tracking is the text deleted and inserted again, which
  // moves what comes after it.
  for (const { from, to } of [...places].reverse()) {
    if (from === to) continue;
    const select = () => editor.select(from, to);
    if (format.clear) {
      select();
      editor.run(clearFormatting());
    }
    if (format.style !== undefined) {
      select();
      editor.run(setCharacterStyle(style));
    }
    for (const name of TOGGLES) {
      const value = format[name];
      if (value === undefined) continue;
      select();
      if (typeof value === "string") editor.run(setUnderline(value));
      else if (isMarkActive(editor.state, name) !== value) editor.run(toggleMark(name));
    }
    const effects: RunEffects = {};
    for (const name of EFFECTS) if (format[name] !== undefined) effects[name] = format[name];
    if (Object.keys(effects).length) {
      select();
      editor.run(setRunEffects(effects));
    }
    if (format.script !== undefined) {
      select();
      editor.run(setVerticalAlign(format.script));
    }
    if (format.spacing !== undefined) {
      select();
      editor.run(setCharacterSpacing(format.spacing));
    }
    if (format.position !== undefined) {
      select();
      editor.run(setRunPosition(format.position));
    }
    if (format.language !== undefined) {
      select();
      editor.run(setLanguage(format.language));
    }
    if (format.noProof !== undefined) {
      select();
      editor.run(setNoProof(format.noProof));
    }
    if (format.font !== undefined) {
      select();
      editor.run(setFontFamily(format.font));
    }
    if (format.size !== undefined) {
      select();
      editor.run(setFontSize(format.size));
    }
    if (format.color !== undefined) {
      select();
      editor.run(
        setTextColor(format.color === null ? null : `#${format.color.trim().replace(/^#/, "")}`),
      );
    }
    if (format.highlight !== undefined) {
      select();
      const name = format.highlight?.trim().toLowerCase();
      editor.run(setHighlight(name ? (HIGHLIGHT_HEX[name] as string) : null));
    }
    if (format.link !== undefined) {
      select();
      editor.run(format.link === null ? removeLink : setLink(format.link));
    }
    // Last: tracked, the text is deleted and inserted again after it.
    if (format.case !== undefined) {
      select();
      editor.run(changeCase(format.case));
    }
  }
  if (editor.state.doc === before) {
    const read = changed(context, [handle]);
    return {
      ok: true,
      blocks: read.blocks,
      text: `Nothing changed: the text already has that formatting (or is in a locked content control).\n${read.text}`,
    };
  }
  return { ok: true, ...changed(context, [handle]) };
}
