/**
 * Style sets and paragraph spacing (phase 55, ADR-0031): the look of a document's text changed
 * through its styles and defaults (ADR-0026), in the colors and fonts of its theme; and that look
 * taken from one document for another (Set as Default, through an app's hook). One undo step, not
 * tracked.
 */
import { deepEqual } from "../model/attrs.js";
import type { MarkJSON } from "../model/index.js";
import {
  type BorderJSON,
  type FoliDocument,
  type ParagraphPropertiesJSON,
  type StyleJSON,
  schemaVersionOf,
  type ThemeJSON,
} from "../v3/document.js";
import {
  type ThemeColorJSON,
  themeAttrs,
  themeColor,
  themeFill,
  tinted,
} from "../v3/themecolor.js";
import { attempt } from "./attempt.js";
import { closeHistory } from "./history.js";
import type { Command, EditorState } from "./state.js";
import { linked } from "./styles.js";
import { onTheme, stepChoice, themeFontMark } from "./themes.js";
import { untracked } from "./track.js";
import { storyBody, type WordEnvelope, withLook, wordContext } from "./word.js";
import { defaultParagraphStyleOf, ensureStyle, styleNamed } from "./wordformat.js";

type Look = { paragraph?: ParagraphPropertiesJSON; run?: MarkJSON[] };
/** Of a set's numbers: points, but for lines (multiples). */
interface Spec {
  /** The text: its size, the space after a paragraph, its lines. */
  text: readonly [size: number, after: number, lines: number];
  headings: {
    font: "major" | "minor";
    /** Heading 1 to 9; what follows the last is as it. */
    sizes: readonly number[];
    before: readonly number[];
    after: number;
    colors: readonly ThemeColorJSON[];
    bold?: boolean;
    caps?: boolean;
    /** Heading 1's (and Heading 2's, thinner) line under it. */
    rule?: ThemeColorJSON;
    /** Heading 1's fill. */
    fill?: ThemeColorJSON;
    center?: boolean;
  };
  title: {
    size: number;
    color: ThemeColorJSON;
    bold?: boolean;
    caps?: boolean;
    center?: boolean;
    rule?: ThemeColorJSON;
  };
  /** Quotes and the subtitle. */
  accent: ThemeColorJSON;
}

const of = (color: string, change: { tint?: string; shade?: string } = {}): ThemeColorJSON => ({
  color,
  ...change,
});
const TEXT = of("text1");
const DARK = of("accent1", { shade: "BF" });
const SOFT = of("text1", { tint: "A6" });

const SPECS = {
  tidy: {
    text: [11, 8, 1.15],
    headings: {
      font: "major",
      sizes: [18, 14, 12, 11],
      before: [18, 12, 10],
      after: 4,
      colors: [DARK],
      bold: true,
    },
    title: { size: 28, color: of("text2") },
    accent: SOFT,
  },
  report: {
    text: [11, 6, 1.08],
    headings: {
      font: "major",
      sizes: [16, 13, 11],
      before: [20, 14, 10],
      after: 6,
      colors: [of("text2"), DARK],
      rule: of("accent1"),
    },
    title: { size: 26, color: of("text2"), rule: of("accent1") },
    accent: of("text2"),
  },
  banner: {
    text: [10.5, 8, 1.2],
    headings: {
      font: "minor",
      sizes: [15, 13, 11.5, 10.5],
      before: [16, 14, 10],
      after: 6,
      colors: [DARK],
      bold: true,
      fill: of("accent1", { tint: "33" }),
    },
    title: { size: 30, color: DARK, bold: true },
    accent: DARK,
  },
  press: {
    text: [11.5, 0, 1.25],
    headings: {
      font: "major",
      sizes: [17, 14, 12],
      before: [22, 16, 12],
      after: 8,
      colors: [TEXT],
      center: true,
    },
    title: { size: 32, color: TEXT, center: true, rule: TEXT },
    accent: SOFT,
  },
  signal: {
    text: [10.5, 7, 1.1],
    headings: {
      font: "major",
      sizes: [14, 12, 11, 10.5],
      before: [18, 12, 8],
      after: 3,
      colors: [DARK, of("accent2", { shade: "BF" }), of("text1")],
      bold: true,
      caps: true,
    },
    title: { size: 24, color: DARK, bold: true, caps: true },
    accent: of("accent2", { shade: "BF" }),
  },
  dense: {
    text: [10, 3, 1],
    headings: {
      font: "minor",
      sizes: [13, 11.5, 10.5, 10],
      before: [10, 8, 6],
      after: 2,
      colors: [TEXT, TEXT, SOFT],
      bold: true,
    },
    title: { size: 20, color: TEXT, bold: true },
    accent: SOFT,
  },
} as const satisfies Record<StyleSetId, Spec>;

/** A style set's id. */
export type StyleSetId = "tidy" | "report" | "banner" | "press" | "signal" | "dense";
/** Foli's own style sets, each with its name in English. */
export const STYLE_SETS: readonly { id: StyleSetId; name: string }[] = [
  { id: "tidy", name: "Tidy" },
  { id: "report", name: "Report" },
  { id: "banner", name: "Banner" },
  { id: "press", name: "Press" },
  { id: "signal", name: "Signal" },
  { id: "dense", name: "Dense" },
];

const at = <T>(list: readonly T[], i: number): T => list[Math.min(i, list.length - 1)] as T;
const twips = (points: number) => Math.round(points * 20);
const lines = (by: number) => ({ line: Math.round(by * 240), lineRule: "auto" as const });

/** The looks a set gives, by style name, in the colors of `theme`. */
function looksOf(spec: Spec, theme: ThemeJSON | undefined): Map<string, Look> {
  const hex = ({ color, tint, shade }: ThemeColorJSON) =>
    tinted(themeColor(theme, color) ?? "000000", tint, shade);
  const color = (link: ThemeColorJSON): MarkJSON => ({
    type: "color",
    attrs: { value: hex(link), ...themeAttrs(link) },
  });
  const size = (points: number): MarkJSON => ({
    type: "fontSize",
    attrs: { value: points * 2, complexScript: points * 2 },
  });
  // As it is read back from a file: on is the mark itself.
  const toggle = (type: string, value: boolean): MarkJSON => ({
    type,
    attrs: { ...(value ? {} : { value }), complexScript: value },
  });
  const line = (link: ThemeColorJSON, eighths: number): BorderJSON => ({
    style: "single",
    size: eighths,
    space: 4,
    color: hex(link),
    ...themeAttrs(link),
  });
  const { headings, title, accent } = spec;
  const justification = (center: boolean | undefined) => (center ? "center" : "left");
  const looks = new Map<string, Look>([["Normal", {}]]);
  for (let i = 0; i < 9; i++) {
    const rule = i < 2 && headings.rule;
    const fill = i === 0 && headings.fill;
    looks.set(`heading ${i + 1}`, {
      paragraph: {
        spacing: {
          before: twips(at(headings.before, i)),
          after: twips(headings.after),
          ...lines(1),
        },
        justification: justification(headings.center),
        ...(rule ? { borders: { bottom: line(rule, i ? 4 : 8) } } : {}),
        ...(fill ? { shading: { pattern: "clear", fill: hex(fill), ...themeFill(fill) } } : {}),
      },
      run: [
        themeFontMark(headings.font),
        // Below the third, a heading is told from the text by its slant.
        toggle("bold", !!headings.bold),
        toggle("italic", i > 3),
        ...(headings.caps && i < 2 ? [{ type: "caps" }] : []),
        color(at(headings.colors, i)),
        size(at(headings.sizes, i)),
      ],
    });
  }
  looks.set("Title", {
    paragraph: {
      spacing: { before: 0, after: twips(12), ...lines(1) },
      justification: justification(title.center),
      ...(title.rule ? { borders: { bottom: line(title.rule, 12) } } : {}),
    },
    run: [
      themeFontMark("major"),
      toggle("bold", !!title.bold),
      ...(title.caps ? [{ type: "caps" }] : []),
      color(title.color),
      size(title.size),
    ],
  });
  looks.set("Subtitle", {
    paragraph: {
      spacing: { before: 0, after: twips(14) },
      justification: justification(title.center),
    },
    run: [themeFontMark("minor"), color(accent), size(Math.round(title.size / 2))],
  });
  const quoted = { indent: { left: 720, right: 720 } };
  looks.set("Quote", {
    paragraph: { ...quoted, spacing: { before: twips(8), after: twips(8) } },
    run: [toggle("italic", true), color(accent)],
  });
  looks.set("Intense Quote", {
    paragraph: {
      ...quoted,
      spacing: { before: twips(12), after: twips(12) },
      borders: { left: line(of("accent1"), 24) },
    },
    run: [toggle("italic", false), toggle("bold", true), color(DARK)],
  });
  looks.set("caption", {
    paragraph: { spacing: { before: 0, after: twips(10), ...lines(1) } },
    run: [toggle("italic", true), color(accent), size(9)],
  });
  return looks;
}

/** Those of a set's styles that a document without them gets: what its gallery shows first. */
const ADDED = [
  "heading 1",
  "heading 2",
  "heading 3",
  "Title",
  "Subtitle",
  "Quote",
  "Intense Quote",
];

/** `envelope` in style set `spec`, and the ids of the styles the set gave a look. */
function inSet(state: EditorState, envelope: WordEnvelope, spec: Spec, write: boolean) {
  let next = onTheme(envelope);
  for (const name of ADDED)
    next = ensureStyle(state, name, "paragraph", next, write)?.envelope ?? next;
  const looks = looksOf(spec, next.theme);
  const ids = new Map<string, Look>();
  for (const [name, look] of looks) {
    const id =
      name === "Normal"
        ? defaultParagraphStyleOf({ envelope: next })
        : styleNamed({ envelope: next }, name);
    if (id) ids.set(id, look);
  }
  const [size, after, by] = spec.text;
  const text: Look = {
    paragraph: { spacing: { before: 0, after: twips(after), ...lines(by) } },
    run: [
      themeFontMark("minor"),
      { type: "fontSize", attrs: { value: size * 2, complexScript: size * 2 } },
    ],
  };
  const { ext: _, ...defaults } = withLook(next.defaults as Look & { ext?: string }, text);
  const seen = new Set<string>();
  const before = next;
  next = {
    ...next,
    defaults: { ...next.defaults, ...defaults },
    styles: next.styles.map((style) => {
      const look = ids.get(style.id);
      // With duplicate ids the first is the style, as in Word.
      if (!look || seen.has(style.id)) return style;
      seen.add(style.id);
      return withLook(style, look);
    }),
  };
  return { envelope: linked(next, before), ids: [...ids.keys()] };
}

/**
 * Gives the document one of Foli's style sets: its text, headings, title, quotes and captions look
 * as the set says, in the colors and fonts of its theme. The defaults and those styles change;
 * kept are formatting given to text directly, styles the document made, table, list and character
 * styles, and of each style its name, what it is based on and followed by, its list, its outline
 * level and its place in the gallery. A document without a theme gets one (`setTheme`).
 */
export function applyStyleSet(id: StyleSetId): Command {
  const command: Command = (state, dispatch) => {
    const body = storyBody(state);
    if (body) return dispatch ? body.run(command) : body.can(command);
    const envelope = wordContext(state)?.envelope;
    if (!envelope || !Object.hasOwn(SPECS, id)) return false;
    if (!dispatch) return true;
    const { envelope: next, ids } = inSet(state, envelope, SPECS[id], true);
    if (sameLook(envelope, next)) return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(untracked, true).setMeta(closeHistory, true);
      stepChoice(state, tr, next, { defaults: true, styles: ids });
    });
  };
  return command;
}

/** The order of marks says nothing: a file gives them in its own. */
const sameLook = (a: WordEnvelope, b: WordEnvelope): boolean => {
  const sorted = <T extends { run?: MarkJSON[] }>(one: T): T =>
    one.run
      ? {
          ...one,
          run: [...one.run].sort((x, y) => (x.type < y.type ? -1 : x.type > y.type ? 1 : 0)),
        }
      : one;
  return (
    deepEqual(a.theme, b.theme) &&
    deepEqual(sorted(a.defaults), sorted(b.defaults)) &&
    deepEqual(a.styles.map(sorted), b.styles.map(sorted))
  );
};

const setsAt = new WeakMap<WordEnvelope["styles"], [WordEnvelope, StyleSetId | null]>();
/** The style set the document is in, as it stands; null for none, or one changed since. */
export function styleSetAt(state: EditorState): StyleSetId | null {
  const envelope = wordContext(state)?.envelope;
  if (!envelope?.theme) return null;
  const known = setsAt.get(envelope.styles);
  if (known && known[0].theme === envelope.theme && known[0].defaults === envelope.defaults)
    return known[1];
  const found =
    STYLE_SETS.find(({ id }) => {
      const next = inSet(state, envelope, SPECS[id], false).envelope;
      return sameLook(withoutColors(envelope), withoutColors(next));
    })?.id ?? null;
  setsAt.set(envelope.styles, [envelope, found]);
  return found;
}

/** `envelope` without the colors stored beside links: a theme chosen since leaves them behind. */
const withoutColors = (envelope: WordEnvelope): WordEnvelope => {
  const plain = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(plain);
    if (!value || typeof value !== "object") return value;
    const { themeColor, themeFill } = value as Record<string, unknown>;
    return Object.fromEntries(
      Object.entries(value)
        .filter(
          ([key]) => !(themeColor && /^(value|color)$/.test(key)) && !(themeFill && key === "fill"),
        )
        .map(([key, v]) => [key, plain(v)]),
    );
  };
  return { ...envelope, styles: plain(envelope.styles) as StyleJSON[] };
};

/** The space between paragraphs and lines: points before and after, and lines (multiples). */
export interface DocumentSpacing {
  before: number;
  after: number;
  lines: number;
}

/** Foli's own paragraph spacings, each with its name in English. */
export const DOCUMENT_SPACINGS = [
  { id: "flush", name: "Flush", before: 0, after: 0, lines: 1 },
  { id: "snug", name: "Snug", before: 0, after: 4, lines: 1.05 },
  { id: "even", name: "Even", before: 0, after: 6, lines: 1.15 },
  { id: "airy", name: "Airy", before: 0, after: 9, lines: 1.3 },
  { id: "roomy", name: "Roomy", before: 0, after: 12, lines: 1.5 },
  { id: "twofold", name: "Twofold", before: 0, after: 8, lines: 2 },
] as const satisfies readonly (DocumentSpacing & { id: string; name: string })[];

/** The spacing of the document's plain text (its default paragraph style); null for exact lines. */
export function documentSpacingAt(state: EditorState): DocumentSpacing | null {
  const context = wordContext(state);
  if (!context) return null;
  const { spacing } = context.resolver.paragraph({}).paragraph;
  const { before, after, line, lineRule } = spacing;
  if (lineRule !== "auto" && line !== null) return null;
  return { before: before / 20, after: after / 20, lines: (line ?? 240) / 240 };
}

/**
 * Sets the space between the document's paragraphs and lines: its defaults', and its default
 * paragraph style's (Normal), which goes over them. Styles and paragraphs with a spacing of their
 * own keep it. One undo step, not tracked.
 */
export function setDocumentSpacing({ before, after, lines: by }: DocumentSpacing): Command {
  const command: Command = (state, dispatch) => {
    const body = storyBody(state);
    if (body) return dispatch ? body.run(command) : body.can(command);
    const envelope = wordContext(state)?.envelope;
    const fits = (n: number, max: number) => Number.isFinite(n) && n >= 0 && n <= max;
    if (!envelope || !fits(before, 1584) || !fits(after, 1584) || !fits(by, 132) || by < 0.25)
      return false;
    const spacing = { before: twips(before), after: twips(after), ...lines(by) };
    const { defaults } = envelope;
    const normal = defaultParagraphStyleOf({ envelope });
    const styles = envelope.styles.map((style) => {
      if (style.id !== normal || !style.paragraph?.spacing) return style;
      const { spacing: _, ...kept } = style.paragraph;
      const { paragraph: _was, ...rest } = style;
      return Object.keys(kept).length ? { ...rest, paragraph: kept } : rest;
    });
    const next = {
      ...envelope,
      defaults: { ...defaults, paragraph: { ...defaults.paragraph, spacing } },
      styles,
    };
    if (sameLook(envelope, next)) return false;
    return attempt(state, dispatch, (tr) => {
      tr.setMeta(untracked, true).setMeta(closeHistory, true);
      stepChoice(state, tr, next, {});
    });
  };
  return command;
}

/**
 * How a document looks, without what it says: its theme, its defaults and its styles of text, for
 * an app to keep (as JSON) and give a new document (`withDocumentLook`).
 */
export interface DocumentLook {
  theme?: ThemeJSON;
  defaults: Pick<FoliDocument["defaults"], "paragraph" | "run">;
  styles: StyleJSON[];
}

/** The look of `state`'s document: its theme, defaults, and Word's styles that a set changes. */
export function documentLook(state: EditorState): DocumentLook | null {
  const envelope = wordContext(state)?.envelope;
  if (!envelope) return null;
  const { theme, defaults } = envelope;
  const names = new Set([...looksOf(SPECS.tidy, theme).keys()].map((name) => name.toLowerCase()));
  const normal = defaultParagraphStyleOf({ envelope });
  const seen = new Set<string>();
  const styles = envelope.styles.flatMap((style): StyleJSON[] => {
    const { id, type, name, paragraph = {}, run } = style;
    if (type !== "paragraph" || seen.has(id)) return [];
    if (id !== normal && !names.has(name?.toLowerCase() ?? "")) return [];
    seen.add(id);
    // Its list is the document's own.
    const { numbering: _, ext: _ext, ...kept } = paragraph as typeof paragraph & { ext?: string };
    return [
      {
        id,
        type,
        name: id === normal ? "Normal" : (name as string),
        ...(Object.keys(kept).length ? { paragraph: kept } : {}),
        ...(run?.length ? { run } : {}),
      },
    ];
  });
  return structuredClone({
    ...(theme ? { theme } : {}),
    defaults: {
      ...(defaults.paragraph ? { paragraph: defaults.paragraph } : {}),
      ...(defaults.run ? { run: defaults.run } : {}),
    },
    styles,
  });
}

/**
 * `document`, a new one, with the look an app kept (`documentLook`). Its content, page and lists
 * stay as they are. The result is checked when an editor opens it, as any document is.
 */
export function withDocumentLook(document: FoliDocument, look: DocumentLook): FoliDocument {
  const { theme, defaults, styles } = structuredClone(look);
  const normal = defaultParagraphStyleOf({ envelope: document as unknown as WordEnvelope });
  const next = [...document.styles];
  for (const style of styles) {
    const name = style.name?.toLowerCase();
    const at = next.findIndex(
      (s) =>
        s.type === "paragraph" &&
        (name === "normal" ? s.id === normal : s.name?.toLowerCase() === name),
    );
    const { paragraph, run } = style;
    const given = { ...(paragraph ? { paragraph } : {}), ...(run ? { run } : {}) };
    if (at < 0) {
      if (next.some((s) => s.id === style.id)) continue;
      next.push({ ...style, ...(normal ? { basedOn: normal, next: normal } : {}) });
    } else {
      const { paragraph: was, run: _run, ...rest } = next[at] as StyleJSON;
      const { numbering } = was ?? {};
      next[at] = {
        ...rest,
        ...given,
        ...(numbering ? { paragraph: { ...paragraph, numbering } } : {}),
      };
    }
  }
  const { theme: _was, ...rest } = document;
  // The language is the document's, not its look's: kept when the look says none.
  const language = document.defaults.run?.find((mark) => mark.type === "language");
  const kept =
    language && !defaults.run?.some((mark) => mark.type === "language")
      ? { ...defaults, run: [...(defaults.run ?? []), language] }
      : defaults;
  const made = { ...rest, ...(theme ? { theme } : {}), defaults: kept, styles: next };
  return { ...made, schemaVersion: schemaVersionOf(made) };
}
