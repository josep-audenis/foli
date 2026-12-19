/**
 * Page setup (43.3): a section's page, tracked as Word tracks it (`w:sectPrChange`), and the
 * document's settings Word cannot track, made only where the session allows it (ADR-0024).
 * Each through the core command the UI runs.
 */
import {
  autoHyphenation,
  type Command,
  convertNotes,
  type DocumentPropertiesJSON,
  defaultTabStop,
  documentProperties,
  documentSections,
  ensureStory,
  type LineNumbersJSON,
  mirrorMargins,
  type NotePropertiesJSON,
  noteNumbers,
  pageColorOf,
  removeSectionBreak,
  type SectionJSON,
  type SectionSetup,
  type StorySide,
  setAutoHyphenation,
  setDefaultTabStop,
  setDifferentEvenPages,
  setDocumentProperties,
  setMirrorMargins,
  setNoteProperties,
  setPageColor,
  setSectionSetup,
  setStoryLinked,
  setWatermark,
  type WatermarkJSON,
  watermarkOf,
} from "@folijs/core";
import { wideTables, wordContext } from "@folijs/core/internal";
import { base64, imageInfo } from "./inserts.js";
import { type Changed, type Context, changed, resolve } from "./operations.js";
import { readBlocks } from "./read.js";
import { type Result, refuse } from "./result.js";
import { runUntracked, untrackedRefusal, withUntracked } from "./untracked.js";

/** Word's paper sizes (portrait), in twips, as the Layout tab's Size menu lists them. */
const PAPER = {
  letter: [12_240, 15_840],
  legal: [12_240, 20_160],
  a3: [16_838, 23_811],
  a4: [11_906, 16_838],
  a5: [8_391, 11_906],
  executive: [10_440, 15_120],
} as const;

const SIDES = ["top", "bottom", "left", "right"] as const;
const MARGINS = ["top", "bottom", "left", "right", "gutter", "header", "footer"] as const;
const STARTS = ["nextPage", "continuous", "evenPage", "oddPage"] as const;

/** What `pageSetup` changes; what it leaves out stays. Lengths in points. */
export interface PageSetup {
  /** The section's margins (Word's Margins), each in points. */
  margins?: {
    top?: number;
    bottom?: number;
    left?: number;
    right?: number;
    gutter?: number;
    header?: number;
    footer?: number;
  };
  orientation?: "portrait" | "landscape";
  /** A paper's name, or its width and height in points (portrait or as given). */
  size?: "letter" | "legal" | "a3" | "a4" | "a5" | "executive" | { width: number; height: number };
  /** `count` columns of equal width, `space` points apart, with a line between (`separator`). */
  columns?: { count: number; space?: number; separator?: boolean };
  /** Where the section starts. */
  start?: "nextPage" | "continuous" | "evenPage" | "oddPage";
  /** The lines numbered in the margin; null: none. `start`: the first number. */
  lineNumbers?: {
    restart?: "continuous" | "newPage" | "newSection";
    start?: number;
    countBy?: number;
    /** From the text, in points; left out: Word's automatic distance. */
    distance?: number;
  } | null;
  /** Borders around the pages; null: none. Width in points, space from the page's edge in points. */
  pageBorders?: {
    style?: string;
    width?: number;
    color?: string;
    space?: number;
    sides?: readonly ("top" | "bottom" | "left" | "right")[];
  } | null;
  /** Removes the section break that ends the section (in the last section, the one before it). */
  removeBreak?: boolean;
  /**
   * A header added where the section shows none (empty: the text tools fill it), or, with
   * `linked`, the section's linked to the previous section's (true, untracked: Word drops the
   * section's own without a revision) or made its own copy (false).
   */
  header?: StorySetup;
  /** As `header`, a footer. */
  footer?: StorySetup;
  /** The section's own first-page header and footer, tracked (`w:titlePg`). */
  differentFirstPage?: boolean;
  /** The document's, untracked: even pages' own headers and footers. */
  differentOddEven?: boolean;
  /** The document's, untracked: how footnotes (or endnotes) are placed and numbered. */
  notes?: {
    kind?: "footnote" | "endnote";
    position?: "pageBottom" | "beneathText" | "sectEnd" | "docEnd";
    format?: "decimal" | "lowerLetter" | "upperLetter" | "lowerRoman" | "upperRoman" | "chicago";
    start?: number;
    restart?: "continuous" | "eachSect" | "eachPage";
  };
  /** The document's, untracked: every footnote made an endnote ("endnote"), or back. */
  convertNotes?: "footnote" | "endnote";
  /** The document's, untracked (ADR-0024): mirrored margins. */
  mirrorMargins?: boolean;
  /** The document's, untracked: automatic hyphenation. */
  hyphenation?: boolean;
  /** The document's, untracked: the interval of the default tab stops, in points. */
  defaultTabStop?: number;
  /** The document's, untracked: the page color, RRGGBB; null: none. */
  pageColor?: string | null;
  /** The document's, untracked: a text or picture watermark in every header; null: none. */
  watermark?: WatermarkSetup | null;
  /** The document's, untracked: its properties (File ▸ Info); "" or null removes one. */
  properties?: {
    title?: string | null;
    subject?: string | null;
    author?: string | null;
    keywords?: string | null;
    comments?: string | null;
    category?: string | null;
  };
}

export interface StorySetup {
  /** Which: the default one, the first page's or the even pages'. Default: the default one. */
  variant?: "default" | "first" | "even";
  linked?: boolean;
}

export type WatermarkSetup =
  | {
      text: string;
      font?: string;
      /** RRGGBB; Word's light gray by default. */
      color?: string;
      layout?: "diagonal" | "horizontal";
    }
  | { picture: Uint8Array; contentType?: string; washout?: boolean };

/** The properties by Word's names, and the document's. */
const PROPERTIES = {
  title: "title",
  subject: "subject",
  author: "creator",
  keywords: "keywords",
  comments: "description",
  category: "category",
} as const satisfies Record<
  keyof NonNullable<PageSetup["properties"]>,
  keyof DocumentPropertiesJSON
>;

/** The document's settings: the change each names, as the answer says it. */
const UNTRACKED = {
  mirrorMargins: "mirrored margins",
  hyphenation: "hyphenation",
  defaultTabStop: "the default tab stops",
  pageColor: "the page color",
  watermark: "the watermark",
  properties: "the document's properties",
  differentOddEven: "different odd and even pages",
  notes: "the note options",
  convertNotes: "the notes converted",
} as const;
const SECTION = [
  "margins",
  "orientation",
  "size",
  "columns",
  "start",
  "lineNumbers",
  "pageBorders",
  "differentFirstPage",
] as const;
const VARIANTS = ["default", "first", "even"] as const;
/** The Note Options dialog's number formats. */
const NOTE_FORMATS = [
  "decimal",
  "lowerLetter",
  "upperLetter",
  "lowerRoman",
  "upperRoman",
  "chicago",
] as const;
const NOTE_POSITIONS = { footnote: ["pageBottom", "beneathText"], endnote: ["docEnd", "sectEnd"] };

const twips = (points: number) => Math.round(points * 20);
const length = (v: unknown, most: number) => typeof v === "number" && v >= 0 && v <= most;
const COLOR = /^[0-9A-Fa-f]{6}$/;
/** What XML 1.0 cannot hold (a control character, half of a character): a save would fail. */
const UNWRITABLE =
  // biome-ignore lint/suspicious/noControlCharactersInRegex: control characters are what goes
  /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
/** @internal Word's line styles for a border (`ST_Border`), its art borders left out. */
export const LINES = new Set([
  "single",
  "thick",
  "double",
  "dotted",
  "dashed",
  "dotDash",
  "dotDotDash",
  "triple",
  "thinThickSmallGap",
  "thickThinSmallGap",
  "thinThickThinSmallGap",
  "thinThickMediumGap",
  "thickThinMediumGap",
  "thinThickThinMediumGap",
  "thinThickLargeGap",
  "thickThinLargeGap",
  "thinThickThinLargeGap",
  "wave",
  "doubleWave",
  "dashSmallGap",
  "dashDotStroked",
  "threeDEmboss",
  "threeDEngrave",
  "outset",
  "inset",
]);

/** A section's setup changed as `setup` says, or why not. */
function sectionChange(current: SectionJSON, setup: PageSetup): SectionSetup | string {
  const out: SectionSetup = {};
  if (setup.margins !== undefined) {
    const m = setup.margins as Record<string, unknown>;
    if (!m || typeof m !== "object") return "margins are an object of points.";
    const margins: Record<string, number> = {};
    for (const [side, value] of Object.entries(m)) {
      if (!(MARGINS as readonly string[]).includes(side))
        return `margins are ${MARGINS.join(", ")}.`;
      if (!length(value, 1584)) return "A margin is in points, 0 to 1584.";
      margins[side] = twips(value as number);
    }
    out.margins = margins;
  }
  let width = current.pageSize?.width ?? PAPER.letter[0];
  let height = current.pageSize?.height ?? PAPER.letter[1];
  let landscape =
    (current.pageSize?.orientation ?? (width > height ? "landscape" : "portrait")) === "landscape";
  if (setup.size !== undefined) {
    const paper =
      typeof setup.size === "string" ? PAPER[setup.size as keyof typeof PAPER] : undefined;
    const given =
      typeof setup.size === "object" &&
      setup.size &&
      length(setup.size.width, 1584) &&
      length(setup.size.height, 1584)
        ? [twips(setup.size.width), twips(setup.size.height)]
        : undefined;
    const [w, h] = paper ?? given ?? [];
    if (!w || !h)
      return `size is one of ${Object.keys(PAPER).join(", ")}, or { width, height } in points (1 to 1584).`;
    // A paper keeps the page's orientation; a size given is as given.
    [width, height] = paper && landscape ? [h, w] : [w, h];
    if (given) landscape = w > h;
    out.pageSize = { width, height, orientation: landscape ? "landscape" : "portrait" };
  }
  if (setup.orientation !== undefined) {
    if (setup.orientation !== "portrait" && setup.orientation !== "landscape")
      return 'orientation is "portrait" or "landscape".';
    // The page turns: its sides swap when it changes orientation.
    const turn = landscape !== (setup.orientation === "landscape");
    out.pageSize = {
      width: turn ? height : width,
      height: turn ? width : height,
      orientation: setup.orientation,
    };
  }
  if (setup.columns !== undefined) {
    const c = setup.columns as Record<string, unknown> | null;
    if (!c || !Number.isInteger(c.count) || (c.count as number) < 1 || (c.count as number) > 45)
      return "columns needs count, 1 to 45.";
    if (c.space !== undefined && !length(c.space, 1584)) return "columns space is in points.";
    // Equal columns, as Word's presets and Columns dialog make them.
    const before = current.columns ?? {};
    const space = c.space === undefined ? before.space : twips(c.space as number);
    const separator = c.separator === undefined ? before.separator : c.separator === true;
    out.columns = {
      count: c.count as number,
      ...(space === undefined ? {} : { space }),
      ...(separator ? { separator: true } : {}),
    };
  }
  if (setup.start !== undefined) {
    if (!(STARTS as readonly string[]).includes(setup.start))
      return `start is one of ${STARTS.join(", ")}.`;
    // Word writes no type for a section that starts on a new page.
    out.type = setup.start === "nextPage" ? undefined : setup.start;
  }
  if (setup.lineNumbers !== undefined) {
    const n = setup.lineNumbers;
    if (n === null) out.lineNumbers = undefined;
    else {
      if (typeof n !== "object") return "lineNumbers is an object, or null for none.";
      if (n.restart !== undefined && !["continuous", "newPage", "newSection"].includes(n.restart))
        return "lineNumbers restart is continuous, newPage or newSection.";
      const whole = (v: unknown, most: number) =>
        v === undefined || (Number.isInteger(v) && (v as number) >= 1 && (v as number) <= most);
      if (!whole(n.start, 32_767) || !whole(n.countBy, 100))
        return "lineNumbers start (1 to 32767) and countBy (1 to 100) are whole numbers.";
      if (n.distance !== undefined && !length(n.distance, 1584))
        return "lineNumbers distance is in points.";
      const { restart: _, ...was } = current.lineNumbers ?? { countBy: 1 };
      const restart = n.restart ?? current.lineNumbers?.restart;
      const numbers: LineNumbersJSON = {
        ...was,
        ...(n.countBy === undefined ? {} : { countBy: n.countBy }),
        // Word's "Start at" is one more than what it writes.
        ...(n.start === undefined ? {} : { start: n.start - 1 }),
        ...(n.distance === undefined ? {} : { distance: twips(n.distance) }),
        // Continuous as Word writes it: no restart.
        ...(restart && restart !== "continuous" ? { restart } : {}),
      };
      out.lineNumbers = numbers;
    }
  }
  if (setup.pageBorders !== undefined) {
    const b = setup.pageBorders;
    if (b === null) out.pageBorders = undefined;
    else {
      if (typeof b !== "object") return "pageBorders is an object, or null for none.";
      if (b.color !== undefined && b.color !== "auto" && !COLOR.test(b.color))
        return "pageBorders color is RRGGBB.";
      if (b.width !== undefined && !(length(b.width, 6) && b.width >= 0.25))
        return "pageBorders width is in points, 0.25 to 6.";
      if (b.space !== undefined && !length(b.space, 31))
        return "pageBorders space is 0 to 31 points.";
      const sides = b.sides ?? SIDES;
      if (!Array.isArray(sides) || !sides.length || sides.some((s) => !SIDES.includes(s)))
        return `pageBorders sides are some of ${SIDES.join(", ")}.`;
      if (b.style !== undefined && !LINES.has(b.style as string))
        return "pageBorders style is a Word line style: single, double, dotted, dashed, thick, triple, wave, dotDash… (art borders are not offered).";
      // Word's Page Borders dialog's: a single half-point line, 24 points from the page's edge.
      const line = {
        style: b.style ?? "single",
        size: Math.round((b.width ?? 0.5) * 8),
        space: b.space ?? 24,
        color: b.color && b.color !== "auto" ? b.color.toUpperCase() : "auto",
      };
      out.pageBorders = {
        offsetFrom: "page",
        ...Object.fromEntries(sides.map((side) => [side, line])),
      };
    }
  }
  if (setup.differentFirstPage !== undefined) {
    if (typeof setup.differentFirstPage !== "boolean")
      return "differentFirstPage is true or false.";
    out.titlePage = setup.differentFirstPage ? true : undefined;
  }
  return out;
}

/** A header's or footer's setup checked, or why not. */
function storySetup(
  side: string,
  given: unknown,
): (Required<Pick<StorySetup, "variant">> & StorySetup) | string {
  const g = given as StorySetup | null;
  if (!g || typeof g !== "object" || Array.isArray(g))
    return `${side} is an object: { variant?, linked? }.`;
  const extra = Object.keys(g).find((k) => k !== "variant" && k !== "linked");
  if (extra) return `${side} has no ${extra}.`;
  if (g.variant !== undefined && !(VARIANTS as readonly string[]).includes(g.variant))
    return `${side} variant is default, first or even.`;
  if (g.linked !== undefined && typeof g.linked !== "boolean")
    return `${side} linked is true or false.`;
  return { ...g, variant: g.variant ?? "default" };
}

/** The note options checked, as core takes them, or why not. */
function noteSetup(
  given: unknown,
): { kind: "footnote" | "endnote"; changes: NotePropertiesJSON } | string {
  const n = given as NonNullable<PageSetup["notes"]> | null;
  if (!n || typeof n !== "object" || Array.isArray(n))
    return "notes is an object: { kind?, position?, format?, start?, restart? }.";
  const extra = Object.keys(n).find(
    (k) => !["kind", "position", "format", "start", "restart"].includes(k),
  );
  if (extra) return `notes has no ${extra}.`;
  const kind = n.kind ?? "footnote";
  if (kind !== "footnote" && kind !== "endnote") return "notes kind is footnote or endnote.";
  const changes: NotePropertiesJSON = {};
  if (n.position !== undefined) {
    if (!NOTE_POSITIONS[kind].includes(n.position))
      return `An ${kind === "footnote" ? "footnote's" : "endnote's"} position is ${NOTE_POSITIONS[kind].join(" or ")}.`;
    changes.position = n.position;
  }
  if (n.format !== undefined) {
    if (!(NOTE_FORMATS as readonly string[]).includes(n.format))
      return `notes format is one of ${NOTE_FORMATS.join(", ")}.`;
    changes.format = n.format;
  }
  if (n.restart !== undefined) {
    const restarts =
      kind === "footnote" ? ["continuous", "eachSect", "eachPage"] : ["continuous", "eachSect"];
    if (!restarts.includes(n.restart)) return `notes restart is ${restarts.join(", ")}.`;
    changes.restart = n.restart;
  }
  if (n.start !== undefined) {
    if (!Number.isInteger(n.start) || n.start < 1 || n.start > 16_383)
      return "notes start is a whole number, 1 to 16383.";
    // Word's rule: numbers that restart start at 1.
    if ((n.restart ?? "continuous") !== "continuous" && n.start !== 1)
      return "Numbers that restart start at 1, as in Word.";
    changes.start = n.start;
  }
  if (!Object.keys(changes).length)
    return "notes: say what to change (position, format, start, restart).";
  return { kind, changes };
}

/** The section a block of the body is in, by its place among the document's sections. */
function sectionOf(context: Context, pos: number): number {
  const $pos = context.editor.state.doc.resolve(pos);
  const start = $pos.depth ? $pos.before(1) : pos;
  let index = 0;
  context.editor.state.doc.forEach((node, at) => {
    if (node.attrs.section && at + node.nodeSize <= start) index++;
  });
  return index;
}

/** A watermark's setup as core takes it, with its picture's image; or why not. */
function watermarkFrom(
  context: Context,
  given: WatermarkSetup,
): { watermark: WatermarkJSON; image?: { contentType: string; data: string } } | string {
  const setup = sectionAt0(context);
  const m = setup.margins ?? {};
  // The first section's text width: Word's Auto.
  const area =
    (setup.pageSize?.width ?? PAPER.letter[0]) -
    (m.left ?? 1440) -
    (m.right ?? 1440) -
    (m.gutter ?? 0);
  const fit = (v: number) => Math.max(1, Math.min(Math.round(v), 31_680));
  if (given && typeof given === "object" && "text" in given) {
    if (typeof given.text !== "string" || !given.text.trim())
      return "A watermark's text is needed.";
    if (given.color !== undefined && !COLOR.test(given.color)) return "watermark color is RRGGBB.";
    if (given.text.length > 200) return "A watermark's text is at most 200 characters.";
    if (UNWRITABLE.test(given.text)) return "A watermark's text has a character Word cannot hold.";
    if (
      given.font !== undefined &&
      (typeof given.font !== "string" ||
        given.font.length > 31 ||
        given.font.includes('"') ||
        UNWRITABLE.test(given.font))
    )
      return "watermark font is a font's name, at most 31 characters.";
    // As Word sizes it (the UI's textWatermark): Auto, its box a third as tall per letter.
    const letters = Math.max([...given.text].length, 1);
    const diagonal = given.layout !== "horizontal";
    const width = diagonal ? (area * Math.SQRT2) / (1 + 3 / letters) : area;
    return {
      watermark: {
        kind: "text",
        text: given.text,
        font: given.font || "Calibri",
        color: (given.color ?? "C0C0C0").toUpperCase(),
        semitransparent: true,
        ...(diagonal ? { rotation: 315 } : {}),
        width: fit(width),
        height: fit((3 * width) / letters),
      },
    };
  }
  if (given && typeof given === "object" && "picture" in given) {
    if (!(given.picture instanceof Uint8Array) || !given.picture.length)
      return "A picture watermark needs its image's bytes.";
    const info = imageInfo(given.picture);
    const contentType = given.contentType ?? info?.contentType;
    if (!info || info.width < 1 || info.height < 1 || !contentType)
      return "The watermark's image is not a .png, .jpg or .gif whose size can be read.";
    // Word's Auto scale: as wide as the text area.
    return {
      watermark: {
        kind: "picture",
        ...(given.washout === false ? {} : { washout: true }),
        width: fit(area),
        height: fit((area * info.height) / info.width),
      },
      image: { contentType, data: `data:${contentType};base64,${base64(given.picture)}` },
    };
  }
  return "watermark is { text, font?, color?, layout? }, a picture, or null for none.";
}

const sectionAt0 = (context: Context): SectionJSON =>
  documentSections(context.editor.state)[0]?.setup ?? {};

/** The handles of the tables wider than their text. */
const wideHandles = (context: Context) =>
  new Set(
    // The document is read only when there are some.
    (wideTables(context.editor.state).size ? readBlocks(context.editor.state, context.handles) : [])
      .filter((block) => block.wider)
      .map((block) => block.handle),
  );

/**
 * @internal Changes the page setup of the section `handle` is in (null: every section's), and
 * the document's settings Word cannot track, which only a session allowing untracked edits makes.
 * All or nothing: the caller runs it whole.
 */
export function pageSetup(
  context: Context,
  handle: string | null,
  setup: PageSetup,
): Result<Changed> {
  if (!setup || typeof setup !== "object") return refuse("invalid", "setup is an object.");
  const known = new Set<string>([
    ...SECTION,
    "removeBreak",
    "header",
    "footer",
    ...Object.keys(UNTRACKED),
  ]);
  const unknown = Object.keys(setup).find((k) => !known.has(k));
  if (unknown) return refuse("invalid", `page setup has no ${unknown}.`);
  const { editor } = context;
  const wideBefore = wideHandles(context);
  const stories: [StorySide, Required<Pick<StorySetup, "variant">> & StorySetup][] = [];
  for (const side of ["header", "footer"] as const) {
    if (setup[side] === undefined) continue;
    const checked = storySetup(side, setup[side]);
    if (typeof checked === "string") return refuse("invalid", checked);
    stories.push([side, checked]);
  }
  const asked = Object.keys(UNTRACKED).filter((k) => setup[k as keyof PageSetup] !== undefined);
  const untracked: string[] = asked.map((k) => UNTRACKED[k as keyof typeof UNTRACKED]);
  for (const [side, s] of stories)
    if (s.linked === true) untracked.push(`the ${side} linked to the previous section's`);
  if (untracked.length && !context.untracked) return untrackedRefusal(untracked);
  const section = SECTION.filter((k) => setup[k] !== undefined);
  if (!section.length && !asked.length && !stories.length && !setup.removeBreak)
    return refuse("invalid", "Say what to change: margins, size, header, pageColor…");

  // The sections: the block's, or every one.
  let indexes: number[];
  if (handle !== null && handle !== undefined) {
    if (context.story)
      return refuse(
        "invalid",
        "A header's or footer's page is its section's: name a block of the body.",
      );
    const found = resolve(context, handle);
    if ("ok" in found) return found;
    indexes = [sectionOf(context, found.pos)];
  } else {
    if (setup.removeBreak)
      return refuse("invalid", "removeBreak needs the handle of a block in the section.");
    indexes = documentSections(editor.state).map((_, i) => i);
  }
  const said: string[] = [];
  if (section.length) {
    let done = 0;
    for (const index of indexes) {
      const current = documentSections(editor.state)[index]?.setup ?? {};
      const change = sectionChange(current, setup);
      if (typeof change === "string") return refuse("invalid", change);
      if (editor.run(setSectionSetup(change, index))) done++;
    }
    if (!done)
      return refuse(
        "invalid",
        "The page setup is so already, or would leave no room for text: nothing was changed.",
      );
    const count = documentSections(editor.state).length;
    said.push(
      `Page setup changed as a tracked change (${section.join(", ")}): ${
        handle === null || handle === undefined
          ? count === 1
            ? "the document's one section"
            : done === count
              ? `every section (${count})`
              : `${done} of ${count} sections (the others are so already, or would leave no room for text)`
          : `section ${(indexes[0] as number) + 1} of ${count}`
      }.`,
    );
  }
  if (setup.removeBreak) {
    const sections = documentSections(editor.state);
    if (sections.length < 2)
      return refuse(
        "invalid",
        "The document has one section: there is no section break to remove.",
      );
    const holder = sections[indexes[0] as number]?.pos;
    editor.select(
      holder === null || holder === undefined ? editor.state.doc.content.size - 1 : holder + 1,
    );
    if (!editor.run(removeSectionBreak))
      return refuse("refused", "The section break could not be removed. Nothing was changed.");
    said.push("Section break removed, as a tracked deletion of its paragraph mark.");
  }

  // Headers and footers: one added where none shows, or linked, as the Header & Footer tab does.
  const made: string[] = [];
  const at = handle === null || handle === undefined ? null : (indexes[0] as number);
  for (const [side, { variant, linked }] of stories) {
    const which = `${variant === "default" ? "" : `${variant === "first" ? "first page" : "even pages"} `}${side}`;
    if (linked !== undefined) {
      if (at === null || at < 1)
        return refuse(
          "invalid",
          `${side} linked needs the handle of a block in a section after the first: the first has no previous one.`,
        );
      const command = setStoryLinked(side, variant, linked, at);
      const done = linked ? runUntracked(context, command) : editor.run(command);
      if (linked && done) made.push(`the ${which} of section ${at + 1} linked to the previous`);
      else
        said.push(
          done
            ? `The ${which} of section ${at + 1} is its own now, a copy of the previous section's: edit it apart.`
            : `The ${which} of section ${at + 1} is ${linked ? "linked" : "its own"} already.`,
        );
      continue;
    }
    const index = at ?? 0;
    const shown = () => {
      if (variant === "first")
        return documentSections(editor.state)[index]?.setup.titlePage === true;
      if (variant === "even")
        return (
          setup.differentOddEven === true ||
          (setup.differentOddEven === undefined &&
            wordContext(editor.state)?.envelope.settings?.evenAndOddHeaders === true)
        );
      return true;
    };
    if (!shown())
      return refuse(
        "invalid",
        `A ${which} shows only with ${variant === "first" ? "differentFirstPage" : "differentOddEven"}: turn it on in the same call.`,
      );
    said.push(
      editor.run(ensureStory(side, variant, index))
        ? `A ${which} added, empty: read with headers gives its handle, which the text tools fill (tracked).`
        : `The section shows a ${which} already: read with headers gives its handle.`,
    );
  }

  // The document's settings, each a command run untracked.
  // Each with whether the document has its value already: a command that changes nothing and
  // does not find it there refused the value.
  const commands: [string, Command, () => boolean][] = [];
  const points = (v: unknown, most: number) => typeof v === "number" && v > 0 && v <= most;
  if (setup.mirrorMargins !== undefined) {
    if (typeof setup.mirrorMargins !== "boolean")
      return refuse("invalid", "mirrorMargins is true or false.");
    const on = setup.mirrorMargins;
    commands.push([
      UNTRACKED.mirrorMargins,
      setMirrorMargins(on),
      () => mirrorMargins(editor.state) === on,
    ]);
  }
  if (setup.hyphenation !== undefined) {
    if (typeof setup.hyphenation !== "boolean")
      return refuse("invalid", "hyphenation is true or false.");
    const on = setup.hyphenation;
    commands.push([
      UNTRACKED.hyphenation,
      setAutoHyphenation(on),
      () => autoHyphenation(editor.state) === on,
    ]);
  }
  if (setup.defaultTabStop !== undefined) {
    if (!points(setup.defaultTabStop, 1584))
      return refuse("invalid", "defaultTabStop is in points, above 0 and at most 1584.");
    const value = Math.max(1, twips(setup.defaultTabStop));
    commands.push([
      UNTRACKED.defaultTabStop,
      setDefaultTabStop(value),
      () => defaultTabStop(editor.state) === value,
    ]);
  }
  if (setup.pageColor !== undefined) {
    if (
      setup.pageColor !== null &&
      !(typeof setup.pageColor === "string" && COLOR.test(setup.pageColor))
    )
      return refuse("invalid", "pageColor is RRGGBB, or null for none.");
    const color = setup.pageColor?.toUpperCase() ?? null;
    commands.push([
      UNTRACKED.pageColor,
      setPageColor(color),
      () => (pageColorOf(editor.state)?.toUpperCase() ?? null) === color,
    ]);
  }
  if (setup.watermark !== undefined) {
    if (setup.watermark === null)
      commands.push([UNTRACKED.watermark, setWatermark(null), () => !watermarkOf(editor.state)]);
    else {
      const made = watermarkFrom(context, setup.watermark);
      if (typeof made === "string") return refuse("invalid", made);
      const { picture: _, ...wanted } = made.watermark;
      commands.push([
        UNTRACKED.watermark,
        setWatermark(made.watermark, made.image),
        () => {
          const { picture: __, ...now } = watermarkOf(editor.state) ?? { picture: "" };
          return JSON.stringify(now) === JSON.stringify(wanted);
        },
      ]);
    }
  }
  if (setup.properties !== undefined) {
    const p = setup.properties as Record<string, unknown> | null;
    if (!p || typeof p !== "object") return refuse("invalid", "properties is an object.");
    const changes: Record<string, string | null> = {};
    for (const [name, value] of Object.entries(p)) {
      const key = PROPERTIES[name as keyof typeof PROPERTIES];
      if (!key) return refuse("invalid", `properties are ${Object.keys(PROPERTIES).join(", ")}.`);
      if (value !== null && typeof value !== "string")
        return refuse("invalid", `properties ${name} is text, or null to remove it.`);
      if (typeof value === "string" && value.length > 10_000)
        return refuse("invalid", `properties ${name} is at most 10000 characters.`);
      if (typeof value === "string" && UNWRITABLE.test(value.replace(/[\t\n\r]/g, "")))
        return refuse("invalid", `properties ${name} has a character Word cannot hold.`);
      changes[key] = value as string | null;
    }
    commands.push([
      UNTRACKED.properties,
      setDocumentProperties(changes),
      () => {
        const now = documentProperties(editor.state) as Record<string, string | undefined>;
        return Object.entries(changes).every(
          ([key, value]) => (now[key] ?? "") === (value?.replace(/\r\n?/g, "\n").trim() ?? ""),
        );
      },
    ]);
  }
  if (setup.differentOddEven !== undefined) {
    if (typeof setup.differentOddEven !== "boolean")
      return refuse("invalid", "differentOddEven is true or false.");
    const on = setup.differentOddEven;
    commands.push([
      UNTRACKED.differentOddEven,
      setDifferentEvenPages(on),
      () => (wordContext(editor.state)?.envelope.settings?.evenAndOddHeaders === true) === on,
    ]);
  }
  if (setup.notes !== undefined) {
    const notes = noteSetup(setup.notes);
    if (typeof notes === "string") return refuse("invalid", notes);
    commands.push([UNTRACKED.notes, setNoteProperties(notes.kind, notes.changes), () => false]);
  }
  if (setup.convertNotes !== undefined) {
    const to = setup.convertNotes;
    if (to !== "footnote" && to !== "endnote")
      return refuse("invalid", "convertNotes is footnote or endnote: what every note becomes.");
    commands.push([
      UNTRACKED.convertNotes,
      convertNotes(to),
      // None of the other kind: nothing to convert.
      () => {
        const envelope = wordContext(editor.state)?.envelope;
        return !envelope || noteNumbers(editor.state.doc, envelope).every((n) => n.kind === to);
      },
    ]);
  }
  const same: string[] = [];
  for (const [what, command, current] of commands) {
    if (runUntracked(context, command)) made.push(what);
    else if (current()) same.push(what);
    else
      return refuse(
        "invalid",
        `The document cannot hold that value for ${what}: nothing was changed.`,
      );
  }
  if (same.length) said.push(`Already so, not changed: ${same.join(", ")}.`);
  // Converted notes are new stories: their old handles name nothing.
  if (made.includes(UNTRACKED.convertNotes))
    said.push("The notes have new handles: read with notes again before editing them.");
  if (!said.length && !made.length)
    return refuse("invalid", "Nothing was changed: the page setup is so already.");
  // The tables a narrower text no longer holds (47.3).
  const wide = [...wideHandles(context)].filter((table) => !wideBefore.has(table));
  if (wide.length)
    said.push(`Tables that no longer fit their page:\n${changed(context, wide).text}`);
  const blocks =
    handle && setup.removeBreak ? changed(context, [handle]) : { blocks: [], text: "" };
  return {
    ok: true,
    ...withUntracked(
      { blocks: blocks.blocks, text: [...said, blocks.text].filter(Boolean).join("\n") },
      made,
    ),
  };
}
