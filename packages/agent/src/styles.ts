/**
 * Styles themselves (50.8): what each is, and one made, changed or deleted, each through core's
 * command. Word tracks no change of a style: only a session that makes untracked edits does it
 * (ADR-0024). Its formatting is given as format_text's and format_paragraph's, set by the same code.
 */
import {
  changeStyle,
  createStyle,
  deleteStyle,
  documentStyles,
  type NewStyle,
  type StyleDefinition,
  type StyleInfo,
  type StyleProblem,
  styleDefinition,
  styleProblem,
  usedStyles,
} from "@folijs/core";
import { draftLook, styleDraft, styleLook } from "@folijs/core/internal";
import { formatText, type TextFormat } from "./formatting.js";
import { Handles } from "./handles.js";
import { type Changed, type Context, quote, styleCalled } from "./operations.js";
import { formatParagraphs, type ParagraphFormat } from "./paragraphs.js";
import { oneLine } from "./read.js";
import { type Refusal, type Result, refuse } from "./result.js";
import { runUntracked, untrackedRefusal, withUntracked } from "./untracked.js";

/** A style of the document, by the names the other tools take. */
export interface StyleItem {
  name: string;
  type: "paragraph" | "character";
  basedOn: string | null;
  /** The style of the paragraph after one in it; null: the same. */
  next: string | null;
  /** Whether text of the document is in it. */
  used: boolean;
  /** One of Word's own: changed, never renamed or deleted. */
  builtIn: boolean;
  /** Whether the Styles gallery shows it. */
  gallery: boolean;
  /** Its text as it shows: font, points, bold, italic, color. */
  look: string;
}

/** What to change of a style; what is left out stays as it is. */
export interface StyleChange {
  /** Make the style: `name` is the new one's. */
  create?: true;
  /** Delete it: its paragraphs become Normal's, its text keeps no style. Alone. */
  delete?: true;
  /** A new name. */
  rename?: string;
  /** `create`: a paragraph style (the default; text alone can be put in it too), or text's. */
  type?: "paragraph" | "character";
  /** The style it is based on, by name; null: none. */
  basedOn?: string | null;
  /** The style of the paragraph after one in it, by name; null: the same. */
  next?: string | null;
  /** Whether the Styles gallery shows it. */
  gallery?: boolean;
  /** Its text's formatting, as `formatText` takes it. */
  text?: Omit<TextFormat, "case" | "link" | "style">;
  /** Its paragraphs' formatting, as `formatParagraphs` takes it. */
  paragraph?: Omit<ParagraphFormat, "list" | "numbering">;
}

const KEYS = [
  "create",
  "delete",
  "rename",
  "type",
  "basedOn",
  "next",
  "gallery",
  "text",
  "paragraph",
];

const PROBLEMS: Record<StyleProblem, string> = {
  "name-missing": "A style needs a name.",
  "name-invalid":
    "A style's name cannot have braces, backslashes, semicolons, commas or control characters, nor more than 253 characters.",
  "name-taken": "Another style has that name.",
  "built-in": "It is one of Word's own styles: they can be changed, not renamed, deleted or made.",
  loop: "A style cannot be based on itself, nor on one that is based on it.",
  "wrong-base": "A style is based on, and followed by, one of its own type that the document has.",
  unknown: "The document has no such style.",
};

/** @internal The styles there are, as `list_styles` with details says them. */
export function styleList(context: Context): StyleItem[] {
  const { state } = context.editor;
  const all = documentStyles(state).filter((s) => !s.hidden);
  const names = new Map(documentStyles(state).map((s) => [s.id, oneLine(s.name)]));
  const used = usedStyles(state);
  return all.map((s) => {
    const look = styleLook(state, s.id);
    return {
      name: oneLine(s.name),
      type: s.type,
      basedOn: s.basedOn === null ? null : (names.get(s.basedOn) ?? null),
      next: s.next === null ? null : (names.get(s.next) ?? null),
      used: used.has(s.id),
      builtIn: s.builtIn,
      gallery: s.quick,
      look: look
        ? [
            look.font.ascii && oneLine(look.font.ascii),
            `${look.size / 2} pt`,
            look.bold && "bold",
            look.italic && "italic",
            look.color,
          ]
            .filter(Boolean)
            .join(" ")
        : "",
    };
  });
}

/** Why `change` cannot be made as given, or null. */
function wrong(change: unknown): string | null {
  if (!change || typeof change !== "object" || Array.isArray(change))
    return 'change is an object of what to change: { "text": { "bold": true } }.';
  const c = change as Record<string, unknown>;
  const given = Object.keys(c).filter((key) => c[key] !== undefined);
  const unknown = given.find((key) => !KEYS.includes(key));
  if (unknown) return `change has no ${quote(unknown)}: it takes ${KEYS.join(", ")}.`;
  if (!given.length) return "Nothing to change was given.";
  for (const key of ["create", "delete"])
    if (c[key] !== undefined && c[key] !== true) return `${key} is true, or left out.`;
  if (c.delete && given.length > 1) return "delete goes alone.";
  if (c.create && c.rename !== undefined) return "With create, name is the new style's name.";
  if (c.rename !== undefined && typeof c.rename !== "string")
    return "rename is the style's new name, a string.";
  if (c.type !== undefined && (!c.create || (c.type !== "paragraph" && c.type !== "character")))
    return "type is paragraph or character, with create: a style keeps its type.";
  if (c.gallery !== undefined && typeof c.gallery !== "boolean") return "gallery is true or false.";
  const has = (key: string, names: string[]) => {
    const value = c[key];
    return value && typeof value === "object" && names.find((name) => Object.hasOwn(value, name));
  };
  const text = has("text", ["case", "link", "style"]);
  if (text) return `A style's text has no ${text}.`;
  if (has("paragraph", ["list", "numbering"]))
    return "A style is numbered by a list's level: format_paragraph with list { levels, styles } on a paragraph of it.";
  return null;
}

/**
 * The formatting `change` gives a style on top of `from`'s, set on a draft by the code that
 * formats the document's own text; or why it cannot be.
 */
function lookOf(
  context: Context,
  type: StyleInfo["type"],
  from: Pick<StyleDefinition, "basedOn" | "paragraph" | "run">,
  change: StyleChange,
): Pick<StyleDefinition, "paragraph" | "run"> | Refusal {
  const editor = styleDraft(context.editor.state, type, from);
  const draft: Context = { editor, handles: new Handles(editor), author: context.author };
  // The draft's one paragraph is its first block.
  const handle = draft.handles.at(0, editor.state.doc.child(0));
  if (change.paragraph !== undefined) {
    if (type === "character")
      return refuse("invalid", "A character style has no paragraph formatting.");
    const done = formatParagraphs(draft, handle, change.paragraph);
    if (!done.ok) return done;
  }
  if (change.text !== undefined) {
    const done = formatText(draft, handle, change.text);
    if (!done.ok) return done;
  }
  editor.select(1, 2);
  return draftLook(editor);
}

/** @internal */
export function editStyle(context: Context, name: string, change: StyleChange): Result<Changed> {
  const { editor } = context;
  const why = wrong(change);
  if (why) return refuse("invalid", why);
  const found = change.create ? null : styleCalled(context, name);
  if (found && "ok" in found) return found;
  const type = found?.type ?? change.type ?? "paragraph";
  const said = `the style ${quote(found ? oneLine(found.name) : String(name))}`;
  if (!context.untracked)
    return untrackedRefusal([
      `${said} ${change.create ? "made" : change.delete ? "deleted" : "changed"}`,
    ]);
  const refused = (problem: StyleProblem | null) =>
    refuse(
      problem === "unknown" ? "unknown-style" : "refused",
      `${problem ? PROBLEMS[problem] : `${said} could not be changed.`} Nothing was changed.`,
    );
  const done = (what: string) => {
    const uses = found && usedStyles(editor.state).has(found.id);
    return withUntracked(
      {
        ok: true as const,
        blocks: [],
        text: `${what}${found && !change.delete && !uses ? " No text is in it." : ""}`,
      },
      [said],
    );
  };
  if (change.delete) {
    const style = found as StyleInfo;
    if (style.builtIn) return refused("built-in");
    if (!runUntracked(context, deleteStyle(style.id))) return refused(null);
    return done(`Deleted ${said}: its paragraphs show as the default style.`);
  }

  const definition: Partial<StyleDefinition> = {};
  for (const key of ["basedOn", "next"] as const) {
    const named = change[key];
    if (named === undefined) continue;
    const style = named === null ? null : styleCalled(context, named, type);
    if (style && "ok" in style) return style;
    definition[key] = style?.id ?? null;
  }
  if (change.gallery !== undefined) definition.quick = change.gallery;
  if (change.rename !== undefined) definition.name = change.rename;
  const from = found && styleDefinition(editor.state, found.id);
  if (change.text !== undefined || change.paragraph !== undefined) {
    const normal = documentStyles(editor.state).find((s) => s.isDefault)?.id ?? null;
    const was = from ?? { basedOn: type === "paragraph" ? normal : null, paragraph: {}, run: [] };
    const basedOn = definition.basedOn === undefined ? was.basedOn : definition.basedOn;
    const look = lookOf(context, type, { ...was, basedOn }, change);
    if ("ok" in look) return look;
    Object.assign(definition, type === "character" ? { run: look.run } : look);
  }
  if (!found) {
    // As Word's New Style makes one: a paragraph style that text alone can be put in too.
    const made: NewStyle = {
      ...definition,
      type: type === "paragraph" ? "linked" : type,
      name,
    };
    const problem =
      typeof name === "string" ? styleProblem(editor.state, null, made) : "name-missing";
    if (problem || !runUntracked(context, createStyle(made))) return refused(problem);
    return done(`Made ${said}. Put text in it with set_style or format_text's style.`);
  }
  const problem = styleProblem(editor.state, found.id, definition);
  if (problem) return refused(problem);
  if (!runUntracked(context, changeStyle(found.id, definition)))
    return { ok: true, blocks: [], text: `Nothing changed: ${said} already is so.` };
  return done(`Changed ${said}, and with it all the text that uses it.`);
}
