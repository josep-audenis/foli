/**
 * The lists of format_paragraph (51.6): a list's own numbers or bullet, a multilevel list, its
 * levels on styles, and where it starts, through core's commands. A number is given as it looks
 * at one ("(a)", "1.1"). Paragraphs put in a list are a tracked change; a list that is there
 * changed is not, in Word either, and needs a session that makes untracked edits (ADR-0027).
 */
import {
  type Command,
  continueNumbering,
  listAt,
  MULTILEVEL_LIBRARY,
  type NumberingLevelJSON,
  restartNumbering,
  setListLook,
  setMultilevelList,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { type Context, styleCalled } from "./operations.js";
import { type Refusal, refuse } from "./result.js";
import { runUntracked, untrackedRefusal } from "./untracked.js";

/** A list's own look: one of `bullet`, `number` or `levels`. */
export interface ListFormat {
  /** The bullet, one character: "–". */
  bullet?: string;
  /** The number as the first one looks: "(a)", "1.", "I)", "Article 1". */
  number?: string;
  /** A multilevel list, each level as its first number looks: ["1.", "1.1", "(a)", "(i)"]. */
  levels?: string[];
  /** With `levels`: the paragraph style each level numbers, by name; null: none. */
  styles?: (string | null)[];
}

const LIST =
  'list is "bullet", "numbered", null to take the numbering off, or one of { "bullet": "–" }, { "number": "(a)" }, { "levels": ["1.", "1.1", "(a)"], "styles": ["Heading 1", "Heading 2", null] }.';

const FORMATS: Record<string, string> = {
  "1": "decimal",
  "01": "decimalZero",
  a: "lowerLetter",
  A: "upperLetter",
  i: "lowerRoman",
  I: "upperRoman",
};
/** The first number, on its own or after those above it ("1.1", "Article I."). */
const SAMPLE =
  /^(.*?)(?<![\p{L}\p{N}])((?:(?:01|[1aAiI])[^\p{L}\p{N}]+)*)(01|[1aAiI])([^\p{L}\p{N}]*)$/u;

/** The numbers `sample` shows, those of the levels above first. */
const numbersIn = (sample: string): string[] => {
  const [, , above = "", own = ""] = SAMPLE.exec(sample) ?? [];
  return own ? [...(above.match(/[\p{L}\p{N}]+/gu) ?? []), own] : [];
};

/** @internal What level `level` of a list is when its first number looks like `sample`, or null. */
export function numberOf(
  sample: string,
  level = 0,
): Pick<NumberingLevelJSON, "format" | "text"> | null {
  const [, before = "", above = "", own = "", after = ""] = SAMPLE.exec(sample) ?? [];
  const upper = numbersIn(sample).length - 1;
  // A number is written %1 in the format: a percent sign cannot be told from one.
  if (!own || upper > level || sample.includes("%") || sample.length > 60) return null;
  let at = level - upper;
  const parts = above.replace(/[\p{L}\p{N}]+/gu, () => `%${++at}`);
  return { format: FORMATS[own] as string, text: `${before}${parts}%${level + 1}${after}` };
}

const isText = (v: unknown): v is string => typeof v === "string";

/** @internal Why `list` and `numbering` cannot be applied as given, or null. */
export function wrongList({ list, numbering }: Record<string, unknown>): string | null {
  if (numbering !== undefined) {
    const start = Number.isInteger(numbering) && (numbering as number) >= 0;
    if (
      !(start && (numbering as number) <= 32_767) &&
      numbering !== "restart" &&
      numbering !== "continue"
    )
      return 'numbering is "restart" (at 1), a number to start at (0 to 32767), or "continue".';
  }
  if (list === undefined || list === null || list === "bullet" || list === "numbered") return null;
  if (typeof list !== "object" || Array.isArray(list)) return LIST;
  const { bullet, number, levels, styles, ...rest } = list as Record<string, unknown>;
  const given = [bullet, number, levels].filter((v) => v !== undefined);
  if (given.length !== 1 || Object.keys(rest).length) return LIST;
  if (bullet !== undefined && !(isText(bullet) && [...bullet].length === 1 && bullet.trim()))
    return "bullet is one character.";
  const samples = number === undefined ? levels : [number];
  if (samples !== undefined) {
    if (!Array.isArray(samples) || !samples.length || samples.length > 9)
      return "levels are 1 to 9, each as its first number looks.";
    const wrong = samples.findIndex((s, i) => !isText(s) || !numberOf(s, i));
    if (wrong >= 0)
      return `${JSON.stringify(samples[wrong])} is not a first number: write it with 1, 01, a, A, i or I ("(a)", "1.", "Article I"), after those of the levels above it when it shows them ("1.1").`;
  }
  if (styles !== undefined) {
    if (!levels) return "styles go with levels.";
    if (
      !Array.isArray(styles) ||
      styles.length > (levels as unknown[]).length ||
      styles.some((s) => s !== null && !isText(s))
    )
      return "styles are paragraph styles' names, one for each level, null for none.";
    const named = styles.filter((s) => s !== null).map((s) => (s as string).trim().toLowerCase());
    if (new Set(named).size < named.length) return "A style is numbered by one level only.";
  }
  return null;
}

/** The nine levels `list` says: those it leaves out as the selection's list has them, or plain. */
function levelsOf(
  context: Context,
  { levels = [], styles = [] }: ListFormat,
): NumberingLevelJSON[] | Refusal {
  const now = listAt(context.editor.state);
  const out: NumberingLevelJSON[] = [];
  for (let level = 0; level < 9; level++) {
    const sample = levels[level];
    const was = now?.levels.find((l) => l.level === level);
    const plain = MULTILEVEL_LIBRARY[0]?.[level] as NumberingLevelJSON;
    const number = sample === undefined ? null : numberOf(sample, level);
    if (!number) {
      out.push(was ?? plain);
      continue;
    }
    // A number of many parts takes more room, as in the library's.
    const hanging = 432 + 144 * (numbersIn(sample as string).length - 1);
    const paragraph = { indent: { left: 360 * level + hanging, hanging } };
    const named = styles[level];
    const style = named == null ? null : styleCalled(context, named, "paragraph");
    if (style && "ok" in style) return style;
    const upper = numbersIn(sample as string).slice(0, -1);
    const shown = (text: string, i: number) =>
      FORMATS[text] === out[level - upper.length + i]?.format;
    // "1.1" under "I." is Word's legal style numbering.
    const legal = !upper.every(shown) && upper.every((text) => text === "1");
    if (!legal && !upper.every(shown))
      return refuse(
        "invalid",
        `Level ${level + 1}, ${JSON.stringify(sample)}, does not show the levels above it as they are: "1.", "1.1" or "I.", "I.a".`,
      );
    const kept = was?.format === "bullet" ? {} : was;
    const { style: _style, legal: _legal, ...rest } = { ...kept } as Partial<NumberingLevelJSON>;
    const id = styles.length ? style?.id : was?.style;
    out.push({
      ...plain,
      paragraph,
      ...rest,
      ...number,
      ...(legal ? { legal } : {}),
      ...(id ? { style: id } : {}),
    });
  }
  return out;
}

/**
 * @internal Runs what `format` says of the selection's list. Gives the refusal, or what it changed that
 * Word does not track (nothing: "").
 */
export function listCommand(
  context: Context,
  {
    list,
    numbering,
  }: { list?: ListFormat; numbering?: "restart" | "continue" | number | undefined },
): Refusal | string {
  const { editor } = context;
  let command: Command;
  let what = "the look of a list that is there";
  if (list?.levels) {
    const levels = levelsOf(context, list);
    if ("ok" in levels) return levels;
    command = setMultilevelList(levels);
    if (list.styles?.length) what = "the numbering of styles";
  } else if (list) {
    const number = list.number === undefined ? null : numberOf(list.number);
    command = setListLook(
      number
        ? { format: number.format as string, text: number.text as string }
        : { format: "bullet", text: list.bullet as string },
    );
  } else {
    if (numbering === undefined) return "";
    what = "where a list that is there starts";
    command =
      numbering === "continue"
        ? continueNumbering
        : restartNumbering(numbering === "restart" ? 1 : numbering);
  }
  if (!changesDefinitions(context, command)) {
    editor.run(command);
    return "";
  }
  if (!context.untracked) return untrackedRefusal([what]);
  runUntracked(context, command);
  return what;
}

/** Whether `command` changes a list or a style the document has: more than its own paragraphs. */
function changesDefinitions({ editor }: Context, command: Command): boolean {
  const before = wordContext(editor.state)?.envelope;
  let after = before;
  command(editor.state, (tr) => {
    after = wordContext(editor.state.apply(tr))?.envelope;
  });
  if (!before || !after || before === after) return false;
  const kept = (was: readonly object[], now: readonly object[]) => {
    const all = new Set(now);
    return was.every((entry) => all.has(entry));
  };
  return !(
    kept(before.styles, after.styles) &&
    kept(before.numbering.abstracts, after.numbering.abstracts) &&
    kept(before.numbering.instances, after.numbering.instances)
  );
}
