/**
 * The dialogs of Word's lists (Phase 51): Define New Bullet, Define New Number Format, Define New
 * Multilevel List, Adjust List Indents and Set Numbering Value. One rule for all five: a dialog
 * keeps the list it opened on, or that it opened on none (`useOpened`), and what it showed. OK
 * writes only what was changed here, so what someone else changed meanwhile stays; when another
 * list is there by then, or one where there was none, it says so and writes nothing. The toolbar
 * closes it when another editor (a header's) takes the place of the one it opened in.
 */
import {
  BULLET_LIBRARY,
  type Command,
  changeList,
  continueNumbering,
  documentStyles,
  type Editor,
  type ListAt,
  listAt,
  listValueAt,
  MULTILEVEL_LIBRARY,
  type NumberingLevelJSON,
  named,
  restartNumbering,
  setListLook,
  setMultilevelList,
} from "@folijs/core";
import {
  draftLook,
  formatNumber,
  sameLevels,
  styleDraft,
  UNWRITABLE,
  wordContext,
} from "@folijs/core/internal";
import { type FormEvent, type ReactNode, useEffect, useId, useRef, useState } from "react";
import { numberCss, numberText, symbolFont } from "./ListMenu.js";
import { type ToolbarMessage, useT } from "./messages.js";
import type { DialogColor } from "./palette.js";
import { styleName } from "./StyleGallery.js";
import { formatLength, type LengthUnit, parseLength } from "./units.js";
import { Field, FontDialog } from "./WordDialogs.js";

/** What a dialog offers the Font dialog: the toolbar's own lists. */
interface Lists {
  fonts: readonly string[];
  sizes: readonly number[];
  colors: readonly DialogColor[];
}
interface DialogProps {
  editor: Editor;
  onClose: (applied: boolean) => void;
}

type Problem = "gone" | "number" | "character" | "value" | "place";
/** What is wrong, in the reader's words. */
const PROBLEMS = new Map<Problem, ToolbarMessage>([
  ["gone", "The list has changed since. Close this and open it again."],
  ["number", "Keep the level in brackets, such as [1]: its number goes there."],
  ["character", "Enter one character for the bullet."],
  ["value", "Enter a whole number from 0 to 32767."],
  ["place", "Enter a valid measurement and starting number."],
]);

/** What no file can hold, which a paste may bring: left out of what is typed. */
const UNWRITABLE_ALL = new RegExp(UNWRITABLE, "g");
/** A level's text as the dialogs show it: `[1]` where the first level's number goes. */
const shownText = (text = "") => text.replace(/%([1-9])/g, "[$1]");
const writtenText = (text: string) =>
  text.replace(UNWRITABLE_ALL, "").replace(/\[([1-9])\]/g, "%$1");

const FORMATS = [
  "decimal",
  "upperRoman",
  "lowerRoman",
  "upperLetter",
  "lowerLetter",
  "ordinal",
  "decimalZero",
];

/** What a dialog sets of a level; undefined takes it out. */
type Change = { [K in keyof NumberingLevelJSON]?: NumberingLevelJSON[K] | undefined };
const withChange = (level: NumberingLevelJSON, to: Change) =>
  ({ ...level, ...to }) as NumberingLevelJSON;

const levelOf = (levels: readonly NumberingLevelJSON[], level: number) =>
  levels.find((l) => l.level === level);

/** What a dialog opened on, and whether that is no longer there. */
interface Opened {
  at: ListAt | null;
  /** `placed`: it is about the paragraph itself (put in a list, or its number), not a level. */
  gone: (placed: boolean) => boolean;
}
function useOpened(editor: Editor): Opened {
  const [at] = useState(() => listAt(editor.state));
  const kind = (list: ListAt | null) => list && levelOf(list.levels, list.level)?.format;
  return {
    at,
    gone: (placed) => {
      const now = listAt(editor.state);
      if (now?.id !== at?.id) return true;
      return placed && (now?.level !== at?.level || kind(now) !== kind(at));
    },
  };
}

/** The dialog's frame: its form, OK and Cancel, what is wrong; Escape cancels. */
function ListDialog({
  label,
  name,
  opened,
  placed = false,
  problem,
  onProblem,
  hidden,
  onSubmit,
  onClose,
  children,
}: {
  label: string;
  name: string;
  opened: Opened;
  placed?: boolean;
  problem: Problem | null;
  onProblem: (problem: Problem) => void;
  hidden?: boolean;
  /** OK, with what it opened on still there. */
  onSubmit: () => void;
  onClose: (applied: boolean) => void;
  children: ReactNode;
}) {
  const t = useT();
  const form = useRef<HTMLFormElement>(null);
  useEffect(() => {
    form.current?.querySelector<HTMLElement>("input:checked, input, select")?.focus();
  }, []);
  return (
    <div
      role="dialog"
      hidden={hidden}
      aria-label={label}
      className={`foli-link-dialog foli-word-dialog foli-style-dialog foli-${name}-dialog`}
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form
        ref={form}
        noValidate
        onSubmit={(event: FormEvent) => {
          event.preventDefault();
          if (opened.gone(placed)) onProblem("gone");
          else onSubmit();
        }}
      >
        {children}
        <div className="foli-dialog-buttons">
          <button type="submit">{t("OK")}</button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
        {problem && (
          <p className="foli-link-error" role="alert">
            {t(PROBLEMS.get(problem) as ToolbarMessage)}
          </p>
        )}
      </form>
    </div>
  );
}

/** Whether the Font dialog is open over this one; the focus goes back to its button after. */
function useFont() {
  const [open, setOpen] = useState(false);
  const button = useRef<HTMLButtonElement>(null);
  const close = () => {
    setOpen(false);
    requestAnimationFrame(() => button.current?.focus());
  };
  return { open, show: () => setOpen(true), button, close };
}

/** The Font dialog for a number's own formatting, on a small editor of its own. */
function NumberFont({
  editor,
  run,
  lists,
  onClose,
}: {
  editor: Editor;
  run: NumberingLevelJSON["run"];
  lists: Lists;
  onClose: (run: NumberingLevelJSON["run"]) => void;
}) {
  const [draft] = useState(() =>
    styleDraft(editor.state, "character", { basedOn: null, paragraph: {}, run: run ?? [] }),
  );
  return (
    <FontDialog
      editor={draft}
      fonts={lists.fonts}
      sizes={lists.sizes}
      colors={lists.colors}
      onClose={() => onClose(draftLook(draft).run)}
    />
  );
}

/** A number's place against its position. */
function AlignmentField({
  value,
  onChange,
}: {
  value: NumberingLevelJSON["justification"];
  onChange: (value: NonNullable<NumberingLevelJSON["justification"]>) => void;
}) {
  const t = useT();
  const id = useId();
  const shown = value === "start" ? "left" : value === "end" ? "right" : (value ?? "left");
  return (
    <Field id={id} label={t("Alignment")}>
      <select
        id={id}
        value={shown}
        onChange={(event) => onChange(event.target.value as "left" | "center" | "right")}
      >
        <option value="left">{t("Left")}</option>
        <option value="center">{t("Center")}</option>
        <option value="right">{t("Right")}</option>
      </select>
    </Field>
  );
}

/** The number styles, each by its first numbers. */
function FormatField({
  value,
  more,
  onChange,
}: {
  value: string;
  /** Bullets and no number at all, as levels of a multilevel list may have. */
  more?: boolean;
  onChange: (format: string) => void;
}) {
  const t = useT();
  const id = useId();
  const formats = [
    ...FORMATS,
    ...(FORMATS.includes(value) || value === "bullet" || value === "none" ? [] : [value]),
  ];
  return (
    <Field id={id} label={t("Number style")}>
      <select id={id} value={value} onChange={(event) => onChange(event.target.value)}>
        {formats.map((format) => (
          <option key={format} value={format}>
            {`${[1, 2, 3].map((n) => formatNumber(n, format)).join(", ")}, …`}
          </option>
        ))}
        {more && <option value="bullet">{t("Bullet")}</option>}
        {(more || value === "none") && <option value="none">{t("None")}</option>}
      </select>
    </Field>
  );
}

const without = (run: NumberingLevelJSON["run"], type: string) =>
  (run ?? []).filter((m) => m.type !== type);

/** `level` numbered as `format` says: from a bullet to a number, or back, its text goes too. */
function reformatted(level: NumberingLevelJSON, format: string): NumberingLevelJSON {
  const was = level.format ?? "decimal";
  if (format === "bullet") {
    const [first] = BULLET_LIBRARY;
    return withChange(level, {
      format,
      text: first?.text,
      run: [...without(level.run, "font"), ...(first?.run ?? [])],
    });
  }
  if (was !== "bullet" && (was !== "none" || level.text)) return { ...level, format };
  return withChange(level, {
    format,
    text: format === "none" ? "" : `%${level.level + 1}.`,
    run: symbolFont(level.run) ? without(level.run, "font") : level.run,
  });
}

/**
 * Whether the number of `level` is in its own text (a bullet and none have none), or was not in
 * `was`'s either: a file's level is not wrong for what nobody changed here.
 */
const saysNumber = ({ level, format, text }: NumberingLevelJSON, was: NumberingLevelJSON) =>
  format === "bullet" ||
  format === "none" ||
  text?.includes(`%${level + 1}`) === true ||
  (format === was.format && text === was.text);

/** The level a bullet's or number's dialog opens on: the selection's, else a new list's first. */
function useLevel(editor: Editor, bullet: boolean) {
  const opened = useOpened(editor);
  const { at } = opened;
  const [level] = useState((): { own: boolean; was: NumberingLevelJSON } => {
    const now = at && levelOf(at.levels, at.level);
    if (now && (now.format === "bullet") === bullet) return { own: true, was: now };
    const was: NumberingLevelJSON = bullet
      ? { level: 0, ...(BULLET_LIBRARY[0] as { format: string; text: string }) }
      : { level: 0, start: 1, format: "decimal", text: "%1." };
    return { own: false, was };
  });
  return { opened, ...level };
}

/** Gives the list (or, out of one of its kind, the selection) the level. Whether it applied. */
function applyLevel(
  editor: Editor,
  { opened: { at }, own, was }: ReturnType<typeof useLevel>,
  level: NumberingLevelJSON,
): boolean {
  if (at && own)
    return (
      !sameLevels([level], [was]) &&
      editor.run(
        named("Lists", changeList([level], { list: at.id, from: at.levels }), { repeat: false }),
      )
    );
  const { format = "decimal", text = "", run, justification } = level;
  return editor.run(
    named(
      "Lists",
      setListLook({
        format,
        text,
        ...(run?.length ? { run } : {}),
        ...(justification ? { justification } : {}),
      }),
    ),
  );
}

/** More characters for a bullet than the library's. */
const BULLETS = ["◦", "‣", "–", "—", "■", "□", "●", "○", "◇", "►", "▷", "★", "☐", "☑", "→", "✗"];

/** Word's Define New Bullet: its character, font and color, alignment. @internal */
export function BulletDialog({ editor, lists, onClose }: DialogProps & { lists: Lists }) {
  const t = useT();
  const id = useId();
  const on = useLevel(editor, true);
  const [level, setLevel] = useState(on.was);
  const font = useFont();
  const [problem, setProblem] = useState<Problem | null>(null);
  const change = (to: Change) => {
    setLevel(withChange(level, to));
    setProblem(null);
  };
  const plain = () => (symbolFont(level.run) ? without(level.run, "font") : level.run);
  const shown = numberText([level], level.level);
  const choices = [
    ...BULLET_LIBRARY.map((look) => ({
      text: look.text,
      run: () => [...without(level.run, "font"), ...(look.run ?? [])],
      shown: numberText([{ level: 0, ...look } as NumberingLevelJSON], 0),
    })),
    ...BULLETS.map((text) => ({ text, run: plain, shown: text })),
  ];
  const apply = () => {
    // One as a reader counts: a variation selector is part of the character before it.
    const typed = shown.trim().replace(/[\ufe00-\ufe0f]/g, "");
    if (level.text !== on.was.text && [...typed].length !== 1) return setProblem("character");
    onClose(applyLevel(editor, on, level));
  };
  return (
    <>
      <ListDialog
        name="bullet"
        label={t("Define New Bullet")}
        opened={on.opened}
        placed={!on.own}
        onProblem={setProblem}
        problem={problem}
        hidden={font.open}
        onSubmit={apply}
        onClose={onClose}
      >
        <fieldset className="foli-dialog-section foli-bullet-choices">
          <legend>{t("Bullet character")}</legend>
          {choices.map((choice) => (
            <label key={choice.text} className="foli-bullet-choice">
              <input
                type="radio"
                name={`${id}-bullet`}
                checked={choice.text === level.text && choice.shown === shown}
                onChange={() => change({ text: choice.text, run: choice.run() })}
              />
              <span>{choice.shown}</span>
            </label>
          ))}
        </fieldset>
        <div className="foli-dialog-panel">
          <Field id={`${id}-char`} label={t("Other character")}>
            <input
              id={`${id}-char`}
              type="text"
              size={3}
              value={shown}
              aria-invalid={problem !== null || undefined}
              onChange={(event) =>
                change({ text: event.target.value.replace(UNWRITABLE_ALL, ""), run: plain() })
              }
            />
          </Field>
          <AlignmentField
            value={level.justification}
            onChange={(justification) => change({ justification })}
          />
          <button type="button" ref={font.button} onClick={font.show}>
            {t("Font…")}
          </button>
        </div>
        <Preview editor={editor} levels={[level]} level={level.level} />
      </ListDialog>
      {font.open && (
        <NumberFont
          editor={editor}
          run={level.run}
          lists={lists}
          onClose={(run) => {
            font.close();
            change({ run });
          }}
        />
      )}
    </>
  );
}

const themeOf = (editor: Editor) => wordContext(editor.state)?.envelope.theme;

/** Three items as level `level` numbers them. */
function Preview({
  editor,
  levels,
  level,
}: {
  editor: Editor;
  levels: readonly NumberingLevelJSON[];
  level: number;
}) {
  const t = useT();
  const own = levelOf(levels, level);
  const from = own?.start ?? 0;
  return (
    <div role="img" aria-label={t("Preview")} className="foli-style-preview foli-list-preview">
      {[from, from + 1, from + 2].map((n) => (
        <span key={n} className="foli-list-line">
          <span style={numberCss(own?.run, themeOf(editor))}>{numberText(levels, level, n)}</span>
          <span className="foli-list-rule" />
        </span>
      ))}
    </div>
  );
}

/** Word's Define New Number Format: style, format with its text, font, alignment. @internal */
export function NumberFormatDialog({ editor, lists, onClose }: DialogProps & { lists: Lists }) {
  const t = useT();
  const id = useId();
  const on = useLevel(editor, false);
  const [level, setLevel] = useState(on.was);
  const [text, setText] = useState(() => shownText(on.was.text));
  const font = useFont();
  const [problem, setProblem] = useState<Problem | null>(null);
  // As it was, unless typed over: a file's text may have brackets of its own.
  const next = text === shownText(level.text) ? level : { ...level, text: writtenText(text) };
  const change = (to: Change) => {
    setLevel(withChange(level, to));
    setProblem(null);
  };
  const apply = () => {
    if (!saysNumber(next, on.was)) return setProblem("number");
    onClose(applyLevel(editor, on, next));
  };
  const others = (on.opened.at?.levels ?? []).filter((l) => l.level !== level.level);
  return (
    <>
      <ListDialog
        name="number-format"
        label={t("Define New Number Format")}
        opened={on.opened}
        placed={!on.own}
        onProblem={setProblem}
        problem={problem}
        hidden={font.open}
        onSubmit={apply}
        onClose={onClose}
      >
        <div className="foli-dialog-panel">
          <FormatField
            value={level.format ?? "decimal"}
            onChange={(format) => {
              const to = reformatted(next, format);
              setLevel(to);
              setText(shownText(to.text));
              setProblem(null);
            }}
          />
          <Field id={`${id}-text`} label={t("Number format")}>
            <input
              id={`${id}-text`}
              type="text"
              value={text}
              disabled={level.format === "none"}
              aria-invalid={problem === "number" || undefined}
              aria-describedby={`${id}-hint`}
              onChange={(event) => {
                setText(event.target.value);
                setProblem(null);
              }}
            />
          </Field>
          <AlignmentField
            value={level.justification}
            onChange={(justification) => change({ justification })}
          />
          <button type="button" ref={font.button} onClick={font.show}>
            {t("Font…")}
          </button>
        </div>
        <p id={`${id}-hint`} className="foli-dialog-note">
          {t("The number goes where [{level}] stands.", { level: level.level + 1 })}
        </p>
        <Preview editor={editor} levels={[...others, next]} level={level.level} />
      </ListDialog>
      {font.open && (
        <NumberFont
          editor={editor}
          run={level.run}
          lists={lists}
          onClose={(run) => {
            font.close();
            change({ run });
          }}
        />
      )}
    </>
  );
}

/** Word's Set Numbering Value: a new list, or on from the one before, and the number. @internal */
export function NumberingValueDialog({ editor, onClose }: DialogProps) {
  const t = useT();
  const id = useId();
  const opened = useOpened(editor);
  const [was] = useState(() => listValueAt(editor.state));
  const [goesOn] = useState(() => continueNumbering(editor.state));
  const [how, setHow] = useState<"new" | "continue">("new");
  const [value, setValue] = useState(String(was?.value ?? 1));
  const [problem, setProblem] = useState<Problem | null>(null);
  const number = /^\d+$/.test(value.trim()) ? Number(value) : null;
  const apply = () => {
    if (how === "continue") {
      // Someone may have joined them already: then nothing is left to do.
      return onClose(editor.run(named("Continue numbering", continueNumbering)));
    }
    if (number === null || number > 32767) return setProblem("value");
    // The number it showed is no restart: others may have added items before it since.
    onClose(
      number !== was?.value && editor.run(named("Numbering value", restartNumbering(number))),
    );
  };
  return (
    <ListDialog
      name="numbering-value"
      label={t("Set Numbering Value")}
      opened={opened}
      placed
      onProblem={setProblem}
      problem={problem}
      onSubmit={apply}
      onClose={onClose}
    >
      <fieldset className="foli-dialog-section">
        <legend>{t("Numbering")}</legend>
        {(
          [
            ["new", "Start a new list"],
            ["continue", "Continue from the previous list"],
          ] as const
        ).map(([key, label]) => (
          <div key={key} className="foli-setup-field foli-setup-check">
            <input
              id={`${id}-${key}`}
              type="radio"
              name={`${id}-how`}
              checked={how === key}
              disabled={key === "continue" && !goesOn}
              onChange={() => {
                setHow(key);
                setProblem(null);
              }}
            />
            <label htmlFor={`${id}-${key}`}>{t(label)}</label>
          </div>
        ))}
        <Field id={`${id}-value`} label={t("Set value to")}>
          <input
            id={`${id}-value`}
            type="number"
            min={0}
            max={32767}
            value={value}
            disabled={how === "continue"}
            aria-invalid={problem !== null || undefined}
            onChange={(event) => {
              setValue(event.target.value);
              setProblem(null);
            }}
          />
        </Field>
        {how === "new" && number !== null && <output>{formatNumber(number, was?.format)}</output>}
      </fieldset>
    </ListDialog>
  );
}

/** A level's places in twips: its number's, and its text's. */
const placesOf = ({ paragraph }: NumberingLevelJSON) => {
  const { left = 0, hanging = 0, firstLine = 0 } = paragraph?.indent ?? {};
  return { number: left - hanging + firstLine, text: left };
};
/** `level` with those places; Word's own way: the number hangs before the text, or is indented. */
function placed(
  level: NumberingLevelJSON,
  { number, text }: { number: number; text: number },
): NumberingLevelJSON {
  const { hanging: _h, firstLine: _f, ...rest } = level.paragraph?.indent ?? {};
  const indent = {
    ...rest,
    left: text,
    ...(number <= text ? { hanging: text - number } : { firstLine: number - text }),
  };
  return { ...level, paragraph: { ...level.paragraph, indent } };
}

/** What of a level is typed: it is read on OK. */
interface Typed {
  number: string;
  text: string;
  start: string;
}
const typedOf = (level: NumberingLevelJSON, unit: LengthUnit): Typed => ({
  number: formatLength(placesOf(level).number, unit),
  text: formatLength(placesOf(level).text, unit),
  start: String(level.start ?? 0),
});
const sameTyped = (a: Typed, b: Typed) =>
  a.number === b.number && a.text === b.text && a.start === b.start;
/** `level` with what was typed; a box as it was keeps its exact value. Null: one is no number. */
function read(level: NumberingLevelJSON, typed: Typed, unit: LengthUnit) {
  const was = typedOf(level, unit);
  const now = placesOf(level);
  const number = typed.number === was.number ? now.number : parseLength(typed.number, unit);
  const text = typed.text === was.text ? now.text : parseLength(typed.text, unit);
  const start = /^\d+$/.test(typed.start.trim()) ? Number(typed.start) : null;
  if (number === null || text === null || start === null || start > 32767) return null;
  if (Math.abs(number) > 31_680 || Math.abs(text) > 31_680) return null;
  const moved = number !== now.number || text !== now.text;
  return {
    ...(moved ? placed(level, { number, text }) : level),
    ...(start === (level.start ?? 0) ? {} : { start }),
  };
}

/** Where a level's number and text stand, and what is between them. */
function PlaceFields({
  level,
  typed,
  onType,
  onSuffix,
}: {
  level: NumberingLevelJSON;
  typed: Typed;
  onType: (to: Partial<Typed>) => void;
  onSuffix: (suffix: "tab" | "space" | "nothing") => void;
}) {
  const t = useT();
  const id = useId();
  return (
    <>
      <Field id={`${id}-number`} label={t("Number position")}>
        <input
          id={`${id}-number`}
          type="text"
          value={typed.number}
          onChange={(event) => onType({ number: event.target.value })}
        />
      </Field>
      <Field id={`${id}-text`} label={t("Text indent")}>
        <input
          id={`${id}-text`}
          type="text"
          value={typed.text}
          onChange={(event) => onType({ text: event.target.value })}
        />
      </Field>
      <Field id={`${id}-suffix`} label={t("Follow number with")}>
        <select
          id={`${id}-suffix`}
          value={level.suffix ?? "tab"}
          onChange={(event) => onSuffix(event.target.value as "tab" | "space" | "nothing")}
        >
          <option value="tab">{t("Tab character")}</option>
          <option value="space">{t("Space character")}</option>
          <option value="nothing">{t("Nothing")}</option>
        </select>
      </Field>
    </>
  );
}

/** Word's Adjust List Indents, for the selection's level. @internal */
export function ListIndentsDialog({ editor, unit, onClose }: DialogProps & { unit: LengthUnit }) {
  const t = useT();
  const opened = useOpened(editor);
  const { at } = opened;
  const was = at && levelOf(at.levels, at.level);
  const [suffix, setSuffix] = useState(was?.suffix);
  const [typed, setTyped] = useState(() => was && typedOf(was, unit));
  const [problem, setProblem] = useState<Problem | null>(null);
  if (!at || !was || !typed) return null;
  const level = suffix === undefined ? was : { ...was, suffix };
  const apply = () => {
    const next = read(level, typed, unit);
    if (!next) return setProblem("place");
    onClose(
      editor.run(
        named("Lists", changeList([next], { list: at.id, from: at.levels }), { repeat: false }),
      ),
    );
  };
  return (
    <ListDialog
      name="list-indents"
      label={t("Adjust List Indents")}
      opened={opened}
      onProblem={setProblem}
      problem={problem}
      onSubmit={apply}
      onClose={onClose}
    >
      <div className="foli-dialog-panel">
        <PlaceFields
          level={level}
          typed={typed}
          onType={(to) => {
            setTyped({ ...typed, ...to });
            setProblem(null);
          }}
          onSuffix={setSuffix}
        />
      </div>
    </ListDialog>
  );
}

/**
 * Word's Define New Multilevel List: for each of the nine levels the number and the levels before
 * it, its style, start, what restarts it, its place, and the paragraph style it numbers.
 * @internal
 */
export function MultilevelListDialog({
  editor,
  unit,
  lists,
  onClose,
}: DialogProps & { unit: LengthUnit; lists: Lists }) {
  const t = useT();
  const id = useId();
  const opened = useOpened(editor);
  const { at } = opened;
  const [shown] = useState(() =>
    Array.from(
      { length: 9 },
      (_, i) =>
        (levelOf(at?.levels ?? [], i) ??
          levelOf(MULTILEVEL_LIBRARY[0] ?? [], i)) as NumberingLevelJSON,
    ),
  );
  const [levels, setLevels] = useState(shown);
  const [typed, setTyped] = useState(() => shown.map((l) => typedOf(l, unit)));
  const [index, setIndex] = useState(at?.level ?? 0);
  const font = useFont();
  const [problem, setProblem] = useState<Problem | null>(null);
  const [styles] = useState(() =>
    documentStyles(editor.state).filter(
      (s) =>
        !s.isDefault &&
        s.type === "paragraph" &&
        // The document's, and the headings it can have.
        (s.inDocument || /^heading [1-9]$/i.test(s.name)),
    ),
  );
  const textBox = useRef<HTMLInputElement>(null);
  const level = levels[index] as NumberingLevelJSON;
  const change = (to: Change) => {
    setLevels(levels.map((l) => (l.level === index ? withChange(l, to) : l)));
    setProblem(null);
  };
  const type = (to: Partial<Typed>) => {
    setTyped(typed.map((v, i) => (i === index ? { ...v, ...to } : v)));
    setProblem(null);
  };
  /** The number of level `i`, put where the caret is in the format. */
  const include = (i: number) => {
    const box = textBox.current;
    const text = shownText(level.text);
    const from = box?.selectionStart ?? text.length;
    const to = box?.selectionEnd ?? from;
    change({ text: writtenText(`${text.slice(0, from)}[${i + 1}]${text.slice(to)}`) });
    requestAnimationFrame(() => {
      box?.focus();
      box?.setSelectionRange(from + 3, from + 3);
    });
  };
  const link = (style: string) => {
    setLevels(
      levels.map((l) => {
        if (l.level === index && style) return { ...l, style };
        // A style is one level's.
        if (l.level !== index && l.style !== style) return l;
        const { style: _gone, ...rest } = l;
        return rest;
      }),
    );
  };
  const apply = () => {
    const next: NumberingLevelJSON[] = [];
    const changed: NumberingLevelJSON[] = [];
    for (const l of levels) {
      const was = shown[l.level] as NumberingLevelJSON;
      const to = typed[l.level] as Typed;
      const same = l === was && sameTyped(to, typedOf(was, unit));
      const done = same ? l : read(l, to, unit);
      if (!done || !saysNumber(l, was)) {
        setIndex(l.level);
        return setProblem(done ? "number" : "place");
      }
      next.push(done);
      if (!sameLevels([done], [was])) changed.push(done);
    }
    let command: Command = setMultilevelList(next);
    if (at) {
      // A level the list lacks is written only when set here.
      if (!changed.length) return onClose(false);
      command = changeList(changed, { list: at.id, from: at.levels });
    }
    onClose(editor.run(named("Multilevel list", command, { repeat: false })));
  };
  const numbered = level.format !== "bullet" && level.format !== "none";
  // Styles that numbered their text here and no level names any more.
  const lost = shown.flatMap(({ style }) =>
    at && style && !levels.some((l) => l.style === style) ? [style] : [],
  );
  return (
    <>
      <ListDialog
        name="multilevel-list"
        label={t("Define New Multilevel List")}
        opened={opened}
        onProblem={setProblem}
        problem={problem}
        hidden={font.open}
        onSubmit={apply}
        onClose={onClose}
      >
        <fieldset className="foli-dialog-section foli-list-levels">
          <legend>{t("Level to change")}</legend>
          {levels.map((l) => {
            const style = styles.find((s) => s.id === l.style);
            return (
              <label
                key={l.level}
                className="foli-list-line"
                style={{ paddingInlineStart: `${l.level * 0.8}em` }}
              >
                <input
                  type="radio"
                  name={`${id}-level`}
                  aria-label={t("Level {level}", { level: l.level + 1 })}
                  checked={l.level === index}
                  onChange={() => setIndex(l.level)}
                />
                <span style={numberCss(l.run, themeOf(editor))}>{numberText(levels, l.level)}</span>
                {style ? (
                  <span className="foli-list-style">{styleName(t, style.name)}</span>
                ) : (
                  <span className="foli-list-rule" />
                )}
              </label>
            );
          })}
        </fieldset>
        <fieldset className="foli-dialog-section">
          <legend>{t("Number format")}</legend>
          <FormatField
            value={level.format ?? "decimal"}
            more
            onChange={(format) => {
              setLevels(levels.map((l) => (l.level === index ? reformatted(l, format) : l)));
              setProblem(null);
            }}
          />
          <Field id={`${id}-text`} label={t("Format of the number")}>
            <input
              ref={textBox}
              id={`${id}-text`}
              type="text"
              value={level.format === "bullet" ? numberText(levels, index) : shownText(level.text)}
              aria-invalid={problem === "number" || undefined}
              aria-describedby={`${id}-hint`}
              disabled={level.format === "none"}
              onChange={(event) =>
                change({
                  text: writtenText(event.target.value),
                  run: symbolFont(level.run) ? without(level.run, "font") : level.run,
                })
              }
            />
          </Field>
          <button type="button" ref={font.button} onClick={font.show}>
            {t("Font…")}
          </button>
          <p id={`${id}-hint`} className="foli-dialog-note">
            {t("The number goes where [{level}] stands.", { level: index + 1 })}
          </p>
          {numbered && (
            // biome-ignore lint/a11y/useSemanticElements: buttons beside the box they write in.
            <div role="group" aria-label={t("Include level number")} className="foli-list-include">
              <span aria-hidden="true">{t("Include level number")}</span>
              {levels.slice(0, index + 1).map((l) => (
                <button
                  key={l.level}
                  type="button"
                  aria-label={`${t("Include level number")}: ${l.level + 1}`}
                  onClick={() => include(l.level)}
                >
                  {l.level + 1}
                </button>
              ))}
            </div>
          )}
        </fieldset>
        <fieldset className="foli-dialog-section">
          <legend>{t("Position")}</legend>
          <AlignmentField
            value={level.justification}
            onChange={(justification) => change({ justification })}
          />
          <PlaceFields
            level={level}
            typed={typed[index] as Typed}
            onType={type}
            onSuffix={(suffix) => change({ suffix })}
          />
        </fieldset>
        <div className="foli-dialog-panel">
          <Field id={`${id}-style`} label={t("Link level to style")}>
            <select
              id={`${id}-style`}
              value={level.style ?? ""}
              onChange={(event) => link(event.target.value)}
            >
              <option value="">{t("(no style)")}</option>
              {styles.map((s) => (
                <option key={s.id} value={s.id}>
                  {styleName(t, s.name)}
                </option>
              ))}
            </select>
          </Field>
          <Field id={`${id}-start`} label={t("Start at")}>
            <input
              id={`${id}-start`}
              type="number"
              min={0}
              max={32767}
              value={(typed[index] as Typed).start}
              disabled={!numbered}
              onChange={(event) => type({ start: event.target.value })}
            />
          </Field>
          <Field id={`${id}-restart`} label={t("Restart list after")}>
            <select
              id={`${id}-restart`}
              value={index === 0 ? 0 : (level.restart ?? index)}
              disabled={index === 0 || !numbered}
              onChange={(event) => {
                const after = Number(event.target.value);
                // The level above is Word's default: said, it shows no number there.
                change({ restart: after === index ? undefined : after });
              }}
            >
              <option value={0}>{t("Never")}</option>
              {levels.slice(0, index).map((l) => (
                <option key={l.level} value={l.level + 1}>
                  {t("Level {level}", { level: l.level + 1 })}
                </option>
              ))}
            </select>
          </Field>
        </div>
        <div className="foli-setup-field foli-setup-check">
          <input
            id={`${id}-legal`}
            type="checkbox"
            checked={level.legal ?? false}
            disabled={!numbered}
            onChange={(event) => change({ legal: event.target.checked || undefined })}
          />
          <label htmlFor={`${id}-legal`}>{t("Legal style numbering (1.1 for I.1)")}</label>
        </div>
        <p role="status" className="foli-dialog-note">
          {lost.length > 0 &&
            t("Text in {style} is no longer numbered, in headers and footers too.", {
              style: lost
                .map((s) => styleName(t, styles.find((known) => known.id === s)?.name ?? s))
                .join(", "),
            })}
        </p>
      </ListDialog>
      {font.open && (
        <NumberFont
          editor={editor}
          run={level.run}
          lists={lists}
          onClose={(run) => {
            font.close();
            change({ run });
          }}
        />
      )}
    </>
  );
}
