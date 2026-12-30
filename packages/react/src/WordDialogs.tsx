/**
 * Word's formatting dialogs (Phase 30), opened by the toolbar as its other built-in dialogs: what
 * the selection shows fills them, a value the selection differs in is blank (a checkbox mixed),
 * and OK applies only what was changed, in one transaction (one undo step). Font and Paragraph
 * apply each change as it is made (`useLiveApply`): all of them one undo step, Revert undoes it.
 */

import {
  type Alignment,
  type Command,
  chainCommands,
  closeHistory,
  defaultTabStop,
  type Editor,
  fontFamilyAt,
  fontSizeAt,
  joinHistory,
  type LineRule,
  languageAt,
  named,
  noProofAt,
  type ObjectAxis,
  type ObjectFloat,
  type ObjectWrap,
  type ParagraphFlags,
  paragraphFormatAt,
  type RunEffects,
  runFormatAt,
  selectedObject,
  setAlign,
  setCharacterSpacing,
  setDefaultTabStop,
  setFontFamily,
  setFontSize,
  setIndent,
  setLanguage,
  setLineSpacing,
  setNoProof,
  setObjectFloat,
  setObjectSize,
  setOutlineLevel,
  setParagraphFlags,
  setParagraphSpacing,
  setRunEffects,
  setRunPosition,
  setTabStops,
  setTextColor,
  setUnderline,
  setVerticalAlign,
  type TabStop,
  undo,
} from "@folijs/core";
import {
  type CSSProperties,
  createContext,
  type FormEvent,
  type KeyboardEvent,
  type ReactNode,
  useContext,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import { useEditorState } from "./editor.js";
import type { ToolbarCustomProps } from "./FoliToolbar.js";
import { LANGUAGES, languageName, shownLanguage } from "./languages.js";
import { type ToolbarMessage, useLang, useT } from "./messages.js";
import { type DialogColor, linkOf } from "./palette.js";
import { formatLength, type LengthUnit, parseLength } from "./units.js";

/** The meta on a live dialog's transactions: the toolbar keeps the dialog open over them. @internal */
export const LIVE_DIALOG = "foliLiveDialog";

/**
 * A dialog that applies its changes as they are made: `schedule` (from an effect on the dialog's
 * values) applies them a moment after the last one, `run` at once. Every run joins the first's
 * undo step, called `name`; `revert` undoes it.
 */
function useLiveApply(editor: Editor, name: string) {
  const ran = useRef(false);
  const [applied, setApplied] = useState(false);
  const mounted = useRef(false);
  const run = (commands: readonly Command[]) => {
    if (!commands.length) return false;
    const join = ran.current;
    const chained = chainCommands(commands);
    const done = editor.run(
      named(name, (state, dispatch) =>
        chained(
          state,
          dispatch &&
            ((tr) =>
              dispatch(
                tr.setMeta(LIVE_DIALOG, true).setMeta(join ? joinHistory : closeHistory, true),
              )),
        ),
      ),
    );
    if (done && !join) {
      ran.current = true;
      setApplied(true);
    }
    return done;
  };
  /** From an effect on the values: its first run (the values as opened) applies nothing. */
  const schedule = (apply: () => void) => {
    if (!mounted.current) {
      mounted.current = true;
      return;
    }
    const timer = setTimeout(apply, 200);
    return () => clearTimeout(timer);
  };
  const revert = () => {
    if (ran.current) editor.run(undo);
    ran.current = false;
  };
  return { ran, applied, run, schedule, revert };
}

/** The toolbar's unit (`FoliToolbarProps.units`), for its custom items. @internal */
export const UnitContext = createContext<LengthUnit>("in");

/** A checkbox that can show mixed (null): a click turns it on, then off and on again. @internal */
export function TriCheck({
  id,
  label,
  value,
  onChange,
}: {
  id: string;
  label: string;
  value: boolean | null;
  onChange: (value: boolean) => void;
}) {
  const ref = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (ref.current) ref.current.indeterminate = value === null;
  }, [value]);
  return (
    <div className="foli-setup-field foli-setup-check">
      <input
        ref={ref}
        id={id}
        type="checkbox"
        checked={value === true}
        onChange={(event) => onChange(value === null ? true : event.target.checked)}
      />
      <label htmlFor={id}>{label}</label>
    </div>
  );
}

/** A labelled field over its control. */
/** @internal */
export function Field({ id, label, children }: { id: string; label: string; children: ReactNode }) {
  return (
    <div className="foli-setup-field">
      <label htmlFor={id}>{label}</label>
      {children}
    </div>
  );
}

/**
 * A dialog's tabs (WAI-ARIA tabs, automatic activation): the tab list and the shown panel; the
 * others stay mounted (hidden), so what was typed there stays.
 */
/** @internal */
export function Tabs({
  id,
  tabs,
  selected,
  onSelect,
}: {
  id: string;
  tabs: readonly { key: string; label: string; content: ReactNode }[];
  selected: string;
  onSelect: (key: string) => void;
}) {
  const buttons = useRef<(HTMLButtonElement | null)[]>([]);
  const onKeyDown = (event: KeyboardEvent) => {
    const at = tabs.findIndex((tab) => tab.key === selected);
    const moves: Record<string, number> = {
      ArrowRight: (at + 1) % tabs.length,
      ArrowLeft: (at - 1 + tabs.length) % tabs.length,
      Home: 0,
      End: tabs.length - 1,
    };
    const next = moves[event.key];
    if (next === undefined) return;
    event.preventDefault();
    onSelect((tabs[next] as { key: string }).key);
    buttons.current[next]?.focus();
  };
  return (
    <>
      <div role="tablist" className="foli-dialog-tabs" onKeyDown={onKeyDown}>
        {tabs.map((tab, i) => (
          <button
            key={tab.key}
            ref={(element) => {
              buttons.current[i] = element;
            }}
            id={`${id}-tab-${tab.key}`}
            type="button"
            role="tab"
            aria-selected={tab.key === selected}
            aria-controls={`${id}-panel-${tab.key}`}
            tabIndex={tab.key === selected ? 0 : -1}
            onClick={() => onSelect(tab.key)}
          >
            {tab.label}
          </button>
        ))}
      </div>
      {tabs.map((tab) => (
        <div
          key={tab.key}
          id={`${id}-panel-${tab.key}`}
          role="tabpanel"
          aria-labelledby={`${id}-tab-${tab.key}`}
          className="foli-dialog-panel"
          hidden={tab.key !== selected}
        >
          {tab.content}
        </div>
      ))}
    </>
  );
}

// ---------- Paragraph ----------

const JUSTIFIED: Record<string, Alignment> = {
  left: "start",
  start: "start",
  center: "center",
  right: "end",
  end: "end",
  both: "justify",
  distribute: "justify",
};

type LineChoice = "single" | "onePointFive" | "double" | "atLeast" | "exact" | "multiple";

/** The line spacing choice and its value (a multiple, or points) a paragraph shows. */
function lineChoice(line: number | null, rule: LineRule): [LineChoice, string] {
  if (rule !== "auto") return [rule, formatLength(line ?? 240, "pt")];
  const multiple = Math.round(((line ?? 240) / 240) * 100) / 100;
  if (multiple === 1) return ["single", ""];
  if (multiple === 1.5) return ["onePointFive", ""];
  if (multiple === 2) return ["double", ""];
  return ["multiple", String(multiple)];
}

type ParagraphField = "left" | "right" | "by" | "before" | "after" | "at";

const PARAGRAPH_FLAGS = [
  "widowControl",
  "keepNext",
  "keepLines",
  "pageBreakBefore",
  "contextualSpacing",
  "suppressLineNumbers",
  "suppressAutoHyphens",
] as const;
type Flag = (typeof PARAGRAPH_FLAGS)[number];

/** Twips Word takes for an indent (22 inches) and for space before or after (1584 pt). */
const MAX_LENGTH = 31_680;

/**
 * Word's Paragraph dialog for the selected paragraphs: Indents and Spacing (alignment, outline
 * level, left and right indents, the special first line or hanging indent, space before and
 * after, line spacing, no space between paragraphs of the same style) and Line and Page Breaks
 * (widow control, keep with next, keep lines together, page break before), with a preview.
 * @internal
 */
export function ParagraphDialog({
  editor,
  unit,
  onClose,
  onTabs,
}: {
  editor: Editor;
  unit: LengthUnit;
  /** `applied`: the paragraphs changed (the focus may go to the document). */
  onClose: (applied: boolean) => void;
  /** Tabs…: what was changed is applied, then the Tabs dialog takes this one's place. None: no Tabs…. */
  onTabs?: () => void;
}) {
  const t = useT();
  const id = useId();
  const [initial] = useState(() => {
    const format = paragraphFormatAt(editor.state);
    const indent = format?.indent ?? {};
    const spacing = format?.spacing ?? {};
    const special =
      indent.hanging === undefined || indent.firstLine === undefined
        ? ""
        : indent.hanging > 0
          ? "hanging"
          : indent.firstLine > 0
            ? "firstLine"
            : "none";
    const [line, at] =
      spacing.line === undefined || spacing.lineRule === undefined
        ? ["", ""]
        : lineChoice(spacing.line, spacing.lineRule);
    const length = (twips: number | undefined, to: LengthUnit | "pt") =>
      twips === undefined ? "" : formatLength(twips, to);
    return {
      alignment:
        format?.justification === undefined
          ? ""
          : (JUSTIFIED[format.justification ?? "left"] ?? ""),
      outline:
        format?.outlineLevel === undefined
          ? ""
          : format.outlineLevel === null || format.outlineLevel >= 9
            ? "body"
            : String(format.outlineLevel),
      special,
      line,
      fields: {
        left: length(indent.left, unit),
        right: length(indent.right, unit),
        by:
          special === "hanging"
            ? length(indent.hanging, unit)
            : special === "firstLine"
              ? length(indent.firstLine, unit)
              : "",
        before: length(spacing.before, "pt"),
        after: length(spacing.after, "pt"),
        at,
      } satisfies Record<ParagraphField, string>,
      flags: Object.fromEntries(
        PARAGRAPH_FLAGS.map((key) => [key, format?.[key] ?? null]),
      ) as Record<Flag, boolean | null>,
    };
  });
  const [tab, setTab] = useState("indents");
  const [alignment, setAlignment] = useState(initial.alignment);
  const [outline, setOutline] = useState(initial.outline);
  const [special, setSpecial] = useState(initial.special);
  const [line, setLine] = useState(initial.line);
  const [fields, setFields] = useState(initial.fields);
  const [flags, setFlags] = useState(initial.flags);
  const [error, setError] = useState<ParagraphField | null>(null);
  const first = useRef<HTMLSelectElement>(null);
  useEffect(() => first.current?.focus(), []);
  const live = useLiveApply(editor, "Paragraph");
  // The values last applied: a change is what differs from them.
  const base = useRef(initial);
  // biome-ignore lint/correctness/useExhaustiveDependencies: applied when a value changes.
  useEffect(
    () => live.schedule(() => apply("live")),
    [alignment, outline, special, line, fields, flags],
  );

  const labels: Record<ParagraphField, string> = {
    left: t("Left"),
    right: t("Right"),
    by: t("By"),
    before: t("Before"),
    after: t("After"),
    at: t("At"),
  };
  const changed = (field: ParagraphField) => fields[field] !== base.current.fields[field];
  /** The field's value as twips in its range, `undefined` unchanged; null when it is wrong. */
  const lengthOf = (field: ParagraphField, min: number, max: number, to: LengthUnit | "pt") => {
    const twips = parseLength(fields[field], to);
    return twips !== null && twips >= min && twips <= max ? twips : null;
  };

  /** `live`: while it is open (a wrong value is only marked); `close` and `tabs` then close it. */
  const apply = (mode: "live" | "close" | "tabs") => {
    const initial = base.current;
    const done = (applied: boolean) => {
      if (applied) base.current = { ...initial, alignment, outline, special, line, fields, flags };
      if (mode === "tabs") onTabs?.();
      else if (mode === "close") onClose(applied || live.ran.current);
    };
    const wrong = (field: ParagraphField) => {
      setError(field);
      if (mode === "live") return;
      setTab("indents");
      // The field is in the shown panel once React has rendered it.
      requestAnimationFrame(() => document.getElementById(`${id}-${field}`)?.focus());
    };
    const commands: Command[] = [];
    if (alignment !== initial.alignment && alignment)
      commands.push(setAlign(alignment as Alignment));
    if (outline !== initial.outline && outline)
      commands.push(setOutlineLevel(outline === "body" ? null : Number(outline)));
    // Indents
    const indent: Parameters<typeof setIndent>[0] = {};
    for (const side of ["left", "right"] as const) {
      if (!changed(side)) continue;
      const twips = lengthOf(side, -MAX_LENGTH, MAX_LENGTH, unit);
      if (twips === null) return wrong(side);
      indent[side] = twips / 20;
    }
    if (special !== initial.special || changed("by")) {
      if (special === "none") indent.firstLine = 0;
      else if (special === "firstLine" || special === "hanging") {
        const twips = lengthOf("by", 0, MAX_LENGTH, unit);
        if (twips === null) return wrong("by");
        indent[special] = twips / 20;
      }
    }
    if (Object.keys(indent).length) commands.push(setIndent(indent));
    // Spacing
    const space: { before?: number; after?: number } = {};
    for (const side of ["before", "after"] as const) {
      if (!changed(side)) continue;
      const twips = lengthOf(side, 0, MAX_LENGTH, "pt");
      if (twips === null) return wrong(side);
      space[side] = twips / 20;
    }
    if (Object.keys(space).length) commands.push(setParagraphSpacing(space));
    if (line && (line !== initial.line || changed("at"))) {
      if (line === "single") commands.push(setLineSpacing(1));
      else if (line === "onePointFive") commands.push(setLineSpacing(1.5));
      else if (line === "double") commands.push(setLineSpacing(2));
      else if (line === "multiple") {
        const value = Number(fields.at.trim().replace(",", "."));
        if (!(value >= 0.06 && value <= 132)) return wrong("at");
        commands.push(setLineSpacing(value));
      } else {
        // Word's smallest line: 0.7 pt.
        const twips = lengthOf("at", 14, MAX_LENGTH, "pt");
        if (twips === null) return wrong("at");
        commands.push(setLineSpacing(twips / 20, line as LineRule));
      }
    }
    const set: ParagraphFlags = {};
    for (const key of PARAGRAPH_FLAGS)
      if (flags[key] !== initial.flags[key] && flags[key] !== null) set[key] = flags[key];
    if (Object.keys(set).length) commands.push(setParagraphFlags(set));
    // False: nothing the commands did changed anything (the values were already there).
    done(live.run(commands));
  };

  const input = (name: ParagraphField, disabled = false) => (
    <Field id={`${id}-${name}`} label={labels[name]}>
      <input
        id={`${id}-${name}`}
        type="text"
        inputMode="decimal"
        value={fields[name]}
        disabled={disabled}
        aria-invalid={error === name || undefined}
        aria-describedby={error === name ? `${id}-error` : undefined}
        onChange={(event) => {
          setFields((current) => ({ ...current, [name]: event.target.value }));
          setError(null);
        }}
      />
    </Field>
  );
  const flag = (key: Flag, label: string) => (
    <TriCheck
      id={`${id}-${key}`}
      label={label}
      value={flags[key]}
      onChange={(value) => setFlags((current) => ({ ...current, [key]: value }))}
    />
  );
  // A blank entry while the paragraphs differ, as Word's.
  const blank = (value: string) => (value === "" ? <option value="" /> : null);

  const indents = (
    <>
      <fieldset className="foli-dialog-section">
        <legend>{t("General")}</legend>
        <Field id={`${id}-alignment`} label={t("Alignment")}>
          <select
            ref={first}
            id={`${id}-alignment`}
            value={alignment}
            onChange={(event) => setAlignment(event.target.value)}
          >
            {blank(initial.alignment)}
            <option value="start">{t("Left")}</option>
            <option value="center">{t("Centered")}</option>
            <option value="end">{t("Right")}</option>
            <option value="justify">{t("Justified")}</option>
          </select>
        </Field>
        <Field id={`${id}-outline`} label={t("Outline level")}>
          <select
            id={`${id}-outline`}
            value={outline}
            onChange={(event) => setOutline(event.target.value)}
          >
            {blank(initial.outline)}
            <option value="body">{t("Body Text")}</option>
            {[0, 1, 2, 3, 4, 5, 6, 7, 8].map((level) => (
              <option key={level} value={String(level)}>
                {t("Level {n}", { n: level + 1 })}
              </option>
            ))}
          </select>
        </Field>
      </fieldset>
      <fieldset className="foli-dialog-section">
        <legend>{t("Indentation")}</legend>
        {input("left")}
        {input("right")}
        <Field id={`${id}-special`} label={t("Special")}>
          <select
            id={`${id}-special`}
            value={special}
            onChange={(event) => {
              const next = event.target.value;
              setSpecial(next);
              // Word fills By with half an inch when a special indent is picked.
              if ((next === "firstLine" || next === "hanging") && !fields.by)
                setFields((current) => ({ ...current, by: formatLength(720, unit) }));
              if (next === "none") setFields((current) => ({ ...current, by: "" }));
            }}
          >
            {blank(initial.special)}
            <option value="none">{t("None")}</option>
            <option value="firstLine">{t("First line")}</option>
            <option value="hanging">{t("Hanging")}</option>
          </select>
        </Field>
        {input("by", special !== "firstLine" && special !== "hanging")}
      </fieldset>
      <fieldset className="foli-dialog-section">
        <legend>{t("Spacing")}</legend>
        {input("before")}
        {input("after")}
        <Field id={`${id}-line`} label={t("Line spacing")}>
          <select
            id={`${id}-line`}
            value={line}
            onChange={(event) => {
              const next = event.target.value;
              setLine(next);
              setFields((current) => ({
                ...current,
                at:
                  next === "multiple"
                    ? "3"
                    : next === "exact" || next === "atLeast"
                      ? formatLength(240, "pt")
                      : "",
              }));
            }}
          >
            {blank(initial.line)}
            <option value="single">{t("Single")}</option>
            <option value="onePointFive">{t("1.5 lines")}</option>
            <option value="double">{t("Double")}</option>
            <option value="atLeast">{t("At least")}</option>
            <option value="exact">{t("Exactly")}</option>
            <option value="multiple">{t("Multiple")}</option>
          </select>
        </Field>
        {input("at", line !== "multiple" && line !== "exact" && line !== "atLeast")}
        {flag("contextualSpacing", t("Don't add space between paragraphs of the same style"))}
      </fieldset>
    </>
  );
  const breaks = (
    <fieldset className="foli-dialog-section">
      <legend>{t("Pagination")}</legend>
      {flag("widowControl", t("Widow/Orphan control"))}
      {flag("keepNext", t("Keep with next"))}
      {flag("keepLines", t("Keep lines together"))}
      {flag("pageBreakBefore", t("Page break before"))}
    </fieldset>
  );
  const exceptions = (
    <fieldset className="foli-dialog-section">
      <legend>{t("Formatting exceptions")}</legend>
      {flag("suppressLineNumbers", t("Suppress line numbers"))}
      {flag("suppressAutoHyphens", t("Don't hyphenate"))}
    </fieldset>
  );

  return (
    <div
      role="dialog"
      aria-label={t("Paragraph")}
      className="foli-link-dialog foli-word-dialog foli-live-dialog foli-paragraph-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(live.ran.current);
      }}
    >
      <form
        onSubmit={(event) => {
          event.preventDefault();
          apply("close");
        }}
        noValidate
      >
        <Tabs
          id={id}
          selected={tab}
          onSelect={setTab}
          tabs={[
            { key: "indents", label: t("Indents and Spacing"), content: indents },
            {
              key: "breaks",
              label: t("Line and Page Breaks"),
              content: (
                <>
                  {breaks}
                  {exceptions}
                </>
              ),
            },
          ]}
        />
        <div className="foli-dialog-buttons">
          {onTabs && (
            <button type="button" className="foli-dialog-start" onClick={() => apply("tabs")}>
              {t("Tabs…")}
            </button>
          )}
          <button
            type="button"
            disabled={!live.applied}
            onClick={() => {
              live.revert();
              onClose(false);
            }}
          >
            {t("Revert")}
          </button>
          <button type="submit">{t("Close")}</button>
        </div>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {t("Check this value: {field}.", { field: labels[error] })}
          </p>
        )}
      </form>
    </div>
  );
}

// ---------- Font ----------

/** Word's underline styles in its Font dialog, with Word's names. */
const UNDERLINE_NAMES: readonly (readonly [string, ToolbarMessage])[] = [
  ["single", "Single"],
  ["words", "Words only"],
  ["double", "Double"],
  ["thick", "Thick"],
  ["dotted", "Dotted"],
  ["dash", "Dashed"],
  ["dotDash", "Dot-dash"],
  ["dotDotDash", "Dot-dot-dash"],
  ["wave", "Wave"],
];

const FONT_EFFECTS = [
  "strike",
  "doubleStrike",
  "superscript",
  "subscript",
  "smallCaps",
  "caps",
  "hidden",
] as const;
type Effect = (typeof FONT_EFFECTS)[number];
/** Effects that cannot both be on: checking one clears the other. */
const PAIRED: Partial<Record<Effect, Effect>> = {
  strike: "doubleStrike",
  doubleStrike: "strike",
  superscript: "subscript",
  subscript: "superscript",
  smallCaps: "caps",
  caps: "smallCaps",
};

/** A color's value in a box: `#rrggbb`, "auto" for Word's Automatic, "" when mixed. */
const colorValue = (rrggbb: string | null | undefined) =>
  rrggbb === undefined
    ? ""
    : rrggbb === null || rrggbb.toLowerCase() === "auto"
      ? "auto"
      : `#${rrggbb.toLowerCase()}`;

type FontField = "font" | "size" | "by" | "positionBy";

/**
 * Word's Font dialog for the selected text (or the text typed next): Font (font, style, size,
 * color, underline style and color, effects) and Advanced (character spacing and position),
 * with a preview.
 * `fonts`, `sizes` and `colors` are the toolbar's Font and Size boxes' and color menu's.
 * @internal
 */
export function FontDialog({
  editor,
  fonts,
  sizes,
  colors,
  onClose,
}: {
  editor: Editor;
  fonts: readonly string[];
  sizes: readonly number[];
  colors: readonly DialogColor[];
  /** `applied`: the text changed (the focus may go to the document). */
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const [initial] = useState(() => {
    const { state } = editor;
    const run = runFormatAt(state) ?? {};
    const size = fontSizeAt(state);
    const vertical = run.verticalAlign;
    const spacing = run.characterSpacing;
    const position = run.position;
    const { from, to } = state.selection;
    return {
      font: fontFamilyAt(state) ?? "",
      style:
        run.bold === undefined || run.italic === undefined
          ? ""
          : run.bold
            ? run.italic
              ? "boldItalic"
              : "bold"
            : run.italic
              ? "italic"
              : "regular",
      size: size === null ? "" : String(size),
      color: colorValue(run.color),
      underline: run.underline === undefined ? "" : (run.underline ?? "none"),
      underlineColor: colorValue(run.underlineColor),
      effects: {
        strike: run.strike ?? null,
        doubleStrike: run.doubleStrike ?? null,
        superscript: vertical === undefined ? null : vertical === "superscript",
        subscript: vertical === undefined ? null : vertical === "subscript",
        smallCaps: run.smallCaps ?? null,
        caps: run.caps ?? null,
        hidden: run.hidden ?? null,
      } as Record<Effect, boolean | null>,
      spacing:
        spacing === undefined
          ? ""
          : spacing > 0
            ? "expanded"
            : spacing < 0
              ? "condensed"
              : "normal",
      by: spacing ? formatLength(Math.abs(spacing), "pt") : "",
      // Half-points; blank where the runs differ.
      position:
        position === undefined ? "" : position > 0 ? "raised" : position < 0 ? "lowered" : "normal",
      positionBy: position ? formatLength(Math.abs(position) * 10, "pt") : "",
    };
  });
  const [tab, setTab] = useState("font");
  const [font, setFont] = useState(initial.font);
  const [style, setStyle] = useState(initial.style);
  const [size, setSize] = useState(initial.size);
  const [color, setColor] = useState(initial.color);
  const [underline, setUnderlineStyle] = useState(initial.underline);
  const [underlineColor, setUnderlineColor] = useState(initial.underlineColor);
  const [effects, setEffects] = useState(initial.effects);
  const [spacing, setSpacing] = useState(initial.spacing);
  const [by, setBy] = useState(initial.by);
  const [position, setPosition] = useState(initial.position);
  const [positionBy, setPositionBy] = useState(initial.positionBy);
  const [error, setError] = useState<FontField | null>(null);
  const first = useRef<HTMLInputElement>(null);
  useEffect(() => first.current?.focus(), []);
  const live = useLiveApply(editor, "Font");
  // The values last applied: a change is what differs from them.
  const base = useRef(initial);
  // biome-ignore lint/correctness/useExhaustiveDependencies: applied when a value changes.
  useEffect(
    () => live.schedule(() => apply("live")),
    [
      font,
      style,
      size,
      color,
      underline,
      underlineColor,
      effects,
      spacing,
      by,
      position,
      positionBy,
    ],
  );
  const labels: Record<FontField, string> = {
    font: t("Font"),
    size: t("Size"),
    by: t("By"),
    // Its By, named by the box it belongs to.
    positionBy: t("Position"),
  };

  /** `live`: while it is open (a wrong value is only marked); `close` then closes it. */
  const apply = (mode: "live" | "close") => {
    const initial = base.current;
    const wrong = (field: FontField) => {
      setError(field);
      if (mode === "live") return;
      setTab(field === "by" || field === "positionBy" ? "advanced" : "font");
      requestAnimationFrame(() => document.getElementById(`${id}-${field}`)?.focus());
    };
    const commands: Command[] = [];
    if (font !== initial.font) {
      if (!font.trim()) return wrong("font");
      commands.push(setFontFamily(font));
    }
    if (style !== initial.style && style)
      commands.push(
        setRunEffects({
          bold: style === "bold" || style === "boldItalic",
          italic: style === "italic" || style === "boldItalic",
        }),
      );
    if (size !== initial.size) {
      const points = Number(size.trim().replace(",", "."));
      if (!(points >= 1 && points <= 1638)) return wrong("size");
      commands.push(setFontSize(Math.round(points * 2) / 2));
    }
    if (color !== initial.color && color)
      commands.push(setTextColor(color === "auto" ? null : color, linkOf(colors, color)));
    if (
      underline &&
      (underline !== initial.underline || underlineColor !== initial.underlineColor)
    ) {
      if (underline === "none") commands.push(setUnderline(null));
      else {
        const changed = underlineColor !== initial.underlineColor && underlineColor !== "";
        const value = underlineColor === "auto" ? null : underlineColor;
        commands.push(
          setUnderline(
            underline,
            changed ? value : undefined,
            changed ? linkOf(colors, value) : undefined,
          ),
        );
      }
    }
    const set: RunEffects = {};
    for (const key of ["strike", "doubleStrike", "smallCaps", "caps", "hidden"] as const) {
      const value = effects[key];
      if (value !== initial.effects[key] && value !== null) set[key] = value;
    }
    if (Object.keys(set).length) commands.push(setRunEffects(set));
    const { superscript, subscript } = effects;
    if (superscript !== initial.effects.superscript || subscript !== initial.effects.subscript) {
      if (superscript) commands.push(setVerticalAlign("superscript"));
      else if (subscript) commands.push(setVerticalAlign("subscript"));
      else if (superscript === false && subscript === false)
        commands.push(setVerticalAlign("baseline"));
    }
    if (spacing && (spacing !== initial.spacing || by !== initial.by)) {
      if (spacing === "normal") commands.push(setCharacterSpacing(0));
      else {
        const twips = parseLength(by, "pt");
        if (twips === null || twips <= 0 || twips > 31_680) return wrong("by");
        commands.push(setCharacterSpacing(((spacing === "condensed" ? -1 : 1) * twips) / 20));
      }
    }
    if (position && (position !== initial.position || positionBy !== initial.positionBy)) {
      if (position === "normal") commands.push(setRunPosition(0));
      else {
        // Word's Position: 0.5 to 1584 pt, in half points.
        const twips = parseLength(positionBy, "pt");
        if (twips === null || twips < 10 || twips > 31_680) return wrong("positionBy");
        commands.push(setRunPosition(((position === "lowered" ? -1 : 1) * twips) / 20));
      }
    }
    const applied = live.run(commands);
    if (applied)
      base.current = {
        ...initial,
        font,
        style,
        size,
        color,
        underline,
        underlineColor,
        effects,
        spacing,
        by,
        position,
        positionBy,
      };
    if (mode === "close") onClose(applied || live.ran.current);
  };

  const colorOptions = (current: string, initialValue: string) => {
    const others = [current, initialValue].filter(
      (v, i, all) =>
        v.startsWith("#") && all.indexOf(v) === i && !colors.some((c) => c.color === v),
    );
    return (
      <>
        {initialValue === "" && <option value="" />}
        <option value="auto">{t("Automatic")}</option>
        {colors.map((c) => (
          <option key={c.color} value={c.color}>
            {t(c.name)}
          </option>
        ))}
        {others.map((v) => (
          <option key={v} value={v}>
            {t("Other color {color}", { color: v })}
          </option>
        ))}
      </>
    );
  };
  const effect = (key: Effect, label: string) => (
    <TriCheck
      id={`${id}-${key}`}
      label={label}
      value={effects[key]}
      onChange={(value) =>
        setEffects((current) => {
          const next = { ...current, [key]: value };
          const other = PAIRED[key];
          if (value && other) next[other] = false;
          return next;
        })
      }
    />
  );
  const marked = (field: FontField) => ({
    "aria-invalid": error === field || undefined,
    "aria-describedby": error === field ? `${id}-error` : undefined,
  });
  const typed = (field: FontField, set: (value: string) => void) => ({
    ...marked(field),
    onChange: (event: { target: { value: string } }) => {
      set(event.target.value);
      setError(null);
    },
  });

  const fontTab = (
    <>
      <fieldset className="foli-dialog-section">
        <legend>{t("Font")}</legend>
        <Field id={`${id}-font`} label={t("Font")}>
          <input
            ref={first}
            id={`${id}-font`}
            type="text"
            list={`${id}-fonts`}
            value={font}
            {...typed("font", setFont)}
          />
          <datalist id={`${id}-fonts`}>
            {fonts.map((name) => (
              <option key={name} value={name} />
            ))}
          </datalist>
        </Field>
        <Field id={`${id}-style`} label={t("Font style")}>
          <select id={`${id}-style`} value={style} onChange={(e) => setStyle(e.target.value)}>
            {initial.style === "" && <option value="" />}
            <option value="regular">{t("Regular")}</option>
            <option value="italic">{t("Italic")}</option>
            <option value="bold">{t("Bold")}</option>
            <option value="boldItalic">{t("Bold Italic")}</option>
          </select>
        </Field>
        <Field id={`${id}-size`} label={t("Size")}>
          <input
            id={`${id}-size`}
            type="text"
            inputMode="decimal"
            list={`${id}-sizes`}
            value={size}
            {...typed("size", setSize)}
          />
          <datalist id={`${id}-sizes`}>
            {sizes.map((n) => (
              <option key={n} value={String(n)} />
            ))}
          </datalist>
        </Field>
        <Field id={`${id}-color`} label={t("Font color")}>
          <select id={`${id}-color`} value={color} onChange={(e) => setColor(e.target.value)}>
            {colorOptions(color, initial.color)}
          </select>
        </Field>
        <Field id={`${id}-underline`} label={t("Underline style")}>
          <select
            id={`${id}-underline`}
            value={underline}
            onChange={(e) => setUnderlineStyle(e.target.value)}
          >
            {initial.underline === "" && <option value="" />}
            <option value="none">{t("None")}</option>
            {UNDERLINE_NAMES.map(([value, label]) => (
              <option key={value} value={value}>
                {t(label)}
              </option>
            ))}
            {/* A style Word has that the list does not name (dashLong, wavyDouble…). */}
            {initial.underline &&
              initial.underline !== "none" &&
              !UNDERLINE_NAMES.some(([value]) => value === initial.underline) && (
                <option value={initial.underline}>{initial.underline}</option>
              )}
          </select>
        </Field>
        <Field id={`${id}-underlineColor`} label={t("Underline color")}>
          <select
            id={`${id}-underlineColor`}
            value={underlineColor}
            disabled={underline === "none" || underline === ""}
            onChange={(e) => setUnderlineColor(e.target.value)}
          >
            {colorOptions(underlineColor, initial.underlineColor)}
          </select>
        </Field>
      </fieldset>
      <fieldset className="foli-dialog-section">
        <legend>{t("Effects")}</legend>
        {effect("strike", t("Strikethrough"))}
        {effect("doubleStrike", t("Double strikethrough"))}
        {effect("superscript", t("Superscript"))}
        {effect("subscript", t("Subscript"))}
        {effect("smallCaps", t("Small caps"))}
        {effect("caps", t("All caps"))}
        {effect("hidden", t("Hidden"))}
      </fieldset>
    </>
  );
  const advanced = (
    <fieldset className="foli-dialog-section">
      <legend>{t("Character Spacing")}</legend>
      <Field id={`${id}-spacing`} label={t("Spacing")}>
        <select
          id={`${id}-spacing`}
          value={spacing}
          onChange={(event) => {
            const next = event.target.value;
            setSpacing(next);
            setBy(next === "normal" ? "" : by || formatLength(20, "pt"));
            setError(null);
          }}
        >
          {initial.spacing === "" && <option value="" />}
          <option value="normal">{t("Normal")}</option>
          <option value="expanded">{t("Expanded")}</option>
          <option value="condensed">{t("Condensed")}</option>
        </select>
      </Field>
      <Field id={`${id}-by`} label={t("By")}>
        <input
          id={`${id}-by`}
          type="text"
          inputMode="decimal"
          value={by}
          disabled={spacing !== "expanded" && spacing !== "condensed"}
          {...typed("by", setBy)}
        />
      </Field>
      <div className="foli-setup-field">
        <label id={`${id}-position-label`} htmlFor={`${id}-position`}>
          {t("Position")}
        </label>
        <select
          id={`${id}-position`}
          value={position}
          onChange={(event) => {
            const next = event.target.value;
            setPosition(next);
            // Word's 3 pt when Raised or Lowered is picked.
            setPositionBy(next === "normal" ? "" : positionBy || formatLength(60, "pt"));
            setError(null);
          }}
        >
          {initial.position === "" && <option value="" />}
          <option value="normal">{t("Normal")}</option>
          <option value="raised">{t("Raised")}</option>
          <option value="lowered">{t("Lowered")}</option>
        </select>
      </div>
      <div className="foli-setup-field">
        {/* Named by Position and its By: the spacing's By is in the same group. */}
        <span id={`${id}-positionBy-label`}>{t("By")}</span>
        <input
          id={`${id}-positionBy`}
          type="text"
          inputMode="decimal"
          aria-labelledby={`${id}-position-label ${id}-positionBy-label`}
          value={positionBy}
          disabled={position !== "raised" && position !== "lowered"}
          {...typed("positionBy", setPositionBy)}
        />
      </div>
    </fieldset>
  );
  return (
    <div
      role="dialog"
      aria-label={t("Font")}
      className="foli-link-dialog foli-word-dialog foli-live-dialog foli-font-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(live.ran.current);
      }}
    >
      <form
        onSubmit={(event) => {
          event.preventDefault();
          apply("close");
        }}
        noValidate
      >
        <Tabs
          id={id}
          selected={tab}
          onSelect={setTab}
          tabs={[
            { key: "font", label: t("Font"), content: fontTab },
            { key: "advanced", label: t("Advanced"), content: advanced },
          ]}
        />
        <div className="foli-dialog-buttons">
          <button
            type="button"
            disabled={!live.applied}
            onClick={() => {
              live.revert();
              onClose(false);
            }}
          >
            {t("Revert")}
          </button>
          <button type="submit">{t("Close")}</button>
        </div>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {t("Check this value: {field}.", { field: labels[error] })}
          </p>
        )}
      </form>
    </div>
  );
}

// ---------- Tabs ----------

const TAB_ALIGNMENT_NAMES: readonly (readonly [TabStop["alignment"], ToolbarMessage])[] = [
  ["left", "Left"],
  ["center", "Center"],
  ["right", "Right"],
  ["decimal", "Decimal"],
  ["bar", "Bar"],
];
const TAB_LEADER_NAMES: readonly (readonly [NonNullable<TabStop["leader"]>, ToolbarMessage])[] = [
  ["none", "None"],
  ["dot", "Dots"],
  ["hyphen", "Dashes"],
  ["underscore", "Underline"],
];

/** A stop in the dialog, its position in twips. */
type Stop = {
  position: number;
  alignment: TabStop["alignment"];
  leader: NonNullable<TabStop["leader"]>;
};

/**
 * Word's Tabs dialog for the selected paragraphs: their stops (those all of them share), a
 * position, alignment and leader to Set, Clear the stop picked, Clear All. OK applies what was
 * set and cleared to each paragraph, in one undo step.
 * @internal
 */
export function TabsDialog({
  editor,
  unit,
  defaultStops = true,
  onClose,
}: {
  editor: Editor;
  unit: LengthUnit;
  /** False for a style's tabs: the default stops are the document's. */
  defaultStops?: boolean;
  /** `applied`: the paragraphs changed (the focus may go to the document). */
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const [stops, setStops] = useState<Stop[]>(() =>
    (paragraphFormatAt(editor.state)?.tabs ?? [])
      .filter((s) => s.kind !== "clear" && s.kind !== "num")
      .map((s) => ({
        position: s.position,
        alignment: (s.kind === "start"
          ? "left"
          : s.kind === "end"
            ? "right"
            : s.kind) as Stop["alignment"],
        leader: (s.leader ?? "none") as Stop["leader"],
      })),
  );
  const [set, setSet] = useState<Stop[]>([]);
  const [cleared, setCleared] = useState<number[]>([]);
  const [clearAll, setClearAll] = useState(false);
  const [position, setPosition] = useState("");
  // The stop picked from the list, exactly: its position shown in the unit may be rounded.
  const [pickedAt, setPickedAt] = useState<number | null>(null);
  const at = pickedAt ?? parseLength(position, unit);
  const [alignment, setAlignment] = useState<Stop["alignment"]>("left");
  const [leader, setLeader] = useState<Stop["leader"]>("none");
  const [error, setError] = useState(false);
  // Default tab stops: the document's, applied by OK when edited.
  const [shownDefault] = useState(() => formatLength(defaultTabStop(editor.state), unit));
  const [defaultText, setDefaultText] = useState(shownDefault);
  const [defaultError, setDefaultError] = useState(false);
  const defaultInput = useRef<HTMLInputElement>(null);
  const first = useRef<HTMLInputElement>(null);
  useEffect(() => first.current?.focus(), []);

  /** The stop the fields describe, or null (the position is marked) when it is not one. */
  const typed = (): Stop | null => {
    const twips = at;
    if (twips === null || twips < -31_680 || twips > 31_680) {
      setError(true);
      first.current?.focus();
      return null;
    }
    return { position: twips, alignment, leader };
  };
  const add = (stop: Stop) => {
    const others = (list: Stop[]) => list.filter((s) => s.position !== stop.position);
    setStops((list) => [...others(list), stop].sort((a, b) => a.position - b.position));
    setSet((list) => [...others(list), stop]);
    setCleared((list) => list.filter((p) => p !== stop.position));
  };
  const onSet = () => {
    const stop = typed();
    if (stop) add(stop);
  };
  const onClear = () => {
    const twips = at;
    if (twips === null || !stops.some((s) => s.position === twips)) return;
    setStops((list) => list.filter((s) => s.position !== twips));
    setSet((list) => list.filter((s) => s.position !== twips));
    setCleared((list) => [...list, twips]);
    setPosition("");
    setPickedAt(null);
  };
  const onClearAll = () => {
    setStops([]);
    setSet([]);
    setCleared([]);
    setClearAll(true);
    setPosition("");
    setPickedAt(null);
  };
  const pick = (twips: number) => {
    const stop = stops.find((s) => s.position === twips);
    if (!stop) return;
    setPosition(formatLength(stop.position, unit));
    setPickedAt(stop.position);
    setAlignment(stop.alignment);
    setLeader(stop.leader);
    setError(false);
  };

  const apply = (event: FormEvent) => {
    event.preventDefault();
    let toSet = set;
    // A position typed (or picked and changed) but not Set is set by OK, as in Word.
    if (position.trim()) {
      const stop = typed();
      if (!stop) return;
      const listed = stops.find((s) => s.position === stop.position);
      if (!listed || listed.alignment !== stop.alignment || listed.leader !== stop.leader)
        toSet = [...set.filter((s) => s.position !== stop.position), stop];
    }
    let every: number | null = null;
    if (defaultText.trim() !== shownDefault.trim()) {
      every = parseLength(defaultText, unit);
      if (every === null || every < 1 || every > 31_680) {
        setDefaultError(true);
        defaultInput.current?.focus();
        return;
      }
    }
    const stopsChanged = toSet.length > 0 || cleared.length > 0 || clearAll;
    if (!stopsChanged && every === null) return onClose(false);
    const pt = (twips: number) => twips / 20;
    const commands = [];
    if (stopsChanged)
      commands.push(
        setTabStops({
          set: toSet.map((s) => ({
            position: pt(s.position),
            alignment: s.alignment,
            leader: s.leader,
          })),
          clear: clearAll ? "all" : cleared.map(pt),
        }),
      );
    if (every !== null) commands.push(setDefaultTabStop(every));
    // One undo step, as Word's OK.
    onClose(editor.run(named("Tabs", chainCommands(commands))));
  };

  const picked = at;
  const radios = <T extends string>(
    name: string,
    legend: string,
    options: readonly (readonly [T, ToolbarMessage])[],
    value: T | undefined,
    onChange: (value: T) => void,
  ) => (
    <fieldset className="foli-dialog-section">
      <legend>{legend}</legend>
      {options.map(([key, label]) => (
        <div key={key} className="foli-setup-field foli-setup-check">
          <input
            id={`${id}-${name}-${key}`}
            type="radio"
            name={`${id}-${name}`}
            checked={value === key}
            onChange={() => onChange(key)}
          />
          <label htmlFor={`${id}-${name}-${key}`}>{t(label)}</label>
        </div>
      ))}
    </fieldset>
  );

  return (
    <div
      role="dialog"
      aria-label={t("Tabs")}
      className="foli-link-dialog foli-word-dialog foli-tabs-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <div className="foli-dialog-panel">
          <fieldset className="foli-dialog-section">
            <legend>{t("Tab stops")}</legend>
            <Field id={`${id}-position`} label={t("Tab stop position")}>
              <input
                ref={first}
                id={`${id}-position`}
                type="text"
                inputMode="decimal"
                value={position}
                aria-invalid={error || undefined}
                aria-describedby={error ? `${id}-error` : undefined}
                onChange={(event) => {
                  setPosition(event.target.value);
                  setPickedAt(null);
                  setError(false);
                }}
              />
            </Field>
            <Field id={`${id}-stops`} label={t("Stops")}>
              <select
                id={`${id}-stops`}
                size={5}
                value={
                  picked !== null && stops.some((s) => s.position === picked) ? String(picked) : ""
                }
                onChange={(event) => pick(Number(event.target.value))}
              >
                {stops.map((s) => (
                  <option key={s.position} value={String(s.position)}>
                    {formatLength(s.position, unit)}
                  </option>
                ))}
              </select>
            </Field>
            <p className="foli-dialog-note">
              {clearAll
                ? t("Tab stops to be cleared: all")
                : cleared.length
                  ? t("Tab stops to be cleared: {stops}", {
                      stops: cleared.map((p) => formatLength(p, unit)).join(", "),
                    })
                  : ""}
            </p>
          </fieldset>
          {defaultStops && (
            <Field id={`${id}-default`} label={t("Default tab stops")}>
              <input
                ref={defaultInput}
                id={`${id}-default`}
                type="text"
                inputMode="decimal"
                value={defaultText}
                aria-invalid={defaultError || undefined}
                aria-describedby={defaultError ? `${id}-default-error` : undefined}
                onChange={(event) => {
                  setDefaultText(event.target.value);
                  setDefaultError(false);
                }}
              />
            </Field>
          )}
          {radios("alignment", t("Alignment"), TAB_ALIGNMENT_NAMES, alignment, setAlignment)}
          {radios("leader", t("Leader"), TAB_LEADER_NAMES, leader, setLeader)}
        </div>
        <div className="foli-dialog-buttons">
          <button type="button" onClick={onSet}>
            {t("Set")}
          </button>
          <button
            type="button"
            onClick={onClear}
            disabled={!stops.some((s) => s.position === picked)}
          >
            {t("Clear")}
          </button>
          <button type="button" onClick={onClearAll} disabled={!stops.length}>
            {t("Clear All")}
          </button>
          <button type="submit">{t("OK")}</button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {t("Check this value: {field}.", { field: t("Tab stop position") })}
          </p>
        )}
        {defaultError && (
          <p id={`${id}-default-error`} className="foli-link-error" role="alert">
            {t("Check this value: {field}.", { field: t("Default tab stops") })}
          </p>
        )}
      </form>
    </div>
  );
}

// ---------- Layout's Paragraph group: Indent and Spacing boxes ----------

/** What a box of Layout's Paragraph group shows and sets. */
type BoxField = "left" | "right" | "before" | "after";
const BOX_STEP: Record<BoxField, number> = { left: 144, right: 144, before: 120, after: 120 };

/**
 * One of the Layout tab's Indent (Left, Right) and Spacing (Before, After) boxes: the selected
 * paragraphs' value (blank when they differ); Enter sets what was typed, ArrowUp and ArrowDown
 * step it (a tenth of an inch, 6 pt), Escape or leaving the box puts it back.
 * @internal
 */
export function ParagraphBox({
  editor,
  disabled,
  tabIndex,
  ref,
  onFocus,
  field,
  label,
}: ToolbarCustomProps & { field: BoxField; label: ToolbarMessage }) {
  const t = useT();
  const unit = useContext(UnitContext);
  const indent = field === "left" || field === "right";
  const to = indent ? unit : "pt";
  const twips = useEditorState(
    (state) => {
      const format = paragraphFormatAt(state);
      const value = indent
        ? format?.indent[field as "left" | "right"]
        : format?.spacing[field as "before" | "after"];
      return value ?? null;
    },
    { editor },
  );
  const shown = twips === null ? "" : formatLength(twips, to);
  const [text, setText] = useState<string | null>(null);
  const commit = (value: number) => {
    const max = 31_680;
    const clamped = Math.max(indent ? -max : 0, Math.min(max, value));
    editor.run(
      named(
        indent ? "Indent" : "Paragraph spacing",
        indent
          ? setIndent({ [field]: clamped / 20 })
          : setParagraphSpacing({ [field]: clamped / 20 }),
      ),
    );
  };
  const set = () => {
    if (text === null) return;
    const value = parseLength(text, to);
    setText(null);
    if (value !== null && value !== twips) commit(value);
  };
  return (
    <span className={`foli-toolbar-box foli-toolbar-${field}-box`}>
      <span className="foli-toolbar-box-label" aria-hidden="true">
        {t(label)}
      </span>
      <input
        ref={ref}
        type="text"
        inputMode="decimal"
        tabIndex={tabIndex}
        aria-label={t(label)}
        aria-disabled={disabled || undefined}
        readOnly={disabled}
        value={text ?? shown}
        onFocus={onFocus}
        onChange={(event) => setText(event.target.value)}
        // Leaving drops what was typed: a click elsewhere may have moved the selection first.
        onBlur={() => setText(null)}
        onKeyDown={(event) => {
          if (disabled) return;
          // The caret moves in the box: the toolbar's arrows do not take it away.
          if (["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key))
            event.stopPropagation();
          if (event.key === "Enter") {
            event.preventDefault();
            set();
          } else if (event.key === "Escape") {
            setText(null);
          } else if (event.key === "ArrowUp" || event.key === "ArrowDown") {
            event.preventDefault();
            const step = BOX_STEP[field] * (event.key === "ArrowUp" ? 1 : -1);
            // From what was typed, if it is a length; else from the value shown.
            const typed = text === null ? null : parseLength(text, to);
            setText(null);
            commit((typed ?? twips ?? 0) + step);
          }
        }}
      />
    </span>
  );
}

// ---------- Layout (pictures and text boxes, 33.4) ----------

/** EMU per twip. */
const EMU_PER_TWIP = 635;

const HORIZONTAL_FROM = [
  ["margin", "Margin"],
  ["page", "Page"],
  ["column", "Column"],
  ["character", "Character"],
  ["leftMargin", "Left Margin"],
  ["rightMargin", "Right Margin"],
  ["insideMargin", "Inside Margin"],
  ["outsideMargin", "Outside Margin"],
] as const satisfies readonly (readonly [string, ToolbarMessage])[];

const VERTICAL_FROM = [
  ["margin", "Margin"],
  ["page", "Page"],
  ["paragraph", "Paragraph"],
  ["line", "Line"],
  ["topMargin", "Top Margin"],
  ["bottomMargin", "Bottom Margin"],
  ["insideMargin", "Inside Margin"],
  ["outsideMargin", "Outside Margin"],
] as const satisfies readonly (readonly [string, ToolbarMessage])[];

const HORIZONTAL_ALIGN = [
  ["left", "Left"],
  ["center", "Centered"],
  ["right", "Right"],
  ["inside", "Inside"],
  ["outside", "Outside"],
] as const satisfies readonly (readonly [string, ToolbarMessage])[];

const VERTICAL_ALIGN = [
  ["top", "Top"],
  ["center", "Centered"],
  ["bottom", "Bottom"],
  ["inside", "Inside"],
  ["outside", "Outside"],
] as const satisfies readonly (readonly [string, ToolbarMessage])[];

const WRAP_STYLES = [
  ["inline", "In line with text"],
  ["square", "Square"],
  ["tight", "Tight"],
  ["through", "Through"],
  ["topAndBottom", "Top and bottom"],
  ["behind", "Behind text"],
  ["inFront", "In front of text"],
] as const satisfies readonly (readonly [ObjectWrap, ToolbarMessage])[];

const WRAP_SIDES = [
  ["bothSides", "Both sides"],
  ["left", "Left only"],
  ["right", "Right only"],
  ["largest", "Largest only"],
] as const satisfies readonly (readonly [string, ToolbarMessage])[];

const DISTANCES = [
  ["top", "Top"],
  ["bottom", "Bottom"],
  ["left", "Left"],
  ["right", "Right"],
] as const satisfies readonly (readonly ["top" | "bottom" | "left" | "right", ToolbarMessage])[];

/** The Size tab's fields (their names, for the toolbar's messages). */
const SIZE_FIELDS = [
  ["height", "Height"],
  ["width", "Width"],
  ["rotation", "Rotation"],
  ["scaleHeight", "Scale height (%)"],
  ["scaleWidth", "Scale width (%)"],
] as const;

/** The Size tab's options. */
const SIZE_OPTIONS = [["locked", "Lock aspect ratio"]] as const satisfies readonly (readonly [
  string,
  ToolbarMessage,
])[];

/** The Position tab's options. */
const OPTIONS = [
  ["moves", "Move object with text"],
  ["overlap", "Allow overlap"],
  ["cell", "Layout in table cell"],
] as const satisfies readonly (readonly [string, ToolbarMessage])[];

/** The two axes' names, as the dialog shows them. */
const AXES = {
  horizontal: { label: "Horizontal" },
  vertical: { label: "Vertical" },
} as const satisfies Record<string, { label: ToolbarMessage }>;

type AxisForm = { mode: "align" | "offset"; align: string; offset: string; from: string };

/** An axis of a float as the dialog edits it. */
function axisForm(
  axis: ObjectAxis | undefined,
  start: string,
  from: string,
  unit: LengthUnit,
): AxisForm {
  const offset = typeof axis?.offset === "number" ? axis.offset : 0;
  return {
    mode: typeof axis?.offset === "number" || !axis ? "offset" : "align",
    align: axis?.align ?? start,
    offset: formatLength(Math.round(offset / EMU_PER_TWIP), unit),
    from: axis?.relativeTo ?? from,
  };
}

/**
 * Word's Layout dialog for the selected picture or text box (More Layout Options…): Position
 * (horizontal and vertical alignment or absolute position and what they are from, move with
 * text, allow overlap, layout in table cell) and Text Wrapping (the style, the sides, the
 * distance from text). OK sets them in one undo step (`setObjectFloat`).
 * @internal
 */
export function LayoutDialog({
  editor,
  unit,
  initialTab = "position",
  onClose,
}: {
  editor: Editor;
  unit: LengthUnit;
  initialTab?: "position" | "wrapping" | "size";
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const [object] = useState(() => selectedObject(editor.state));
  const float = (object?.node.attrs.float ?? null) as ObjectFloat | null;
  const [tab, setTab] = useState<string>(initialTab);
  const [wrap, setWrap] = useState<ObjectWrap>(float?.wrap ?? "inline");
  const [side, setSide] = useState<string>(float?.side ?? "bothSides");
  const [horizontal, setHorizontal] = useState<AxisForm>(() =>
    axisForm(float?.horizontal, "left", "column", unit),
  );
  const [vertical, setVertical] = useState<AxisForm>(() =>
    axisForm(float?.vertical, "top", "paragraph", unit),
  );
  const [distance, setDistance] = useState<Record<string, string>>(() =>
    Object.fromEntries(
      DISTANCES.map(([key]) => [
        key,
        formatLength(
          Math.round(
            (float?.distance?.[key] ?? (key === "left" || key === "right" ? 114_300 : 0)) /
              EMU_PER_TWIP,
          ),
          unit,
        ),
      ]),
    ),
  );
  // What the dialog opened with: a value whose text is unchanged is written back as it was (its
  // text rounds it to the unit's hundredths).
  const [opened] = useState(() => ({ horizontal, vertical, distance }));
  const [overlap, setOverlap] = useState(float?.allowOverlap ?? true);
  const [inCell, setInCell] = useState(float?.layoutInCell ?? true);
  const [error, setError] = useState<ToolbarMessage | null>(null);
  // Size (33.5): height and width, their scale from the size it had, the ratio kept, rotation.
  const picture = object?.node.type.name === "picture";
  const [size] = useState(() => ({
    width: Number(object?.node.attrs.width ?? 0),
    height: Number(object?.node.attrs.height ?? 0),
    rotation: Number(object?.node.attrs.rotation ?? 0),
  }));
  const asText = (emu: number) => formatLength(Math.round(emu / EMU_PER_TWIP), unit);
  const [height, setHeight] = useState(() => asText(size.height));
  const [width, setWidth] = useState(() => asText(size.width));
  const [scaleH, setScaleH] = useState("100");
  const [scaleW, setScaleW] = useState("100");
  const [locked, setLocked] = useState(picture);
  const [rotation, setRotation] = useState(() => String(Math.round(size.rotation / 600) / 100));
  /** One side's new length (EMU) or scale (%): the other follows while the ratio is kept. */
  const resize = (side: "height" | "width", emu: number | null, keep = locked) => {
    if (emu === null || emu <= 0 || size.height <= 0 || size.width <= 0) return;
    const scale = emu / (side === "height" ? size.height : size.width);
    const pct = String(Math.round(scale * 100));
    if (side === "height") setScaleH(pct);
    else setScaleW(pct);
    if (!keep) return;
    if (side === "height") {
      setWidth(asText(size.width * scale));
      setScaleW(pct);
    } else {
      setHeight(asText(size.height * scale));
      setScaleH(pct);
    }
  };
  const first = useRef<HTMLButtonElement>(null);
  useEffect(() => first.current?.focus(), []);
  const floating = wrap !== "inline";
  const moves = vertical.from === "paragraph" || vertical.from === "line";

  const apply = (event: FormEvent) => {
    event.preventDefault();
    if (!object) return onClose(false);
    // The size: as it was while its text is unchanged (no rounding through the unit).
    const length = (text: string, was: string, own: number, field: ToolbarMessage) => {
      if (text === was) return own;
      const twips = parseLength(text, unit);
      if (twips === null || twips <= 0 || twips > 31_680) {
        setTab("size");
        setError(field);
        return null;
      }
      return twips * EMU_PER_TWIP;
    };
    const newHeight = length(height, asText(size.height), size.height, "Height");
    const newWidth = length(width, asText(size.width), size.width, "Width");
    if (newHeight === null || newWidth === null) return;
    const degrees = Number(rotation.replace(",", "."));
    if (picture && !Number.isFinite(degrees)) {
      setTab("size");
      return setError("Rotation");
    }
    const sized = {
      width: Math.round(newWidth),
      height: Math.round(newHeight),
      // A turn the same as it was (360 for 0) changes nothing.
      ...(picture &&
      ((Math.round(degrees * 60_000) % 21_600_000) + 21_600_000) % 21_600_000 !== size.rotation
        ? { rotation: Math.round(degrees * 60_000) }
        : {}),
    };
    if (!floating)
      return onClose(
        editor.run(named("Layout", setObjectFloat(object.pos, null, sized), { repeat: false })),
      );
    const axis = (
      form: AxisForm,
      field: ToolbarMessage,
      was: AxisForm,
      own: ObjectAxis | undefined,
    ): ObjectAxis | null => {
      if (form.mode === "align") return { relativeTo: form.from, align: form.align };
      if (form.offset === was.offset && was.mode === "offset" && typeof own?.offset === "number")
        return { relativeTo: form.from, offset: own.offset };
      const twips = parseLength(form.offset, unit);
      if (twips === null || Math.abs(twips) > 31_680) {
        setError(field);
        return null;
      }
      return { relativeTo: form.from, offset: twips * EMU_PER_TWIP };
    };
    const h = axis(horizontal, AXES.horizontal.label, opened.horizontal, float?.horizontal);
    const v = axis(vertical, AXES.vertical.label, opened.vertical, float?.vertical);
    if (!h || !v) return setTab("position");
    const gaps: Record<string, number> = {};
    const sideWise = wrap === "tight" || wrap === "through";
    const shut = (key: string) =>
      wrap === "behind" ||
      wrap === "inFront" ||
      (sideWise && (key === "top" || key === "bottom")) ||
      (wrap === "topAndBottom" && (key === "left" || key === "right"));
    for (const [key, label] of DISTANCES) {
      // Unchanged, or not editable for this wrapping: as it was (Word's default for a new float).
      if (distance[key] === opened.distance[key] || shut(key)) {
        gaps[key] = float?.distance?.[key] ?? (key === "left" || key === "right" ? 114_300 : 0);
        continue;
      }
      const twips = parseLength(distance[key] ?? "", unit);
      if (twips === null || twips < 0 || twips > 31_680) {
        setTab("wrapping");
        return setError(label);
      }
      gaps[key] = twips * EMU_PER_TWIP;
    }
    onClose(
      editor.run(
        named(
          "Layout",
          setObjectFloat(
            object.pos,
            {
              horizontal: h,
              vertical: v,
              wrap,
              side: side as NonNullable<ObjectFloat["side"]>,
              distance: gaps,
              allowOverlap: overlap,
              layoutInCell: inCell,
            },
            sized,
          ),
          { repeat: false },
        ),
      ),
    );
  };

  const axisFields = (
    key: "horizontal" | "vertical",
    form: AxisForm,
    set: (form: AxisForm) => void,
  ) => {
    const aligns = key === "horizontal" ? HORIZONTAL_ALIGN : VERTICAL_ALIGN;
    // Word aligns vertically against the margins or the page, not a paragraph or a line.
    const froms =
      key === "horizontal"
        ? HORIZONTAL_FROM
        : form.mode === "align"
          ? VERTICAL_FROM.filter(([value]) => value !== "paragraph" && value !== "line")
          : VERTICAL_FROM;
    const label: ToolbarMessage = AXES[key].label;
    const fromSelect = (mode: AxisForm["mode"], text: string) => (
      <Field id={`${id}-${key}-${mode}-from`} label={text}>
        <select
          id={`${id}-${key}-${mode}-from`}
          value={form.from}
          disabled={form.mode !== mode}
          onChange={(e) => set({ ...form, from: e.target.value })}
        >
          {froms.map(([value, name]) => (
            <option key={value} value={value}>
              {t(name)}
            </option>
          ))}
        </select>
      </Field>
    );
    return (
      <fieldset className="foli-dialog-section" disabled={!floating}>
        <legend>{t(label)}</legend>
        <div className="foli-setup-field foli-setup-check">
          <input
            id={`${id}-${key}-align`}
            type="radio"
            name={`${id}-${key}`}
            checked={form.mode === "align"}
            onChange={() =>
              set({
                ...form,
                mode: "align",
                // A paragraph or line cannot align: against the margin then.
                from: form.from === "paragraph" || form.from === "line" ? "margin" : form.from,
              })
            }
          />
          <label htmlFor={`${id}-${key}-align`}>{t("Alignment")}</label>
        </div>
        <Field id={`${id}-${key}-align-value`} label={t("Aligned")}>
          <select
            id={`${id}-${key}-align-value`}
            value={form.align}
            disabled={form.mode !== "align"}
            onChange={(e) => set({ ...form, align: e.target.value })}
          >
            {aligns.map(([value, name]) => (
              <option key={value} value={value}>
                {t(name)}
              </option>
            ))}
          </select>
        </Field>
        {fromSelect("align", t("Relative to"))}
        <div className="foli-setup-field foli-setup-check">
          <input
            id={`${id}-${key}-offset`}
            type="radio"
            name={`${id}-${key}`}
            checked={form.mode === "offset"}
            onChange={() => set({ ...form, mode: "offset" })}
          />
          <label htmlFor={`${id}-${key}-offset`}>{t("Absolute position")}</label>
        </div>
        <Field id={`${id}-${key}-offset-value`} label={t("Position")}>
          <input
            id={`${id}-${key}-offset-value`}
            type="text"
            inputMode="decimal"
            value={form.offset}
            disabled={form.mode !== "offset"}
            aria-invalid={error === label || undefined}
            aria-describedby={error === label ? `${id}-error` : undefined}
            onChange={(e) => {
              set({ ...form, offset: e.target.value });
              setError(null);
            }}
          />
        </Field>
        {fromSelect("offset", key === "horizontal" ? t("To the right of") : t("Below"))}
      </fieldset>
    );
  };

  const check = (
    key: string,
    label: ToolbarMessage,
    value: boolean,
    set: (value: boolean) => void,
    off = false,
  ) => (
    <div className="foli-setup-field foli-setup-check">
      <input
        id={`${id}-${key}`}
        type="checkbox"
        disabled={off}
        checked={value}
        onChange={(e) => set(e.target.checked)}
      />
      <label htmlFor={`${id}-${key}`}>{t(label)}</label>
    </div>
  );

  const sides = wrap === "square" || wrap === "tight" || wrap === "through";
  const position = (
    <>
      {axisFields("horizontal", horizontal, setHorizontal)}
      {axisFields("vertical", vertical, setVertical)}
      <fieldset className="foli-dialog-section" disabled={!floating}>
        <legend>{t("Options")}</legend>
        {check(
          ...OPTIONS[0],
          moves,
          (on) => {
            // Where it is drawn stays: its offset from the paragraph or from the page.
            const at = object ? editor.storyView?.objectPlacement?.(object.pos) : null;
            // A typed offset stays as typed; only what the dialog opened with is converted.
            const typed = vertical.offset !== opened.vertical.offset;
            const px = at && !typed ? (on ? at.top - at.paragraphTop : at.top) : null;
            setVertical({
              ...vertical,
              from: on ? "paragraph" : "page",
              ...(px === null
                ? {}
                : { offset: formatLength(Math.round((px * 9525) / EMU_PER_TWIP), unit) }),
            });
          },
          vertical.mode === "align",
        )}
        {check(...OPTIONS[1], overlap, setOverlap)}
        {check(...OPTIONS[2], inCell, setInCell)}
      </fieldset>
    </>
  );
  const lengthField = (
    key: string,
    label: ToolbarMessage,
    value: string,
    set: (text: string) => void,
    after: (text: string) => void,
    disabled = false,
  ) => (
    <Field key={key} id={`${id}-${key}`} label={t(label)}>
      <input
        id={`${id}-${key}`}
        type="text"
        inputMode="decimal"
        value={value}
        disabled={disabled}
        aria-invalid={error === label || undefined}
        aria-describedby={error === label ? `${id}-error` : undefined}
        onChange={(e) => {
          set(e.target.value);
          setError(null);
          after(e.target.value);
        }}
      />
    </Field>
  );
  const fromScale = (text: string) => {
    const n = Number(text.replace(",", ".").replace("%", ""));
    return Number.isFinite(n) && n > 0 ? n / 100 : null;
  };
  const sizing = (
    <>
      <fieldset className="foli-dialog-section">
        <legend>{t("Size")}</legend>
        {lengthField(...SIZE_FIELDS[0], height, setHeight, (text) =>
          resize("height", (parseLength(text, unit) ?? 0) * EMU_PER_TWIP || null),
        )}
        {lengthField(...SIZE_FIELDS[1], width, setWidth, (text) =>
          resize("width", (parseLength(text, unit) ?? 0) * EMU_PER_TWIP || null),
        )}
        {lengthField(...SIZE_FIELDS[2], rotation, setRotation, () => {}, !picture)}
      </fieldset>
      <fieldset className="foli-dialog-section">
        <legend>{t("Scale")}</legend>
        {lengthField(...SIZE_FIELDS[3], scaleH, setScaleH, (text) => {
          const scale = fromScale(text);
          if (scale === null) return;
          setHeight(asText(size.height * scale));
          if (locked) {
            setWidth(asText(size.width * scale));
            setScaleW(text);
          }
        })}
        {lengthField(...SIZE_FIELDS[4], scaleW, setScaleW, (text) => {
          const scale = fromScale(text);
          if (scale === null) return;
          setWidth(asText(size.width * scale));
          if (locked) {
            setHeight(asText(size.height * scale));
            setScaleH(text);
          }
        })}
        {check(...SIZE_OPTIONS[0], locked, setLocked)}
      </fieldset>
    </>
  );
  const wrapping = (
    <>
      <fieldset className="foli-dialog-section">
        <legend>{t("Wrapping style")}</legend>
        {WRAP_STYLES.map(([value, label]) => (
          <div key={value} className="foli-setup-field foli-setup-check">
            <input
              id={`${id}-wrap-${value}`}
              type="radio"
              name={`${id}-wrap`}
              checked={wrap === value}
              onChange={() => setWrap(value)}
            />
            <label htmlFor={`${id}-wrap-${value}`}>{t(label)}</label>
          </div>
        ))}
      </fieldset>
      <fieldset className="foli-dialog-section" disabled={!sides}>
        <legend>{t("Wrap text")}</legend>
        {WRAP_SIDES.map(([value, label]) => (
          <div key={value} className="foli-setup-field foli-setup-check">
            <input
              id={`${id}-side-${value}`}
              type="radio"
              name={`${id}-side`}
              checked={side === value}
              onChange={() => setSide(value)}
            />
            <label htmlFor={`${id}-side-${value}`}>{t(label)}</label>
          </div>
        ))}
      </fieldset>
      <fieldset
        className="foli-dialog-section"
        disabled={!floating || wrap === "behind" || wrap === "inFront"}
      >
        <legend>{t("Distance from text")}</legend>
        {DISTANCES.map(([key, label]) => (
          <Field key={key} id={`${id}-distance-${key}`} label={t(label)}>
            <input
              id={`${id}-distance-${key}`}
              type="text"
              inputMode="decimal"
              // As Word's: square all four, tight and through the sides, top and bottom those.
              disabled={
                ((wrap === "tight" || wrap === "through") && (key === "top" || key === "bottom")) ||
                (wrap === "topAndBottom" && (key === "left" || key === "right"))
              }
              value={distance[key] ?? ""}
              aria-invalid={error === label || undefined}
              aria-describedby={error === label ? `${id}-error` : undefined}
              onChange={(e) => {
                setDistance({ ...distance, [key]: e.target.value });
                setError(null);
              }}
            />
          </Field>
        ))}
      </fieldset>
    </>
  );
  return (
    <div
      role="dialog"
      aria-label={t("Layout")}
      className="foli-link-dialog foli-word-dialog foli-layout-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <Tabs
          id={id}
          tabs={[
            { key: "position", label: t("Position"), content: position },
            { key: "wrapping", label: t("Text Wrapping"), content: wrapping },
            { key: "size", label: t("Size"), content: sizing },
          ]}
          selected={tab}
          onSelect={setTab}
        />
        <div className="foli-dialog-buttons">
          <button ref={first} type="submit">
            {t("OK")}
          </button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {t("Check this value: {field}.", { field: t(error) })}
          </p>
        )}
      </form>
    </div>
  );
}

/**
 * The selected picture's or text box's height or width in the ribbon (Picture Format and Shape
 * Format ▸ Size, 33.6): Enter sets it, a picture keeping its ratio as Word's locked one; arrows
 * step it a tenth of an inch.
 * @internal
 */
export function ObjectSizeBox({
  editor,
  side,
  ...props
}: ToolbarCustomProps & { side: "height" | "width"; label: ToolbarMessage }) {
  const size = useEditorState(
    (state) => {
      const object = selectedObject(state);
      return object
        ? {
            pos: object.pos,
            picture: object.node.type.name === "picture",
            width: Number(object.node.attrs.width),
            height: Number(object.node.attrs.height),
          }
        : null;
    },
    {
      editor,
      isEqual: (a, b) =>
        a === b || (!!a && !!b && a.pos === b.pos && a.width === b.width && a.height === b.height),
    },
  );
  return (
    <LengthBox
      {...props}
      className={`foli-toolbar-object-${side}-box`}
      off={!size?.width || !size.height}
      twips={size && Math.round(size[side] / EMU_PER_TWIP)}
      step={(twips, by) => (twips === null ? null : twips + by)}
      onCommit={(twips) => {
        if (!size) return;
        const value = twips * EMU_PER_TWIP;
        const other = side === "height" ? "width" : "height";
        const scaled = size.picture ? Math.round((size[other] * value) / size[side]) : size[other];
        editor.run(
          named(
            "Size",
            setObjectSize(
              size.pos,
              side === "width" ? value : Math.max(1, scaled),
              side === "height" ? value : Math.max(1, scaled),
            ),
            { repeat: false },
          ),
        );
      }}
    />
  );
}

/**
 * A length in the ribbon, typed in the toolbar's unit: Enter sets it, Escape and leaving put it back, the
 * arrow keys step it a tenth of an inch.
 * @internal
 */
export function LengthBox({
  disabled,
  tabIndex,
  ref,
  onFocus,
  label,
  className,
  off: none,
  about,
  twips: now,
  step,
  onCommit,
}: Omit<ToolbarCustomProps, "editor"> & {
  label: ToolbarMessage;
  className: string;
  /** There is nothing it is about. */
  off: boolean;
  /** What it is about: what was typed goes when this changes. */
  about?: number;
  /** What it shows; null: blank. */
  twips: number | null;
  /** The length an arrow key goes to from the one shown or typed; null: nowhere. */
  step: (twips: number | null, by: number) => number | null;
  onCommit: (twips: number) => void;
}) {
  const t = useT();
  const unit = useContext(UnitContext);
  const shown = now === null ? "" : formatLength(now, unit);
  const [typed, setTyped] = useState<{ text: string; about: number | undefined } | null>(null);
  const text = typed && typed.about === about ? typed.text : null;
  const setText = (text: string | null) => setTyped(text === null ? null : { text, about });
  const commit = (twips: number) => onCommit(Math.max(1, Math.min(31_680, twips)));
  const set = () => {
    if (text === null) return;
    const twips = parseLength(text, unit);
    setText(null);
    // The value shown, typed again: nothing changes (no rounding through the unit).
    if (text.trim() === shown) return;
    if (twips !== null && twips > 0) commit(twips);
  };
  const off = disabled || none;
  return (
    <span className={`foli-toolbar-box ${className}`}>
      <span className="foli-toolbar-box-label" aria-hidden="true">
        {t(label)}
      </span>
      <input
        ref={ref}
        type="text"
        role="spinbutton"
        inputMode="decimal"
        tabIndex={tabIndex}
        aria-label={t(label)}
        aria-valuetext={shown}
        aria-disabled={off || undefined}
        readOnly={off}
        value={text ?? shown}
        onFocus={onFocus}
        onChange={(event) => setText(event.target.value)}
        onBlur={() => setText(null)}
        onKeyDown={(event) => {
          if (off) return;
          if (["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key))
            event.stopPropagation();
          if (event.key === "Enter") {
            event.preventDefault();
            set();
          } else if (event.key === "Escape") setText(null);
          else if (event.key === "ArrowUp" || event.key === "ArrowDown") {
            const twips = text === null ? null : parseLength(text, unit);
            const next = step(twips ?? now, event.key === "ArrowUp" ? 144 : -144);
            if (next === null) return;
            event.preventDefault();
            setText(null);
            commit(next);
          }
        }}
      />
    </span>
  );
}

/** `a` before `b` in `lang`'s order; English's for a tag the platform refuses (an app's own). */
function collate(a: string, b: string, lang: string | undefined): number {
  try {
    return a.localeCompare(b, lang);
  } catch {
    return a.localeCompare(b, "en");
  }
}

/**
 * Word's Language dialog (Review ▸ Language ▸ Set Proofing Language, 38.2): the language the
 * selected text is marked as, and Do not check spelling or grammar. OK sets what changed in one
 * undo step. Word's Detect language automatically and Set As Default are not offered.
 * @internal
 */
export function LanguageDialog({
  editor,
  onClose,
}: {
  editor: Editor;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const lang = useLang();
  const id = useId();
  const [current] = useState(() => shownLanguage(languageAt(editor.state)));
  const [checked] = useState(() => noProofAt(editor.state));
  const [language, setChosen] = useState(current ?? "");
  const [noProof, setNoProofValue] = useState(checked);
  const list = useRef<HTMLSelectElement>(null);
  useEffect(() => list.current?.focus(), []);
  // By name, as Word lists them; the selection's own language among them.
  const tags = [...new Set([...LANGUAGES, ...(current ? [current] : [])])]
    .map((tag) => [tag, languageName(tag, lang ?? "en")] as const)
    .sort((a, b) => collate(a[1], b[1], lang));
  const apply = (event?: FormEvent) => {
    event?.preventDefault();
    const commands: Command[] = [];
    if (language && language !== current) commands.push(setLanguage(language));
    if (noProof !== null && noProof !== checked) commands.push(setNoProof(noProof));
    onClose(commands.length > 0 && editor.run(named("Language", chainCommands(commands))));
  };
  return (
    <div
      role="dialog"
      aria-label={t("Language")}
      className="foli-link-dialog foli-word-dialog foli-language-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <div className="foli-dialog-panel">
          <Field id={`${id}-language`} label={t("Mark selected text as:")}>
            <select
              ref={list}
              id={`${id}-language`}
              size={10}
              value={language}
              onChange={(event) => setChosen(event.target.value)}
              onDoubleClick={() => apply()}
              onKeyDown={(event) => {
                // As Word's list: Enter is OK.
                if (event.key !== "Enter") return;
                event.preventDefault();
                apply();
              }}
            >
              {tags.map(([tag, name]) => (
                <option key={tag} value={tag}>
                  {name}
                </option>
              ))}
            </select>
          </Field>
          <TriCheck
            id={`${id}-no-proof`}
            label={t("Do not check spelling or grammar")}
            value={noProof}
            onChange={setNoProofValue}
          />
        </div>
        <div className="foli-dialog-buttons">
          <button type="submit">{t("OK")}</button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
      </form>
    </div>
  );
}
