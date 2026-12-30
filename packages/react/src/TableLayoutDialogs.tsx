/**
 * The dialogs of Table Layout's commands (Phase 53): Sort, Convert Text to Table and Table to
 * Text, Split Cells, Insert and Delete Cells, Formula. Each acts on the selection as it is when OK is
 * pressed, read again after every change while it is open; the toolbar closes it when the selection
 * is no longer the one it was opened on. What cannot be done is said, never tried in silence.
 */
import {
  CellSelection,
  type CellsRefused,
  type Command,
  type ConvertRefused,
  deleteCells,
  deleteColumns,
  deleteRows,
  type Editor,
  type EditorState,
  FORMULA_FUNCTIONS,
  type FormulaProblem,
  formulaAt,
  formulaResult,
  insertCells,
  insertColumn,
  insertFormula,
  insertRow,
  languageAt,
  named,
  proposedFormula,
  type SortKey,
  type SortRefused,
  type SortType,
  sort,
  sortTarget,
  splitCells,
  splitCellsRefused,
  tableToText,
  tableToTextRefused,
  textToTable,
  textToTablePlan,
} from "@folijs/core";
import { numberStyle } from "@folijs/core/internal";
import { type FormEvent, type ReactNode, useEffect, useId, useRef, useState } from "react";
import { columnAfter } from "./followcells.js";
import { type ToolbarMessage, useT } from "./messages.js";
import { Field } from "./WordDialogs.js";

const tr = (message: string) => message as ToolbarMessage;

/** What a dialog here is opened by. @internal */
export type TableLayoutDialogName =
  | "sort"
  | "textToTable"
  | "tableToText"
  | "splitCells"
  | "insertCells"
  | "deleteCells"
  | "formula";

interface DialogProps {
  editor: Editor;
  onClose: (applied: boolean) => void;
}

type Refused = SortRefused | ConvertRefused | CellsRefused;
/** Why a command cannot be done here, by what core says of it. */
const REASONS: Readonly<Record<Refused, ToolbarMessage>> = {
  tracking: tr("This does not change while changes are tracked."),
  changes: tr("Accept or reject the tracked changes here first."),
  merged: tr("Merged cells are in the way."),
  range: tr("A comment, bookmark or field goes from one part into the next."),
  control: tr("A content control holds part of it."),
  section: tr("A section ends in the selection."),
  break: tr("A page or column break is in the selection."),
  table: tr("A table is in the selection."),
  columns: tr("A table has 1 to 63 columns."),
  rows: tr("Merged cells split only into as many rows as they cover, or a part of them."),
  size: tr("This is too long for one change while others edit the document: do a part at a time."),
  nothing: tr("There is nothing here to do this with."),
};

/** The dialog's frame: its form, OK (not when `refused`, which it says) and Cancel; Escape cancels. */
function Frame({
  label,
  name,
  refused,
  describedBy,
  onSubmit,
  onClose,
  children,
}: {
  label: string;
  name: string;
  refused: string | null;
  /** The id of what says why it is refused, for a field that names it too. */
  describedBy?: string;
  onSubmit: () => void;
  onClose: (applied: boolean) => void;
  children: ReactNode;
}) {
  const t = useT();
  const own = useId();
  const id = describedBy ?? `${own}-refused`;
  const form = useRef<HTMLFormElement>(null);
  useEffect(() => {
    form.current
      ?.querySelector<HTMLElement>("input:checked:enabled, input:enabled, select:enabled, button")
      ?.focus();
  }, []);
  return (
    <div
      role="dialog"
      aria-label={label}
      aria-describedby={refused ? id : undefined}
      className={`foli-link-dialog foli-word-dialog foli-${name}-dialog`}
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
          if (!refused) onSubmit();
        }}
      >
        {children}
        {refused && (
          <p id={id} className="foli-link-error" role="alert">
            {refused}
          </p>
        )}
        <div className="foli-dialog-buttons">
          <button type="submit" aria-disabled={refused ? true : undefined}>
            {t("OK")}
          </button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
      </form>
    </div>
  );
}

function Radio({
  id,
  name,
  label,
  checked,
  disabled,
  onChange,
}: {
  id: string;
  name: string;
  label: string;
  checked: boolean;
  disabled?: boolean;
  onChange: () => void;
}) {
  return (
    <div className="foli-setup-field foli-setup-check">
      <input
        id={id}
        type="radio"
        name={name}
        checked={checked}
        disabled={disabled}
        onChange={onChange}
      />
      <label htmlFor={id}>{label}</label>
    </div>
  );
}

const SEPARATORS = [
  ["\t", "Tabs"],
  ["\n", "Paragraph marks"],
  [",", "Commas"],
  [";", "Semicolons"],
] as const;

/** What parts the text: one of Word's, or a character of one's own (an empty box: none yet). */
function SeparatorField({
  value,
  paragraphs = true,
  onChange,
}: {
  value: string;
  paragraphs?: boolean;
  onChange: (separator: string) => void;
}) {
  const t = useT();
  const id = useId();
  const known = SEPARATORS.some(([separator]) => separator === value);
  const [other, setOther] = useState(known ? "" : value);
  const [own, setOwn] = useState(!known);
  return (
    <fieldset className="foli-dialog-section">
      <legend>{t("Separate text at")}</legend>
      {SEPARATORS.filter(([separator]) => paragraphs || separator !== "\n").map(
        ([separator, label], i) => (
          <Radio
            key={label}
            id={`${id}-${i}`}
            name={id}
            label={t(label)}
            checked={!own && value === separator}
            onChange={() => {
              setOwn(false);
              onChange(separator);
            }}
          />
        ),
      )}
      <Radio
        id={`${id}-other`}
        name={id}
        label={t("Other")}
        checked={own}
        onChange={() => {
          setOwn(true);
          onChange(other);
        }}
      />
      <input
        type="text"
        aria-label={t("Other separator")}
        size={2}
        value={other}
        onChange={(event) => {
          // One character, as Word's box takes.
          const next = [...event.target.value].at(-1) ?? "";
          setOther(next);
          setOwn(true);
          onChange(next);
        }}
      />
    </fieldset>
  );
}

const TYPES = [
  ["text", "Text"],
  ["number", "Number"],
  ["date", "Date"],
] as const satisfies readonly (readonly [SortType, string])[];

/** Word's Sort (53.2): up to three keys, a header row, for table rows or paragraphs. @internal */
export function SortDialog({ editor, onClose }: DialogProps) {
  const t = useT();
  const id = useId();
  const [separator, setSeparator] = useState("\t");
  const target = sortTarget(editor.state, separator || "\t");
  const found = "refused" in target ? null : target;
  const [header, setHeader] = useState<boolean | null>(null);
  // `type`: null is what the field looks like.
  const [keys, setKeys] = useState<
    readonly { field: number | null; type: SortType | null; descending: boolean }[]
  >([
    { field: 0, type: null, descending: false },
    { field: null, type: null, descending: false },
    { field: null, type: null, descending: false },
  ]);
  // The columns chosen are followed through what others do to the table; one that goes closes it.
  const headed = header ?? found?.header ?? false;
  const latest = useRef({ keys, headed, onClose });
  latest.current = { keys, headed, onClose };
  useEffect(() => {
    let was = editor.state;
    return editor.subscribe((state, transactions) => {
      const before = was;
      was = state;
      if (!transactions.some((tr) => tr.docChanged)) return;
      const next = latest.current.keys.map((key) =>
        key.field === null
          ? { key, field: null }
          : { key, field: columnAfter(before, key.field, latest.current.headed, transactions) },
      );
      if (next.some(({ key, field }) => field !== key.field && field === null))
        latest.current.onClose(false);
      else {
        const moved = next.map(({ key, field }) => ({ ...key, field }));
        latest.current.keys = moved;
        setKeys(moved);
      }
    });
  }, [editor]);
  const fieldName = (i: number) => {
    const own = headed ? found?.fields[i] : "";
    if (own) return own;
    if (found?.of === "rows") return t("Column {number}", { number: i + 1 });
    return found && found.fields.length > 1
      ? t("Field {number}", { number: i + 1 })
      : t("Paragraphs");
  };
  const typeOf = (key: (typeof keys)[number]) => key.type ?? found?.types[key.field ?? 0] ?? "text";
  const apply = () => {
    const chosen = keys.flatMap((key): SortKey[] =>
      key.field === null
        ? []
        : [{ field: key.field, type: typeOf(key), descending: key.descending }],
    );
    onClose(
      editor.run(
        named("Sort", sort({ keys: chosen, header: headed, separator: separator || "\t" })),
      ),
    );
  };
  return (
    <Frame
      name="sort"
      label={t("Sort")}
      refused={"refused" in target ? t(REASONS[target.refused]) : null}
      onSubmit={apply}
      onClose={onClose}
    >
      {found &&
        keys.map((key, k) => {
          const set = (next: Partial<typeof key>) =>
            setKeys(keys.map((one, i) => (i === k ? { ...one, ...next } : one)));
          const legend = k === 0 ? t("Sort by") : t("Then by");
          return (
            // biome-ignore lint/suspicious/noArrayIndexKey: the keys' places are fixed.
            <fieldset key={k} className="foli-dialog-section foli-sort-key">
              <legend>{legend}</legend>
              <select
                aria-label={legend}
                value={key.field ?? ""}
                onChange={(event) =>
                  set({
                    field: event.target.value === "" ? null : Number(event.target.value),
                    type: null,
                  })
                }
              >
                {k > 0 && <option value="">{t("(none)")}</option>}
                {found.fields.map((_, i) => (
                  // biome-ignore lint/suspicious/noArrayIndexKey: a column is its place.
                  <option key={i} value={i}>
                    {fieldName(i)}
                  </option>
                ))}
              </select>
              <select
                aria-label={t("Type")}
                value={typeOf(key)}
                disabled={key.field === null}
                onChange={(event) => set({ type: event.target.value as SortType })}
              >
                {TYPES.map(([type, label]) => (
                  <option key={type} value={type}>
                    {t(label)}
                  </option>
                ))}
              </select>
              <select
                aria-label={t("Order")}
                value={key.descending ? "down" : "up"}
                disabled={key.field === null}
                onChange={(event) => set({ descending: event.target.value === "down" })}
              >
                <option value="up">{t("Ascending")}</option>
                <option value="down">{t("Descending")}</option>
              </select>
            </fieldset>
          );
        })}
      {found && (
        <fieldset className="foli-dialog-section">
          <legend>{t("My list has")}</legend>
          <Radio
            id={`${id}-header`}
            name={`${id}-has`}
            label={t("Header row")}
            checked={headed}
            onChange={() => setHeader(true)}
          />
          <Radio
            id={`${id}-no-header`}
            name={`${id}-has`}
            label={t("No header row")}
            checked={!headed}
            onChange={() => setHeader(false)}
          />
        </fieldset>
      )}
      {found?.of === "paragraphs" && (
        <SeparatorField value={separator} paragraphs={false} onChange={setSeparator} />
      )}
    </Frame>
  );
}

/** A whole number typed: null for what is not one. */
const whole = (text: string) => (/^\d{1,4}$/.test(text.trim()) ? Number(text) : null);

/** Word's Convert Text to Table (53.3): the columns, and what parts them. @internal */
export function TextToTableDialog({ editor, onClose }: DialogProps) {
  const t = useT();
  const id = useId();
  // The guess is what it opens on: what others write meanwhile chooses no other.
  const [at, setSeparator] = useState(() => {
    const guess = textToTablePlan(editor.state);
    return "refused" in guess ? "\t" : guess.separator;
  });
  const [columns, setColumns] = useState<string | null>(null);
  const auto = at ? textToTablePlan(editor.state, { separator: at }) : null;
  const count = columns === null ? undefined : (whole(columns) ?? 0);
  const options = { separator: at, ...(count === undefined ? {} : { columns: count }) };
  const plan = at ? textToTablePlan(editor.state, options) : null;
  const refused = plan && "refused" in plan ? t(REASONS[plan.refused]) : null;
  return (
    <Frame
      name="text-to-table"
      label={t("Convert Text to Table")}
      refused={plan ? refused : t("Type the character the text is separated at.")}
      onSubmit={() => onClose(editor.run(named("Convert text to table", textToTable(options))))}
      onClose={onClose}
    >
      <fieldset className="foli-dialog-section">
        <legend>{t("Table size")}</legend>
        <Field id={`${id}-columns`} label={t("Number of columns")}>
          <input
            id={`${id}-columns`}
            type="number"
            min={1}
            max={63}
            value={columns ?? (!auto || "refused" in auto ? "" : String(auto.columns))}
            onChange={(event) => setColumns(event.target.value)}
          />
        </Field>
        <p className="foli-dialog-note" aria-live="polite">
          {t("Number of rows: {number}", {
            number: plan && !("refused" in plan) ? plan.rows : 0,
          })}
        </p>
      </fieldset>
      <SeparatorField
        value={at}
        onChange={(next) => {
          setSeparator(next);
          setColumns(null);
        }}
      />
    </Frame>
  );
}

/** Whether the selection's table has another in a cell. */
function holdsTable({ selection: { $from } }: EditorState): boolean {
  let depth = $from.depth;
  while (depth > 0 && $from.node(depth).type.name !== "table") depth--;
  let found = false;
  $from.node(depth).descendants((node) => {
    found ||= node.type.name === "table";
    return !found && !node.isTextblock;
  });
  return depth > 0 && found;
}

/** Word's Convert Table to Text (53.3). @internal */
export function TableToTextDialog({ editor, onClose }: DialogProps) {
  const t = useT();
  const id = useId();
  const [separator, setSeparator] = useState("\t");
  const [nested, setNested] = useState(false);
  const refused = tableToTextRefused(editor.state);
  return (
    <Frame
      name="table-to-text"
      label={t("Convert Table to Text")}
      refused={
        refused
          ? t(REASONS[refused])
          : separator
            ? null
            : t("Type the character the text is separated at.")
      }
      onSubmit={() =>
        onClose(editor.run(named("Convert table to text", tableToText({ separator, nested }))))
      }
      onClose={onClose}
    >
      <SeparatorField value={separator} onChange={setSeparator} />
      {holdsTable(editor.state) && (
        <div className="foli-setup-field foli-setup-check">
          <input
            id={`${id}-nested`}
            type="checkbox"
            checked={nested}
            onChange={(event) => setNested(event.target.checked)}
          />
          <label htmlFor={`${id}-nested`}>{t("Convert nested tables")}</label>
        </div>
      )}
    </Frame>
  );
}

/** Word's Split Cells (53.4). @internal */
export function SplitCellsDialog({ editor, onClose }: DialogProps) {
  const t = useT();
  const id = useId();
  const [columns, setColumns] = useState("2");
  const [rows, setRows] = useState("1");
  const { selection } = editor.state;
  const several = selection instanceof CellSelection && selection.anchor !== selection.head;
  const [merge, setMerge] = useState(true);
  const options = {
    columns: whole(columns) ?? 0,
    rows: whole(rows) ?? 0,
    merge: several && merge,
  };
  const refused = splitCellsRefused(editor.state, options);
  const nothing = options.columns === 1 && options.rows === 1 && !options.merge;
  return (
    <Frame
      name="split-cells"
      label={t("Split Cells")}
      refused={
        options.rows < 1 || options.rows > 1000
          ? t("Check this value: {field}.", { field: t("Number of rows") })
          : refused && t(REASONS[refused])
      }
      onSubmit={() => onClose(!nothing && editor.run(named("Split cells", splitCells(options))))}
      onClose={onClose}
    >
      <Field id={`${id}-columns`} label={t("Number of columns")}>
        <input
          id={`${id}-columns`}
          type="number"
          min={1}
          max={63}
          value={columns}
          onChange={(event) => setColumns(event.target.value)}
        />
      </Field>
      <Field id={`${id}-rows`} label={t("Number of rows")}>
        <input
          id={`${id}-rows`}
          type="number"
          min={1}
          value={rows}
          onChange={(event) => setRows(event.target.value)}
        />
      </Field>
      <div className="foli-setup-field foli-setup-check">
        <input
          id={`${id}-merge`}
          type="checkbox"
          checked={several && merge}
          disabled={!several}
          onChange={(event) => setMerge(event.target.checked)}
        />
        <label htmlFor={`${id}-merge`}>{t("Merge cells before split")}</label>
      </div>
    </Frame>
  );
}

const SHIFTS = {
  insertCells: [
    ["right", tr("Shift cells right"), insertCells("right"), tr("Insert cells")],
    ["down", tr("Shift cells down"), insertCells("down"), tr("Insert cells")],
    ["row", tr("Insert entire row"), insertRow(-1), tr("Insert row above")],
    ["column", tr("Insert entire column"), insertColumn(-1), tr("Insert column left")],
  ],
  deleteCells: [
    ["left", tr("Shift cells left"), deleteCells("left"), tr("Delete cells")],
    ["up", tr("Shift cells up"), deleteCells("up"), tr("Delete cells")],
    ["row", tr("Delete entire row"), deleteRows, tr("Delete rows")],
    ["column", tr("Delete entire column"), deleteColumns, tr("Delete columns")],
  ],
} as const satisfies Record<
  string,
  readonly (readonly [string, ToolbarMessage, Command, ToolbarMessage])[]
>;

/** Word's Insert Cells and Delete Cells (53.4): which way the others go. @internal */
export function ShiftCellsDialog({
  editor,
  of,
  onClose,
}: DialogProps & { of: keyof typeof SHIFTS }) {
  const t = useT();
  const id = useId();
  const choices = SHIFTS[of].map(([key, label, command, name]) => ({
    key,
    label,
    command,
    name,
    can: editor.can(command),
  }));
  const [picked, setPicked] = useState<string | null>(null);
  const choice = choices.find((c) => c.key === picked) ?? choices.find((c) => c.can);
  // Which shift is off is seen; why, said.
  const why = choices.slice(0, 2).some((c) => !c.can);
  return (
    <Frame
      name="shift-cells"
      label={of === "insertCells" ? t("Insert Cells") : t("Delete Cells")}
      refused={choice?.can ? null : t(REASONS.nothing)}
      onSubmit={() => choice && onClose(editor.run(named(choice.name, choice.command)))}
      onClose={onClose}
    >
      <fieldset className="foli-dialog-section">
        <legend>{of === "insertCells" ? t("Insert") : t("Delete")}</legend>
        {choices.map((c) => (
          <Radio
            key={c.key}
            id={`${id}-${c.key}`}
            name={id}
            label={t(c.label)}
            checked={choice?.key === c.key}
            disabled={!c.can}
            onChange={() => setPicked(c.key)}
          />
        ))}
      </fieldset>
      {why && (
        <p className="foli-dialog-note">
          {t("Cells do not shift while changes are tracked, or where merged cells are in the way.")}
        </p>
      )}
    </Frame>
  );
}

const PROBLEMS: Readonly<Record<FormulaProblem, ToolbarMessage>> = {
  syntax: tr("The formula is not complete, or has a part that is not known."),
  "zero-divide": tr("The formula divides by zero."),
  "no-cell": tr("The formula names a cell the table does not have."),
  "no-table": tr("The formula names cells, and the caret is not in a table."),
  circular: tr("The formula would count its own cell."),
  size: tr("The number is too large."),
};

/** Word's Formula (53.5): its text, its number format and the functions, its result as typed. @internal */
export function FormulaDialog({ editor, onClose }: DialogProps) {
  const t = useT();
  const id = useId();
  const [was] = useState(() => formulaAt(editor.state));
  const [formula, setFormula] = useState(() => was?.formula ?? proposedFormula(editor.state));
  const [format, setFormat] = useState(was?.format ?? "");
  const [tried, setTried] = useState(false);
  const field = useRef<HTMLInputElement>(null);
  const result = formulaResult(editor.state, formula, format);
  const { decimal, group } = numberStyle(languageAt(editor.state));
  const whole = `#${group === "\u00a0" ? " " : group}##0`;
  const formats = [whole, `${whole}${decimal}00`, "0", "0%", `0${decimal}00`, `0${decimal}00%`];
  const problem = "error" in result ? t(PROBLEMS[result.error]) : null;
  // "=MAX(100,200)": in English one number,.
  const joined = group === "," && /\([^()]*\d,\d{3}(?!\d)/.test(formula);
  const applies = editor.can(insertFormula("=0"));
  return (
    <Frame
      name="formula"
      label={t("Formula")}
      refused={applies ? (tried ? problem : null) : t(REASONS.nothing)}
      describedBy={`${id}-problem`}
      onSubmit={() => {
        if (problem) {
          setTried(true);
          field.current?.focus();
          return;
        }
        onClose(editor.run(named("Formula", insertFormula(formula, format))));
      }}
      onClose={onClose}
    >
      <Field id={`${id}-formula`} label={t("Formula")}>
        <input
          ref={field}
          id={`${id}-formula`}
          type="text"
          spellCheck={false}
          autoComplete="off"
          aria-invalid={(tried && problem !== null) || undefined}
          aria-describedby={tried && problem !== null ? `${id}-problem` : undefined}
          value={formula}
          onChange={(event) => {
            setFormula(event.target.value);
            setTried(false);
          }}
        />
      </Field>
      <Field id={`${id}-format`} label={t("Number format")}>
        <input
          id={`${id}-format`}
          type="text"
          list={`${id}-formats`}
          spellCheck={false}
          autoComplete="off"
          value={format}
          onChange={(event) => setFormat(event.target.value)}
        />
      </Field>
      <datalist id={`${id}-formats`}>
        {formats.map((one) => (
          <option key={one} value={one} />
        ))}
      </datalist>
      <Field id={`${id}-function`} label={t("Paste function")}>
        <select
          id={`${id}-function`}
          value=""
          onChange={(event) => {
            const name = event.target.value;
            const at = field.current;
            const [from, to] = [
              at?.selectionStart ?? formula.length,
              at?.selectionEnd ?? formula.length,
            ];
            const text = /^(TRUE|FALSE)$/.test(name) ? name : `${name}()`;
            setFormula(`${formula.slice(0, from) || "="}${text}${formula.slice(to)}`);
            setTried(false);
          }}
        >
          <option value="" />
          {FORMULA_FUNCTIONS.map((name) => (
            <option key={name} value={name}>
              {name}
            </option>
          ))}
        </select>
      </Field>
      <output className="foli-dialog-note">
        {"text" in result ? t("Result: {value}", { value: result.text }) : ""}
      </output>
      {joined && (
        <p className="foli-dialog-note">
          {t(
            "A comma between figures is part of a number: write a space after one between two numbers.",
          )}
        </p>
      )}
    </Frame>
  );
}

/** One of the dialogs above, by its name. @internal */
export function TableLayoutDialog({
  name,
  ...props
}: DialogProps & { name: TableLayoutDialogName }) {
  if (name === "sort") return <SortDialog {...props} />;
  if (name === "textToTable") return <TextToTableDialog {...props} />;
  if (name === "tableToText") return <TableToTextDialog {...props} />;
  if (name === "splitCells") return <SplitCellsDialog {...props} />;
  if (name === "formula") return <FormulaDialog {...props} />;
  return <ShiftCellsDialog {...props} of={name} />;
}
