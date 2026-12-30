/**
 * A customized toolbar (`/toolbar.html`, dev server only, 12.6): `FoliEditor` with its toolbar
 * reordered and cut down to built-in items (`toolbarItems`), a plugin's command as a toolbar item
 * enabled by its dry run, a custom toggle, a custom menu, and a button of the app's own outside
 * the toolbar driven by `useCommand`. Driven by `e2e/toolbar-items.spec.ts`.
 */
import {
  type Command,
  createDocument,
  insertPageBreak,
  insertText,
  Plugin,
  PluginKey,
  parseDocument,
  toggleMark,
  withDocumentLook,
} from "@folijs/core";
import {
  defaultToolbarTabs,
  FoliEditor,
  type ToolbarItem,
  type ToolbarMessages,
  toolbarItems,
  useCommand,
} from "@folijs/react";
import "@folijs/react/styles.css";
import "./playground.css";
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";

declare module "@folijs/core" {
  interface FoliCommands {
    /** Inserts `[label]` at a caret (the stamp plugin's command); not over a selection. */
    insertStamp(label: string): boolean;
  }
}

const insertStamp =
  (label: string): Command =>
  (state, dispatch) =>
    state.selection.empty && insertText(`[${label}]`)(state, dispatch);

const stamps = new Plugin({ key: new PluginKey("stamps"), commands: { insertStamp } });

const stamp: ToolbarItem = {
  key: "stamp",
  label: "Insert an approved stamp",
  text: "Approve",
  command: insertStamp("APPROVED"),
};
const strike: ToolbarItem = {
  key: "strikeToggle",
  label: "Cross out",
  icon: "✗",
  pressed: (_state, editor) => editor.isMarkActive("strike"),
  command: toggleMark("strike"),
};
const insertMenu: ToolbarItem = {
  key: "insertMenu",
  label: "Insert",
  actions: [
    { key: "draft", label: "Draft stamp", command: insertStamp("DRAFT") },
    { key: "break", label: "Page break", command: insertPageBreak },
  ],
};

function SignButton() {
  const { enabled, run } = useCommand("insertStamp", "SIGNED");
  return (
    <button type="button" className="sign" disabled={!enabled} onClick={run}>
      Sign
    </button>
  );
}

const initial = createDocument({
  type: "doc",
  content: [
    { type: "paragraph", content: [{ type: "text", text: "Review this text." }] },
    { type: "paragraph", content: [{ type: "text", text: "Second paragraph." }] },
  ],
});

const query = new URLSearchParams(location.search);
/** `/toolbar.html?tabs&es`: the toolbar in Spanish, in part (17.5). */
const es: ToolbarMessages = {
  Formatting: "Formato",
  Home: "Inicio",
  Insert: "Insertar",
  Layout: "Disposición",
  Review: "Revisar",
  Bold: "Negrita",
  B: "N",
  Italic: "Cursiva",
  I: "K",
  Undo: "Deshacer",
  Redo: "Rehacer",
  Table: "Tabla",
  "Insert table…": "Insertar tabla…",
  "Insert table": "Insertar tabla",
  Rows: "Filas",
  Columns: "Columnas",
  Cancel: "Cancelar",
  "Enter a number of rows from 1 to {max}.": "Escribe un número de filas de 1 a {max}.",
};
/** `/toolbar.html?tabs&look`: Set as Default (55.4), whose look this app keeps in the browser. */
const LOOK_KEY = "foli-playground-look";
function withKeptLook(document: typeof initial) {
  const kept = query.has("look") && localStorage.getItem(LOOK_KEY);
  try {
    return kept ? parseDocument(withDocumentLook(document, JSON.parse(kept))) : document;
  } catch {
    // Storage is anyone's to change: a look that cannot be read is as none.
    return document;
  }
}
const root = document.getElementById("root");
if (!root) throw new Error("#root element missing");
createRoot(root).render(
  <StrictMode>
    <FoliEditor
      initialContent={withKeptLook(initial)}
      plugins={[stamps]}
      // `/toolbar.html?overflow`: every built-in item in one row, the rest under More (17.4).
      toolbarProps={{
        overflow: query.has("overflow") ? "menu" : "wrap",
        messages: query.has("es") ? es : undefined,
        onSetAsDefault: query.has("look")
          ? (look) => localStorage.setItem(LOOK_KEY, JSON.stringify(look))
          : undefined,
      }}
      toolbar={
        // `/toolbar.html?tabs`: Word's tabs, and one of the app's (15.3).
        query.has("overflow")
          ? true
          : query.has("tabs")
            ? [
                ...defaultToolbarTabs,
                { key: "stamps", label: "Stamps", items: [[stamp, insertMenu]] },
              ]
            : [
                [toolbarItems.undo, toolbarItems.redo],
                [toolbarItems.bold, toolbarItems.italic, strike],
                [stamp, insertMenu],
              ]
      }
    >
      <SignButton />
    </FoliEditor>
  </StrictMode>,
);
