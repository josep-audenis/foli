import { describe, expect, it, vi } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { Step } from "../transform/steps.js";
import {
  type ControlJSON,
  createDocument,
  envelopeValueError,
  type FoliDocument,
  parseDocument,
  SCHEMA_VERSION,
} from "../v3/document.js";
import { collab, receiveTransaction, sendableSteps } from "./collab.js";
import { deleteSelection, insertText, toggleMark } from "./commands.js";
import { commentOnly } from "./comments.js";
import { addRepeatingItem, controlsIn, setControlProperties, setControlValue } from "./controls.js";
import { createEditor, type Editor, type EditorOptions, onRefusedEdit } from "./editor.js";
import { replaceInComments } from "./find.js";
import { redo, undo, undoDepth } from "./history.js";
import { hashPasswordWith } from "./passwordhash.js";
import {
  documentProtection,
  PROTECTION,
  type ProtectionKind,
  protectionAttributes,
  protectionEntry,
  protectionOf,
} from "./protecteddoc.js";
import {
  nextFormField,
  previousFormField,
  protectDocument,
  protectionAllowsInput,
  unprotectDocument,
} from "./protection.js";
import { acceptAllChanges, rejectAllChanges } from "./review.js";
import { setSectionSetup } from "./sections.js";
import { followsEdit } from "./word.js";

// A password's 100,000 rounds take seconds while every test runs.
vi.setConfig({ testTimeout: 30_000 });

const text = (value: string): NodeJSON => ({ type: "text", text: value });
const inline = (id: string, ...content: NodeJSON[]): NodeJSON[] => [
  { type: "controlStart", attrs: { id } },
  ...content,
  { type: "controlEnd", attrs: { id } },
];
const p = (...content: (NodeJSON | NodeJSON[] | string)[]): NodeJSON => ({
  type: "paragraph",
  content: content.flat().map((c) => (typeof c === "string" ? text(c) : c)),
});
const within = (block: NodeJSON, ...ids: string[]): NodeJSON => ({
  ...block,
  attrs: { ...block.attrs, controls: ids },
});
const story = (kind: "header" | "textBox", ...content: NodeJSON[]) => ({
  kind,
  content: { type: "doc", content },
});

const CONTROLS: Record<string, ControlJSON> = {
  name: { kind: "text", tag: "name" },
  rich: { kind: "richText", tag: "rich" },
  locked: { kind: "text", lock: "contentLocked" },
  done: { kind: "checkbox", checked: false },
  head: { kind: "text" },
  list: { kind: "repeating" },
  item: { kind: "repeatingItem" },
  entry: { kind: "text" },
};

/** A form: text, its fields, a locked one, a repeating section, a header with one. */
const form = (kind: ProtectionKind | null, more: Partial<FoliDocument> = {}): FoliDocument =>
  parseDocument({
    ...createDocument({
      type: "doc",
      content: [
        p("Name: ", inline("name", text("Ann")), " here"),
        within(p("Rich text"), "rich"),
        p("No: ", inline("locked", text("fixed")), inline("done", text("☐"))),
        within(p("Item ", inline("entry", text("one"))), "list", "item"),
        p("The end"),
      ],
    }),
    section: {
      headers: { default: "h1" },
    },
    stories: { h1: story("header", p("Head ", inline("head", text("left")), " right")) },
    controls: {
      ...CONTROLS,
      ...(kind ? { [PROTECTION]: protectionEntry(kind, null, false) } : {}),
    },
    ...more,
  } as FoliDocument);
const open = (kind: ProtectionKind | null, options: EditorOptions = {}, more = {}) =>
  createEditor({ document: form(kind, more), author: "A", ...options });

const all = (editor: Editor) =>
  editor.state.doc.textBetween(0, editor.state.doc.content.size, "|", "");
const at = (editor: Editor, id: string) => {
  const range = controlsIn(editor.state.doc).find((r) => r.id === id);
  if (!range) throw new Error(`no ${id}`);
  return range;
};
const fieldText = (editor: Editor, id: string) => {
  const { from, to } = at(editor, id);
  return editor.state.doc.textBetween(from, to, "|", "");
};
/** Types at the end of a field. */
const type = (editor: Editor, id: string, value: string) => {
  editor.select(at(editor, id).contentTo);
  return editor.run(insertText(value));
};
const header = (editor: Editor) => editor.story("h1") as Editor;

describe("a document without protection, or not followed", () => {
  it("says so, and takes every edit", () => {
    const free = open(null);
    expect(documentProtection(free.state)).toBeNull();
    expect(protectionAllowsInput(free.state)).toBe(true);
    const ignoring = open("readOnly", { protection: "ignore" });
    expect(documentProtection(ignoring.state)).toBeNull();
    expect(ignoring.commands.insertText("X")).toBe(true);
    expect(protectionOf(ignoring.getDocument())?.kind).toBe("readOnly");
  });

  it("with protection set but not enforced, or only formatting limited", () => {
    for (const ext of [
      '<w:documentProtection w:edit="forms" w:enforcement="0"/>',
      '<w:documentProtection w:edit="forms"/>',
      '<w:documentProtection w:formatting="1" w:enforcement="1"/>',
      '<w:documentProtection w:edit="none" w:enforcement="1"/>',
      "garbage",
    ])
      expect(protectionOf(form(null, { controls: { [PROTECTION]: { kind: "other", ext } } }))).toBe(
        null,
      );
  });
});

describe("read only", () => {
  it("refuses every edit, here and in a header, and says so", () => {
    const editor = open("readOnly");
    const told: string[] = [];
    const stop = onRefusedEdit(editor, ({ kind }) => told.push(kind));
    const before = editor.getDocument();
    expect(editor.commands.insertText("X")).toBe(false);
    expect(type(editor, "name", "X")).toBe(false);
    expect(header(editor).commands.insertText("X")).toBe(false);
    expect(editor.commands.addComment("Hi")).toBe(false);
    expect(editor.run(setSectionSetup({ margins: { left: 100 } }))).toBe(false);
    expect(editor.commands.setControlValue("name", "Bea")).toBe(false);
    expect(editor.getDocument()).toEqual(before);
    expect(told.length).toBe(5);
    expect(editor.dirty).toBe(false);
    stop();
    editor.commands.insertText("X");
    expect(told.length).toBe(5);
  });

  it("still selects, and shows changes another way", () => {
    const editor = open("readOnly");
    expect(editor.commands.selectAll()).toBe(true);
    expect(editor.commands.setReviewView("final")).toBe(true);
  });
});

describe("comments only", () => {
  it("takes comments, and nothing else", () => {
    const editor = open("comments");
    editor.select(1, 5);
    expect(editor.commands.insertText("X")).toBe(false);
    expect(editor.commands.addComment("Hi")).toBe(true);
    expect(editor.commands.editComment(0, "Ho")).toBe(true);
    expect(editor.commands.undo()).toBe(true);
    expect(editor.commands.deleteComment(0)).toBe(true);
    expect(all(editor)).toBe(all(open(null)));
  });
});

describe("tracked changes only", () => {
  it("tracks every edit whatever else says not to, and accepts and rejects nothing", () => {
    const editor = open("trackedChanges");
    expect(editor.trackingChanges).toBe(true);
    editor.select(1);
    expect(editor.commands.insertText("X")).toBe(true);
    expect(JSON.stringify(editor.getDocument().content)).toContain('"insertion"');
    expect(editor.commands.setTrackChanges(false)).toBe(false);
    expect(editor.trackingChanges).toBe(true);
    expect(editor.commands.acceptAllChanges()).toBe(false);
    expect(editor.commands.rejectAllChanges()).toBe(false);
    editor.select(1, 2);
    expect(editor.commands.acceptChange()).toBe(false);
    const head = header(editor);
    head.select(1);
    expect(head.commands.insertText("Y")).toBe(true);
    expect(JSON.stringify(head.state.doc.toJSON())).toContain('"insertion"');
    expect(head.commands.rejectAllChanges()).toBe(false);
    expect(editor.commands.undo()).toBe(true);
    expect(editor.commands.undo()).toBe(true);
    expect(all(editor)).toBe(all(open(null)));
  });
});

describe("a form", () => {
  it("takes input in its fields alone", () => {
    const editor = open("forms");
    expect(type(editor, "name", "a")).toBe(true);
    expect(type(editor, "rich", "!")).toBe(true);
    expect(type(editor, "entry", "s")).toBe(true);
    expect(editor.run(setControlValue("done", true))).toBe(true);
    const filled = all(editor);
    expect(filled).toContain("Name: Anna here|Rich text!|No: fixed☒|Item ones|The end");
    editor.select(2);
    expect(editor.commands.insertText("X")).toBe(false);
    expect(type(editor, "locked", "X")).toBe(false);
    editor.select(1, editor.state.doc.content.size - 1);
    expect(editor.commands.deleteSelection()).toBe(false);
    expect(editor.commands.addComment("Hi")).toBe(false);
    editor.select(1, 4);
    expect(editor.commands.toggleMark("bold")).toBe(false);
    expect(all(editor)).toBe(filled);
  });

  it("formats and splits what a rich text field holds, not what is around it", () => {
    const editor = open("forms");
    const { contentFrom, contentTo } = at(editor, "rich");
    editor.select(contentFrom, contentTo);
    expect(editor.run(toggleMark("bold"))).toBe(true);
    editor.select(contentFrom + 4);
    expect(editor.commands.splitBlock()).toBe(true);
    editor.select(at(editor, "rich").contentTo);
    expect(editor.commands.splitBlock()).toBe(true);
    expect(editor.commands.insertText("Last")).toBe(true);
    // Half in the field, half out.
    editor.select(at(editor, "rich").contentTo - 1, at(editor, "locked").from);
    expect(editor.commands.deleteSelection()).toBe(false);
  });

  it("keeps its controls and what they are", () => {
    const editor = open("forms");
    const { from, to } = at(editor, "name");
    editor.dispatch(editor.state.tr.delete(from, to));
    editor.dispatch(editor.state.tr.delete(from, from + 1));
    expect(editor.run(setControlProperties("name", { lock: "contentLocked" }))).toBe(false);
    expect(all(editor)).toBe(all(open(null)));
    expect(at(editor, "name")).toBeTruthy();
  });

  it("adds items to a repeating section, as Word does", () => {
    const editor = open("forms");
    editor.select(at(editor, "entry").contentFrom);
    expect(editor.run(addRepeatingItem())).toBe(true);
    expect(all(editor)).toContain("Item one|Item one|");
    expect(editor.commands.undo()).toBe(true);
    expect(all(editor)).toBe(all(open(null)));
  });

  it("has fields in a header", () => {
    const head = header(open("forms"));
    head.select(1);
    expect(head.commands.insertText("X")).toBe(false);
    expect(type(head, "head", "X")).toBe(true);
    expect(head.state.doc.textContent).toBe("Head leftX right");
  });

  it("leaves open the sections Word leaves open", () => {
    const section = (ext?: string) => ({ ...(ext ? { ext } : {}) });
    const OPEN = '<w:sectPr xmlns:w="w"><w:formProt w:val="0"/></w:sectPr>';
    const editor = open("forms", {}, {
      content: {
        type: "doc",
        content: [
          { ...p("Closed"), attrs: { section: section() } },
          p("Open"),
          { ...p("Also open"), attrs: { section: section(OPEN) } },
          p("Closed again"),
        ],
      },
    } as never);
    const typeAt = (pos: number) => {
      editor.select(pos);
      const said = protectionAllowsInput(editor.state);
      const done = editor.commands.insertText("X");
      expect(said).toBe(done);
      return done;
    };
    expect(typeAt(1)).toBe(false);
    expect(typeAt(10)).toBe(true);
    expect(typeAt(20)).toBe(true);
    expect(typeAt(editor.state.doc.content.size - 1)).toBe(false);
    // The page setup of an open section is not text of it, nor is the break after it.
    editor.select(12);
    expect(editor.run(setSectionSetup({ margins: { left: 100 } }))).toBe(false);
    editor.select(23, editor.state.doc.content.size - 2);
    expect(editor.commands.deleteSelection()).toBe(false);
  });

  it("goes from field to field, and round", () => {
    const editor = open("forms");
    editor.select(1);
    const visited: string[] = [];
    for (let i = 0; i < 5; i++) {
      editor.run(nextFormField);
      const { from, to } = editor.state.selection;
      visited.push(editor.state.doc.textBetween(from, to));
      expect(protectionAllowsInput(editor.state)).toBe(true);
    }
    expect(visited).toEqual(["Ann", "Rich text", "☐", "one", "Ann"]);
    editor.run(previousFormField);
    expect(
      editor.state.doc.textBetween(editor.state.selection.from, editor.state.selection.to),
    ).toBe("one");
    expect(open(null).run(nextFormField)).toBe(false);
  });

  it("is as quick at a key in a long table", () => {
    const row = (i: number): NodeJSON => ({
      type: "tableRow",
      content: [{ type: "tableCell", content: [p(`Row ${i} `, inline(`c${i}`, text("x")))] }],
    });
    const rows = 2000;
    const editor = createEditor({
      document: parseDocument({
        ...createDocument({
          type: "doc",
          content: [
            {
              type: "table",
              attrs: { grid: [2000] },
              content: Array.from({ length: rows }, (_, i) => row(i)),
            },
            p("End"),
          ],
        }),
        controls: {
          ...Object.fromEntries(
            Array.from({ length: rows }, (_, i) => [`c${i}`, { kind: "text" }]),
          ),
          [PROTECTION]: protectionEntry("forms", null, false),
        },
      } as FoliDocument),
    });
    type(editor, "c1000", "a");
    const since = performance.now();
    for (let i = 0; i < 20; i++) editor.commands.insertText("b");
    expect((performance.now() - since) / 20).toBeLessThan(60);
  });
});

describe("starting and stopping", () => {
  it("is set with a password that is nowhere kept, and stopped by it alone", async () => {
    const editor = open(null);
    editor.commands.insertText("Z");
    expect(undoDepth(editor.state)).toBe(1);
    expect(await protectDocument(editor, "readOnly", "Secret1")).toBe(true);
    expect(documentProtection(editor.state)).toEqual({
      kind: "readOnly",
      password: "set",
      formatting: false,
    });
    expect(JSON.stringify(editor.getDocument())).not.toContain("Secret1");
    // As Word: not undone, nor what was done before it.
    expect(undoDepth(editor.state)).toBe(0);
    expect(editor.run(undo)).toBe(false);
    expect(await protectDocument(editor, "forms")).toBe(false);
    expect(await unprotectDocument(editor, "secret1")).toBe("wrongPassword");
    expect(await unprotectDocument(editor)).toBe("wrongPassword");
    expect(editor.commands.insertText("X")).toBe(false);
    expect(await unprotectDocument(editor, "Secret1")).toBe("stopped");
    expect(documentProtection(editor.state)).toBeNull();
    expect(editor.commands.insertText("X")).toBe(true);
    expect(await unprotectDocument(editor)).toBe("notProtected");
    expect(editor.run(redo)).toBe(false);
  });

  it("leaves tracking on, as Word", async () => {
    const editor = open(null);
    await protectDocument(editor, "trackedChanges");
    expect(editor.getDocument().settings?.trackRevisions).toBe(true);
    await unprotectDocument(editor);
    expect(editor.trackingChanges).toBe(true);
    expect(editor.commands.setTrackChanges(false)).toBe(true);
  });

  it("does not stop one whose password it cannot check", async () => {
    const ext =
      '<w:documentProtection w:edit="readOnly" w:enforcement="1" w:cryptAlgorithmSid="1" w:hash="AAAA" w:salt="AAAA" w:cryptSpinCount="5"/>';
    const editor = open(null, {}, { controls: { [PROTECTION]: { kind: "other", ext } } } as never);
    expect(documentProtection(editor.state)?.password).toBe("unknown");
    expect(await unprotectDocument(editor, "x")).toBe("unknownPassword");
    const huge = ext.replace('Sid="1"', 'Sid="14"').replace('"5"', '"999999999999"');
    const other = open(null, {}, {
      controls: { [PROTECTION]: { kind: "other", ext: huge } },
    } as never);
    expect(await unprotectDocument(other, "x")).toBe("unknownPassword");
  });

  it("writes what it reads", async () => {
    const hash = await hashPasswordWith('a"b<c>&', "SHA-256", 3);
    const entry = protectionEntry("comments", hash, true);
    expect(protectionAttributes(entry.ext as string)).toMatchObject({
      edit: "comments",
      enforcement: "1",
      formatting: "1",
      cryptAlgorithmSid: "12",
      cryptSpinCount: "3",
      hash: hash.hash,
      salt: hash.salt,
    });
  });
});

describe("in a shared session", () => {
  /** What the released clients take: they know no protection, and keep what they do not know. */
  it("is an entry every version takes, and asks for no newer schema", () => {
    const entry = protectionEntry("forms", null, false);
    expect(envelopeValueError("controls", [PROTECTION], entry)).toBeUndefined();
    const document = form("forms");
    expect(document.schemaVersion).toBe(form(null).schemaVersion);
    expect(document.schemaVersion).toBeLessThan(SCHEMA_VERSION);
  });

  const pair = (kind: ProtectionKind | null, more = {}) =>
    [1, 2].map((clientID) =>
      open(kind, { plugins: [collab({ clientID })], author: `P${clientID}` }, more),
    ) as [Editor, Editor];
  /** Sends what `from` has to `to` and back as confirmed, through JSON as a server would. */
  const send = (from: Editor, to: Editor, clientID: number) => {
    const sendable = sendableSteps(from.state);
    if (!sendable) return;
    const json = sendable.steps.map((s) => s.toJSON());
    for (const editor of [to, from]) {
      const steps = json.map((s) => Step.fromJSON(editor.state.schema, s));
      editor.dispatch(
        receiveTransaction(
          editor.state,
          steps,
          steps.map(() => clientID),
        ),
      );
    }
  };

  it("keeps whole what was typed before it arrived, and refuses what comes after", async () => {
    const [a, b] = pair(null);
    b.select(1);
    b.commands.insertText("Kept ");
    await protectDocument(a, "readOnly", "x");
    send(a, b, 1);
    expect(b.commands.insertText("X")).toBe(false);
    expect(b.run(undo)).toBe(false);
    send(b, a, 2);
    expect(all(a)).toBe(all(b));
    expect(all(a)).toMatch(/^Kept Name/);
    expect(a.getDocument()).toEqual(b.getDocument());
    // Stopped by the other, who has the password too.
    expect(await unprotectDocument(b, "x")).toBe("stopped");
    send(b, a, 2);
    expect(a.commands.insertText("X")).toBe(true);
  });

  it("gives one result when two start it at once", async () => {
    const [a, b] = pair(null);
    await protectDocument(a, "readOnly");
    await protectDocument(b, "forms");
    send(a, b, 1);
    send(b, a, 2);
    expect(a.getDocument()).toEqual(b.getDocument());
    expect(documentProtection(a.state)).toEqual(documentProtection(b.state));
    expect(documentProtection(a.state)).not.toBeNull();
  });

  it("starts while another makes the document's first control", async () => {
    const [a, b] = pair(null, {
      controls: undefined,
      stories: undefined,
      section: {},
      content: { type: "doc", content: [p("Plain")] },
    });
    b.select(1);
    const { insertControl } = await import("./controls.js");
    expect(b.run(insertControl("text"))).toBe(true);
    await protectDocument(a, "forms");
    send(a, b, 1);
    send(b, a, 2);
    expect(a.getDocument()).toEqual(b.getDocument());
    expect(documentProtection(b.state)?.kind).toBe("forms");
    expect(controlsIn(a.state.doc)).toHaveLength(1);
  });
});

describe("at the filter's edges", () => {
  it("does not delete a field while tracking either, and says so", () => {
    const editor = open(
      "forms",
      {},
      { schemaVersion: SCHEMA_VERSION, settings: { trackRevisions: true } },
    );
    for (const id of ["name", "rich"]) {
      const { from, to } = at(editor, id);
      editor.select(from, to);
      expect(editor.run(deleteSelection), id).toBe(false);
      expect(editor.getDocument().controls?.[id]?.deleted, id).toBeUndefined();
    }
    // What a field holds is deleted, tracked.
    const { contentFrom, contentTo } = at(editor, "name");
    editor.select(contentFrom, contentTo);
    expect(editor.run(deleteSelection)).toBe(true);
    expect(JSON.stringify(editor.getDocument().content)).toContain('"deletion"');
  });

  it("fills a whole field with paragraphs while tracking, and the field stays", async () => {
    const tracking = { schemaVersion: SCHEMA_VERSION, settings: { trackRevisions: true } };
    // Without protection too, where the field was marked deleted: it went when that was accepted.
    for (const kind of ["forms", null] as const)
      for (const settle of [acceptAllChanges, rejectAllChanges]) {
        const editor = open(kind, {}, tracking);
        const was = fieldText(editor, "rich");
        expect(editor.run(setControlValue("rich", { content: [p("A"), p("B")] }))).toBe(true);
        expect(editor.getDocument().controls?.rich).not.toHaveProperty("deleted");
        if (kind) await unprotectDocument(editor);
        expect(editor.run(settle())).toBe(true);
        expect(fieldText(editor, "rich")).toBe(settle === acceptAllChanges ? "A|B" : was);
      }
  });

  it("lets a plugin's follow-up change other parts, not the text", () => {
    const editor = open("readOnly");
    const before = all(editor);
    editor.dispatch(editor.state.tr.insertText("x", 1).setMeta(followsEdit, true));
    expect(all(editor)).toBe(before);
  });

  it("takes a note and a text box away with the text of the field they are in", () => {
    const holding = (trackRevisions: boolean) =>
      open(
        "forms",
        {},
        {
          content: {
            type: "doc",
            content: [
              within(
                p(
                  "Rich ",
                  { type: "noteReference", attrs: { story: "footnote:1" } } as NodeJSON,
                  {
                    type: "textBox",
                    attrs: { story: "textbox:1", width: 914400, height: 914400 },
                  } as NodeJSON,
                ),
                "rich",
              ),
              p("End"),
            ],
          },
          section: {},
          stories: {
            "footnote:1": { kind: "footnote", content: { type: "doc", content: [p("NOTE")] } },
            "textbox:1": story("textBox", p("BOX")),
          },
          settings: { trackRevisions },
          schemaVersion: SCHEMA_VERSION,
        },
      );
    for (const tracking of [false, true]) {
      const editor = holding(tracking);
      const { contentFrom, contentTo } = at(editor, "rich");
      editor.select(contentFrom, contentTo);
      expect(editor.run(insertText("x"))).toBe(true);
      const stories = editor.getDocument().stories ?? {};
      if (tracking) expect(JSON.stringify(stories["footnote:1"])).toContain('"deletion"');
      else expect(Object.keys(stories)).toEqual([]);
    }
  });

  it("tracks what an app keeps out of undo", () => {
    const editor = open("trackedChanges");
    editor.dispatch(editor.state.tr.insertText("X", 1).setMeta("addToHistory", false));
    expect(all(editor).startsWith("X")).toBe(true);
    expect(JSON.stringify(editor.getDocument().content)).toContain('"insertion"');
  });

  it("says whether it was started or stopped where an editor takes only comments", async () => {
    const free = open(null, { plugins: [commentOnly()] });
    expect(await protectDocument(free, "readOnly")).toBe(false);
    const held = open("forms", { plugins: [commentOnly()] });
    expect(await unprotectDocument(held)).toBe("refused");
    expect(documentProtection(held.state)?.kind).toBe("forms");
  });

  it("is not put on, or taken from, a document opened while the password was hashed", async () => {
    const editor = open(null);
    const started = protectDocument(editor, "readOnly", "Secret1");
    editor.setDocument(form(null));
    expect(await started).toBe(false);
    expect(documentProtection(editor.state)).toBeNull();
    await protectDocument(editor, "readOnly", "Secret1");
    const stopped = unprotectDocument(editor, "Secret1");
    editor.setDocument(form("forms"));
    expect(await stopped).toBe("refused");
    expect(documentProtection(editor.state)?.kind).toBe("forms");
  });

  it("is not blamed for what a control's lock refuses", () => {
    const editor = open("trackedChanges");
    let told = 0;
    onRefusedEdit(editor, () => told++);
    type(editor, "locked", "x");
    expect(all(editor)).toBe(all(open("trackedChanges")));
    expect(told).toBe(0);
    header(editor).run((state, dispatch) => {
      dispatch?.(state.tr.insertText("x", 1).setMeta("controlEdit", "reject"));
      return true;
    });
    expect(told).toBe(1);
  });

  it("is told of by what replaces in comments", () => {
    const mark = (name: string) => ({ type: name, attrs: { id: 0 } }) as NodeJSON;
    const editor = open(
      "readOnly",
      {},
      {
        content: {
          type: "doc",
          content: [p(mark("commentStart"), "Hi", mark("commentEnd"), mark("commentReference"))],
        },
        comments: [
          { id: 0, author: "A", date: "2024-01-01T00:00:00Z", initials: "A", content: [p("old")] },
        ],
      },
    );
    expect(replaceInComments(editor, "old", "new")).toMatchObject({ replaced: 0, refused: 1 });
  });

  it("puts the caret in the first field of a new item", () => {
    const editor = open(
      "forms",
      {},
      {
        content: {
          type: "doc",
          content: [within(p(inline("entry", text("one"))), "list", "item"), p("End")],
        },
      },
    );
    editor.select(at(editor, "entry").contentFrom);
    expect(editor.run(addRepeatingItem())).toBe(true);
    expect(editor.run(insertText("z"))).toBe(true);
  });

  it("keeps the undo of who started it when another's edit arrives first", async () => {
    const [a, b] = [1, 2].map((clientID) => open(null, { plugins: [collab({ clientID })] })) as [
      Editor,
      Editor,
    ];
    await protectDocument(a, "trackedChanges");
    a.select(1);
    a.run(insertText("mine "));
    b.select(b.state.doc.content.size - 1);
    b.run(insertText("t"));
    const sent = sendableSteps(b.state);
    if (!sent) throw new Error("nothing to send");
    const steps = sent.steps.map((s) => Step.fromJSON(a.state.schema, s.toJSON()));
    a.dispatch(
      receiveTransaction(
        a.state,
        steps,
        steps.map(() => 2),
      ),
    );
    expect(undoDepth(a.state)).toBe(1);
    expect(a.commands.undo()).toBe(true);
    expect(all(a)).not.toContain("mine");
  });
});
