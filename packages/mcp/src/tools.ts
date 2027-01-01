/**
 * The tools (ADR-0009, ADR-0013): the documents', and `@folijs/agent`'s over an open
 * document's session. What a tool returns is the library's own text; its refusals come back
 * for the model to act on.
 */
import {
  INSTRUCTIONS as AGENT_INSTRUCTIONS,
  PROTECTED,
  READ_LIMIT,
  type Session,
  toolsFor,
} from "@folijs/agent";
import { docTypes, HEAVY, runCode } from "./code.js";
import { type Documents, FORMATS, type OpenDocument } from "./documents.js";
import type { Tool, ToolResult } from "./protocol.js";
import type { SandboxLimits } from "./sandbox.js";
import type { JsonSchema, JsonSchemaOrAny } from "./schema.js";
import { weight } from "./weight.js";

/**
 * @internal
 * Said once to the model by clients that pass a server's instructions on: the library's, with
 * where a document comes from and where it goes.
 */
export const INSTRUCTIONS = `${AGENT_INSTRUCTIONS.replace(
  "Work on what read shows.",
  "Start with open (compare opens what changed between two files as tracked changes), then work on what read shows. document is the id open gave (d1); leave it out while one document is open.",
)
  .replace("in a session that reviews changes", "when the server runs with --review")
  .replace("unless the session makes untracked edits", "unless the server runs with --untracked")}
Nothing is written to disk until save. save writes a new file beside the original and says its name; with format html, markdown or text, a copy with the changes accepted.`;

// Said once in the instructions; here as short as a description may be.
const DOCUMENT: JsonSchema = { type: "string", description: "Its id (d1)." };
const args = (
  properties: Record<string, JsonSchemaOrAny>,
  required: readonly string[] = [],
): JsonSchema & { type: "object" } => ({
  type: "object",
  properties: { ...properties, document: DOCUMENT },
  required,
  additionalProperties: false,
});

/** The tool of code mode (ADR-0010): there only when the server was started with it. */
const runTool = (
  documents: Documents,
  limits: SandboxLimits,
  review: boolean,
  untracked: boolean,
): Tool => ({
  name: "run",
  description: `Runs a JavaScript script over an open document: use it for the same step on many blocks (every heading, every cell). The script is a function's body: it uses doc, and what it returns is the answer. Every edit is tracked, as with the other tools. All or nothing: if the script throws or is stopped, none of its edits is kept, and the answer says the line.
${docTypes(review, untracked)}
A method that cannot do what it is asked throws an Error saying why: use try and catch, or test first (block.text.includes(find)); find never matches what text shows in brackets. Plain JavaScript, no await, no imports, no timers; ${limits.ms / 1000} seconds and ${limits.calls} calls to doc at most. Nothing is saved: save is a tool.
Example: let n = 0; for (const b of doc.blocks()) if (b.text.includes("Acme Ltd")) n += doc.replaceText(b.handle, "Acme Ltd", "Acme Limited", { all: true }).replaced; return n;`,
  inputSchema: args({ code: { type: "string", description: "The script: a function's body." } }, [
    "code",
  ]),
  async run({ document: id, code }) {
    const document = documents.get(id);
    return "session" in document
      ? runCode(document, code as string, limits, { picture: (path) => documents.picture(path) })
      : document;
  },
});

/** @internal */
export function tools(
  documents: Documents,
  code: SandboxLimits | false = false,
  review = false,
  untracked = false,
): Tool[] {
  /** A tool over an open document's session. */
  const on = (
    name: string,
    description: string,
    inputSchema: JsonSchema & { type: "object" },
    run: (session: Session, a: Record<string, unknown>, document: OpenDocument) => ToolResult,
  ): Tool => ({
    name,
    description,
    inputSchema,
    run(a) {
      const document = documents.get(a.document);
      if (!("session" in document)) return document;
      const { session } = document;
      const before = session.editor.state.doc;
      const dirty = document.dirty;
      const point = session.checkpoint();
      // A change beside the body (a setting, the page color) leaves the body as it was: a
      // step taken is an edit to save.
      let stepped = false;
      const stop = session.editor.subscribe((_state, transactions) => {
        if (transactions.some((tr) => tr.steps.length)) stepped = true;
      });
      let result: ToolResult;
      try {
        result = run(session, a, document);
      } catch (error) {
        stop();
        // A tool that throws keeps no checkpoint open; what it did stays, as it did before.
        point.release();
        throw error;
      }
      stop();
      // A document is held to a weight, whatever made it heavier: what would pass it is
      // taken back.
      if (weight(session) > document.heaviest) {
        point.rollback();
        document.dirty = dirty;
        return { text: HEAVY, isError: true };
      }
      point.release();
      // Whatever the tool answered: an edit made is an edit to save.
      if (stepped || session.editor.state.doc !== before) document.dirty = true;
      return result;
    },
  });
  const firstRead = (document: OpenDocument, limit: number): string => {
    const read = document.session.read({ limit });
    if (!read.ok) return read.message;
    const { protection } = document.session;
    const note = protection ? `${PROTECTED[protection]}\n` : "";
    return note + read.text + (read.next ? `\n(more: read from "${read.next}")` : "");
  };

  return [
    {
      name: "open",
      description: `Opens a Word document (.docx) from the server's folder. Returns its id and its first ${READ_LIMIT} blocks, as read gives them.`,
      inputSchema: {
        type: "object",
        properties: {
          path: {
            type: "string",
            description: "The .docx file, relative to the server's folder: contract.docx.",
          },
        },
        required: ["path"],
        additionalProperties: false,
      },
      async run({ path }) {
        const document = await documents.open(path);
        if (!("session" in document)) return document;
        return {
          text: `Opened ${documents.name(document)} as ${document.id}.\n${firstRead(document, READ_LIMIT)}`,
        };
      },
    },
    {
      name: "compare",
      description:
        "Compares two .docx files as Word's Compare does: opens a new document, the revised one with what changed since the original as tracked changes. Returns its id and first blocks, as open does; save writes it beside the revised file.",
      inputSchema: {
        type: "object",
        properties: {
          path: { type: "string", description: "The original .docx, as open takes it." },
          with: { type: "string", description: "The revised .docx." },
        },
        required: ["path", "with"],
        additionalProperties: false,
      },
      async run({ path, with: revised }) {
        const document = await documents.compare(path, revised);
        if (!("session" in document)) return document;
        return {
          text: `Compared as ${document.id}.\n${firstRead(document, READ_LIMIT)}`,
        };
      },
    },
    ...toolsFor({ reviewing: review, untracked }).map((tool) =>
      on(
        tool.name,
        tool.description,
        { ...tool.inputSchema, properties: { ...tool.inputSchema.properties, document: DOCUMENT } },
        (session, a) => tool.run(session, a, { picture: (path) => documents.picture(path) }),
      ),
    ),
    {
      name: "save",
      description:
        "Writes an open document as a .docx. Without a path: beside the original, as <name>.agent.docx; the original is written over only if the server allows it.",
      inputSchema: args({
        path: {
          type: "string",
          description:
            "Where to write, relative to the server's folder. Default: beside the original.",
        },
        format: {
          type: "string",
          enum: Object.keys(FORMATS),
          description:
            "Default: docx. html (.html), markdown (.md), text (.txt): a copy with the changes accepted; the document stays to save.",
        },
      }),
      async run({ document: id, path, format }) {
        const document = documents.get(id);
        return "session" in document ? documents.save(document, path, format ?? "docx") : document;
      },
    },
    on(
      "close",
      "Closes an open document. Refused while it has changes that were not saved, unless discard is true.",
      args({ discard: { type: "boolean", description: "Lose the changes that were not saved." } }),
      (_session, { discard }, document) => documents.close(document, discard === true),
    ),
    {
      name: "list_documents",
      description:
        "Lists the documents open, with their ids, files, and whether they have unsaved changes.",
      inputSchema: { type: "object", properties: {}, additionalProperties: false },
      run: () => documents.list(),
    },
    ...(code ? [runTool(documents, code, review, untracked)] : []),
  ];
}
