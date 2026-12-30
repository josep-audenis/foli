// The MCP server end to end (14.6): the built `bin` started as a client starts it, spoken to on
// its stdin and stdout by the official SDK's client, doing the three tasks of
// `agent-roundtrip.mjs` through its tools. Run after `pnpm build`:
//
//   node scripts/corpus/mcp-roundtrip.mjs [<dir>]
//   powershell -ExecutionPolicy Bypass -File scripts/corpus/word-review.ps1 `
//     -In <dir>/foli -Out <dir>/word
//   node scripts/corpus/agent-roundtrip.mjs check <dir>
//
// It copies the corpus documents to <dir>/work (emptied first), starts
// `foli-mcp --root <dir>/work --author "Foli Agent"`, runs the tasks, and writes what the server
// saved to <dir>/foli as <name>-agent.docx with what Foli expects of it: the files
// `agent-roundtrip.mjs check` reads, so Word's reading is held to the same rules
// (`agent-tasks.mjs`). Without Word it checks: the command line (`--version`, an unknown
// argument, a whole drive, an empty author); the tools by name; a path outside the root, up
// from it, and a save over the original refused, each by its message; the originals untouched;
// every saved file read again by Foli, with changes, all the author's; a server sent what is
// not a message still answering; and a server ending by itself, with exit code 0, when its
// input ends. <dir> outside the repository; without one (`pnpm mcp:e2e`, part of `pnpm check`)
// a temporary folder, removed after. Exits 1 on any failure.

import { spawn, spawnSync } from "node:child_process";
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { join, parse } from "node:path";
import { pathToFileURL } from "node:url";
import { createEditor, rejectAllChanges } from "../../packages/core/dist/index.js";
import { importDocx } from "../../packages/docx/dist/index.js";
import { AUTHOR, COMMENT, EXPECT, expected } from "./agent-tasks.mjs";

const root = join(import.meta.dirname, "..", "..");
const bin = join(root, "packages", "mcp", "dist", "bin.js");
// The SDK is the server package's devDependency: found from there, by its own exports.
const sdk = createRequire(join(root, "packages", "mcp", "package.json"));
const load = (name) => import(pathToFileURL(sdk.resolve(name)).href);
const { Client } = await load("@modelcontextprotocol/sdk/client/index.js");
const { StdioClientTransport } = await load("@modelcontextprotocol/sdk/client/stdio.js");

const given = process.argv[2];
const dir = given ?? mkdtempSync(join(tmpdir(), "foli-mcp-e2e-"));
const corpus = join(root, "corpus", "word");
const work = join(dir, "work");
const out = join(dir, "foli");
const NAMES = Object.keys(EXPECT);
const TOOLS = [
  "open",
  "compare",
  "read",
  "replace_text",
  "insert_paragraphs",
  "delete_block",
  "move_block",
  "set_style",
  "list_styles",
  "edit_style",
  "set_look",
  "comment",
  "list_controls",
  "fill_control",
  "update_fields",
  "edit_table",
  "format_text",
  "format_paragraph",
  "insert",
  "page_setup",
  "object",
  "save",
  "close",
  "list_documents",
];

let failures = 0;
const fail = (what) => {
  failures++;
  console.log(`FAILED: ${what}`);
};
const check = (ok, what) => {
  if (!ok) fail(what);
};

/** The bin run to its end with these arguments and this stdin: its exit code and what it wrote. */
const run = (args, input = "") =>
  spawnSync(process.execPath, [bin, ...args], { input, encoding: "utf8" });

/** The bin with stdin given line by line; resolves with how it ended once it has. */
function started(args, lines) {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, [bin, ...args], { stdio: ["pipe", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (chunk) => {
      stdout += chunk;
    });
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    // It must end by itself once its input has: a kill after the wait is a failure.
    const timer = setTimeout(() => child.kill(), 5000);
    child.on("exit", (code, signal) => {
      clearTimeout(timer);
      resolve({ code, signal, stdout, stderr });
    });
    child.stdin.end(lines.map((line) => `${line}\n`).join(""));
  });
}

/**
 * Code mode (16.4): the bin started with `--code`, its `run` tool doing the board report's
 * task in one call, a script that fails changing nothing, and one that does not end stopped.
 */
async function codeMode() {
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [bin, "--root", work, "--author", AUTHOR, "--code"],
    stderr: "pipe",
  });
  let stderr = "";
  transport.stderr?.on("data", (chunk) => {
    stderr += chunk;
  });
  const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
  await client.connect(transport);
  try {
    const call = async (name, args = {}) => {
      const result = await client.callTool({ name, arguments: args });
      return { text: result.content[0]?.text ?? "", refused: result.isError === true };
    };
    const { tools } = await client.listTools();
    check(
      tools.map((t) => t.name).join() === [...TOOLS, "run"].join(),
      `tools with --code: ${tools.map((t) => t.name)}`,
    );
    const name = "04-board-report";
    await call("open", { path: `${name}.docx` });
    const before = (await call("read", { limit: 1000 })).text;

    const failed = await call("run", {
      code: 'for (const b of doc.blocks()) if (b.kind === "paragraph" && b.text) doc.insertAfter(b.handle, "x");\nnope();',
    });
    check(
      failed.refused && failed.text.startsWith("The script failed at line 2: ReferenceError"),
      `a failing script: ${failed.text}`,
    );
    const started = Date.now();
    const endless = await call("run", {
      code: 'doc.insertAfter(doc.blocks()[0].handle, "x");\nfor (;;) {}',
    });
    check(
      endless.refused &&
        endless.text.startsWith("The script was stopped.") &&
        Date.now() - started < 15000,
      `a script without end: ${endless.text}`,
    );
    check(
      (await call("read", { limit: 1000 })).text === before,
      "a failed run changed the document",
    );

    const wanted = EXPECT[name].restyled.length;
    const ran = await call("run", {
      code: `let n = 0;
for (const b of doc.blocks()) {
  const level = /^heading ([123])$/.exec(b.style ?? "");
  if (level) { doc.setStyle(b.handle, "Heading " + (Number(level[1]) + 1)); n++; }
}
return [n, doc.updateFields({ contents: true }).rebuilt];`,
    });
    check(
      !ran.refused && ran.text.startsWith(`Returned: [${wanted},1]\nChanged ${wanted} blocks`),
      `the board report in one run: ${ran.text.slice(0, 200)}`,
    );
    const saved = await call("save", { path: `${name}.code.docx` });
    check(saved.text === `Saved d1 as ${name}.code.docx.`, `save said: ${saved.text}`);
    const { document: made } = await importDocx(
      new Uint8Array(readFileSync(join(work, `${name}.code.docx`))),
    );
    // What the script did is what the tools did: the same document, read both ways.
    const byTools = JSON.parse(readFileSync(join(out, `${name}-agent.expected.json`), "utf8"));
    check(
      JSON.stringify(expected(made)) === JSON.stringify(byTools),
      "the run's document differs from the tools'",
    );
    console.log(`${name}: done in one run call, saved`);
  } catch (error) {
    fail(error instanceof Error ? error.message : String(error));
  } finally {
    await client.close();
  }
  check(!stderr.trim(), `the server wrote to stderr with --code:\n${stderr}`);
}

/**
 * Page setup and untracked edits (43.3, ADR-0024): without `--untracked` what Word cannot track
 * is refused; with it, made and listed, beside a section's setup tracked as `w:sectPrChange`;
 * all read back from the saved file.
 */
async function pageSetup() {
  const name = "05-page-setup";
  copyFileSync(join(corpus, "05-business-letter.docx"), join(work, `${name}.docx`));
  for (const untracked of [false, true]) {
    const transport = new StdioClientTransport({
      command: process.execPath,
      args: [bin, "--root", work, "--author", AUTHOR, ...(untracked ? ["--untracked"] : [])],
      stderr: "pipe",
    });
    const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
    await client.connect(transport);
    try {
      const call = async (tool, args = {}) => {
        const result = await client.callTool({ name: tool, arguments: args });
        return { text: result.content[0]?.text ?? "", refused: result.isError === true };
      };
      await call("open", { path: `${name}.docx` });
      const settings = {
        pageColor: "FFF2CC",
        watermark: { text: "DRAFT" },
        hyphenation: true,
        properties: { title: "Letter" },
      };
      if (!untracked) {
        const no = await call("page_setup", settings);
        check(
          no.refused && no.text.startsWith("Word cannot track hyphenation, the page color"),
          `page_setup without --untracked: ${no.text}`,
        );
        const kept = await call("edit_style", { name: "Normal", text: { bold: true } });
        check(kept.refused, `edit_style without --untracked: ${kept.text}`);
        const look = await call("set_look", { theme: "harbor" });
        check(look.refused, `set_look without --untracked: ${look.text}`);
        await call("close", { discard: true });
        check(
          readFileSync(join(work, `${name}.docx`)).equals(
            readFileSync(join(corpus, "05-business-letter.docx")),
          ),
          "05: a refused page_setup touched the file",
        );
        continue;
      }
      const done = await call("page_setup", {
        ...settings,
        orientation: "landscape",
        margins: { top: 54 },
      });
      check(
        !done.refused &&
          done.text.includes("tracked change") &&
          /Untracked.*hyphenation, the page color, the watermark, the document.s properties/.test(
            done.text,
          ),
        `page_setup with --untracked: ${done.text}`,
      );
      // The document's theme and style set (55.5), before a style is changed: a set gives the text its own look. Not tracked either.
      const look = await call("set_look", { theme: "harbor", styleSet: "report" });
      check(
        !look.refused && /Untracked/.test(look.text) && /colors: harbor/.test(look.text),
        `set_look with --untracked: ${look.text}`,
      );
      // A style, and with it the text that uses it (50.8): not tracked either.
      const style = await call("edit_style", { name: "Normal", text: { font: "Georgia" } });
      const styles = await call("list_styles", { details: true });
      check(
        !style.refused && /Untracked/.test(style.text) && /Normal.*Georgia/.test(styles.text),
        `edit_style with --untracked: ${style.text}`,
      );
      // A list of its own look, tracked (51.6); then all of that list, which is not.
      const read = await call("read", {});
      const items = [...read.text.matchAll(/^\[(b\d+)\] [^\n]*: \S/gm)].slice(-2).map((m) => m[1]);
      const list = await call("format_paragraph", {
        handles: items,
        format: { list: { number: "(a)" } },
      });
      const again = await call("format_paragraph", {
        handles: items.slice(1),
        format: { list: { number: "I)" } },
      });
      check(
        !list.refused && !/Untracked/.test(list.text) && /\(b\)/.test(list.text),
        `a list of (a): ${list.text}`,
      );
      check(
        !again.refused && /Untracked.*list/.test(again.text) && /II\)/.test(again.text),
        `the list made I): ${again.text}`,
      );
      const saved = await call("save", {});
      check(saved.text === `Saved d1 as ${name}.agent.docx.`, `save said: ${saved.text}`);
      const { document: made } = await importDocx(
        new Uint8Array(readFileSync(join(work, `${name}.agent.docx`))),
      );
      const back = made.section ?? {};
      check(
        back.pageSize?.orientation === "landscape" && back.change?.author === AUTHOR,
        `05: the section's setup read back: ${JSON.stringify(back.pageSize)}, ${back.change?.author}`,
      );
      check(made.settings?.background?.color === "FFF2CC", "05: the page color read back");
      check(made.settings?.autoHyphenation === true, "05: hyphenation read back");
      const { document: original } = await importDocx(
        new Uint8Array(readFileSync(join(corpus, "05-business-letter.docx"))),
      );
      check(
        made.settings?.trackRevisions === original.settings?.trackRevisions,
        `05: the document's track setting changed: ${made.settings?.trackRevisions}`,
      );
      check(made.properties?.title === "Letter", "05: the title read back");
      check(
        made.numbering.abstracts.some((l) => l.levels[0]?.format === "upperRoman"),
        "05: the list read back",
      );
      const normal = made.styles.find((s) => s.name === "Normal");
      check(JSON.stringify(normal).includes('"ascii":"Georgia"'), "05: the style read back");
      check(made.theme?.colors.accent1 === "1F6E9C", "05: the theme read back");
      check(
        JSON.stringify(made.stories ?? {}).includes('"watermark"'),
        "05: the watermark read back",
      );
      console.log(`${name}: page setup tracked, settings untracked with --untracked, saved`);
    } catch (error) {
      fail(error instanceof Error ? error.message : String(error));
    } finally {
      await client.close();
    }
  }
}

/**
 * Insert's kinds (43.4): a table of contents, a page number in a footer, a cross-reference, an
 * equation from its linear form and a shape, each a tracked insertion read back from the saved
 * file, which rejecting every change takes out; a bookmark refused without `--untracked`.
 */
async function insertKinds() {
  const name = "04-insert-kinds";
  copyFileSync(join(corpus, "04-board-report.docx"), join(work, `${name}.docx`));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [bin, "--root", work, "--author", AUTHOR],
    stderr: "pipe",
  });
  const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
  await client.connect(transport);
  try {
    const call = async (tool, args = {}) => {
      const result = await client.callTool({ name: tool, arguments: args });
      return { text: result.content[0]?.text ?? "", refused: result.isError === true };
    };
    await call("open", { path: `${name}.docx` });
    const read = (await call("read", { headers: true })).text.split("\n");
    const handle = (pattern) =>
      /^\s*\[([bhf]\d+)\]/.exec(read.find((l) => pattern.test(l)) ?? "")?.[1];
    const first = handle(/^\[b\d+\]/);
    const heading = handle(/^\[b\d+\] heading 1:/);
    const footer = handle(/^\[f\d+\]/);
    const body = handle(/^\[b\d+\] Normal: \S/);
    check(
      first && heading && footer && body,
      `04: handles in the read:\n${read.slice(0, 12).join("\n")}`,
    );
    for (const [args, what] of [
      [{ handle: first, what: "table_of_contents", where: "before" }, "a table of contents"],
      [{ handle: footer, what: "page_number" }, "a page number"],
      [{ handle: body, what: "cross_reference", to: heading }, "a cross-reference"],
      [{ handle: body, what: "equation", math: "E=mc^2" }, "an equation"],
      [{ handle: body, what: "shape", geometry: "rightArrow", width: 72, height: 36 }, "a shape"],
    ]) {
      const done = await call("insert", args);
      check(!done.refused && done.text.includes("changed"), `04: insert ${what}: ${done.text}`);
    }
    // Without --untracked a bookmark is not offered: the tool's description names the option.
    const no = await call("insert", { handle: body, what: "bookmark", name: "Here" });
    const listed = (await client.listTools()).tools.find((t) => t.name === "insert");
    check(
      no.refused &&
        /must be one of/.test(no.text) &&
        /Bookmarks.*need --untracked/.test(listed?.description ?? ""),
      `04: a bookmark: ${no.text}`,
    );
    const saved = await call("save", {});
    check(saved.text === `Saved d1 as ${name}.agent.docx.`, `save said: ${saved.text}`);
    const bytes = new Uint8Array(readFileSync(join(work, `${name}.agent.docx`)));
    const { document: made } = await importDocx(bytes);
    const json = JSON.stringify(made);
    for (const code of ["TOC \\\\o", "REF _Ref", "PAGE"])
      check(json.includes(code), `04: the field ${code} read back`);
    check(
      /"type":"equation"[^}]*}[^\]]*"insertion"/.test(json),
      "04: the equation read back tracked",
    );
    check(/"geometry":"rightArrow"/.test(json), "04: the shape read back");
    const editor = createEditor({ document: made });
    editor.run(rejectAllChanges());
    const { document: original } = await importDocx(
      new Uint8Array(readFileSync(join(corpus, "04-board-report.docx"))),
    );
    const blocks = (document) => document.content.content.length;
    const after = editor.getDocument();
    check(blocks(after) === blocks(original), "04: rejecting every change left inserted blocks");
    check(
      !/"equation"|rightArrow/.test(JSON.stringify(after.content)),
      "04: a rejected equation or shape stayed",
    );
    console.log(
      `${name}: table of contents, page number, cross-reference, equation, shape tracked; bookmark refused`,
    );
  } catch (error) {
    fail(error instanceof Error ? error.message : String(error));
  } finally {
    await client.close();
  }
}

/**
 * Table Design and Layout (43.5): properties and borders tracked as Word tracks them; a column
 * inserted, which Word cannot track, refused without `--untracked` and made and listed with it;
 * read back from the saved file.
 */
async function tableLayout() {
  const name = "06-table-layout";
  const source = join(corpus, "06-price-schedule.docx");
  copyFileSync(source, join(work, `${name}.docx`));
  for (const untracked of [false, true]) {
    const transport = new StdioClientTransport({
      command: process.execPath,
      args: [bin, "--root", work, "--author", AUTHOR, ...(untracked ? ["--untracked"] : [])],
      stderr: "pipe",
    });
    const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
    await client.connect(transport);
    try {
      const call = async (tool, args = {}) => {
        const result = await client.callTool({ name: tool, arguments: args });
        return { text: result.content[0]?.text ?? "", refused: result.isError === true };
      };
      await call("open", { path: `${name}.docx` });
      const read = await call("read");
      const [, table, columns] =
        /^\[(b\d+)\] table, \d+ rows?, (\d+) columns?/m.exec(read.text) ?? [];
      check(!!table, `06: no table read: ${read.text.slice(0, 200)}`);
      const column = await call("edit_table", {
        handle: table,
        action: "insert_columns",
        column: 1,
      });
      if (!untracked) {
        check(
          column.refused &&
            /^Word cannot track the columns inserted.*--untracked/.test(column.text),
          `insert_columns without --untracked: ${column.text}`,
        );
        await call("close", { discard: true });
        check(readFileSync(join(work, `${name}.docx`)).equals(readFileSync(source)), "06: touched");
        continue;
      }
      check(
        !column.refused && /Untracked.*the columns inserted in table/.test(column.text),
        `insert_columns with --untracked: ${column.text}`,
      );
      const properties = await call("edit_table", {
        handle: table,
        action: "properties",
        properties: { alignment: "center", bandedRows: false, rowHeight: 18 },
      });
      check(!properties.refused, `properties: ${properties.text}`);
      const borders = await call("edit_table", {
        handle: table,
        action: "borders",
        borders: { sides: "outside", style: "double", width: 1.5 },
        row: 1,
      });
      check(!borders.refused, `borders: ${borders.text}`);
      const saved = await call("save", {});
      check(saved.text === `Saved d1 as ${name}.agent.docx.`, `save said: ${saved.text}`);
      const { document: made } = await importDocx(
        new Uint8Array(readFileSync(join(work, `${name}.agent.docx`))),
      );
      const back = made.content.content?.find((b) => b.type === "table");
      check(
        back?.attrs?.justification === "center" &&
          back.attrs.formatChange?.author === AUTHOR &&
          back.content?.[0]?.attrs?.formatChange?.author === AUTHOR &&
          back.content?.[0]?.content?.[0]?.attrs?.borders?.top?.style === "double",
        `06: the table's tracked properties read back: ${JSON.stringify(back?.attrs)}`,
      );
      check(
        back?.attrs?.grid?.length === Number(columns) + 1,
        `06: the inserted column read back: ${back?.attrs?.grid?.length}`,
      );
      console.log(`${name}: properties and borders tracked, a column untracked with --untracked`);
    } catch (error) {
      fail(error instanceof Error ? error.message : String(error));
    } finally {
      await client.close();
    }
  }
}

/**
 * Headers, notes and comments (43.6): a note's text read and edited, a different first page
 * turned on (tracked), and another author's comments listed, replied to and reopened, but not
 * deleted; all read back from the saved files.
 */
async function storiesAndComments() {
  copyFileSync(join(corpus, "09-pump-test-memo.docx"), join(work, "09-stories.docx"));
  copyFileSync(join(corpus, "02-services-agreement-redlined.docx"), join(work, "02-comments.docx"));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [bin, "--root", work, "--author", AUTHOR],
    stderr: "pipe",
  });
  const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
  await client.connect(transport);
  const reread = async (name) =>
    (await importDocx(new Uint8Array(readFileSync(join(work, `${name}.agent.docx`))))).document;
  try {
    const call = async (tool, args = {}) => {
      const result = await client.callTool({ name: tool, arguments: args });
      return { text: result.content[0]?.text ?? "", refused: result.isError === true };
    };
    await call("open", { path: "09-stories.docx" });
    const notes = (await call("read", { notes: true, limit: 1000 })).text;
    check(
      /^footnote 1, in \[b\d+\]:\n\[n1\] footnote text: \[note mark\] Procedure P-14, issue 3\.$/m.test(
        notes,
      ),
      `09: read notes: ${notes.slice(-400)}`,
    );
    const edited = await call("replace_text", {
      handle: "n1",
      find: "issue 3",
      replacement: "issue 4",
    });
    check(!edited.refused && edited.text.endsWith("issue 4."), `09: a note edited: ${edited.text}`);
    const first = await call("page_setup", { differentFirstPage: true });
    check(!first.refused && first.text.includes("tracked change"), `09: ${first.text}`);
    check(
      (await call("read", { headers: true, limit: 1000 })).text.includes(", first page:"),
      "09: the first page's header not read",
    );
    await call("save", {});
    const memo = await reread("09-stories");
    check(
      memo.section?.titlePage === true && memo.section?.change?.author === AUTHOR,
      `09: the different first page read back: ${JSON.stringify(memo.section?.change)}`,
    );
    const note = JSON.stringify(
      Object.values(memo.stories ?? {}).find((s) => JSON.stringify(s).includes("issue")),
    );
    check(
      note.includes('"insertion"') && note.includes(AUTHOR),
      "09: the note's tracked edit read back",
    );
    await call("close", { document: "d1" });

    await call("open", { path: "02-comments.docx" });
    const listed = await call("comment", { action: "list" });
    check(
      /^\[1\] Alice Martin \(2026-11-09\), on \[b\d+\] "forty-five \(45\) days": /.test(
        listed.text,
      ) && /^\[5\] resolved, Bob Chen/m.test(listed.text),
      `02: comment list: ${listed.text}`,
    );
    const reply = await call("comment", { action: "reply", id: 1, text: "Agreed: 45 days." });
    check(/^Replied to comment 1 as comment \d+\./.test(reply.text), `02: reply: ${reply.text}`);
    check(!(await call("comment", { action: "reopen", id: 5 })).refused, "02: reopen refused");
    const theirs = await call("comment", { action: "delete", id: 1 });
    check(
      theirs.refused && theirs.text.startsWith("Comment 1 is Alice Martin's"),
      `02: another's comment deleted without --review: ${theirs.text}`,
    );
    await call("save", {});
    const deal = await reread("02-comments");
    check(
      deal.comments.some(
        (c) => c.author === AUTHOR && c.parent === 1 && JSON.stringify(c).includes("45 days"),
      ),
      "02: the reply read back",
    );
    check(
      deal.comments.find((c) => c.id === 1) && !deal.comments.find((c) => c.id === 5)?.done,
      "02: the comments kept, thread 5 reopened",
    );
    console.log("09, 02: a note edited, a first page tracked, comments replied to, saved");
  } catch (error) {
    fail(error instanceof Error ? error.message : String(error));
  } finally {
    await client.close();
  }
}

/**
 * The rest (43.8): a heading moved with its content as a tracked move, a Replace All, the
 * exports beside the original, and a comparison of the original with the saved file, opened as
 * a new document and saved; each read back.
 */
async function rest() {
  const name = "06-rest";
  copyFileSync(join(corpus, "04-board-report.docx"), join(work, `${name}.docx`));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [bin, "--root", work, "--author", AUTHOR],
    stderr: "pipe",
  });
  const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
  await client.connect(transport);
  try {
    const call = async (tool, args = {}) => {
      const result = await client.callTool({ name: tool, arguments: args });
      return { text: result.content[0]?.text ?? "", refused: result.isError === true };
    };
    await call("open", { path: `${name}.docx` });
    const lines = (await call("read", { limit: 1000 })).text.split("\n");
    const handle = (end) => /^\[(b\d+)\]/.exec(lines.find((l) => l.endsWith(end)) ?? "")?.[1];
    const moved = await call("move_block", {
      handle: handle(": Costs"),
      to: handle(": Sales by region"),
      where: "before",
    });
    check(
      !moved.refused && moved.text.startsWith("Moved, as a tracked move:"),
      `06 move_block: ${moved.text}`,
    );
    const replaced = await call("replace_text", {
      find: "quarter",
      replacement: "period",
      everywhere: true,
      matchCase: false,
      wholeWord: true,
    });
    check(/^Replaced [1-9]\d* of/.test(replaced.text), `06 replace everywhere: ${replaced.text}`);
    for (const [format, extension] of [
      ["html", "html"],
      ["markdown", "md"],
      ["text", "txt"],
    ]) {
      const saved = await call("save", { format });
      check(
        saved.text.startsWith(`Saved d1 as ${name}.agent.${extension}.`) &&
          readFileSync(join(work, `${name}.agent.${extension}`), "utf8").includes("period"),
        `06 save ${format}: ${saved.text}`,
      );
    }
    check(
      (await call("save", {})).text === `Saved d1 as ${name}.agent.docx.`,
      "06: the .docx save",
    );
    const { document: made } = await importDocx(
      new Uint8Array(readFileSync(join(work, `${name}.agent.docx`))),
    );
    const moves = new Set();
    const walk = (node) => {
      for (const mark of node.marks ?? []) if (mark.attrs?.move) moves.add(mark.attrs.move);
      for (const child of node.content ?? []) walk(child);
    };
    walk(made.content);
    check(moves.size === 1, `06: the move read back as ${moves.size} moves`);
    const compared = await call("compare", { path: `${name}.docx`, with: `${name}.agent.docx` });
    check(compared.text.startsWith("Compared as d2."), `06 compare: ${compared.text.slice(0, 80)}`);
    check(
      (await call("save", { document: "d2" })).text === `Saved d2 as ${name}.agent-2.docx.`,
      "06: the comparison's save",
    );
    const { document: comparison } = await importDocx(
      new Uint8Array(readFileSync(join(work, `${name}.agent-2.docx`))),
    );
    check(
      JSON.stringify(comparison.content).includes('"deletion"'),
      "06: the comparison read back with its changes",
    );
    console.log(`${name}: moved, replaced everywhere, exported, compared, saved`);
  } catch (error) {
    fail(error instanceof Error ? error.message : String(error));
  } finally {
    await client.close();
  }
}

async function main() {
  rmSync(work, { recursive: true, force: true });
  mkdirSync(work, { recursive: true });
  mkdirSync(out, { recursive: true });
  for (const name of NAMES) copyFileSync(join(corpus, `${name}.docx`), join(work, `${name}.docx`));
  // A document beside the root: there, and not the server's to read.
  copyFileSync(join(corpus, "05-business-letter.docx"), join(dir, "outside.docx"));

  // ---- The command line.
  const { version } = JSON.parse(
    readFileSync(join(root, "packages", "mcp", "package.json"), "utf8"),
  );
  const said = run(["--version"]);
  check(said.status === 0 && said.stdout.trim() === version, `--version: ${said.stdout}`);
  const unknown = run(["--nope"]);
  check(
    unknown.status === 2 && !unknown.stdout && /Unknown argument/.test(unknown.stderr),
    "an unknown argument",
  );
  const drive = run(["--root", parse(work).root]);
  check(
    drive.status === 1 && !drive.stdout && /whole drive/.test(drive.stderr),
    "a whole drive as root",
  );
  const nobody = run(["--root", work, "--author", ""]);
  check(nobody.status === 1 && !nobody.stdout && /--author/.test(nobody.stderr), "an empty author");

  // ---- What is not a message, to the process itself: it answers, goes on, and ends at the
  // end of its input, by itself.
  const ping = '{"jsonrpc":"2.0","id":7,"method":"ping"}';
  const ended = await started(
    ["--root", work],
    ["not json", "[]", "{}", '{"jsonrpc":"2.0","id":1}', ping],
  );
  check(
    ended.code === 0 && ended.signal === null,
    `the server's end: code ${ended.code}, signal ${ended.signal}`,
  );
  check(
    ended.stdout.trim().split("\n").at(-1) === '{"jsonrpc":"2.0","id":7,"result":{}}',
    "a ping after what is not a message",
  );
  check(ended.stderr === "", `stderr: ${ended.stderr}`);

  // ---- The tasks, by the SDK's client.
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [bin, "--root", work, "--author", AUTHOR],
    stderr: "pipe",
  });
  let stderr = "";
  transport.stderr?.on("data", (chunk) => {
    stderr += chunk;
  });
  const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
  await client.connect(transport);
  try {
    /** A tool call that must go through: its text. */
    const call = async (name, args = {}) => {
      const result = await client.callTool({ name, arguments: args });
      const text = result.content[0]?.text ?? "";
      if (result.isError) throw new Error(`${name} ${JSON.stringify(args)}: ${text}`);
      return text;
    };
    /** A tool call that must be refused, with a message that starts so. */
    const refused = async (name, args, start, what) => {
      const result = await client.callTool({ name, arguments: args });
      const text = result.content[0]?.text ?? "";
      check(result.isError === true && text.startsWith(start), `${what}: ${text}`);
    };
    /** The handle of the one line of a read that holds `text`. */
    const handleOf = async (document, text) => {
      const lines = (await call("read", { document, limit: 1000 }))
        .split("\n")
        .filter((line) => line.includes(text));
      if (lines.length !== 1) throw new Error(`${lines.length} lines hold ${JSON.stringify(text)}`);
      return /^\[(b\d+)\]/.exec(lines[0])[1];
    };

    /** Each task's steps through the tools: the same as `agent-roundtrip.mjs`'s through the library. */
    const RUN = {
      async "03-offer-letter-template"(document) {
        await call("fill_control", { document, name: "offer_date", value: "2026-12-01" });
        await call("fill_control", { document, name: "position", value: "Senior Data Engineer" });
        await call("fill_control", { document, name: "salary", value: "72,000" });
        await call("fill_control", { document, name: "remote", value: true });
        const fields = await call("update_fields", {
          document,
          data: { CandidateFirstName: "Ada", StartDate: "5 January 2027" },
        });
        check(/^2 fields updated/.test(fields), `03 fields: ${fields}`);
      },
      async "01-mutual-nda"(document) {
        const term = await handleOf(document, "continues for a period of three (3) years");
        await call("replace_text", {
          document,
          handle: term,
          find: "three (3) years",
          replacement: "five (5) years",
        });
        await call("comment", { document, handle: term, text: COMMENT, on: "five (5) years" });
        await call("replace_text", {
          document,
          handle: await handleOf(document, 'each a "Party"'),
          find: '"Party"',
          replacement: '"Signatory"',
        });
        await call("insert_paragraphs", {
          document,
          handle: await handleOf(document, "Clause headings do not affect"),
          paragraphs: [
            "A reference to a statute includes that statute as amended from time to time.",
          ],
        });
        await call("delete_block", {
          document,
          handle: await handleOf(document, "the existence and terms of the discussions"),
        });
      },
      async "04-board-report"(document) {
        const lines = (await call("read", { document, limit: 1000 })).split("\n");
        let restyled = 0;
        for (const line of lines) {
          const heading = /^\[(b\d+)\] heading ([123])[,:]/.exec(line);
          if (!heading) continue;
          restyled++;
          await call("set_style", {
            document,
            handle: heading[1],
            style: `Heading ${Number(heading[2]) + 1}`,
          });
        }
        const wanted = EXPECT["04-board-report"].restyled.length;
        check(restyled === wanted, `04: ${restyled} headings restyled, not ${wanted}`);
        // The Font and Paragraph dialogs' options (43.2): tracked formatting, the text the same.
        const ask = await handleOf(document, "The Board is asked to approve");
        await call("format_text", {
          document,
          handle: ask,
          format: { smallCaps: true, underline: "double", spacing: 0.5, language: "en-GB" },
        });
        await call("format_paragraph", {
          document,
          handles: [ask],
          format: {
            lineSpacing: { atLeast: 14 },
            indentLeft: 18,
            firstLine: -18,
            keepWithNext: true,
            noHyphenation: true,
            tabs: { set: [{ position: 144, alignment: "right", leader: "dot" }] },
            borders: { sides: ["bottom"] },
            shading: "F2F2F2",
          },
        });
        // The table of contents built again: at least a field changed.
        const fields = await call("update_fields", { document, contents: true });
        check(/^[1-9]\d* fields? updated/.test(fields), `04 fields: ${fields}`);
      },
    };

    const { tools } = await client.listTools();
    check(tools.map((t) => t.name).join() === TOOLS.join(), `tools: ${tools.map((t) => t.name)}`);

    // The file rules, through a real process on a real folder. Each file is there to be found:
    // only the rule keeps it from being read.
    const relative = "A path is relative to the server's folder";
    await refused("open", { path: join(dir, "outside.docx") }, relative, "an absolute path");
    await refused("open", { path: "../outside.docx" }, relative, "a path up");
    await refused("open", { path: "nope.docx" }, "There is no file", "a missing file");

    for (const name of NAMES) {
      const original = readFileSync(join(work, `${name}.docx`));
      const document = /as (d\d+)\./.exec(await call("open", { path: `${name}.docx` }))[1];
      await RUN[name](document);
      await refused(
        "save",
        { document, path: `${name}.docx` },
        `"${name}.docx" exists`,
        "a save over the original",
      );
      await refused("save", { document, path: "../out.docx" }, relative, "a save up");
      const saved = await call("save", { document });
      check(saved === `Saved ${document} as ${name}.agent.docx.`, `save said: ${saved}`);
      await call("close", { document });
      check(
        readFileSync(join(work, `${name}.docx`)).equals(original),
        `${name}: the original changed`,
      );

      // What was saved, read again by Foli: a document with changes, all the author's.
      const bytes = readFileSync(join(work, `${name}.agent.docx`));
      const { document: made } = await importDocx(new Uint8Array(bytes));
      const authors = new Set();
      const walk = (node) => {
        for (const mark of node.marks ?? []) if (mark.attrs?.author) authors.add(mark.attrs.author);
        for (const change of Object.values(node.attrs?.revision ?? {})) authors.add(change.author);
        if (node.attrs?.formatChange) authors.add(node.attrs.formatChange.author);
        for (const child of node.content ?? []) walk(child);
      };
      walk(made.content);
      check(
        [...authors].join() === AUTHOR,
        `${name}: changes by ${[...authors].join(", ") || "nobody"}`,
      );
      const reads = expected(made);
      check(
        JSON.stringify(reads.accepted) !== JSON.stringify(reads.rejected) || authors.size > 0,
        `${name}: nothing changed`,
      );
      check(
        createEditor({ document: made }).getDocument().comments.length ===
          (EXPECT[name].comment ? 1 : 0),
        `${name}: comments`,
      );
      writeFileSync(join(out, `${name}-agent.docx`), bytes);
      writeFileSync(
        join(out, `${name}-agent.expected.json`),
        `${JSON.stringify(reads, null, 2)}\n`,
      );
      console.log(`${name}: done through the server, saved`);
    }
    check((await call("list_documents")) === "No document is open.", "documents left open");
  } catch (error) {
    fail(error instanceof Error ? error.message : String(error));
  } finally {
    await client.close();
  }
  check(!stderr.trim(), `the server wrote to stderr:\n${stderr}`);
  await codeMode();
  await pageSetup();
  await insertKinds();
  await objects();
  await tableLayout();
  await storiesAndComments();
  await rest();
}

/**
 * Objects (43.7): read names them; a text box's text is edited tracked, an equation deleted
 * tracked, a picture sized and wrapped only with `--untracked`; all read back from the saved
 * files.
 */
async function objects() {
  for (const [file, name] of [
    ["07-picture-report", "07-objects"],
    ["11-text-box-flyer", "11-objects"],
    ["13-equations", "13-objects"],
  ])
    copyFileSync(join(corpus, `${file}.docx`), join(work, `${name}.docx`));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [bin, "--root", work, "--author", AUTHOR, "--untracked"],
    stderr: "pipe",
  });
  const client = new Client({ name: "mcp-roundtrip", version: "0.0.0" });
  await client.connect(transport);
  const call = async (tool, args = {}) => {
    const result = await client.callTool({ name: tool, arguments: args });
    return { text: result.content[0]?.text ?? "", refused: result.isError === true };
  };
  const back = async (name) => {
    check(!(await call("save", {})).refused, `${name}: saved`);
    await call("close", {});
    const { document } = await importDocx(
      new Uint8Array(readFileSync(join(work, `${name}.agent.docx`))),
    );
    return { doc: createEditor({ document }).state.doc, document };
  };
  const changes = (doc) => {
    const kinds = [];
    doc.descendants((node) => {
      for (const mark of node.marks)
        if (mark.type.name === "insertion" || mark.type.name === "deletion")
          kinds.push(`${mark.type.name} ${node.type.name}`);
    });
    return kinds;
  };
  try {
    await call("open", { path: "07-objects.docx" });
    check((await call("read")).text.includes("[picture o1: Bar chart"), "07: read names o1");
    const sized = await call("object", { handle: "o1", width: 120, wrap: "square" });
    check(
      !sized.refused && /Untracked.*the size of o1, the wrapping of o1/.test(sized.text),
      `07: object said ${sized.text}`,
    );
    let picture = null;
    (await back("07-objects")).doc.descendants((node) => {
      if (node.type.name === "picture" && !picture) picture = node;
    });
    check(
      picture?.attrs.width === 120 * 12_700 && picture?.attrs.float?.wrap === "square",
      `07: the picture's size and wrapping read back: ${picture?.attrs.width}`,
    );

    await call("open", { path: "11-objects.docx" });
    check(/\ntext box o1:\n\[t1\] /.test((await call("read")).text), "11: a text box's text read");
    check(
      !(await call("replace_text", { handle: "t1", find: "Programme", replacement: "Plan" }))
        .refused,
      "11: a text box's text replaced",
    );
    // The change is in the text box's story, not the body.
    const eleven = await back("11-objects");
    const story = JSON.stringify(eleven.document.stories);
    check(
      changes(eleven.doc).length === 0 &&
        story.includes('"text":"Plan"') &&
        story.includes('"insertion"'),
      "11: the text box's tracked change read back",
    );

    await call("open", { path: "13-objects.docx" });
    check(!(await call("object", { handle: "o11", delete: true })).refused, "13: deleted");
    const thirteen = changes((await back("13-objects")).doc);
    check(
      thirteen.join() === "deletion equation",
      `13: the equation's deletion read back: ${thirteen}`,
    );
    console.log("objects: read named, sized untracked, text box and equation tracked, saved");
  } catch (error) {
    fail(error instanceof Error ? error.message : String(error));
  } finally {
    await client.close();
  }
}

try {
  await main();
} catch (error) {
  fail(error instanceof Error ? (error.stack ?? error.message) : String(error));
} finally {
  if (!given) rmSync(dir, { recursive: true, force: true });
}
console.log(failures ? `${failures} failed` : "mcp-roundtrip: all passed");
process.exit(failures ? 1 : 0);
