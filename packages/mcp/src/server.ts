import { Documents } from "./documents.js";
import { type FileRules, fileRules } from "./files.js";
import type { ServerOptions } from "./protocol.js";
import { SANDBOX_LIMITS } from "./sandbox.js";
import { INSTRUCTIONS, tools } from "./tools.js";

export interface FoliServerOptions {
  /** The folder files are read from and written to; nothing outside it is touched. */
  root: string;
  /** Whether a save may write over a file the server did not write itself. Default false. */
  overwrite?: boolean;
  /** Whose tracked changes and comments the edits are. Default: the client's name, or "Agent". */
  author?: string;
  /**
   * Code mode (ADR-0010): a `run` tool that takes a script over a document, run in a sandbox.
   * Default false.
   */
  code?: boolean;
  /**
   * Review (23.8): the `review` tool lists, accepts and rejects the documents' tracked changes,
   * anyone's. Default false: the model's edits are proposals for a person to decide.
   */
  review?: boolean;
  /**
   * Untracked edits (ADR-0024): what Word cannot track (the page color, the watermark, the
   * document's properties and settings) is made, untracked, and listed in the answer. Default
   * false: refused, so every edit is a change a person accepts or rejects.
   */
  untracked?: boolean;
  version: string;
  log?: (message: string) => void;
}

/**
 * @internal
 * A name fit to stand beside every change in Word and to be written to a `.docx`: one line,
 * no control characters, no half of a character, at most 60 characters. "" when nothing is left.
 */
export const authorName = (name: string) =>
  [
    ...name
      // biome-ignore lint/suspicious/noControlCharactersInRegex: control characters are what goes
      .replace(/[\u0000-\u001F\u007F-\u009F\u2028\u2029]+/g, " ")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .replace(/\s+/g, " ")
      .trim(),
  ]
    .slice(0, 60)
    .join("");

/** The server's options for `serve`: Foli's tools over the documents under `root`. */
export function foliServer(options: FoliServerOptions): ServerOptions {
  const rules: FileRules = fileRules(options.root, options.overwrite ?? false);
  let client: string | undefined;
  const given = options.author === undefined ? "" : authorName(options.author);
  if (options.author !== undefined && !given)
    throw new Error("--author needs a name that can be written beside a change");
  const documents = new Documents(rules, () => given || client || "Agent", undefined, {
    review: options.review === true,
    untracked: options.untracked === true,
  });
  return {
    name: "foli",
    version: options.version,
    instructions: INSTRUCTIONS,
    tools: tools(
      documents,
      options.code ? SANDBOX_LIMITS : false,
      options.review === true,
      options.untracked === true,
    ),
    onClient: (name) => {
      client = authorName(name) || undefined;
    },
    ...(options.log ? { log: options.log } : {}),
  };
}

/** @internal */
export const USAGE = `foli-mcp: an MCP server that reads and edits .docx files, every edit a tracked change.

Usage: foli-mcp [--root <folder>] [--author <name>] [--overwrite] [--code] [--review] [--untracked]

  --root <folder>   The folder files are read from and written to. Default: where it is started.
  --author <name>   Whose tracked changes the edits are. Default: the client's name.
  --overwrite       Let save write over existing files, the original included.
  --code            Add the run tool: a script the model writes, run in a sandbox.
  --review          Add the review tool: list, accept and reject tracked changes, anyone's.
  --untracked       Let the tools make what Word cannot track (page color, watermark,
                    properties), untracked, each listed in the answer.
  --version, --help

It speaks the Model Context Protocol on stdin and stdout: an MCP client starts it.`;

/** @internal The command line's arguments as options, or what to print and the exit code. */
export function parseArgs(argv: readonly string[]):
  | {
      root: string;
      overwrite: boolean;
      code: boolean;
      review: boolean;
      untracked: boolean;
      author?: string;
    }
  | { print: string; code: number } {
  let root = ".";
  let author: string | undefined;
  let overwrite = false;
  let code = false;
  let review = false;
  let untracked = false;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === "--help" || arg === "-h") return { print: USAGE, code: 0 };
    if (arg === "--version" || arg === "-v") return { print: "", code: 0 };
    if (arg === "--overwrite") overwrite = true;
    else if (arg === "--code") code = true;
    else if (arg === "--review") review = true;
    else if (arg === "--untracked") untracked = true;
    else if (arg === "--root" || arg === "--author") {
      const value = argv[++i];
      if (value === undefined) return { print: `${arg} needs a value.\n\n${USAGE}`, code: 2 };
      if (arg === "--root") root = value;
      else author = value;
    } else return { print: `Unknown argument: ${arg}\n\n${USAGE}`, code: 2 };
  }
  // An author given is an author to check, an empty one too.
  return { root, overwrite, code, review, untracked, ...(author === undefined ? {} : { author }) };
}
