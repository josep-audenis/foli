/**
 * The docs site's pages, in nav order (`build.ts` renders them at build time). A page is a
 * markdown file of the repository, an API report, the changelogs, or a live example
 * (`src/examples/<name>.md` beside `<name>.tsx`); a package's README is the guide
 * `/docs/guides/<package>/`. Adding a page: add the file, then one entry here.
 */
export type Entry =
  /** `title` in place of the file's first heading (a package README's is its package name). */
  | { md: string; title?: string }
  | { api: "core" | "view" | "react" | "docx" | "pdf" | "agent" | "collab" }
  | { changelog: true }
  | { example: string };

export interface Group {
  title: string;
  entries: Entry[];
}

export const NAV: Group[] = [
  { title: "Start", entries: [{ md: "docs/getting-started.md" }, { md: "docs/limitations.md" }] },
  {
    title: "Components",
    entries: [
      { md: "docs/components/overview.md" },
      { md: "docs/components/editor.md" },
      { md: "docs/components/canvas-and-hooks.md" },
      { md: "docs/components/toolbar.md" },
      { md: "docs/components/menus.md" },
      { md: "docs/components/comments.md" },
      { md: "docs/components/navigation.md" },
      { md: "docs/components/styles.md" },
      { md: "docs/components/ruler-and-status-bar.md" },
      { md: "docs/components/backstage-and-print.md" },
    ],
  },
  {
    title: "Guides",
    entries: [
      { md: "docs/styling.md" },
      { md: "docs/guides/theming.md" },
      { md: "docs/guides/localization.md" },
      { md: "docs/guides/extensions.md" },
      { md: "docs/keyboard.md" },
      { md: "docs/document-model.md" },
      { md: "docs/pagination.md" },
      { md: "packages/docx/README.md", title: "DOCX" },
      { md: "packages/pdf/README.md", title: "PDF" },
      { md: "packages/agent/README.md", title: "Agents" },
      { md: "packages/mcp/README.md", title: "MCP server" },
      { md: "docs/guides/agent-parity.md" },
      { md: "docs/guides/collaboration.md" },
      { md: "docs/guides/migrating-from-0x.md" },
    ],
  },
  {
    title: "Examples",
    entries: [{ example: "editor" }, { example: "custom-node" }, { example: "plugin" }],
  },
  {
    title: "Reference",
    entries: [
      { md: "docs/api.md" },
      { md: "docs/deprecation.md" },
      { api: "react" },
      { api: "core" },
      { api: "view" },
      { api: "docx" },
      { api: "pdf" },
      { api: "agent" },
      { api: "collab" },
      { changelog: true },
    ],
  },
];
