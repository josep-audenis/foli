import { describe, expect, it } from "vitest";
import { DEFAULT_SETTINGS } from "../document.js";
import type { NodeJSON } from "../model/index.js";
import { createDocument, type FoliDocument, parseDocument } from "../v3/document.js";
import { exportHtml, exportMarkdown, exportText } from "./index.js";

/** A document from 0.2.0's content (headings and lists), as the migration makes it. */
const fromV2 = (content: unknown[]): FoliDocument =>
  parseDocument({
    schemaVersion: 2,
    settings: DEFAULT_SETTINGS,
    content: { type: "doc", content },
  });

const p = (...content: NodeJSON[]): NodeJSON => ({ type: "paragraph", content });
const t = (text: string, ...marks: NodeJSON["marks"] & object): NodeJSON => ({
  type: "text",
  text,
  ...(marks.length ? { marks } : {}),
});
const body = (html: string) => html.slice(html.indexOf("<body>\n") + 7, html.indexOf("\n</body>"));

const sample = fromV2([
  { type: "heading", attrs: { level: 1 }, content: [{ type: "text", text: "Plan" }] },
  {
    type: "paragraph",
    content: [
      { type: "text", text: "A " },
      { type: "text", text: "bold", marks: [{ type: "bold" }] },
      { type: "text", text: " and " },
      {
        type: "text",
        text: "linked",
        marks: [{ type: "link", attrs: { href: "https://e.org/a(b)" } }],
      },
      { type: "text", text: " word." },
    ],
  },
  {
    type: "bulletList",
    content: [
      {
        type: "listItem",
        content: [{ type: "paragraph", content: [{ type: "text", text: "one" }] }],
      },
      {
        type: "listItem",
        content: [
          { type: "paragraph", content: [{ type: "text", text: "two" }] },
          {
            type: "orderedList",
            attrs: { start: 3 },
            content: [
              {
                type: "listItem",
                content: [{ type: "paragraph", content: [{ type: "text", text: "inner" }] }],
              },
            ],
          },
        ],
      },
    ],
  },
]);

describe("exportHtml (37.1)", () => {
  it("writes headings, emphasis, links and nested lists", () => {
    const { content, dropped } = exportHtml(sample);
    expect(content.startsWith("<!DOCTYPE html>")).toBe(true);
    expect(content).toContain("<title>Plan</title>");
    expect(body(content)).toBe(
      [
        "<h1>Plan</h1>",
        '<p>A <strong>bold</strong> and <a href="https://e.org/a(b)">linked</a> word.</p>',
        "<ul><li>one",
        "</li><li>two",
        '<ol start="3"><li>inner',
        "</li></ol>",
        "</li></ul>",
      ].join("\n"),
    );
    // The heading's and the link's look are theirs: nothing is lost.
    expect(dropped).toEqual([]);
  });

  it("escapes text, leaves out unsafe links and pictures without a URL", () => {
    const doc = createDocument({
      type: "doc",
      content: [
        p(t("<b>&"), t("x", { type: "link", attrs: { href: "javascript:alert(1)" } }), {
          type: "picture",
          attrs: { resource: "r1", width: 952500, height: 476250, alt: 'a "q"' },
        }),
      ],
    });
    doc.resources = { r1: { contentType: "image/png", size: 1, part: "word/media/image1.png" } };
    expect(body(exportHtml(doc).content)).toBe("<p>&lt;b&gt;&amp;x</p>");
    expect(exportHtml(doc).dropped).toEqual(["pictures", "links"]);
    const shown = exportHtml(doc, { picture: (key) => `/media/${key}.png` });
    expect(body(shown.content)).toBe(
      '<p>&lt;b&gt;&amp;x<img src="/media/r1.png" alt="a &quot;q&quot;" width="100" height="50"></p>',
    );
    // An app's URL that could run code is not written.
    expect(body(exportHtml(doc, { picture: () => "javascript:x" }).content)).toBe(
      "<p>&lt;b&gt;&amp;x</p>",
    );
  });

  it("writes a table's header rows and merged cells", () => {
    const cell = (text: string, attrs?: Record<string, unknown>): NodeJSON => ({
      type: "tableCell",
      ...(attrs ? { attrs } : {}),
      content: [p(...(text ? [t(text)] : []))],
    });
    const doc = createDocument({
      type: "doc",
      content: [
        {
          type: "table",
          attrs: { grid: [1000, 1000, 1000] },
          content: [
            { type: "tableRow", attrs: { header: true }, content: [cell("H", { gridSpan: 3 })] },
            {
              type: "tableRow",
              content: [cell("a", { vMerge: "restart" }), cell("b"), cell("c")],
            },
            { type: "tableRow", content: [cell("", { vMerge: "continue" }), cell("d"), cell("e")] },
          ],
        },
        p(),
      ],
    });
    const html = body(exportHtml(doc).content);
    expect(html).toContain('<thead>\n<tr><th colspan="3"><p>H</p></th></tr>\n</thead>');
    expect(html).toContain(
      '<tr><td rowspan="2"><p>a</p></td><td><p>b</p></td><td><p>c</p></td></tr>',
    );
    expect(html).toContain("<tr><td><p>d</p></td><td><p>e</p></td></tr>");
    const md = exportMarkdown(doc);
    expect(md.content).toBe("| H |  |  |\n| --- | --- | --- |\n| a | b | c |\n|  | d | e |\n");
    expect(md.dropped).toContain("tableLayout");
    expect(exportText(doc).content).toBe("H\na\tb\tc\n\td\te\n\n");
  });

  it("shows tracked changes as final, original or marked", () => {
    const ins = { type: "insertion", attrs: { id: 1, author: "A" } };
    const del = { type: "deletion", attrs: { id: 2, author: "A" } };
    const doc = createDocument({ type: "doc", content: [p(t("old", del), t("new", ins), t("!"))] });
    expect(body(exportHtml(doc).content)).toBe("<p>new!</p>");
    expect(body(exportHtml(doc, { changes: "original" }).content)).toBe("<p>old!</p>");
    expect(body(exportHtml(doc, { changes: "shown" }).content)).toBe(
      "<p><del>old</del><ins>new</ins>!</p>",
    );
    expect(exportText(doc).dropped).toEqual(["trackedChanges"]);
  });

  it("lists comments after the text when asked, with their replies", () => {
    const doc = createDocument({
      type: "doc",
      content: [
        p(
          { type: "commentStart", attrs: { id: 1 } },
          t("text"),
          { type: "commentEnd", attrs: { id: 1 } },
          { type: "commentReference", attrs: { id: 1 } },
        ),
      ],
    });
    doc.comments = [
      { id: 1, author: "Ann", content: [p(t("Why?"))] },
      { id: 2, author: "Bo", parent: 1, content: [p(t("Because."))] },
    ];
    expect(exportHtml(doc).dropped).toEqual(["comments"]);
    expect(exportText(doc).content).toBe("text\n");
    const html = body(exportHtml(doc, { comments: true }).content);
    expect(html).toContain('text<sup><a href="#comment-1" id="comment-1-ref">[1]</a></sup>');
    expect(html).toContain('<p><a href="#comment-1-ref">[1]</a> <strong>Ann</strong>: Why?</p>');
    expect(html).toContain(
      '<p><a href="#comment-2-ref">[2]</a> <strong>Bo</strong> (1): Because.</p>',
    );
    expect(exportText(doc, { comments: true }).content).toBe(
      "text[c1]\n\n[c1] Ann: Why?\n[c2] Bo (c1): Because.\n",
    );
    expect(exportMarkdown(doc, { comments: true }).content).toBe(
      "text[^c1]\n\n[^c1]: **Ann**: Why?\n\n[^c2]: **Bo** ([^c1]): Because.\n",
    );
  });

  it("writes a field's result, not its code, and leaves hidden text out", () => {
    const doc = createDocument({
      type: "doc",
      content: [
        p(
          { type: "fieldStart" },
          { type: "fieldCode", attrs: { text: " PAGE " } },
          { type: "fieldSeparator" },
          t("7"),
          { type: "fieldEnd" },
          t(" secret", { type: "hidden" }),
        ),
      ],
    });
    expect(exportText(doc).content).toBe("7\n");
    expect(exportText(doc).dropped).toEqual(["fields", "hiddenText"]);
  });
});

describe("exportMarkdown (37.1)", () => {
  it("writes headings, emphasis, links and nested lists", () => {
    expect(exportMarkdown(sample).content).toBe(
      [
        "# Plan",
        "",
        "A **bold** and [linked](<https://e.org/a(b)>) word.",
        "",
        "- one",
        "- two",
        "  3. inner",
        "",
      ].join("\n"),
    );
  });

  it("escapes Markdown's characters and keeps emphasis off spaces", () => {
    const doc = createDocument({
      type: "doc",
      content: [
        p(t("1. *not* a list # | ~ \\")),
        p(
          t("a "),
          t("bold ", { type: "bold" }),
          t("both", { type: "bold" }, { type: "italic" }),
          t(" end"),
        ),
        p(t("- dash")),
        p(t("    indented")),
      ],
    });
    expect(exportMarkdown(doc).content).toBe(
      [
        "1\\. \\*not\\* a list \\# \\| \\~ \\\\",
        "",
        "a **bold *both*** end",
        "",
        "\\- dash",
        "",
        "indented",
        "",
      ].join("\n"),
    );
  });

  it("says what it leaves out: underline, alignment, line breaks kept", () => {
    const doc = createDocument({
      type: "doc",
      content: [
        {
          type: "paragraph",
          attrs: { justification: "center" },
          content: [t("u", { type: "underline" }), { type: "hardBreak" }, t("next")],
        },
      ],
    });
    const { content, dropped } = exportMarkdown(doc);
    expect(content).toBe("u\\\nnext\n");
    expect(dropped).toEqual(["formatting"]);
    expect(body(exportHtml(doc).content)).toBe(
      '<p style="text-align: center"><u>u</u><br>next</p>',
    );
    expect(exportHtml(doc).dropped).toEqual([]);
  });
});

describe("exportText (37.1)", () => {
  it("writes list markers and headings as text", () => {
    expect(exportText(sample).content).toBe(
      "Plan\nA bold and linked word.\n•\tone\n•\ttwo\n3.\tinner\n",
    );
    expect(exportText(sample).dropped).toEqual(["formatting", "links"]);
  });
});
