/**
 * HTML, Markdown and text export (37.1) on the corpus: Word's own documents read by import, each
 * export keeping what its format holds and naming what it left out.
 */
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { exportHtml, exportMarkdown, exportText, type FoliDocument } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { importDocx } from "./index.js";

const read = async (name: string): Promise<FoliDocument> =>
  (
    await importDocx(
      new Uint8Array(
        readFileSync(join(import.meta.dirname, "..", "..", "..", "corpus", "word", name)),
      ),
    )
  ).document;

describe("exports of the corpus (37.1)", () => {
  it("01: numbered headings and clauses keep Word's numbers; the signature table", async () => {
    const doc = await read("01-mutual-nda.docx");
    const html = exportHtml(doc).content;
    expect(html).toContain("<h1>1. Definitions and interpretation</h1>");
    // "1.1" and "(a)" are no list's numbers: written as the paragraph's text.
    expect(html).toMatch(/<p[^>]*>1\.1 In this Agreement/);
    expect(html).toMatch(/<p[^>]*>\(a\) &quot;<strong>Confidential Information<\/strong>&quot;/);
    expect(html).toContain(
      "<td><p><strong>For and on behalf of Northwind Traders Limited</strong></p></td>",
    );
    const md = exportMarkdown(doc).content;
    expect(md).toContain("# 1. Definitions and interpretation\n");
    expect(md).toContain("\n1\\.1 In this Agreement the following definitions apply:\n");
    expect(md).toContain("| **For and on behalf of Northwind Traders Limited** |");
    const text = exportText(doc).content;
    expect(text).toContain("\n1.1\tIn this Agreement");
    expect(text).toContain("Name: Jane Ellis\tName: Carlos Ruiz\n");
    expect(exportText(doc).dropped).toEqual(
      expect.arrayContaining(["formatting", "headersFooters", "fields"]),
    );
  });

  it("02: tracked changes as final or shown; comments with their replies", async () => {
    const doc = await read("02-services-agreement-redlined.docx");
    expect(exportHtml(doc).content).not.toContain("<del>");
    const shown = exportHtml(doc, { changes: "shown", comments: true }).content;
    expect(shown).toContain("<del>");
    expect(shown).toContain("<ins>");
    expect(shown).toMatch(/<strong>Bob Chen<\/strong> \(1\): We can accept 45 days/);
    const md = exportMarkdown(doc, { comments: true });
    expect(md.content).toContain("- design and implementation of the Customer's data platform;\n");
    expect(md.content).toContain("[^c2]: **Bob Chen** ([^c1]): We can accept 45 days");
    expect(md.dropped).toContain("trackedChanges");
    expect(exportText(doc).dropped).toContain("comments");
  });

  it("04: bullets, numbered lists, footnotes, the table of contents' text", async () => {
    const doc = await read("04-board-report.docx");
    const html = exportHtml(doc).content;
    expect(html).toContain("<ul><li>Revenue: EUR 48.3 million (+14%)");
    expect(html).toContain("<ol><li>four data engineers for the platform programme;");
    expect(html).toMatch(/<h3><span id="_Toc\d+"><\/span>Staff costs<\/h3>/);
    expect(html).toMatch(/11\.2%<sup><a href="#footnote-1" id="footnote-1-ref">1<\/a><\/sup>/);
    expect(html).toContain('<section class="footnotes">');
    // The table of contents' field result, not its code; its headings' bookmarks as ids.
    expect(html).toContain("<p>Executive summary\t3</p>");
    expect(html).not.toContain("TOC \\o");
    const md = exportMarkdown(doc).content;
    expect(md).toContain(
      "\n1. four data engineers for the platform programme;\n2. eight warehouse staff",
    );
    expect(md).toContain("[^1]: Operating margin before exceptional items");
    expect(exportText(doc).content).toContain("Operating margin improved to 11.2%[1].");
  });

  it("06: a long table with merged cells", async () => {
    const doc = await read("06-price-schedule.docx");
    const html = exportHtml(doc).content;
    expect(html).toMatch(/<td rowspan="\d+"><p>Hardware<\/p><\/td>/);
    const md = exportMarkdown(doc);
    expect(md.content).toContain(
      "| Category | Item | Unit | Qty | Price |\n| --- | --- | --- | --- | --- |",
    );
    expect(md.dropped).toContain("tableLayout");
  });

  it("07: pictures from the app's URLs, with their alt text", async () => {
    const doc = await read("07-picture-report.docx");
    expect(exportHtml(doc).dropped).toContain("pictures");
    const html = exportHtml(doc, { picture: (key) => `media/${key}` });
    expect(html.dropped).not.toContain("pictures");
    expect(html.content).toMatch(/<img src="media\/[^"]+" alt="[^"]+" width="\d+" height="\d+">/);
    expect(exportMarkdown(doc, { picture: (key) => `media/${key}` }).content).toMatch(
      /!\[[^\]]+\]\(<media\/[^>]+>\)/,
    );
  });

  it("11: text boxes' text after the paragraph they are anchored in", async () => {
    const doc = await read("11-text-box-flyer.docx");
    const md = exportMarkdown(doc);
    expect(md.content).toContain("**Programme**");
    expect(md.content).toContain("*Everyone is welcome: bring a friend.*");
    expect(md.dropped).toContain("drawings");
  });

  it("13: equations as their characters", async () => {
    const doc = await read("13-equations.docx");
    const text = exportText(doc);
    expect(text.content).toContain("sin2θ+cos2θ=1");
    expect(text.dropped).toContain("equations");
  });

  it("every corpus file exports in every format", async () => {
    for (const name of [
      "03-offer-letter-template.docx",
      "05-business-letter.docx",
      "08-newsletter.docx",
      "09-pump-test-memo.docx",
      "10-design-memo.docx",
      "12-shapes-poster.docx",
    ]) {
      const doc = await read(name);
      for (const out of [exportHtml(doc), exportMarkdown(doc), exportText(doc)]) {
        expect(out.content.length).toBeGreaterThan(100);
        expect(out.dropped.length).toBeGreaterThan(0);
      }
    }
  });
});
