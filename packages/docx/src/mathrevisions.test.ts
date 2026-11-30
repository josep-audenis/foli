import { createDocument, unicodeMathToOmml } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";
import { equationChange, markEquation } from "./mathrevisions.js";

const INS = '<w:ins w:id="7" w:author="Ann" w:date="2026-11-30T00:00:00Z"/>';
const OPEN = INS.replace("/>", ">");

describe("a tracked equation (43.4)", () => {
  it("is written as Word writes one: each run's content and each structure's control", () => {
    const xml =
      "<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>" +
      "<m:sSup><m:sSupPr><m:ctrlPr><w:rPr><w:i/></w:rPr></m:ctrlPr></m:sSupPr><m:e/><m:sup/></m:sSup>" +
      '<m:d><m:dPr><m:begChr m:val="["/></m:dPr><m:e/></m:d>' +
      '<m:rad><m:radPr/><m:deg/><m:e><m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:b/></w:rPr><m:t>x</m:t></m:r></m:e></m:rad></m:oMath>';
    const marked = markEquation(xml, INS);
    expect(marked).toContain(`<m:f><m:fPr><m:ctrlPr>${INS}</m:ctrlPr></m:fPr><m:num>`);
    expect(marked).toContain(`<m:r>${OPEN}<m:t>a</m:t></w:ins></m:r>`);
    expect(marked).toContain(
      `<m:r><m:rPr><m:sty m:val="p"/></m:rPr>${OPEN}<w:rPr><w:b/></w:rPr><m:t>x</m:t></w:ins></m:r>`,
    );
    expect(marked).toContain(
      `<m:sSupPr><m:ctrlPr>${OPEN}<w:rPr><w:i/></w:rPr></w:ins></m:ctrlPr></m:sSupPr>`,
    );
    expect(marked).toContain(`<m:dPr><m:begChr m:val="["/><m:ctrlPr>${INS}</m:ctrlPr></m:dPr>`);
    expect(marked).toContain(`<m:radPr><m:ctrlPr>${INS}</m:ctrlPr></m:radPr>`);
    // Once: what records a change keeps it.
    expect(markEquation(marked, INS)).toBe(marked);
    expect(equationChange(marked)).toEqual({
      change: OPEN,
      xml: xml.replace("<m:radPr/>", ""),
    });
    // Not every part changed: no change of the whole.
    expect(equationChange(xml)).toBeNull();
    expect(
      equationChange(
        marked.replace(`<m:r>${OPEN}<m:t>a</m:t></w:ins></m:r>`, "<m:r><m:t>a</m:t></m:r>"),
      ),
    ).toBeNull();
  });

  it("goes out tracked as Word's and comes back as the equation's mark", async () => {
    const xml = unicodeMathToOmml("a^2+b/c", false);
    const insertion = { id: 3, author: "Ann", date: "2026-11-30T00:00:00Z" };
    const document = createDocument({
      type: "doc",
      content: [
        {
          type: "paragraph",
          content: [
            { type: "text", text: "x", marks: [{ type: "insertion", attrs: insertion }] },
            { type: "equation", attrs: { xml }, marks: [{ type: "insertion", attrs: insertion }] },
          ],
        },
      ],
    });
    const bytes = await exportDocx(document);
    const part = (await readPackage(bytes)).text("/word/document.xml") ?? "";
    // Not inside a change around it, which Word would not read.
    expect(part).toMatch(/<\/w:ins><m:oMath><m:sSup><m:sSupPr><m:ctrlPr><w:ins w:id="3"/);
    expect(part).toMatch(/<m:r><w:ins w:id="3"[^>]*><w:rPr>/);
    const again = (await importDocx(bytes)).document.content.content?.[0]?.content?.[1];
    expect(again?.attrs?.xml).toBe(xml);
    expect(again?.marks).toEqual([{ type: "insertion", attrs: insertion }]);
  });
});
