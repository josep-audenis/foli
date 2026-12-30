/**
 * What Find and Replace leaves in a document (Phase 54), through `.docx`. `FOLI_FIND_OUT` writes
 * the files for Word to read.
 */
import { writeFileSync } from "node:fs";
import {
  acceptAllChanges,
  createDocument,
  createEditor,
  type FindFormat,
  type NodeJSON,
  replaceAll,
  setTrackChanges,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";

const mark = (type: string, value: unknown): NodeJSON => ({ type, attrs: { value } });
const red = mark("color", "FF0000");
const t = (text: string, ...marks: NodeJSON[]): NodeJSON => ({
  type: "text",
  text,
  ...(marks.length ? { marks } : {}),
});
const p = (...content: NodeJSON[]): NodeJSON => ({ type: "paragraph", content });
const letter = () =>
  createEditor({
    document: createDocument({
      type: "doc",
      content: [
        p(t("The "), t("first", red), t(" and the "), t("second", red, mark("italic", true))),
        p(),
        p(t("No color here")),
        p(),
        p(),
        p(t("third", red)),
      ],
    }),
  });
const format: FindFormat = { run: [red] };
const give: FindFormat = { run: [mark("bold", true), mark("color", "000000")] };
const texts = (content: NodeJSON | undefined) =>
  (content?.content ?? []).map((b) => (b.content ?? []).map((n) => n.text ?? "").join(""));

for (const tracked of [false, true])
  describe(tracked ? "replacing, tracked" : "replacing", () => {
    it("makes every red word bold and black and ^p^p one ^p, there and back", async () => {
      const editor = letter();
      if (tracked) editor.run(setTrackChanges(true));
      expect(replaceAll(editor, "", "", { format, give }).replaced).toBe(3);
      expect(replaceAll(editor, "^p^p", "^p", { codes: true }).replaced).toBe(2);
      const out = await exportDocx(editor.getDocument());
      if (process.env.FOLI_FIND_OUT)
        writeFileSync(`${process.env.FOLI_FIND_OUT}/find${tracked ? "-tracked" : ""}.docx`, out);
      const xml = (await readPackage(out)).text("/word/document.xml") ?? "";
      expect(xml.match(/<w:rPrChange /g)?.length ?? 0).toBe(tracked ? 3 : 0);
      expect(xml.match(/<w:rPr><w:(ins|del) /g)?.length ?? 0).toBe(tracked ? 2 : 0);
      const back = createEditor({ document: (await importDocx(out)).document });
      if (tracked) back.run(acceptAllChanges());
      const { content } = back.getDocument();
      // Three empty ones between two paragraphs are two `^p^p`, as in Word: one is left.
      expect(texts(content)).toEqual(["The first and the second", "No color here", "", "third"]);
      const runs = (content.content ?? []).flatMap((b) => b.content ?? []);
      const looks = new Map(
        runs.map((n) => [
          n.text,
          (n.marks ?? [])
            .map((m) => `${m.type}:${m.attrs?.value ?? true}`)
            .filter((m) => !/Cs$/.test(m)),
        ]),
      );
      for (const word of ["first", "second", "third"])
        expect(looks.get(word)).toEqual(expect.arrayContaining(["bold:true", "color:000000"]));
      expect(looks.get("second")).toContain("italic:true");
      expect(looks.get("No color here")).toEqual([]);
    });
  });
