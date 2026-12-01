// @vitest-environment jsdom
import { createDocument, createEditor, TextSelection } from "@folijs/core";
import { cleanup, render } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { FoliOutline } from "./index.js";

afterEach(cleanup);

describe("FoliOutline's Move Up and Down (43.8)", () => {
  it("say why they are off for a heading holding a note's reference while tracking", () => {
    const editor = createEditor({
      document: {
        ...createDocument({
          type: "doc",
          content: [
            { type: "paragraph", content: [{ type: "text", text: "first" }] },
            {
              type: "paragraph",
              content: [
                { type: "text", text: "noted" },
                { type: "noteReference", attrs: { story: "footnote:1" } },
              ],
            },
          ],
        }),
        stories: {
          "footnote:1": {
            kind: "footnote",
            content: { type: "doc", content: [{ type: "paragraph" }] },
          },
        },
      },
      author: "Me",
      trackChanges: true,
    });
    const second = editor.state.doc.child(0).nodeSize + 1;
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, second)));
    const { getByText } = render(<FoliOutline editor={editor} />);
    const up = getByText("Move Up");
    expect(up.getAttribute("aria-disabled")).toBe("true");
    expect(up.getAttribute("title")).toBe(
      "Footnotes and endnotes do not move while changes are tracked.",
    );
  });
});
