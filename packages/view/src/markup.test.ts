// @vitest-environment jsdom
import { createDocument, type ShownMarkup } from "@folijs/core";
import { afterEach, describe, expect, it } from "vitest";
import { renderDocument } from "./word/pages.js";

afterEach(() => document.body.replaceChildren());

const by = (id: number, author: string) => ({ id, author, date: null });
const DOCUMENT = createDocument({
  type: "doc",
  content: [
    {
      type: "paragraph",
      content: [
        { type: "text", text: "new", marks: [{ type: "insertion", attrs: by(1, "Ana") }] },
        { type: "text", text: "old", marks: [{ type: "deletion", attrs: by(2, "Bo") }] },
      ],
    },
  ],
});

/** The tags of the changes drawn, as a page printed or exported shows them. */
const drawn = (markup?: ShownMarkup) => {
  const container = document.createElement("div");
  document.body.append(container);
  renderDocument(DOCUMENT, container, { markup });
  return [...container.querySelectorAll("ins, del")].map((e) => `${e.tagName}:${e.textContent}`);
};

describe("renderDocument with Show Markup", () => {
  it("shows every change unless told not to, one person's, or none, and no balloons", () => {
    expect(drawn()).toEqual(["INS:new", "DEL:old"]);
    expect(drawn({ hiddenAuthors: ["Ana"] })).toEqual(["DEL:old"]);
    expect(drawn({ changes: false })).toEqual([]);
    expect(drawn({ balloons: "all" })).toEqual(["INS:new", "DEL:old"]);
    expect(document.querySelector(".foli-balloons")).toBeNull();
  });
});
