// Combine (56.3) where sections share headers in one copy and not in the other: each section says
// what its own copies say, and the result saves.
import {
  acceptAllChanges,
  combineDocuments,
  createDocument,
  createEditor,
  type FoliDocument,
  type NodeJSON,
  parseDocument,
  rejectAllChanges,
  type StoryJSON,
} from "@folijs/core";
import { expect, it } from "vitest";
import { exportDocx, importDocx } from "./index.js";

const text = (value: string): NodeJSON => ({ type: "text", text: value });
const paragraph = (...content: NodeJSON[]): NodeJSON => ({ type: "paragraph", content });
const box = (story: string): NodeJSON => ({
  type: "textBox",
  attrs: { story, width: 914_400, height: 914_400 },
});
const story = (kind: StoryJSON["kind"], ...content: NodeJSON[]): StoryJSON => ({
  kind,
  content: { type: "doc", content: [paragraph(...content)] },
});
/** A document of a section for each of `heads`: its own header's key, or null for the one before. */
const sections = (heads: (string | null)[], stories: Record<string, StoryJSON>) => {
  const setup = (head: string | null | undefined) => (head ? { headers: { default: head } } : {});
  const content = heads.map((head, i) => ({
    ...paragraph(text(`Section ${i}`)),
    ...(i < heads.length - 1 ? { attrs: { section: setup(head) } } : {}),
  }));
  return parseDocument({
    ...createDocument({ type: "doc", content }),
    schemaVersion: 20,
    section: setup(heads.at(-1)),
    stories,
  } as FoliDocument);
};
/** What each section's header says, a text box's text in brackets. */
const says = (document: FoliDocument) => {
  const words = (id: string): string =>
    (document.stories?.[id]?.content.content ?? [])
      .flatMap((block) => block.content ?? [])
      .map((n) => n.text ?? (n.attrs?.story ? `[${words(n.attrs.story as string)}]` : ""))
      .join("");
  let head = "";
  return [
    ...(document.content.content ?? []).flatMap((block) => block.attrs?.section ?? []),
    document.section,
  ].map((setup) => {
    head = (setup as FoliDocument["section"]).headers?.default ?? head;
    return words(head);
  });
};
const settled = (document: FoliDocument, run: typeof acceptAllChanges) => {
  const editor = createEditor({ document });
  editor.run(run());
  return editor.getDocument();
};

const shared = sections(["h0", null, null], {
  h0: story("header", text("One"), box("b")),
  b: story("textBox", text("box")),
});
const second = sections(["h0", "h1", "h0"], {
  h0: story("header", text("One"), box("b")),
  h1: story("header", text("Two"), box("c")),
  b: story("textBox", text("box")),
  c: story("textBox", text("other")),
});
const own = sections(["h0", "h1", "h2"], {
  h0: story("header", text("One")),
  h1: story("header", text("Two")),
  h2: story("header", text("Three")),
});

it.each([
  ["one shared, one of its own", shared, second],
  ["the other order", second, shared],
  ["one shared, all of their own", shared, own],
  ["all of their own, one shared", own, shared],
])("combines headers of sections: %s", async (_, original, revised) => {
  const both = combineDocuments(original, revised, { author: "Me" });
  expect(says(settled(both, acceptAllChanges))).toEqual(says(revised));
  expect(says(settled(both, rejectAllChanges))).toEqual(says(original));
  const { document } = await importDocx(await exportDocx(both));
  expect(says(settled(document, acceptAllChanges))).toEqual(says(revised));
});

it("leaves no header behind of a section that only the second has", () => {
  const two = sections(["h0", null], { h0: story("header", text("One")) });
  const both = combineDocuments(two, own, { author: "Me" });
  expect(says(settled(both, acceptAllChanges))).toEqual(["One", "Two"]);
  expect(Object.keys(both.stories ?? {})).toHaveLength(2);
});

it("keeps a header the second uses in two places apart where only one is the first's", () => {
  const twice = (stories: Record<string, StoryJSON>, section: object) => {
    const document = sections(["h0", null], stories);
    return parseDocument({ ...document, section } as FoliDocument);
  };
  const first = twice({ h0: story("header", text("One")) }, {});
  const other = twice(
    { h0: story("header", text("One")), h1: story("header", text("Two")) },
    { headers: { default: "h1", even: "h1" } },
  );
  const both = combineDocuments(first, other, { author: "Me" });
  expect(says(settled(both, acceptAllChanges))).toEqual(["One", "Two"]);
  expect(says(settled(both, rejectAllChanges))).toEqual(["One", "One"]);
});

it("saves headers that only the second has", async () => {
  const both = combineDocuments(sections([null, null, null], {}), own, { author: "Me" });
  const { document } = await importDocx(await exportDocx(both));
  expect(says(document)).toEqual(["One", "Two", "Three"]);
});
