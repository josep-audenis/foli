import { createDocument, createEditor } from "@folijs/core";
import { EnvelopeStep } from "@folijs/core/internal";
import { describe, expect, it } from "vitest";
import { createAuthority } from "./index.js";

const VALUES = {
  resources: { contentType: "image/png", url: "/a" },
  controls: { kind: "text" },
} as const;

/** Far over what it takes (under 100 ms): a copy of every entry per step took half a minute. */
const MOST_MS = 5000;

describe("what a hostile client's small message costs the authority", () => {
  it.each(["resources", "controls"] as const)(
    "1000 steps on 40 000 %s",
    (key) => {
      const authority = createAuthority({ document: createDocument() });
      const value = VALUES[key];
      const all = Object.fromEntries(Array.from({ length: 40_000 }, (_, i) => [`e${i}`, value]));
      const send = (steps: EnvelopeStep[]) =>
        authority.receive({
          version: authority.version,
          clientID: 1,
          steps: steps.map((step) => step.toJSON()),
        });
      expect(send([new EnvelopeStep(key, undefined, all)]).ok).toBe(true);
      // Added, then taken out again.
      const ids = Array.from({ length: 500 }, (_, i) => `m${i}`);
      const start = performance.now();
      const answer = send([
        ...ids.map((id) => new EnvelopeStep(key, undefined, value, [id])),
        ...ids.map((id) => new EnvelopeStep(key, value, undefined, [id])),
      ]);
      expect(performance.now() - start).toBeLessThan(MOST_MS);
      expect(answer.ok).toBe(true);
      expect(authority.snapshot().document[key]).toEqual(all);
    },
    60_000,
  );

  it("500 edits of a header of 20 000 paragraphs", () => {
    const blank = createDocument();
    const paragraphs = Array.from({ length: 20_000 }, () => ({ type: "paragraph" }));
    const authority = createAuthority({
      document: {
        ...blank,
        section: { ...blank.section, headers: { default: "h" } },
        stories: { h: { kind: "header", content: { type: "doc", content: paragraphs } } },
      },
    });
    const insert = createEditor({ document: blank }).state.tr.insertText("x", 1).steps[0]?.toJSON();
    const step = { stepType: "storyEdit", id: "h", steps: [insert] };
    const start = performance.now();
    const answer = authority.receive({
      version: 0,
      clientID: 1,
      steps: Array.from({ length: 500 }, () => step),
    });
    expect(performance.now() - start).toBeLessThan(MOST_MS);
    expect(answer).toMatchObject({ ok: true });
    const header = authority.snapshot().document.stories?.h?.content.content;
    expect(header?.[0]?.content?.[0]?.text).toBe("x".repeat(500));
  }, 60_000);
});
