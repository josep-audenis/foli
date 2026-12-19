// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { imagesLoaded, placesIn } from "./renderer.js";

/** An image in the page whose decoding never ends, or ends at once. */
function image(hangs: boolean): HTMLImageElement {
  const element = document.createElement("img");
  element.src = "data:image/png;base64,AA==";
  Object.defineProperty(element, "complete", { value: false, configurable: true });
  element.decode = () =>
    hangs
      ? new Promise(() => {})
      : Promise.resolve().then(() => {
          Object.defineProperty(element, "complete", { value: true });
          Object.defineProperty(element, "naturalWidth", { value: 1 });
        });
  document.body.append(element);
  return element;
}

describe("imagesLoaded", () => {
  afterEach(() => {
    vi.useRealTimers();
    document.body.replaceChildren();
  });

  it("gives up on an image that never loads: it prints as the broken picture's box", async () => {
    vi.useFakeTimers();
    const stuck = image(true);
    const fine = image(false);
    const failed: HTMLImageElement[] = [];
    for (const each of [stuck, fine]) each.addEventListener("error", () => failed.push(each));
    const done = imagesLoaded(document);
    await vi.advanceTimersByTimeAsync(10_000);
    await done;
    expect(stuck.hasAttribute("src")).toBe(false);
    expect(fine.hasAttribute("src")).toBe(true);
    // Its listener (the view's `pictureElement`) swaps it for the box.
    expect(failed).toEqual([stuck]);
  });
});

it("names a wide table by its place in the document given, not in the updated one (47.3)", () => {
  const of = (...types: string[]) =>
    ({ content: { type: "doc", content: types.map((type) => ({ type })) } }) as never;
  const given = of("paragraph", "table", "paragraph", "table");
  const shown = of("paragraph", "paragraph", "paragraph", "table", "paragraph", "table");
  expect(placesIn(given, shown, [{ index: 5, by: 20 }])).toEqual([{ index: 3, by: 20 }]);
});
