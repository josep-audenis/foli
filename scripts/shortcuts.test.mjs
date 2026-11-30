// The keyboard shortcuts' help (39.2) lists only keys docs/keyboard.md documents: the help's
// data and the docs' tables cannot drift apart unseen.
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { SHORTCUTS } from "../packages/react/src/ShortcutsDialog.tsx";

const KEYBOARD = readFileSync(new URL("../docs/keyboard.md", import.meta.url), "utf8").replace(
  /\\_/g,
  "_",
);

/** A chord's keymap name (`Mod-b`, `Shift-ArrowUp`, `Escape`), as keyboard.md names keys. */
const named = (chord) =>
  chord
    .replace(/^Esc$/, "Escape")
    .replace(/\b(Up|Down|Left|Right)$/, "Arrow$1")
    .replace(/Ctrl\+/g, "Mod-")
    .replace(/(Alt|Shift)\+/g, "$1-")
    .replace(/-([A-Z])$/, (_all, letter) => `-${letter.toLowerCase()}`);

describe("the keyboard shortcuts' help (39.2)", () => {
  it("lists only keys docs/keyboard.md documents", () => {
    // The tables' first cells ("Ctrl+B, Ctrl+I, Ctrl+U"), and the keys named in the text.
    const documented = new Set(
      [...KEYBOARD.matchAll(/^\| ([^|]+?) +\|/gm)].flatMap((m) => m[1].split(", ")),
    );
    for (const section of SHORTCUTS)
      for (const item of section.items)
        for (const keys of item.keys.split(" | "))
          for (const chord of keys.split(", "))
            expect(
              documented.has(chord) || KEYBOARD.includes(chord) || KEYBOARD.includes(named(chord)),
              `${item.label}: ${chord}`,
            ).toBe(true);
  });
});
