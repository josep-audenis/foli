// The keyboard shortcuts' help (39.2) and docs/keyboard.md agree: every key the help shows is
// documented there, and every key of its Editing, Word's keys and view's keys tables is in the
// help (but the plain editing keys every editor has).
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { SHORTCUTS } from "../packages/react/src/ShortcutsDialog.tsx";

const KEYBOARD = readFileSync(new URL("../docs/keyboard.md", import.meta.url), "utf8").replace(
  /\\_/g,
  "_",
);

/** A table's first cells, chords one by one ("Ctrl+Alt+C, R, T" is three). */
function chordsOf(text) {
  const chords = [];
  for (const row of text.matchAll(/^\| ([^|]+?) +\|/gm)) {
    let prefix = "";
    for (const part of row[1].replace(/\s*\(.*?\)/g, "").split(", ")) {
      const chord = part.includes("+") || !prefix ? part : prefix + part;
      prefix = chord.includes("+") ? chord.slice(0, chord.lastIndexOf("+") + 1) : "";
      chords.push(chord.trim());
    }
  }
  return chords;
}

/** A chord's keymap name (`Mod-b`, `Shift-ArrowUp`, `Escape`), as keyboard.md names keys. */
const named = (chord) =>
  chord
    .replace(/^Esc$/, "Escape")
    .replace(/\b(Up|Down|Left|Right)$/, "Arrow$1")
    .replace(/Ctrl\+/g, "Mod-")
    .replace(/(Alt|Shift)\+/g, "$1-")
    .replace(/-([A-Z])$/, (_all, letter) => `-${letter.toLowerCase()}`);

const escapeRegExp = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
/** `chord` whole in the text: not Ctrl+E inside Ctrl+End. */
const mentions = (chord) =>
  new RegExp(`(^|[\\s(,\`])${escapeRegExp(chord)}($|[\\s),.;:\`])`, "m").test(KEYBOARD);

/** The help's chords. */
const shown = SHORTCUTS.flatMap((section) =>
  section.items.flatMap((item) =>
    item.keys.split(" | ").flatMap((keys) => keys.split(", ").map((chord) => [item.label, chord])),
  ),
);

/** The editor's own sections of keyboard.md. */
const section = (heading) => {
  const from = KEYBOARD.indexOf(heading);
  return KEYBOARD.slice(from, KEYBOARD.indexOf("\n### ", from + heading.length));
};
/** Keys every editor has, not listed in the help. */
const PLAIN = new Set(["Backspace", "Delete", "Enter", "Space", "Left", "Right", "Up", "Down"]);

describe("the keyboard shortcuts' help (39.2)", () => {
  it("lists only keys docs/keyboard.md documents", () => {
    const documented = new Set(chordsOf(KEYBOARD));
    for (const [label, chord] of shown)
      expect(
        documented.has(chord) || mentions(chord) || mentions(named(chord)),
        `${label}: ${chord}`,
      ).toBe(true);
  });

  it("lists every key of the editor's tables in docs/keyboard.md", () => {
    const help = new Set(shown.map(([, chord]) => chord));
    const tables = ["### Editing", "### Word's keys", "### The view's keys"].flatMap((heading) =>
      chordsOf(section(heading)).filter((chord) => !/^Windows and Linux$|^-+$/.test(chord)),
    );
    expect(tables.length).toBeGreaterThan(30);
    for (const chord of tables) if (!PLAIN.has(chord)) expect(help.has(chord), chord).toBe(true);
  });
});
