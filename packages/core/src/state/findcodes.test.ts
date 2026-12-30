import fc from "fast-check";
import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, SCHEMA_VERSION } from "../v3/document.js";
import { createEditor, type Editor } from "./editor.js";
import { type FindOptions, findAll, replaceAll, search } from "./find.js";
import { plainQuery, withCodes } from "./findcodes.js";

/** Paragraphs parted by `¶`; `→` a tab, `↵` a line break, `‖` a page break. */
const blocks = (text: string): NodeJSON[] =>
  text.split("¶").map((line) => ({
    type: "paragraph",
    content: line
      .split(/([→↵‖])/)
      .filter(Boolean)
      .map((part) =>
        part === "→"
          ? { type: "tab" }
          : part === "↵"
            ? { type: "hardBreak" }
            : part === "‖"
              ? { type: "pageBreak" }
              : { type: "text", text: part },
      ),
  }));
const open = (text: string) =>
  createEditor({
    document: {
      ...createDocument(),
      schemaVersion: SCHEMA_VERSION,
      content: { type: "doc", content: blocks(text) },
    },
  });
const written = (nodes: readonly NodeJSON[]): string =>
  nodes
    .map((block) =>
      (block.content ?? [])
        .map((n) =>
          n.type === "tab"
            ? "→"
            : n.type === "hardBreak"
              ? "↵"
              : n.type === "pageBreak"
                ? "‖"
                : (n.text ?? "?"),
        )
        .join(""),
    )
    .join("¶");
const textOf = (editor: Editor) => written(editor.getDocument().content.content ?? []);
const show = (text: string) => text.replace(/\n/g, "¶").replace(/\t/g, "→");

/** What Word 16 was seen to find and to write (ADR-0030), but where the name says Foli's. */
type Case = [text: string, query: string, found: string[], replacement?: string, result?: string];

function check(cases: Case[], options: FindOptions) {
  it.each(cases)("%s ? %s", (text, query, found, replacement, result) => {
    const editor = open(text);
    expect(findAll(editor, query, options).map((m) => show(m.text))).toEqual(found);
    if (replacement === undefined) return;
    replaceAll(editor, query, replacement, options);
    expect(textOf(editor)).toBe(result);
  });
}

describe("codes (54.1)", () => {
  check(
    [
      ["a¶¶b¶¶¶c", "^p^p", ["¶¶", "¶¶"], "^p", "a¶b¶¶c"],
      ["a¶¶¶¶¶c", "^p^p", ["¶¶", "¶¶"], "^p", "a¶¶¶c"],
      ["ab¶cd", "b^pc", ["b¶c"], "X", "aXd"],
      ["ab¶cd", "b^pc", ["b¶c"], "X^pY", "aX¶Yd"],
      ["ab¶cd", "b^p", ["b¶"], "Q", "aQcd"],
      ["ab¶cd", "^pc", ["¶c"], "Q", "abQd"],
      ["a b", "a b", ["a b"], "x^py", "x¶y"],
      ["a→b", "^t", ["→"], "^t^t", "a→→b"],
      ["a\u00a0b c", "^s", ["\u00a0"], "_", "a_b c"],
      ["a\u00a0b c", "a b", ["a\u00a0b"], "_", "_ c"],
      ["a\u2011b-c", "^~", ["\u2011"], "_", "a_b-c"],
      ["a-b", "^~", []],
      ["a\u00adb", "^-", ["\u00ad"], "_", "a_b"],
      ["a\u00adb", "ab", ["a\u00adb"], "_", "_"],
      ["a↵b", "^l", ["¶"], "_", "a_b"],
      ["a‖b", "^m", ["\ufffc"], "_", "a_b"],
      ["a b", " ", [" "], "^m", "a‖b"],
      ["a b", "a b", ["a b"], "^s^~^-^+^=^^^l", "\u00a0\u2011\u00ad—–^↵"],
      ["Ab1 é_", "^$", ["A", "b", "é"], "x", "Xx1 x_"],
      ["Ab1 é_٣", "^#", ["1", "٣"], "x", "Abx é_x"],
      ["a → \u00a0 b  c", "^w", [" → \u00a0 ", "  "], "_", "a_b_c"],
      ["a—b–c", "^+^?", ["—b"], "_", "a_–c"],
      ["a—b–c", "^=", ["–"]],
      ["a^b", "^^", ["^"], "_", "a_b"],
      ["aéb", "^0233", ["é"], "_", "a_b"],
      ["aéb", "^u233", ["é"]],
      ["a b", "^32", [" "]],
      ["a§b¶c", "^%", ["§"]],
      ["ab^", "b^", ["b^"], "_", "a_"],
      ["Cat cat CAT", "cat", ["Cat", "cat", "CAT"], "[^&]", "[Cat] [cat] [CAT]"],
      ["Cat cat CAT", "cat", ["Cat", "cat", "CAT"], "dog^pbig", "Dog¶big dog¶big DOG¶BIG"],
      ["Cat cat CAT", "cat", ["Cat", "cat", "CAT"], "x^&", "xCat xcat xCAT"],
      ["a b", "a", ["a"], "\\1", "\\1 b"],
      ["a¶b", "^13", ["¶", "¶"]],
    ],
    { codes: true },
  );

  it("are characters unless asked for", () => {
    const editor = open("a^pb¶c");
    expect(findAll(editor, "^p")).toHaveLength(1);
    expect(findAll(editor, "^p", { codes: true })).toHaveLength(2);
    replaceAll(editor, "b", "^t");
    expect(textOf(editor)).toBe("a^p^t¶c");
  });

  it("say what cannot be read", () => {
    const editor = open("a^zb");
    expect(search(editor, "^z", { codes: true })).toEqual({
      matches: [],
      stopped: false,
      problem: "code",
    });
    const report = (text: string) => replaceAll(editor, "b", text, { codes: true });
    expect(report("^z")).toEqual({ replaced: 0, refused: [], problem: "code" });
    // Found, not written.
    expect(report("^g").problem).toBe("code");
    expect(report("c^").problem).toBe("pattern");
    expect(textOf(editor)).toBe("a^zb");
  });

  it("make any text a query for itself", () => {
    fc.assert(
      fc.property(fc.string({ unit: "grapheme", minLength: 1 }), (text) => {
        fc.pre(!/[\r\n\ufdd0-\ufddf\ufffc]/.test(text));
        expect(plainQuery(withCodes(text))).toEqual({ text });
      }),
    );
  });
});

describe("wildcards (54.2)", () => {
  check(
    [
      ["cat cot cut ct coat", "c?t", ["cat", "cot", "cut"]],
      ["cat cot cut ct coat", "c*t", ["cat", "cot", "cut", "ct", "coat"]],
      ["cat cot cut", "c[ao]t", ["cat", "cot"]],
      ["cat cot cut", "c[!ao]t", ["cut"]],
      ["cat cot cut", "c[!a-o]t", ["cut"]],
      ["aaa aaaa a", "a{2}", ["aa", "aa", "aa"], "_", "_a __ a"],
      ["aaa aaaa a", "a{2;}", ["aaa", "aaaa"]],
      ["aaa aaaa a", "a{2,}", ["aaa", "aaaa"]], // Foli's: both separators
      ["aaa aaaaaa a", "a{2;3}", ["aaa", "aaa", "aaa"]],
      ["aaa aa ab", "a@", ["a", "a", "a", "a", "a", "a"]],
      ["aab ab b", "a@b", ["aab", "ab"]],
      ["lot loot looot lt", "lo@t", ["lot", "loot", "looot"]],
      ["Smith John", "(Smith) (John)", ["Smith John"], "\\2 \\1", "John Smith"],
      ["Smith John", "(<*>) (<*>)", ["Smith John"], "\\2, \\1", "John, Smith"],
      ["interesting inn begin in", "<in", ["in", "in", "in"], "_", "_teresting _n begin _"],
      ["interesting inn begin in", "in>", ["in", "in"], "_", "interesting inn beg_ _"],
      ["interesting inn begin in", "<(in)*>", ["interesting", "inn", "in"]],
      ["one two three", "<*>", ["one", "two", "three"]],
      ["one two", "*", ["o", "n", "e", " ", "t", "w", "o", "¶"]],
      ["one two three", "o*", ["o", "o"], "_", "_ne tw_ three"],
      ["a*b a?b", "a\\*b", ["a*b"]],
      ["a*b a?b", "a[*]b", ["a*b"]],
      ["a*b a?b", "a[\\?]b", ["a?b"]],
      ["a(b", "a\\(b", ["a(b"]],
      ["a\\b", "a\\\\b", ["a\\b"]],
      ["a-b a]b", "a[\\]]b", ["a]b"]],
      ["a-b a]b", "a[a-]b", ["a-b"]],
      ["a-b a]b", "a[-a]b", ["a-b"]],
      ["Cat cat", "cat", ["cat"]],
      ["Cat cat", "[a-z]@", ["a", "t", "c", "a", "t"]],
      ["Éa éA zñ", "[a-z]{1;}", ["a", "é", "zñ"]],
      ["Éa éA zñ", "[A-Z]", ["É", "A"]],
      ["àéñßæøªšαжAÉ_1", "[a-z]", ["à", "é", "ñ", "ß", "æ", "ø", "ª", "š"]],
      ["àéñßæøªšαжAÉ_1", "[a-m]", ["à", "é", "æ", "ª"]],
      ["àéñßæøªšαжAÉ_1", "[n-z]", ["ñ", "ß", "ø", "š"]],
      ["àéAÉ_1", "[A-z]", ["A", "_"]],
      ["àéAÉ_1", "[0-z]", ["A", "_", "1"]],
      ["ab¶cd", "b^13c", ["b¶c"], "X", "aXd"],
      ["ab¶cd", "b^pc", ["b¶c"]], // Foli's: Word asks for ^13
      ["ab¶cd", "b*c", ["b¶c"], "X", "aXd"],
      ["ab¶cd", "b?c", ["b¶c"]],
      ["a¶¶¶b", "^13{2;}", ["¶¶¶"], "^p", "a¶b"],
      ["aa bb ab", "(?)\\1", ["aa", "bb"]],
      ["a→b", "a^tb", ["a→b"]],
      ["ab cd", "(ab) (cd)", ["ab cd"], "^&!", "ab cd!"],
      ["a b", "a@@", ["a"]],
      ["abab ab", "(ab){2}", ["abab"]],
      ["abab ab", "(ab)@", ["abab", "ab"]],
      ["a’b", "a'b", []],
      ["a\u00a0b", "a b", []],
      ["a\u00adb", "ab", []],
      ["a b", "a b", ["a b"], "x^ty^pz", "x→y¶z"],
      ["ab¶cd", "[!a]", ["b", "¶", "c", "d", "¶"]],
      ["aXbXc", "a*X", ["aX"]],
      ["aab", "a{1;1}b", ["ab"]],
      [
        "01/02/2020",
        "([0-9]{2})/([0-9]{2})/([0-9]{4})",
        ["01/02/2020"],
        "\\3-\\2-\\1",
        "2020-02-01",
      ],
      ["one-two three", "<t", ["t", "t"]],
      ["cat_dog 3cat", "<cat", ["cat"]],
      ["cat_dog don't", "<?@>", ["cat", "dog", "don't"]],
      ["ab cd", "(ab) (cd)", ["ab cd"], "\\1\\\\\\1", "ab\\ab"], // Foli's: a backslash
    ],
    { wildcards: true },
  );

  it.each([
    ["((a)b)", "bracket"],
    ["(a", "bracket"],
    ["a)", "bracket"],
    ["a{2", "bracket"],
    ["[a-", "bracket"],
    ["[]", "bracket"],
    ["a]", "bracket"],
    ["()", "bracket"],
    ["[z-a]", "range"],
    ["{2}", "repeat"],
    ["@", "repeat"],
    ["*@", "repeat"],
    ["a{0;1}", "repeat"],
    ["a{3;2}", "repeat"],
    ["a{256}", "repeat"],
    ["a{x}", "repeat"],
    ["(a)\\2", "group"],
    ["(a\\1)", "group"],
    ["<", "pattern"],
    ["a\\", "pattern"],
    ["a^w", "code"],
  ])("%s cannot be read: %s", (query, problem) => {
    expect(search(open("a b"), query, { wildcards: true }).problem).toBe(problem);
  });

  it("name only the groups there are in a replacement", () => {
    const report = (text: string) =>
      replaceAll(open("ab"), "(a)b", text, { wildcards: true }).problem;
    expect(report("\\2")).toBe("group");
    expect(report("\\0")).toBe("group");
    expect(report("\\")).toBe("pattern");
    expect(report("\\1")).toBeUndefined();
  });

  it("take the length of the text, not a power of it, for what a pattern can repeat", () => {
    const long = `${"a".repeat(20_000)}¶${"ab ".repeat(5_000)}`;
    const editor = open(long);
    for (const query of ["*a*a*a*c", "a@a@a@a@c", "a{1,}a{1,}c", "?*?*?*c", "[ab]@[ab]@c"]) {
      const { matches, stopped } = search(editor, query, { wildcards: true });
      expect([query, matches.length, stopped]).toEqual([query, 0, false]);
    }
    expect(search(editor, "*a*a*a*b", { wildcards: true }).matches.length).toBeGreaterThan(1);
  });

  it("count what a list between brackets takes: a step for each of its ranges", () => {
    const editor = open(Array.from({ length: 300 }, () => "word ".repeat(60)).join("¶"));
    const ranges = `[${"а-я".repeat(400)}]`;
    expect(search(editor, ranges, { wildcards: true }).stopped).toBe(true);
    expect(replaceAll(editor, ranges, "x", { wildcards: true })).toMatchObject({
      replaced: 0,
      stopped: true,
    });
    // Characters one by one cost the same however many.
    const listed = Array.from({ length: 4000 }, (_, i) => String.fromCodePoint(0x4e00 + i));
    const { matches, stopped } = search(editor, `[${listed.join("")}w]`, { wildcards: true });
    expect([matches.length, stopped]).toEqual([18_000, false]);
  });

  it("step over a character of two units whole", () => {
    const editor = open("a😀b");
    replaceAll(editor, "(a*)([!😀])", "\\2\\1", { wildcards: true });
    expect(written(editor.getDocument().content.content ?? [])).toBe("ba😀");
  });

  it("stop after so much work, say so, and then replace nothing", () => {
    const text = "a".repeat(5_000);
    const editor = open(text);
    // A group in a group's repeat, and a back-reference: no place is known to fail there.
    for (const query of ["(a@)@b", "(a@)(a@)(a@)\\1\\2\\3b"]) {
      expect(search(editor, query, { wildcards: true }).stopped).toBe(true);
      const report = replaceAll(editor, query, "x", { wildcards: true });
      expect(report).toEqual({ replaced: 0, refused: [], stopped: true });
    }
    expect(textOf(editor)).toBe(text);
    // Too many to hold, too.
    const many = open("a".repeat(100_001));
    expect(search(many, "?", { wildcards: true })).toMatchObject({ stopped: true });
    expect(search(many, "?", { wildcards: true }).matches).toHaveLength(100_000);
    // A plain text has no such limit.
    expect(search(many, "a", { codes: true })).toMatchObject({ stopped: false });
  });

  it("find what a regular expression would, for patterns both can say", () => {
    const atom = fc.constantFrom(
      "a",
      "b",
      "?",
      "*",
      "[ab]",
      "[!a]",
      "a@",
      "b{2}",
      "[ab]{1,2}",
      "(ab)@",
    );
    const js: Record<string, string> = {
      "?": "[^]",
      "*": "[^]*?",
      "[!a]": "[^a]",
      "a@": "a+?",
      "(ab)@": "(ab)+",
    };
    fc.assert(
      fc.property(
        fc.array(atom, { minLength: 1, maxLength: 5 }),
        fc.string({ unit: fc.constantFrom("a", "b", "c", "¶"), maxLength: 24 }),
        (atoms, text) => {
          const query = atoms.join("");
          fc.pre(!/^\**$/.test(query));
          // The document's last paragraph has an end too.
          const hay = `${text.replace(/¶/g, "\n")}\n`;
          const expected: string[] = [];
          // A match holds one character at least.
          const pattern = new RegExp(`(?=[^])${atoms.map((a) => js[a] ?? a).join("")}`, "g");
          for (const m of hay.matchAll(pattern)) if (m[0]) expected.push(m[0]);
          const empty = [...hay.matchAll(pattern)].some((m) => !m[0]);
          fc.pre(!empty);
          const found = findAll(open(text), query, { wildcards: true }).map((m) => m.text);
          expect(found).toEqual(expected);
        },
      ),
      { numRuns: 500 },
    );
  });
});

describe("where a match may begin, and what it may pass over (54.4)", () => {
  check([["undo sun understand un", "un", ["un", "un", "un"], "_", "_do sun _derstand _"]], {
    matchPrefix: true,
  });
  check([["undo sun understand un", "un", ["un", "un"], "_", "undo s_ understand _"]], {
    matchSuffix: true,
  });
  check(
    [
      ["a,b ab a.b a b", "ab", ["a,b", "ab", "a.b"], "_", "_ _ _ a b"],
      ["(ab)", "ab", ["ab"]],
      ["it's its it’s", "its", ["it's", "its", "it’s"]],
      ["a,b", "a,b", ["a,b"]],
      ["ab", "a,b", []],
      ["A,B", "ab", ["A,B"]],
    ],
    { ignorePunctuation: true },
  );
  check(
    [
      ["a,b ab a.b a b", "ab", ["ab", "a b"], "_", "a,b _ a.b _"],
      ["a b  c", "b c", ["b  c"]],
      ["a→b a¶b", "ab", ["a→b"]],
      ["ab a b", "a b", ["a b"]],
    ],
    { ignoreSpace: true },
  );
  check([["a, b", "ab", ["a, b"], "_", "_"]], { ignoreSpace: true, ignorePunctuation: true });
  check([["cat cat's scat", "c^?t", ["cat", "cat"]]], { codes: true, wholeWord: true });
});
