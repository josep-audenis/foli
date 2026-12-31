import {
  applyStyleSet,
  type Command,
  createDocument,
  type Editor,
  type FoliDocument,
  insertTable,
  insertText,
  redo,
  STYLE_SETS,
  setDocumentSpacing,
  setTheme,
  THEMES,
  type ThemeJSON,
  undo,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { sessionOf } from "./testing/session.js";

/** Themes and style sets that two people choose at once (55.2, 55.4). */

const theme = (i: number) => THEMES[i] as (typeof THEMES)[number];
const START: ThemeJSON = {
  fonts: { major: { latin: "Verdana" }, minor: { latin: "Tahoma" } },
  colors: { ...theme(7).colors, accent1: "123456" },
};
const document = (themed = true): FoliDocument => ({
  ...createDocument({
    type: "doc",
    content: [{ type: "paragraph", content: [{ type: "text", text: "One" }] }],
  }),
  ...(themed ? { theme: START } : {}),
});

/** Runs `x` by one and `y` by the other at once; `check` gets who was first at the authority. */
const eitherOrder = (
  x: (editor: Editor) => void,
  y: (editor: Editor) => void,
  check: (session: ReturnType<typeof sessionOf>, xLast: boolean) => void,
  themed = true,
) => {
  for (const xLast of [false, true]) {
    const session = sessionOf(document(themed));
    const [first, second] = xLast ? [y, x] : [x, y];
    first(session.a);
    second(session.b);
    check(session, xLast);
  }
};

describe("a theme two people choose at once", () => {
  it("is one of the two, whole, and undo takes back only one's own", () => {
    const [mine, theirs] = [theme(0), theme(1)];
    eitherOrder(
      (editor) => editor.run(setTheme(mine)),
      (editor) => editor.run(setTheme(theirs)),
      ({ a, b, settle }, mineLast) => {
        const [last, first] = mineLast ? [mine, theirs] : [theirs, mine];
        const { theme } = settle();
        expect(theme?.colors).toEqual(last.colors);
        expect(theme?.fonts).toEqual(last.fonts);
        // The first one's is covered: nothing of the other's goes.
        a.run(undo);
        expect(settle().theme).toEqual(theme);
        // The last one's goes back to what the first made of it.
        b.run(undo);
        expect(settle().theme).toMatchObject({ colors: first.colors, fonts: first.fonts });
        b.run(redo);
        expect(settle().theme).toEqual(theme);
      },
    );
  });

  it("holds one's colors and the other's fonts", () => {
    eitherOrder(
      (editor) => editor.run(setTheme({ colors: theme(2).colors })),
      (editor) => editor.run(setTheme({ fonts: theme(3).fonts })),
      ({ a, settle }, fontsFirst) => {
        expect(settle().theme).toEqual({ colors: theme(2).colors, fonts: theme(3).fonts });
        a.run(undo);
        expect(settle().theme).toEqual(
          fontsFirst
            ? { colors: theme(2).colors, fonts: START.fonts }
            : { colors: START.colors, fonts: theme(3).fonts },
        );
      },
    );
  });

  it("never mixes two people's colors", () => {
    eitherOrder(
      (editor) => editor.run(setTheme({ colors: { accent1: "111111", accent2: "222222" } })),
      (editor) => editor.run(setTheme({ colors: theme(4).colors })),
      ({ settle }, customLast) => {
        expect(settle().theme?.colors).toEqual(
          customLast ? { ...START.colors, accent1: "111111", accent2: "222222" } : theme(4).colors,
        );
      },
    );
  });

  it("goes with text and a table the other puts in at that moment", () => {
    eitherOrder(
      (editor) => editor.run(setTheme(theme(5))),
      (editor) => {
        editor.run(insertText("Typed "));
        editor.run(insertTable(2, 2));
      },
      ({ a, settle }, themeLast) => {
        const { theme: now, content } = settle();
        expect(now?.colors).toEqual(theme(5).colors);
        expect(JSON.stringify(content)).toContain("Typed");
        expect(content.content?.some((node) => node.type === "table")).toBe(true);
        if (themeLast) return;
        a.run(undo);
        const after = settle();
        expect(after.theme).toEqual(START);
        expect(after.content).toEqual(content);
      },
    );
  });

  it("in a document without one: the other's stays with its fonts once one undoes theirs", () => {
    const session = sessionOf(document(false));
    session.a.run(setTheme(theme(0)));
    session.settle();
    session.b.run(setTheme(theme(1)));
    const chosen = session.settle();
    session.a.run(undo);
    expect(session.settle()).toEqual(chosen);
    eitherOrder(
      (editor) => editor.run(setTheme(theme(0))),
      (editor) => editor.run(setTheme(theme(1))),
      ({ a, b, settle }, last) => {
        const both = settle();
        expect(both.theme?.fonts.minor.latin).toBe(theme(last ? 0 : 1).fonts.minor.latin);
        a.run(undo);
        expect(settle()).toEqual(both);
        b.run(undo);
        expect(settle().theme?.colors).toEqual(theme(last ? 1 : 0).colors);
      },
      false,
    );
  });
});

describe("a style set two people choose at once", () => {
  it("is one of the two, never a mix", () => {
    for (const [i, one] of STYLE_SETS.entries()) {
      const two = STYLE_SETS[(i + 1) % STYLE_SETS.length] as (typeof STYLE_SETS)[number];
      const alone = (id: (typeof one)["id"]) => {
        const session = sessionOf(document());
        session.a.run(applyStyleSet(id));
        return session.settle();
      };
      const session = sessionOf(document());
      session.a.run(applyStyleSet(one.id));
      session.b.run(applyStyleSet(two.id));
      const { styles, defaults } = session.settle();
      const wanted = alone(two.id);
      expect(defaults, two.id).toEqual(wanted.defaults);
      expect(new Map(styles.map((s) => [s.id, s]))).toEqual(
        new Map(wanted.styles.map((s) => [s.id, s])),
      );
      session.b.run(undo);
      expect(session.settle().defaults).toEqual(alone(one.id).defaults);
    }
  });
});

describe("a look someone else chose since (decision 7)", () => {
  const look = ({ theme, defaults, styles }: FoliDocument) => ({
    theme,
    defaults,
    styles: new Map(styles.map((style) => [style.id, style])),
  });
  /** Each pair: mine, theirs. One theme has the document's own fonts. */
  const pairs: [string, Command, Command][] = [
    ...STYLE_SETS.map((one, i): [string, Command, Command] => {
      const two = STYLE_SETS[(i + 1) % STYLE_SETS.length] as (typeof STYLE_SETS)[number];
      return [`${one.id}, ${two.id}`, applyStyleSet(one.id), applyStyleSet(two.id)];
    }),
    ["themes", setTheme({ colors: theme(0).colors, fonts: START.fonts }), setTheme(theme(1))],
  ];

  describe.each([true, false])("in a document with a theme: %s", (themed) => {
    it.each(pairs)("holds whole when mine is undone or redone (%s)", (_name, mine, theirs) => {
      const chosen = (settled: boolean, again: boolean) => {
        const { a, b, settle } = sessionOf(document(themed));
        a.run(mine);
        if (again) a.run(undo);
        settle();
        b.run(theirs);
        // What they chose, seen before mine is taken back or not.
        const wanted = look(b.getDocument());
        if (settled) settle();
        a.run(again ? redo : undo);
        expect(look(settle()), `${settled} ${again}`).toEqual(wanted);
      };
      for (const settled of [true, false])
        for (const again of [true, false]) chosen(settled, again);
    });

    it.each(pairs)("undone by them, mine goes back whole (%s)", (_name, mine, theirs) => {
      const { a, b, settle } = sessionOf(document(themed));
      const start = look(settle());
      a.run(mine);
      const first = look(settle());
      b.run(theirs);
      const both = look(settle());
      b.run(undo);
      expect(look(settle())).toEqual(first);
      a.run(undo);
      expect(look(settle())).toEqual(start);
      a.run(redo);
      expect(look(settle())).toEqual(first);
      // The same, chosen at once: the later one is over the other's.
      const other = sessionOf(document(themed));
      other.a.run(mine);
      other.b.run(theirs);
      expect(look(other.settle())).toEqual(both);
      other.b.run(undo);
      expect(look(other.settle())).toEqual(first);
      other.a.run(undo);
      expect(look(other.settle())).toEqual(start);
    });
  });

  it("a spacing, with a style set undone under it", () => {
    for (const settled of [true, false]) {
      const from = document();
      from.defaults = { paragraph: { spacing: { before: 100, after: 160, line: 259 } } };
      const { a, b, settle } = sessionOf(from);
      a.run(applyStyleSet("report"));
      settle();
      b.run(setDocumentSpacing({ before: 0, after: 8, lines: 2 }));
      const { spacing } = b.getDocument().defaults.paragraph ?? {};
      if (settled) settle();
      a.run(undo);
      const { defaults } = settle();
      expect(defaults.paragraph?.spacing).toEqual(spacing);
      expect(defaults.run).toEqual(from.defaults.run);
    }
  });

  it("undone by them while another change of mine is over mine, both of mine go back", () => {
    const from = { ...document(), theme: { fonts: theme(6).fonts, colors: theme(6).colors } };
    const { a, b, settle } = sessionOf(from);
    const start = look(settle());
    a.run(setTheme(theme(0)));
    a.run(setTheme({ fonts: { major: { latin: "Arial" } } }));
    const mine = look(settle());
    b.run(setTheme({ colors: theme(2).colors }));
    settle();
    b.run(undo);
    expect(look(settle())).toEqual(mine);
    a.run(undo);
    settle();
    a.run(undo);
    expect(look(settle())).toEqual(start);
    a.run(redo);
    a.run(redo);
    expect(look(settle())).toEqual(mine);
  });

  it("holds whole in a document that had no theme, whatever mine was (undone, then redone)", () => {
    for (const [name, mine] of Object.entries({
      colors: setTheme({ colors: theme(0).colors }),
      fonts: setTheme({ fonts: theme(0).fonts }),
      set: applyStyleSet("report"),
    }))
      for (const order of ["seen", "mine first", "theirs first"]) {
        const { a, b, settle } = sessionOf(document(false));
        a.run(mine);
        settle();
        // The one who changes first is first at the server.
        if (order === "mine first") a.run(undo);
        b.run(setTheme(theme(1)));
        const wanted = look(b.getDocument());
        if (order === "seen") settle();
        if (order !== "mine first") a.run(undo);
        const got = look(settle());
        expect(got.theme, `${name} ${order}`).toEqual(wanted.theme);
        if (order === "mine first") continue;
        expect(got, `${name} ${order}`).toEqual(wanted);
        a.run(redo);
        expect(look(settle()), `${name} ${order}, redone`).toEqual(wanted);
      }
  });

  it("leaves out only the undo it covers, of two made before it arrived", () => {
    const { a, b, settle } = sessionOf(document());
    const start = look(settle());
    a.run(setTheme(theme(0)));
    a.run(applyStyleSet("report"));
    settle();
    b.run(setTheme(theme(1)));
    const { theme: wanted } = look(b.getDocument());
    a.run(undo);
    a.run(undo);
    const got = look(settle());
    expect(got.theme).toEqual(wanted);
    expect(got.defaults).toEqual(start.defaults);
  });
});
