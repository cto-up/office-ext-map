import { readdirSync, readFileSync, statSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { LAYOUTS, SIZES } from "../page/src/layouts";
import { COLORS } from "../page/src/model";
import {
  columnStyle,
  contrast,
  copyName,
  ENOUGH,
  FONTS,
  groundStyle,
  NOTE_COLORS,
  NOTES,
  paintOf,
  PAPER,
  SEEN,
  slideStyle,
  themeOf,
  THEMES,
  toneOn,
  tonesOf,
  type Theme,
} from "../page/src/themes";

/** These have words on more than the back. */
const READ_MORE = new Set<string>([
  ...["number", "title", "columns", "callout", "cover", "tree"],
]);
/** What is read in each layout, and what may be behind it. */
function pairs(theme: Theme) {
  const out: [string, string, string][] = [];
  const seen = new Set<string>();
  for (const color of COLORS)
    for (const layout of ["", ...LAYOUTS] as const) {
      const p = paintOf(theme, color, layout);
      // Many layouts have the very same colours, and read nothing more.
      const key = `${color} ${JSON.stringify(p)}`;
      if (seen.has(key) && !READ_MORE.has(layout)) continue;
      seen.add(key);
      const add = (what: string, ink: string, ...on: string[]) => {
        for (const b of on)
          out.push([`${theme.id} ${color} ${layout} ${what}`, ink, b]);
      };
      add("ink", p.ink, p.back);
      add("soft", p.soft, p.back);
      add("lead", p.lead, p.back);
      if (layout === "callout") add("callout", p.lead, p.area);
      if (layout === "cover") add("over a dark image", p.ink, "#000000");
      if (layout === "tree")
        for (const back of [p.area, p.mark]) {
          const { ink } = toneOn(back);
          out.push(
            ...texts(`${theme.id} ${color} on it`, columnStyle(back, ink)),
          );
        }
      if (layout === "number" && theme.notes !== "words")
        add("over the area", p.ink, p.area);
      if (layout === "title" && theme.notes === "slide")
        add("over the icon", p.ink, p.area);
      if (layout === "columns") {
        add("first", p.firstInk, p.first);
        add("second", p.secondInk, p.second);
        for (const [back, ink] of [
          [p.first, p.firstInk],
          [p.second, p.secondInk],
        ] as const)
          out.push(
            ...texts(`${theme.id} ${color} column`, columnStyle(back, ink)),
          );
      }
      out.push(
        ...texts(
          `${theme.id} ${color} ${layout}`,
          slideStyle(theme, color, layout),
        ),
      );
    }
  out.push(...texts(`${theme.id} page`, groundStyle(theme)));
  return out;
}
/** Of Office's names for the colours of a text: they are read back from HSL. */
function texts(
  what: string,
  style: Record<string, string>,
): [string, string, string][] {
  const of = (name: string) => {
    const [h, s, l] = style[`--${name}`]!.split(/[ %]+/).map(Number) as [
      number,
      number,
      number,
    ];
    const a = (s / 100) * Math.min(l / 100, 1 - l / 100);
    const f = (n: number) => {
      const k = (n + h / 30) % 12;
      const v = l / 100 - a * Math.max(-1, Math.min(k - 3, 9 - k, 1));
      return Math.round(255 * v)
        .toString(16)
        .padStart(2, "0");
    };
    return `#${f(0)}${f(8)}${f(4)}`;
  };
  return ["foreground", "muted-foreground", "link"].flatMap((ink) =>
    ["background", "muted"].map((on): [string, string, string] => [
      `${what}: ${ink} on ${on}`,
      of(ink),
      of(on),
    ]),
  );
}
const faint = (theme: Theme) =>
  pairs(theme)
    .map(([what, a, b]) => ({ what, a, b, is: contrast(a, b) }))
    .filter(({ is }) => is < ENOUGH);

/** What is drawn, on the ground and on the area: 6 tones of it too. */
const unseen = (theme: Theme) =>
  COLORS.flatMap((color) => {
    const p = paintOf(theme, color, "bars");
    const tones = tonesOf(p, 6).map((t) => t.back);
    return [p.pale, p.mark, p.deep, ...tones].flatMap((mark) =>
      [p.back, p.area].flatMap((on) => {
        const is = contrast(mark, on);
        return is < SEEN ? [{ theme: theme.id, color, mark, on, is }] : [];
      }),
    );
  });

describe("the words of a slide can be read", () => {
  it.each(THEMES)("in $name, on each colour and in each layout", (theme) =>
    expect([...faint(theme), ...unseen(theme)]).toEqual([]),
  );
  it("on any of 200 backgrounds, wherever the colour goes", () => {
    const bad: unknown[] = [];
    let seed = 11;
    const any = () => (seed = (seed * 48271) % 2147483647);
    for (let i = 0; i < 200; i++) {
      const background = `#${(any() % 0xffffff).toString(16).padStart(6, "0")}`;
      const theme = { ...PAPER, id: background, background };
      const it = { ...theme, notes: NOTES[i % 3]! };
      bad.push(...faint(it), ...unseen(it));
    }
    expect(bad).toEqual([]);
  }, 20_000);
});

it("a theme of the team is found, and never takes the place of ours", () => {
  const ocean = { ...PAPER, id: "o1", name: "Ocean" };
  expect(themeOf("o1", [ocean])).toBe(ocean);
  expect(themeOf("paper", [{ ...ocean, id: "paper" }])).toBe(PAPER);
});

it("a copy has a name that none has, never too long", () => {
  expect(copyName("Paper", ["Paper"])).toBe("Paper 2");
  expect(copyName("Paper 2", ["Paper", "Paper 2", "Paper 3"])).toBe("Paper 4");
  const long = "é".repeat(80);
  expect([...copyName(long, [long])]).toHaveLength(80);
});

it("a theme that is not known is Paper", () => {
  for (const id of [undefined, "", "gone"]) expect(themeOf(id)).toBe(PAPER);
  expect(themeOf("night").name).toBe("Night");
});

it("a larger size changes the largest words, never the smallest", () => {
  for (const layout of ["", ...LAYOUTS] as const) {
    const [a, b, c] = [SIZES.normal, SIZES.large, SIZES.huge].map(
      (s) => s[layout],
    ) as [any, any, any];
    expect(a.lead[0]).toBe(b.lead[0]);
    expect(b.lead[0]).toBe(c.lead[0]);
    expect(a.words <= b.words && b.words <= c.words).toBe(true);
    expect(a.lead[1] <= b.lead[1] && b.lead[1] <= c.lead[1]).toBe(true);
  }
});

it("the colours of the notes are those of the map", () => {
  const css = readFileSync("page/src/map.css", "utf8");
  for (const c of COLORS)
    expect(css).toContain(`.c-${c} {\n  --c: ${NOTE_COLORS[c][0]};`);
});

it("the fonts are in the page, 400 KB at most, each with its licence", () => {
  const dir = "page/src/fonts";
  const files = readdirSync(dir);
  const fonts = files.filter((f) => f.endsWith(".woff2"));
  const css = readFileSync("page/src/fonts.css", "utf8");
  for (const f of fonts) {
    expect(css).toContain(`./fonts/${f}`);
    expect(
      files.some((l) => l.endsWith(".OFL.txt") && f.startsWith(l.slice(0, -8))),
    ).toBe(true);
  }
  for (const { family } of Object.values(FONTS))
    expect(css).toContain(`font-family: ${family};`);
  const inPage = fonts.reduce(
    (n, f) => n + Math.ceil(statSync(`${dir}/${f}`).size / 3) * 4,
    0,
  );
  expect(inPage).toBeLessThan(400 * 1024);
});
