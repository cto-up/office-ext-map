import { textWords } from "office-ext-sdk/text";
import { describe, expect, it } from "vitest";
import {
  CHART_LIMIT,
  CHARTS,
  initials,
  LIST_LIMIT,
  movePoint,
  readNumber,
  ticksOf,
  type Chart,
  type ChartData,
  type Flow,
  type Missing,
  type Point,
} from "../page/src/figures";
import { partsOf, type Layout, type Parts } from "../page/src/layouts";
import type { NoteEl } from "../page/src/model";
import { atColon, type Item } from "../page/src/reading";
import { SAMPLES, type Sample } from "./browser/figures.sample";

const of = (text: string, layout: Layout) =>
  partsOf(
    {
      ...{ id: "n", type: "note", map: "m", x: 0, y: 0, w: 1, h: 1 },
      ...{ color: "blue", image: "i", text },
      ...{ images: "abcde".split("").map((image) => ({ image, alt: "" })) },
    } as NoteEl,
    layout,
  );
const figure = <T>(text: string, layout: Layout) =>
  (of(text, layout) as Parts).figure as T;
const table = (rows: number, series = 1, cell = (i: number) => `${i + 1}`) =>
  [
    `| a |${" s |".repeat(series)}`,
    `|---|${"---|".repeat(series)}`,
    ...Array.from({ length: rows }, (_, i) =>
      [`| r${i} |`, ...Array(series).fill(` ${cell(i)} |`)].join(""),
    ),
  ].join("\n");
const list = (n: number, entry = (i: number) => `e${i}: what`) =>
  Array.from({ length: n }, (_, i) => `- ${entry(i)}`).join("\n");
const said = (p?: { text: string }) => p && textWords(p.text).trim();

describe("a number", () => {
  it.each([
    ["48%", 48, "%"],
    ["12,5 %", 12.5, "%"],
    ["1 200", 1200, ""],
    ["1\u202f200 €", 1200, "€"],
    ["1,200", 1200, ""],
    ["0,125", 0.125, ""],
    ["1,234.5", 1234.5, ""],
    ["1.234,5", 1234.5, ""],
    ["1.234.567", 1234567, ""],
    ["1'200", 1200, ""],
    ["€3.2M", 3.2e6, "€"],
    ["3.2 M€", 3.2e6, "€"],
    ["800 k€", 8e5, "€"],
    ["−5 °C", -5, "°c"],
    ["-$4", -4, "$"],
    ["+7", 7, ""],
    ["≈ 12", 12, ""],
    ["12 days", 12, "day"],
    ["1 day", 1, "day"],
    ["3 m", 3, "m"],
  ])("%j is %d in %j", (text, value, unit) => {
    const n = readNumber(text)!;
    expect(n.value).toBeCloseTo(value, 6);
    expect(n.unit).toBe(unit);
  });
  it.each(["", "none", "24/7", "1 2", "12-15", "about 12", "Q1 2026"])(
    "%j is none",
    (text) => expect(readNumber(text)).toBeNull(),
  );
});

it("an axis goes by round numbers, from under the lowest to over the highest", () => {
  expect(ticksOf(0, 71)).toEqual([0, 20, 40, 60, 80]);
  expect(ticksOf(-12, 30)).toEqual([-20, 0, 20, 40]);
  expect(ticksOf(0, 0.3)).toEqual([0, 0.1, 0.2, 0.3]);
  expect(ticksOf(5, 5).length).toBeGreaterThan(1);
  for (let i = 1; i < 200; i++) {
    const t = ticksOf(-i / 7, i * 13.7);
    expect(t[0]).toBeLessThanOrEqual(-i / 7);
    expect(t.at(-1)).toBeGreaterThanOrEqual(i * 13.7);
    expect(t.length).toBeLessThanOrEqual(7);
  }
});

describe("a chart", () => {
  it("has the names, the numbers, and the words as they were typed", () => {
    const { chart } = figure<{ chart: ChartData }>(
      "# T\n\nAbove\n\n| Month | Us | Them |\n|---|---|---|\n| **May** | 1.2 M€ | |\n| June | 900 k€ | 2 M€ |\n\nUnder",
      "bars",
    );
    expect(chart).toMatchObject({ title: "Month", names: ["May", "June"] });
    expect(chart.series).toEqual([
      { name: "Us", values: [1.2e6, 9e5], said: ["1.2 M€", "900 k€"] },
      { name: "Them", values: [null, 2e6], said: ["", "2 M€"] },
    ]);
    expect(chart.unit).toEqual({ before: "", after: " M€", scale: 1e6 });
    const parts = of(table(2) + "\n\nUnder", "bars") as Parts;
    expect([said(parts.lead), said(parts.under)]).toEqual([undefined, "Under"]);
  });
  it.each(CHARTS)("%s has its limits, one over is refused", (chart: Chart) => {
    const { rows, series } = CHART_LIMIT[chart];
    expect(of(table(rows[1], series), chart)).toHaveProperty("figure");
    expect(of(table(rows[0], series), chart)).toHaveProperty("figure");
    expect(of(table(rows[1] + 1), chart)).toEqual({
      ...{ needs: "rows", n: rows[1] + 1, max: rows[1] },
    });
    expect(of(table(rows[1], series + 1), chart)).toEqual({
      ...{ needs: "series", n: series + 1, max: series },
    });
    if (rows[0] > 1)
      expect(of(table(rows[0] - 1), chart)).toEqual({
        ...{ needs: "fewRows", n: rows[0] },
      });
    expect(
      of(
        table(4, 1, (i) => ["1 €", "2%"][i % 2]!),
        chart,
      ),
    ).toEqual({
      needs: "units",
    });
    expect(
      of(
        table(4, 1, () => "much"),
        chart,
      ),
    ).toEqual({ needs: "figures" });
    expect(of("no table", chart)).toEqual({ needs: "figures" });
    const signed = of(
      table(4, 1, (i) => `${i - 2}`),
      chart,
    );
    if (CHART_LIMIT[chart].signed) expect(signed).toHaveProperty("figure");
    else expect(signed).toEqual({ needs: "positive" });
  });
});

it("a gauge is a share, from 0 to 100", () => {
  expect(of("100%\n\nof them", "gauge")).toHaveProperty("share", 100);
  for (const text of ["101%", "12 weeks", "-5%"])
    expect(of(text, "gauge")).toEqual({ needs: "percent" });
});

describe("a list", () => {
  const items = (text: string, layout: Layout = "steps") =>
    figure<{ items: Item[] }>(text, layout).items;
  it("has what is before its colon apart", () => {
    const all = items(
      "1. One: a\n2. **Two:** b\n3. [a: b](https://a.test)\n4. at 12:30\n5. Cinq : six : sept",
    );
    expect(all.map((i) => [said(i.head), said(i.rest)])).toEqual([
      ["One", "a"],
      ["Two", "b"],
      ["a: b", undefined],
      ["at 12:30", undefined],
      ["Cinq", "six : sept"],
    ]);
    expect(atColon("nothing after:")).toEqual(["nothing after", ""]);
  });
  it("keeps what is under an entry, and counts its boxes", () => {
    const own = items("- [ ] One: a\n  - [x] more\n- [ ] Two\n  and more");
    expect(own.map((i) => [i.head.boxes, i.rest?.boxes])).toEqual([
      [0, 1],
      [2, undefined],
    ]);
    expect(own[0]!.head.text).toBe("- [ ] One");
  });
  it.each([
    "steps",
    "cycle",
    "pyramid",
    "iceberg",
    "decision",
    "people",
  ] as const)("of %s has its limits, one over is refused", (layout) => {
    const [min, max] = LIST_LIMIT[layout];
    expect(of(list(max), layout)).toHaveProperty("figure");
    expect(of(list(min), layout)).toHaveProperty("figure");
    expect(of(list(max + 1), layout)).toEqual({
      ...{ needs: "entries", n: max + 1, max },
    });
    expect(of("none", layout)).toEqual({ needs: "list", n: min });
  });
  it("of a tree has 3 levels and 16 entries", () => {
    const [a, b] = items("- a\n  - b: c\n    - d\n  - e\n- f", "tree");
    expect(said(a!.head)).toBe("a");
    expect(a!.items.map((i) => said(i.head))).toEqual(["b", "e"]);
    expect(said(a!.items[0]!.rest)).toBe("c");
    expect(a!.items[0]!.items.map((i) => said(i.head))).toEqual(["d"]);
    expect(b!.items).toEqual([]);
    expect(of(list(4), "tree")).toEqual({ needs: "nested" });
    expect(of("- a\n  - b\n    - c\n      - d", "tree")).toEqual({
      ...{ needs: "levels", n: 4, max: 3 },
    });
    const wide = (n: number) => `- a\n${list(n).replace(/^/gm, "  ")}`;
    expect(of(wide(15), "tree")).toHaveProperty("figure");
    expect(of(wide(16), "tree")).toEqual({ needs: "entries", n: 17, max: 16 });
  });
  it("of cases says what to do in each", () => {
    expect(of("- a: b\n- c", "decision")).toEqual({ needs: "colons" });
  });
});

it.each([
  ["Lea Martin", "LM"],
  ["Ana de la Cruz", "AC"],
  ["Émile", "É"],
  ["Jean-Luc", "JL"],
  ["Jean-Luc Moreau", "JM"],
  ["(Tom) Hart", "TH"],
  ["李雷", "李"],
  ["42", ""],
])("%s has the initials %s", (name, is) => expect(initials(name)).toBe(is));

describe("points", () => {
  const points = (text: string) =>
    figure<{ points: Point[] }>(text, "points").points;
  it("are where they say, in a row when they do not", () => {
    const all = points(
      "- 30,40: The menu\n- Next\n- 70;65: Total: all of it\n- 120,4: no",
    );
    expect(all.map((p) => p.at)).toEqual([
      [30, 40],
      [40, 50],
      [70, 65],
      [80, 50],
    ]);
    expect(all.map((p) => [said(p.head), said(p.rest)])).toEqual([
      ["The menu", undefined],
      ["Next", undefined],
      ["Total", "all of it"],
      ["120,4", "no"],
    ]);
  });
  it("are moved in the text, and nothing else is", () => {
    const text = "# T\n\n- 30,40: The menu\n1. [ ] Next: a";
    expect(movePoint(text, 2, [31.4, 0])).toBe(
      "# T\n\n- 31,0: The menu\n1. [ ] Next: a",
    );
    const moved = movePoint(text, 3, [100, 7]);
    expect(moved.split("\n")[3]).toBe("1. [ ] 100,7: Next: a");
    expect(movePoint(text, 0, [1, 1])).toBe(text);
    expect(movePoint(text, 99, [1, 1])).toBe(text);
  });
  it("a box before a place is still a box", () => {
    const [p] = points("- [x] 10,20: Done: yes");
    expect([p!.at, said(p!.head)]).toEqual([[10, 20], "Done"]);
  });
  it("are 8 at most", () => {
    expect(of(list(8), "points")).toHaveProperty("figure");
    expect(of(list(9), "points")).toEqual({ needs: "entries", n: 9, max: 8 });
  });
});

describe("arrows", () => {
  const flow = (text: string) => figure<{ flow: Flow }>(text, "flow").flow;
  it("join names, the same name once", () => {
    expect(
      flow("- **Request** -> Review → Done\n- review --> Request: to correct"),
    ).toEqual({
      boxes: ["Request", "Review", "Done"],
      arrows: [
        { from: 0, to: 1, label: "" },
        { from: 1, to: 2, label: "" },
        { from: 1, to: 0, label: "to correct" },
      ],
    });
  });
  it.each(["- a", "- a ->", "- a -> a", "words", "- a -> b\n- c"])(
    "are not in %j",
    (text) => expect(of(text, "flow")).toEqual({ needs: "arrows" }),
  );
  it("are 20 at most, between 14 names", () => {
    const row = (n: number) =>
      `- ${Array.from({ length: n }, (_, i) => `n${i}`).join(" -> ")}`;
    expect(flow(row(14)).boxes).toHaveLength(14);
    expect(of(row(15), "flow")).toEqual({ needs: "boxes", n: 15, max: 14 });
    const many = (n: number) => list(n, (i) => `a -> b${i % 5}`);
    expect(flow(many(20)).arrows).toHaveLength(20);
    expect(of(many(21), "flow")).toEqual({
      needs: "manyArrows",
      n: 21,
      max: 20,
    });
  });
});

describe("a conversation", () => {
  const turns = (text: string) =>
    figure<{ items: Item[] }>(text, "dialogue").items.map((i) => [
      said(i.head),
      said(i.rest),
    ]);
  it("is made of lines, or of a list", () => {
    const is = [
      ["Ana", "Hello: you"],
      ["Ben", "Hi"],
    ];
    expect(turns("# T\n\nAna: Hello: you\nBen: Hi")).toEqual(is);
    expect(turns("Ana: Hello: you\n\nBen: Hi\n\n- after")).toEqual(is);
    expect(turns("Intro\n\n**Ana:** Hello: you\n\nBen: Hi")).toEqual(is);
    expect(turns("- Ana: Hello: you\n- Ben: Hi")).toEqual(is);
  });
  it("needs who speaks on each line, and 10 lines at most", () => {
    const says = (n: number) =>
      Array.from({ length: n }, (_, i) => `W${i}: a`).join("\n");
    expect(of("Ana: Hello\nand more", "dialogue")).toEqual({
      needs: "speakers",
    });
    expect(of("Ana: Hello", "dialogue")).toEqual({ needs: "speakers" });
    expect(of(says(10), "dialogue")).toHaveProperty("figure");
    expect(of(says(11), "dialogue")).toEqual({
      needs: "turns",
      n: 11,
      max: 10,
    });
  });
});

it("what is above Before is the gain, of 40 characters at most", () => {
  const text = (gain: string) => `${gain}\n\n## A\na\n\n## B\nb`;
  expect(said((of(text("6 h -> 5 min"), "before") as Parts).gain)).toBe(
    "6 h → 5 min",
  );
  expect(of(text("é".repeat(40)), "before")).toHaveProperty("gain");
  expect(of(text("é".repeat(41)), "before")).toEqual({
    ...{ needs: "gain", n: 41, max: 40 },
  });
  expect(of("## A\na\n\n## B\nb", "before")).toHaveProperty("columns");
});

it("a table has 12 rows and 6 columns at most", () => {
  expect(of(table(12, 5), "table")).toHaveProperty("figure");
  expect(of(table(13, 5), "table")).toEqual({ needs: "rows", n: 13, max: 12 });
  expect(of(table(2, 6), "table")).toEqual({ needs: "columns", n: 7, max: 6 });
  expect(of("none", "table")).toEqual({ needs: "table" });
});

it("a definition has a word and its meaning", () => {
  expect(of("Churn", "term")).toEqual({ needs: "meaning" });
  expect(of("Churn\nWho leaves", "term")).toHaveProperty("rest");
});

it("Cover and Points need an image", () => {
  for (const layout of ["cover", "points"] as Layout[])
    expect(
      partsOf({ type: "note", text: SAMPLES.points } as NoteEl, layout),
    ).toEqual({ needs: "image" } satisfies Missing);
});

it("each sample suits its layout", () => {
  for (const [layout, text] of Object.entries(SAMPLES))
    expect(of(text, layout as Sample), layout).not.toHaveProperty("needs");
});

describe("key figures", () => {
  const n = (count: number, number = "25 %") =>
    of(
      list(count, () => `${number}: words`),
      "stats",
    );
  it("are 2 to 4", () => {
    expect(n(1)).toEqual({ needs: "list", n: 2 });
    expect(n(2)).toHaveProperty("figure");
    expect(n(4)).toHaveProperty("figure");
    expect(n(5)).toEqual({ needs: "entries", n: 5, max: 4 });
  });
  it("each have a number of 12 characters at most, and their words", () => {
    const missing = { needs: "numbers", n: 0, max: 12 };
    expect(n(2, "1,234,567 km")).toHaveProperty("figure");
    expect(n(2, "12,345,678 km")).toEqual(missing);
    expect(n(2, "**48 %**")).toHaveProperty("figure");
    expect(n(2, "Half")).toEqual(missing);
    expect(of("- 25 %\n- 48 %", "stats")).toEqual(missing);
  });
});

it("a timeline has 2 to 8 entries, each with its date and its words", () => {
  const n = (count: number) => of(list(count), "timeline");
  expect(n(1)).toEqual({ needs: "list", n: 2 });
  expect(n(2)).toHaveProperty("figure");
  expect(n(8)).toHaveProperty("figure");
  expect(n(9)).toEqual({ needs: "entries", n: 9, max: 8 });
  expect(of("- June: a\n- July", "timeline")).toEqual({ needs: "dates" });
});

describe("a matrix", () => {
  const axes = (above: string) => {
    const parts = of(`${above}\n\n${list(4)}`, "matrix") as Parts;
    const { axes } = parts.figure as { axes?: { text: string }[] };
    return { axes: axes?.map(said), lead: said(parts.lead) };
  };
  it("has 4 entries, no more, no less", () => {
    expect(of(list(3), "matrix")).toEqual({ needs: "four", n: 3, max: 4 });
    expect(of(list(4), "matrix")).toHaveProperty("figure");
    expect(of(list(5), "matrix")).toEqual({ needs: "four", n: 5, max: 4 });
  });
  it("has 6 entries in a box at most", () => {
    const text = (n: number) =>
      `${list(3)}\n- Last\n${list(n).replace(/^/gm, "  ")}`;
    expect(of(text(6), "matrix")).toHaveProperty("figure");
    expect(of(text(7), "matrix")).toEqual({ needs: "inBox", n: 7, max: 6 });
  });
  it("takes the names of its axes from the line above it", () => {
    expect(axes("# Do first\n\nEffort / Value")).toEqual({
      axes: ["Effort", "Value"],
      lead: "Do first",
    });
    expect(axes("Effort / Value")).toEqual({
      axes: ["Effort", "Value"],
      lead: undefined,
    });
  });
  it("leaves any other line where it is", () => {
    const long = "é".repeat(30);
    expect(axes(`${long} / Value`).axes).toEqual([long, "Value"]);
    for (const line of [
      `${long}é / Value`,
      ...["and/or", "a / b / c", "# Effort / Value", "One\nEffort / Value"],
    ])
      expect(axes(line).axes, line).toBeUndefined();
  });
});

it("a list in an entry is under its words, but in a tree", () => {
  const text = "- a: one\n  - [ ] in a\n- b: two\n- c: three\n- d: four";
  for (const layout of [
    ...["steps", "timeline", "cycle", "pyramid", "iceberg", "matrix"],
    ...["decision", "people", "dialogue"],
  ] as Layout[]) {
    const [a] = figure<{ items: Item[] }>(text, layout).items;
    expect(said(a!.rest), layout).toMatch(/^one\s+in a$/);
    expect(a!.rest!.boxes).toBe(0);
  }
  const [point] = figure<{ points: Point[] }>(
    text.replace("a: one", "30,40: one"),
    "points",
  ).points;
  expect(said(point!.head)).toBe("one");
  expect(said(point!.rest)).toBe("in a");
  expect(said(figure<{ items: Item[] }>(text, "tree").items[0]!.rest)).toBe(
    "one",
  );
});
