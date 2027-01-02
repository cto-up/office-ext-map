import { describe, expect, it } from "vitest";
import { textWords } from "office-ext-sdk/text";
import extension from "../extension.json" with { type: "json" };
import {
  hasFigure,
  LAYOUTS,
  facesOf,
  isFramed,
  partsOf,
  picturesIn,
  shownAs,
  sideOf,
  type Figure,
  type Layout,
  type Parts,
} from "../page/src/layouts";
import type { NoteEl } from "../page/src/model";
import type { Item } from "../page/src/reading";
import { SAMPLES } from "./browser/figures.sample";

const note = (text: string, more: Partial<NoteEl> = {}): NoteEl => ({
  ...{ id: "n", type: "note", map: "m", x: 0, y: 0, w: 232, h: 148 },
  color: "blue",
  text,
  ...more,
});
const of = (text: string, layout: Layout, more?: Partial<NoteEl>) =>
  partsOf(note(text, more), layout);
const texts = (p: object) =>
  Object.fromEntries(
    Object.entries(p as Parts).map(([k, v]) => [
      k,
      Array.isArray(v)
        ? v.map((x) => x.text.trim())
        : typeof v === "object"
          ? v.text.trim()
          : v,
    ]),
  );

describe("a title", () => {
  it("has its first line large, a heading or not", () => {
    expect(texts(of("# One price\n\nIn January", "title"))).toEqual({
      lead: "# One price",
      rest: "In January",
    });
    expect(texts(of("One price\nIn January\n\n- a", "title"))).toEqual({
      lead: "One price",
      rest: "In January\n\n- a",
    });
    expect(texts(of("One price", "title"))).toEqual({ lead: "One price" });
  });
  it("does not cut what is bold over two lines", () => {
    expect(texts(of("**One\nprice** now\nand then", "title"))).toEqual({
      lead: "**One\nprice** now\nand then",
    });
  });
});

describe("a number", () => {
  it.each([
    ["42%", 42],
    ["## 0%\nof them", 0],
    ["**100 %**\n\nof them", 100],
    ["≈ 12,5 %", 12.5],
    ["101%", undefined],
    ["+42%", undefined],
    ["3.2 M€", undefined],
    ["CHF 1,200", undefined],
    ["12 weeks", undefined],
    ["-5 °C", undefined],
    ["24/7", undefined],
    ["123,456 days", undefined],
  ])("is taken from %j", (text, share) => {
    const parts = of(text, "number");
    expect(parts).not.toHaveProperty("needs");
    expect((parts as Parts).share).toBe(share);
  });
  it.each(["1,234,567 km+", "One price", "- 42%", "42% of them left", "%", ""])(
    "is not in %j",
    (text) => expect(of(text, "number")).toHaveProperty("needs"),
  );
  it("has 12 characters at most", () => {
    expect(of("1,234,567 km", "number")).not.toHaveProperty("needs");
    expect(of("12,345,678 km", "number")).toEqual({ needs: "number" });
  });
});

describe("a quote", () => {
  it("says who in its last paragraph, when there are several", () => {
    expect(texts(of("> They would.\n\nAcme", "quote"))).toEqual({
      lead: "> They would.",
      rest: "Acme",
    });
    expect(texts(of("They would.", "quote"))).toEqual({ lead: "They would." });
    expect(texts(of("Acme\n\n> They would.", "quote"))).toEqual({
      lead: "Acme\n\n> They would.",
    });
  });
});

describe("two columns", () => {
  const TWO = "## Today\n- a\n\n## January\n- b";
  it("are two headings with their words, and what is before them comes under", () => {
    expect(texts(of(TWO, "columns"))).toEqual({
      columns: ["## Today\n- a", "## January\n- b"],
    });
    expect(texts(of(`First.\n\n${TWO}`, "columns"))).toMatchObject({
      under: "First.",
    });
  });
  it.each([
    "## Today\n- a",
    "## Today\n\n## January\n- b",
    "## Today\n- a\n\n## January",
    `${TWO}\n\n## Later\n- c`,
    "```\n## Today\na\n## January\nb\n```",
  ])("are not in %j", (text) =>
    expect(of(text, "columns")).toEqual({ needs: "headings" }),
  );
});

describe("an image", () => {
  it("needs one, and no words", () => {
    expect(of("Words", "image")).toEqual({ needs: "image" });
    expect(of("", "image", { image: "i" })).toEqual({});
    expect(texts(of("## Plans\n- a", "image", { image: "i" }))).toEqual({
      lead: "## Plans",
      rest: "- a",
    });
  });
});

describe("whatever the layout", () => {
  const ALL = [
    "# Plans\n\nIntro [here][1] and\nthere\n\n1. one\n2. two\n\n[1]: https://a.test",
    "42%\nof **those** who left\n\n| a | b |\n| - | - |\n| c | d |",
    "Before\n\n## Today\n- [ ] x\n- [x] y\n\n---\n\n## January\n- [ ] z\n\nEnd",
    "- a\n- b\n\n```\ncode\n\nmore\n```\n\n> said\n> twice\n\nwho",
    ...Object.values(SAMPLES),
    "- a: b\n  - c\n    - d\n- [ ] e\n  - [x] f\n- 30,40: g\n  - h\n- i\n\nj",
  ];
  /** Its colons, arrows and places are drawn, and not said. */
  const drawn = (f: Figure, layout: Layout): string => {
    const items = (all: Item[]): string =>
      all
        .map(
          (i) =>
            textWords(`${i.head.text}\n\n${i.rest?.text ?? ""}`) +
            items(i.items),
        )
        .join(" ");
    if ("chart" in f)
      return [
        ...[f.chart.title, ...f.chart.series.map((s) => s.name)],
        ...f.chart.names.flatMap((n, i) => [
          ...[n, ...f.chart.series.map((s) => s.said[i])],
        ]),
      ].join(" ");
    if ("table" in f) return textWords(f.table.text);
    if ("flow" in f) return "";
    if ("points" in f) return items(f.points);
    if ("captions" in f) return items(f.captions);
    const axes = f.axes?.map((a) => textWords(a.text)).join(" / ") ?? "";
    // Only a tree draws the lists in its entries as such.
    if (layout !== "tree") expect(f.items.flatMap((i) => i.items)).toEqual([]);
    return `${axes} ${items(f.items)}`;
  };
  it("no word is left out, nor said twice", () => {
    const words = (s: string) => textWords(s).split(/\s+/).filter(Boolean);
    for (const text of ALL)
      for (const layout of LAYOUTS) {
        const p = of(text, layout, {
          image: "i",
          images: Array.from({ length: 5 }, () => ({ image: "j", alt: "" })),
        }) as Parts;
        if ("needs" in p) continue;
        if (p.figure && "flow" in p.figure) continue;
        const above =
          layout === "before"
            ? p.gain
            : hasFigure(layout)
              ? undefined
              : p.under;
        const all = [above, p.lead, p.rest, ...(p.columns ?? [])]
          .flatMap((x) => (x ? words(x.text) : []))
          .concat(p.figure ? words(drawn(p.figure, layout)) : [])
          .concat(hasFigure(layout) && p.under ? words(p.under.text) : []);
        const plain = (all: string[]) => all.join("").replace(/:|->|→|–/g, "");
        const typed =
          layout === "points" ? text.replace(/\d+,\d+: /g, "") : text;
        expect(plain(all), `${layout}: ${text}`).toBe(plain(words(typed)));
      }
  });
  it("a box is ticked where it is in the whole text", () => {
    const p = of(ALL[2]!, "columns") as Parts;
    expect(p.columns!.map((c) => c.boxes)).toEqual([0, 2]);
  });
  it("a link written with its address apart stays a link", () => {
    expect((of(ALL[0]!, "title") as Parts).rest!.text).toContain("[1]: https");
  });
});

it("a layout that no longer suits a note is kept, and shown as written", () => {
  expect(shownAs(note("42%", { layout: "number" })).layout).toBe("number");
  expect(shownAs(note("Many", { layout: "number" }))).toEqual({
    layout: "",
    parts: { rest: { text: "Many", boxes: 0 } },
  });
  expect(shownAs(note("Many")).layout).toBe("");
});

it("Office takes the layouts there are, and no other", () => {
  const { note } = extension.apps[0]!.elements;
  expect(note.properties.layout.enum).toEqual(["", ...LAYOUTS]);
  expect(note.required).not.toContain("layout");
  expect(note.additionalProperties).toBe(false);
});

describe("the side of an image", () => {
  const of = (more: Partial<NoteEl>, text = "One\n\ntwo") =>
    note(text, { image: "i", imageAt: "left", ...more });
  it("is in every layout but a cover", () => {
    for (const layout of ["", "title", "image", "quote"] as const)
      expect(sideOf(of({ layout })), layout).toBe("left");
    expect(sideOf(of({ layout: "cover" }))).toBe("");
    const images = [{ image: "j", alt: "" }];
    for (const layout of ["gallery", "logos"] as const)
      expect(sideOf(of({ layout, images }))).toBe("");
  });
  it("needs an image, words, and to be chosen", () => {
    expect(sideOf(of({ image: "" }))).toBe("");
    expect(sideOf(of({}, " "))).toBe("");
    expect(sideOf(of({ imageAt: "" }))).toBe("");
  });
  it("or a place of its own lets some of it be cut off", () => {
    const at = { imageAt: "" } as const;
    expect(isFramed(of({}))).toBe(true);
    expect(isFramed(of(at))).toBe(false);
    expect(isFramed(of({ ...at, layout: "cover" }))).toBe(true);
    expect(isFramed(of({ ...at, layout: "title" }))).toBe(true);
    expect(isFramed(of({ ...at, layout: "title", icon: "idea" }))).toBe(false);
  });
});

describe("the images of a note", () => {
  const some = (n: number, alt = (_: number) => "") =>
    Array.from({ length: n }, (_, i) => ({ image: `i${i}`, alt: alt(i) }));
  const withSome = (n: number, more: Partial<NoteEl>, text = "") => {
    const [first, ...images] = some(n);
    return note(text, { image: first?.image, images, ...more });
  };
  it("are 2 to 6 in a gallery, 2 to 12 as logos", () => {
    for (const [layout, max] of [
      ["gallery", 6],
      ["logos", 12],
    ] as const) {
      const n = (count: number) => partsOf(withSome(count, {}), layout);
      expect(n(1)).toEqual({ needs: "images", n: 1, max: 2 });
      expect(n(2)).toHaveProperty("figure");
      expect(n(max)).toHaveProperty("figure");
      expect(n(max + 1)).toEqual({ needs: "manyImages", n: max + 1, max });
    }
  });
  it("have a caption each at most", () => {
    const text = (n: number) => `# T\n\n${"- a: b\n".repeat(n)}\nend`;
    const n = (count: number) =>
      partsOf(withSome(3, {}, text(count)), "gallery");
    expect(n(2)).toHaveProperty("figure.captions.length", 2);
    expect(n(3)).toMatchObject({ lead: { text: "# T" } });
    expect(n(4)).toEqual({ needs: "captions", n: 4, max: 3 });
  });
  it("go to the person they are described by, then in order", () => {
    const of = (...alts: string[]) =>
      facesOf(
        ["Léa Martin", "Ana", "Ben"],
        alts.map((alt) => ({ image: alt, alt })),
      );
    const { faces, left } = of("x", "ANA ", "lea martin", "y", "z");
    expect(faces.map((f) => f?.alt)).toEqual(["lea martin", "ANA ", "x"]);
    expect(left.map((f) => f.alt)).toEqual(["y", "z"]);
    expect(of("Ben").faces.map((f) => f?.alt)).toEqual([
      ...[undefined, undefined, "Ben"],
    ]);
  });
  it("that a layout has no place for are the others", () => {
    const others = (n: number, more: Partial<NoteEl>, text: string) =>
      picturesIn(withSome(n, more, text)).others.map((p) => p.image);
    expect(others(3, { layout: "title" }, "One")).toEqual(["i1", "i2"]);
    expect(others(3, { layout: "gallery" }, "One")).toEqual([]);
    const people = "- Ana: a\n- Ben: b";
    expect(others(3, { layout: "people" }, people)).toEqual(["i2"]);
    expect(others(3, { layout: "people", imageAt: "left" }, people)).toEqual(
      [],
    );
  });
});

describe("an entry that starts with a number", () => {
  const entries = (text: string) => {
    const { figure } = of(text, "steps") as { figure: { items: Item[] } };
    return figure.items.map((i) => [
      textWords(i.head.text).trim(),
      textWords(i.rest?.text ?? "").trim(),
    ]);
  };
  it("keeps it", () => {
    expect(
      entries("# Layers\n\n- 1. Network: closed\n- 2) Web: HTTPS"),
    ).toEqual([
      ["1. Network", "closed"],
      ["2) Web", "HTTPS"],
    ]);
  });
  it("can have a list under it", () => {
    expect(entries("- 1. Network: closed\n  - a\n- 2. Web")).toEqual([
      ["1. Network", expect.stringMatching(/^closed\s+(- )?a$/)],
      ["2. Web", ""],
    ]);
  });
});
