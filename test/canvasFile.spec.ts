import { describe, expect, it } from "vitest";
import {
  CanvasError,
  colorOf,
  MAX_FILE,
  placed,
  readCanvas,
  writeCanvas,
} from "../page/src/canvasFile";
import { LIMIT, type ArrowEl, type Thing } from "../page/src/model";

const ID = "0f0e0d0c-1111-4222-8333-444455556666";
const read = (o: unknown) => {
  const text = JSON.stringify(o);
  return readCanvas(text, text.length);
};
const node = (id: string, more: object) => ({
  id,
  x: 0,
  y: 0,
  width: 200,
  height: 100,
  ...more,
});
const why = (run: () => unknown) => {
  try {
    run();
  } catch (e) {
    return [(e as CanvasError).why, (e as CanvasError).size];
  }
};

/** The sample canvas of jsoncanvas.org, shortened to one of each. */
const SAMPLE = {
  nodes: [
    {
      id: "8132d4d894c80022",
      type: "file",
      file: "readme.md",
      x: -280,
      y: -200,
      width: 570,
      height: 560,
      color: "6",
    },
    {
      id: "7efdbbe0c4742315",
      type: "file",
      file: "_site/logo.svg",
      x: -280,
      y: -440,
      width: 217,
      height: 80,
    },
    {
      id: "59e896bc8da20699",
      type: "text",
      text: "Learn more:\n\n- [Apps](/docs/apps)",
      x: 40,
      y: -440,
      width: 250,
      height: 160,
    },
    {
      id: "0ba565e7f30e0652",
      type: "file",
      file: "spec/1.0.md",
      x: 360,
      y: -400,
      width: 400,
      height: 400,
    },
    {
      id: "g",
      type: "group",
      label: "Spec",
      x: 340,
      y: -460,
      width: 440,
      height: 480,
      background: "a.png",
    },
    {
      id: "l",
      type: "link",
      url: "https://obsidian.md",
      x: 0,
      y: 500,
      width: 400,
      height: 300,
      color: "#4a90d9",
    },
  ],
  edges: [
    {
      id: "6fa11ab87f90b8af",
      fromNode: "7efdbbe0c4742315",
      fromSide: "right",
      toNode: "59e896bc8da20699",
      toSide: "left",
      toEnd: "arrow",
      label: "says",
    },
    { id: "lost", fromNode: "7efdbbe0c4742315", toNode: "nowhere" },
  ],
};

describe("a file read", () => {
  it("takes the sample of the format, and says what is left out", () => {
    const got = read(SAMPLE);
    expect(got.things.map((t) => t.type)).toEqual([
      "note",
      "note",
      "note",
      "note",
      "group",
      "note",
    ]);
    expect([...got.files.values()]).toEqual(["readme", "logo.svg", "1.0"]);
    expect(got.things[0]).toMatchObject({
      x: -280,
      y: -200,
      w: 570,
      h: 560,
      color: "purple",
      text: "readme",
    });
    expect(got.things[5]).toMatchObject({
      text: "https://obsidian.md",
      color: "blue",
    });
    expect(got.arrows).toEqual([
      {
        key: "6fa11ab87f90b8af",
        type: "arrow",
        from: "7efdbbe0c4742315",
        to: "59e896bc8da20699",
        label: "says",
      },
    ]);
    expect(got.leftOut).toEqual({ backgrounds: 1, arrows: 1, others: 0 });
  });

  it("puts a page where a file or an address names one", () => {
    const got = read({
      nodes: [
        node("f", { type: "file", file: "Notes/Pricing.md" }),
        node("l", { type: "link", url: `https://a.b/i/${ID}` }),
        node("none", { type: "file", file: "Other.md" }),
      ],
    });
    expect(got.files.get("f")).toBe("Pricing");
    expect(got.links.get("l")).toEqual({ type: "card", ref: ID });
    const things = placed(
      got,
      new Map([
        ["f", { type: "page", ref: ID }],
        ["l", got.links.get("l")!],
      ]),
    );
    expect(things).toEqual([
      { key: "f", type: "page", ref: ID, x: 0, y: 0, w: 200 },
      { key: "l", type: "card", ref: ID, x: 0, y: 0, w: 200 },
      expect.objectContaining({ key: "none", type: "note", text: "Other" }),
    ]);
  });

  it.each(["{", "[]", "null", '"x"', '{"a":1}', '{"nodes":{}}'])(
    "refuses %s",
    (text) => {
      expect(why(() => readCanvas(text, text.length))).toEqual([
        "notCanvas",
        0,
      ]);
    },
  );

  it("takes 1 MB, 300 things, 500 arrows and a note of 2,000, and refuses one more", () => {
    const text = '{"nodes":[]}';
    expect(readCanvas(text, MAX_FILE).things).toEqual([]);
    expect(why(() => readCanvas(text, MAX_FILE + 1))).toEqual([
      "tooLarge",
      MAX_FILE + 1,
    ]);
    const many = (n: number) =>
      Array.from({ length: n }, (_, i) =>
        node(`n${i}`, { type: "text", text: "" }),
      );
    expect(read({ nodes: many(LIMIT.things) }).things).toHaveLength(300);
    expect(why(() => read({ nodes: many(301) }))).toEqual([
      "tooManyThings",
      301,
    ]);
    const edges = (n: number) =>
      Array.from({ length: n }, (_, i) => ({
        id: `e${i}`,
        fromNode: "n0",
        toNode: "n1",
      }));
    expect(read({ nodes: many(2), edges: edges(500) }).arrows).toHaveLength(
      500,
    );
    expect(why(() => read({ nodes: many(2), edges: edges(501) }))).toEqual([
      "tooManyArrows",
      501,
    ]);
    const note = (n: number) => ({
      nodes: [node("a", { type: "text", text: "é".repeat(n) })],
    });
    expect(read(note(2000)).things).toHaveLength(1);
    expect(why(() => read(note(2001)))).toEqual(["textTooLong", 2001]);
  });

  it("finds the nearest colour", () => {
    expect(
      ["1", "4", "#ff8800", "#00aaff", "#808080", undefined].map(colorOf),
    ).toEqual(["pink", "green", "orange", "blue", "yellow", "yellow"]);
  });
});

it("comes back the same from its own file, and says no title of what is closed", () => {
  const at = { map: "m", x: 10, y: -20 };
  const things: Thing[] = [
    {
      ...at,
      id: "n",
      type: "note",
      w: 232,
      h: 148,
      text: "<b>why</b>\nyearly",
      color: "green",
    },
    {
      ...at,
      id: "g",
      type: "group",
      w: 480,
      h: 320,
      title: "Said",
      color: "purple",
    },
    { ...at, id: "p", type: "page", w: 240, ref: ID },
    { ...at, id: "c", type: "card", w: 240, ref: ID },
    { ...at, id: "x", type: "page", w: 240, ref: "9".repeat(8) + ID.slice(8) },
  ];
  const arrows: ArrowEl[] = [
    { id: "a", type: "arrow", map: "m", from: "n", to: "p", label: "led to" },
    { id: "lost", type: "arrow", map: "m", from: "n", to: "gone", label: "" },
  ];
  const file = writeCanvas(
    things,
    arrows,
    (t) => (t.id === "x" ? null : "Three plans"),
    "Closed",
    "https://a.b",
  );
  expect(JSON.parse(file).nodes[0].type).toBe("group");
  expect(JSON.parse(file).nodes.find((n: any) => n.id === "x").text).toBe(
    "Closed",
  );
  const got = readCanvas(file, file.length);
  const back = placed(got, got.links);
  const plain = ({ id, map: _, ...t }: Thing | ArrowEl) => ({ key: id, ...t });
  const sort = (l: { key: string }[]) =>
    [...l].sort((a, b) => (a.key < b.key ? -1 : 1));
  expect(sort(back.filter((t) => t.key !== "x"))).toEqual(
    sort(things.slice(0, 4).map(plain)),
  );
  expect(got.arrows).toEqual([plain(arrows[0]!)]);
});

it("writes a map that is shown as a text with its name", () => {
  const sub = {
    id: "s",
    type: "submap",
    map: "m",
    ref: "k",
    x: 0,
    y: 0,
    w: 300,
  };
  const file = writeCanvas(
    [sub as Thing],
    [],
    () => "Security",
    "",
    "https://a.b",
  );
  expect(JSON.parse(file).nodes).toEqual([
    {
      id: "s",
      type: "text",
      x: 0,
      y: 0,
      width: 300,
      height: 244,
      text: "Security",
    },
  ]);
});
