import { describe, expect, it } from "vitest";
import {
  foldedBox,
  groupsOf,
  hiddenIn,
  inverse,
  still,
  upFrom,
  type Thing,
} from "../page/src/model";
import { nextOf } from "../page/src/story";

const box = (id: string, type: string, x: number, w: number): Thing =>
  ({ id, type, map: "m", x, y: type === "group" ? 0 : 50, w, h: w }) as Thing;
// g holds a, b and the group k, which holds c; d is outside.
const things = [
  box("g", "group", 0, 1000),
  box("k", "group", 600, 300),
  box("a", "note", 20, 100),
  box("b", "note", 200, 100),
  box("c", "note", 650, 100),
  box("d", "note", 1200, 100),
];
const inside = groupsOf(things);

describe("what is in a folded group", () => {
  it("is hidden in the largest that is folded", () => {
    expect(upFrom(inside, "c")).toEqual(["k", "g"]);
    expect(hiddenIn(inside, new Set())).toEqual(new Map());
    expect(hiddenIn(inside, new Set(["k"]))).toEqual(new Map([["c", "k"]]));
    expect([...hiddenIn(inside, new Set(["k", "g"])).entries()].sort()).toEqual(
      [
        ["a", "g"],
        ["b", "g"],
        ["c", "g"],
        ["k", "g"],
      ],
    );
  });
  it("leaves a box in the middle, never larger than its place", () => {
    expect(foldedBox({ x: 0, y: 0, w: 1000, h: 500 })).toEqual({
      x: 380,
      y: 202,
      w: 240,
      h: 96,
    });
    expect(foldedBox({ x: 5, y: 5, w: 120, h: 100 }).w).toBe(120);
  });
  it("Undo of Start folded says no, as Office takes only yes or no", () => {
    const now = { g: { type: "group" } };
    const ops = [{ op: "patch" as const, id: "g", fields: { folded: true } }];
    const back = inverse(ops, now);
    expect(back).toEqual([{ op: "patch", id: "g", fields: { folded: false } }]);
    expect(still(back, ops, { g: { type: "group", folded: true } })).toEqual(
      back,
    );
  });
});

describe("the way of a story", () => {
  const order = ["g", "k", "a", "b", "c", "d"];
  const tell = (
    arrows: [string, string][],
    start: string,
    folded: string[] = [],
  ) => {
    const folds = new Set(folded);
    const told = new Set([start]);
    const way = [start];
    for (let at: string | undefined = start; way.length < 9; ) {
      at = nextOf(at, {
        order,
        inside,
        arrows: arrows.map(([from, to]) => ({ from, to })),
        told,
        seenAs: (id) => hiddenIn(inside, folds).get(id) ?? id,
      });
      if (!at || told.has(at)) break;
      folds.delete(at);
      told.add(at);
      way.push(at);
    }
    return way.join(" ");
  };
  it("goes to the box, then where the arrow led, then through the rest", () => {
    expect(tell([["d", "b"]], "d", ["g"])).toBe("d g b k c a");
  });
  it("leaves a group once all of it is told", () => {
    expect(
      tell(
        [
          ["a", "d"],
          ["a", "b"],
        ],
        "g",
      ),
    ).toBe("g k c a b d");
  });
  it("in a group that was not told, only arrows count", () => {
    expect(
      tell(
        [
          ["a", "d"],
          ["d", "b"],
        ],
        "a",
      ),
    ).toBe("a d b");
  });
});
