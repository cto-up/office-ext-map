import type { AppElement, AppOp } from "office-ext-sdk";
import { applyOps } from "office-ext-sdk";
import { describe, expect, it } from "vitest";
import extension from "../extension.json" with { type: "json" };
import {
  around,
  beyond,
  boxOf,
  facing,
  fit,
  freeSpot,
  LIMIT,
  noteFor,
  withImage,
  groupsOf,
  inReadingOrder,
  COLORS,
  inverse,
  NOTE_ICONS,
  newId,
  snap,
  sorted,
  still,
  timeOf,
  toMap,
  unionOf,
  wayOf,
  withInside,
  zoomAt,
  ZOOM,
  type Thing,
} from "../page/src/model";

const page = (id: string, x: number, y: number): Thing => ({
  id,
  type: "page",
  map: "m",
  ref: id,
  x,
  y,
  w: 240,
});
const group = (
  id: string,
  x: number,
  y: number,
  w: number,
  h: number,
): Thing => ({
  id,
  type: "group",
  map: "m",
  title: id,
  x,
  y,
  w,
  h,
});

describe("what a map holds", () => {
  it("sorts the elements by map, whatever their order, and keeps what lost its map apart", () => {
    const { maps, of } = sorted(
      {
        a: { type: "arrow", map: "m1", from: "p", to: "q", label: "" },
        p: { type: "page", map: "m1", ref: "r", x: 0, y: 0, w: 240 },
        m2: { type: "map", name: "B", order: 2 },
        m1: { type: "map", name: "A", order: 1 },
        lost: { type: "note", map: "gone", x: 0, y: 0, w: 1, h: 1, text: "" },
      } as Record<string, AppElement>,
      "en",
    );
    expect(maps.map((m) => m.id)).toEqual(["m1", "m2"]);
    expect(of.get("m1")!.things.map((t) => t.id)).toEqual(["p"]);
    expect(of.get("m1")!.arrows.map((t) => t.id)).toEqual(["a"]);
    expect(of.get("gone")!.things).toHaveLength(1);
  });

  it("puts a thing in the smallest group that holds its middle, and moves it with all groups around", () => {
    const things = [
      group("big", 0, 0, 1000, 1000),
      group("small", 100, 100, 400, 400),
      page("in", 150, 150),
      page("half", 400, 150),
      page("out", 2000, 0),
    ];
    expect(Object.fromEntries(groupsOf(things))).toEqual({
      small: "big",
      in: "small",
      half: "big",
    });
    expect([...withInside(["big"], things)].sort()).toEqual([
      "big",
      "half",
      "in",
      "small",
    ]);
    expect([...withInside(["in"], things)]).toEqual(["in"]);
  });

  it("reads from the top, then from the left", () => {
    const things = [page("c", 0, 300), page("b", 300, 10), page("a", 0, 0)];
    expect(inReadingOrder(things).map((t) => t.id)).toEqual(["a", "b", "c"]);
  });

  it("places what an arrow ends at beyond the side it leaves", () => {
    const b = { x: 0, y: 0, w: 200, h: 100 };
    const size = { w: 240, h: 148 };
    expect(beyond(b, "right", size)).toEqual({ x: 200 + 96 + 120, y: 50 });
    expect(beyond(b, "top", size)).toEqual({ x: 100, y: -96 - 74 });
    expect(beyond(b, "left", size, { x: -300, y: 20 })).toEqual({
      x: -420,
      y: 20,
    });
    expect(facing(b, { x: 400, y: 120 })).toBe("right");
    expect(facing(b, { x: 100, y: 300 })).toBe("bottom");
    expect(facing(b, { x: -50, y: 60 })).toBe("left");
    expect(facing(b, { x: 150, y: -40 })).toBe("top");
  });

  it("finds a free place near a point, and lets a group be in the way", () => {
    const all: Thing[] = [group("g", -500, -500, 2000, 2000)];
    for (let i = 0; i < 30; i++) {
      const spot = freeSpot(all, { w: 240, h: 148 }, { x: 0, y: 0 });
      const next = page(`p${i}`, spot.x, spot.y);
      const b = boxOf(next);
      for (const o of all.slice(1).map(boxOf))
        expect(
          b.x < o.x + o.w &&
            o.x < b.x + b.w &&
            b.y < o.y + o.h &&
            o.y < b.y + b.h,
        ).toBe(false);
      all.push(next);
    }
    expect(all[1]).toMatchObject({ x: -120, y: -74 });
  });

  it("draws a group around things, with room for its title", () => {
    expect(around([page("a", 0, 0), page("b", 300, 200)])).toEqual({
      x: -24,
      y: -56,
      w: 588,
      h: 428,
    });
  });

  it("makes ids that say when, and are never the same", () => {
    const now = Date.UTC(2026, 11, 28);
    expect(timeOf(newId("map", now))).toBe(now);
    expect(
      new Set(Array.from({ length: 1000 }, () => newId("note"))).size,
    ).toBe(1000);
    expect(timeOf("whatever")).toBeLessThan(now * 1e6);
  });
});

describe("arrows and the view", () => {
  const at = (x: number, y: number) => ({ x, y, w: 100, h: 50 });
  it("leaves by the side that faces the other thing", () => {
    expect(wayOf(at(0, 0), at(300, 0)).points).toEqual([
      [100, 25],
      [300, 25],
    ]);
    expect(wayOf(at(300, 0), at(0, 0)).points).toEqual([
      [300, 25],
      [100, 25],
    ]);
    expect(wayOf(at(0, 0), at(0, 300)).points).toEqual([
      [50, 50],
      [50, 300],
    ]);
    expect(wayOf(at(0, 0), at(300, 100)).points).toEqual([
      [100, 25],
      [200, 25],
      [200, 125],
      [300, 125],
    ]);
  });

  it("keeps the point under the pointer when it zooms, within its limits", () => {
    const v = { tx: 10, ty: 20, zoom: 1 };
    const before = toMap(v, 200, 100);
    const after = toMap(zoomAt(v, 200, 100, 1.7), 200, 100);
    expect(after.x).toBeCloseTo(before.x);
    expect(after.y).toBeCloseTo(before.y);
    expect(zoomAt(v, 0, 0, 99).zoom).toBe(ZOOM.max);
    expect(zoomAt(v, 0, 0, 0).zoom).toBe(ZOOM.min);
  });

  it("shows the whole map, never larger than life, and an empty one from its middle", () => {
    const box = unionOf([at(0, 0), at(3000, 2000)]);
    const v = fit(box, 1000, 800);
    expect(box.w * v.zoom).toBeLessThanOrEqual(1000);
    expect(box.h * v.zoom).toBeLessThanOrEqual(800);
    expect(fit(at(0, 0), 1000, 800).zoom).toBe(1);
    expect(fit(unionOf([]), 1000, 800)).toEqual({ tx: 500, ty: 400, zoom: 1 });
  });

  it("lines up with what is near, and only then", () => {
    expect(snap(at(4, 200), [at(0, 0)], 1)).toEqual({ dx: -4, dy: 0 });
    expect(snap(at(30, 200), [at(1000, 0)], 1)).toEqual({ dx: 0, dy: 0 });
  });
});

describe("undo", () => {
  const start = (): Record<string, AppElement> => ({
    a: { type: "note", x: 0, y: 0, text: "one" },
    b: { type: "note", x: 5, y: 5, text: "two" },
  });
  const run = (all: Record<string, AppElement>, ops: AppOp[]) => {
    applyOps(all, ops);
    return all;
  };

  it.each<[string, AppOp[]]>([
    ["a new thing", [{ op: "put", id: "c", element: { type: "note", x: 1 } }]],
    ["a move", [{ op: "patch", id: "a", fields: { x: 9, y: 9 } }]],
    [
      "what was taken off",
      [
        { op: "del", id: "a" },
        { op: "del", id: "b" },
      ],
    ],
  ])("takes back %s", (_, ops) => {
    const all = start();
    const back = inverse(ops, all);
    run(all, ops);
    run(all, still(back, ops, all));
    expect(all).toEqual(start());
  });

  it("leaves what somebody else changed since", () => {
    const all = start();
    const mine: AppOp[] = [
      { op: "patch", id: "a", fields: { x: 9, text: "mine" } },
    ];
    const back = inverse(mine, all);
    run(all, mine);
    run(all, [{ op: "patch", id: "a", fields: { x: 50 } }]);
    run(all, still(back, mine, all));
    expect(all.a).toMatchObject({ x: 50, text: "one" });
  });

  it("does nothing on a thing that somebody took off", () => {
    const all = start();
    const mine: AppOp[] = [{ op: "patch", id: "a", fields: { x: 9 } }];
    const back = inverse(mine, all);
    run(all, [...mine, { op: "del", id: "a" }]);
    expect(still(back, mine, all)).toEqual([]);
  });
});

it("a note's colours and icons are those that Office lets in", () => {
  const { color, icon } = extension.apps[0]!.elements.note.properties;
  expect(color.enum).toEqual([...COLORS]);
  expect(icon.enum).toEqual(["", ...NOTE_ICONS]);
  expect(extension.apps[0]!.elements.note.required).not.toContain("icon");
  const group = extension.apps[0]!.elements.group;
  expect(group.properties.color.enum).toEqual(["", ...COLORS]);
  expect(group.properties.icon.enum).toEqual(["", ...NOTE_ICONS]);
  expect(group.required).toEqual(["type", "map", "x", "y", "w", "h", "title"]);
});

it("a note is made for its image, and grows by what the image takes", () => {
  expect(noteFor({ width: 400, height: 200 })).toEqual({ w: 320, h: 174 });
  expect(noteFor({ width: 10, height: 4000 })).toEqual({ w: 320, h: 480 });
  expect(noteFor({ width: 4000, height: 10 })).toEqual({ w: 320, h: 100 });
  const wide = { width: 400, height: 200 };
  expect(withImage({ w: 228, h: 148 }, 120, wide)).toBe(256);
  expect(withImage({ w: 228, h: 400 }, 20, wide)).toBe(400);
  expect(withImage({ w: 1200, h: 1190 }, 900, wide)).toBe(1200);
});
it("an image has the lengths that Office lets in", () => {
  const { image, imageAlt } = extension.apps[0]!.elements.note.properties;
  expect(image.maxLength).toBe(36);
  expect(imageAlt.maxLength).toBe(LIMIT.alt);
  expect(extension.apps[0]!.elements.note.required).not.toContain("image");
});
