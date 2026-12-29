import { describe, expect, it } from "vitest";
import { asOpened, closeUp } from "../page/src/closeUp";
import {
  boxOf,
  foldedBox,
  groupsOf,
  hiddenIn,
  middle,
  type Box,
  type Thing,
} from "../page/src/model";

const el = (
  id: string,
  type: string,
  x: number,
  y: number,
  w: number,
  h: number,
) => ({ id, type, map: "m", x, y, w, h }) as Thing;
/** Where each thing in sight is seen. */
function look(all: Thing[], folds: string[]) {
  const folded = new Set(folds);
  const hidden = hiddenIn(groupsOf(all), folded);
  const things = all.filter((t) => !hidden.has(t.id));
  const close = closeUp(things, folded);
  const boxes = things.map((t): [string, Box] => {
    const b = folded.has(t.id) ? foldedBox(boxOf(t)) : boxOf(t);
    const at = close.to(middle(b));
    return [t.id, { ...b, x: at.x - b.w / 2, y: at.y - b.h / 2 }];
  });
  return { close, things, boxes: new Map(boxes) };
}
const touch = (a: Box, b: Box) =>
  a.x < b.x + b.w - 0.01 &&
  b.x < a.x + a.w - 0.01 &&
  a.y < b.y + b.h - 0.01 &&
  b.y < a.y + a.h - 0.01;

// Three groups side by side, 52 apart, as on a real map.
const row = [0, 1, 2].map((i) => el(`g${i}`, "group", i * 659, 0, 607, 843));

describe("the space around folded groups", () => {
  it("with none folded, nothing moves", () => {
    const { close } = look(row, []);
    expect(close.to({ x: 700, y: 10 })).toEqual({ x: 700, y: 10 });
    expect(close.from({ x: 700, y: 10 })).toEqual({ x: 700, y: 10 });
  });
  it("closes, with room left for an arrow and its words", () => {
    const { boxes } = look(row, ["g0", "g1", "g2"]);
    const [a, b, c] = [...boxes.values()] as [Box, Box, Box];
    expect(b.x - (a.x + a.w)).toBeCloseTo(160);
    expect(c.x - (b.x + b.w)).toBeCloseTo(160);
    expect(a.y).toBe(c.y);
  });
  it("around one of them, the others come closer and stay lined up", () => {
    const { boxes } = look(row, ["g1"]);
    expect(boxes.get("g1")!.x - 607).toBeCloseTo(160);
    expect(boxes.get("g2")!.y).toBe(0);
    expect(boxes.get("g2")!.x).toBeLessThan(1318);
  });
  it("space that was there without a group stays", () => {
    const far = [...row, el("n", "note", 4000, 0, 200, 100)];
    const { boxes } = look(far, ["g0", "g1", "g2"]);
    const g = boxes.get("g2")!;
    expect(boxes.get("n")!.x - (g.x + g.w)).toBeCloseTo(4000 - 1925);
  });
  it("what is dropped between two is saved between their places", () => {
    const { close, boxes } = look(row, ["g0", "g1", "g2"]);
    const a = boxes.get("g0")!;
    for (const by of [20, 80, 140]) {
      const x = close.from({ x: a.x + a.w + by, y: 420 }).x;
      expect(x).toBeGreaterThan(607);
      expect(x).toBeLessThan(659);
      expect(close.to({ x, y: 420 }).x).toBeCloseTo(a.x + a.w + by);
    }
  });
  it("never puts a thing on another, and a thing's place is found back", () => {
    let seed = 7;
    const any = (n: number) => (seed = (seed * 16_807) % 2_147_483_647) % n;
    let closed = 0;
    for (let round = 0; round < 200; round++) {
      const all: Thing[] = [];
      for (let i = 0; i < 40; i++) {
        const group = i % 3 === 0;
        const t = el(
          `t${i}`,
          group ? "group" : "note",
          any(4000),
          any(2500),
          group ? 300 + any(500) : 100 + any(150),
          group ? 200 + any(400) : 80 + any(100),
        );
        if (!all.some((o) => touch(boxOf(o), boxOf(t)))) all.push(t);
      }
      const folds = all
        .filter((t) => t.type === "group" && any(3))
        .map((t) => t.id);
      const { boxes, close, things } = look(all, folds);
      const list = [...boxes.values()];
      list.forEach((a, i) =>
        list.slice(i + 1).forEach((b) => expect(touch(a, b)).toBe(false)),
      );
      for (const t of things) {
        const m = middle(boxOf(t));
        const back = close.from(close.to(m));
        expect(back.x).toBeCloseTo(m.x, 3);
        expect(back.y).toBeCloseTo(m.y, 3);
        if (Math.abs(close.to(m).x - m.x) > 1) closed++;
      }
    }
    expect(closed).toBeGreaterThan(200);
  });
});

it("shows a map as it opens: its folded groups small, what is in them left out", () => {
  const g = { ...el("g", "group", 0, 0, 1000, 800), folded: true } as Thing;
  const all = [
    g,
    el("in", "note", 100, 100, 200, 100),
    el("out", "note", 1400, 350, 200, 100),
  ];
  const seen = asOpened(all);
  expect(seen.map((s) => s.t.id)).toEqual(["g", "out"]);
  const { boxes: by } = look(all, ["g"]);
  for (const { t, box } of seen) expect(box).toEqual(by.get(t.id));
  const open = [{ ...g, folded: false } as Thing, ...all.slice(1)];
  expect(asOpened(open).map((s) => s.box)).toEqual(open.map(boxOf));
});
