import { describe, expect, it } from "vitest";
import { fit, pictureOf, unionOf } from "../page/src/model";
import type { Box, View } from "../page/src/model";
import {
  dive,
  openSize,
  roomFor,
  stageZoom,
  travel,
  viewInto,
  viewOn,
  type Opening,
} from "../page/src/stage";

const box = { x: 100, y: 100, w: 240, h: 148 };
const open = (p = 1, more = {}): Opening => ({
  id: "a",
  p,
  box,
  w: 640,
  h: 548,
  ...more,
});
const touch = (a: Box, b: Box) =>
  a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

describe("the room made for an open thing", () => {
  it("grows it around its middle, step by step", () => {
    expect(roomFor(box, [open(0)], { id: "a" })).toEqual(box);
    expect(roomFor(box, [open(0.5)], { id: "a" })).toEqual({
      x: 0,
      y: 0,
      w: 440,
      h: 348,
    });
    expect(roomFor(box, [open()], { id: "a" })).toEqual({
      x: -100,
      y: -100,
      w: 640,
      h: 548,
    });
  });

  it("moves the others aside by half of it, and keeps a row a row", () => {
    const right = { x: 400, y: 100, w: 240, h: 148 };
    const far = { x: 900, y: 100, w: 240, h: 148 };
    const below = { x: 100, y: 300, w: 240, h: 148 };
    expect(roomFor(right, [open()])).toEqual({ ...right, x: 600 });
    expect(roomFor(far, [open()])).toEqual({ ...far, x: 1100 });
    expect(roomFor(below, [open()])).toEqual({ ...below, y: 500 });
  });

  it("shrinks one that is larger than the screen, and moves nothing else", () => {
    const small = open(1, { w: 140, h: 100 });
    expect(roomFor(box, [small], { id: "a" })).toEqual({
      x: 150,
      y: 124,
      w: 140,
      h: 100,
    });
    const right = { x: 400, y: 100, w: 240, h: 148 };
    expect(roomFor(right, [small])).toEqual(right);
    expect(roomFor(box, [small], { id: "g", group: true })).toEqual(box);
  });

  it("puts nothing on anything, wherever things are and however far it is open", () => {
    let seed = 7;
    const any = (n: number) => (seed = (seed * 48271) % 2147483647) % n;
    for (let round = 0; round < 60; round++) {
      const all: Box[] = [box];
      for (let i = 0; i < 40; i++) {
        const b = {
          x: any(1600) - 600,
          y: any(1600) - 600,
          w: 80 + any(200),
          h: 60 + any(120),
        };
        if (!all.some((o) => touch(o, b))) all.push(b);
      }
      for (const p of [0.3, 1]) {
        const now = all.map((b, i) =>
          roomFor(b, [open(p)], { id: i ? "" : "a" }),
        );
        for (const [i, a] of now.entries())
          for (const b of now.slice(i + 1)) expect(touch(a, b)).toBe(false);
      }
    }
  });

  it("grows the group it is in, and only moves another", () => {
    const own = { x: 80, y: 60, w: 600, h: 400 };
    const other = { x: 800, y: 60, w: 300, h: 400 };
    expect(roomFor(own, [open()], { group: true })).toEqual({
      x: -120,
      y: -140,
      w: 1000,
      h: 800,
    });
    const moved = roomFor(other, [open()], { group: true });
    expect([moved.x, moved.w]).toEqual([1000, 300]);
  });
});

describe("how it opens", () => {
  it("is read from further away on a wide screen", () => {
    expect(stageZoom({ w: 900, h: 700 })).toBe(1);
    expect(stageZoom({ w: 1920, h: 1000 })).toBe(1.5);
    expect(stageZoom({ w: 4000, h: 2000 })).toBe(1.6);
  });
  it("fills almost the whole screen, whatever its zoom", () => {
    expect(openSize({ w: 1240, h: 530 })).toEqual({ w: 1200, h: 490 });
    expect(openSize({ w: 1920, h: 1000 })).toEqual({ w: 1253, h: 640 });
    expect(openSize({ w: 390, h: 760 })).toEqual({ w: 370, h: 740 });
  });
});

describe("the way from one view to another", () => {
  const screen = { w: 1000, h: 600 };
  const from: View = { tx: 0, ty: 0, zoom: 1 };
  it("starts and lands where it is told, and steps back on a long way only", () => {
    const near = travel(from, viewOn({ ...box, x: 420 }, 1, screen), screen);
    const to = viewOn({ ...box, x: 3000 }, 1, screen);
    const far = travel(from, to, screen);
    expect(far.at(0)).toEqual(from);
    expect(far.at(1)).toBe(to);
    expect(near.at(0.5).zoom).toBeGreaterThan(0.95);
    expect(far.at(0.5).zoom).toBeCloseTo(0.6);
    expect(far.ms).toBe(900);
    expect(near.ms).toBeLessThan(600);
  });
});

describe("the way into a map", () => {
  const screen = { w: 1200, h: 800 };
  const card = { x: 500, y: 300, w: 300, h: 244 };
  const inside = [
    { x: -400, y: 100, w: 900, h: 500 },
    { x: 2000, y: 900, w: 240, h: 148 },
  ];
  it("ends where its picture is the map itself, once opened", () => {
    const all = unionOf(inside);
    const to = viewInto(card, inside, screen);
    const then = fit(all, screen.w, screen.h);
    const p = pictureOf(card);
    const k = Math.min(p.w / all.w, p.h / all.h);
    // The middle of the picture is the middle of the map.
    const mid = (b: Box, v: View, x: "x" | "y") =>
      (b[x] + (x === "x" ? b.w : b.h) / 2) * v.zoom + (x === "x" ? v.tx : v.ty);
    expect(to.zoom * k).toBeCloseTo(then.zoom, 6);
    expect(mid(p, to, "x")).toBeCloseTo(mid(all, then, "x"), 4);
    expect(mid(p, to, "y")).toBeCloseTo(mid(all, then, "y"), 4);
  });
  it("shows an empty map by its card", () => {
    expect(viewInto(card, [], screen)).toEqual(fit(card, 1200, 800, 8));
  });
  it("never lets the card out of the screen, and lands", () => {
    const from: View = { tx: -200, ty: -100, zoom: 0.8 };
    const to = viewInto(card, inside, screen);
    const way = dive(from, to, screen);
    expect(way.at(0)).toEqual(from);
    expect(way.at(1)).toBe(to);
    for (let t = 0; t <= 1; t += 0.05) {
      const v = way.at(t);
      const x = (card.x + card.w / 2) * v.zoom + v.tx;
      expect(x).toBeGreaterThan(0);
      expect(x).toBeLessThan(screen.w);
    }
    const flat = dive(from, { ...from, tx: 300 }, screen);
    expect(flat.at(0.5).tx).toBeCloseTo(50);
  });
});
