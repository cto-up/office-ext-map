import { describe, expect, it } from "vitest";
import type { Box, NoteEl, View } from "../page/src/model";
import {
  openSize,
  roomFor,
  stageZoom,
  travel,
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
  const note = (text: string): NoteEl => ({
    id: "n",
    type: "note",
    map: "m",
    x: 0,
    y: 0,
    w: 200,
    h: 100,
    text,
    color: "yellow",
  });
  it("is as large as the screen and its text allow", () => {
    expect(stageZoom({ w: 900, h: 700 })).toBe(1);
    expect(stageZoom({ w: 1920, h: 1000 })).toBe(1.5);
    expect(stageZoom({ w: 4000, h: 2000 })).toBe(1.6);
    expect(openSize(note("Short"), { w: 390, h: 760 }).w).toBe(366);
    const short = openSize(note("Short"), { w: 1400, h: 900 });
    const long = openSize(note("Long ".repeat(400)), { w: 1400, h: 900 });
    expect(short.h).toBe(280);
    expect(long.h).toBe(620);
    expect(openSize(note("x".repeat(2000)), { w: 1400, h: 500 }).h).toBe(
      Math.round(370 / stageZoom({ w: 1400, h: 500 })),
    );
  });
});

describe("the size of a page that opens", () => {
  it("is less tall for one that has little to read", () => {
    const page = { type: "page", ref: "r" } as never;
    const screen = { w: 1400, h: 900 };
    expect(openSize(page, screen).h).toBe(620);
    expect(openSize(page, screen, true).h).toBe(340);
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
