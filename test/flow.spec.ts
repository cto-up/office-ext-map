import { describe, expect, it } from "vitest";
import type { Flow } from "../page/src/figures";
import { drawn, type Drawing, type Size } from "../page/src/flow";

const flow = (n: number, ...arrows: [number, number, string?][]): Flow => ({
  boxes: Array.from({ length: n }, (_, i) => `box ${i}`),
  arrows: arrows.map(([from, to, label = ""]) => ({ from, to, label })),
});
const draw = (f: Flow, sizes?: Size[]) =>
  drawn(
    f,
    sizes ?? f.boxes.map(() => ({ long: 5, wide: 2 })),
    f.arrows.map((a) => (a.label ? { long: 3, wide: 1.2 } : null)),
  );
/** Points on the way of an arrow: each piece is an S between its two ends. */
const way = (line: [number, number][]) =>
  line.slice(1).flatMap(([bx, by], i) => {
    const [ax, ay] = line[i]!;
    return Array.from({ length: 21 }, (_, j): [number, number] => {
      const t = j / 20;
      const s = t * t * (3 - 2 * t);
      // Its two handles are half-way along.
      const x = 1.5 * t * (1 - t) + t ** 3;
      return [ax + (bx - ax) * x, ay + (by - ay) * s];
    });
  });
function faults(f: Flow, d: Drawing) {
  const out: string[] = [];
  const spots = [
    ...d.boxes.map((s, i) => ({ ...s, name: `box ${i}` })),
    ...d.labels.flatMap((s, i) => (s ? [{ ...s, name: `label ${i}` }] : [])),
  ];
  spots.forEach((a, i) => {
    if (
      a.x - a.long / 2 < -1e-6 ||
      a.y - a.wide / 2 < -1e-6 ||
      a.x + a.long / 2 > d.width + 1e-6 ||
      a.y + a.wide / 2 > d.height + 1e-6
    )
      out.push(`${a.name} is outside`);
    for (const b of spots.slice(i + 1))
      if (
        Math.abs(a.x - b.x) < (a.long + b.long) / 2 - 1e-6 &&
        Math.abs(a.y - b.y) < (a.wide + b.wide) / 2 - 1e-6
      )
        out.push(`${a.name} is on ${b.name}`);
  });
  d.lines.forEach((line, i) => {
    for (const s of spots)
      if (
        s.name !== `label ${i}` &&
        way(line).some(
          ([x, y]) =>
            Math.abs(x - s.x) < s.long / 2 - 1e-6 &&
            Math.abs(y - s.y) < s.wide / 2 - 1e-6,
        )
      )
        out.push(`arrow ${i} goes through ${s.name}`);
    const { from, to } = f.arrows[i]!;
    const [start, end] = [line[0]!, line.at(-1)!];
    for (const [p, b] of [
      [start, d.boxes[from]!],
      [end, d.boxes[to]!],
    ] as const)
      if (
        Math.abs(Math.abs(p[0] - b.x) - b.long / 2) > 1e-6 ||
        Math.abs(p[1] - b.y) > b.wide / 2
      )
        out.push(`arrow ${i} does not touch its box`);
  });
  return out;
}

describe("a diagram", () => {
  it("goes one way, and comes back beside", () => {
    const f = flow(3, [0, 1], [1, 2], [1, 0, "to correct"]);
    const d = draw(f);
    expect(d.boxes[0]!.x).toBeLessThan(d.boxes[1]!.x);
    expect(d.boxes[1]!.x).toBeLessThan(d.boxes[2]!.x);
    const [there, back] = [d.lines[0]!, d.lines[2]!];
    expect(back[0]![0]).toBeGreaterThan(back.at(-1)![0]);
    expect(there[0]![1]).not.toBeCloseTo(back.at(-1)![1], 1);
    expect(faults(f, d)).toEqual([]);
  });
  it("is in a row when it is a row", () => {
    const d = draw(flow(4, [0, 1], [1, 2], [2, 3]));
    expect(new Set(d.boxes.map((b) => b.y.toFixed(6))).size).toBe(1);
  });
  it("draws a loop, and two parts that do not touch", () => {
    const f = flow(5, [0, 1], [1, 2], [2, 0], [3, 4]);
    expect(faults(f, draw(f))).toEqual([]);
  });
  it("has nothing on a box, for 200 of any kind", () => {
    let seed = 7;
    const any = (n: number) => (seed = (seed * 48271) % 2147483647) % n;
    const bad: unknown[] = [];
    for (let i = 0; i < 200; i++) {
      const n = 2 + any(13);
      const arrows = Array.from(
        { length: 1 + any(20) },
        (): [number, number, string?] => {
          const from = any(n);
          return [from, (from + 1 + any(n - 1)) % n, any(3) ? "" : "x"];
        },
      );
      const f = flow(n, ...arrows);
      const sizes = f.boxes.map(() => ({
        long: 2 + any(80) / 10,
        wide: 1.5 + any(40) / 10,
      }));
      const found = faults(f, draw(f, sizes));
      if (found.length) bad.push({ i, found });
    }
    expect(bad).toEqual([]);
  }, 30_000);
});
