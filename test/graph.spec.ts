import type { AppPageGraph } from "office-ext-sdk";
import { describe, expect, it } from "vitest";
import { dotAt, drawn, lay, netOf, titled } from "../page/src/graph";

const graph = (n: number, links: number): AppPageGraph => ({
  pages: Array.from({ length: n }, (_, i) => ({
    id: `page-${i}`,
    title: `Page ${i}`,
    notebook: "N",
    own: true,
  })),
  links: Array.from({ length: links }, (_, i) => [
    Math.floor(drawn(`a${i}`) * n),
    Math.floor(drawn(`b${i}`) * n),
  ]),
  truncated: false,
});

describe("the pages as dots", () => {
  it("counts a link once, whichever way, and none of a page to itself", () => {
    const net = netOf({
      ...graph(3, 0),
      links: [
        [0, 1],
        [1, 0],
        [0, 1],
        [2, 2],
        [0, 9],
      ],
    });
    expect(net.links).toHaveLength(1);
    expect(net.dots.map((d) => d.links)).toEqual([1, 1, 0]);
    expect(net.dots[0]!.r).toBeGreaterThan(net.dots[2]!.r);
  });

  it("gives the same places twice, whatever the order Office answers in", async () => {
    const one = graph(60, 120);
    const n = one.pages.length;
    const other: AppPageGraph = {
      ...one,
      pages: [...one.pages].reverse(),
      links: one.links
        .map(([a, b]) => [n - 1 - a, n - 1 - b] as [number, number])
        .reverse(),
    };
    const [a, b] = [netOf(one), netOf(other)];
    expect(await lay(a)).toBe(true);
    await lay(b);
    expect(b.dots).toEqual(a.dots);
    expect(new Set(a.dots.map((d) => `${d.x},${d.y}`)).size).toBe(60);
  });

  it("rests while it works, and stops when asked", async () => {
    let clock = 0;
    let rests = 0;
    const slow = { now: () => (clock += 20), rest: async () => void rests++ };
    expect(await lay(netOf(graph(20, 20)), slow)).toBe(true);
    expect(rests).toBeGreaterThan(20);
    expect(
      await lay(netOf(graph(20, 20)), { ...slow, stopped: () => true }),
    ).toBe(false);
  });

  it("takes the nearest dot within reach, on the screen", () => {
    const { dots } = netOf(graph(2, 0));
    Object.assign(dots[0]!, { x: 0, y: 0, r: 5 });
    Object.assign(dots[1]!, { x: 40, y: 0, r: 5 });
    expect(dotAt(dots, 15, 0, 1)?.id).toBe("page-0");
    expect(dotAt(dots, 25, 0, 1)?.id).toBe("page-1");
    expect(dotAt(dots, 0, 28, 1)).toBeNull();
    expect(dotAt(dots, 0, 28, 0.5)?.id).toBe("page-0");
  });

  it("gives more titles when nearer, and always that of the chosen dot", () => {
    const net = netOf(graph(200, 300));
    const wide = (t: string) => t.length * 7;
    const far = titled(net.dots, 0.5, new Set(["page-7"]), wide);
    const near = titled(net.dots, 2, new Set(), wide);
    expect(far.has("page-7")).toBe(true);
    expect(near.size).toBeGreaterThan(far.size);
  });
});
