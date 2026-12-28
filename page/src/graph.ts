/** Where the pages of a team go when they are drawn by their links. The same
 * pages always give the same picture. */
import {
  forceCollide,
  forceLink,
  forceManyBody,
  forceSimulation,
  forceX,
  forceY,
  type SimulationNodeDatum,
} from "d3-force";
import type { AppPageGraph } from "office-ext-sdk";

export interface Dot {
  id: string;
  title: string;
  notebook: string;
  links: number;
  r: number;
  x: number;
  y: number;
}
export interface Net {
  dots: Dot[];
  /** Two places in dots. */
  links: [number, number][];
  near: Set<number>[];
}

/** A number from 0 to 1 drawn from a text. */
export function drawn(text: string): number {
  let h = 2166136261;
  for (let i = 0; i < text.length; i++)
    h = Math.imul(h ^ text.charCodeAt(i), 16777619);
  h = Math.imul(h ^ (h >>> 15), 2246822507);
  return ((h ^ (h >>> 13)) >>> 0) / 4294967296;
}

export function netOf(graph: AppPageGraph): Net {
  const order = graph.pages
    .map((p, i) => ({ p, i }))
    .sort((a, b) => (a.p.id < b.p.id ? -1 : 1));
  const at = new Map(order.map(({ i }, k) => [i, k]));
  const near = order.map(() => new Set<number>());
  const pairs = new Set<string>();
  const links: [number, number][] = [];
  for (const [from, to] of graph.links) {
    const [a, b] = [at.get(from), at.get(to)];
    if (a === undefined || b === undefined || a === b) continue;
    const pair: [number, number] = a < b ? [a, b] : [b, a];
    if (pairs.has(pair.join())) continue;
    pairs.add(pair.join());
    links.push(pair);
    near[a]!.add(b);
    near[b]!.add(a);
  }
  links.sort((p, q) => p[0] - q[0] || p[1] - q[1]);
  const spread = 30 * Math.sqrt(order.length + 1);
  return {
    links,
    near,
    dots: order.map(({ p }, k) => {
      const angle = drawn(p.id) * 2 * Math.PI;
      const far = spread * Math.sqrt(drawn(`${p.id}#`));
      const n = near[k]!.size;
      return {
        id: p.id,
        title: p.title,
        notebook: p.notebook,
        links: n,
        r: 5 + Math.min(9, 2 * Math.sqrt(n)),
        x: Math.cos(angle) * far,
        y: Math.sin(angle) * far,
      };
    }),
  };
}

const STEPS = 90;
/** Work this long, then let the page answer. */
const SLICE_MS = 12;

/** Places the dots, a slice at a time. Answers false when stopped. */
export async function lay(
  net: Net,
  {
    stopped = (): boolean => false,
    now = () => performance.now(),
    rest = pause,
  } = {},
): Promise<boolean> {
  type Node = SimulationNodeDatum & { r: number };
  const nodes: Node[] = net.dots.map(({ x, y, r }) => ({ x, y, r }));
  const sim = forceSimulation(nodes)
    .alphaDecay(1 - 0.001 ** (1 / STEPS))
    .force("charge", forceManyBody().strength(-90).theta(1.1).distanceMax(600))
    .force(
      "links",
      forceLink(
        net.links.map(([source, target]) => ({ source, target })),
      ).distance(70),
    )
    .force("x", forceX().strength(0.05))
    .force("y", forceY().strength(0.07))
    .force(
      "apart",
      forceCollide<Node>((n) => n.r + 5),
    )
    .stop();
  let since = now();
  for (let i = 0; i < STEPS; i++) {
    sim.tick();
    if (now() - since < SLICE_MS) continue;
    await rest();
    if (stopped()) return false;
    since = now();
  }
  net.dots.forEach((d, i) => {
    d.x = Math.round(nodes[i]!.x! * 10) / 10;
    d.y = Math.round(nodes[i]!.y! * 10) / 10;
  });
  return true;
}
const pause = () => new Promise<void>((go) => setTimeout(go));

/** The dot a press takes: the nearest within reach of it, on the screen. */
export function dotAt(
  dots: Dot[],
  x: number,
  y: number,
  zoom: number,
  reach = 22,
): Dot | null {
  let best: Dot | null = null;
  let far = reach / zoom;
  for (const d of dots) {
    const away = Math.max(0, Math.hypot(d.x - x, d.y - y) - d.r);
    if (away < far) [best, far] = [d, away];
  }
  return best;
}

/** The titles that have room, those with most links first. */
export function titled(
  dots: Dot[],
  zoom: number,
  first: Set<string>,
  widthOf: (text: string) => number,
): Set<string> {
  const said = new Set<string>();
  const boxes: { x: number; y: number; w: number }[] = [];
  const order = [...dots].sort(
    (a, b) =>
      Number(first.has(b.id)) - Number(first.has(a.id)) ||
      b.links - a.links ||
      (a.id < b.id ? -1 : 1),
  );
  for (const d of order) {
    const w = widthOf(d.title) + 8;
    const box = { x: d.x * zoom - w / 2, y: (d.y + d.r) * zoom, w };
    const room = boxes.every(
      (b) =>
        box.x + box.w < b.x || b.x + b.w < box.x || Math.abs(b.y - box.y) > 20,
    );
    if (!room) continue;
    said.add(d.id);
    boxes.push(box);
  }
  return said;
}
