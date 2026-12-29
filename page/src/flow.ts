/** Where the boxes and the arrows of a diagram go: in ranks, so that an arrow
 * only bends between two of them, and never crosses a box. */
import type { Flow } from "./figures";

/** Along the arrows, and across them. */
export interface Size {
  long: number;
  wide: number;
}
/** By its middle. */
export interface Spot extends Size {
  x: number;
  y: number;
}
type Xy = [number, number];
export interface Drawing {
  width: number;
  height: number;
  boxes: Spot[];
  /** One an arrow, as they were given: straight lines and curves, by turns,
   * from its start to its end. */
  lines: Xy[][];
  labels: (Spot | null)[];
}
interface Knot extends Size {
  rank: number;
  /** Its middle, across. */
  at: number;
  box?: number;
  label?: number;
}

/** Between two boxes of a rank, and between two ranks, in letters. */
const APART = 1.1;
const GAP = 2;
const SWEEPS = 12;

/** The arrows that go back are turned round, so that the others go one way. */
function turned({ boxes, arrows }: Flow): boolean[] {
  const state = boxes.map(() => 0);
  const back = arrows.map(() => false);
  const visit = (b: number) => {
    state[b] = 1;
    arrows.forEach((a, i) => {
      if (a.from !== b) return;
      if (state[a.to] === 1) back[i] = true;
      else if (!state[a.to]) visit(a.to);
    });
    state[b] = 2;
  };
  const goes = new Set(arrows.map((a) => a.to));
  boxes.forEach((_, b) => !goes.has(b) && visit(b));
  boxes.forEach((_, b) => !state[b] && visit(b));
  return back;
}

/** The closest places to those wanted, in this order and apart. */
function settled(wanted: number[], apart: number[]): number[] {
  const groups: { sum: number; n: number }[] = [];
  let shift = 0;
  const shifts = wanted.map((w, i) => {
    shift += i ? apart[i - 1]! : 0;
    let last = { sum: w - shift, n: 1 };
    while (groups.length) {
      const g = groups.at(-1)!;
      if (g.sum / g.n <= last.sum / last.n) break;
      last = { sum: g.sum + last.sum, n: g.n + last.n };
      groups.pop();
    }
    groups.push(last);
    return shift;
  });
  return groups
    .flatMap((g) => Array<number>(g.n).fill(g.sum / g.n))
    .map((v, i) => v + shifts[i]!);
}
const mean = (all: number[]) => all.reduce((a, b) => a + b, 0) / all.length;

/** `sizes` and `labels` are in letters, as is what is given back. */
export function drawn(
  flow: Flow,
  sizes: Size[],
  labels: (Size | null)[],
): Drawing {
  const back = turned(flow);
  const ends = flow.arrows.map(
    (a, i): Xy => (back[i] ? [a.to, a.from] : [a.from, a.to]),
  );
  // A label has a rank of its own, between two of boxes.
  const step = labels.some(Boolean) ? 2 : 1;
  const rank = flow.boxes.map(() => 0);
  for (let i = 0; i < flow.boxes.length; i++)
    for (const [a, b] of ends) rank[b] = Math.max(rank[b]!, rank[a]! + step);

  const knots: Knot[] = sizes.map((s, box) => ({
    ...{ ...s, box, at: 0, rank: rank[box]! },
  }));
  /** The knots that each arrow goes through. */
  const chains = ends.map(([a, b], i) => {
    const chain = [a];
    for (let r = rank[a]! + 1; r < rank[b]!; r++) {
      const label = r === rank[a]! + 1 ? labels[i] : null;
      knots.push({
        ...(label ?? { long: 0, wide: 0.4 }),
        ...{ rank: r, at: 0 },
        ...(label && { label: i }),
      });
      chain.push(knots.length - 1);
    }
    return [...chain, b];
  });
  const links = chains.flatMap((c) =>
    c.slice(1).map((to, i): Xy => [c[i]!, to]),
  );
  const next = knots.map(() => [[], []] as [number[], number[]]);
  for (const [a, b] of links) {
    next[a]![1].push(b);
    next[b]![0].push(a);
  }

  // Their order in each rank: near what they are joined to, with the fewest
  // crossings that were seen.
  const ranks: number[][] = [];
  knots.forEach((k, i) => (ranks[k.rank] ??= []).push(i));
  let order = ranks.map((r) => [...r]);
  let best = order;
  let fewest = Infinity;
  for (let sweep = 0; sweep < SWEEPS && fewest; sweep++) {
    const place = new Map(order.flatMap((r) => r.map((k, i) => [k, i])));
    const crossings = links.reduce(
      (n, [a, b], i) =>
        n +
        links
          .slice(i + 1)
          .filter(
            ([c, d]) =>
              knots[a]!.rank === knots[c]!.rank &&
              (place.get(a)! - place.get(c)!) *
                (place.get(b)! - place.get(d)!) <
                0,
          ).length,
      0,
    );
    if (crossings < fewest) [fewest, best] = [crossings, order];
    const side = sweep % 2 ? 1 : 0;
    const now = order.map((r) => [...r]);
    for (const r of side ? [...now].reverse() : now) {
      const at = new Map(
        r.map((k, i) => {
          const near = next[k]![side].map((n) => place.get(n)!);
          return [k, near.length ? mean(near) : i] as const;
        }),
      );
      r.sort((a, b) => at.get(a)! - at.get(b)!);
      r.forEach((k, i) => place.set(k, i));
    }
    order = now;
  }

  const apart = best.map((r) =>
    r.slice(1).map((k, i) => (knots[k]!.wide + knots[r[i]!]!.wide) / 2 + APART),
  );
  for (let sweep = 0; sweep <= SWEEPS; sweep++) {
    const side = sweep % 2;
    const all = best.map((r, i) => ({ r, i }));
    for (const { r, i } of side ? all.reverse() : all) {
      const wanted = r.map((k) => {
        const near = next[k]![side ? 1 : 0].map((n) => knots[n]!.at);
        return near.length ? mean(near) : knots[k]!.at;
      });
      settled(wanted, apart[i]!).forEach((v, j) => (knots[r[j]!]!.at = v));
    }
  }
  const low = Math.min(...knots.map((k) => k.at - k.wide / 2));
  for (const k of knots) k.at -= low;

  // Along the arrows. An empty rank, for a label that is not there, takes none.
  const starts: Xy[] = [];
  let x = 0;
  best.forEach((r, i) => {
    const long = Math.max(...r.map((k) => knots[k]!.long));
    const beforeIt = i ? starts[i - 1]! : [0, 0];
    const empty = !long || beforeIt[0] === beforeIt[1];
    if (i) x += step === 1 ? GAP : empty ? GAP / 2 : GAP * 0.7;
    starts.push([x, x + long]);
    x += long;
  });
  const middle = (k: Knot) => mean(starts[k.rank]!);

  /** Where an arrow leaves a knot, or comes to it, among the others. */
  const port = (k: number, side: 0 | 1, arrow: number, other: number) => {
    const all = chains
      .flatMap((c, i) => c.slice(1).map((to, j) => ({ i, a: c[j]!, b: to })))
      .filter((l) => (side ? l.a : l.b) === k)
      .map((l) => ({ i: l.i, to: side ? l.b : l.a }))
      .sort((a, b) => knots[a.to]!.at - knots[b.to]!.at || a.i - b.i);
    const at = all.findIndex((l) => l.i === arrow && l.to === other);
    const { at: mid, wide } = knots[k]!;
    const between = Math.min(1, (wide * 0.8) / all.length);
    return mid + (at - (all.length - 1) / 2) * between;
  };
  const lines = chains.map((chain, i) => {
    const points: Xy[] = [];
    chain.slice(1).forEach((b, j) => {
      const a = chain[j]!;
      const [ka, kb] = [knots[a]!, knots[b]!];
      const from = port(a, 1, i, b);
      const to = port(b, 0, i, a);
      points.push(
        ...([
          [middle(ka) + ka.long / 2, from],
          [starts[ka.rank]![1], from],
          [starts[kb.rank]![0], to],
          [middle(kb) - kb.long / 2, to],
        ] as Xy[]),
      );
    });
    return back[i] ? points.reverse() : points;
  });
  const spot = (k: Knot): Spot => ({
    ...{ x: middle(k), y: k.at, long: k.long, wide: k.wide },
  });
  const said: (Spot | null)[] = labels.map(() => null);
  for (const k of knots) if (k.label !== undefined) said[k.label] = spot(k);
  return {
    width: x,
    height: Math.max(...knots.map((k) => k.at + k.wide / 2)),
    boxes: knots.filter((k) => k.box !== undefined).map(spot),
    lines,
    labels: said,
  };
}
