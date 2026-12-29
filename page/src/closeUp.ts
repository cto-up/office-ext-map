/** Folded groups leave empty space. It closes up in what a person sees; where
 * things are saved does not change. */
import {
  boxOf,
  foldedBox,
  groupsOf,
  hiddenIn,
  middle,
  type Box,
  type Thing,
} from "./model";

type Point = { x: number; y: number };
type Span = [number, number];
/** What stays between two things: room for an arrow and its words. */
const KEEP = { x: 160, y: 96 };

/** Empty over the whole map, and shorter than it was. */
interface Gap {
  from: number;
  to: number;
  now: number;
  /** The part of it that was in the place of no group. */
  free: Span;
}

const merged = (spans: Span[]) => {
  const out: Span[] = [];
  for (const [a, b] of [...spans].sort((s, t) => s[0] - t[0])) {
    const last = out.at(-1);
    if (last && a <= last[1]) last[1] = Math.max(last[1], b);
    else out.push([a, b]);
  }
  return out;
};

function gapsOf(taken: Span[], places: Span[], keep: number): Gap[] {
  const filled = merged(taken);
  const left = merged(places);
  return filled.slice(1).flatMap(([to], i) => {
    const from = filled[i]![1];
    const free: Span[] = [];
    let at = from;
    for (const [a, b] of [...left, [to, to] as Span]) {
      const end = Math.min(a, to);
      if (end > at) free.push([at, end]);
      at = Math.max(at, b);
    }
    const all = free.reduce((sum, [a, b]) => sum + b - a, 0);
    const now = Math.max(Math.min(to - from, keep), all);
    if (now >= to - from) return [];
    const widest = free.sort((s, t) => t[1] - t[0] - (s[1] - s[0]))[0];
    return [{ from, to, now, free: widest ?? [from, to] }];
  });
}

/** Where a saved place is seen. */
function seen(gaps: Gap[], v: number): number {
  let less = 0;
  for (const { from, to, now, free } of gaps) {
    if (v <= from) break;
    if (v < to) {
      const part = (v - free[0]) / (free[1] - free[0]);
      return from - less + now * Math.min(1, Math.max(0, part));
    }
    less += to - from - now;
  }
  return v - less;
}
/** Where what is put at this place on the screen is saved. */
function saved(gaps: Gap[], v: number): number {
  let less = 0;
  for (const { from, to, now, free } of gaps) {
    const start = from - less;
    if (v <= start) break;
    if (v < start + now)
      return free[0] + ((v - start) / now) * (free[1] - free[0]);
    less += to - from - now;
  }
  return v + less;
}

/** `things` are those in sight; `folded`, which of them are folded. */
export function closeUp(things: Thing[], folded: ReadonlySet<string>) {
  const small = things.filter((t) => folded.has(t.id));
  const taken = small.length
    ? things.map((t) => (folded.has(t.id) ? foldedBox(boxOf(t)) : boxOf(t)))
    : [];
  const across = (b: Box): Span => [b.x, b.x + b.w];
  const down = (b: Box): Span => [b.y, b.y + b.h];
  const places = small.map(boxOf);
  const x = gapsOf(taken.map(across), places.map(across), KEEP.x);
  const y = gapsOf(taken.map(down), places.map(down), KEEP.y);
  return {
    to: (p: Point): Point => ({ x: seen(x, p.x), y: seen(y, p.y) }),
    from: (p: Point): Point => ({ x: saved(x, p.x), y: saved(y, p.y) }),
  };
}

/** What is seen of a map when it is opened, and where. */
export function asOpened(things: Thing[]): { t: Thing; box: Box }[] {
  const folded = new Set(
    things.filter((t) => t.type === "group" && t.folded).map((t) => t.id),
  );
  const gone = hiddenIn(groupsOf(things), folded);
  const seen = things.filter((t) => !gone.has(t.id));
  const { to } = closeUp(seen, folded);
  return seen.map((t) => {
    const b = folded.has(t.id) ? foldedBox(boxOf(t)) : boxOf(t);
    const m = middle(b);
    const at = to(m);
    return { t, box: { ...b, x: b.x + at.x - m.x, y: b.y + at.y - m.y } };
  });
}
