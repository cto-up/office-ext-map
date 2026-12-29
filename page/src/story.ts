/** The way of a story: where it goes from one thing to the next. */
import { upFrom } from "./model";

/** What the page presents. */
export interface Show {
  /** The map it is on. */
  map: string;
  name: string;
  /** Of a kept story; none, to follow the arrows. */
  steps?: string[];
  /** Where to start along the arrows. */
  from?: string;
}

/** The next step that can be shown, or the one before; -1 when none is left. */
export function stepFrom(
  steps: string[],
  at: number,
  by: 1 | -1,
  can: (id: string) => boolean,
): number {
  let i = at + by;
  while (i >= 0 && i < steps.length && !can(steps[i]!)) i += by;
  return i < steps.length ? i : -1;
}

/** Where a story starts along the arrows: the first thing none comes to. */
export const startOf = (
  order: string[],
  arrows: { from: string; to: string }[],
): string | undefined => {
  const from = new Set(arrows.map((a) => a.from));
  const to = new Set(arrows.map((a) => a.to));
  return order.find((id) => from.has(id) && !to.has(id)) ?? order[0];
};

/** A group that was told is a chapter: what is in it comes before what is
 * after it. Else along the arrows, first where the story has not been. */
export function nextOf(
  at: string,
  s: {
    /** What may be told, as one reads the map. */
    order: string[];
    inside: ReadonlyMap<string, string>;
    arrows: { from: string; to: string }[];
    told: ReadonlySet<string>;
    /** The folded group a thing is in, or itself. */
    seenAs: (id: string) => string;
  },
): string | undefined {
  const place = new Map(s.order.map((id, i) => [id, i]));
  const first = (ids: string[]) =>
    ids
      .filter((id) => place.has(id))
      .sort((a, b) => place.get(a)! - place.get(b)!)[0];
  const fresh = (ids: string[]) => first(ids.filter((id) => !s.told.has(id)));
  const reached = (from: (id: string) => boolean) =>
    s.arrows.filter((a) => from(a.from)).map((a) => a.to);
  const own = reached((id) => id === at);

  const chapters = [at, ...upFrom(s.inside, at)].filter((id) => s.told.has(id));
  for (const g of chapters) {
    const isIn = (id: string) => s.inside.get(id) === g;
    const next =
      fresh(own.filter(isIn)) ??
      fresh(reached((id) => s.told.has(id)).filter(isIn)) ??
      fresh(s.order.filter(isIn));
    if (next) return s.seenAs(next);
  }
  const book = chapters.at(-1) ?? at;
  const within = (id: string) =>
    id === book || upFrom(s.inside, id).includes(book);
  const next =
    fresh(own) ??
    fresh(reached(within).filter((id) => !within(id))) ??
    first(own);
  return next && s.seenAs(next);
}
