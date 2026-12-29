import type { AppOp } from "office-ext-sdk";
import {
  middle,
  boxOf,
  newId,
  SUBMAP_W,
  withInside,
  type GroupEl,
  type Held,
  type MapEl,
  type SubmapEl,
} from "./model";
import { put } from "./useMaps";

/** What is in a group goes to a map of its own, whose card takes the place of
 * the group. All that moves keeps its id. */
export function ownMap(
  group: GroupEl,
  { things, arrows, stories }: Held,
  fresh: MapEl,
): { card: SubmapEl; ops: AppOp[] } {
  const card: SubmapEl = {
    id: newId("submap"),
    type: "submap",
    map: group.map,
    ref: fresh.id,
    x: 0,
    y: 0,
    w: SUBMAP_W,
  };
  const at = middle(boxOf(group));
  const m = middle(boxOf(card));
  card.x = Math.round(at.x - m.x);
  card.y = Math.round(at.y - m.y);

  const all = withInside([group.id], things);
  const moved = new Set([...all].filter((id) => id !== group.id));
  const seenAs = (id: string) => (all.has(id) ? card.id : id);
  const move = (id: string): AppOp => ({
    op: "patch",
    id,
    fields: { map: fresh.id },
  });
  const drawn = new Set<string>();
  const links = arrows.flatMap(({ id, from, to }): AppOp[] => {
    if (moved.has(from) && moved.has(to)) return [move(id)];
    if (!all.has(from) && !all.has(to)) return [];
    const now = { from: seenAs(from), to: seenAs(to) };
    const key = `${now.from}>${now.to}`;
    if (now.from === now.to || drawn.has(key)) return [{ op: "del", id }];
    drawn.add(key);
    return [{ op: "patch", id, fields: now }];
  });
  const told = stories.flatMap(({ id, steps }): AppOp[] =>
    steps.some((s) => all.has(s))
      ? [
          {
            op: "patch",
            id,
            fields: {
              steps: steps
                .map(seenAs)
                .filter((s, i, now) => s !== card.id || now[i - 1] !== s),
            },
          },
        ]
      : [],
  );
  return {
    card,
    ops: [
      put(fresh),
      put(card),
      ...[...moved].map(move),
      ...links,
      ...told,
      { op: "del", id: group.id },
    ],
  };
}
