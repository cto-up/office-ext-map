/** The maps one went through to be on this one. */

import type { Show } from "./story";

/** Where a story is, on a map one goes out of while presenting. */
export interface Telling {
  step: number;
  path: string[];
  told: ReadonlySet<string>;
  /** The person's own folds, for when it ends. */
  folds: ReadonlySet<string>;
}
/** Where the view was: its middle on the map, and what was folded. */
export interface Spot {
  x: number;
  y: number;
  zoom: number;
  folds: ReadonlySet<string>;
}
/** A map one went out of, by one of its things; without a spot, not from the
 * map as it is drawn. */
export interface Step {
  map: string;
  at: string;
  spot: Spot | null;
  /** The story that waits there. */
  show?: { of: Show; at: Telling; goOn?: boolean };
}

/** Going to a map that is already in it cuts it there: it never loops. */
export function goInto(trail: Step[], from: Step, to: string): Step[] {
  const all = [...trail, from];
  const at = all.findIndex((s) => s.map === to);
  return at < 0 ? all : all.slice(0, at);
}
