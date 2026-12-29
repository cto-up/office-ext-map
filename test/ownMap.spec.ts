import type { AppOp } from "office-ext-sdk";
import { expect, it } from "vitest";
import type {
  ArrowEl,
  GroupEl,
  Held,
  MapEl,
  StoryEl,
  Thing,
} from "../page/src/model";
import { ownMap } from "../page/src/ownMap";

const el = (id: string, type: string, x: number, w = 100, h = 100) =>
  ({ id, type, map: "m", x, y: 50, w, h }) as Thing;
const arrow = (id: string, from: string, to: string): ArrowEl => ({
  ...{ id, type: "arrow", map: "m", from, to },
  label: "",
});
const story = (id: string, steps: string[]): StoryEl => ({
  ...{ id, type: "story", map: "m", name: id, steps },
});
const group = {
  ...el("g", "group", 0, 600, 400),
  title: "Security",
} as GroupEl;
const things = [
  group,
  el("sub", "group", 20, 300, 200),
  el("a", "note", 40),
  el("b", "note", 400),
  el("out", "note", 900),
  el("far", "note", 1200),
];
const fresh: MapEl = { id: "new", type: "map", name: "Security", order: 2 };
const run = (arrows: ArrowEl[], stories: StoryEl[] = []) => {
  const held: Held = { things, arrows, stories };
  const { card, ops } = ownMap(group, held, fresh);
  const by = new Map<string, AppOp>(ops.map((op) => [op.id, op]));
  expect(by.size).toBe(ops.length);
  return { card, ops, by };
};
const moved = { op: "patch", fields: { map: "new" } };

it("moves all that is in the group, groups too, and leaves the card in its middle", () => {
  const { card, by } = run([]);
  for (const id of ["sub", "a", "b"]) expect(by.get(id)).toMatchObject(moved);
  expect(by.get("g")).toEqual({ op: "del", id: "g" });
  expect(by.has("out")).toBe(false);
  expect(by.get("new")).toMatchObject({ op: "put" });
  expect(card).toMatchObject({ type: "submap", map: "m", ref: "new", x: 150 });
});

it("keeps the arrows inside, and leads the others to the card, once each", () => {
  const { card, by } = run([
    arrow("in", "a", "b"),
    arrow("one", "out", "a"),
    arrow("two", "out", "b"),
    arrow("back", "b", "out"),
    arrow("whole", "far", "g"),
    arrow("own", "g", "a"),
    arrow("else", "out", "far"),
  ]);
  expect(by.get("in")).toMatchObject(moved);
  const to = { op: "patch", fields: { from: "out", to: card.id } };
  expect(by.get("one")).toMatchObject(to);
  expect(by.get("two")).toEqual({ op: "del", id: "two" });
  expect(by.get("back")).toMatchObject({
    fields: { from: card.id, to: "out" },
  });
  expect(by.get("whole")).toMatchObject({
    fields: { from: "far", to: card.id },
  });
  expect(by.get("own")).toEqual({ op: "del", id: "own" });
  expect(by.has("else")).toBe(false);
});

it("is one step of a story, in the place of those that moved", () => {
  const { card, by } = run(
    [],
    [story("s", ["out", "g", "a", "b", "far", "a"]), story("t", ["out"])],
  );
  expect(by.get("s")).toMatchObject({
    fields: { steps: ["out", card.id, "far", card.id] },
  });
  expect(by.has("t")).toBe(false);
});
