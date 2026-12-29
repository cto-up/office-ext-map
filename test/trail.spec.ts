import { expect, it } from "vitest";
import { goInto, type Step } from "../page/src/trail";

const step = (map: string): Step => ({ map, at: "x", spot: null });
const names = (t: Step[]) => t.map((s) => s.map);

it("grows with each map, and is cut at one that is already in it", () => {
  const two = goInto([step("a")], step("b"), "c");
  expect(names(two)).toEqual(["a", "b"]);
  expect(names(goInto(two, step("c"), "b"))).toEqual(["a"]);
  expect(goInto(two, step("c"), "a")).toEqual([]);
});
