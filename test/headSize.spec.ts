import { expect, it } from "vitest";
import { headSize } from "../page/src/headSize";

it("a short name is large", () => {
  for (const name of [
    "Now",
    "2 · Un contexte partagé",
    "5 · Sécurité et confiance",
  ])
    expect(headSize(name, 262, 106)).toEqual({ size: 36, lines: 2 });
});
it("one size less keeps a name on one line, when asked", () => {
  expect(headSize("4 · Souveraineté", 262, 106, true).size).toBe(30);
  expect(headSize("4 · Souveraineté", 262, 106).size).toBe(36);
});
it("a longer one, one long word, or a lower box makes it smaller", () => {
  expect(headSize("What we decided about the new offer", 262, 106).size).toBe(
    30,
  );
  expect(headSize("Internationalisation", 200, 106).size).toBe(20);
  expect(headSize("Now", 262, 30)).toEqual({ size: 24, lines: 1 });
});
it("what has no room at any size has the smallest, and all its lines", () => {
  expect(headSize("word ".repeat(60), 200, 74)).toEqual({ size: 16, lines: 4 });
  expect(headSize("Now", 10, 10)).toEqual({ size: 16, lines: 1 });
});
