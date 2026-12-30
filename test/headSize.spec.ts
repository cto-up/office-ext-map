import { expect, it } from "vitest";
import { headSize } from "../page/src/headSize";

it("a short name is large", () => {
  for (const name of [
    "Now",
    "2 · Un contexte partagé",
    "5 · Sécurité et confiance",
  ])
    expect(headSize(name, 200, 74)).toEqual({ size: 24, lines: 2 });
});
it("a longer one, or one long word, is smaller", () => {
  expect(headSize("What we decided about the new offer", 200, 74).size).toBe(
    20,
  );
  expect(headSize("Internationalisation", 200, 74).size).toBe(16);
});
it("what has no room at any size has the smallest, and all its lines", () => {
  expect(headSize("word ".repeat(60), 200, 74)).toEqual({ size: 16, lines: 4 });
  expect(headSize("Now", 10, 10)).toEqual({ size: 16, lines: 1 });
});
