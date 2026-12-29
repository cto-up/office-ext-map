import { expect, it } from "vitest";
import { fitSize, MIN_WORDS } from "../page/src/fit";
import { SIZES } from "../page/src/layouts";

const MAX_WORDS = SIZES.normal[""].words;

const sized = (limit: number) => {
  const asked: number[] = [];
  const px = fitSize(
    (px) => (asked.push(px), px <= limit),
    MIN_WORDS,
    MAX_WORDS,
  );
  return { px, asked };
};

it("takes the largest size at once when it fits", () => {
  expect(sized(MAX_WORDS)).toEqual({ px: MAX_WORDS, asked: [MAX_WORDS] });
});

it("comes within a pixel of the largest that fits, in 8 measures at most", () => {
  for (const limit of [24, 25, 40, 61.5, 95]) {
    const { px, asked } = sized(limit);
    expect(px).toBeLessThanOrEqual(limit);
    expect(px).toBeGreaterThan(limit - 1);
    expect(asked.length).toBeLessThanOrEqual(8);
  }
});

it("goes no smaller than the smallest, when nothing fits", () => {
  expect(sized(0).px).toBe(MIN_WORDS);
});
