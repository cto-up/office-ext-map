import { expect, test } from "@playwright/test";
import { openOffice } from "./office";
import { cards, docs, elements } from "./sample";
import { still } from "./still";

for (const [width, height] of [
  [390, 780],
  [1000, 700],
] as const)
  test(`a note larger than a screen of ${width} is presented whole`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height });
    const { ana: f } = await openOffice(page, [{ id: "ana", path: "m1" }], {
      docs: docs(),
      cards: cards(),
      elements: {
        ...elements(),
        big: {
          type: "note",
          map: "m1",
          x: 0,
          y: 900,
          w: 1200,
          h: 1200,
          color: "orange",
          text: "# Everything\n\nis read, from its first letter",
        },
        told: { type: "story", map: "m1", name: "Large", steps: ["big"] },
      },
    });
    await f!.getByRole("button", { name: "Present", exact: true }).click();
    await f!.getByRole("menuitem", { name: "Large" }).first().click();
    await still(f!);
    const b = (await f!.locator(".slide").last().boundingBox())!;
    expect(b.x).toBeGreaterThanOrEqual(0);
    expect(b.x + b.width).toBeLessThanOrEqual(width);
    expect(b.y).toBeGreaterThanOrEqual(0);
    expect(b.y + b.height).toBeLessThanOrEqual(height);
  });
