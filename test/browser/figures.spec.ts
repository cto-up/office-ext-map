import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { cut, slideOf } from "./cut";
import { PICTURED, picture, SAMPLES, type Sample } from "./figures.sample";
import { openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";
import { still } from "./still";

const PICTURE = picture(32, 20, [90, 160, 200], [240, 240, 235]);
const IDS = Array.from({ length: 12 }, (_, i) => uuid(70 + i));
const images = Object.fromEntries(
  [uuid(7), ...IDS].map((id) => [id, { type: "image/png", base64: PICTURE }]),
);
/** Those after the first of a note, for a layout that shows several. */
const others = (layout: string, n: number) => ({
  images: ["gallery", "logos"].includes(layout)
    ? IDS.slice(0, n - 1).map((image) => ({ image, alt: "" }))
    : [],
});
const all = (text: string, layout: string, theme = "paper") => {
  const els: any = elements();
  els.m1.theme = theme;
  els.n9 = {
    ...{ type: "note", map: "m1", x: 0, y: 700, w: 260, h: 200 },
    ...{ color: "blue", text, layout, image: uuid(7) },
  };
  els.s1 = { type: "story", map: "m1", name: "One", steps: ["n9"] };
  return { docs: docs(), cards: cards(), elements: els, images } as any;
};
const change = (page: Page, fields: object) =>
  page.evaluate(
    (fields) =>
      window.office.apply([{ op: "patch", id: "n9", fields } as any], "ben"),
    fields,
  );
const textOf = (page: Page) =>
  page.evaluate(() => (window.office.elements.n9 as any).text as string);
async function opened(page: Page, text: string, layout: string, more = {}) {
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1/n9" }], {
    ...all(text, layout),
    ...more,
  });
  await ana!.locator('[data-id="n9"]').dblclick();
  await still(ana!);
  return ana!;
}
const list = (
  n: number,
  entry = (i: number) => `Entry number ${i + 1}: what it is`,
) => Array.from({ length: n }, (_, i) => `- ${entry(i)}`).join("\n");
const table = (rows: number, series: number) =>
  [
    `| Month |${Array.from({ length: series }, (_, i) => ` Team ${i + 1} |`).join("")}`,
    `|---|${"---|".repeat(series)}`,
    ...Array.from(
      { length: rows },
      (_, i) =>
        `| Month ${i + 1} |${` ${(i * 37) % 90},400 € |`.repeat(series)}`,
    ),
  ].join("\n");
/** As much as each can hold. */
const FULL: Partial<Record<Sample, string>> = {
  stats: list(4, (i) => `${i},345,678 km: what it is, in a few words`),
  timeline: list(8, (i) => `September 202${i}: what everybody does`),
  matrix: `Effort / Value\n\n${list(4, (i) => `Box number ${i}: as follows\n${list(6, (j) => `entry ${j}`).replace(/^/gm, "  ")}`)}`,
  bars: table(12, 3),
  lines: table(24, 3),
  area: table(24, 3),
  donut: table(6, 1),
  funnel: table(8, 1),
  radar: table(8, 3),
  steps: list(6),
  cycle: list(6),
  pyramid: list(6),
  iceberg: list(6),
  tree: `- Everybody\n  - Product\n${list(6).replace(/^/gm, "    ")}\n  - Customers\n${list(7).replace(/^/gm, "    ")}`,
  flow: list(20, (i) => `Box ${i % 14} -> Box ${(i * 5 + 3) % 14}: way ${i}`),
  decision: list(8),
  people: list(12, (i) => `Firstname Lastname${i}: what they do here`),
  dialogue: list(
    10,
    (i) => `${i % 2 ? "You" : "Customer"}: a few words, line ${i}`,
  ),
  points: list(8),
  gallery: list(6, (i) => `Room number ${i + 1}: who is in it`),
  logos: list(12, (i) => `Customer ${i + 1}`),
};
const FULL_OF: Partial<Record<Sample, number>> = { gallery: 6, logos: 12 };

for (const [width, height] of [
  [1400, 860],
  [390, 844],
] as const)
  for (const [theme, half] of [
    ["paper", 0],
    ["poster", 1],
  ] as const)
    test(`every figure can be read at ${width} px, in ${theme}, with little and with much`, async ({
      page,
    }) => {
      test.setTimeout(60_000);
      await page.setViewportSize({ width, height });
      const f = await opened(page, "x", "", {
        elements: all("x", "", theme).elements,
      });
      const names = Object.keys(SAMPLES) as Sample[];
      for (const layout of names.filter((_, i) => i % 2 === half)) {
        for (const text of [SAMPLES[layout], FULL[layout]]) {
          if (!text) continue;
          const n = text === FULL[layout] ? FULL_OF[layout] : 4;
          await change(page, { text, layout, ...others(layout, n ?? 4) });
          await expect(slideOf(f)).toHaveClass(new RegExp(`as-${layout}( |$)`));
          await still(f);
          if (layout === "flow")
            await expect(f.locator(".f-drawing")).toBeVisible();
          expect(await cut(f), `${layout}: ${text.slice(0, 40)}`).toEqual([]);
        }
        expect(
          (
            await new AxeBuilder({ page: page as never })
              .include(["#ana", ".sheet"])
              .analyze()
          ).violations,
          layout,
        ).toEqual([]);
      }
    });

test("the words of a diagram stay in their boxes, in each theme", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const text =
    "# T\n\n- To do -> In progress -> In review -> Done\n- In review -> Next meeting: the rest";
  for (const theme of ["paper", "night", "poster"]) {
    const f = await opened(page, text, "flow", {
      elements: all(text, "flow", theme).elements,
    });
    await expect(f.locator(".f-drawing")).toBeVisible();
    const out = await f.locator(".f-drawing .f-box").evaluateAll((boxes) =>
      boxes
        .filter((b) => {
          const words = document.createRange();
          words.selectNodeContents(b);
          const [w, box] = [words, b].map((x) => x.getBoundingClientRect());
          return w!.top < box!.top || w!.bottom > box!.bottom;
        })
        .map((b) => b.textContent),
    );
    expect(out, theme).toEqual([]);
  }
});

test("a chart is a table for who cannot see it, and says its values under the pointer", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, SAMPLES.lines, "lines");
  const slide = slideOf(f);
  await expect(slide.getByRole("table")).toHaveCount(1);
  await expect(slide.getByRole("row", { name: "June 71 22" })).toHaveCount(1);
  const box = (await slide.locator(".f-field").boundingBox())!;
  await page.mouse.move(box.x + box.width * 0.95, box.y + box.height / 2);
  await expect(slide.locator(".f-tip")).toContainText("June");
  await expect(slide.locator(".f-tip")).toContainText("Yearly 71");
  await page.mouse.move(box.x - 60, box.y - 60);
  await expect(slide.locator(".f-tip")).toHaveCount(0);
});

test("a bar under 0 goes the other way from the same line", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(
    page,
    "| Month | Result |\n|---|---|\n| May | 40 € |\n| June | -20 € |",
    "bars",
  );
  const [may, june] = await slideOf(f)
    .locator(".f-bar")
    .evaluateAll((all) => all.map((b) => b.getBoundingClientRect().toJSON()));
  expect(june.right).toBeCloseTo(may.left, 0);
  expect(may.width / june.width).toBeCloseTo(2, 1);
});

test("boxes are ticked and links followed in each shape", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const text =
    "# T\n\n- [ ] One: [our site](https://a.test)\n- [ ] Two: b\n- Three: c\n";
  const f = await opened(page, text, "steps");
  let links = 0;
  for (const layout of [
    ...["steps", "timeline", "cycle", "pyramid", "iceberg", "decision"],
    ...["people", "dialogue", "points", "tree"],
  ]) {
    const typed = layout === "tree" ? `${text}  - d` : text;
    await change(page, { layout, text: typed });
    const slide = slideOf(f);
    await expect(slide).toHaveClass(new RegExp(`as-${layout}( |$)`));
    await slide.getByRole("checkbox", { name: "Two" }).click();
    await expect
      .poll(() => textOf(page))
      .toBe(typed.replace("[ ] Two", "[x] Two"));
    await slide.getByRole("link", { name: "our site" }).click();
    links++;
    await expect
      .poll(() =>
        page.evaluate(
          () =>
            window.office.calls.filter((c) => c.method === "openLink").length,
        ),
      )
      .toBe(links);
  }
});

test("a point of an image is moved by the mouse and by the keys, and Undo takes it back", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, "- 20,20: Menu\n- Total", "points");
  const slide = slideOf(f);
  const image = (await slide.getByRole("img").boundingBox())!;
  const one = slide.getByRole("button", { name: "Point 1" });
  const at = (await one.boundingBox())!;
  const mid = { x: at.x + at.width / 2, y: at.y + at.height / 2 };
  expect((mid.x - image.x) / image.width).toBeCloseTo(0.2, 2);
  await page.mouse.move(mid.x, mid.y);
  await page.mouse.down();
  await page.mouse.move(image.x + image.width / 2, image.y + image.height / 2, {
    steps: 4,
  });
  await page.mouse.up();
  await expect.poll(() => textOf(page)).toBe("- 50,50: Menu\n- Total");

  const two = slide.getByRole("button", { name: "Point 2" });
  await two.focus();
  await page.keyboard.press("ArrowRight");
  await expect.poll(() => textOf(page)).toBe("- 50,50: Menu\n- 68,50: Total");
  await expect(two).toBeFocused();
  await page.keyboard.press("Shift+ArrowUp");
  await expect.poll(() => textOf(page)).toBe("- 50,50: Menu\n- 68,40: Total");
  await expect(slide.getByRole("listitem")).toHaveText([/Menu/, /Total/]);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => textOf(page)).toBe("- 50,50: Menu\n- 68,50: Total");
});

test("nobody moves a point while presenting, nor who may only look", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, SAMPLES.points, "points", { canEdit: false });
  await expect(slideOf(f).locator(".f-pointed .f-disc")).toHaveCount(3);
  await expect(slideOf(f).getByRole("button")).toHaveCount(0);
  await page.goto("about:blank");
  const { ana } = await openOffice(
    page,
    [{ id: "ana", path: "m1" }],
    all(SAMPLES.points, "points"),
  );
  await ana!.getByRole("button", { name: "Present", exact: true }).click();
  await ana!.getByRole("menuitem", { name: "One" }).first().click();
  await still(ana!);
  await expect(slideOf(ana!).locator(".f-pointed .f-disc")).toHaveCount(3);
  await expect(slideOf(ana!).getByRole("button")).toHaveCount(0);
});

test("the words of a cover are over its veil", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, SAMPLES.cover, "cover");
  const veiled = await slideOf(f)
    .locator(".words")
    .evaluate((el) => {
      const solid = parseFloat(getComputedStyle(el).paddingTop);
      const first = el.querySelector(".lead")!.getBoundingClientRect();
      const k =
        el.getBoundingClientRect().height / (el as HTMLElement).offsetHeight;
      return first.top - el.getBoundingClientRect().top >= solid * k - 1;
    });
  expect(veiled).toBe(true);
  expect(PICTURED).toContain("cover");
});

test("the image of a note keeps its shape above the words", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, SAMPLES.steps, "steps");
  for (const layout of ["steps", "quote", "statement", "table", "decision"]) {
    const text = SAMPLES[layout as Sample] ?? "Said";
    await change(page, { layout, text });
    await expect(slideOf(f)).toHaveClass(new RegExp(`as-${layout}( |$)`));
    await still(f);
    const b = (await slideOf(f).getByRole("img").boundingBox())!;
    expect(b.width / b.height, layout).toBeCloseTo(32 / 20, 1);
  }
});
