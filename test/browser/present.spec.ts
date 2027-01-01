import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { openOffice } from "./office";
import { still } from "./still";
import { cards, docs, elements } from "./sample";

const thing = (f: FrameLocator, name: string) => f.getByRole("group", { name });
const sheet = (f: FrameLocator, name: string) =>
  f.getByRole("region", { name });
const ACME = "Page: Interview notes: Acme";
const NOTE = "Note: A yearly price";
const PLANS = "Page: Decision: three plans";
const LEGAL = "Card: Check the terms with Legal";
const BILL = "Page: Billing rules today";
const story = (steps: string[], name = "Customer") => ({
  type: "story",
  map: "m1",
  name,
  steps,
});

async function open(page: Page, more: object = {}, options = {}) {
  await page.setViewportSize({ width: 1400, height: 900 });
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
    docs: docs(),
    cards: cards(),
    elements: { ...elements(), ...more } as any,
    ...options,
  });
  await expect(ana!.locator(".thing").first()).toBeVisible();
  return ana!;
}
async function present(f: FrameLocator, name: string) {
  await f.getByRole("button", { name: "Present", exact: true }).click();
  await f.getByRole("menuitem", { name }).click();
}
const strip = (f: FrameLocator) => f.getByRole("toolbar", { name: "Present" });
const count = (f: FrameLocator) => strip(f).locator(".count");
const stories = (page: Page) =>
  page.evaluate(() =>
    Object.values(window.office.elements).filter(
      (e: any) => e.type === "story",
    ),
  ) as unknown as Promise<{ name: string; steps: string[] }[]>;

test("a story that was told is kept, and presented again in its order", async ({
  page,
}) => {
  const f = await open(page);
  // Not the way the arrows go.
  await thing(f, LEGAL).dblclick({ position: { x: 60, y: 30 } });
  await still(f);
  await page.keyboard.press("Escape");
  await still(f);
  await expect(f.getByText("Your story")).toHaveCount(0);
  await thing(f, ACME).dblclick({ position: { x: 60, y: 30 } });
  await still(f);
  await page.keyboard.press("Escape");
  await still(f);
  await thing(f, BILL).dblclick({ position: { x: 60, y: 30 } });
  await still(f);
  await page.keyboard.press("Escape");
  await still(f);
  await expect(f.getByText("Your story: 3 steps")).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("keep.png") });
  await f.getByRole("button", { name: "Keep it" }).click();
  await f.getByRole("textbox", { name: /Its name/ }).fill("Customer");
  await page.keyboard.press("Enter");
  await expect
    .poll(() => stories(page))
    .toEqual([story(["legal", "acme", "bill"])]);
  await expect(f.getByText("Your story")).toHaveCount(0);

  await present(f, "Customer");
  await expect(sheet(f, LEGAL)).toBeVisible();
  await expect(count(f)).toHaveText("1 of 3");
  await page.keyboard.press("ArrowRight");
  await expect(sheet(f, ACME)).toBeVisible();
  await expect(count(f)).toHaveText("2 of 3");
  await page.keyboard.press("PageDown");
  await expect(sheet(f, BILL)).toBeVisible();
  await expect(count(f)).toHaveText("3 of 3");
  await page.keyboard.press("ArrowLeft");
  await expect(sheet(f, ACME)).toBeVisible();
  await expect(count(f)).toHaveText("2 of 3");
});

test("only the map is seen while presenting, and nothing on it can be changed", async ({
  page,
}) => {
  const f = await open(page, { s1: story(["acme", "g2", "bill"]) });
  await present(f, "Customer");
  await expect(sheet(f, ACME)).toBeVisible();
  await still(f);
  await expect(f.locator(".top, .zoom")).toHaveCount(0);
  await expect(f.getByRole("toolbar", { name: "Tools" })).toHaveCount(0);
  await expect(
    sheet(f, ACME).getByRole("button", { name: /Write|Office|smaller/ }),
  ).toHaveCount(0);
  await page.screenshot({ path: test.info().outputPath("presenting.png") });
  expect(
    (
      await new AxeBuilder({ page: page as never })
        .include(["#ana", ".presenting"])
        .analyze()
    ).violations,
  ).toEqual([]);

  // Its end is in sight, above the strip.
  const [s, bar] = [
    (await sheet(f, ACME).boundingBox())!,
    (await strip(f).boundingBox())!,
  ];
  expect(s.y + s.height).toBeLessThanOrEqual(bar.y);

  await page.keyboard.press("ArrowRight");
  await still(f);
  await expect(count(f)).toHaveText("2 of 3");
  await page.screenshot({ path: test.info().outputPath("group.png") });
  const before = await page.evaluate(() =>
    JSON.stringify(window.office.elements),
  );
  const plans = (await thing(f, PLANS).boundingBox())!;
  await page.mouse.move(plans.x + 40, plans.y + 40);
  await page.mouse.down();
  await page.mouse.move(plans.x + 240, plans.y + 140, { steps: 4 });
  await page.mouse.up();
  await page.keyboard.press("Delete");
  const now = (await thing(f, PLANS).boundingBox())!;
  expect(Math.round(now.x - plans.x)).toBe(200);
  expect(
    await page.evaluate(() => JSON.stringify(window.office.elements)),
  ).toBe(before);
  await expect(f.locator(".bar, .dot")).toHaveCount(0);
});

test("the whole map in the middle of a story, and back to it or on", async ({
  page,
}) => {
  const f = await open(page, { s1: story(["acme", "plans", "bill"]) });
  await present(f, "Customer");
  await expect(sheet(f, ACME)).toBeVisible();
  await page.keyboard.press("ArrowRight");
  await expect(sheet(f, PLANS)).toBeVisible();
  await still(f);
  const whole = strip(f).getByRole("button", { name: "Show the whole map" });
  for (const key of ["o", "b", "."]) {
    await page.keyboard.press(key);
    await still(f);
    await expect(f.locator(".sheet")).toHaveCount(0);
    await expect(whole).toHaveAttribute("aria-pressed", "true");
    await expect(count(f)).toHaveText("2 of 3");
    await page.keyboard.press(key === "." ? "ArrowLeft" : key);
    await expect(sheet(f, PLANS)).toBeVisible();
    await still(f);
  }
  await whole.click();
  await still(f);
  await page.screenshot({ path: test.info().outputPath("whole.png") });
  await page.keyboard.press("ArrowRight");
  await expect(sheet(f, BILL)).toBeVisible();
  await still(f);
  // After the last step, the whole map; then nothing more.
  await strip(f).getByRole("button", { name: "Next" }).click();
  await expect(f.locator(".sheet")).toHaveCount(0);
  await still(f);
  await strip(f).getByRole("button", { name: "Next" }).click();
  await still(f);
  await expect(f.locator(".sheet")).toHaveCount(0);
  await expect(count(f)).toHaveText("3 of 3");
  await strip(f).getByRole("button", { name: "Back" }).click();
  await expect(sheet(f, BILL)).toBeVisible();
});

test("a detour comes back to the step, and the end puts all back", async ({
  page,
}) => {
  const f = await open(page, {
    g2: { ...elements().g2, folded: true },
    s1: story(["acme", "plans", "bill"]),
  });
  await present(f, "Customer");
  await expect(sheet(f, ACME)).toBeVisible();
  await still(f);
  // Along an arrow of the open page, which the story does not take.
  await sheet(f, ACME)
    .getByRole("button", { name: /A yearly price/ })
    .click();
  await expect(sheet(f, NOTE)).toBeVisible();
  await expect(count(f)).toHaveText("1 of 3");
  await still(f);
  await page.keyboard.press("ArrowLeft");
  await expect(sheet(f, ACME)).toBeVisible();
  await page.keyboard.press("ArrowRight");
  // In a group that was folded.
  await expect(sheet(f, PLANS)).toBeVisible();
  await still(f);
  await strip(f).getByRole("button", { name: "End" }).click();
  await expect(strip(f)).toHaveCount(0);
  await expect(f.locator(".top")).toBeVisible();
  await expect(f.locator(".zoom")).toBeVisible();
  await still(f);
  await expect(f.locator(".sheet")).toHaveCount(0);
  await expect(thing(f, PLANS)).toHaveCount(0);
  await expect(f.getByRole("button", { name: "Present" })).toBeFocused();
  await expect(f.getByText("Your story")).toHaveCount(0);
});

test("without a kept story, it follows the arrows from the selected thing", async ({
  page,
}) => {
  const f = await open(page);
  await thing(f, PLANS).click({ position: { x: 60, y: 30 } });
  await present(f, "Follow the arrows");
  await expect(sheet(f, PLANS)).toBeVisible();
  await expect(count(f)).toHaveText("Step 1");
  await still(f);
  await page.keyboard.press("o");
  await still(f);
  await page.keyboard.press("ArrowRight");
  await expect(f.locator(".sheet")).toHaveCount(1);
  await expect(count(f)).toHaveText("Step 2");
  await still(f);
  await page.keyboard.press("Escape");
  await expect(strip(f)).toHaveCount(0);
  await still(f);
  // What was told can now be kept.
  await expect(f.getByText("Your story: 2 steps")).toBeVisible();
  await f.getByRole("button", { name: "Forget this story" }).click();
  await expect(f.getByText("Your story")).toHaveCount(0);
});

test("full screen, where leaving it ends the presentation", async ({
  page,
  browserName,
}) => {
  test.skip(browserName !== "chromium", "WebKit has none without a window");
  const f = await open(page, { s1: story(["acme", "plans"]) });
  const full = () =>
    f.locator("html").evaluate(() => !!document.fullscreenElement);
  await present(f, "Customer");
  await expect.poll(full).toBe(true);
  await f.locator("html").evaluate(() => document.exitFullscreen());
  await expect(strip(f)).toHaveCount(0);
  await present(f, "Customer");
  await expect.poll(full).toBe(true);
  await strip(f).getByRole("button", { name: "End" }).click();
  await expect.poll(full).toBe(false);
});

test("a story skips what is gone, and is renamed and deleted", async ({
  page,
}) => {
  const f = await open(page, {
    s1: story(["lost", "acme", "shut", "plans"]),
    s2: story(["lost"], "Empty"),
  });
  await present(f, "Empty");
  await expect(
    f.getByText("Nothing of this story is on the map any more."),
  ).toBeVisible();
  await present(f, "Customer");
  await expect(sheet(f, ACME)).toBeVisible();
  await expect(count(f)).toHaveText("1 of 2");
  await page.keyboard.press("ArrowRight");
  await expect(sheet(f, PLANS)).toBeVisible();
  await still(f);
  await page.keyboard.press("Escape");
  await present(f, "Rename or delete a story");
  await f.getByRole("button", { name: "Rename “Customer”" }).click();
  await f.getByRole("textbox", { name: "Name" }).fill("Sales");
  await page.keyboard.press("Enter");
  await expect
    .poll(async () => (await stories(page)).map((s) => s.name).sort())
    .toEqual(["Empty", "Sales"]);
  await present(f, "Rename or delete a story");
  await page.screenshot({ path: test.info().outputPath("list.png") });
  await f.getByRole("button", { name: "Delete “Sales”" }).click();
  await expect.poll(async () => (await stories(page)).length).toBe(1);
  await f.getByRole("button", { name: "Undo" }).last().click();
  await expect.poll(async () => (await stories(page)).length).toBe(2);
});

test("a colleague who cannot change the map presents its story", async ({
  page,
}) => {
  const f = await open(
    page,
    { s1: story(["acme", "plans"]) },
    { canEdit: false },
  );
  await f.getByRole("button", { name: "Present", exact: true }).click();
  await expect(f.getByRole("menuitem")).toHaveCount(2);
  await f.getByRole("menuitem", { name: "Customer" }).click();
  await expect(sheet(f, ACME)).toBeVisible();
});

for (const dark of [false, true])
  test(`it fits a phone, ${dark ? "dark" : "light"}`, async ({ page }) => {
    await page.setViewportSize({ width: 390, height: 800 });
    const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
      docs: docs(),
      cards: cards(),
      elements: {
        ...elements(),
        s1: story(["acme", "plans"], "A long name for a story of customers"),
      } as any,
      dark,
    });
    const f = ana!;
    // From the outline, which a phone starts with.
    await present(f, "A long name");
    await expect(sheet(f, ACME)).toBeVisible();
    await still(f);
    await page.screenshot({ path: test.info().outputPath("phone.png") });
    const end = await strip(f)
      .getByRole("button", { name: "End" })
      .boundingBox();
    expect(end!.x + end!.width).toBeLessThanOrEqual(390);
    await strip(f).getByRole("button", { name: "Next" }).click();
    await expect(sheet(f, PLANS)).toBeVisible();
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", ".presenting"])
          .analyze()
      ).violations,
    ).toEqual([]);
  });

test("a colleague has a kept story at once, and a step taken off comes back with Undo", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 1400 });
  const { ana, ben } = await openOffice(
    page,
    [
      { id: "ana", path: "m1" },
      { id: "ben", path: "m1" },
    ],
    { docs: docs(), cards: cards(), elements: elements() },
  );
  await expect(ben!.locator(".thing").first()).toBeVisible();
  await present(ana!, "Follow the arrows");
  await expect(sheet(ana!, ACME)).toBeVisible();
  await still(ana!);
  await strip(ana!).getByRole("button", { name: "Next" }).click();
  await expect(sheet(ana!, NOTE)).toBeVisible();
  await still(ana!);
  await strip(ana!).getByRole("button", { name: "End" }).click();
  await ana!.getByRole("button", { name: "Keep it" }).click();
  await ana!.getByRole("textbox", { name: /Its name/ }).fill("Customer");
  await page.keyboard.press("Enter");

  // Both are in one window here: full screen would cover the other.
  await ben!.locator("html").evaluate((el) => {
    el.requestFullscreen = () => Promise.reject(new Error("No."));
  });
  await present(ben!, "Customer");
  await expect(sheet(ben!, ACME)).toBeVisible();
  await expect(count(ben!)).toHaveText("1 of 2");
  await still(ana!);
  await thing(ana!, NOTE).click({ position: { x: 60, y: 60 } });
  await page.keyboard.press("Delete");
  await expect(count(ben!)).toHaveText("1 of 1");
  await expect(sheet(ben!, ACME)).toBeVisible();
  await ana!
    .getByRole("toolbar", { name: "Tools" })
    .getByRole("button", { name: "Undo" })
    .click();
  await expect(count(ben!)).toHaveText("1 of 2");
});

const words = (name: string, text: string, i: number) => ({
  [name]: {
    ...{ type: "note", map: "m1", color: "blue", text },
    ...{ x: i * 300, y: 900, w: 232, h: 148 },
  },
});
const LONG = `${"Many words that say it all.\n\n".repeat(60)}The end.`;
const size = (f: FrameLocator) =>
  f
    .locator(".slide")
    .evaluate((el) => parseFloat(getComputedStyle(el).fontSize));

for (const [width, height] of [
  [1400, 900],
  [390, 844],
] as const)
  test(`the words of a note are as large as they fit at ${width}, and a long one scrolls`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height });
    const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
      docs: docs(),
      cards: cards(),
      elements: {
        ...elements(),
        ...words("few", "Six words are easy to read", 0),
        ...words("long", LONG, 1),
        s1: story(["few", "long", "acme"]),
      } as any,
    });
    const f = ana!;
    await present(f, "Customer");
    const few = sheet(f, "Note: Six words");
    await expect(few).toBeVisible();
    await still(f);
    expect(await size(f)).toBeGreaterThan(32);
    const body = few.getByRole("group");
    const text = few.getByText("Six words are easy to read");
    const [a, b] = [(await text.boundingBox())!, (await body.boundingBox())!];
    expect(Math.abs(a.y + a.height / 2 - b.y - b.height / 2)).toBeLessThan(3);
    expect(Math.abs(a.x + a.width / 2 - b.x - b.width / 2)).toBeLessThan(3);
    expect(
      await body.evaluate((el) => el.scrollHeight - el.clientHeight),
    ).toBeLessThan(2);
    await expect(few.getByText("Note", { exact: true })).toHaveCount(0);
    await page.screenshot({ path: test.info().outputPath("few.png") });

    await page.keyboard.press("ArrowRight");
    const long = sheet(f, "Note: Many words");
    await expect(long).toBeVisible();
    await still(f);
    expect(await size(f)).toBe(24);
    // No frame around it, though the keys brought it.
    await expect(long.getByRole("group")).toBeFocused();
    await expect(long.getByRole("group")).toHaveCSS("outline-style", "none");
    const seen = () =>
      long.getByRole("group").evaluate((el) => {
        const last = document.createRange();
        last.selectNodeContents(el.querySelector(".office-text")!);
        return (
          last.getBoundingClientRect().bottom <=
          el.getBoundingClientRect().bottom + 1
        );
      });
    expect(await seen()).toBe(false);
    await expect
      .poll(async () => {
        if (!(await seen())) await page.keyboard.press("PageDown");
        return seen();
      })
      .toBe(true);
    await expect(long).toBeVisible();
    await page.keyboard.press("PageDown");
    await expect(sheet(f, ACME)).toBeVisible();
    await expect(sheet(f, ACME).getByRole("group")).toHaveCSS(
      "outline-style",
      "none",
    );
  });
