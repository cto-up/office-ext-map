import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { still } from "./still";
import { openOffice } from "./office";
import { cards, docs, elements } from "./sample";

const DECIDED = "Group: What we decided";
const SAY = "Group: What customers say";
const thing = (f: FrameLocator, name: string) => f.getByRole("group", { name });
const box = async (f: FrameLocator, name: string) =>
  (await thing(f, name).boundingBox())!;
const press = (f: FrameLocator, id: string) =>
  f.locator(`[data-id="${id}"] .head`).dblclick({ position: { x: 40, y: 20 } });
const more = (f: FrameLocator) =>
  f.locator(".bar").getByRole("button", { name: "More" });
const folded = (id: string, all = elements()) => ({
  ...all,
  [id]: { ...all[id]!, folded: true },
});
const stored = (page: Page, id: string) =>
  page.evaluate((id) => window.office.elements[id], id);

async function open(page: Page, more = {}, path = "m1", locale = "en-GB") {
  await page.setViewportSize({ width: 1400, height: 900 });
  const { ana } = await openOffice(page, [{ id: "ana", path, locale }], {
    docs: docs(),
    cards: cards(),
    elements: elements(),
    ...more,
  });
  await expect(ana!.locator(".thing").first()).toBeVisible();
  return ana!;
}

test("a double press folds a group into one box, another unfolds it and shows it whole, a third goes back", async ({
  page,
}) => {
  const f = await open(page);
  const before = await box(f, SAY);
  const place = await box(f, DECIDED);
  await press(f, "g2");
  await still(f);
  const small = await box(f, `${DECIDED}, folded, 3 things in it`);
  expect(small.width).toBeLessThan(place.width / 2);
  expect(small.x + small.width / 2).toBeCloseTo(place.x + place.width / 2, 0);
  await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
  await expect(f.locator('[data-id="legal"]')).toHaveCount(0);
  expect(await box(f, SAY)).toEqual(before);
  await page.screenshot({ path: test.info().outputPath("folded.png") });

  await press(f, "g2");
  await still(f);
  await expect(f.locator('[data-id="plans"]')).toBeVisible();
  const whole = await box(f, DECIDED);
  expect(whole.width).toBeGreaterThan(place.width * 1.2);
  expect(Math.abs(whole.x + whole.width / 2 - 700)).toBeLessThan(2);

  await press(f, "g2");
  await still(f);
  expect((await box(f, DECIDED)).width).toBeCloseTo(small.width, 0);
  expect((await box(f, SAY)).x).toBeCloseTo(before.x, 0);
  expect(await stored(page, "g2")).not.toHaveProperty("folded");
});

test("arrows to what is in a folded group are one, to its box", async ({
  page,
}) => {
  const all = { ...elements(), b1: { ...elements().a2!, from: "acme" } };
  const f = await open(page, { elements: folded("g2", all) });
  // acme and n1 lead to plans, plans to n2; two more are inside.
  await expect(f.locator(".arrow")).toHaveCount(5);
  await expect(
    f.getByRole("button", { name: /What we decided.*Open question/ }),
  ).toHaveCount(1);
  await press(f, "g1");
  await still(f);
  await expect(
    f.getByRole("img", {
      name: "2 arrows from What customers say to What we decided",
    }),
  ).toHaveCount(1);
  await expect(f.locator(".arrow")).toHaveCount(3);
  await page.screenshot({ path: test.info().outputPath("one-arrow.png") });
});

test("Start folded is for everyone who opens the map, and Undo takes it back", async ({
  page,
}) => {
  const f = await open(page);
  await f.locator('[data-id="g2"] .head').click();
  await more(f).click();
  await f.getByRole("menuitem", { name: "Start folded" }).click();
  await expect.poll(async () => (await stored(page, "g2"))!.folded).toBe(true);
  await still(f);
  await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
  await more(f).click();
  await expect(
    f.getByRole("menuitem", { name: "Start unfolded" }),
  ).toBeVisible();
  const menu = (await f.getByRole("menu").boundingBox())!;
  expect(menu.x + menu.width).toBeLessThanOrEqual(1400);
  await page.screenshot({ path: test.info().outputPath("menu.png") });
  await page.keyboard.press("Escape");
  await f.getByRole("button", { name: "Undo" }).click();
  await expect.poll(async () => (await stored(page, "g2"))!.folded).toBe(false);
});

test("a presenter's remote unfolds a group it comes to, then goes through it", async ({
  page,
}) => {
  const f = await open(page, { elements: folded("g2") });
  await f.locator('[data-id="n1"]').dblclick({ position: { x: 100, y: 30 } });
  await still(f);
  const sheet = f.locator(".sheet:not([inert])");
  // Not told yet: only the name of the group is given.
  await expect(
    sheet.getByRole("button", { name: /What we decided/ }),
  ).toBeVisible();
  await expect(sheet.getByText("three plans")).toHaveCount(0);
  await page.keyboard.press("PageDown");
  await still(f);
  await expect(f.locator(".sheet")).toHaveCount(0);
  await expect(f.locator('[data-id="plans"]')).toBeVisible();
  for (const name of [
    "Decision: three plans",
    "Write the pricing page",
    "Check the terms with Legal",
    "Open question",
  ]) {
    await page.keyboard.press("ArrowRight");
    await expect(
      f.getByRole("region", { name: new RegExp(name) }),
    ).toBeVisible();
    await still(f);
  }
  await page.keyboard.press("ArrowLeft");
  await expect(f.getByRole("region", { name: /Legal/ })).toBeVisible();
});

test("folding the group of an open thing closes it", async ({ page }) => {
  const f = await open(page, { elements: folded("g2") });
  await press(f, "g2");
  await still(f);
  await page.keyboard.press("ArrowRight");
  await still(f);
  await expect(f.locator(".sheet")).toHaveCount(1);
  await page.keyboard.press("Escape");
  await still(f);
  await press(f, "g2");
  await still(f);
  await expect(f.locator(".sheet")).toHaveCount(0);
  await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
});

test("an address, and the outline, find what is in a folded group", async ({
  page,
}) => {
  const f = await open(page, { elements: folded("g2") }, "m1/legal");
  await expect(f.locator('[data-id="legal"]')).toBeVisible();
  await press(f, "g2");
  await still(f);
  await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
  await f.getByRole("button", { name: "Outline" }).click();
  await f.getByRole("button", { name: "More: Decision: three plans" }).click();
  await f.getByRole("menuitem", { name: "Show on the map" }).click();
  await expect(f.locator('[data-id="plans"]')).toBeVisible();
});

test("a folded group moves with what is in it, and unfolds over what it would hide", async ({
  page,
}) => {
  const f = await open(page, { elements: folded("g2") });
  const b = await box(f, DECIDED);
  const drag = async (dx: number, dy: number) => {
    const at = await box(f, DECIDED);
    const [x, y] = [at.x + 40, at.y + at.height - 14];
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + dx / 2, y + dy / 2);
    await page.mouse.move(x + dx, y + dy, { steps: 4 });
    await page.mouse.up();
  };
  const was = (await stored(page, "plans"))!;
  await drag(0, -60);
  await expect
    .poll(async () => (await stored(page, "plans"))!.y)
    .toBeLessThan(was.y as number);
  expect((await box(f, DECIDED)).width).toBeCloseTo(b.width, 0);
  await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
  // Its place, larger than its box, now has the note n2 in it.
  await drag(-60, 330);
  await expect(f.locator('[data-id="plans"]')).toBeVisible();
  await expect(f.locator('[data-id="n2"]')).toBeVisible();
});

test("by keyboard, Enter folds and unfolds", async ({ page }) => {
  const f = await open(page);
  await thing(f, DECIDED).focus();
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await still(f);
  await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
  await expect(thing(f, DECIDED)).toBeFocused();
  await page.keyboard.press("Enter");
  await still(f);
  await expect(f.locator('[data-id="plans"]')).toBeVisible();
});

test.describe("by touch", () => {
  test.use({ hasTouch: true });
  test("two taps fold a group, two more unfold it", async ({ page }) => {
    const f = await open(page);
    const twice = async () => {
      const b = await box(f, DECIDED);
      for (let i = 0; i < 2; i++)
        await page.touchscreen.tap(b.x + 40, b.y + 20);
      await still(f);
    };
    await twice();
    await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
    await twice();
    await expect(f.locator('[data-id="plans"]')).toBeVisible();
  });
});

test.describe("with less motion", () => {
  test.use({ contextOptions: { reducedMotion: "reduce" } });
  test("it folds at once", async ({ page }) => {
    const f = await open(page);
    await press(f, "g2");
    expect(await f.locator('[data-id="plans"]').count()).toBe(0);
  });
});

test("who may only look folds for themselves, and has no Start folded", async ({
  page,
}) => {
  const f = await open(page, { canEdit: false });
  await f.locator('[data-id="g2"] .head').click();
  await f.getByRole("button", { name: "Fold", exact: true }).click();
  await still(f);
  await expect(f.locator('[data-id="plans"]')).toHaveCount(0);
  await expect(
    f.getByRole("button", { name: "Unfold", exact: true }),
  ).toBeVisible();
  await expect(more(f)).toHaveCount(0);
});

test("in French, in the dark, and on a narrow screen", async ({ page }) => {
  const f = await open(
    page,
    { dark: true, elements: folded("g2") },
    "m1/g2",
    "fr",
  );
  await expect(f.getByText("3 éléments", { exact: true })).toBeVisible();
  await expect(f.getByRole("button", { name: "Déplier" })).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("dark.png") });
  expect(
    (await new AxeBuilder({ page: page as never }).include("#ana").analyze())
      .violations,
  ).toEqual([]);
  await page.evaluate(() => {
    const frame = document.getElementById("ana")!;
    frame.style.width = "390px";
    frame.style.height = "780px";
  });
  await expect(f.getByRole("button", { name: "Déplier" })).toBeInViewport();
  await page.screenshot({ path: test.info().outputPath("phone.png") });
});

test("a group has an icon and a colour, light around its things and full once folded", async ({
  page,
}) => {
  const f = await open(page);
  const g = f.locator('[data-id="g2"]');
  const back = () => g.evaluate((el) => getComputedStyle(el).backgroundColor);
  const plain = await back();
  await g.locator(".head").click();
  await f.getByRole("button", { name: "Pink" }).click();
  await f.getByRole("button", { name: "Icon", exact: true }).click();
  await f.getByRole("searchbox", { name: "Find an icon" }).fill("goal");
  await page.keyboard.press("Enter");
  await expect.poll(async () => (await stored(page, "g2"))!.icon).toBe("goal");
  expect((await stored(page, "g2"))!.color).toBe("pink");
  await expect(g).toHaveAttribute("aria-label", "Group, goal: What we decided");
  const light = await back();
  expect(light).not.toBe(plain);
  await page.screenshot({ path: test.info().outputPath("tint.png") });
  await g.locator(".mark").dblclick();
  await still(f);
  expect(await back()).toBe("rgb(248, 207, 216)");
  await page.screenshot({ path: test.info().outputPath("full.png") });
  for (let i = 0; i < 6; i++)
    await f.getByRole("button", { name: "Zoom out" }).click();
  const [mark, all] = [
    (await g.locator(".mark").boundingBox())!,
    (await g.boundingBox())!,
  ];
  expect(mark.height / all.height).toBeGreaterThan(0.75);
  await page.screenshot({ path: test.info().outputPath("afar.png") });
  await f.getByRole("button", { name: "Show the whole map" }).click();
  await g.locator(".mark").click();
  await f.getByRole("button", { name: "No colour" }).click();
  await f.getByRole("button", { name: "Icon", exact: true }).click();
  await f.getByRole("menuitem", { name: "No icon" }).click();
  await expect(g.locator(".mark")).toHaveCount(0);
  expect((await stored(page, "g2"))!.color).toBe("");
});

for (const dark of [false, true])
  test(`on each colour a group reads well, ${dark ? "dark" : "light"}`, async ({
    page,
  }) => {
    const colors = ["", "yellow", "orange", "pink", "purple", "blue", "green"];
    const all: Record<string, any> = { m1: elements().m1 };
    colors.forEach((color, i) => {
      for (const folded of [false, true])
        all[`${color}${folded}`] = {
          type: "group",
          map: "m1",
          title: `Group ${color}`,
          icon: "risk",
          color,
          folded,
          x: (i % 4) * 330,
          y: Math.floor(i / 4) * 420 + (folded ? 210 : 0),
          w: 300,
          h: 190,
        };
      all[`n${i}`] = {
        ...elements().n1!,
        x: (i % 4) * 330 + 40,
        y: Math.floor(i / 4) * 420 + 800,
        w: 200,
        h: 100,
        ...(color && { color }),
      };
      // One that the team cannot open: grey words, on the group itself.
      all[`p${i}`] = {
        ...elements().shut!,
        x: (i % 4) * 330 + 40,
        y: Math.floor(i / 4) * 420 + 60,
        w: 200,
      };
    });
    const f = await open(page, { dark, elements: all });
    await expect(f.locator(".folded")).toHaveCount(7);
    await page.screenshot({ path: test.info().outputPath("colours.png") });
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", ".layer"])
          .analyze()
      ).violations,
    ).toEqual([]);
    await f.getByRole("button", { name: "Outline" }).click();
    await expect(f.locator(".rows h2 svg")).toHaveCount(14);
  });
