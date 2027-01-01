import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { inner, openOffice, rewrite } from "./office";
import { still } from "./still";
import { cards, docs, elements } from "./sample";

const all = () => ({ docs: docs(), cards: cards(), elements: elements() });
const thing = (f: FrameLocator, name: string) => f.getByRole("group", { name });
const sheet = (f: FrameLocator, name: string) =>
  f.getByRole("region", { name });
const ACME = "Page: Interview notes: Acme";
const PLANS = "Page: Decision: three plans";
const LEGAL = "Card: Check the terms with Legal";
const changes = (page: Page) =>
  page.evaluate(
    () => window.office.calls.filter((c) => c.method === "apply").length,
  );

async function open(page: Page, more = {}, path = "m1", locale = "en-GB") {
  await page.setViewportSize({ width: 1400, height: 900 });
  const { ana } = await openOffice(page, [{ id: "ana", path, locale }], {
    ...all(),
    ...more,
  });
  await expect(ana!.locator(".thing").first()).toBeVisible();
  return ana!;
}
const box = async (f: FrameLocator, name: string) =>
  (await thing(f, name).boundingBox())!;

test("a double press opens a page in the middle, the others make room, and another closes it", async ({
  page,
}) => {
  const f = await open(page);
  const [was, near] = [await box(f, PLANS), await box(f, LEGAL)];
  await thing(f, PLANS).dblclick({ position: { x: 60, y: 40 } });
  const plans = sheet(f, PLANS);
  await expect(plans).toBeVisible();
  await still(f);
  const b = (await plans.boundingBox())!;
  expect(Math.abs(b.x + b.width / 2 - 700)).toBeLessThan(2);
  expect(b.width).toBeGreaterThan(1340);
  const tools = f.getByRole("toolbar", { name: "Tools" });
  await expect(tools).toBeHidden();
  await expect(
    plans.getByRole("heading", { name: "Decision: three plans" }),
  ).toBeVisible();
  const beside = await box(f, LEGAL);
  expect(beside.x).toBeGreaterThan(b.x + b.width);
  await page.screenshot({ path: test.info().outputPath("open.png") });
  expect(
    (
      await new AxeBuilder({ page: page as never })
        .include(["#ana", ".sheet"])
        .analyze()
    ).violations,
  ).toEqual([]);

  await plans.getByText("Starter, Team and Company").dblclick();
  await expect(plans).toHaveCount(0);
  await still(f);
  await expect(tools).toBeVisible();
  expect(await box(f, PLANS)).toEqual(was);
  expect(await box(f, LEGAL)).toEqual(near);
  expect(await changes(page)).toBe(0);
  expect(
    await page.evaluate(() =>
      window.office.calls.some((c) => c.method === "openPage"),
    ),
  ).toBe(false);
});

test("the name of another goes there: one closes while the next opens", async ({
  page,
}) => {
  const f = await open(page);
  await thing(f, PLANS).dblclick({ position: { x: 60, y: 40 } });
  await still(f);
  await sheet(f, PLANS)
    .getByRole("button", { name: /Check the terms/ })
    .click();
  await expect(f.locator(".sheet")).toHaveCount(2);
  await page.screenshot({ path: test.info().outputPath("between.png") });
  await still(f);
  await expect(f.locator(".sheet")).toHaveCount(1);
  const legal = sheet(f, LEGAL);
  const b = (await legal.boundingBox())!;
  expect(Math.abs(b.x + b.width / 2 - 700)).toBeLessThan(2);
  await expect(legal).toContainText("Tom Hart");
  await legal.getByRole("button", { name: "Open in Office" }).click();
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.office.calls.some((c) => c.method === "openCard"),
      ),
    )
    .toBe(true);
  // The arrow followed is marked, on the whole map too.
  await expect(f.locator('.arrow.told[data-arrow="a4"]')).toHaveCount(1);
  await page.keyboard.press("Escape");
  await f.getByRole("button", { name: "Show the whole map" }).click();
  await expect(f.locator(".sheet")).toHaveCount(0);
  await still(f);
  await expect(f.locator(".thing.told")).toHaveCount(2);
  await page.screenshot({ path: test.info().outputPath("told.png") });
});

test("a story is told along the arrows, by keys, by a presenter's remote and by the names below", async ({
  page,
}) => {
  const f = await open(page);
  await thing(f, ACME).focus();
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await expect(sheet(f, ACME)).toBeVisible();
  const note = sheet(f, "Note: A yearly price");
  await page.keyboard.press("ArrowRight");
  await expect(note).toBeVisible();
  await page.keyboard.press("PageDown");
  const plans = sheet(f, PLANS);
  await expect(plans).toBeVisible();
  // First where the story has not been, from the top.
  await page.keyboard.press("ArrowRight");
  await expect(sheet(f, "Card: Write the pricing page")).toBeVisible();
  await page.keyboard.press("ArrowLeft");
  await expect(plans).toBeVisible();
  await page.keyboard.press("ArrowRight");
  await expect(sheet(f, LEGAL)).toBeVisible();
  await page.keyboard.press("PageUp");
  await expect(plans).toBeVisible();
  await plans.getByRole("button", { name: /leaves open/ }).click();
  await expect(sheet(f, "Note: Open question")).toBeVisible();
  // At the end of the arrows, it stays.
  await page.keyboard.press("ArrowRight");
  await still(f);
  await expect(sheet(f, "Note: Open question")).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(f.locator(".sheet")).toHaveCount(0);
  await expect(thing(f, "Note: Open question")).toBeFocused();
  expect(await changes(page)).toBe(0);
  await page.keyboard.press("Escape");
  await expect(f.locator(".told")).toHaveCount(0);
});

test("a group is shown whole, and an empty place shows the whole map", async ({
  page,
}) => {
  const f = await open(page);
  const whole = await box(f, "Group: What we decided");
  await f.getByText("What we decided", { exact: true }).click();
  await f.getByRole("button", { name: "Show it whole" }).click();
  await still(f);
  const g = await box(f, "Group: What we decided");
  expect(g.width).toBeGreaterThan(whole.width * 1.2);
  expect(Math.abs(g.x + g.width / 2 - 700)).toBeLessThan(2);
  await page.mouse.dblclick(700, g.y + g.height + 24);
  await still(f);
  expect((await box(f, "Group: What we decided")).width).toBeCloseTo(
    whole.width,
    0,
  );
  expect(await changes(page)).toBe(0);
});

test("a note opens to be read, and Write changes it there", async ({
  page,
}) => {
  const f = await open(page);
  await thing(f, "Note: Open question").dblclick();
  const note = sheet(f, "Note: Open question");
  await note.getByRole("button", { name: "Write" }).click();
  const field = f.getByRole("textbox", { name: "Note" });
  await expect(field).toBeFocused();
  await still(f);
  const [a, b] = [
    (await f.locator("office-text").boundingBox())!,
    (await note.boundingBox())!,
  ];
  expect(a.width).toBeCloseTo(b.width, 0);
  await rewrite(page, f, "They keep their price.");
  await page.screenshot({ path: test.info().outputPath("write.png") });
  await page.keyboard.press("Escape");
  await expect(sheet(f, "Note: They keep their price.")).toBeVisible();
  await expect
    .poll(() => page.evaluate(() => window.office.elements.n2!.text))
    .toBe("They keep their price.");
});

test("a note too long for one screen says so while it is written, on the map and once open", async ({
  page,
}) => {
  const f = await open(page);
  const note = thing(f, "Note: Open question");
  await note.click();
  await f.getByRole("button", { name: "Write", exact: true }).click();
  const says = f.getByText("Long for one screen");
  await expect(f.getByRole("textbox", { name: "Note" })).toBeFocused();
  await expect(says).toHaveCount(0);
  await rewrite(page, f, "Many words to read. ".repeat(95));
  await expect(says).toBeVisible();
  await rewrite(page, f, "Few words.");
  await expect(says).toHaveCount(0);
  await page.keyboard.press("Escape");

  await thing(f, "Note: Few words.").dblclick();
  await still(f);
  const open_ = sheet(f, "Note: Few words.");
  await page.keyboard.press("Tab");
  const image = open_.getByRole("button", { name: "Add an image" });
  // WebKit leaves the buttons out of Tab, as Safari does.
  if (await image.evaluate((el) => el === document.activeElement))
    await expect(image).not.toHaveCSS("outline-style", "none");
  await open_.getByRole("button", { name: "Write" }).click();
  await rewrite(page, f, "Many words to read. ".repeat(95));
  await expect(says).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("long.png") });
});

test("a page the team cannot open stays closed, and one taken off closes", async ({
  page,
}) => {
  const f = await open(page);
  await f.locator('[data-id="shut"]').dblclick({ position: { x: 90, y: 20 } });
  await expect(f.locator(".sheet")).toHaveCount(0);
  await thing(f, PLANS).dblclick({ position: { x: 60, y: 40 } });
  await expect(sheet(f, PLANS)).toBeVisible();
  await page.evaluate(() =>
    window.office.apply([{ op: "del", id: "plans" }], "bob"),
  );
  await expect(f.locator(".sheet")).toHaveCount(0);
});

test("the view moved by hand while it opens is left where it is put", async ({
  page,
  browserName,
}) => {
  const f = await open(page);
  await thing(f, PLANS).dblclick({ position: { x: 60, y: 40 } });
  await still(f);
  await page.mouse.move(4, 860);
  // Playwright's WebKit sends no wheel to a frame in a frame.
  if (browserName === "webkit")
    await f
      .locator(".layer")
      .dispatchEvent("wheel", { deltaX: 200, cancelable: true });
  else await page.mouse.wheel(200, 0);
  await expect(
    f.getByRole("button", { name: "Show the whole map" }),
  ).toBeVisible();
  const view = () => f.locator(".layer").getAttribute("style");
  const put = await view();
  await page.keyboard.press("Escape");
  await expect(f.locator(".sheet")).toHaveCount(0);
  await still(f);
  expect(await view()).toBe(put);
});

test.describe("with less motion", () => {
  test.use({ contextOptions: { reducedMotion: "reduce" } });
  test("it is there at once", async ({ page }) => {
    const f = await open(page);
    await thing(f, PLANS).dblclick({ position: { x: 60, y: 40 } });
    const b = (await sheet(f, PLANS).boundingBox())!;
    expect(Math.abs(b.x + b.width / 2 - 700)).toBeLessThan(2);
  });
});

test("in French, in the dark, and on a phone", async ({ page }) => {
  const f = await open(page, { dark: true }, "m1/plans", "fr");
  await f.locator('[data-id="plans"]').dblclick({ position: { x: 60, y: 40 } });
  await still(f);
  await expect(
    f.getByRole("button", { name: "Ouvrir dans Office" }),
  ).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("dark.png") });
  expect(
    (
      await new AxeBuilder({ page: page as never })
        .include(["#ana", ".sheet"])
        .analyze()
    ).violations,
  ).toEqual([]);
  await page.evaluate(() => {
    const frame = document.getElementById("ana")!;
    frame.style.width = "390px";
    frame.style.height = "780px";
  });
  await expect
    .poll(async () => (await f.locator(".sheet").boundingBox())!.width)
    .toBeLessThan(380);
  await page.screenshot({ path: test.info().outputPath("phone.png") });
});

/** 300 notes, and 500 arrows between them. */
const full = () => {
  const all: Record<string, any> = {
    m1: { type: "map", name: "Full", order: 1 },
  };
  for (let i = 0; i < 300; i++)
    all[`p${i}`] = {
      type: "note",
      map: "m1",
      text: `Note ${i}`,
      color: "blue",
      x: (i % 20) * 270,
      y: Math.floor(i / 20) * 180,
      w: 240,
      h: 120,
    };
  for (let i = 0; i < 500; i++)
    all[`a${i}`] = {
      type: "arrow",
      map: "m1",
      from: `p${i % 300}`,
      to: `p${(i * 7 + 1) % 300}`,
      label: "",
    };
  return all;
};
async function slow(page: Page, browserName: string) {
  if (browserName !== "chromium") return;
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Emulation.setCPUThrottlingRate", { rate: 4 });
}
/** The frames of what a key starts, until this is still again. */
async function smooth(page: Page, key: string, moving: string, name: string) {
  const times = (await inner(page)).evaluate(async (moving) => {
    const out: number[] = [];
    const style = () => document.querySelector(moving)!.getAttribute("style");
    const was = style();
    while (style() === was)
      await new Promise((go) => requestAnimationFrame(go));
    let last = performance.now();
    for (let same = 0, at = style(); same < 3;) {
      await new Promise((go) => requestAnimationFrame(go));
      out.push(performance.now() - last);
      last = performance.now();
      const now = style();
      same = now === at ? same + 1 : 0;
      at = now;
    }
    return out.sort((a, b) => a - b);
  }, moving);
  await page.keyboard.press(key);
  const all = await times;
  const middle = all[Math.floor(all.length / 2)]!;
  console.log(name, "ms a frame", middle, "worst", all.at(-1));
  expect(middle).toBeLessThan(50);
}

test("on a full map, it opens and travels smoothly on a slow computer", async ({
  page,
  browserName,
}) => {
  await slow(page, browserName);
  const f = await open(page, { elements: full() });
  await f.locator('[data-id="p150"]').focus();
  await page.keyboard.press("Enter");
  await smooth(page, "Enter", ".layer", `${browserName} opening`);
  await smooth(page, "ArrowRight", ".layer", `${browserName} travelling`);
});

test("all of a full map folds into one box and out of it smoothly on a slow computer", async ({
  page,
  browserName,
}) => {
  await slow(page, browserName);
  const all = full();
  delete all.p299;
  all.g = {
    type: "group",
    map: "m1",
    title: "All",
    x: -60,
    y: -60,
    w: 5500,
    h: 2800,
  };
  const f = await open(page, { elements: all });
  await f.locator('[data-id="g"]').focus();
  await page.keyboard.press("Enter");
  await smooth(page, "Enter", ".group", `${browserName} folding`);
  await expect(f.locator(".thing")).toHaveCount(1);
  await smooth(page, "Enter", ".group", `${browserName} unfolding`);
  await expect(f.locator('[data-id="p150"]')).toBeVisible();
});

test("half of a full map folds, and the other half comes closer, smoothly on a slow computer", async ({
  page,
  browserName,
}) => {
  await slow(page, browserName);
  const all = full();
  delete all.p299;
  all.g = {
    ...{ type: "group", map: "m1", title: "Half" },
    ...{ x: -15, y: -60, w: 2690, h: 2800 },
  };
  const f = await open(page, { elements: all });
  await f.locator('[data-id="g"]').focus();
  await page.keyboard.press("Enter");
  await smooth(page, "Enter", ".group", `${browserName} closing`);
  await expect(f.locator('[data-id="p0"]')).toHaveCount(0);
  await smooth(page, "Enter", ".group", `${browserName} opening up`);
});
