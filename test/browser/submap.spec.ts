import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { inner, openOffice } from "./office";
import { cards, docs, elements } from "./sample";
import { still } from "./still";

/** "Pricing relaunch" shows "Onboarding", which shows it back. */
const both = () => {
  const all: ReturnType<typeof elements> = {
    ...elements(),
    sub: { type: "submap", map: "m1", ref: "m2", x: 1400, y: 60, w: 300 },
    o1: {
      ...{ type: "group", map: "m2", x: 0, y: 0, w: 700, h: 400 },
      ...{ title: "First week", color: "green" },
    },
    o2: {
      ...{ type: "note", map: "m2", x: 40, y: 80, w: 232, h: 148 },
      ...{ text: "Welcome call", color: "yellow" },
    },
    up: { type: "submap", map: "m2", ref: "m1", x: 800, y: 60, w: 300 },
  };
  return all;
};
const open = async (page: Page, path = "m1", more = {}) => {
  await openOffice(page, [{ id: "ana", path }], {
    elements: both(),
    docs: docs(),
    cards: cards(),
    ...more,
  });
  const f = page.frameLocator("#ana").frameLocator("iframe");
  await expect(f.locator(".top h1")).toBeVisible();
  if (!path.endsWith("outline")) await still(f);
  return f;
};
const card = (f: FrameLocator, id = "sub") => f.locator(`[data-id="${id}"]`);
const view = (f: FrameLocator) => f.locator(".layer").getAttribute("style");
const name = (f: FrameLocator) => f.locator(".top h1");
const change = (page: Page, op: object) =>
  page.evaluate((op) => window.office.apply([op as never], "x"), op);

test("a map on a map says its name and what it holds, as they are now", async ({
  page,
}) => {
  const f = await open(page);
  await expect(card(f)).toHaveAccessibleName("Map: Onboarding");
  await expect(card(f)).toContainText("1 group, 2 things");
  await expect(card(f).locator("svg.map-picture .c-green")).toHaveCount(1);
  await change(page, { op: "patch", id: "m2", fields: { name: "First days" } });
  await change(page, { op: "del", id: "o2" });
  await expect(card(f)).toContainText("First days");
  await expect(card(f)).toContainText("1 group, 1 thing");
});

test("a double-click goes into it, and its first name back to the same view", async ({
  page,
}) => {
  const f = await open(page);
  await page.mouse.move(400, 400);
  await page.keyboard.down("Control");
  await page.mouse.wheel(0, 30);
  await page.keyboard.up("Control");
  await still(f);
  const was = await view(f);
  await card(f).dblclick();
  await expect(name(f)).toHaveText("Onboarding");
  await still(f);
  await expect(f.locator('[data-id="o1"]')).toBeInViewport({ ratio: 1 });
  const back = f.getByRole("button", { name: "Back to Pricing relaunch" });
  await expect(back).toBeFocused();
  await back.click();
  await expect(name(f)).toHaveText("Pricing relaunch");
  await still(f);
  const numbers = (s: string | null) => s!.match(/-?[\d.]+/g)!.map(Number);
  const [a, b] = [numbers(was), numbers(await view(f))];
  a.forEach((n, i) => expect(b[i]).toBeCloseTo(n, 1));
  await expect(card(f)).toBeFocused();
  await expect(back).toHaveCount(0);
});

test("the picture is where the map will be, so nothing jumps", async ({
  page,
}) => {
  const f = await open(page);
  const area = () => card(f).locator(".area").boundingBox();
  await page.evaluate(() => {
    const w = window as never as { last: unknown };
    w.last = null;
  });
  const frame = await inner(page);
  await frame.evaluate(() => {
    const w = window as never as { last: DOMRect | null };
    const look = () => {
      const el = document.querySelector('[data-id="sub"] .area');
      if (el) w.last = el.getBoundingClientRect();
      requestAnimationFrame(look);
    };
    look();
  });
  expect((await area())!.width).toBeLessThan(200);
  await card(f).dblclick();
  await expect(name(f)).toHaveText("Onboarding");
  const now = (await f.locator('[data-id="o1"]').boundingBox())!;
  const last = await frame.evaluate(
    () => (window as never as { last: DOMRect }).last,
  );
  expect(Math.abs(last.x - now.x)).toBeLessThan(80);
  expect(Math.abs(last.width - now.width)).toBeLessThan(120);
});

test("by keyboard, Enter goes in; the browser's Back comes out", async ({
  page,
}) => {
  const f = await open(page);
  await card(f).focus();
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await expect(name(f)).toHaveText("Onboarding");
  await page.evaluate(() => window.office.goTo("ana", "m1/sub"));
  await expect(name(f)).toHaveText("Pricing relaunch");
  await expect(card(f)).toBeFocused();
  await page.evaluate(() => window.office.goTo("ana", "m2"));
  await expect(
    f.getByRole("button", { name: "Back to Pricing relaunch" }),
  ).toBeVisible();
});

test("two maps that show each other make no endless trail", async ({
  page,
}) => {
  const f = await open(page);
  await card(f).dblclick();
  await expect(name(f)).toHaveText("Onboarding");
  await still(f);
  await card(f, "up").dblclick();
  await expect(name(f)).toHaveText("Pricing relaunch");
  await expect(f.locator(".trail")).toHaveCount(0);
});

test("another map chosen in the menu is no way back", async ({ page }) => {
  const f = await open(page);
  await card(f).dblclick();
  await expect(name(f)).toHaveText("Onboarding");
  await name(f).click();
  await f.getByRole("menuitemradio", { name: "Pricing relaunch" }).click();
  await expect(name(f)).toHaveText("Pricing relaunch");
  await expect(f.locator(".trail")).toHaveCount(0);
});

test("Add, then Map: one there is, or a new one that one Undo takes back", async ({
  page,
}) => {
  const all = both();
  delete all.sub;
  const f = await open(page, "m1", { elements: all });
  const add = async () => {
    await f.getByRole("button", { name: "Add", exact: true }).click();
    await f.getByRole("menuitem", { name: /^Map/ }).click();
  };
  await add();
  const box = f.getByRole("dialog", { name: "Add a map" });
  await expect(box.getByRole("listitem")).toHaveCount(1);
  await box.getByRole("button", { name: /Onboarding/ }).click();
  await expect(f.locator(".thing.submap")).toHaveCount(1);

  await add();
  await expect(box.getByRole("button", { name: /Onboarding/ })).toBeDisabled();
  await box.getByRole("textbox").fill("x".repeat(81));
  await page.keyboard.press("Enter");
  await expect(box.getByRole("alert")).toContainText("81");
  await box.getByRole("textbox").fill("Security");
  await box.getByRole("button", { name: "Make “Security”" }).click();
  await expect(f.locator(".thing.submap")).toHaveCount(2);
  await expect(f.locator(".thing.selected")).toContainText("Security");
  await expect(f.locator(".thing.selected")).toContainText("Empty");
  await f.getByRole("button", { name: "Undo" }).click();
  await expect(f.locator(".thing.submap")).toHaveCount(1);
  expect(
    await page.evaluate(
      () =>
        Object.values(window.office.elements).filter((e) => e.type === "map")
          .length,
    ),
  ).toBe(2);
});

test("a link pulled into an empty space may end at a map", async ({ page }) => {
  const all = both();
  delete all.sub;
  const f = await open(page, "m1", { elements: all });
  await card(f, "n2").click();
  await f.locator('[data-dot="right"]').click();
  await f.getByRole("menuitem", { name: /^Map/ }).click();
  await f.getByRole("button", { name: /Onboarding/ }).click();
  await expect(f.locator(".thing.submap")).toHaveCount(1);
  await expect(
    f.getByRole("button", {
      name: /^Arrow from Open question.* to Onboarding/,
    }),
  ).toHaveCount(1);
});

test("a map that was deleted says so, and can be taken off", async ({
  page,
}) => {
  const f = await open(page);
  await change(page, { op: "del", id: "m2" });
  await expect(card(f)).toContainText("A map that was deleted");
  await card(f).dblclick();
  await expect(name(f)).toHaveText("Pricing relaunch");
  await card(f).getByRole("button", { name: "Take off the map" }).click();
  await expect(card(f)).toHaveCount(0);
});

test("wider, its picture is larger, and it keeps its shape", async ({
  page,
}) => {
  const f = await open(page);
  await card(f).focus();
  const was = (await card(f).boundingBox())!;
  for (let i = 0; i < 4; i++) await page.keyboard.press("Alt+Shift+ArrowRight");
  await still(f);
  const during = (await card(f).boundingBox())!;
  expect(during.height).toBeGreaterThan(was.height);
  await expect
    .poll(() => page.evaluate(() => window.office.elements.sub!.w))
    .toBe(460);
  const after = (await card(f).boundingBox())!;
  expect(after.height).toBeCloseTo(during.height, 0);
});

test("in the outline, it opens the outline of that map, and back", async ({
  page,
}) => {
  const f = await open(page, "m1/outline");
  await f.getByRole("button", { name: /Onboarding 1 group, 2 things/ }).click();
  await expect(name(f)).toHaveText("Onboarding");
  await expect(
    f.getByRole("button", { name: /Welcome call/ }).first(),
  ).toBeVisible();
  await f.getByRole("button", { name: "Back to Pricing relaunch" }).click();
  await expect(name(f)).toHaveText("Pricing relaunch");
  await expect(f.locator(".rows")).toBeVisible();
});

const put = (page: Page, id: string, element: object) =>
  change(page, { op: "put", id, element });
const bar = (f: FrameLocator) => f.getByRole("toolbar", { name: "Present" });
async function tell(page: Page, f: FrameLocator) {
  await put(page, "st", {
    ...{ type: "story", map: "m1", name: "The offer" },
    steps: ["n1", "sub", "n2"],
  });
  await f.getByRole("button", { name: "Present" }).click();
  await f.getByRole("menuitem", { name: /The offer/ }).click();
  await expect(bar(f)).toContainText("1 of 3");
  await page.keyboard.press("ArrowRight");
  await expect(bar(f)).toContainText("2 of 3");
}

test("a story goes into a map with Enter, and on after it", async ({
  page,
}) => {
  const f = await open(page);
  await tell(page, f);
  await expect(f.getByRole("button", { name: "Go in" })).toBeVisible();
  await page.keyboard.press("Enter");
  await expect(bar(f).locator(".said")).toHaveText("Onboarding");
  await expect(bar(f)).toContainText("Step 1");
  await expect
    .poll(async () => {
      await page.keyboard.press("ArrowRight");
      return bar(f).locator(".said").textContent();
    })
    .toBe("The offer");
  await expect(bar(f)).toContainText("3 of 3");
  await expect(f.getByRole("button", { name: "Go in" })).toHaveCount(0);
  await page.keyboard.press("ArrowLeft");
  await expect(bar(f)).toContainText("2 of 3");
});

test("a story passes by a map, and comes out of one to where it was", async ({
  page,
}) => {
  const f = await open(page);
  await tell(page, f);
  await page.keyboard.press("ArrowRight");
  await expect(bar(f)).toContainText("3 of 3");
  await page.keyboard.press("ArrowLeft");
  await f.getByRole("button", { name: "Go in" }).click();
  await expect(bar(f).locator(".said")).toHaveText("Onboarding");
  await f.getByRole("button", { name: "Back to Pricing relaunch" }).click();
  await expect(bar(f)).toContainText("2 of 3");
  await page.keyboard.press("Enter");
  await expect(bar(f).locator(".said")).toHaveText("Onboarding");
  await page.keyboard.press("Backspace");
  await expect(bar(f)).toContainText("2 of 3");
});

test("Escape ends the story on the map one is on, and the way back stays", async ({
  page,
}) => {
  const f = await open(page);
  await tell(page, f);
  await page.keyboard.press("Enter");
  await expect(bar(f).locator(".said")).toHaveText("Onboarding");
  await page.keyboard.press("Escape");
  await expect(bar(f)).toHaveCount(0);
  await expect(name(f)).toHaveText("Onboarding");
  await f.getByRole("button", { name: "Back to Pricing relaunch" }).click();
  await expect(name(f)).toHaveText("Pricing relaunch");
  await expect(bar(f)).toHaveCount(0);
  await still(f);
  await expect(card(f, "g1")).toBeInViewport({ ratio: 1 });
});

test("a story goes two maps deep, and out again", async ({ page }) => {
  const all = both();
  all.m3 = { type: "map", name: "Welcome kit", order: 3 };
  all.k = { ...all.o2!, map: "m3" };
  all.up = { ...all.up!, ref: "m3" };
  all.s2 = { type: "story", map: "m2", name: "Kit first", steps: ["up", "o2"] };
  const f = await open(page, "m1", { elements: all });
  await tell(page, f);
  await page.keyboard.press("Enter");
  await expect(bar(f).locator(".said")).toHaveText("Kit first");
  await expect(bar(f)).toContainText("1 of 2");
  await page.keyboard.press("Enter");
  await expect(bar(f).locator(".said")).toHaveText("Welcome kit");
  await expect(bar(f)).toContainText("Step 1");
  await page.keyboard.press("ArrowRight");
  await expect(bar(f).locator(".said")).toHaveText("Kit first");
  await expect(bar(f)).toContainText("2 of 2");
  await page.keyboard.press("ArrowRight");
  await expect(bar(f).locator(".said")).toHaveText("The offer");
  await expect(bar(f)).toContainText("3 of 3");
});

test("a group becomes a map of its own, and one Undo puts it back", async ({
  page,
}) => {
  const f = await open(page);
  const kept = () =>
    page.evaluate(() =>
      JSON.stringify(Object.entries(window.office.elements).sort()),
    );
  const was = await kept();
  await card(f, "g2").locator(".head").click();
  await f.locator(".bar").getByRole("button", { name: "More" }).click();
  await f.getByRole("menuitem", { name: /Make it a map/ }).click();
  const made = f.locator(".thing.submap.selected");
  await expect(made).toContainText("What we decided");
  await expect(made).toContainText("3 things");
  await expect(card(f, "plans")).toHaveCount(0);
  await expect(
    f.getByRole("button", {
      name: /^Arrow from A yearly.* to What we decided: led to/,
    }),
  ).toHaveCount(1);
  await f.getByRole("button", { name: "Undo", exact: true }).first().click();
  await expect(card(f, "plans")).toHaveCount(1);
  await expect.poll(kept).toBe(was);
});

test("a map says where it is shown, and so does its deletion", async ({
  page,
}) => {
  const f = await open(page, "m2");
  await name(f).click();
  await f
    .getByRole("group", { name: "Shown on" })
    .getByRole("menuitem", { name: "Pricing relaunch" })
    .click();
  await expect(name(f)).toHaveText("Pricing relaunch");
  await expect(card(f)).toHaveClass(/selected/);
  await name(f).click();
  await f.getByRole("menuitemradio", { name: "Onboarding" }).click();
  await f.locator(".top").getByRole("button", { name: "More" }).click();
  await f.getByRole("menuitem", { name: "Delete the map" }).click();
  await expect(f.getByRole("dialog")).toContainText("shown on 1 other map,");
});

test("on a phone, one touch goes back", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 780 });
  const f = await open(page, "m1/sub");
  await card(f).dblclick();
  await expect(name(f)).toHaveText("Onboarding");
  const back = f.getByRole("button", { name: "Back to Pricing relaunch" });
  const at = (await back.boundingBox())!;
  expect(at.width).toBeGreaterThanOrEqual(40);
  expect((await name(f).boundingBox())!.x).toBeGreaterThan(at.x + at.width - 1);
  await back.click();
  await expect(name(f)).toHaveText("Pricing relaunch");
});

test("a map with several stories asks which one to tell, on the way in", async ({
  page,
}) => {
  const all = both();
  const story = (name: string, steps: string[]) => ({
    ...{ type: "story", map: "m2", name, steps },
  });
  all.s1 = story("A first look", ["o1", "o2"]);
  all.s2 = story("Only the call", ["o2"]);
  all.s3 = story("Nothing left", ["gone"]);
  const f = await open(page, "m1", { elements: all });
  await tell(page, f);
  const asks = f.getByRole("dialog", { name: "What to tell of “Onboarding”" });
  await page.keyboard.press("Enter");
  await expect(asks.getByRole("listitem")).toHaveText([
    /A first look/,
    /Only the call/,
    /Follow the arrows/,
  ]);
  await expect(
    asks.getByRole("button", { name: /A first look/ }),
  ).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(asks).toHaveCount(0);
  await expect(bar(f)).toContainText("2 of 3");

  await f.getByRole("button", { name: "Go in" }).click();
  await asks.getByRole("button", { name: /Only the call/ }).click();
  await expect(bar(f).locator(".said")).toHaveText("Only the call");
  await expect(bar(f)).toContainText("1 of 1");
  await page.keyboard.press("Backspace");
  await expect(bar(f)).toContainText("2 of 3");

  await card(f).dblclick();
  await asks.getByRole("button", { name: "Follow the arrows" }).click();
  await expect(bar(f).locator(".said")).toHaveText("Onboarding");
  await page.keyboard.press("Backspace");
  await expect(bar(f)).toContainText("2 of 3");

  // Chosen by keyboard, it is told to its end, then the first one goes on.
  await page.keyboard.press("Enter");
  await expect(
    asks.getByRole("button", { name: /A first look/ }),
  ).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(bar(f)).toContainText("1 of 2");
  await page.keyboard.press("ArrowRight");
  await expect(bar(f)).toContainText("2 of 2");
  await page.keyboard.press("ArrowRight");
  await expect(bar(f)).toContainText("3 of 3");
});

test("outside a presentation, going into it asks nothing", async ({ page }) => {
  const all = both();
  for (const id of ["s1", "s2"])
    all[id] = { type: "story", map: "m2", name: id, steps: ["o2"] };
  const f = await open(page, "m1", { elements: all });
  await card(f).dblclick();
  await expect(name(f)).toHaveText("Onboarding");
});
