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
  expect(small.width).toBeLessThan(place.width * 0.6);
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
  await expect.poll(async () => (await stored(page, "g2"))!.folded).toBeFalsy();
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
  await expect(f.getByTitle("3 éléments", { exact: true })).toBeVisible();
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

test.describe("three groups side by side", () => {
  const IDS = ["ga", "gb", "gc"];
  const row = (folded: boolean) => {
    const all: Record<string, any> = { m1: elements().m1 };
    IDS.forEach((id, i) => {
      const x = i * 659;
      all[id] = {
        ...{ type: "group", map: "m1", x, y: 0, w: 607, h: 843, folded },
        title: ["What is lost", "A day", "And you?"][i],
      };
      for (let n = 0; n < 6; n++)
        all[`${id}${n}`] = {
          ...{ type: "note", map: "m1", w: 180, h: 145, text: `${id} ${n}` },
          x: x + 21 + (n % 3) * 192,
          y: 50 + Math.floor(n / 3) * 157,
          color: (["pink", "blue", "green"] as const)[i],
        };
    });
    const arrow = (from: string, to: string, label = "") => ({
      ...{ type: "arrow", map: "m1", from, to, label },
    });
    all.x1 = arrow("ga2", "gb0", "What if");
    all.x2 = arrow("gb1", "gc0");
    all.x3 = arrow("gb2", "gc1");
    return all;
  };
  const at = async (f: FrameLocator, id: string) =>
    (await f.locator(`[data-id="${id}"]`).boundingBox())!;
  const right = (b: { x: number; width: number }) => b.x + b.width;

  test("all folded, they are close together with their links and words; one unfolds between the others", async ({
    page,
  }) => {
    const f = await open(page, { elements: row(true) });
    await expect(f.locator(".thing")).toHaveCount(3);
    let [a, b, c] = await Promise.all(IDS.map((id) => at(f, id)));
    const start = a!.x;
    // Hardly smaller than life, to show them all.
    const zoom = a!.width / 360;
    expect(zoom).toBeGreaterThan(0.95);
    expect((b!.x - right(a!)) / zoom).toBeCloseTo(160, 0);
    expect((c!.x - right(b!)) / zoom).toBeCloseTo(160, 0);
    await expect(f.locator(".arrow")).toHaveCount(2);
    const words = f.locator(".label");
    await expect(words).toHaveText(["What if", "2 arrows"]);
    const says = (await words.first().boundingBox())!;
    expect(says.x).toBeGreaterThan(right(a!));
    expect(right(says)).toBeLessThan(b!.x);
    await page.screenshot({ path: test.info().outputPath("row.png") });

    await press(f, "gb");
    await still(f);
    [a, b, c] = await Promise.all(IDS.map((id) => at(f, id)));
    expect(b!.width / a!.width).toBeCloseTo(607 / 360, 1);
    expect(b!.x).toBeGreaterThan(right(a!));
    expect(c!.x).toBeGreaterThan(right(b!));
    await page.screenshot({ path: test.info().outputPath("middle.png") });
    await press(f, "gb");
    await still(f);
    expect((await at(f, "ga")).x).toBeCloseTo(start, 0);
    expect((await at(f, "gb")).width / zoom).toBeCloseTo(360, 0);
    expect(await stored(page, "gc")).toMatchObject({ x: 1318, y: 0 });
  });

  test("the group that folds stays under the pointer", async ({ page }) => {
    const f = await open(page, { elements: row(false) });
    const centre = async (id: string) => {
      const b = await at(f, id);
      return b.x + b.width / 2;
    };
    await press(f, "ga");
    await still(f);
    const was = await centre("gc");
    await press(f, "gc");
    await still(f);
    expect(await centre("gc")).toBeCloseTo(was, 0);
    await press(f, "gb");
    await still(f);
    const [b, c] = [await at(f, "gb"), await at(f, "gc")];
    expect(c.x - right(b)).toBeLessThan(170);
  });

  test("a note dropped between two folded groups stays there, and is in none", async ({
    page,
  }) => {
    const f = await open(page, { elements: row(true) });
    const [a, b] = [await at(f, "ga"), await at(f, "gb")];
    const x = (right(a) + b.x) / 2;
    const y = a.y + 300;
    await f.getByRole("button", { name: "Add a note" }).click();
    await page.mouse.click(x, y);
    await page.keyboard.type("Between");
    await page.keyboard.press("Escape");
    await still(f);
    const note = (await thing(f, "Note: Between").boundingBox())!;
    expect(note.x + note.width / 2).toBeCloseTo(x, 0);
    await expect(f.locator(".folded")).toHaveCount(3);
    expect(right(await at(f, "ga"))).toBeLessThan(note.x);
    expect((await at(f, "gb")).x).toBeGreaterThan(right(note));
    const saved = await page.evaluate(
      () =>
        Object.values(window.office.elements).find(
          (e) => e.text === "Between",
        ) as any,
    );
    expect(saved.x + saved.w / 2).toBeGreaterThan(607);
    expect(saved.x + saved.w / 2).toBeLessThan(659);
    await page.screenshot({ path: test.info().outputPath("between.png") });

    // Dragged, it stays where it is let go.
    const to = { x: note.x + 60, y: note.y + 20 };
    await page.mouse.move(to.x, to.y);
    await page.mouse.down();
    await page.mouse.move(to.x + 20, to.y + 60, { steps: 4 });
    await page.mouse.up();
    await still(f);
    const now = (await thing(f, "Note: Between").boundingBox())!;
    expect(now.x).toBeCloseTo(note.x + 20, -1);
    expect(now.y).toBeCloseTo(note.y + 60, -1);
    await expect(f.locator(".folded")).toHaveCount(3);
  });

  test("what another person moves is seen at its place, whatever each has folded", async ({
    page,
  }) => {
    await page.setViewportSize({ width: 1400, height: 1600 });
    const all = row(false);
    const { ana, bob } = await openOffice(
      page,
      [
        { id: "ana", path: "m1", locale: "en-GB" },
        { id: "bob", path: "m1", locale: "en-GB" },
      ],
      { elements: all },
    );
    await expect(ana!.locator(".thing").first()).toBeVisible();
    await expect(bob!.locator(".thing").first()).toBeVisible();
    await press(ana!, "ga");
    await press(ana!, "gb");
    await still(ana!);
    const inGroup = async (f: FrameLocator) => {
      const [g, n] = [await at(f, "gc"), await at(f, "gc4")];
      return [(n.x - g.x) / g.width, (n.y - g.y) / g.height];
    };
    const b = await at(ana!, "gc4");
    await page.mouse.move(b.x + 20, b.y + b.height / 2);
    await page.mouse.down();
    await page.mouse.move(b.x + 30, b.y + b.height / 2 + 60, { steps: 5 });
    await expect(bob!.locator(".pointer")).toHaveCount(1);
    const near = async () => {
      const [mine, theirs] = [await inGroup(ana!), await inGroup(bob!)];
      return Math.max(
        Math.abs(mine[0]! - theirs[0]!),
        Math.abs(mine[1]! - theirs[1]!),
      );
    };
    await expect.poll(near).toBeLessThan(0.02);
    // It glides to its place.
    await expect
      .poll(async () => {
        const tip = (await bob!.locator(".pointer svg").boundingBox())!;
        const note = await at(bob!, "gc4");
        return tip.x + 4 > note.x && tip.x < right(note);
      })
      .toBe(true);
    await page.mouse.up();
    await expect.poll(near).toBeLessThan(0.02);
  });
});

test("a folded group is read from its whole map: a large name, and a dot for each thing in it", async ({
  page,
}) => {
  const all = elements();
  const none = { type: "group", map: "m1", x: 0, y: 2000, w: 400, h: 300 };
  const f = await open(page, {
    elements: folded("g2", {
      ...all,
      none: { ...none, title: "Later", folded: true },
    }),
  });
  const g = f.locator('[data-id="g2"]');
  await expect(g.locator(".head")).toHaveCSS("font-size", "36px");
  await expect(g.locator(".holds")).toBeVisible();
  await expect(g).toHaveAttribute("title", "3 things");
  await expect(g).not.toContainText("things");
  const empty = f.locator('[data-id="none"]');
  await expect(empty).toContainText("Nothing in it");
  await expect(empty.locator(".holds")).toHaveCount(0);
});
