import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { openOffice } from "./office";
import { cards, docs, elements } from "./sample";
import { still } from "./still";

type El = Record<string, unknown> & { id: string };
const all = () => ({ docs: docs(), cards: cards(), elements: elements() });
const arrows = (page: Page) =>
  page.evaluate(
    () =>
      Object.entries(window.office.elements)
        .filter(([, e]) => e.type === "arrow")
        .map(([id, e]) => ({ id, ...e })) as unknown,
  ) as Promise<El[]>;
const made = async (page: Page) =>
  (await arrows(page)).filter((a) => !/^a\d$/.test(a.id));
const thing = (f: FrameLocator, name: string) => f.getByRole("group", { name });
const BILL = "Page: Billing rules today";
const PLANS = "Page: Decision: three plans";

const cornerOf = async (page: Page) =>
  (await page.locator("#ana").boundingBox())!;

async function open(page: Page, path = "m1") {
  await page.setViewportSize({ width: 1400, height: 1000 });
  const { ana } = await openOffice(page, [{ id: "ana", path }], all());
  await expect(thing(ana!, BILL)).toBeVisible();
  return ana!;
}
/** Points at a thing, and takes the dot of one of its sides. */
async function grab(page: Page, f: FrameLocator, name: string, side: string) {
  await thing(f, name).hover({ position: { x: 60, y: 40 } });
  const b = (await f.locator(`[data-dot="${side}"]`).boundingBox())!;
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 3 });
  await expect(f.locator(`[data-dot="${side}"]`)).toBeVisible();
  await page.mouse.down();
}
async function to(page: Page, f: FrameLocator, name: string) {
  const b = (await thing(f, name).boundingBox())!;
  await page.mouse.move(b.x + b.width / 3, b.y + b.height / 2, { steps: 6 });
}

test("a line pulled from a dot to a thing links them, and nobody has to name it", async ({
  page,
}) => {
  const f = await open(page);
  await expect(f.locator(".dot")).toHaveCount(0);
  await grab(page, f, BILL, "right");
  await to(page, f, PLANS);
  await expect(thing(f, PLANS)).toHaveClass(/target/);
  await page.screenshot({ path: test.info().outputPath("pull.png") });
  await page.mouse.up();
  await expect
    .poll(() => made(page))
    .toMatchObject([{ from: "bill", to: "plans", label: "" }]);
  await expect(f.getByLabel("What it says")).toBeVisible();
  await expect(f.getByLabel("What it says")).not.toBeFocused();

  // Another from the same dot, though the arrow just made starts there.
  await grab(page, f, BILL, "right");
  await to(page, f, "Card: Check the terms with Legal");
  await page.mouse.up();
  await expect
    .poll(async () => (await made(page)).map((a) => a.to).sort())
    .toEqual(["legal", "plans"]);

  // The same again is the arrow there is.
  await grab(page, f, BILL, "right");
  await to(page, f, PLANS);
  await page.mouse.up();
  await expect(f.locator(".arrow.selected")).toHaveCount(1);
  expect(await made(page)).toHaveLength(2);
});

test("Escape, or the thing it left, gives it up", async ({ page }) => {
  const f = await open(page);
  await grab(page, f, BILL, "right");
  await to(page, f, PLANS);
  await page.keyboard.press("Escape");
  await expect(f.locator(".draft")).toHaveCount(0);
  await page.mouse.up();
  await grab(page, f, BILL, "right");
  await to(page, f, PLANS);
  await to(page, f, BILL);
  await page.mouse.up();
  await expect(f.locator(".draft")).toHaveCount(0);
  await expect(f.getByRole("menu")).toHaveCount(0);
  expect(await made(page)).toEqual([]);
});

test("on an empty place it asks what to add: a note, a new page, existing ones, each linked", async ({
  page,
}) => {
  const f = await open(page);
  const drop = async () => {
    await grab(page, f, BILL, "bottom");
    const b = (await thing(f, BILL).boundingBox())!;
    await page.mouse.move(b.x + 40, b.y + b.height + 90, { steps: 6 });
    await page.mouse.up();
  };
  await drop();
  const menu = f.getByRole("menu", { name: "Add and link" });
  await expect(menu.getByRole("menuitem")).toHaveCount(4);
  await expect(f.locator(".draft")).toHaveCount(1);
  const [from, shown] = [
    (await thing(f, BILL).boundingBox())!,
    (await menu.boundingBox())!,
  ];
  expect(
    shown.y >= from.y + from.height || shown.x >= from.x + from.width,
  ).toBe(true);
  await page.screenshot({ path: test.info().outputPath("menu.png") });
  await page.keyboard.press("Escape");
  await expect(menu).toHaveCount(0);
  await expect(f.locator(".draft")).toHaveCount(0);
  expect(await made(page)).toEqual([]);

  await drop();
  await menu.getByRole("menuitem", { name: "Note", exact: true }).click();
  await page.keyboard.type("Ask Finance");
  await page.keyboard.press("Escape");
  await expect(thing(f, "Note: Ask Finance")).toBeVisible();
  await expect.poll(() => made(page)).toMatchObject([{ from: "bill" }]);
  // The note and its arrow are one change.
  await page.keyboard.press("ControlOrMeta+z");
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => made(page)).toEqual([]);
  await expect(thing(f, "Note: Ask Finance")).toHaveCount(0);

  // A dot only pressed asks the same, on its side.
  await f.getByRole("button", { name: "Show the whole map" }).click();
  await grab(page, f, PLANS, "bottom");
  await page.mouse.up();
  await menu.getByRole("menuitem", { name: "New page" }).click();
  const page1 = thing(f, "Page: Written in Office");
  await expect(page1).toHaveAttribute("aria-current", "true");
  await expect.poll(() => made(page)).toMatchObject([{ from: "plans" }]);
  const [above, below] = [
    (await thing(f, PLANS).boundingBox())!,
    (await page1.boundingBox())!,
  ];
  expect(below.y).toBeGreaterThan(above.y + above.height);

  await grab(page, f, BILL, "left");
  await page.mouse.up();
  await menu.getByRole("menuitem", { name: "Existing page or card" }).click();
  const add = f.getByRole("dialog");
  await add.getByRole("textbox").fill("roadmap");
  await add.getByRole("checkbox", { name: /Roadmap/ }).check();
  await add.getByRole("button", { name: /^Add/ }).click();
  await expect(thing(f, "Page: Roadmap, first quarter")).toBeVisible();
  await expect
    .poll(async () => (await made(page)).map((a) => a.from).sort())
    .toEqual(["bill", "plans"]);

  // From Add in the bar, nothing is linked.
  await f.getByRole("button", { name: "Add", exact: true }).click();
  await f.getByRole("menuitem", { name: "Existing page or card" }).click();
  await add.getByRole("textbox").fill("price list");
  await add.getByRole("checkbox", { name: /Price list/ }).check();
  await add.getByRole("button", { name: /^Add/ }).click();
  await expect(thing(f, "Page: Price list 2026")).toBeVisible();
  expect(await made(page)).toHaveLength(2);
});

test("inside a group, its empty space is one, and its name is the group", async ({
  page,
}) => {
  const f = await open(page);
  const ACME = "Page: Interview notes: Acme";
  const area = (await thing(f, "Group: What we decided").boundingBox())!;
  const own = (await thing(f, "Group: What customers say").boundingBox())!;
  await grab(page, f, ACME, "bottom");
  await page.mouse.move(own.x + own.width - 8, own.y + own.height - 8, {
    steps: 5,
  });
  await page.mouse.up();
  await expect(f.getByRole("menu")).toBeVisible();
  await page.keyboard.press("Escape");
  await grab(page, f, ACME, "bottom");
  await page.mouse.move(area.x + 12, area.y + area.height - 12, { steps: 5 });
  await page.mouse.up();
  await expect.poll(() => made(page)).toMatchObject([{ to: "g2" }]);
});

test("an arrow pointed at is reversed or deleted, named by a double press, and led elsewhere", async ({
  page,
}) => {
  const f = await open(page);
  const a3 = async () => (await arrows(page)).find((a) => a.id === "a3");
  const line = f.locator('[data-arrow="a3"] .line');
  const frame = await cornerOf(page);
  const on = await line.evaluate((el) => {
    const path = el as unknown as SVGPathElement;
    const p = path
      .getPointAtLength(path.getTotalLength() * 0.4)
      .matrixTransform(path.getScreenCTM()!);
    return { x: p.x, y: p.y };
  });
  const inPage = { x: on.x + frame.x, y: on.y + frame.y };
  await page.mouse.move(inPage.x, inPage.y, { steps: 4 });
  const reverse = f.getByRole("button", { name: "Reverse the arrow" });
  await expect(reverse).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("near.png") });
  const b = (await reverse.boundingBox())!;
  await page.mouse.move(b.x + 20, b.y + 20, { steps: 8 });
  await page.mouse.down();
  await page.mouse.up();
  await expect.poll(a3).toMatchObject({ from: "write", to: "plans" });

  await page.mouse.move(inPage.x, inPage.y, { steps: 4 });
  await page.mouse.dblclick(inPage.x, inPage.y);
  await expect(f.getByLabel("What it says")).toBeFocused();
  await page.keyboard.type("comes from");
  await page.keyboard.press("Enter");
  await expect.poll(a3).toMatchObject({ label: "comes from" });

  await page.screenshot({ path: test.info().outputPath("ends.png") });
  const pull = async (x: number, y: number) => {
    const e = (await f.locator('[data-end="from"]').boundingBox())!;
    await page.mouse.move(e.x + e.width / 2, e.y + e.height / 2);
    await page.mouse.down();
    await page.mouse.move(x, y, { steps: 6 });
    await page.mouse.up();
  };
  // On an empty place, it stays as it was.
  const bill = (await thing(f, BILL).boundingBox())!;
  await pull(bill.x - 60, bill.y + 60);
  await expect(f.getByRole("menu")).toHaveCount(0);
  expect(await a3()).toMatchObject({ from: "write", to: "plans" });
  await page.mouse.dblclick(inPage.x, inPage.y);
  await pull(bill.x + 60, bill.y + 60);
  await expect
    .poll(a3)
    .toMatchObject({ from: "bill", to: "plans", label: "comes from" });

  await f.locator('[data-arrow="a4"]').focus();
  await page.keyboard.press("Enter");
  await expect(
    f.getByRole("button", { name: "Reverse the arrow" }),
  ).toBeVisible();
});

test.describe("by touch", () => {
  test.use({ hasTouch: true });
  test("a finger pulls an arrow from the dots of what it selected", async ({
    page,
  }) => {
    const f = await open(page, "m1/bill");
    await expect(f.locator(".dot")).toHaveCount(4);
    await page.screenshot({ path: test.info().outputPath("touch.png") });
    const target = (await thing(f, PLANS).boundingBox())!;
    const frame = await cornerOf(page);
    await f.locator('[data-dot="right"]').evaluate(
      (dot, to) => {
        const r = dot.getBoundingClientRect();
        const canvas = dot.closest(".canvas")!;
        canvas.setPointerCapture = () => {};
        const fire = (type: string, x: number, y: number, on: Element) =>
          on.dispatchEvent(
            new PointerEvent(type, {
              bubbles: true,
              pointerId: 7,
              pointerType: "touch",
              button: 0,
              clientX: x,
              clientY: y,
            }),
          );
        fire("pointerdown", r.x + 10, r.y + 10, dot);
        fire("pointermove", r.x + 40, r.y, canvas);
        fire("pointermove", to.x, to.y, canvas);
        fire("pointerup", to.x, to.y, canvas);
      },
      { x: target.x - frame.x + 50, y: target.y - frame.y + 50 },
    );
    await expect
      .poll(() => made(page))
      .toMatchObject([{ from: "bill", to: "plans" }]);
  });
});

test("an arrow that only crosses a group goes behind it, and is seen on both sides", async ({
  page,
}) => {
  const note = (x: number, y: number) => ({
    type: "note",
    map: "m1",
    x,
    y,
    w: 200,
    h: 120,
    text: "Far",
    color: "blue",
  });
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
    docs: docs(),
    cards: cards(),
    elements: {
      ...elements(),
      west: note(-400, 60),
      east: note(1500, 380),
      far: { type: "arrow", map: "m1", from: "west", to: "east", label: "" },
    },
  });
  const f = ana!;
  const far = f.locator('[data-arrow="far"] .line');
  await expect(far).toBeAttached();
  await still(f);
  await page.screenshot({ path: test.info().outputPath("behind.png") });
  const pressed = (id: string, share: number) =>
    f.locator(`[data-id="${id}"]`).evaluate((group, share) => {
      const line = document.querySelector<SVGPathElement>(
        '[data-arrow="far"] .line',
      )!;
      const b = group.getBoundingClientRect();
      const x = b.x + b.width * share;
      const to = line.getScreenCTM()!;
      // Down this column of the screen, is the arrow anywhere?
      for (let y = 0; y < innerHeight; y++)
        if (
          line.isPointInStroke(new DOMPoint(x, y).matrixTransform(to.inverse()))
        )
          return true;
      return false;
    }, share);
  for (const id of ["g1", "g2"])
    for (const share of [0.1, 0.5, 0.9])
      expect(await pressed(id, share), `${id} at ${share}`).toBe(false);
  for (const [id, share] of [
    ["g1", -0.1],
    ["g1", 1.1],
    ["g2", 1.05],
  ] as const)
    expect(await pressed(id, share), `${id} at ${share}`).toBe(true);
});
