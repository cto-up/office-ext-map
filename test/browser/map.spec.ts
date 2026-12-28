import { expect, test } from "@playwright/test";
import { openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";

test.use({ viewport: { width: 1280, height: 800 } });
const all = () => ({ elements: elements(), docs: docs(), cards: cards() });
const state = (page: any) => page.evaluate(() => window.office.elements);
const box = async (l: any) => (await l.boundingBox())!;

test("a first map: a new page, two existing things, an arrow, and a page opened; no title of Office is kept", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana" }], {
    docs: docs(),
    cards: cards(),
  });
  await ana!.getByLabel("What is this map about?").fill("Pricing relaunch");
  await ana!.getByRole("button", { name: "Make the map" }).click();
  await expect(
    ana!.getByRole("heading", { name: "Start with a page" }),
  ).toBeVisible();

  await ana!.getByRole("button", { name: "New page" }).click();
  const made = ana!.getByRole("group", { name: "Page: Written in Office" });
  await expect(made).toHaveAttribute("aria-current", "true");
  await expect(
    ana!.getByRole("heading", { name: "Start with a page" }),
  ).toHaveCount(0);

  await ana!.getByRole("button", { name: "Add", exact: true }).click();
  await ana!.getByRole("menuitem", { name: "Existing page or card" }).click();
  const add = ana!.getByRole("dialog");
  await add.getByRole("textbox").fill("pric");
  await add.getByRole("checkbox", { name: "Price list 2026" }).check();
  await add.getByRole("checkbox", { name: "Write the pricing page" }).check();
  await add.getByRole("button", { name: "Add 2" }).click();
  const price = ana!.getByRole("group", { name: "Page: Price list 2026" });
  await expect(price).toHaveAttribute("aria-current", "true");
  await expect(
    ana!.getByRole("group", { name: "Card: Write the pricing page" }),
  ).toHaveAttribute("aria-current", "true");

  await ana!.getByRole("button", { name: "Draw an arrow" }).click();
  await made.click();
  await price.click();
  await ana!.getByLabel("What it says").fill("led to");
  // Somebody else's change does not take away what is being typed.
  await page.evaluate(() =>
    window.office.apply(
      [
        {
          op: "put",
          id: "ben",
          element: { type: "map", name: "Of Ben", order: 9 },
        },
      ],
      "ben",
    ),
  );
  await expect(ana!.getByLabel("What it says")).toHaveValue("led to");
  await ana!.getByLabel("What it says").press("Enter");
  await expect(
    ana!.getByRole("button", {
      name: "Arrow from Written in Office to Price list 2026: led to",
    }),
  ).toBeVisible();

  await price.dblclick();
  await ana!.getByRole("button", { name: "Open in Office" }).click();
  await expect
    .poll(() =>
      page.evaluate(
        () =>
          window.office.calls.find((c) => c.method === "openPage")?.params.id,
      ),
    )
    .toBe(uuid(6));
  await page.keyboard.press("Escape");

  // The next new page starts where this one went.
  await ana!.getByRole("button", { name: "Add", exact: true }).click();
  await ana!.getByRole("menuitem", { name: "New page" }).click();
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.office.calls
          .filter((c) => c.params?.name === "pages.create")
          .map((c) => c.params.args),
      ),
    )
    .toEqual([
      { title: "", markdown: "", notebooks: "shared" },
      {
        title: "",
        markdown: "",
        notebooks: "shared",
        notebookId: "nb-1",
        parentId: "pg-1",
      },
    ]);
  const kept = JSON.stringify(await state(page));
  for (const title of [
    "Written in Office",
    "Price list 2026",
    "Write the pricing page",
    "All prices",
  ])
    expect(kept).not.toContain(title);
});

test("two people: what one moves is seen by the other, and Undo takes back only one's own", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1280, height: 1500 });
  const { ana, ben } = await openOffice(
    page,
    [
      { id: "ana", path: "m1" },
      { id: "ben", path: "m1" },
    ],
    all(),
  );
  const [mine, theirs] = [ana!, ben!].map((f) =>
    f.getByRole("group", { name: "Page: Billing rules today" }),
  );
  const before = await box(theirs);
  const at = await box(mine);
  await page.mouse.move(at.x + 50, at.y + 30);
  await page.mouse.down();
  await page.mouse.move(at.x - 100, at.y + 50, { steps: 5 });
  // Seen while it is still held.
  await expect
    .poll(async () => (await box(theirs)).x)
    .toBeLessThan(before.x - 100);
  await expect(ben!.locator(".pointer", { hasText: "ana" })).toBeVisible();
  await expect(
    ben!.getByRole("list", { name: "On this map now" }),
  ).toContainText("ana");
  expect((await state(page)).bill.x).toBe(312);
  await page.mouse.up();
  await expect.poll(async () => (await state(page)).bill.x).toBeLessThan(200);

  await ben!.getByRole("group", { name: /^Note: Open question/ }).click();
  await ben!
    .getByRole("group", { name: /^Note: Open question/ })
    .press("Delete");
  await expect.poll(async () => (await state(page)).n2).toBeUndefined();
  await expect.poll(async () => (await state(page)).a5).toBeUndefined();
  await ana!.getByRole("button", { name: "Undo" }).click();
  await expect.poll(async () => (await state(page)).bill.x).toBe(312);
  expect((await state(page)).n2).toBeUndefined();
});

test("Add finds by name and by link, says what is closed without a title, and keeps what was typed", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], all());
  await ana!.getByRole("button", { name: "Add", exact: true }).click();
  await ana!.getByRole("menuitem", { name: "Existing page or card" }).click();
  const add = ana!.getByRole("dialog");
  const find = add.getByRole("textbox");
  await find.fill("three plans");
  await expect(add.getByText("On the map")).toBeVisible();
  await expect(add.getByRole("checkbox")).toHaveCount(0);
  for (const n of [5, 77]) {
    await find.fill(`https://acme.404ville.com/kb/p/${uuid(n)}`);
    await expect(
      add.getByText(
        "Not everyone in your team can open this page, or it no longer exists.",
      ),
    ).toBeVisible();
  }
  await expect(add).not.toContainText("Secret");
  await find.fill(`https://acme.404ville.com/kb/p/${uuid(7)}?x=1`);
  await expect(
    add.getByRole("checkbox", { name: "Roadmap, first quarter" }),
  ).toBeVisible();
  await find.fill("https://example.com/a");
  await expect(add.getByRole("alert")).toContainText("not the link of a page");
  await find.fill("Churn in 2027");
  await expect(
    add.getByText(
      "No page or card that everyone in your team can read has this in its title.",
    ),
  ).toBeVisible();
  await expect(find).toHaveValue("Churn in 2027");
  await add.getByRole("button", { name: "New page" }).click();
  await expect(
    ana!.getByRole("group", { name: "Page: Churn in 2027" }),
  ).toBeVisible();
});

test("a page renamed says its new name; one that was closed stays at its place, to take off", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], all());
  const shut = ana!.getByRole("group", {
    name: "Page: A page your team can't open any more",
  });
  await expect(shut).toBeVisible();
  await page.evaluate(() => {
    window.office.docs.find((d) => d.title === "Why customers leave")!.title =
      "Why they stay";
  });
  await ana!.getByRole("button", { name: "More", exact: true }).click();
  await ana!.getByRole("menuitem", { name: "Refresh" }).click();
  await expect(
    ana!.getByRole("group", { name: "Page: Why they stay" }),
  ).toBeVisible();
  await shut.getByRole("button", { name: "Take off the map" }).click();
  await expect(shut).toHaveCount(0);
  await ana!.getByRole("button", { name: "Undo" }).first().click();
  await expect(shut).toBeVisible();
  // Taking off never deletes: nothing but the state was asked to change.
  expect(
    await page.evaluate(
      () => window.office.calls.filter((c) => c.method === "action").length,
    ),
  ).toBe(0);
});

test("a note of 2,001 characters stays open with all of it; 2,000 are kept", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana", path: "m2" }], all());
  await ana!.getByRole("button", { name: "Add a note" }).click();
  await ana!
    .getByRole("region", { name: "Onboarding" })
    .click({ position: { x: 300, y: 250 } });
  const text = ana!.getByRole("textbox", { name: "Note" });
  await text.fill("a".repeat(2001));
  await text.press("Escape");
  await expect(ana!.getByRole("alert")).toContainText(
    "2,000 characters at most, this one has 2,001",
  );
  await expect(text).toHaveValue("a".repeat(2001));
  await text.fill("a".repeat(2000));
  await text.press("Escape");
  await expect(text).toHaveCount(0);
  await expect
    .poll(async () =>
      Object.values(await state(page)).some(
        (e: any) => e.text === "a".repeat(2000),
      ),
    )
    .toBe(true);
});

test("all of it by keyboard", async ({ page }) => {
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], all());
  const plans = ana!.getByRole("group", {
    name: "Page: Decision: three plans",
  });
  await plans.focus();
  for (let i = 0; i < 40; i++) await page.keyboard.press("ArrowRight");
  await expect.poll(async () => (await state(page)).plans.x).toBe(736 + 320);
  // Held down, it is one change.
  expect(
    await page.evaluate(
      () => window.office.calls.filter((c) => c.method === "apply").length,
    ),
  ).toBeLessThan(4);
  await page.keyboard.press("Alt+ArrowRight");
  await expect.poll(async () => (await state(page)).plans.w).toBe(248);
  await page.keyboard.press("ControlOrMeta+z");
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(async () => (await state(page)).plans.x).toBe(736);
  await page.keyboard.press("Enter");
  await expect(plans).toHaveAttribute("aria-current", "true");
  await page.keyboard.press("Enter");
  await expect(
    ana!.getByRole("region", { name: "Page: Decision: three plans" }),
  ).toBeVisible();
  await ana!.getByRole("button", { name: "Open in Office" }).focus();
  await page.keyboard.press("Enter");
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.office.calls.some((c) => c.method === "openPage"),
      ),
    )
    .toBe(true);
  await page.keyboard.press("Escape");
  await expect(plans).toBeFocused();

  await ana!.getByRole("button", { name: "Draw an arrow" }).last().focus();
  await page.keyboard.press("Enter");
  await expect(ana!.getByText("Now select where it points to.")).toBeVisible();
  await ana!.getByRole("group", { name: "Page: Billing rules today" }).focus();
  await page.keyboard.press("Enter");
  await expect(ana!.getByLabel("What it says")).toBeFocused();
  await page.keyboard.type("changes");
  await page.keyboard.press("Enter");
  const arrow = ana!.getByRole("button", {
    name: "Arrow from Decision: three plans to Billing rules today: changes",
  });
  await arrow.focus();
  await page.keyboard.press("Delete");
  await expect(arrow).toHaveCount(0);

  await ana!.getByRole("button", { name: "Add a note" }).focus();
  await page.keyboard.press("Enter");
  await page.keyboard.type("Written by hand");
  await page.keyboard.press("Escape");
  await expect(
    ana!.getByRole("group", { name: "Note: Written by hand" }),
  ).toBeFocused();
});

test("a group is drawn around what is selected, and moves with it", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], all());
  await ana!.getByRole("group", { name: "Page: Billing rules today" }).click();
  await ana!
    .getByRole("group", { name: /^Note: Open question/ })
    .click({ modifiers: ["Shift"] });
  await ana!.getByRole("button", { name: "Add a group" }).last().click();
  await ana!.getByRole("textbox", { name: "Name of the group" }).fill("Later");
  await page.keyboard.press("Enter");
  const group = ana!.getByRole("group", { name: "Group: Later" });
  const at = await box(group);
  await page.mouse.move(at.x + 60, at.y + 14);
  await page.mouse.down();
  await page.mouse.move(at.x + 60, at.y + 90, { steps: 4 });
  await page.mouse.up();
  await expect
    .poll(async () => (await state(page)).bill.y)
    .toBeGreaterThan(540);
  expect((await state(page)).n2.y).toBeGreaterThan(550);
  expect((await state(page)).acme.y).toBe(56);
});

test("the address is of the map and the thing, and a deleted map says so", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana", path: "" }], all());
  await ana!.getByRole("button", { name: /Pricing relaunch/ }).click();
  await ana!
    .getByRole("group", { name: "Page: Decision: three plans" })
    .click();
  await expect
    .poll(() => page.evaluate(() => window.office.paths.ana))
    .toBe("m1/plans");
  await ana!.getByRole("button", { name: "More", exact: true }).first().click();
  await ana!.getByRole("menuitem", { name: "Delete the map" }).click();
  await ana!
    .getByRole("dialog")
    .getByRole("button", { name: "Delete the map" })
    .click();
  await expect(ana!.getByRole("button", { name: /Onboarding/ })).toBeVisible();
  await expect.poll(async () => Object.keys(await state(page))).toEqual(["m2"]);
  await page.evaluate(() => window.office.goTo("ana", "m1"));
  await expect(
    ana!.getByText("This map does not exist any more."),
  ).toBeVisible();
});
