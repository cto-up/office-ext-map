import AxeBuilder from "@axe-core/playwright";
import { expect, test } from "@playwright/test";
import { inner, openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";

const all = () => ({ elements: elements(), docs: docs(), cards: cards() });

test.describe("on a phone", () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true });

  test("the outline does all: open, connect, write, take off, add", async ({
    page,
  }) => {
    const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], all());
    const more = (name: string) =>
      ana!.getByRole("button", { name: `More: ${name}` });
    await expect(
      ana!.getByRole("heading", { name: "What we decided" }),
    ).toBeVisible();
    await expect(ana!.getByText("led to: Decision: three plans")).toBeVisible();
    await ana!.getByRole("button", { name: /^Decision: three plans/ }).tap();
    await expect
      .poll(() =>
        page.evaluate(() =>
          window.office.calls.some((c) => c.method === "openPage"),
        ),
      )
      .toBe(true);
    await more("Why customers leave").tap();
    await ana!.getByRole("menuitem", { name: "Draw an arrow to" }).tap();
    await ana!
      .getByRole("dialog")
      .getByRole("button", { name: "Interview notes: Acme" })
      .tap();
    await expect(
      ana!.getByRole("button", { name: /^Why customers leave/ }),
    ).toContainText("to: Interview notes: Acme");
    await more("What we decided").tap();
    await ana!.getByRole("menuitem", { name: "Write" }).tap();
    await ana!.getByLabel("Name of the group").fill("Decided");
    await ana!.getByRole("button", { name: "Save" }).tap();
    await expect(ana!.getByRole("heading", { name: "Decided" })).toBeVisible();
    await more("Write the pricing page").tap();
    await ana!.getByRole("menuitem", { name: "Take off the map" }).tap();
    await expect(more("Write the pricing page")).toHaveCount(0);
    await ana!.getByRole("button", { name: "Add", exact: true }).tap();
    await ana!
      .getByRole("dialog")
      .getByRole("button", { name: "New page" })
      .tap();
    await expect(
      ana!.getByRole("button", { name: /^Written in Office/ }),
    ).toBeVisible();
  });

  test("the map moves by touch: a finger pans, and moves only what is selected", async ({
    page,
    browserName,
  }) => {
    const { ana } = await openOffice(
      page,
      [{ id: "ana", path: "m1/plans" }],
      all(),
    );
    const plans = ana!.getByRole("group", {
      name: "Page: Decision: three plans",
    });
    await expect(plans).toHaveAttribute("aria-current", "true");
    const drag = (dx: number) =>
      plans.evaluate((el, dx) => {
        const r = el.getBoundingClientRect();
        const canvas = el.closest(".canvas")!;
        canvas.setPointerCapture = () => {};
        const fire = (type: string, x: number, on: Element) =>
          on.dispatchEvent(
            new PointerEvent(type, {
              bubbles: true,
              pointerId: 5,
              pointerType: "touch",
              button: 0,
              clientX: r.x + 40 + x,
              clientY: r.y + 30,
            }),
          );
        fire("pointerdown", 0, el);
        fire("pointermove", dx / 2, canvas);
        fire("pointermove", dx, canvas);
        fire("pointerup", dx, canvas);
      }, dx);
    await drag(60);
    await expect
      .poll(() => page.evaluate(() => (window.office.elements.plans as any).x))
      .toBeGreaterThan(780);
    const was = await page.evaluate(
      () => (window.office.elements.plans as any).x,
    );
    await ana!.getByRole("region").press("Escape");
    await ana!.getByRole("region").tap({ position: { x: 200, y: 40 } });
    await expect(plans).not.toHaveAttribute("aria-current", "true");
    const before = (await plans.boundingBox())!.x;
    await drag(-60);
    expect((await plans.boundingBox())!.x).toBeLessThan(before - 40);
    expect(
      await page.evaluate(() => (window.office.elements.plans as any).x),
    ).toBe(was);
    expect(browserName).toBeTruthy();
  });
});

const PLACES = [
  "",
  "m1",
  "m1/plans",
  "m2",
  "m1/outline",
  "m1/links",
  `m1/links/${uuid(3)}`,
];
for (const width of [390, 1280])
  for (const dark of [false, true])
    test(`nothing sticks out nor fails axe at ${width} px, ${dark ? "dark, in French" : "light"}`, async ({
      page,
    }) => {
      await page.setViewportSize({ width, height: 844 });
      for (const path of PLACES) {
        await openOffice(
          page,
          [{ id: "ana", path, locale: dark ? "fr" : "en" }],
          { ...all(), dark },
        );
        const frame = await inner(page);
        await frame.locator("h1").first().waitFor();
        if (path.includes("links"))
          await frame.locator(".sides, .filters").first().waitFor();
        expect(
          await frame.evaluate(
            () => document.documentElement.scrollWidth - innerWidth,
          ),
          path,
        ).toBeLessThanOrEqual(0);
        const { violations } = await new AxeBuilder({ page: page as never })
          .include("iframe")
          .analyze();
        expect(
          violations.map((v) => [
            path,
            v.id,
            v.nodes[0]!.target,
            v.nodes[0]!.failureSummary,
          ]),
          path,
        ).toEqual([]);
      }
    });
