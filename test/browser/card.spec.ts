import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";

/** Map, opened by the button of a card. */
const WRITE = { id: uuid(901), title: "Write the pricing page" };
const LEGAL = { id: uuid(902), title: "Check the terms with Legal" };
const LOOSE = { id: uuid(903), title: "Order badges" };
const all = () => ({
  docs: docs(),
  cards: [...cards(), LOOSE],
  elements: {
    ...elements(),
    twice: {
      ...{ type: "card", map: "m2", ref: LEGAL.id, x: 0, y: 0, w: 240 },
    },
  },
});
const name = (f: FrameLocator) => f.locator(".top h1");
const thing = (f: FrameLocator, title: string) =>
  f.getByRole("group", { name: `Card: ${title}` });
const last = (page: Page) =>
  page.evaluate(() =>
    window.office.calls.filter((c) => c.method === "navigate").at(-1)!,
  );

for (const width of [1280, 390]) {
  test.describe(`at ${width}`, () => {
    test.use({ viewport: { width, height: 844 } });

    test("a card on one map opens it, chosen and in view", async ({ page }) => {
      const { ana } = await openOffice(
        page,
        [{ id: "ana", card: WRITE }],
        all(),
      );
      await expect(name(ana!)).toHaveText("Pricing relaunch");
      await expect(thing(ana!, WRITE.title)).toBeInViewport();
      // Back returns to the card.
      expect((await last(page)).params).toMatchObject({
        path: "m1/write",
        replace: true,
      });
    });

    test("a card on two maps: one chooses, by the keyboard", async ({
      page,
    }) => {
      const { ana } = await openOffice(
        page,
        [{ id: "ana", path: "m1" }],
        all(),
      );
      await expect(name(ana!)).toHaveText("Pricing relaunch");
      await page.evaluate((c) => window.office.goTo("ana", "", c), LEGAL);
      const ask = ana!.getByRole("dialog", { name: /is on several maps/ });
      await expect(ask.getByRole("listitem")).toHaveCount(2);
      const found = await new AxeBuilder({ page: page as never }).analyze();
      expect(
        found.violations.filter((v) =>
          v.nodes.some((n) => n.target.length > 2),
        ),
      ).toEqual([]);
      await expect(ask.getByRole("textbox")).toBeFocused();
      await page.keyboard.type("onb");
      await expect(ask.getByRole("button", { name: /Make/ })).toHaveCount(0);
      await page.keyboard.press("Enter");
      await expect(name(ana!)).toHaveText("Onboarding");
      await expect(thing(ana!, LEGAL.title)).toBeInViewport();
    });

    test("a card on no map is added to the one that is picked, or to a new one", async ({
      page,
    }) => {
      const { ana } = await openOffice(
        page,
        [{ id: "ana", card: LOOSE }],
        all(),
      );
      const ask = ana!.getByRole("dialog", {
        name: /“Order badges” is on no map/,
      });
      const before = await page.evaluate(
        () => Object.keys(window.office.elements).length,
      );
      await expect(ask.getByRole("listitem")).toHaveCount(2);
      // Nothing is on a map until the person asks.
      expect(before).toBe(Object.keys(all().elements).length);
      await ask.getByRole("button", { name: /Onboarding/ }).click();
      await expect(name(ana!)).toHaveText("Onboarding");
      await expect(thing(ana!, LOOSE.title)).toBeInViewport();

      await page.evaluate((c) => window.office.goTo("ana", "", c), {
        ...WRITE,
        id: uuid(904),
        title: "New one",
      });
      await page.keyboard.type("Trade fair");
      await page.keyboard.press("Enter");
      await expect(name(ana!)).toHaveText("Trade fair");
      await expect
        .poll(() =>
          page.evaluate(
            (ref) =>
              Object.values(window.office.elements).filter((e) => e.ref === ref)
                .length,
            uuid(904),
          ),
        )
        .toBe(1);
    });
  });
}

test("who may only look is told that a card is on no map", async ({ page }) => {
  const { ana } = await openOffice(page, [{ id: "ana", card: LOOSE }], {
    ...all(),
    canEdit: false,
  });
  await expect(ana!.getByText("is on no map. Somebody who may")).toBeVisible();
  await expect(ana!.getByRole("dialog")).toHaveCount(0);
});
