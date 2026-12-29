import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { openOffice } from "./office";
import { still } from "./still";
import { cards, docs, elements } from "./sample";

const TEXT =
  "## Today\n- [ ] One price\n- [our site](https://a.test)\n- `code`\n\n## January\n- Three plans\n\n> said";
const NIGHT = "rgb(30, 43, 67)";
const PAPER = "rgb(250, 250, 248)";
const all = (theme?: string, more: object = {}) => {
  const els = elements() as any;
  if (theme) els.m1.theme = theme;
  return {
    docs: docs(),
    cards: cards(),
    elements: {
      ...els,
      n9: {
        ...{ type: "note", map: "m1", x: 0, y: -400, w: 260, h: 200 },
        ...{ color: "blue", text: TEXT, layout: "columns" },
      },
      s1: {
        ...{ type: "story", map: "m1", name: "Told" },
        steps: ["n9", "plans", "legal"],
      },
      ...more,
    },
  } as any;
};
const saved = (page: Page) =>
  page.evaluate(() => (window.office.elements.m1 as any).theme ?? null);
const dialog = (f: FrameLocator) =>
  f.getByRole("dialog", { name: "Theme of Pricing relaunch" });
const radio = (f: FrameLocator, name: string) =>
  dialog(f).getByRole("radio", { name, exact: true });
async function menu(f: FrameLocator, name: string) {
  await f.getByRole("button", { name: "Present", exact: true }).click();
  await f.getByRole("menuitem", { name }).click();
}
const sheet = (f: FrameLocator) => f.locator(".sheet:not([inert])");

for (const [width, height, dark] of [
  [1400, 900, false],
  [390, 844, true],
] as const)
  test(`a theme is chosen among pictures of a note, by the keys, at ${width}`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height });
    const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
      ...all(),
      dark,
    });
    const f = ana!;
    await menu(f, "Theme: Paper");
    await expect(radio(f, "Paper")).toBeChecked();
    await expect(radio(f, "Paper")).toBeFocused();
    await expect(dialog(f).locator(".small-slide .as-columns")).toHaveCount(3);
    await page.keyboard.press("ArrowRight");
    await expect(radio(f, "Night")).toBeFocused();
    expect(await saved(page)).toBeNull();
    await page.keyboard.press("Enter");
    await expect(radio(f, "Night")).toBeChecked();
    expect(await saved(page)).toBe("night");
    const box = (await dialog(f).boundingBox())!;
    expect(box.x).toBeGreaterThanOrEqual(0);
    expect(box.x + box.width).toBeLessThanOrEqual(width);
    await page.screenshot({ path: test.info().outputPath("themes.png") });
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", "dialog"])
          .analyze()
      ).violations,
    ).toEqual([]);
    await page.keyboard.press("Escape");
    await f
      .locator("office-toast")
      .getByRole("button", { name: "Undo" })
      .click();
    await expect.poll(() => saved(page)).toBeFalsy();
  });

for (const theme of ["paper", "night", "poster"])
  test(`a note, a page and a card are read in ${theme}, whatever Office's own look`, async ({
    page,
  }) => {
    await page.setViewportSize({ width: 1400, height: 900 });
    const data = all(theme);
    data.docs.find((d: any) => d.title === "Decision: three plans").markdown =
      `${TEXT}\n\n| a | b |\n| - | - |\n| c | d |`;
    const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
      ...data,
      dark: true,
    });
    const f = ana!;
    await menu(f, "Told");
    const ground = { paper: PAPER, night: NIGHT, poster: "rgb(20, 17, 15)" }[
      theme
    ]!;
    for (const name of [/^Note/, /^Page: Decision/, /^Card/]) {
      const open = f.getByRole("region", { name });
      await expect(open).toBeVisible();
      await still(f);
      if (name.source !== "^Note")
        await expect(open).toHaveCSS("background-color", ground);
      await expect(f.locator(".canvas")).toHaveCSS("background-color", ground);
      expect(
        (
          await new AxeBuilder({ page: page as never })
            .include(["#ana", ".sheet"])
            .analyze()
        ).violations,
      ).toEqual([]);
      await page.keyboard.press("ArrowRight");
    }
    // The theme's fonts are there, though nothing comes from the network.
    expect(
      await f
        .locator("body")
        .evaluate(() => [...document.fonts].some((x) => x.status === "loaded")),
    ).toBe(true);
    await page.keyboard.press("Escape");
    await expect(f.locator(".canvas")).not.toHaveCSS(
      "background-color",
      ground,
    );
  });

test("another theme chosen while one presents comes once they end", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 1800 });
  const { ana, ben } = await openOffice(
    page,
    [
      { id: "ana", path: "m1" },
      { id: "ben", path: "m1" },
    ],
    all("night"),
  );
  await ana!.locator("html").evaluate((el) => {
    el.requestFullscreen = () => Promise.reject(new Error("No."));
  });
  await menu(ana!, "Told");
  await expect(ana!.locator(".canvas")).toHaveCSS("background-color", NIGHT);
  await menu(ben!, "Theme: Night");
  await radio(ben!, "Paper").click();
  await expect.poll(() => saved(page)).toBe("paper");
  await expect(radio(ben!, "Paper")).toBeChecked();
  await expect(ana!.locator(".canvas")).toHaveCSS("background-color", NIGHT);
  await expect(sheet(ana!)).toHaveCSS("background-color", NIGHT);
  await ana!.getByRole("button", { name: "End" }).click();
  await menu(ana!, "Told");
  await expect(ana!.locator(".canvas")).toHaveCSS("background-color", PAPER);
});

test("a colleague who cannot change the map presents in its theme, and has no line for it", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
    ...all("night"),
    canEdit: false,
  });
  const f = ana!;
  await f.getByRole("button", { name: "Present", exact: true }).click();
  await expect(f.getByRole("menuitem", { name: /Theme/ })).toHaveCount(0);
  await f.getByRole("menuitem", { name: "Told" }).click();
  await expect(sheet(f)).toHaveCSS("background-color", NIGHT);
});

test("on a phone no word is cut in two, in any theme", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  for (const theme of ["paper", "night", "poster"]) {
    const { ana } = await openOffice(
      page,
      [{ id: "ana", path: "m1" }],
      all(theme, {
        n9: {
          ...{ type: "note", map: "m1", x: 0, y: -400, w: 260, h: 200 },
          ...{ color: "blue", icon: "fall", layout: "title" },
          text: "# One price is losing us customers\n\nWhat we change in January",
        },
      }),
    );
    const f = ana!;
    await menu(f, "Told");
    await expect(sheet(f)).toBeVisible();
    await still(f);
    const slide = f.locator(".sheet .slide");
    await expect(slide).toHaveClass(/whole-words/);
    expect(
      await slide.evaluate(
        (el) =>
          (el as HTMLElement).offsetHeight - el.parentElement!.clientHeight,
      ),
    ).toBeLessThan(2);
  }
});
