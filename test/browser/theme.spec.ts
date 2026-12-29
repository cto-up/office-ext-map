import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { openOffice, type Person } from "./office";
import { still } from "./still";
import { cards, docs, elements } from "./sample";
import { seenOf } from "./seen";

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

// ---- The themes of a team

const OCEAN = {
  ...{ type: "theme", name: "Ocean", background: "#0c3b4a" },
  ...{ notes: "words", font: "familjen", size: "large" },
};
const more = {
  o1: OCEAN,
  m8: { type: "map", name: "Second", order: 8, theme: "o1" },
};
const editor = (f: FrameLocator, name: string) =>
  f.getByRole("dialog", { name });
const ofTeam = (page: Page) =>
  page.evaluate(() =>
    Object.values(window.office.elements).filter((e) => e.type === "theme"),
  );
const button = (f: FrameLocator, name: string) =>
  f.getByRole("button", { name, exact: true });
async function two(page: Page, size = 900) {
  await page.setViewportSize({ width: 1400, height: size * 2 });
  const people: Person[] = [
    { id: "ana", path: "m1" },
    { id: "ben", path: "m1" },
  ];
  const { ana, ben } = await openOffice(page, people, all("o1", more));
  return { ana: ana!, ben: ben! };
}

for (const [width, height, dark] of [
  [1400, 900, false],
  [390, 844, true],
] as const)
  test(`a theme is made from a copy, with notes that change at once, at ${width}`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height });
    const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
      ...all(),
      dark,
    });
    const f = ana!;
    await menu(f, "Theme: Paper");
    await button(f, "New theme").click();
    const box = editor(f, "New theme");
    await expect(box.getByLabel("Name")).toHaveValue("Paper 2");
    await expect(box.getByLabel("Name")).toBeFocused();
    const notes = box.locator(".small-slide");
    await expect(notes).toHaveCount(3);
    const first = notes.first().locator(".column").first();
    await expect(first).toHaveCSS("background-color", PAPER);
    // Safari's Tab goes to no button, unless its owner asks for it.
    await button(f, "Navy").focus();
    await page.keyboard.press("Enter");
    await expect(first).toHaveCSS("background-color", NIGHT);
    await box.getByLabel("Other").fill("#0c3b4a");
    await expect(first).toHaveCSS("background-color", "rgb(12, 59, 74)");
    await button(f, "Words").click();
    await expect(notes.first().locator(".in-words")).toBeVisible();
    await box.getByLabel("Font of the titles").selectOption("familjen");
    const lead = () =>
      notes
        .first()
        .locator(".office-text > :first-child")
        .first()
        .evaluate((el) => parseFloat(getComputedStyle(el).fontSize));
    const small = await lead();
    await button(f, "Huge").click();
    await expect.poll(lead).toBeGreaterThan(small);
    // Under the pointer too, it is seen to be the one.
    const ground = await button(f, "Words").evaluate(
      (el) => getComputedStyle(el).backgroundColor,
    );
    await expect(button(f, "Huge")).toHaveCSS("background-color", ground);
    expect(
      (await box.getByLabel("Font of the titles").boundingBox())!.height,
    ).toBeGreaterThanOrEqual(44);
    expect(await ofTeam(page)).toEqual([]);
    // Whatever is chosen last, the notes are in sight.
    for (const n of await notes.all())
      await expect(n).toBeInViewport({ ratio: 1 });
    const top = (await notes.first().boundingBox())!;
    const options = (await box.locator(".options").boundingBox())!;
    if (width < 640) expect(top.y + top.height).toBeLessThan(options.y);
    await page.screenshot({ path: test.info().outputPath("editor.png") });
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", "dialog"])
          .analyze()
      ).violations,
    ).toEqual([]);
    await box.getByLabel("Name").fill("Ocean");
    await page.keyboard.press("Enter");
    await expect(radio(f, "Ocean")).toBeChecked();
    await expect(
      dialog(f).getByText("Made by your team, used by 1 map"),
    ).toBeVisible();
    expect(await ofTeam(page)).toEqual([{ ...OCEAN, size: "huge" }]);
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", "dialog"])
          .analyze()
      ).violations,
    ).toEqual([]);
    await page.screenshot({ path: test.info().outputPath("own.png") });
    await page.keyboard.press("Escape");
    await expect(f.getByText("The theme is Ocean")).toBeVisible();
  });

test("changes that are not saved are asked about, and none is lost by going back", async ({
  page,
}) => {
  const { ana: f } = await two(page);
  await menu(f, "Theme: Ocean");
  await button(f, "Change Ocean").click();
  const box = editor(f, "Change Ocean");
  await expect(
    box.getByText("2 maps use it: both change when you save."),
  ).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(dialog(f)).toBeVisible();
  await button(f, "Change Ocean").click();
  await button(f, "Huge").click();
  await page.keyboard.press("Escape");
  await expect(box.getByText("Save your changes?")).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(button(f, "Huge")).toHaveAttribute("aria-pressed", "true");
  await box.getByLabel("Name").fill("é".repeat(81));
  await button(f, "Save").click();
  await expect(
    box.getByText("80 characters at most, this has 81."),
  ).toBeVisible();
  await expect(box.getByLabel("Name")).toHaveValue("é".repeat(81));
  expect(await ofTeam(page)).toEqual([OCEAN]);
  await button(f, "Close").click();
  await button(f, "Don't save").click();
  await expect(dialog(f)).toBeVisible();
  expect(await ofTeam(page)).toEqual([OCEAN]);
});

for (const [answer, names] of [
  ["Replace theirs", ["Ocean"]],
  ["Save as a new theme", ["Ocean", "Ocean 2"]],
] as const)
  test(`a theme that a colleague changed meanwhile: ${answer}`, async ({
    page,
  }) => {
    const { ana, ben } = await two(page);
    for (const f of [ana, ben]) {
      await menu(f, "Theme: Ocean");
      await button(f, "Change Ocean").click();
    }
    await button(ana, "Huge").click();
    await button(ben, "Black").click();
    await button(ben, "Save").click();
    await expect(dialog(ben)).toBeVisible();
    await button(ana, "Save").click();
    await expect(
      ana.getByText(/^(ben|Somebody) changed Ocean while you did\.$/),
    ).toBeVisible();
    const his = { ...OCEAN, background: "#14110f" };
    expect(await ofTeam(page)).toEqual([his]);
    await button(ana, answer).click();
    await expect(radio(ana, names.at(-1)!)).toBeChecked();
    const hers = { ...OCEAN, name: names.at(-1)!, size: "huge" };
    expect(await ofTeam(page)).toEqual(names.length > 1 ? [his, hers] : [hers]);
  });

test("a theme deleted while a colleague changes it is saved as a new one", async ({
  page,
}) => {
  const { ana, ben } = await two(page);
  await menu(ana, "Theme: Ocean");
  await button(ana, "Change Ocean").click();
  await button(ana, "Huge").click();
  await menu(ben, "Theme: Ocean");
  await button(ben, "Delete “Ocean”").click();
  await expect(
    ben.getByText("Ocean is deleted. 2 maps use Paper now"),
  ).toBeVisible();
  await button(ana, "Save").click();
  await expect(
    ana.getByText("Ocean was deleted while you changed it."),
  ).toBeVisible();
  await expect(button(ana, "Replace theirs")).toHaveCount(0);
  await button(ana, "Save as a new theme").click();
  await expect(radio(ana, "Ocean")).toBeChecked();
});

test("a deleted theme comes back to its maps with Undo", async ({ page }) => {
  const { ana: f } = await two(page);
  await menu(f, "Theme: Ocean");
  await expect(button(f, "Delete “Paper”")).toHaveCount(0);
  await button(f, "Delete “Ocean”").click();
  await button(f, "Present").click();
  await expect(f.getByRole("menuitem", { name: "Theme: Paper" })).toBeVisible();
  await page.keyboard.press("Escape");
  await f.locator("office-toast").getByRole("button", { name: "Undo" }).click();
  await expect.poll(() => ofTeam(page)).toEqual([OCEAN]);
  await menu(f, "Theme: Ocean");
});

test("a team with 10 themes is told so where it would make another", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const ten = Object.fromEntries(
    Array.from({ length: 10 }, (_, i) => [
      `o${i}`,
      { ...OCEAN, name: `Ocean ${i}` },
    ]),
  );
  const { ana } = await openOffice(
    page,
    [{ id: "ana", path: "m1" }],
    all("o3", ten),
  );
  await menu(ana!, "Theme: Ocean 3");
  await expect(button(ana!, "New theme")).toHaveAccessibleDescription(
    "Your team has 10 themes, the most it can have. Delete one first.",
  );
  await button(ana!, "New theme").focus();
  await page.keyboard.press("Enter");
  await expect(dialog(ana!)).toBeVisible();
});

for (const theme of ["paper", "night", "poster", "own"])
  test(`the boxes of a list are seen in ${theme}, ticked or not`, async ({
    page,
  }) => {
    const { ana } = await openOffice(
      page,
      [{ id: "ana", path: "m1" }],
      all(theme, {
        own: {
          ...{ type: "theme", name: "Own", background: "#7f7f7f" },
          ...{ notes: "slide", font: "archivo-black", size: "huge" },
        },
      }),
    );
    const f = ana!;
    await menu(f, "Told");
    const boxes = f.locator(".sheet .slide input");
    for (const layout of ["title", "columns", "callout"])
      for (const color of [
        ...["yellow", "orange", "pink"],
        ...["purple", "blue", "green"],
      ]) {
        const text =
          layout === "columns"
            ? "# A\n- [ ] No\n\n# B\n- [x] Yes"
            : "# A\n- [ ] No\n- [x] Yes";
        await page.evaluate(
          (fields) =>
            window.office.apply(
              [{ op: "patch", id: "n9", fields }] as any,
              "ben",
            ),
          { text, layout, color },
        );
        await expect(f.locator(`.sheet .as-${layout}`)).toBeVisible();
        await expect(boxes).toHaveCount(2);
        await still(f);
        const [no, yes] = [
          await seenOf(page, boxes.first()),
          await seenOf(page, boxes.last()),
        ];
        const what = `${layout}, ${color}`;
        expect(no, what).toBeGreaterThan(0.2);
        expect(yes, what).toBeGreaterThan(no * 1.2);
      }
  });
