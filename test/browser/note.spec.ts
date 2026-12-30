import AxeBuilder from "@axe-core/playwright";
import { expect, test, type Page } from "@playwright/test";
import { NOTE_ICONS } from "../../page/src/model";
import { openOffice, rewrite, uuid, written } from "./office";
import { cards, docs, elements } from "./sample";

const LAUNCH = `# Launch
- [ ] Price
- [x] Name

See [our site](https://example.com/a), **soon**.
| Plan | \`Price\` |
| --- | --- |
| Team | 19 |`;
const many = Array.from({ length: 30 }, (_, i) => `Line ${i + 1}`).join("\n");
const note = (text: string, x: number, more: object = {}) => ({
  type: "note",
  map: "m1",
  x,
  y: 700,
  w: 260,
  h: 260,
  text,
  color: "yellow",
  ...more,
});
async function open(page: Page, more: object, options = {}, locale = "en-GB") {
  await page.setViewportSize({ width: 1400, height: 1000 });
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1", locale }], {
    docs: docs(),
    cards: cards(),
    elements: { ...elements(), ...more } as any,
    ...options,
  });
  return ana!;
}
const saved = (page: Page, id: string, field = "text") =>
  page.evaluate(
    ([id, field]) => (window.office.elements[id!] as any)[field!],
    [id, field],
  );
const calls = (page: Page, method: string) =>
  page.evaluate(
    (m) =>
      window.office.calls.filter((c) => c.method === m).map((c) => c.params),
    method,
  );

test("a note is drawn as Markdown, and a box is ticked without opening it", async ({
  page,
}) => {
  const f = await open(page, { n9: note(LAUNCH, 0) });
  const box = f.locator('[data-id="n9"]');
  await expect(box).toHaveAttribute("aria-label", "Note: Launch");
  await expect(box.getByRole("heading", { name: "Launch" })).toBeVisible();
  await expect(box.locator("strong")).toHaveText("soon");
  const price = box.getByRole("checkbox", { name: "Price" });
  await expect(price).not.toBeChecked();
  await expect(box.getByRole("checkbox", { name: "Name" })).toBeChecked();
  await price.click();
  await expect(price).toBeChecked();
  await expect.poll(() => saved(page, "n9")).toContain("- [x] Price");
  await expect(f.locator(".sheet")).toHaveCount(0);
  await f.getByRole("button", { name: "Undo" }).click();
  await expect(price).not.toBeChecked();
  expect(await saved(page, "n9")).toBe(LAUNCH);
  await price.focus();
  await page.keyboard.press("Space");
  await expect(price).toBeChecked();
  await expect(price).toBeFocused();
  await expect(price).toHaveAccessibleName("Price");

  await box.getByRole("link", { name: "our site" }).click();
  await expect
    .poll(() => calls(page, "openLink"))
    .toEqual([{ url: "https://example.com/a" }]);

  await box.getByRole("heading").dblclick();
  const sheet = f.getByRole("region", { name: "Note: Launch" });
  await expect(sheet.getByRole("cell", { name: "19" })).toBeVisible();
  await expect(sheet).toHaveCSS("background-color", "rgb(252, 232, 166)");
  await sheet.getByRole("checkbox", { name: "Name" }).click();
  await expect.poll(() => saved(page, "n9")).toContain("- [ ] Name");
  await expect(sheet).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("open.png") });
});

test("a link is dragged with its note, and is not opened by it", async ({
  page,
}) => {
  const f = await open(page, { n9: note("[our site](https://a.test)", 0) });
  const box = f.locator('[data-id="n9"]');
  const at = (await box.getByRole("link").boundingBox())!;
  await page.mouse.move(at.x + 10, at.y + 5);
  await page.mouse.down();
  await page.mouse.move(at.x + 60, at.y + 45, { steps: 5 });
  await page.mouse.up();
  await expect.poll(() => saved(page, "n9", "x")).toBeGreaterThan(20);
  expect(await calls(page, "openLink")).toEqual([]);
});

test("more than fits is cut under a whole line, and all is there once open", async ({
  page,
}) => {
  const f = await open(page, { n9: note(many, 0), n8: note("Short", 300) });
  const box = f.locator('[data-id="n9"]');
  await expect(box.locator(".cut")).toBeVisible();
  await expect(f.locator('[data-id="n8"] .cut')).toHaveCount(0);
  const [text, line] = await box.evaluate((el) => {
    const words = el.querySelector<HTMLElement>(".words")!;
    return [
      words.clientHeight,
      parseFloat(getComputedStyle(words).lineHeight),
    ] as const;
  });
  expect(text).toBeGreaterThan(8 * line);
  expect(Math.abs(text / line - Math.round(text / line))).toBeLessThan(0.15);
  await box.dblclick();
  await expect(
    f.getByRole("region", { name: "Note: Line 1" }).getByText("Line 30"),
  ).toHaveCount(1);
});

test("the bar and the keys write the signs", async ({ page }) => {
  const f = await open(page, { n9: note("", 0) });
  await f.locator('[data-id="n9"]').click();
  await f.getByRole("button", { name: "Write", exact: true }).click();
  const field = f.getByRole("textbox", { name: "Note" });
  await expect(field).toBeFocused();
  await page.keyboard.type("Price first");
  await field.press("ControlOrMeta+b");
  await page.keyboard.type("now");
  await expect.poll(() => written(f)).toBe("Price first**now**");
  await rewrite(page, f, "one\ntwo");
  await field.press("ControlOrMeta+a");
  const formats = f.getByRole("group", { name: "Format" });
  await formats.getByRole("button", { name: "Boxes to tick" }).click();
  await expect.poll(() => written(f)).toBe("- [ ] one\n- [ ] two");
  await expect(field).toBeFocused();
  await formats.getByRole("button", { name: "List" }).focus();
  await page.keyboard.press("Enter");
  await expect.poll(() => written(f)).toBe("- one\n- two");
  await page.screenshot({ path: test.info().outputPath("bar.png") });
  await field.press("ControlOrMeta+a");
  await field.press("ControlOrMeta+k");
  await page.keyboard.type("a.test");
  await expect.poll(() => written(f)).toBe("[- one\n- two](https://a.test)");
  await field.press("Escape");
  await expect.poll(() => saved(page, "n9")).toContain("https://a.test");
});

test("a note has an icon, found by its name, seen from afar, and said", async ({
  page,
}) => {
  const f = await open(page, { n9: note("Supplier is late", 0) });
  const box = f.locator('[data-id="n9"]');
  await box.click();
  const pick = f.getByRole("button", { name: "Icon", exact: true });
  await pick.click();
  await expect(f.getByRole("menuitemradio")).toHaveCount(NOTE_ICONS.length);
  await expect(
    f
      .getByRole("group", { name: "Nature" })
      .getByRole("menuitemradio", { name: "Cat" }),
  ).toBeAttached();
  await expect(f.getByRole("menuitem", { name: "No icon" })).toBeInViewport();
  await page.screenshot({ path: test.info().outputPath("icons.png") });
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("ArrowDown");
  await expect(f.getByRole("menuitemradio").nth(7)).toBeFocused();
  const find = f.getByRole("searchbox", { name: "Find an icon" });
  await find.fill("ris");
  await expect(f.getByRole("menuitemradio")).toHaveCount(1);
  await find.press("Enter");
  await expect.poll(() => saved(page, "n9", "icon")).toBe("risk");
  await expect(find).toHaveCount(0);
  await expect(box).toHaveAttribute(
    "aria-label",
    "Note, risk: Supplier is late",
  );
  await page.screenshot({ path: test.info().outputPath("icon.png") });

  const words = box.locator(".first");
  await expect(words).toHaveCSS("opacity", "1");
  const out = f.getByRole("button", { name: "Zoom out" });
  for (let i = 0; i < 4; i++) await out.click();
  // Under half its size its words are still there.
  await expect(f.locator(".canvas")).toHaveClass(/\bfar\b/);
  await expect(words).toHaveCSS("opacity", "1");
  for (let i = 0; i < 2; i++) await out.click();
  await expect(words).toHaveCSS("opacity", "0");
  const [mark, all] = [
    (await box.locator(".mark").boundingBox())!,
    (await box.boundingBox())!,
  ];
  expect(mark.height / all.height).toBeGreaterThan(0.75);
  await page.screenshot({ path: test.info().outputPath("afar.png") });
  await f.getByRole("button", { name: "Show the whole map" }).click();

  await box.click();
  await pick.click();
  await f.getByRole("menuitem", { name: "No icon" }).click();
  await expect.poll(() => saved(page, "n9", "icon")).toBe("");
  await expect(box.locator(".mark")).toHaveCount(0);
});

test("the icons are found by row, by name and by theme, on a phone too", async ({
  page,
}) => {
  const f = await open(page, { n9: note("Trip", 0) });
  await f.locator('[data-id="n9"]').click();
  await f.getByRole("button", { name: "Icon", exact: true }).click();
  const find = f.getByRole("searchbox", { name: "Find an icon" });
  const icon = (name: string) =>
    f.getByRole("menuitemradio", { name, exact: true });
  // From the last row of a theme to the first of the next, in the same column.
  await icon("Quote").focus();
  await page.keyboard.press("ArrowDown");
  await expect(icon("Blocked")).toBeFocused();
  await page.keyboard.press("ArrowUp");
  await expect(icon("Quote")).toBeFocused();
  await page.keyboard.press("End");
  await expect(f.getByRole("menuitem", { name: "No icon" })).toBeFocused();
  await icon("Idea").focus();
  await page.keyboard.press("ArrowUp");
  await expect(find).toBeFocused();
  // Its own name comes before its theme's.
  await find.fill("time");
  await expect(f.getByRole("menuitemradio").first()).toHaveAccessibleName(
    "Time",
  );
  await expect(icon("Waiting")).toBeVisible();
  await expect(icon("Train")).toHaveCount(0);
  await find.fill("zzz");
  await expect(f.getByRole("menuitemradio")).toHaveCount(0);
  await find.fill("");
  const list = f.getByRole("menu", { name: "Icon" });
  expect(await list.evaluate((el) => el.scrollWidth - el.clientWidth)).toBe(0);
  await page.keyboard.press("Escape");
  await page.setViewportSize({ width: 360, height: 640 });
  await page.evaluate(() => {
    const { style } = document.getElementById("ana")!;
    Object.assign(style, { width: "360px", height: "640px" });
  });
  await f.getByRole("button", { name: "Map", exact: true }).click();
  await f.getByRole("button", { name: "Show the whole map" }).click();
  await f.locator('[data-id="n9"]').click();
  await f.getByRole("button", { name: "Icon", exact: true }).click();
  const box = (await list.boundingBox())!;
  expect(box.x).toBeGreaterThanOrEqual(0);
  expect(box.x + box.width).toBeLessThanOrEqual(360);
  await page.screenshot({ path: test.info().outputPath("phone.png") });
  expect((await find.boundingBox())!.y).toBeGreaterThanOrEqual(0);
  const canvas = (await f.locator(".canvas").boundingBox())!;
  expect(box.y + box.height).toBeLessThanOrEqual(canvas.y + canvas.height);
  expect(box.height).toBeGreaterThan(150);
  await find.fill("train");
  await find.press("Enter");
  await expect.poll(() => saved(page, "n9", "icon")).toBe("train");
});

test("in French, an icon is found without its accents", async ({ page }) => {
  const f = await open(page, { n9: note("Visite", 0) }, {}, "fr");
  await f.locator('[data-id="n9"]').click();
  await f.getByRole("button", { name: "Icône", exact: true }).click();
  await page.keyboard.type("medecin");
  await expect(f.getByRole("menuitemradio")).toHaveAccessibleName("Médecin");
  await page.keyboard.press("Enter");
  await expect.poll(() => saved(page, "n9", "icon")).toBe("doctor");
});

test("with an icon, a note is the icon and its first line until it is opened", async ({
  page,
}) => {
  const text =
    "## 48 % of people\n\nfind their work **chaotic**.\n\n- [ ] ask\n\n*Microsoft, 2025*";
  const f = await open(page, {
    n9: note(text, 0, { icon: "risk" }),
    alone: note("", 300, { icon: "goal" }),
    one: note("One line", 600, { icon: "star" }),
    small: note(text, 900, { icon: "risk", w: 80, h: 60 }),
    plain: note(text, 1100),
    usual: note("People find their work chaotic\n\nMore", 900, {
      ...{ icon: "risk", w: 180, h: 148, y: 800 },
    }),
  });
  const part = async (id: string, what: string) =>
    (await f.locator(`[data-id="${id}"] ${what}`).boundingBox())!;
  const all = (await f.locator('[data-id="n9"]').boundingBox())!;
  await expect(f.locator('[data-id="n9"]')).toHaveText(
    /^\s*48 % of people\s*…\s*$/,
  );
  await expect(f.locator('[data-id="one"]')).toHaveText(/^\s*One line\s*$/);
  expect((await part("n9", ".mark")).height).toBeGreaterThan(all.height * 0.5);
  expect((await part("alone", ".mark")).height).toBeGreaterThan(
    all.height * 0.75,
  );
  // The smallest there is has room for its icon alone.
  await expect(f.locator('[data-id="small"] .first')).toHaveCount(0);
  const [mark, small] = [
    await part("small", ".mark"),
    (await f.locator('[data-id="small"]').boundingBox())!,
  ];
  expect(mark.height).toBeGreaterThan(small.height * 0.4);
  // The size a note is made with, and a first line on two lines.
  const [icon, line, usual] = [
    await part("usual", ".mark"),
    await part("usual", ".first"),
    (await f.locator('[data-id="usual"]').boundingBox())!,
  ];
  expect(icon.height).toBeGreaterThan(usual.height * 0.35);
  expect(icon.y + icon.height).toBeLessThanOrEqual(line.y + 0.5);
  expect(line.y + line.height).toBeLessThan(usual.y + usual.height);
  await expect(f.locator('[data-id="plain"] input')).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("face.png") });
  await f.locator('[data-id="n9"] .mark').dblclick();
  const sheet = f.getByRole("region", { name: "Note, risk: 48 % of people" });
  await expect(sheet.getByText("Microsoft, 2025")).toBeVisible();
  await expect(sheet.locator(".mark")).toBeVisible();
});

for (const dark of [false, true])
  test(`on each colour a note reads well, ${dark ? "dark, on a phone" : "light"}`, async ({
    page,
  }) => {
    const colors = ["yellow", "orange", "pink", "purple", "blue", "green"];
    const text = `${LAUNCH}\n\n> said [so](/kb/p/${uuid(1)})`;
    const f = await open(
      page,
      {
        ...Object.fromEntries(
          colors.map((color, i) => [
            `c${i}`,
            note(text, i * 280, { color, h: 420 }),
          ]),
        ),
        ...Object.fromEntries(
          colors.map((color, i) => [
            `i${i}`,
            note(text, i * 280, { color, icon: "idea", y: 1180 }),
          ]),
        ),
      },
      { dark },
    );
    await expect(f.locator('[data-id="c5"] table')).toBeVisible();
    await expect(f.locator(".thing .mark")).toHaveCount(6);
    await page.screenshot({ path: test.info().outputPath("colours.png") });
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", ".layer"])
          .analyze()
      ).violations,
    ).toEqual([]);
    // Axe does not measure drawings.
    const faint = await f.locator(".thing .mark").evaluateAll((marks) => {
      const light = (color: string) => {
        const [r, g, b] = color
          .match(/[\d.]+/g)!
          .map(Number)
          .map((c) => c / 255)
          .map((c) =>
            c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4,
          );
        return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
      };
      return marks
        .map((mark) => {
          const on = mark.closest(".thing")!;
          const [a, b] = [
            light(getComputedStyle(mark).color),
            light(getComputedStyle(on).backgroundColor),
          ].sort((a, b) => b - a) as [number, number];
          return (a + 0.05) / (b + 0.05);
        })
        .filter((ratio) => ratio < 3);
    });
    expect(faint).toEqual([]);
    if (dark) {
      await page.setViewportSize({ width: 390, height: 800 });
      await page.evaluate(() => {
        document.getElementById("ana")!.style.width = "390px";
      });
      await f.getByRole("button", { name: "Outline" }).click();
      await f
        .getByRole("button", { name: "Launch", exact: true })
        .first()
        .click();
      await expect(f.getByRole("group", { name: "Format" })).toBeVisible();
      await page.screenshot({ path: test.info().outputPath("ask.png") });
      return;
    }
  });

test.describe("by touch", () => {
  test.use({ hasTouch: true });
  test("a box is ticked at one tap", async ({ page }) => {
    const f = await open(page, { n9: note(LAUNCH, 0) });
    const price = f
      .locator('[data-id="n9"]')
      .getByRole("checkbox", { name: "Price" });
    await price.tap();
    await expect(price).toBeChecked();
    await expect.poll(() => saved(page, "n9")).toContain("- [x] Price");
  });
});
