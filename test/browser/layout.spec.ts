import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { openOffice, rewrite, uuid } from "./office";
import { still } from "./still";
import { cards, docs, elements } from "./sample";

const note = (text: string, layout?: string, more: object = {}) => ({
  ...{ type: "note", map: "m1", x: 0, y: 700, w: 260, h: 200, color: "blue" },
  text,
  ...(layout !== undefined && { layout }),
  ...more,
});
const people = [{ id: "ana", path: "m1" }];
const all = (n9: object) =>
  ({
    docs: docs(),
    cards: cards(),
    elements: { ...elements(), n9 },
  }) as any;
const saved = (page: Page, field = "layout") =>
  page.evaluate(
    (field) => (window.office.elements.n9 as any)[field] ?? null,
    field,
  );
const picker = (f: FrameLocator) => f.getByRole("dialog", { name: "Layout" });
const radio = (f: FrameLocator, name: string) =>
  picker(f).getByRole("radio", { name, exact: true });
async function choose(f: FrameLocator) {
  await f.locator('[data-id="n9"]').click();
  // By key: Safari gives no focus to a button that is clicked.
  await f.getByRole("button", { name: "Layout" }).press("Enter");
  await expect(picker(f)).toBeVisible();
}
const TITLE = "# One price is losing us customers\n\nWhat we change in January";

test("a layout is chosen among pictures of the note, for everyone, and taken back", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 1800 });
  const { ana, ben } = await openOffice(
    page,
    [...people, { id: "ben", path: "m1" }],
    all(note(TITLE)),
  );
  const f = ana!;
  const drawn = f.locator('[data-id="n9"] .words');
  const before = await drawn.innerHTML();
  await choose(f);
  await expect(picker(f).getByRole("radio")).toHaveCount(33);
  await expect(radio(f, "Plain")).toBeChecked();
  await expect(radio(f, "Plain")).toBeFocused();
  // Those that suit it come first, drawn; the others by name.
  const named = await picker(f)
    .getByRole("radio")
    .evaluateAll((all) => all.map((r) => r.ariaLabel));
  expect(named.slice(0, 7)).toEqual([
    ...["Plain", "Title", "Statement", "Quote", "Callout", "Definition"],
    "Number",
  ]);
  await expect(picker(f).locator(".small-slide .slide")).toHaveCount(6);
  await expect(radio(f, "Number")).toHaveAccessibleDescription(
    "Start the note with a number, such as 42%",
  );
  await expect(radio(f, "Number")).toBeDisabled();
  await radio(f, "Number").click({ force: true });
  expect(await saved(page)).toBeNull();

  await radio(f, "Title").click();
  await expect(radio(f, "Title")).toBeChecked();
  expect(await saved(page)).toBe("title");
  await page.screenshot({ path: test.info().outputPath("picker.png") });
  await page.keyboard.press("Escape");
  await expect(picker(f)).toHaveCount(0);
  await expect(f.getByRole("button", { name: "Layout" })).toBeFocused();
  expect(await drawn.innerHTML()).toBe(before);

  await ben!.locator('[data-id="n9"]').dblclick();
  const theirs = ben!.locator(".sheet .slide");
  await expect(theirs).toHaveClass(/as-title/);
  await expect(theirs.locator(".lead")).toHaveText(
    "One price is losing us customers",
  );
  await f.getByRole("button", { name: "Undo" }).click();
  await expect(theirs).toHaveClass(/as-plain/);
  expect(await saved(page)).toBeFalsy();
});

test("a layout that is past its limit says how much there is and how much there may be", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const rows = Array.from({ length: 13 }, (_, i) => `| ${i} | 4 |`).join("\n");
  const { ana } = await openOffice(
    page,
    people,
    all(note(`| a | b |\n|---|---|\n${rows}`)),
  );
  await choose(ana!);
  await expect(radio(ana!, "Bars")).toHaveAccessibleDescription(
    "The table has 13 rows: 12 at most",
  );
  await expect(radio(ana!, "Bars")).toBeDisabled();
  await expect(radio(ana!, "Lines")).toBeEnabled();
});

test("a layout is kept while the words do not suit it", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const { ana } = await openOffice(
    page,
    people,
    all(note("42%\n\nof those who left", "number")),
  );
  const f = ana!;
  await f.locator('[data-id="n9"]').dblclick();
  const slide = f.locator(".sheet .slide");
  await expect(slide).toHaveClass(/as-number/);
  await still(f);
  const [area, whole] = [
    (await slide.locator(".area").boundingBox())!,
    (await slide.boundingBox())!,
  ];
  expect(area.width / whole.width).toBeCloseTo(0.42, 2);
  await expect(slide.locator(".area")).toHaveAttribute("aria-hidden", "true");
  for (const [text, as] of [
    ["Of those who left", /as-plain/],
    ["43%\n\nof those who left", /as-number/],
  ] as const) {
    await f.getByRole("button", { name: "Write", exact: true }).click();
    await rewrite(page, f, text);
    await page.keyboard.press("Escape");
    await expect(slide).toHaveClass(as);
    expect(await saved(page)).toBe("number");
  }
});

for (const [width, height, dark] of [
  [390, 844, false],
  [1280, 720, true],
] as const)
  test(`the pictures are one group for the keys, and fit ${width} px`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height });
    const { ana } = await openOffice(page, [{ id: "ana", path: "m1/n9" }], {
      ...all(note(TITLE)),
      dark,
    });
    const f = ana!;
    await still(f);
    await f.locator('[data-id="n9"]').dblclick();
    await still(f);
    await f.locator(".sheet").getByRole("button", { name: "Layout" }).click();
    await expect(radio(f, "Plain")).toBeFocused();
    // Past the ones that do not suit it too: each says why.
    await page.keyboard.press("ArrowLeft");
    await expect(radio(f, "Conversation")).toBeFocused();
    await page.keyboard.press("Enter");
    expect(await saved(page)).toBeNull();
    for (const name of ["Plain", "Title", "Statement"]) {
      await page.keyboard.press("ArrowRight");
      await expect(radio(f, name)).toBeFocused();
      await expect(radio(f, name)).toBeInViewport({ ratio: 0.9 });
    }
    await page.keyboard.press("Space");
    await expect.poll(() => saved(page)).toBe("statement");
    const box = (await picker(f).boundingBox())!;
    expect(box.x).toBeGreaterThanOrEqual(0);
    expect(box.x + box.width).toBeLessThanOrEqual(width);
    expect(box.y + box.height).toBeLessThanOrEqual(height);
    expect(
      await picker(f).evaluate((el) => el.scrollWidth - el.clientWidth),
    ).toBeLessThanOrEqual(0);
    await page.screenshot({ path: test.info().outputPath("keys.png") });
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", "dialog"])
          .analyze()
      ).violations,
    ).toEqual([]);
    await page.keyboard.press("Escape");
    await expect(f.locator(".sheet .slide")).toHaveClass(/as-statement/);
  });

const PNG =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
test("boxes are ticked and links followed in every layout, and axe finds nothing", async ({
  page,
}) => {
  const rest =
    "- [ ] first\n\n## Then\n- [ ] second\n- [our site](https://a.test)";
  const text = `## 42%\n${rest}`;
  await page.setViewportSize({ width: 1400, height: 900 });
  const { ana } = await openOffice(page, people, {
    ...all(note(text, "", { image: uuid(7) })),
    images: { [uuid(7)]: { type: "image/png", base64: PNG } },
  });
  const f = ana!;
  await f.locator('[data-id="n9"]').dblclick();
  await still(f);
  const slide = f.locator(".sheet .slide");
  let links = 0;
  for (const layout of [
    ...["plain", "title", "statement", "number", "quote", "columns", "image"],
  ]) {
    await page.evaluate(
      ([layout, text]) =>
        window.office.apply(
          [
            {
              op: "patch",
              id: "n9",
              fields: { layout: layout === "plain" ? "" : layout, text },
            } as any,
          ],
          "ben",
        ),
      [layout, text],
    );
    await expect(slide).toHaveClass(new RegExp(`as-${layout}`));
    await expect(slide.getByRole("checkbox")).toHaveCount(2);
    await slide.getByRole("checkbox", { name: "second" }).click();
    await expect
      .poll(() => saved(page, "text"))
      .toBe(text.replace("[ ] second", "[x] second"));
    await slide.getByRole("link", { name: "our site" }).click();
    links++;
    await expect
      .poll(() =>
        page.evaluate(
          () =>
            window.office.calls.filter((c) => c.method === "openLink").length,
        ),
      )
      .toBe(links);
    await expect(slide.getByRole("img")).toHaveCount(1);
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", ".sheet"])
          .analyze()
      ).violations,
      layout,
    ).toEqual([]);
  }
});

test("a colleague who cannot change the map has no Layout", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const { ana } = await openOffice(page, people, {
    ...all(note(TITLE, "title")),
    canEdit: false,
  });
  const f = ana!;
  await f.locator('[data-id="n9"]').dblclick();
  await expect(f.locator(".sheet .slide")).toHaveClass(/as-title/);
  await expect(f.getByRole("button", { name: "Layout" })).toHaveCount(0);
});
