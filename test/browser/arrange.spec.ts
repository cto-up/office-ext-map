import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { cut, slideOf } from "./cut";
import { picture, SAMPLES, type Sample } from "./figures.sample";
import { openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";
import { still } from "./still";

/** Red above, green below. */
const images = {
  [uuid(7)]: {
    type: "image/png",
    base64: picture(40, 40, [200, 30, 30], [30, 160, 60]),
  },
};
const all = (more: object, theme = "paper") => {
  const els: any = elements();
  els.m1.theme = theme;
  els.n9 = {
    ...{ type: "note", map: "m1", x: 0, y: 700, w: 260, h: 200 },
    ...{ color: "blue", text: SAMPLES.steps, layout: "steps" },
    ...{ image: uuid(7), imageAlt: "The town", ...more },
  };
  return { docs: docs(), cards: cards(), elements: els, images } as any;
};
async function opened(page: Page, more: object, theme?: string) {
  const { ana } = await openOffice(
    page,
    [{ id: "ana", path: "m1/n9" }],
    all(more, theme),
  );
  await ana!.locator('[data-id="n9"]').dblclick();
  await still(ana!);
  return ana!;
}
const change = (page: Page, fields: object) =>
  page.evaluate(
    (fields) =>
      window.office.apply([{ op: "patch", id: "n9", fields } as any], "ben"),
    fields,
  );
const saved = (page: Page, field: string) =>
  page.evaluate(
    (field) => (window.office.elements.n9 as any)[field] ?? null,
    field,
  );
const photo = (f: FrameLocator) => f.locator(".sheet .photo");
const dialog = (f: FrameLocator) =>
  f.getByRole("dialog", { name: "Arrange the image" });
async function arrange(f: FrameLocator) {
  // By key: Safari gives no focus to a button that is clicked.
  await f
    .locator(".sheet")
    .getByRole("button", { name: "Image", exact: true })
    .press("Enter");
  await f.getByRole("menuitem", { name: "Arrange" }).click();
  await expect(dialog(f)).toBeVisible();
}
const share = async (f: FrameLocator) => {
  const a = (await photo(f).boundingBox())!;
  const b = (await f.locator(".sheet .body").boundingBox())!;
  return {
    wide: a.width / b.width,
    high: a.height / b.height,
    left: (a.x - b.x) / b.width,
    top: (a.y - b.y) / b.height,
  };
};

const SIZES = ["third", "half", "most"];
for (const [width, height] of [
  [1400, 860],
  [390, 844],
] as const)
  for (const at of ["left", "right", "top", "bottom"])
    test(`with an image at the ${at}, every layout can be read at ${width} px`, async ({
      page,
    }) => {
      test.setTimeout(90_000);
      await page.setViewportSize({ width, height });
      const f = await opened(page, { imageAt: at, imageFit: "fill" });
      for (const layout of ["", ...Object.keys(SAMPLES)]) {
        if (["cover", "gallery", "logos"].includes(layout)) continue;
        const text = SAMPLES[(layout || "table") as Sample];
        for (const imageSize of SIZES) {
          await change(page, { layout, text, imageSize });
          await expect(slideOf(f)).toHaveClass(
            new RegExp(`as-${layout || "plain"}( |$)`),
          );
          await still(f);
          if (layout === "flow")
            await expect(f.locator(".f-drawing")).toBeVisible();
          expect(await cut(f), `${layout}, ${imageSize}`).toEqual([]);
          await expect(photo(f)).toHaveCount(1);
        }
      }
    });

test("the image has its side for itself, as large as was chosen", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, { imageAt: "left", imageSize: "third" });
  const is = async (more: object, want: object) => {
    await change(page, more);
    await expect(async () => {
      const got = await share(f);
      for (const [k, v] of Object.entries(want))
        expect(got[k as keyof typeof got], k).toBeCloseTo(v, 1);
    }).toPass();
  };
  await is({}, { wide: 1 / 3, left: 0, high: 1 });
  await is(
    { imageAt: "right", imageSize: "most" },
    { wide: 2 / 3, left: 1 / 3 },
  );
  await is({ imageAt: "top", imageSize: "" }, { wide: 1, high: 0.5, top: 0 });
  await is(
    { imageAt: "bottom", imageSize: "third" },
    { high: 1 / 3, top: 2 / 3 },
  );
});

test("on a phone, an image at the right goes above the words", async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  const f = await opened(page, { imageAt: "right", imageSize: "most" });
  const got = await share(f);
  expect(got.wide).toBeCloseTo(1, 1);
  expect(got.top).toBeCloseTo(0, 1);
  expect(got.high).toBeLessThan(0.5);
});

test("an image is arranged for everyone, by keyboard, and taken back", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 1000 });
  const f = await opened(page, {});
  await arrange(f);
  const d = dialog(f);
  await expect(
    d.getByRole("radio", { name: "As in the layout" }),
  ).toBeChecked();
  // Its strip is always whole: there is nothing to say of it.
  await expect(d.getByRole("radio")).toHaveCount(5);
  await d.getByRole("radio", { name: "As in the layout" }).focus();
  await page.keyboard.press("ArrowRight");
  await expect.poll(() => saved(page, "imageAt")).toBe("left");
  await expect(d.getByRole("radio", { name: "Left" })).toBeFocused();
  await expect(d.getByRole("radio", { name: "Half" })).toBeChecked();
  await expect(d.locator(".small-slide .split.at-left")).toHaveCount(1);
  await d.getByRole("radio", { name: "Two thirds" }).press("Space");
  await expect.poll(() => saved(page, "imageSize")).toBe("most");
  await d.getByRole("radio", { name: "Fill it" }).press("Space");
  await expect.poll(() => saved(page, "imageFit")).toBe("fill");

  const eye = d.getByRole("button", { name: /^What stays in view: 50%/ });
  await eye.focus();
  await page.keyboard.press("Shift+ArrowUp");
  await expect.poll(() => saved(page, "imageFocus")).toEqual([50, 40]);
  await expect(
    d.getByRole("button", { name: /40% from the top/ }),
  ).toBeFocused();
  expect(
    (
      await new AxeBuilder({ page: page as never })
        .include(["#ana", "dialog"])
        .analyze()
    ).violations,
  ).toEqual([]);
  await d.getByRole("radio", { name: "Whole" }).press("Space");
  await expect(d.getByRole("button", { name: /^What stays/ })).toHaveCount(0);

  await page.keyboard.press("Escape");
  await expect(d).toHaveCount(0);
  for (const [field, was] of [
    ["imageFit", "fill"],
    ["imageFocus", null],
    ["imageFit", null],
    ["imageSize", null],
    ["imageAt", null],
  ] as const) {
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => saved(page, field)).toEqual(was);
  }
});

test("what must stay in view does, whatever is cut off", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, {
    ...{ imageAt: "top", imageSize: "third", imageFit: "fill" },
    imageFocus: [50, 0],
  });
  /** The colour in the middle of what is seen of it. */
  const middle = async () => {
    await still(f);
    const b = (await photo(f).boundingBox())!;
    const png = await page.screenshot({
      clip: {
        x: b.x + b.width / 2,
        y: b.y + b.height / 2,
        width: 2,
        height: 2,
      },
    });
    return page.evaluate(
      async (url) => {
        const image = new Image();
        image.src = url;
        await image.decode();
        const c = document.createElement("canvas").getContext("2d")!;
        c.drawImage(image, 0, 0);
        const [r, g] = c.getImageData(0, 0, 1, 1).data;
        return r! > g! ? "red" : "green";
      },
      `data:image/png;base64,${png.toString("base64")}`,
    );
  };
  expect(await middle()).toBe("red");
  await change(page, { imageFocus: [50, 100] });
  await expect.poll(middle).toBe("green");
  // Behind the words of a cover too, which has no side.
  await change(page, { layout: "cover", imageFocus: [50, 0] });
  await expect(slideOf(f)).toHaveClass(/as-cover/);
  await expect(f.locator(".split")).toHaveCount(0);
  await expect(photo(f)).toHaveCSS("--focus", "50% 0%");
});

test("points stay where they are on an image on the other side", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, {
    ...{ layout: "points", text: "- 20,20: Menu\n- 80,60: Total" },
    ...{ imageAt: "left", imageSize: "most" },
  });
  const image = (await photo(f).getByRole("img").boundingBox())!;
  const one = f.getByRole("button", { name: "Point 1" });
  const at = (await one.boundingBox())!;
  expect((at.x + at.width / 2 - image.x) / image.width).toBeCloseTo(0.2, 2);
  await one.press("ArrowRight");
  await expect
    .poll(() => saved(page, "text"))
    .toBe("- 21,20: Menu\n- 80,60: Total");
  await arrange(f);
  await expect(
    dialog(f).getByRole("group", { name: "In its place" }),
  ).toHaveCount(0);
});

test("another image has nothing of it that must stay in view", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, { imageAt: "left", imageFocus: [10, 90] });
  await f.locator(".sheet input[type=file]").setInputFiles({
    name: "b.png",
    mimeType: "image/png",
    buffer: Buffer.from(picture(20, 20, [0, 0, 200]), "base64"),
  });
  await f.getByRole("button", { name: "Replace", exact: true }).click();
  await expect.poll(() => saved(page, "imageFocus")).toEqual([50, 50]);
  expect(await saved(page, "imageAt")).toBe("left");
});

test("on a phone, the picture of a layout is that of a large screen", async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  const { ana } = await openOffice(
    page,
    [{ id: "ana", path: "m1/n9" }],
    all({}),
  );
  await ana!.locator('[data-id="n9"]').click();
  await ana!.getByRole("button", { name: "Layout" }).press("Enter");
  const steps = ana!
    .getByRole("radio", { name: "Steps", exact: true })
    .locator(".f-steps > li")
    .first();
  await expect(steps).toHaveCSS("display", "list-item");
});
