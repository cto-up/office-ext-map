import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { slideOf } from "./cut";
import { picture } from "./figures.sample";
import { openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";
import { still } from "./still";

const COLORS = [
  ...[
    [200, 30, 30],
    [30, 160, 60],
    [40, 80, 200],
    [230, 190, 40],
  ],
];
const ids = Array.from({ length: 12 }, (_, i) => uuid(70 + i));
const images = Object.fromEntries(
  ids.map((id, i) => [
    id,
    {
      type: "image/png",
      base64: picture(
        ...([
          [40, 30],
          [20, 40],
          [60, 20],
        ][i % 3] as [number, number]),
        COLORS[i % 4]!,
      ),
    },
  ]),
);
const having = (n: number, alt = (i: number) => `Shows ${i + 1}`) => {
  const [first, ...more] = ids
    .slice(0, n)
    .map((image, i) => ({ image, alt: alt(i) }));
  return { image: first?.image, imageAlt: first?.alt, images: more };
};
async function start(page: Page, more: object, office: object = {}) {
  const els: any = elements();
  els.n9 = {
    ...{ type: "note", map: "m1", x: 0, y: 700, w: 260, h: 200 },
    ...{ color: "blue", text: "", ...more },
  };
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1/n9" }], {
    ...{ docs: docs(), cards: cards(), elements: els, images },
    ...office,
  } as any);
  await ana!.locator('[data-id="n9"]').waitFor();
  return ana!;
}
async function opened(page: Page, more: object, office?: object) {
  const f = await start(page, more, office);
  await f.locator('[data-id="n9"]').dblclick();
  await still(f);
  return f;
}
const n9 = (page: Page) =>
  page.evaluate(() => window.office.elements.n9 as any);
const shown = async (page: Page) => {
  const { image, imageAlt, images } = await n9(page);
  return [{ image, alt: imageAlt }, ...(images ?? [])]
    .filter((p) => p.image)
    .map((p) => p.alt);
};
const change = (page: Page, fields: object) =>
  page.evaluate(
    (fields) =>
      window.office.apply([{ op: "patch", id: "n9", fields } as any], "ben"),
    fields,
  );
const added = (page: Page) =>
  page.evaluate(
    () => window.office.calls.filter((c) => c.method === "addImage").length,
  );
const files = (n: number) =>
  Array.from({ length: n }, (_, i) => ({
    name: `${i}.png`,
    mimeType: "image/png",
    buffer: Buffer.from(picture(20, 20, COLORS[i % 4]!), "base64"),
  }));
const dialog = (f: FrameLocator) =>
  f.getByRole("dialog", { name: "Images", exact: true });
const pick = async (f: FrameLocator, name: string) => {
  // By key: Safari gives no focus to a button that is clicked.
  await f
    .locator(".sheet")
    .getByRole("button", { name: "Image", exact: true })
    .press("Enter");
  await f.getByRole("menuitem", { name, exact: true }).click();
};
const boxes = (f: FrameLocator, of: string) =>
  slideOf(f)
    .locator(of)
    .evaluateAll((all) =>
      all.map((x) => x.getBoundingClientRect().toJSON() as DOMRect),
    );

for (const [width, height] of [
  [1400, 860],
  [390, 844],
] as const)
  test(`a gallery fills its slide with 2 to 6 images, at ${width} px`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height });
    const f = await opened(page, { layout: "gallery", ...having(2) });
    for (const n of [2, 3, 4, 5, 6]) {
      await change(page, having(n));
      await expect(slideOf(f).getByRole("img")).toHaveCount(n);
      const all = await boxes(f, ".photo");
      const [left, right] = [
        Math.min(...all.map((b) => b.left)),
        Math.max(...all.map((b) => b.right)),
      ];
      // The last row goes from side to side, as the others do.
      const top = Math.max(...all.map((b) => b.top));
      const last = all.filter((b) => Math.abs(b.top - top) < 2);
      expect(Math.min(...last.map((b) => b.left)), `${n}`).toBeCloseTo(left, 0);
      expect(Math.max(...last.map((b) => b.right)), `${n}`).toBeCloseTo(
        right,
        0,
      );
      expect(new Set(all.map((b) => Math.round(b.height))).size, `${n}`).toBe(
        1,
      );
      const slide = (await slideOf(f).boundingBox())!;
      expect(Math.max(...all.map((b) => b.bottom))).toBeLessThanOrEqual(
        slide.y + slide.height,
      );
    }
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", ".sheet"])
          .analyze()
      ).violations,
    ).toEqual([]);
  });

test("the entries of a list are the captions, in order", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, {
    ...{ layout: "gallery", ...having(3) },
    text: "# Rooms\n\n- Office: the day\n- Hub",
  });
  const cells = slideOf(f).locator(".f-gallery > li");
  await expect(cells).toHaveText([/Office\s*the day/, /Hub/, ""]);
  await expect(
    slideOf(f).getByRole("heading", { name: "Rooms" }),
  ).toBeVisible();
});

for (const [width, all] of [
  [1400, { 2: 1, 5: 2, 12: 3 }],
  [390, { 2: 1, 5: 3, 12: 6 }],
] as const)
  for (const theme of ["paper", "night", "poster"])
    test(`logos are whole, on white, all of one size, in ${theme} at ${width} px`, async ({
      page,
    }) => {
      await page.setViewportSize({ width, height: 860 });
      const f = await opened(page, { layout: "logos", ...having(2) });
      await page.evaluate(
        (theme) =>
          window.office.apply(
            [{ op: "patch", id: "m1", fields: { theme } } as any],
            "ben",
          ),
        theme,
      );
      for (const [n, rows] of Object.entries(all)) {
        await change(page, having(Number(n)));
        const photos = slideOf(f).locator(".photo");
        await expect(photos).toHaveCount(Number(n));
        const at = await boxes(f, ".photo");
        for (const side of ["width", "height"] as const)
          expect(new Set(at.map((b) => Math.round(b[side]))).size, n).toBe(1);
        expect(new Set(at.map((b) => Math.round(b.top))).size, n).toBe(rows);
        await expect(photos.first()).toHaveCSS(
          "background-color",
          "rgb(255, 255, 255)",
        );
        await expect(photos.last().getByRole("img")).toHaveCSS(
          "object-fit",
          "contain",
        );
      }
    });

test("people have their photo: by name, then in order, and are said once", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const alts = ["At her desk", "Léa Martin"];
  const f = await opened(page, {
    layout: "people",
    text: "- Lea Martin: lead\n- Ana: training\n- Ben Ito: support",
    ...having(2, (i) => alts[i]!),
  });
  const cells = slideOf(f).locator(".f-people > li");
  await expect(cells).toHaveCount(3);
  // Described by another spelling of the name: it is still said.
  await expect(cells.nth(0).locator("img")).toHaveAttribute(
    "alt",
    "Léa Martin",
  );
  await expect(cells.nth(1).getByRole("img")).toHaveAttribute(
    "alt",
    "At her desk",
  );
  await expect(cells.nth(2).locator("img")).toHaveCount(0);
  await expect(cells.nth(2)).toContainText("BI");
  await change(page, { images: [{ image: ids[1], alt: "Lea Martin" }] });
  await expect(cells.nth(0).locator("img")).toHaveAttribute("alt", "");
  // With a side, the first is a photo of them all.
  await change(page, { imageAt: "left" });
  await expect(f.locator(".sheet .split > .photo")).toHaveCount(1);
  await expect(slideOf(f).locator(".f-face")).toHaveCount(1);
});

test("the images a layout has no place for are in a row under the words", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, { text: "One\n\ntwo", ...having(4) });
  for (const layout of ["", "title", "statement", "image", "cover"]) {
    await change(page, { layout });
    await expect(slideOf(f)).toHaveClass(
      new RegExp(`as-${layout || "plain"}( |$)`),
    );
    await expect(slideOf(f).locator(".more-pictures img")).toHaveCount(3);
    await expect(slideOf(f).getByRole("img")).toHaveCount(4);
  }
  // Closed, it says how many there are.
  await expect(f.locator('[data-id="n9"] .more-of')).toContainText(
    "3 more images",
  );
});

test("several images are added at once, and each is described", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const f = await opened(page, { text: "One" });
  const field = f.locator(".sheet input[type=file]");
  await field.setInputFiles(files(3));
  await expect(dialog(f)).toBeVisible();
  const said = dialog(f).getByRole("textbox");
  await expect(said).toHaveCount(3);
  await said.nth(1).fill("The second");
  await page.keyboard.press("Tab");
  await expect.poll(() => shown(page)).toEqual(["", "The second", ""]);
  await dialog(f).locator("input[type=file]").setInputFiles(files(2));
  await expect(said).toHaveCount(5);
  await expect(dialog(f).getByText("5 saved, 12 at most")).toBeVisible();
  expect(
    (
      await new AxeBuilder({ page: page as never })
        .include(["#ana", "dialog"])
        .analyze()
    ).violations,
  ).toEqual([]);
});

test("images change places and are taken off by keyboard, and Undo brings one back", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const f = await opened(page, { text: "One", ...having(3) });
  await pick(f, "Images");
  const later = dialog(f).getByRole("button", {
    name: "Image 1: move it later",
  });
  await later.focus();
  await page.keyboard.press("Enter");
  await expect
    .poll(() => shown(page))
    .toEqual(["Shows 2", "Shows 1", "Shows 3"]);
  await expect(
    dialog(f).getByRole("button", { name: "Image 2: move it later" }),
  ).toBeFocused();
  await page.keyboard.press("Enter");
  await expect
    .poll(() => shown(page))
    .toEqual(["Shows 2", "Shows 3", "Shows 1"]);
  await dialog(f)
    .getByRole("button", { name: "Image 1: take it off" })
    .press("Enter");
  await expect.poll(() => shown(page)).toEqual(["Shows 3", "Shows 1"]);
  await expect(dialog(f).getByRole("textbox").first()).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(dialog(f)).toHaveCount(0);
  await page.keyboard.press("ControlOrMeta+z");
  await expect
    .poll(() => shown(page))
    .toEqual(["Shows 2", "Shows 3", "Shows 1"]);
});

test("a twelfth image is kept, and a thirteenth refused before it is sent", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const f = await opened(page, { text: "One", ...having(11) });
  const field = f.locator(".sheet input[type=file]");
  await field.setInputFiles(files(2));
  await expect(f.getByText("and would have 13. None was added.")).toBeVisible();
  expect(await added(page)).toBe(0);
  await field.setInputFiles(files(1));
  await expect.poll(async () => (await shown(page)).length).toBe(12);
  expect(await added(page)).toBe(1);
});

test("one more image takes the place of the only one, or joins it", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const f = await opened(page, { text: "One", ...having(1) });
  await f.locator(".sheet input[type=file]").setInputFiles(files(1));
  await f.getByRole("button", { name: "Keep both" }).click();
  await expect.poll(() => shown(page)).toEqual(["Shows 1", ""]);
  await expect(dialog(f)).toBeVisible();
});

test("images dropped together on the map make a gallery", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const f = await start(page, { text: "One" });
  await f.locator(".canvas").evaluate(
    (el, all) => {
      const dataTransfer = new DataTransfer();
      for (const b of all)
        dataTransfer.items.add(
          new File([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))], "a", {
            type: "image/png",
          }),
        );
      const init = { bubbles: true, cancelable: true, dataTransfer };
      const at = { clientX: 700, clientY: 200 };
      el.dispatchEvent(new DragEvent("dragover", { ...init, ...at }));
      el.dispatchEvent(new DragEvent("drop", { ...init, ...at }));
    },
    files(2).map((x) => x.buffer.toString("base64")),
  );
  await expect(
    dialog(f).getByText("Describing them is optional"),
  ).toBeVisible();
  await expect(dialog(f).getByText("write a list in the note")).toBeVisible();
  await dialog(f).getByRole("button", { name: "Done" }).click();
  await expect(dialog(f)).toHaveCount(0);
  const made = await page.evaluate(() =>
    Object.entries(window.office.elements)
      .filter(([id, e]: any) => e.type === "note" && e.image && id !== "n9")
      .map(([, e]: any) => ({ layout: e.layout, more: e.images.length })),
  );
  expect(made).toEqual([{ layout: "gallery", more: 1 }]);
});

test("one of several that Office no longer has keeps its place, and says so", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const f = await opened(
    page,
    { layout: "gallery", ...having(3) },
    { images: { ...images, [ids[1]!]: "gone" } },
  );
  const cells = slideOf(f).locator(".f-gallery > li");
  await expect(cells).toHaveCount(3);
  await expect(cells.nth(1)).toContainText("The image is no longer here");
  await cells
    .nth(1)
    .getByRole("button", { name: "Take off the image" })
    .click();
  await expect.poll(() => shown(page)).toEqual(["Shows 1", "Shows 3"]);
});

test("an image fills the place it has, up to its edges", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = await opened(page, {
    ...{ text: "One", ...having(2), imageFit: "fill" },
  });
  for (const more of [
    { layout: "cover" },
    { layout: "image" },
    { layout: "title", imageAt: "left" },
    { layout: "steps", text: "- a\n- b", imageAt: "top" },
    { layout: "gallery" },
  ]) {
    await change(page, more);
    await expect(f.locator(`.sheet .as-${more.layout}`)).toHaveCount(1);
    const at = f.locator(".sheet .photo").first();
    const [place, image] = [
      (await at.boundingBox())!,
      (await at.locator("img").boundingBox())!,
    ];
    expect(image.width, more.layout).toBeCloseTo(place.width, 0);
    expect(image.height, more.layout).toBeCloseTo(place.height, 0);
  }
});
