import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { openOffice, type Kept, type Person } from "./office";
import { cards, docs } from "./sample";
import { still } from "./still";

const A = "30000000-0000-4000-8000-0000000000a0";
const OLD = "30000000-0000-4000-8000-0000000000a1";
const map = { m1: { type: "map", name: "Plan", order: 1 } };
const note = (text: string, x: number, more: object = {}) => ({
  type: "note",
  map: "m1",
  x,
  y: 0,
  w: 300,
  h: 220,
  text,
  color: "yellow",
  ...more,
});
/** A PNG of that size, in two colours. */
const png = (page: Page, w = 400, h = 200, color = "#2a6") =>
  page.evaluate(
    ([w, h, color]) => {
      const c = document.createElement("canvas");
      c.width = w;
      c.height = h;
      const g = c.getContext("2d")!;
      g.fillStyle = color;
      g.fillRect(0, 0, w, h);
      g.fillStyle = "#fff";
      g.fillRect(w / 4, h / 4, w / 2, h / 2);
      return c.toDataURL("image/png").split(",")[1]!;
    },
    [w, h, color] as const,
  );
async function open(
  page: Page,
  more: object,
  {
    people = [{ id: "ana", path: "m1", locale: "en-GB" }] as Person[],
    size = { width: 1400, height: 900 },
    canEdit = true,
    images = undefined as Record<string, Kept> | undefined,
    base = map as object,
  } = {},
) {
  await page.setViewportSize(size);
  const kept = images ?? {
    [A]: { type: "image/png", base64: await png(page) },
    [OLD]: "gone" as const,
  };
  return openOffice(page, people, {
    docs: docs(),
    cards: cards(),
    elements: { ...base, ...more } as any,
    images: kept,
    canEdit,
  });
}
const el = (page: Page, id: string) =>
  page.evaluate((id) => window.office.elements[id] as any, id);
const notes = (page: Page) =>
  page.evaluate(() =>
    Object.entries(window.office.elements)
      .filter(([, e]) => e.type === "note")
      .map(([id, e]) => ({ id, ...(e as any) })),
  );
const box = (f: FrameLocator, id: string) => f.locator(`[data-id="${id}"]`);
const undo = (f: FrameLocator) =>
  f.getByRole("button", { name: "Undo", exact: true }).first().click();

/** Pastes files as the browser would, on what has the focus; or drops them. */
async function give(
  page: Page,
  f: FrameLocator,
  how: "paste" | "drop",
  files: { base64: string; type?: string }[],
  { on = "", at = [0, 0], text = "" } = {},
) {
  await f.locator("body").evaluate(
    (_, { how, files, on, at, text }) => {
      const data = new DataTransfer();
      for (const { base64, type = "image/png" } of files)
        data.items.add(
          new File(
            [Uint8Array.from(atob(base64), (c) => c.charCodeAt(0))],
            "a",
            {
              type,
            },
          ),
        );
      if (text) data.setData("text/plain", text);
      const to = on
        ? document.querySelector(on)!
        : (document.activeElement ?? document.body);
      const init = { bubbles: true, cancelable: true };
      if (how === "paste")
        return to.dispatchEvent(
          new ClipboardEvent("paste", { ...init, clipboardData: data }),
        );
      const where = {
        ...init,
        dataTransfer: data,
        clientX: at[0],
        clientY: at[1],
      };
      to.dispatchEvent(new DragEvent("dragover", where));
      to.dispatchEvent(new DragEvent("drop", where));
    },
    { how, files, on, at, text },
  );
}

test("pasted, an image makes a note, which asks what it shows", async ({
  page,
}) => {
  const f = (await open(page, {})).ana!;
  const base64 = await png(page);
  await give(page, f, "paste", [{ base64 }]);
  const field = f.getByRole("textbox", { name: "What the image shows" });
  await expect(field).toBeFocused();
  await page.keyboard.type("Our prices");
  await page.keyboard.press("Enter");
  await expect(f.getByRole("img", { name: "Our prices" })).toBeVisible();
  const [made] = await notes(page);
  expect(made).toMatchObject({ imageAlt: "Our prices", text: "", w: 320 });
  expect(made.image).toHaveLength(36);
  expect(JSON.stringify(made).length).toBeLessThan(400);
  await expect(box(f, made.id)).toBeFocused();
  await expect(box(f, made.id)).toHaveAttribute(
    "aria-label",
    "Note: Our prices",
  );
  await page.screenshot({ path: test.info().outputPath("pasted.png") });
  await undo(f);
  await expect.poll(async () => (await notes(page))[0].imageAlt).toBeFalsy();
  await undo(f);
  await expect.poll(async () => (await notes(page)).length).toBe(0);
});

test("a description may be left empty, and written later by keyboard", async ({
  page,
}) => {
  const f = (await open(page, { n1: note("Words", 0) })).ana!;
  await box(f, "n1").click();
  await give(page, f, "paste", [{ base64: await png(page) }]);
  await expect(
    f.getByRole("textbox", { name: "What the image shows" }),
  ).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(box(f, "n1").getByRole("img", { name: "Image" })).toBeVisible();
  const menu = f.getByRole("button", { name: "Image", exact: true });
  await menu.focus();
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await page.keyboard.type("A plan");
  await page.keyboard.press("Enter");
  await expect.poll(async () => (await el(page, "n1")).imageAlt).toBe("A plan");
});

test("dropped on an empty place it makes a note there; on a note, it goes above its words", async ({
  page,
}) => {
  const f = (await open(page, { n1: note("Some words", 0) })).ana!;
  await box(f, "n1").waitFor();
  await still(f);
  const base64 = await png(page);
  await give(page, f, "drop", [{ base64 }], { on: ".canvas", at: [200, 200] });
  await expect.poll(async () => (await notes(page)).length).toBe(2);
  const made = (await notes(page)).find((n) => n.id !== "n1")!;
  const at = (await box(f, made.id).boundingBox())!;
  const top = (await f.locator(".canvas").boundingBox())!;
  expect(Math.abs(at.x + at.width / 2 - 200)).toBeLessThan(4);
  expect(Math.abs(at.y - top.y + at.height / 2 - (200 - top.y))).toBeLessThan(
    4,
  );

  await give(page, f, "drop", [{ base64 }], { on: '[data-id="n1"]' });
  const image = box(f, "n1").getByRole("img");
  await expect(image).toBeVisible();
  const words = (await box(f, "n1").getByText("Some words").boundingBox())!;
  const drawn = (await image.boundingBox())!;
  expect(drawn.y + drawn.height).toBeLessThanOrEqual(words.y + 1);
  expect((await el(page, "n1")).text).toBe("Some words");
  // No more than the two of them take.
  const { h } = await el(page, "n1");
  expect(h).toBeLessThanOrEqual(220);
  await page.screenshot({ path: test.info().outputPath("dropped.png") });
});

test("a file is chosen from the bar, and from an open note", async ({
  page,
}) => {
  const f = (await open(page, { n1: note("One", 0), n2: note("Two", 400) }))
    .ana!;
  const buffer = Buffer.from(await png(page), "base64");
  const file = { name: "a.png", mimeType: "image/png", buffer };
  await box(f, "n1").click();
  let chooser = page.waitForEvent("filechooser");
  await f.getByRole("button", { name: "Add an image" }).click();
  await (await chooser).setFiles(file);
  await expect(box(f, "n1").getByRole("img")).toBeVisible();
  await page.keyboard.press("Escape");
  await box(f, "n2").dblclick();
  const sheet = f.getByRole("region", { name: "Note: Two" });
  chooser = page.waitForEvent("filechooser");
  await sheet.getByRole("button", { name: "Add an image" }).click();
  await (await chooser).setFiles(file);
  await expect(sheet.getByRole("img")).toBeVisible();
  const field = f.getByRole("textbox", { name: "What the image shows" });
  await expect(field).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("open.png") });
  await field.fill("Two squares");
  await field.press("Enter");
  await expect(sheet.getByRole("img", { name: "Two squares" })).toBeVisible();
});

test("on a phone, an image is chosen by touch", async ({ browser }) => {
  const page = await browser.newPage({ hasTouch: true });
  const f = (
    await open(
      page,
      { n1: note("One", 0) },
      {
        size: { width: 390, height: 844 },
        people: [{ id: "ana", path: "m1/map/n1", locale: "fr-FR" }],
      },
    )
  ).ana!;
  await f.getByRole("button", { name: "Carte", exact: true }).tap();
  await box(f, "n1").tap();
  const chooser = page.waitForEvent("filechooser");
  await f.getByRole("button", { name: "Ajouter une image" }).tap();
  await (
    await chooser
  ).setFiles({
    name: "a.png",
    mimeType: "image/png",
    buffer: Buffer.from(await png(page), "base64"),
  });
  await expect(
    f.getByRole("textbox", { name: "Ce que montre l'image" }),
  ).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("phone.png") });
  await page.close();
});

test("larger, open or from afar, it is whole and never stretched", async ({
  page,
}) => {
  const f = (
    await open(page, {
      n1: note("Under it", 0, { image: A, w: 420, h: 200 }),
      n2: note("With an icon", 500, { image: A, icon: "idea" }),
      far: note("Far", 9000),
    })
  ).ana!;
  const image = box(f, "n1").getByRole("img");
  await expect(image).toBeVisible();
  await expect(image).toHaveCSS("object-fit", "contain");
  // The whole map is on the screen: seen from afar.
  await still(f);
  await expect(f.locator(".canvas")).toHaveClass(/far/);
  await expect(box(f, "n1").locator(".words")).toHaveCSS("opacity", "0");
  await expect(box(f, "n2").locator("img")).toHaveCSS("opacity", "0");
  await expect(box(f, "n2").locator(".mark")).toHaveCSS("opacity", "1");
  await page.screenshot({ path: test.info().outputPath("far.png") });
  await box(f, "n1").focus();
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  const sheet = f.getByRole("region", { name: "Note: Under it" });
  const open_ = sheet.getByRole("img");
  await expect(open_).toBeVisible();
  await still(f);
  const b = (await open_.boundingBox())!;
  expect(Math.abs(b.width / b.height - 2)).toBeLessThan(0.05);
  await page.keyboard.press("Escape");
  await still(f);
  await page.screenshot({ path: test.info().outputPath("near.png") });
});

test("a note that has one asks before another takes its place", async ({
  page,
}) => {
  const f = (
    await open(page, {
      n1: note("Words", 0, { image: A, imageAlt: "The first" }),
    })
  ).ana!;
  await box(f, "n1").click();
  const base64 = await png(page, 100, 300, "#a26");
  await give(page, f, "paste", [{ base64 }]);
  const ask = f.getByRole("dialog", {
    name: "Replace the image, or keep both?",
  });
  await ask.getByRole("button", { name: "Cancel" }).click();
  expect((await el(page, "n1")).image).toBe(A);
  await give(page, f, "paste", [{ base64 }]);
  await ask.getByRole("button", { name: "Replace" }).click();
  await expect.poll(async () => (await el(page, "n1")).image).not.toBe(A);
  await expect.poll(async () => (await el(page, "n1")).imageAlt).toBe("");
  await page.keyboard.press("Escape");
  // Words written since stay.
  await page.evaluate(() =>
    window.office.apply(
      [{ op: "patch", id: "n1", fields: { text: "Later words" } }],
      "ben",
    ),
  );
  await undo(f);
  await expect.poll(async () => (await el(page, "n1")).image).toBe(A);
  expect(await el(page, "n1")).toMatchObject({
    imageAlt: "The first",
    text: "Later words",
  });
});

test("taken off, then Undo: the image is back, and words written since stay", async ({
  page,
}) => {
  const f = (
    await open(page, { n1: note("Words", 0, { image: A, imageAlt: "Shown" }) })
  ).ana!;
  await box(f, "n1").click();
  await f.getByRole("button", { name: "Image", exact: true }).click();
  await f.getByRole("menuitem", { name: "Take off the image" }).click();
  await expect(box(f, "n1").getByRole("img")).toHaveCount(0);
  expect(await el(page, "n1")).toMatchObject({ image: "", imageAlt: "" });
  await page.evaluate(() =>
    window.office.apply(
      [{ op: "patch", id: "n1", fields: { text: "Since" } }],
      "ben",
    ),
  );
  await undo(f);
  await expect(box(f, "n1").getByRole("img", { name: "Shown" })).toBeVisible();
  expect((await el(page, "n1")).text).toBe("Since");
});

test("a deleted note, several or a group come back with their images", async ({
  page,
}) => {
  const f = (
    await open(page, {
      n1: note("One", 0, { image: A, imageAlt: "Shown" }),
      n2: note("Two", 400, { image: A }),
      a1: { type: "arrow", map: "m1", from: "n1", to: "n2", label: "so" },
    })
  ).ana!;
  await box(f, "n1").click();
  await page.keyboard.press("Delete");
  await expect(box(f, "n1")).toHaveCount(0);
  await expect(
    box(f, "n2").getByRole("img"),
    "two notes, one image",
  ).toBeVisible();
  await undo(f);
  await expect(box(f, "n1").getByRole("img", { name: "Shown" })).toBeVisible();
  expect(await el(page, "a1")).toMatchObject({ from: "n1", to: "n2" });

  await box(f, "n2").click();
  await box(f, "n1").click({ modifiers: ["Shift"] });
  await page.keyboard.press("Delete");
  await expect.poll(async () => (await notes(page)).length).toBe(0);
  await undo(f);
  await expect(f.locator(".thing").getByRole("img")).toHaveCount(2);
});

test("deleted by Ana while Ben has it open, it goes, and her Undo brings it back whole", async ({
  page,
}) => {
  const { ana, ben } = await open(
    page,
    { n1: note("Shared", 0, { image: A }) },
    {
      people: [
        { id: "ana", path: "m1", locale: "en-GB" },
        { id: "ben", path: "m1", locale: "en-GB" },
      ],
      size: { width: 1200, height: 1400 },
    },
  );
  await box(ben!, "n1").dblclick();
  await expect(
    ben!.getByRole("region", { name: "Note: Shared" }),
  ).toBeVisible();
  await box(ana!, "n1").click();
  await page.keyboard.press("Delete");
  await expect(ben!.locator(".sheet")).toHaveCount(0);
  await undo(ana!);
  await expect(box(ben!, "n1").getByRole("img")).toBeVisible();
});

test("deleted while its image is on its way, the note stays deleted and one is told", async ({
  page,
}) => {
  const f = (await open(page, { n1: note("Words", 0) })).ana!;
  await box(f, "n1").click();
  await page.evaluate(() => {
    window.office.hold = new Promise((r) => ((window as any).go = r));
  });
  await give(page, f, "paste", [{ base64: await png(page) }]);
  await expect(f.getByText("Adding the image…")).toBeVisible();
  await page.evaluate(() =>
    window.office.apply([{ op: "del", id: "n1" }], "ben"),
  );
  await expect(box(f, "n1")).toHaveCount(0);
  await page.evaluate(() => (window as any).go());
  await expect(
    f.getByText("The note was deleted, so your image was not added."),
  ).toBeVisible();
  await expect(f.getByText("Adding the image…")).toHaveCount(0);
  expect(await notes(page)).toEqual([]);
});

test("a deleted map takes the ids of its images with it", async ({ page }) => {
  const f = (await open(page, { n1: note("Words", 0, { image: A }) })).ana!;
  await f.getByRole("button", { name: "More", exact: true }).first().click();
  await f.getByRole("menuitem", { name: "Delete the map" }).click();
  await f
    .getByRole("dialog")
    .getByRole("button", { name: "Delete the map" })
    .click();
  await expect
    .poll(() => page.evaluate(() => JSON.stringify(window.office.elements)))
    .toBe("{}");
});

test("an image Office no longer has says so, and is taken off", async ({
  page,
}) => {
  const f = (await open(page, { n1: note("Kept words", 0, { image: OLD }) }))
    .ana!;
  const n1 = box(f, "n1");
  await expect(n1.getByText("The image is no longer here")).toBeVisible();
  await expect(n1.getByText("Kept words")).toBeVisible();
  await page.screenshot({ path: test.info().outputPath("gone.png") });
  await n1.getByRole("button", { name: "Take off the image" }).click();
  await expect(n1.getByText("The image is no longer here")).toHaveCount(0);
  expect((await el(page, "n1")).image).toBe("");
});

test("what is no image is refused in words, and so is one image too many", async ({
  page,
}) => {
  const f = (await open(page, { n1: note("Words", 0) })).ana!;
  await box(f, "n1").waitFor();
  const base64 = await png(page);
  await give(page, f, "drop", [{ base64, type: "application/pdf" }], {
    on: ".canvas",
  });
  await expect(f.getByText("Only a PNG, a JPEG")).toBeVisible();
  const calls = () =>
    page.evaluate(
      () => window.office.calls.filter((c) => c.method === "addImage").length,
    );
  await give(
    page,
    f,
    "drop",
    Array.from({ length: 13 }, () => ({ base64 })),
    { on: ".canvas" },
  );
  await expect(
    f.getByText("12 images at most, and would have 13. None was added."),
  ).toBeVisible();
  expect(await calls()).toBe(0);
  await give(page, f, "drop", [{ base64: btoa("nothing") }], { on: ".canvas" });
  await expect(f.getByText("This file is not an image.")).toBeVisible();
  // Beside the map, a file must not take the place of the page.
  const stays = await f.locator(".top").evaluate((top) => {
    const e = new DragEvent("drop", {
      bubbles: true,
      cancelable: true,
      dataTransfer: new DataTransfer(),
    });
    e.dataTransfer!.items.add(new File(["a"], "a"));
    top.dispatchEvent(e);
    return e.defaultPrevented;
  });
  expect(stays).toBe(true);
  expect((await notes(page)).length).toBe(1);
});

test("while one writes, words copied with their picture are pasted as words", async ({
  page,
}) => {
  const f = (await open(page, { n1: note("", 0) })).ana!;
  await box(f, "n1").click();
  await f.getByRole("button", { name: "Write", exact: true }).click();
  await expect(f.getByRole("textbox", { name: "Note" })).toBeFocused();
  const base64 = await png(page);
  await give(page, f, "paste", [{ base64 }], { text: "Copied" });
  await give(page, f, "paste", [{ base64 }]);
  await expect.poll(async () => (await el(page, "n1")).image).toHaveLength(36);
  await expect(f.getByRole("textbox", { name: "Note" })).toBeFocused();
  const sent = await page.evaluate(
    () => window.office.calls.filter((c) => c.method === "addImage").length,
  );
  expect(sent).toBe(1);
});

test("who may only read sees the images, and adds none", async ({ page }) => {
  const f = (
    await open(page, { n1: note("Words", 0, { image: A }) }, { canEdit: false })
  ).ana!;
  await expect(box(f, "n1").getByRole("img")).toBeVisible();
  await box(f, "n1").click();
  await give(page, f, "paste", [{ base64: await png(page) }]);
  await expect(
    f.getByRole("button", { name: "Image", exact: true }),
  ).toHaveCount(0);
  const sent = await page.evaluate(() =>
    window.office.calls.some((c) => c.method === "addImage"),
  );
  expect(sent).toBe(false);
});

test("an image out of sight is asked for when one comes to it", async ({
  page,
}) => {
  const f = (
    await open(page, {
      n1: note("Here", 0),
      a1: { type: "arrow", map: "m1", from: "n1", to: "n2", label: "" },
      n2: note("There", 200_000, { image: A }),
    })
  ).ana!;
  await box(f, "n1").waitFor();
  await still(f);
  const asked = () =>
    page.evaluate(
      () => window.office.calls.filter((c) => c.method === "images").length,
    );
  expect(await asked()).toBe(0);
  await box(f, "n2").focus();
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await expect(
    f.getByRole("region", { name: "Note: There" }).getByRole("img"),
  ).toBeVisible();
  expect(await asked()).toBe(1);
});

test("60 images are asked for once, 20 at a time, and the map moves at full speed", async ({
  page,
  browserName,
}) => {
  const base64 = await png(page, 1600, 1000);
  const images: Record<string, Kept> = {};
  const all: Record<string, object> = { n0: note("Start", 0) };
  for (let i = 0; i < 60; i++) {
    const id = `30000000-0000-4000-8000-${String(1000 + i).padStart(12, "0")}`;
    images[id] = { type: "image/png", base64 };
    all[`p${i}`] = note(`Image ${i}`, (i % 10) * 340, {
      y: 300 + Math.floor(i / 10) * 260,
      image: id,
    });
  }
  const f = (
    await open(page, all, {
      images,
      people: [{ id: "ana", path: "m1/map/n0", locale: "en-GB" }],
    })
  ).ana!;
  await box(f, "n0").waitFor();
  await still(f);
  const asked = () =>
    page.evaluate(() =>
      window.office.calls
        .filter((c) => c.method === "images")
        .map((c) => c.params.ids as string[]),
    );
  await expect(box(f, "p0").getByRole("img")).toBeVisible();
  await expect(f.locator(".thing").getByRole("img")).toHaveCount(60);
  await still(f);
  const calls = await asked();
  expect(Math.max(...calls.map((ids) => ids.length))).toBeLessThanOrEqual(20);
  expect(new Set(calls.flat()).size).toBe(60);
  expect(calls.flat()).toHaveLength(60);

  const frames = await f.locator(".canvas").evaluate(async (canvas) => {
    const times: number[] = [];
    let last = await new Promise<number>(requestAnimationFrame);
    for (let i = 0; i < 90; i++) {
      canvas.dispatchEvent(
        new WheelEvent("wheel", {
          deltaX: i % 2 ? 12 : 4,
          deltaY: 6,
          bubbles: true,
          cancelable: true,
        }),
      );
      const now = await new Promise<number>(requestAnimationFrame);
      times.push(now - last);
      last = now;
    }
    return times.sort((a, b) => a - b);
  });
  const median = frames[45]!;
  console.log(browserName, "60 images: median", median, "slowest", frames[89]);
  expect(median).toBeLessThan(17.5);
});
