/** Two people on one map at once, on what the SDK gives (office#1334). */
import {
  expect,
  test,
  type FrameLocator,
  type Locator,
  type Page,
} from "@playwright/test";
import { openOffice, rewrite, written } from "./office";
import { cards, docs, elements } from "./sample";

const N2 = '[data-id="n2"]';
const text = (page: Page) =>
  page.evaluate(() => window.office.elements.n2?.text);
const field = (f: FrameLocator) => f.getByRole("textbox", { name: "Note" });

async function two(page: Page, options = {}) {
  await page.setViewportSize({ width: 1280, height: 1500 });
  const { ana, ben } = await openOffice(
    page,
    [
      { id: "ana", path: "m1" },
      { id: "ben", path: "m1" },
    ],
    { elements: elements(), docs: docs(), cards: cards(), ...options },
  );
  return { ana: ana!, ben: ben! };
}
async function write(f: FrameLocator) {
  await f.locator(N2).click();
  await f.getByRole("button", { name: "Write", exact: true }).click();
  await expect(field(f)).toBeFocused();
}

test("two people write one note at once, and nobody's words are lost", async ({
  page,
}) => {
  const { ana, ben } = await two(page);
  await write(ana);
  await rewrite(page, ana, "Price");
  await expect.poll(() => text(page)).toBe("Price");
  // Ben has it closed: he sees who writes, and the words as they come.
  await expect(ben.locator(N2)).toContainText("ana is writing");
  await expect(ben.locator(N2)).toContainText("Price");
  const inside = async (what: Locator, of: Locator) => {
    const [a, b] = [(await what.boundingBox())!, (await of.boundingBox())!];
    return (
      a.x >= b.x &&
      a.y >= b.y &&
      a.x + a.width <= b.x + b.width &&
      a.y + a.height <= b.y + b.height
    );
  };
  // Outside its note, it would be cut off.
  expect(await inside(ben.locator(".writes"), ben.locator(N2))).toBe(true);
  await page.screenshot({ path: test.info().outputPath("writes.png") });

  await write(ben);
  await field(ben).press("ControlOrMeta+Home");
  await page.keyboard.type("The ");
  await field(ana).press("ControlOrMeta+End");
  await page.keyboard.type(" in euros");
  await field(ben).focus();
  await page.keyboard.type("new ");
  for (const f of [ana, ben])
    await expect.poll(() => written(f)).toBe("The new Price in euros");
  await expect.poll(() => text(page)).toBe("The new Price in euros");
  await expect(ana.locator(".caret", { hasText: "ben" })).toBeVisible();
  expect(
    await inside(ana.locator(".caret .name"), ana.locator("office-text")),
  ).toBe(true);
  await page.screenshot({ path: test.info().outputPath("carets.png") });

  // Undo is each person's own typing.
  await field(ana).press("ControlOrMeta+z");
  for (const f of [ana, ben])
    await expect.poll(() => written(f)).not.toContain("euros");
  await expect.poll(() => written(ana)).toContain("The new ");
  await field(ana).press("Escape");
  await field(ben).press("Escape");
  await expect(ben.locator(".writes")).toHaveCount(0);
});

test("an open note that two people write settles, and nobody's caret goes out of sight", async ({
  page,
}) => {
  const { ana, ben } = await two(page);
  const sheet = (f: FrameLocator) => f.getByRole("region", { name: /^Note/ });
  const size = (f: FrameLocator) =>
    f.locator(".slide").evaluate((el) => getComputedStyle(el).fontSize);
  for (const f of [ana, ben]) {
    await f.locator(N2).dblclick();
    await sheet(f).getByRole("button", { name: "Write" }).click();
    await expect(field(f)).toBeFocused();
  }
  const before = await size(ben);
  await field(ben).press("ControlOrMeta+End");
  await rewrite(page, ana, "A line of Ana.\n".repeat(40));
  await field(ben).press("ControlOrMeta+End");
  await page.keyboard.type("Ben");
  await expect.poll(() => written(ana)).toContain("Ben");
  await expect.poll(() => size(ben)).not.toBe(before);
  // Ana writes above it: what Ben writes stays in the field he sees.
  await field(ana).press("ControlOrMeta+Home");
  await page.keyboard.type("First. ");
  await expect.poll(() => written(ben)).toContain("First.");
  await field(ben).focus();
  await page.keyboard.type(" here");
  const seen = await ben.locator("office-text").evaluate((el) => {
    const box = (el.shadowRoot ?? el).querySelector('[role="textbox"]')!;
    const all = document.createRange();
    all.selectNodeContents(box);
    all.collapse(false);
    const at = all.getBoundingClientRect();
    const by = el.getBoundingClientRect();
    return at.height === 0 || (at.top >= by.top && at.bottom <= by.bottom + 1);
  });
  expect(seen).toBe(true);
  await field(ana).press("Escape");
  await field(ben).press("Escape");
  await expect(sheet(ben)).toBeVisible();
});

test("Undo takes back what one wrote in a note, and leaves what somebody changed since", async ({
  page,
}) => {
  const { ana, ben } = await two(page);
  const before = await text(page);
  const undo = ana.getByRole("button", { name: "Undo" });
  await expect(undo).toBeDisabled();
  await write(ana);
  await rewrite(page, ana, "Mine");
  await field(ana).press("Escape");
  await expect.poll(() => text(page)).toBe("Mine");
  await ben.locator(N2).click();
  await ben
    .getByRole("group", { name: "Colour" })
    .getByRole("button", { name: "Blue" })
    .click();
  await expect
    .poll(() => page.evaluate(() => window.office.elements.n2!.color))
    .toBe("blue");
  await undo.click();
  await expect.poll(() => text(page)).toBe(before);
  expect(await page.evaluate(() => window.office.elements.n2!.color)).toBe(
    "blue",
  );
  await expect(undo).toBeDisabled();
});

test("a note taken off while one writes in it can be put back, words and all", async ({
  page,
}) => {
  const { ana, ben } = await two(page);
  await write(ana);
  await rewrite(page, ana, "Do not lose me");
  await expect.poll(() => text(page)).toBe("Do not lose me");
  await ben.locator(N2).click();
  await ben.locator(N2).press("Delete");
  await expect(field(ana)).toHaveCount(0);
  await expect(
    ana.getByText("Note: somebody took off what you were writing in"),
  ).toBeVisible();
  await ana
    .locator("office-toast")
    .getByRole("button", { name: "Undo" })
    .click();
  await expect.poll(() => text(page)).toBe("Do not lose me");
});

test("a pointer and a face show who is on this map", async ({ page }) => {
  const { ana, ben } = await two(page);
  const box = (await ana.locator(N2).boundingBox())!;
  await page.mouse.move(box.x + 20, box.y + 20);
  await page.mouse.move(box.x + 30, box.y + 30);
  await expect(ben.locator(".pointer", { hasText: "ana" })).toBeVisible();
  const theirs = (await ben.locator(N2).boundingBox())!;
  await expect
    .poll(async () => {
      const tip = (await ben.locator(".pointer svg").boundingBox())!;
      return Math.hypot(tip.x - theirs.x - 30, tip.y - theirs.y - 30);
    })
    .toBeLessThan(8);
  await expect(ben.getByRole("list", { name: "Also here" })).toContainText(
    "ana",
  );
  await page.screenshot({ path: test.info().outputPath("here.png") });
});
