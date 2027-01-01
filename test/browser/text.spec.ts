import AxeBuilder from "@axe-core/playwright";
import { expect, test, type Page } from "@playwright/test";
import { openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";

const PLANS = "Page: Decision: three plans";
const TEXT = `We sell **three plans**, and *nothing else*, from January. It took four interviews, two pricing tests and one long afternoon to agree, and this page says why, and what is still open.

## Why

- Starter is &lt; 10 people
- [Interview notes: Acme](/kb/p/${uuid(1)}) asked for it
- A page you can't open

- [x] Ask Finance
- [ ] Ask Legal

1. First
2. Second

| Plan | Price |
| --- | ---: |
| Starter | 9 |
| Team | 19 |

\`\`\`tasks
board: 1
\`\`\`

\`\`\`js
const a = "<b>";
\`\`\`

> Read [the roadmap](/kb/p/${uuid(7)}) and [our site](https://example.com/a).

![The chart](/kb/images/${uuid(50)}) <img src=x onerror="document.title='broken'"> [bad](javascript:alert(1))

${"One more line to read.\n\n".repeat(20)}`;

async function open(page: Page, markdown = TEXT, unreadable = false) {
  await page.setViewportSize({ width: 1400, height: 900 });
  const all = docs();
  const plans = all.find((d) => d.id === uuid(3))!;
  plans.markdown = markdown;
  plans.unreadable = unreadable;
  plans.excerpt = markdown.replace(/[*_]/g, "").slice(0, 200);
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], {
    docs: all,
    cards: cards(),
    elements: elements(),
  });
  const f = ana!;
  await f
    .getByRole("group", { name: PLANS })
    .dblclick({ position: { x: 60, y: 40 } });
  return { f, sheet: f.getByRole("region", { name: PLANS }) };
}
const calls = (page: Page, method: string) =>
  page.evaluate(
    (m) =>
      window.office.calls.filter((c) => c.method === m).map((c) => c.params),
    method,
  );

test("an open page is read whole, as it is written", async ({ page }) => {
  const { f, sheet } = await open(page);
  await expect(sheet.getByRole("heading", { name: "Why" })).toBeVisible();
  await expect(sheet.locator("strong")).toHaveText("three plans");
  await expect(sheet.getByText("Starter is < 10 people")).toHaveCount(1);
  await expect(sheet.getByRole("checkbox")).toHaveCount(2);
  await expect(sheet.getByRole("checkbox").first()).toBeChecked();
  await expect(sheet.locator(".text-box")).toHaveText([
    /^\s*Ask Finance\s*$/,
    /^\s*Ask Legal\s*$/,
  ]);
  await expect(sheet.getByRole("cell", { name: "19" })).toHaveCount(1);
  await expect(sheet.locator("pre")).toHaveText('const a = "<b>";');
  await expect(sheet.locator(".text-instead")).toHaveText([
    "Live content · shown in Office",
    "The chart · shown in Office",
  ]);
  // What somebody wrote is text: no element comes of it, and no script.
  await expect(sheet.locator("img")).toHaveCount(0);
  await expect(sheet.getByText("onerror")).toHaveCount(1);
  await expect(sheet.getByRole("link")).toHaveText([
    "Interview notes: Acme",
    "the roadmap",
    "our site",
  ]);
  await expect(f.locator(".sheet")).toHaveCount(1);
  await page.screenshot({ path: test.info().outputPath("text.png") });
  expect(
    (
      await new AxeBuilder({ page: page as never })
        .include(["#ana", ".sheet"])
        .analyze()
    ).violations,
  ).toEqual([]);
  await sheet.locator(".text-instead").last().scrollIntoViewIfNeeded();
  await page.screenshot({ path: test.info().outputPath("text-below.png") });
});

test("its links go to a page of the map, to one in Office, and out", async ({
  page,
}) => {
  const { f, sheet } = await open(page);
  await sheet.getByRole("link", { name: "our site" }).click();
  await sheet.getByRole("link", { name: "the roadmap" }).press("Enter");
  await expect.poll(() => calls(page, "openPage")).toEqual([{ id: uuid(7) }]);
  expect(await calls(page, "openLink")).toEqual([
    { url: "https://example.com/a" },
  ]);
  await expect(sheet).toBeVisible();
  await sheet.getByRole("link", { name: "Interview notes: Acme" }).click();
  await expect(
    f.getByRole("region", { name: "Page: Interview notes: Acme" }),
  ).toBeVisible();
  await expect(sheet).toHaveCount(0);
  expect(await calls(page, "openPage")).toHaveLength(1);
});

test("Page down reads to the end before it follows the arrow", async ({
  page,
}) => {
  const { sheet } = await open(page);
  const body = sheet.locator(".body");
  await expect(sheet.getByRole("heading", { name: "Why" })).toBeVisible();
  await page.keyboard.press("PageDown");
  await expect
    .poll(() => body.evaluate((b) => b.scrollTop))
    .toBeGreaterThan(50);
  await expect(sheet).toBeVisible();
});

test("a text too long says so, and one that cannot be read leaves its first lines", async ({
  page,
}) => {
  const { sheet } = await open(page, "A long line of words. ".repeat(5000));
  await expect(sheet.getByText("The rest is too long")).toHaveCount(1);

  const refused = (await open(page, TEXT, true)).sheet;
  await expect(refused.getByText("the rest could not be read")).toBeVisible();
  await expect(refused.locator(".lead")).toContainText("We sell three plans");
});

test.describe("words out of an open page", () => {
  type Frame = Awaited<ReturnType<typeof open>>["f"];
  /** Selects from the start of the one to the end of the other. */
  const choose = (sheet: ReturnType<Frame["getByRole"]>, a: string, b = a) =>
    sheet.locator(".office-text").evaluate(
      (root, [a, b]) => {
        const of = (words: string) =>
          [...root.querySelectorAll("p, li, h3, td, th")].find((el) =>
            el.textContent!.includes(words!),
          )!;
        const range = document.createRange();
        range.setStartBefore(of(a!).firstChild!);
        range.setEndAfter(of(b!).lastChild!);
        of(b!).scrollIntoView({ block: "center" });
        const s = getSelection()!;
        s.removeAllRanges();
        s.addRange(range);
      },
      [a, b],
    );
  const made = (page: Page) =>
    page.evaluate(() => {
      const all = Object.entries(window.office.elements).map(
        ([id, el]) => ({ id, ...el }) as any,
      );
      const arrow = all.filter((e) => e.type === "arrow").at(-1);
      return { arrow, to: all.find((e) => e.id === arrow.to), n: all.length };
    });

  test("are a note with an arrow, and one Undo takes both away", async ({
    page,
  }) => {
    const { f, sheet } = await open(page);
    const before = (await made(page)).n;
    await expect(sheet.locator("table")).toBeVisible();
    await choose(sheet, "Starter is", "Team");
    const bar = sheet.getByRole("group", { name: "What you selected" });
    await bar.getByRole("button", { name: "Note" }).hover();
    await page.screenshot({ path: test.info().outputPath("passage.png") });
    expect(
      (
        await new AxeBuilder({ page: page as never })
          .include(["#ana", ".sheet"])
          .analyze()
      ).violations,
    ).toEqual([]);
    await bar.getByRole("button", { name: "Note" }).click();
    await expect(bar).toHaveCount(0);
    await expect(sheet).toBeVisible();
    await expect.poll(async () => (await made(page)).n).toBe(before + 2);
    const { arrow, to } = await made(page);
    expect(to.type).toBe("note");
    expect(to.text).toContain(
      `- Starter is < 10 people\n- [Interview notes: Acme](/kb/p/${uuid(1)}) asked for it`,
    );
    expect(to.text).toContain("- [x] Ask Finance\n- [ ] Ask Legal");
    expect(to.text).toContain("| Plan | Price |\n| --- | ---: |");
    const from = await page.evaluate(
      (id) => (window.office.elements[id] as any).ref,
      arrow.from,
    );
    expect(from).toBe(uuid(3));
    await f.getByRole("button", { name: "Undo" }).last().click();
    await expect.poll(async () => (await made(page)).n).toBe(before);
  });

  test("too many are no note, but still a new page under this one", async ({
    page,
  }) => {
    const long = "Twenty letters here. ".repeat(100).trim();
    const { f, sheet } = await open(page, `First.\n\n${long}\n\nLast.`);
    await choose(sheet, "Twenty");
    const bar = sheet.getByRole("group", { name: "What you selected" });
    await expect(bar.getByRole("button", { name: "Note" })).toBeDisabled();
    await expect(bar).toContainText(
      "A note has 2,000 characters at most, this has 2,099.",
    );
    await bar.getByRole("button", { name: "New page" }).click();
    await expect(
      f.getByText("“Written in Office” is on the map"),
    ).toBeVisible();
    expect((await calls(page, "action"))[0]).toEqual({
      name: "pages.create",
      args: {
        title: "",
        markdown: long,
        notebooks: "shared",
        parentId: uuid(3),
      },
    });
    await expect(sheet).toBeVisible();
    const { arrow, to } = await made(page);
    expect([to.type, arrow.to]).toEqual(["page", to.id]);
  });

  test("are chosen and taken with the keys alone", async ({ page }) => {
    const { sheet } = await open(page);
    const bar = sheet.getByRole("group", { name: "What you selected" });
    await expect(sheet.getByRole("heading", { name: "Why" })).toBeVisible();
    await sheet.locator(".body").focus();
    await page.keyboard.press("Shift+ArrowDown");
    await expect(bar).toBeVisible();
    await page.keyboard.press("Escape");
    await expect(bar).toHaveCount(0);
    await expect(sheet).toBeVisible();
    await page.keyboard.press("Shift+ArrowDown");
    for (let i = 0; i < 12; i++) await page.keyboard.press("Shift+ArrowDown");
    await expect
      .poll(() => sheet.locator(".body").evaluate((b) => b.scrollTop))
      .toBeGreaterThan(0);
    for (let i = 0; i < 11; i++) await page.keyboard.press("Shift+ArrowUp");
    await expect(bar).toBeVisible();
    await page.keyboard.press("Enter");
    await expect(bar.getByRole("button", { name: "Note" })).toBeFocused();
    expect(await sheet.evaluate((el) => el.closest(".canvas")!.scrollTop)).toBe(
      0,
    );
    await page.keyboard.press("Enter");
    await expect
      .poll(async () => (await made(page)).to.text)
      .toMatch(/^We sell \*\*three plans\*\*[^]*\n\n## Why$/);
    await expect(sheet.locator(".body")).toBeFocused();
  });

  test("are dragged out of it, to where they are dropped", async ({ page }) => {
    const { f, sheet } = await open(page);
    // Once it is open and still.
    await sheet.locator("strong").hover();
    await sheet.locator("strong").evaluate((el) => {
      getSelection()!.selectAllChildren(el);
    });
    const at = (await sheet.locator("strong").boundingBox())!;
    const canvas = (await f.locator(".canvas").boundingBox())!;
    await page.mouse.move(at.x + at.width / 2, at.y + at.height / 2);
    await page.mouse.down();
    // A Mac takes words along only once the press has lasted a little.
    const since = await page.evaluate(() => performance.now());
    await page.waitForFunction((t) => performance.now() - t > 250, since);
    await page.mouse.move(at.x, at.y + 80, { steps: 5 });
    // The map steps back, so that there is room around the page.
    const left = async () => (await sheet.boundingBox())!.x - canvas.x;
    await expect.poll(left).toBeGreaterThan(150);
    await page.mouse.move(canvas.x + 60, canvas.y + canvas.height / 2, {
      steps: 8,
    });
    await page.mouse.up();
    await expect
      .poll(async () => (await made(page)).to.text)
      .toBe("**three plans**");
    // And comes back to the page, with its thin edge.
    await expect.poll(left).toBeCloseTo(20, 0);
  });
});

test.describe("by touch", () => {
  test.use({ hasTouch: true });
  test("a passage is a note at one tap", async ({ page }) => {
    const { sheet } = await open(page);
    await expect(sheet.locator("strong")).toBeVisible();
    await sheet.locator("strong").evaluate((el) => {
      getSelection()!.selectAllChildren(el);
    });
    await sheet
      .getByRole("group", { name: "What you selected" })
      .getByRole("button", { name: "Note" })
      .tap();
    await expect
      .poll(() =>
        page.evaluate(() =>
          Object.values(window.office.elements).some(
            (e: any) => e.text === "**three plans**",
          ),
        ),
      )
      .toBe(true);
  });
});

test("an open page is written beside the map, and read again where one was", async ({
  page,
}) => {
  const { sheet } = await open(page);
  const body = sheet.locator(".body");
  await expect(sheet.getByRole("heading", { name: "Why" })).toBeVisible();
  await sheet.getByRole("button", { name: "Write", exact: true }).click();
  await expect
    .poll(() => calls(page, "openPage"))
    .toEqual([{ id: uuid(3), write: true }]);
  await expect(sheet).toBeVisible();
  await body.focus();
  await page.keyboard.press("e");
  await expect.poll(() => calls(page, "openPage")).toHaveLength(2);

  await body.evaluate((b) => (b.scrollTop = 200));
  await page.evaluate((id) => {
    const doc = window.office.docs.find((d) => d.id === id)!;
    doc.title = "Decision: four plans";
    doc.markdown = doc.markdown!.replace("Ask Legal", "Ask the lawyers");
    window.office.refresh();
  }, uuid(3));
  const now = page
    .frameLocator("#ana")
    .frameLocator("iframe")
    .getByRole("region", { name: "Page: Decision: four plans" });
  await expect(now.getByText("Ask the lawyers")).toBeVisible();
  expect(await now.locator(".body").evaluate((b) => b.scrollTop)).toBe(200);
});
