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
  await expect(sheet.locator("li.task")).toHaveText([
    "Ask Finance",
    "Ask Legal",
  ]);
  await expect(sheet.getByRole("cell", { name: "19" })).toHaveCount(1);
  await expect(sheet.locator("pre")).toHaveText('const a = "<b>";');
  await expect(sheet.locator(".in-office")).toHaveText([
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
  await sheet.locator(".in-office").last().scrollIntoViewIfNeeded();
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
