import { expect, test } from "@playwright/test";
import { inner, openOffice, uuid, type Doc } from "./office";
import { cards, docs, elements } from "./sample";

test.use({ viewport: { width: 1280, height: 800 } });
const all = () => ({ elements: elements(), docs: docs(), cards: cards() });
const many = (n: number, to: (i: number) => string[]): Doc[] =>
  Array.from({ length: n }, (_, i) => ({
    id: uuid(i + 1),
    title: `Page ${String(i + 1).padStart(4, "0")}`,
    notebook: i % 2 ? "Odd" : "Even",
    excerpt: "",
    to: to(i),
  }));

test("around a page: its two sides, the next one, Back, and the plus with an arrow", async ({
  page,
}) => {
  const { ana } = await openOffice(
    page,
    [{ id: "ana", path: "m1/plans" }],
    all(),
  );
  await ana!
    .getByRole("navigation")
    .getByRole("button", { name: "Links" })
    .click();
  await expect
    .poll(() => page.evaluate(() => window.office.paths.ana))
    .toBe(`m1/links/${uuid(3)}`);
  await expect(
    ana!.getByRole("heading", { name: "Decision: three plans" }),
  ).toBeVisible();
  const from = ana!.locator("section.from");
  await expect(from.getByRole("listitem")).toHaveCount(1);
  // On the map first, then by title; what is closed is not even counted.
  await expect(ana!.locator("section.to").getByRole("listitem")).toContainText([
    "Interview notes: Acme",
    "Price list 2026",
  ]);
  await expect(ana!.locator("body")).not.toContainText("Secret");

  await from
    .getByRole("button", { name: "Add Roadmap, first quarter to the map" })
    .click();
  await expect(from.getByText("On the map")).toBeVisible();
  const arrow = () =>
    page.evaluate((ref) => {
      const all = Object.entries(window.office.elements);
      const id = all.find(([, x]) => x.ref === ref)?.[0];
      return all.find(([, x]) => x.type === "arrow" && x.from === id)?.[1];
    }, uuid(7));
  await expect.poll(arrow).toMatchObject({ to: "plans", map: "m1" });

  await from.getByRole("button", { name: /^Roadmap/ }).click();
  await expect(
    ana!.getByRole("heading", { name: "Roadmap, first quarter" }),
  ).toBeVisible();
  await expect(ana!.getByText("No page links to it yet.")).toBeVisible();
  await expect(ana!.getByText("type [[ and its title")).toBeVisible();
  await page.evaluate(
    (id) => window.office.goTo("ana", `m1/links/${id}`),
    uuid(3),
  );
  await expect(
    ana!.getByRole("heading", { name: "Decision: three plans" }),
  ).toBeVisible();
});

test("100 on a side are shown, and the 101st is said", async ({ page }) => {
  for (const n of [100, 101]) {
    const pages = many(n + 1, (i) => (i ? [uuid(1)] : []));
    const { ana } = await openOffice(
      page,
      [{ id: "ana", path: `m1/links/${uuid(1)}` }],
      { ...all(), docs: pages },
    );
    await expect(
      ana!.locator("section.from").getByRole("listitem"),
    ).toHaveCount(100);
    await expect(ana!.getByText("More than 100")).toHaveCount(n - 100);
  }
});

test("the whole team: a dot chosen, its panel, the filters, and the same as a list", async ({
  page,
}) => {
  const { ana } = await openOffice(
    page,
    [{ id: "ana", path: "m1/links" }],
    all(),
  );
  // It looks for a dot by some 100 clicks.
  test.slow();
  const picture = ana!.getByRole("img", { name: "7 pages and 4 links" });
  await expect(picture).toBeVisible();
  const dots = async () => {
    const at = (await picture.boundingBox())!;
    // Through the frame element, each call would read the whole page in it.
    const inside = await inner(page);
    for (let y = 40; y < at.height - 60; y += 30)
      for (let x = 60; x < at.width - 60; x += 30) {
        await inside
          .getByRole("img", { name: "7 pages and 4 links" })
          .click({ position: { x, y } });
        if (await inside.locator(".about").count()) return;
      }
  };
  await dots();
  await expect(ana!.locator(".about")).toBeVisible();
  await expect(
    ana!.getByText("Dark dots link to the selected page."),
  ).toBeVisible();

  await ana!.getByRole("button", { name: "As a list" }).click();
  await expect(ana!.getByRole("listitem").first()).toContainText(
    "Decision: three plans",
  );
  await expect(ana!.getByRole("listitem").last()).toContainText("No link");
  await ana!.getByRole("button", { name: "Pages without links" }).click();
  await expect(ana!.getByRole("listitem")).toHaveCount(2);
  await ana!.getByRole("button", { name: "All notebooks" }).click();
  await ana!.getByRole("menuitemcheckbox", { name: "People" }).click();
  await page.keyboard.press("Escape");
  await expect(ana!.getByRole("listitem")).toHaveCount(1);
  await ana!
    .getByRole("button", { name: "Add Alone in its notebook to the map" })
    .click();
  await expect(ana!.getByRole("listitem")).toContainText("On the map");
  await ana!.getByRole("button", { name: /^Alone in its notebook/ }).click();
  await expect(
    ana!.getByRole("heading", { name: "Alone in its notebook" }),
  ).toBeVisible();
});

test("a team without a page, and one with more than 1,000", async ({
  page,
}) => {
  let { ana } = await openOffice(page, [{ id: "ana", path: "m2/links" }], {
    elements: elements(),
  });
  await expect(ana!.getByText("to write the first.")).toBeVisible();
  ({ ana } = await openOffice(page, [{ id: "ana", path: "m2/links" }], {
    ...all(),
    truncated: true,
  }));
  await expect(
    ana!.getByText("The 1,000 pages changed last are shown."),
  ).toBeVisible();
});

test("1,000 pages and 5,000 links are placed in 3 seconds on a slow computer, which still answers", async ({
  page,
  browserName,
}) => {
  const pages = many(1000, (i) =>
    [1, 7, 31, 100, 333].map((k) => uuid(((i * k + k) % 1000) + 1)),
  );
  if (browserName === "chromium") {
    const cdp = await page.context().newCDPSession(page);
    await cdp.send("Emulation.setCPUThrottlingRate", { rate: 4 });
  }
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1/outline" }], {
    ...all(),
    docs: pages,
  });
  await ana!.getByRole("heading", { name: "What we decided" }).waitFor();
  const frame = await inner(page);
  const took = await frame.evaluate(async () => {
    const start = performance.now();
    let last = start;
    let longest = 0;
    const beat = setInterval(() => {
      longest = Math.max(longest, performance.now() - last);
      last = performance.now();
    }, 10);
    [...document.querySelectorAll<HTMLElement>("nav button")]
      .find((b) => b.textContent!.includes("Links"))!
      .click();
    while (!document.querySelector("canvas"))
      await new Promise((go) => setTimeout(go, 10));
    clearInterval(beat);
    return { ms: performance.now() - start, longest };
  });
  console.log(browserName, "placed", took);
  expect(took.ms).toBeLessThan(3000);
  expect(took.longest).toBeLessThan(400);
  const slowest = await frame.evaluate(async () => {
    const c = document.querySelector("canvas")!;
    const times: number[] = [];
    let last = performance.now();
    for (let i = 0; i < 40; i++) {
      c.dispatchEvent(
        new WheelEvent("wheel", {
          deltaX: 9,
          deltaY: 5,
          bubbles: true,
          cancelable: true,
        }),
      );
      await new Promise((go) => requestAnimationFrame(go));
      times.push(performance.now() - last);
      last = performance.now();
    }
    return times.sort((a, b) => a - b)[20];
  });
  console.log(browserName, "a frame while moving around, ms", slowest);
  expect(slowest).toBeLessThan(50);
});

const NOTE = `## Prices

- [x] Ask **Finance**
- [ ] Ask [the lawyers](https://example.com/a)

| Plan | Price |
| --- | ---: |
| Starter | 9 |`;
for (const what of ["pages", "notes in Markdown"])
  test(`300 ${what} move smoothly on a slow computer`, async ({
    page,
    browserName,
  }) => {
    if (browserName === "chromium") {
      const cdp = await page.context().newCDPSession(page);
      await cdp.send("Emulation.setCPUThrottlingRate", { rate: 4 });
    }
    const full: any = { m1: { type: "map", name: "Full", order: 1 } };
    for (let i = 0; i < 300; i++)
      full[`p${i}`] = {
        map: "m1",
        x: (i % 20) * 270,
        y: Math.floor(i / 20) * 180,
        w: 240,
        ...(what === "pages"
          ? { type: "page", ref: uuid(i + 1) }
          : {
              type: "note",
              h: 148,
              text: `${NOTE}\n\nNote ${i}`,
              color: "yellow",
              icon: "money",
            }),
      };
    for (let i = 0; i < 500; i++)
      full[`a${i}`] = {
        type: "arrow",
        map: "m1",
        from: `p${i % 300}`,
        to: `p${(i * 7 + 1) % 300}`,
        label: "",
      };
    await openOffice(page, [{ id: "ana", path: "m1" }], {
      elements: full,
      docs: many(300, () => []),
    });
    const frame = await inner(page);
    await frame.locator("[data-id=p0]").waitFor();
    const [pan, drag] = await frame.evaluate(async () => {
      const canvas = document.querySelector<HTMLElement>(".canvas")!;
      canvas.setPointerCapture = () => {};
      const run = async (step: (i: number) => void) => {
        const times: number[] = [];
        let last = performance.now();
        for (let i = 0; i < 30; i++) {
          step(i);
          await new Promise((go) => requestAnimationFrame(go));
          times.push(performance.now() - last);
          last = performance.now();
        }
        return times.sort((a, b) => a - b)[15]!;
      };
      const pan = await run(() =>
        canvas.dispatchEvent(
          new WheelEvent("wheel", {
            deltaX: 3,
            deltaY: 2,
            bubbles: true,
            cancelable: true,
          }),
        ),
      );
      const el = document.querySelector<HTMLElement>("[data-id=p0]")!;
      const r = el.getBoundingClientRect();
      const fire = (type: string, on: Element, d: number) =>
        on.dispatchEvent(
          new PointerEvent(type, {
            bubbles: true,
            pointerId: 1,
            pointerType: "mouse",
            button: 0,
            clientX: r.x + 5 + d,
            clientY: r.y + 5 + d,
          }),
        );
      fire("pointerdown", el, 0);
      const drag = await run((i) => fire("pointermove", canvas, 5 + i));
      fire("pointerup", canvas, 40);
      return [pan, drag];
    });
    console.log(
      browserName,
      `300 ${what}: pan and drag, ms a frame`,
      pan,
      drag,
    );
    expect(pan).toBeLessThan(50);
    expect(drag).toBeLessThan(50);
  });
