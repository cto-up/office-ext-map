import { expect, test } from "@playwright/test";
import { openOffice, uuid } from "./office";
import { cards, docs, elements } from "./sample";

test.use({ viewport: { width: 1280, height: 800 } });
const all = () => ({ elements: elements(), docs: docs(), cards: cards() });
const pick = async (ana: any, name: string, text: string | Buffer) => {
  await ana.getByRole("button", { name: "Import a .canvas file" }).click();
  await ana.locator("input[type=file]").setInputFiles({
    name,
    mimeType: "application/json",
    buffer: Buffer.from(text),
  });
  return ana.getByRole("dialog");
};

test("an Obsidian canvas says what will come, then is a map of its own", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana" }], all());
  const at = (id: string, more: object) => ({
    id,
    x: 0,
    y: 0,
    width: 200,
    height: 100,
    ...more,
  });
  const file = {
    nodes: [
      at("g", { type: "group", label: "Research", background: "b.png" }),
      at("f", { type: "file", file: "Notes/Billing rules today.md" }),
      at("none", { type: "file", file: "Notes/Lost.md" }),
      at("shut", { type: "file", file: "Secret pay of the board.md" }),
      at("t", { type: "text", text: "<img src=x onerror=alert(1)>", x: 400 }),
      at("l", {
        type: "link",
        url: `https://acme.404ville.com/i/${uuid(901)}`,
        y: 300,
      }),
    ],
    edges: [{ id: "e", fromNode: "f", toNode: "t", label: "says" }],
  };
  const dialog = await pick(ana!, "My research.canvas", JSON.stringify(file));
  await expect(dialog.getByRole("listitem")).toHaveText([
    "2 pages and cards found in Office",
    "1 note",
    "1 group",
    "1 arrow",
    "2 files that match no page, or several: a note with the name",
    "1 picture behind a group: left out",
  ]);
  const before = await page.evaluate(
    () => Object.keys(window.office.elements).length,
  );
  await dialog.getByRole("button", { name: "Make the map" }).click();
  await expect(
    ana!.getByRole("heading", { name: "My research" }),
  ).toBeVisible();
  await expect(
    ana!.getByRole("group", { name: "Page: Billing rules today" }),
  ).toBeVisible();
  await expect(
    ana!.getByRole("group", { name: "Note: Secret pay of the board" }),
  ).toBeVisible();
  await expect(
    ana!.getByRole("group", { name: "Card: Write the pricing page" }),
  ).toBeVisible();
  await expect(ana!.getByRole("group", { name: "Note: <img" })).toBeVisible();
  await expect(ana!.locator(".canvas img")).toHaveCount(0);
  expect(
    await page.evaluate(() => Object.keys(window.office.elements).length),
  ).toBe(before + 8);
});

test("a wrong file is refused with its size and the limit, and makes nothing", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana" }], all());
  const dialog = await pick(ana!, "a.canvas", "hello");
  await expect(dialog.getByRole("alert")).toContainText(
    "not a JSON Canvas file",
  );
  const file = ana!.locator("input[type=file]");
  const MB = 1024 * 1024;
  const padded = (n: number) => Buffer.from('{"nodes":[]}'.padEnd(n, " "));
  await file.setInputFiles({
    name: "b.canvas",
    mimeType: "text/plain",
    buffer: padded(MB + 1),
  });
  await expect(dialog.getByRole("alert")).toContainText(
    "1 MB at most, this one has 1.01 MB",
  );
  await expect(
    dialog.getByRole("button", { name: "Make the map" }),
  ).toBeDisabled();
  await file.setInputFiles({
    name: "c.canvas",
    mimeType: "text/plain",
    buffer: padded(MB),
  });
  await expect(dialog.getByRole("alert")).toHaveCount(0);
  await expect(
    dialog.getByRole("button", { name: "Make the map" }),
  ).toBeEnabled();
  expect(
    await page.evaluate(() =>
      window.office.calls.some((c) => c.method === "apply"),
    ),
  ).toBe(false);
});

test("a map leaves as a file, and no title of what is closed is in it", async ({
  page,
}) => {
  const { ana } = await openOffice(page, [{ id: "ana", path: "m1" }], all());
  await ana!.getByRole("button", { name: "More", exact: true }).click();
  await ana!
    .getByRole("menuitem", { name: "Export as a .canvas file" })
    .click();
  const saved = () =>
    page.evaluate(
      () =>
        window.office.calls.find((c) => c.params?.name === "file.save")?.params
          .args,
    );
  await expect
    .poll(saved)
    .toMatchObject({ name: "Pricing relaunch", type: "canvas" });
  const { nodes, edges } = JSON.parse((await saved()).text);
  expect(nodes).toHaveLength(11);
  expect(edges).toHaveLength(6);
  expect(nodes.find((n: any) => n.id === "plans").text).toContain(
    `Decision: three plans\n\n`,
  );
  expect(nodes.find((n: any) => n.id === "plans").text).toContain(
    `/kb/p/${uuid(3)}`,
  );
  expect(nodes.find((n: any) => n.id === "shut").text).toBe(
    "A page your team can't open any more",
  );
});
