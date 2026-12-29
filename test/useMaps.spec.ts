import { OfficeApp, type AppElement, type AppOp } from "office-ext-sdk";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { wordsFor } from "../page/src/i18n";
import { LIMIT, newId } from "../page/src/model";
import { put, useMaps } from "../page/src/useMaps";

const w = wordsFor("en");
const map = (name: string, order = 1): AppElement => ({
  type: "map",
  name,
  order,
});
const note = (m: string, text = ""): AppElement => ({
  type: "note",
  map: m,
  x: 0,
  y: 0,
  w: 232,
  h: 148,
  text,
  color: "yellow",
});
const arrow = (m: string, from: string, to: string): AppElement => ({
  type: "arrow",
  map: m,
  from,
  to,
  label: "",
});

function open(elements: Record<string, AppElement>, canEdit = true) {
  const posts: AppOp[][] = [];
  const answer = { fail: false };
  let version = 1;
  const app = new OfficeApp(
    {
      elements,
      version,
      canEdit,
      full: false,
      locale: "en",
      surface: "full_page",
      theme: { dark: false, vars: {} },
      me: { userId: "ana", name: "Ana", color: "#123" },
      page: { path: "" },
    } as never,
    async (method, params) => {
      if (method !== "apply") return true;
      if (answer.fail) throw new Error("No answer.");
      posts.push((params as { ops: AppOp[] }).ops);
      return { version: ++version };
    },
  );
  const said: string[] = [];
  const maps = useMaps(app, w, (s) => said.push(s));
  /** What somebody else did. */
  const other = (ops: AppOp[]) =>
    app.event({
      v: 1,
      event: "ops",
      data: { version: ++version, ops, userId: "ben", clientId: "b" },
    } as never);
  return { app, maps, posts, said, answer, other };
}
const many = (m: string, n: number) =>
  Object.fromEntries(
    Array.from({ length: n }, (_, i) => [`${m}-${i}`, note(m)]),
  );
const one = (m: string, text = ""): AppOp => ({
  op: "put",
  id: newId("note"),
  element: note(m, text),
});

describe("the limits", () => {
  it("takes the 300th thing of a map and says no to the next", async () => {
    const { maps, said } = open({ m: map("Pricing"), ...many("m", 299) });
    expect(await maps.change([one("m")])).toBe(true);
    expect(await maps.change([one("m")])).toBe(false);
    expect(said).toEqual([
      "A map holds 300 things, and this would make 301. Make a second map.",
    ]);
    expect(maps.of("m").things).toHaveLength(300);
  });

  it("takes the 5,000th element of all the maps, and names the largest at the next", async () => {
    const all: Record<string, AppElement> = {};
    for (let i = 0; i < 20; i++)
      all[`m${i}`] = map(i === 3 ? "Large" : `M${i}`, i);
    for (let i = 0; i < 16; i++)
      Object.assign(all, many(`m${i}`, i === 3 ? 300 : 298));
    const left = 4_999 - Object.keys(all).length;
    Object.assign(all, many("m18", Math.min(left, 209)));
    expect(Object.keys(all)).toHaveLength(4_999);
    const { maps, said } = open(all);
    expect(await maps.change([one("m19")])).toBe(true);
    expect(await maps.change([one("m19")])).toBe(false);
    expect(said[0]).toContain(
      "5,000 things and arrows, and this would make 5,001. The largest is “Large”",
    );
    expect(maps.used.value).toBe(1);
  });

  it("takes a note of 2,000 characters, 500 arrows and 40 maps, and one more of none", async () => {
    const arrows = Object.fromEntries(
      Array.from({ length: 499 }, (_, i) => [`a${i}`, arrow("m", "x", "y")]),
    );
    const { maps, said } = open({
      m: map("M"),
      x: note("m"),
      y: note("m"),
      ...arrows,
    });
    expect(await maps.change([one("m", "é".repeat(2_000))])).toBe(true);
    expect(await maps.change([one("m", "é".repeat(2_001))])).toBe(false);
    expect(
      await maps.change([
        { op: "put", id: "b", element: arrow("m", "x", "y") },
      ]),
    ).toBe(true);
    expect(
      await maps.change([
        { op: "put", id: "c", element: arrow("m", "x", "y") },
      ]),
    ).toBe(false);
    expect(said.map((s) => /[\d,]+/.exec(s)![0])).toEqual(["2,000", "500"]);
    const full = open(
      Object.fromEntries(
        Array.from({ length: 39 }, (_, i) => [`m${i}`, map(`M${i}`, i)]),
      ),
    );
    expect((await full.maps.make("The 40th")).id).toBeTruthy();
    expect((await full.maps.make("The 41st")).why).toContain("40 maps at most");
  });

  it("refuses what would pass 2 MB, and still lets a full page be emptied", async () => {
    const big = Object.fromEntries(
      Array.from({ length: 1_010 }, (_, i) => [
        `n${i}`,
        note(`m${i % 20}`, "x".repeat(1_950)),
      ]),
    );
    const { maps, said } = open({ ...big, m0: map("Large") });
    expect(
      await maps.change([
        one("m0", "y".repeat(2_000)),
        one("m0", "y".repeat(2_000)),
      ]),
    ).toBe(true);
    expect(
      await maps.change(
        Array.from({ length: 20 }, () => one("m0", "y".repeat(2_000))),
      ),
    ).toBe(false);
    expect(said[0]).toContain("2 MB");
    expect(await maps.change([{ op: "del", id: "n0" }])).toBe(true);
  });
});

describe("one's own changes", () => {
  it("are taken back alone, and made again", async () => {
    const { app, maps, other } = open({
      m: map("M"),
      a: note("m", "one"),
      b: note("m", "two"),
    });
    await maps.change([{ op: "patch", id: "a", fields: { x: 50 } }]);
    other([{ op: "patch", id: "b", fields: { text: "of Ben" } }]);
    await maps.undo();
    expect(app.elements.a!.x).toBe(0);
    expect(app.elements.b!.text).toBe("of Ben");
    await maps.redo();
    expect(app.elements.a!.x).toBe(50);
    expect(maps.canRedo.value).toBe(false);
    expect(maps.canUndo.value).toBe(true);
  });

  it("jump over one that has nothing left to take back", async () => {
    const { app, maps, other } = open({
      m: map("M"),
      a: note("m"),
      b: note("m"),
    });
    await maps.change([{ op: "patch", id: "a", fields: { x: 50 } }]);
    await maps.change([{ op: "patch", id: "b", fields: { x: 50 } }]);
    other([{ op: "del", id: "b" }]);
    await maps.undo();
    expect(app.elements.a!.x).toBe(0);
  });

  it("take back Start folded as it was: Office takes only yes or no", async () => {
    const group = { type: "group", map: "m", x: 0, y: 0, w: 9, h: 9 };
    const { app, maps } = open({ m: map("M"), g: { ...group, title: "" } });
    await maps.change([{ op: "patch", id: "g", fields: { folded: true } }]);
    await maps.undo();
    expect(app.elements.g).toEqual({ ...group, title: "" });
  });

  it("take with them the arrows that lost an end", async () => {
    const { app, maps } = open({
      m: map("M"),
      a: note("m"),
      b: note("m"),
      ok: arrow("m", "a", "b"),
      lost: arrow("m", "a", "gone"),
    });
    await maps.change([{ op: "patch", id: "a", fields: { x: 1 } }]);
    expect(Object.keys(app.elements)).toEqual(["m", "a", "b", "ok"]);
  });

  it("say why when Office does not answer, and are not there to undo", async () => {
    const { maps, answer, said } = open({ m: map("M"), a: note("m") });
    answer.fail = true;
    expect(
      await maps.change([{ op: "patch", id: "a", fields: { x: 1 } }]),
    ).toBe(false);
    expect(said).toEqual(["No answer."]);
    expect(maps.canUndo.value).toBe(false);
  });
});

describe("a whole map", () => {
  beforeEach(() => void vi.useFakeTimers());
  afterEach(() => void vi.useRealTimers());
  const things = (n: number) =>
    Array.from({ length: n }, (_, i) => ({
      ...(note("") as any),
      map: undefined,
      key: `k${i}`,
    }));

  it("comes in posts that Office takes, the map itself last", async () => {
    const { maps, posts } = open({});
    const making = maps.bring(
      "Big",
      things(300),
      Array.from({ length: 500 }, (_, i) => ({
        key: `e${i}`,
        type: "arrow" as const,
        from: "k0",
        to: "k1",
        label: "",
      })),
    );
    await vi.advanceTimersByTimeAsync(9_000);
    expect(posts.length).toBeLessThanOrEqual(20);
    expect(maps.maps.value).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(40_000);
    const { id } = await making;
    expect(posts.every((p) => p.length <= 20)).toBe(true);
    expect(posts.at(-1)!.at(-1)).toMatchObject({
      id,
      element: { type: "map", name: "Big" },
    });
    expect(maps.of(id!).things).toHaveLength(300);
    expect(maps.of(id!).arrows).toHaveLength(500);
    expect(maps.of(id!).things.map((t) => t.id)).toContain(
      maps.of(id!).arrows[0]!.from,
    );
  });

  it("leaves nothing seen when the line is cut, and what is left is swept a day later", async () => {
    const lost = newId("map", Date.now() - 2 * 86_400_000);
    const young = newId("map");
    const { app, maps, posts } = open({
      a: note(lost),
      b: note(young),
      m: map("M"),
      c: note("m"),
    });
    maps.sweep();
    await vi.advanceTimersByTimeAsync(0);
    expect(posts).toEqual([[{ op: "del", id: "a" }]]);
    expect(Object.keys(app.elements)).toEqual(["b", "m", "c"]);
  });

  it("is deleted before its things, and only its own", async () => {
    const { app, maps, posts, said } = open({
      m: map("M"),
      n: map("N", 2),
      a: note("m"),
      b: note("n"),
    });
    await maps.remove(maps.mapOf("m")!);
    await vi.advanceTimersByTimeAsync(0);
    expect(posts[0]).toEqual([{ op: "del", id: "m" }]);
    expect(Object.keys(app.elements)).toEqual(["n", "b"]);
    expect(said).toEqual(["“M” was deleted"]);
  });
});

it("keeps the id of an element out of it", () => {
  expect(put({ id: "a", type: "map", name: "M", order: 1 })).toEqual({
    op: "put",
    id: "a",
    element: { type: "map", name: "M", order: 1 },
  });
});

describe("the stories of a map", () => {
  const story = (m: string, steps: string[], name = "Tour"): AppElement => ({
    type: "story",
    map: m,
    name,
    steps,
  });
  const many = (n: number) => Array.from({ length: n }, () => "n1");

  it("are beside its things, not among them", () => {
    const { maps } = open({
      m1: map("One"),
      n1: note("m1"),
      s2: story("m1", ["n1"], "Zebra"),
      s1: story("m1", ["n1"], "Apple"),
    });
    expect(maps.of("m1").things.map((t) => t.id)).toEqual(["n1"]);
    expect(maps.of("m1").stories.map((s) => s.name)).toEqual([
      "Apple",
      "Zebra",
    ]);
  });
  it("have 100 steps at most, and a map 10 of them", () => {
    const stories = (n: number) =>
      Object.fromEntries(
        Array.from({ length: n }, (_, i) => [`s${i}`, story("m1", ["n1"])]),
      );
    const add = (steps: string[]) => [
      { op: "put" as const, id: "new", element: story("m1", steps) },
    ];
    const nine = open({ m1: map("One"), n1: note("m1"), ...stories(9) }).maps;
    expect(nine.refusal(add(many(LIMIT.steps)))).toBe("");
    expect(nine.refusal(add(many(LIMIT.steps + 1)))).toBe(
      w.tooMany.steps(LIMIT.steps + 1),
    );
    const ten = open({ m1: map("One"), n1: note("m1"), ...stories(10) }).maps;
    expect(ten.refusal(add(["n1"]))).toBe(w.tooMany.stories);
  });
  it("do not count as things", () => {
    const things = Object.fromEntries(
      Array.from({ length: LIMIT.things - 1 }, (_, i) => [`n${i}`, note("m1")]),
    );
    const { maps } = open({
      m1: map("One"),
      ...things,
      s1: story("m1", ["n1"]),
    });
    expect(maps.refusal([{ op: "put", id: "last", element: note("m1") }])).toBe(
      "",
    );
  });
  it("go with their map", async () => {
    const { maps, posts } = open({
      m1: map("One"),
      n1: note("m1"),
      s1: story("m1", ["n1"]),
    });
    await maps.remove(maps.mapOf("m1")!);
    await vi.waitFor(() =>
      expect(posts.flat().map((op) => op.id)).toEqual(["m1", "s1", "n1"]),
    );
  });
});

describe("the themes of a team", () => {
  const theme = (name: string): AppElement => ({
    ...{ type: "theme", name, background: "#f4fbfc" },
    ...{ notes: "areas", font: "familjen", size: "large" },
  });
  const some = (n: number) =>
    Object.fromEntries(
      Array.from({ length: n }, (_, i) => [`t${i}`, theme(`T${i}`)]),
    );
  const make = (name = "Ocean"): AppOp => ({
    op: "put",
    id: newId("theme"),
    element: theme(name),
  });

  it("are 10 at most, and one can still be changed then", async () => {
    const { maps, said } = open({ m: map("Pricing"), ...some(9) });
    expect(await maps.change([make()])).toBe(true);
    expect(await maps.change([make()])).toBe(false);
    expect(said).toEqual([
      "Your team has 10 themes, the most it can have. Delete one first.",
    ]);
    expect(maps.themes.value).toHaveLength(10);
    const size = { op: "patch", id: "t1", fields: { size: "huge" } } as const;
    expect(await maps.change([size])).toBe(true);
  });

  it("have a name of 80 characters at most", async () => {
    const { maps, said } = open({});
    expect(await maps.change([make("é".repeat(80))])).toBe(true);
    expect(await maps.change([make("é".repeat(81))])).toBe(false);
    expect(said).toEqual(["80 characters at most, this has 81."]);
  });

  it("are counted by the maps that use them, which keep them once deleted", async () => {
    const { app, maps } = open({
      a: { ...map("A"), theme: "t0" },
      b: { ...map("B"), theme: "t0" },
      c: map("C"),
      ...some(1),
    });
    expect(maps.usedBy("t0")).toBe(2);
    await maps.change([{ op: "del", id: "t0" }]);
    expect(app.elements.a!.theme).toBe("t0");
    await maps.undo();
    expect(maps.themes.value.map((t) => t.name)).toEqual(["T0"]);
  });

  it("are not swept with what a deleted map left", () => {
    const { maps, posts } = open(some(1));
    maps.sweep(Date.now() + 1e10);
    expect(posts).toEqual([]);
  });
});
