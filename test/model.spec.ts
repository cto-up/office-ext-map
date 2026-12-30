import type { AppElement, AppOp } from "office-ext-sdk";
import { applyOps } from "office-ext-sdk";
import { describe, expect, it } from "vitest";
import extension from "../extension.json" with { type: "json" };
import {
  BACKGROUNDS,
  FONT_KEYS,
  NOTES,
  PAPER,
  partsOfTheme,
  WORD_SIZES,
} from "../page/src/themes";
import {
  picturesOf,
  withPictures,
  type NoteEl,
  IMAGE_FITS,
  IMAGE_SIDES,
  IMAGE_SIZES,
  around,
  beyond,
  boxOf,
  facing,
  fit,
  type Box,
  freeSpot,
  LIMIT,
  noteFor,
  withImage,
  groupsOf,
  inReadingOrder,
  COLORS,
  NOTE_ICONS,
  newId,
  snap,
  sorted,
  timeOf,
  toMap,
  unionOf,
  wayOf,
  behind,
  headOf,
  insideOf,
  pathOf,
  PILE,
  withInside,
  zoomAt,
  ZOOM,
  type Thing,
} from "../page/src/model";

const page = (id: string, x: number, y: number): Thing => ({
  id,
  type: "page",
  map: "m",
  ref: id,
  x,
  y,
  w: 240,
});
const group = (
  id: string,
  x: number,
  y: number,
  w: number,
  h: number,
): Thing => ({
  id,
  type: "group",
  map: "m",
  title: id,
  x,
  y,
  w,
  h,
});

describe("what a map holds", () => {
  it("sorts the elements by map, whatever their order, and keeps what lost its map apart", () => {
    const { maps, of } = sorted(
      {
        a: { type: "arrow", map: "m1", from: "p", to: "q", label: "" },
        p: { type: "page", map: "m1", ref: "r", x: 0, y: 0, w: 240 },
        m2: { type: "map", name: "B", order: 2 },
        m1: { type: "map", name: "A", order: 1 },
        lost: { type: "note", map: "gone", x: 0, y: 0, w: 1, h: 1, text: "" },
      } as Record<string, AppElement>,
      "en",
    );
    expect(maps.map((m) => m.id)).toEqual(["m1", "m2"]);
    expect(of.get("m1")!.things.map((t) => t.id)).toEqual(["p"]);
    expect(of.get("m1")!.arrows.map((t) => t.id)).toEqual(["a"]);
    expect(of.get("gone")!.things).toHaveLength(1);
  });

  it("puts a thing in the smallest group that holds its middle, and moves it with all groups around", () => {
    const things = [
      group("big", 0, 0, 1000, 1000),
      group("small", 100, 100, 400, 400),
      page("in", 150, 150),
      page("half", 400, 150),
      page("out", 2000, 0),
    ];
    expect(Object.fromEntries(groupsOf(things))).toEqual({
      small: "big",
      in: "small",
      half: "big",
    });
    expect([...withInside(["big"], things)].sort()).toEqual([
      "big",
      "half",
      "in",
      "small",
    ]);
    expect([...withInside(["in"], things)]).toEqual(["in"]);
  });

  it("reads from the top, then from the left", () => {
    const things = [page("c", 0, 300), page("b", 300, 10), page("a", 0, 0)];
    expect(inReadingOrder(things).map((t) => t.id)).toEqual(["a", "b", "c"]);
  });

  it("places what an arrow ends at beyond the side it leaves", () => {
    const b = { x: 0, y: 0, w: 200, h: 100 };
    const size = { w: 240, h: 148 };
    expect(beyond(b, "right", size)).toEqual({ x: 200 + 96 + 120, y: 50 });
    expect(beyond(b, "top", size)).toEqual({ x: 100, y: -96 - 74 });
    expect(beyond(b, "left", size, { x: -300, y: 20 })).toEqual({
      x: -420,
      y: 20,
    });
    expect(facing(b, { x: 400, y: 120 })).toBe("right");
    expect(facing(b, { x: 100, y: 300 })).toBe("bottom");
    expect(facing(b, { x: -50, y: 60 })).toBe("left");
    expect(facing(b, { x: 150, y: -40 })).toBe("top");
  });

  it("finds a free place near a point, and lets a group be in the way", () => {
    const all: Thing[] = [group("g", -500, -500, 2000, 2000)];
    for (let i = 0; i < 30; i++) {
      const spot = freeSpot(all, { w: 240, h: 148 }, { x: 0, y: 0 });
      const next = page(`p${i}`, spot.x, spot.y);
      const b = boxOf(next);
      for (const o of all.slice(1).map(boxOf))
        expect(
          b.x < o.x + o.w &&
            o.x < b.x + b.w &&
            b.y < o.y + o.h &&
            o.y < b.y + b.h,
        ).toBe(false);
      all.push(next);
    }
    expect(all[1]).toMatchObject({ x: -120, y: -74 });
  });

  it("draws a group around things, with room for its title", () => {
    expect(around([page("a", 0, 0), page("b", 300, 200)])).toEqual({
      x: -24,
      y: -56,
      w: 588,
      h: 428,
    });
  });

  it("makes ids that say when, and are never the same", () => {
    const now = Date.UTC(2026, 11, 28);
    expect(timeOf(newId("map", now))).toBe(now);
    expect(
      new Set(Array.from({ length: 1000 }, () => newId("note"))).size,
    ).toBe(1000);
    expect(timeOf("whatever")).toBeLessThan(now * 1e6);
  });
});

describe("arrows and the view", () => {
  const at = (x: number, y: number) => ({ x, y, w: 100, h: 50 });
  it("leaves by the side that faces the other thing, and stops just short of it", () => {
    const ends = (a: Parameters<typeof wayOf>[0], b: typeof a) => {
      const { points } = wayOf(a, b);
      return [points[0], points.at(-1)];
    };
    expect(ends(at(0, 0), at(300, 0))).toEqual([
      [100, 25],
      [296, 25],
    ]);
    expect(ends(at(300, 0), at(0, 0))).toEqual([
      [300, 25],
      [104, 25],
    ]);
    expect(ends(at(0, 0), at(0, 300))).toEqual([
      [50, 50],
      [50, 296],
    ]);
    expect(pathOf(wayOf(at(0, 0), at(300, 100)).points)).toBe(
      "M100 25C198 25 198 125 296 125",
    );
  });

  it("leaves from one point, whether it goes straight or not", () => {
    const starts = [-280, 2, 280].map(
      (y) => wayOf(at(0, 0), at(600, y)).points[0],
    );
    expect(starts).toEqual([
      [100, 25],
      [100, 25],
      [100, 25],
    ]);
  });

  it("stops below what a folded group shows under its box", () => {
    const group = { ...at(0, 0), pile: PILE };
    expect(wayOf(at(0, 300), group).points.at(-1)).toEqual([50, 64]);
    expect(wayOf(group, at(0, 300)).points[0]).toEqual([50, 60]);
    expect(wayOf(at(0, -300), group).points.at(-1)).toEqual([50, -4]);
  });

  it("places its handles on the curve, and none on a short one", () => {
    const { points } = wayOf(at(0, 0), at(300, 200));
    const { x, y } = insideOf(points, 28)!;
    const far = Math.hypot(x - 100, y - 25);
    expect(far).toBeGreaterThan(24);
    expect(far).toBeLessThan(34);
    expect(y).toBeGreaterThan(26);
    expect(insideOf(wayOf(at(0, 0), at(180, 0)).points, 28)).toBeNull();
  });

  it("goes behind a group between its two ends, and is seen on both sides", () => {
    const way = wayOf(at(0, 0), at(1000, 400));
    const { parts, label } = behind(way, [{ x: 300, y: -50, w: 400, h: 600 }]);
    expect(parts).toHaveLength(2);
    expect(parts[0]![0]).toEqual([100, 25]);
    expect(parts[0]!.at(-1)![0]).toBeCloseTo(300, 0);
    expect(parts[1]![0]![0]).toBeCloseTo(700, 0);
    expect(parts[1]!.at(-1)).toEqual([996, 425]);
    // Its words are not left on the group.
    expect(label[0] < 300 || label[0] > 700).toBe(true);
  });

  it("goes behind it in every direction, and behind two that overlap as behind one", () => {
    for (const [x, y] of [
      [1000, 0],
      [-1000, 0],
      [0, 1000],
      [0, -1000],
      [-900, 700],
    ] as const) {
      const way = wayOf(at(0, 0), at(x, y));
      const box = { x: x / 2 - 100, y: y / 2 - 100, w: 300, h: 300 };
      expect(behind(way, [box]).parts).toHaveLength(2);
      const beside = { ...box, x: box.x + 20, y: box.y + 20 };
      expect(behind(way, [beside, box]).parts).toHaveLength(2);
    }
  });

  it("stays above a group that holds one of its ends, or that it does not meet", () => {
    const way = wayOf(at(0, 0), at(600, 200));
    for (const box of [
      { x: -50, y: -50, w: 300, h: 300 },
      { x: 500, y: 100, w: 400, h: 400 },
      { x: 300, y: 600, w: 100, h: 100 },
      // Its corner is between the two ends, and the curve goes around it.
      { x: 150, y: 180, w: 60, h: 40 },
    ])
      expect(behind(way, [box])).toEqual({
        parts: [way.points],
        label: way.label,
      });
  });

  it("points the way it goes", () => {
    const head = (x: number, y: number) =>
      headOf(wayOf(at(0, 0), at(x, y)).points);
    expect(head(300, 0)).toBe("M291 29L296 25L291 21");
    expect(head(-300, 0)).toBe("M-191 21L-196 25L-191 29");
    expect(head(0, 300)).toBe("M54 291L50 296L46 291");
  });

  it("never turns back between things that touch", () => {
    expect(wayOf(at(0, 0), at(100, 0)).points.at(-1)).toEqual([100, 25]);
    expect(wayOf(at(0, 0), at(104, 0)).points.at(-1)).toEqual([102, 25]);
  });

  it("keeps the point under the pointer when it zooms, within its limits", () => {
    const v = { tx: 10, ty: 20, zoom: 1 };
    const before = toMap(v, 200, 100);
    const after = toMap(zoomAt(v, 200, 100, 1.7), 200, 100);
    expect(after.x).toBeCloseTo(before.x);
    expect(after.y).toBeCloseTo(before.y);
    expect(zoomAt(v, 0, 0, 99).zoom).toBe(ZOOM.max);
    expect(zoomAt(v, 0, 0, 0).zoom).toBe(ZOOM.min);
  });

  it("shows the whole map, never larger than life", () => {
    const box = unionOf([at(0, 0), at(3000, 2000)]);
    const v = fit(box, 1000, 800);
    expect(box.w * v.zoom).toBeLessThanOrEqual(1000);
    expect(box.h * v.zoom).toBeLessThanOrEqual(800);
    expect(fit(at(0, 0), 1000, 800).zoom).toBe(1);
  });
  it("fills the screen, and leaves room for the tools only when it reaches them", () => {
    const seen = (box: Box, w: number, h: number) => {
      const v = fit(box, w, h);
      return {
        left: box.x * v.zoom + v.tx,
        top: box.y * v.zoom + v.ty,
        bottom: (box.y + box.h) * v.zoom + v.ty,
      };
    };
    const tall = seen({ x: -50, y: 90, w: 2000, h: 2000 }, 1250, 590);
    expect([tall.top, tall.bottom].map(Math.round)).toEqual([24, 566]);
    const both = seen({ x: 0, y: 0, w: 4000, h: 2000 }, 1250, 590);
    expect(both.bottom).toBeLessThanOrEqual(590 - 84 + 1);
    const low = seen({ x: 0, y: 0, w: 4000, h: 400 }, 1250, 590);
    expect(low.left).toBeCloseTo(24, 0);
    expect((low.top + low.bottom) / 2).toBeCloseTo(295, 0);
  });
  it("shows an empty map from its middle", () => {
    expect(fit(unionOf([]), 1000, 800)).toEqual({ tx: 500, ty: 400, zoom: 1 });
  });

  it("lines up with what is near, and only then", () => {
    expect(snap(at(4, 200), [at(0, 0)], 1)).toEqual({ dx: -4, dy: 0 });
    expect(snap(at(30, 200), [at(1000, 0)], 1)).toEqual({ dx: 0, dy: 0 });
  });
});

it("a note's colours and icons are those that Office lets in", () => {
  const { color, icon } = extension.apps[0]!.elements.note.properties;
  expect(color.enum).toEqual([...COLORS]);
  expect(icon.enum).toEqual(["", ...NOTE_ICONS]);
  expect(extension.apps[0]!.elements.note.required).not.toContain("icon");
  const group = extension.apps[0]!.elements.group;
  expect(group.properties.color.enum).toEqual(["", ...COLORS]);
  expect(group.properties.icon.enum).toEqual(["", ...NOTE_ICONS]);
  expect(group.required).toEqual(["type", "map", "x", "y", "w", "h", "title"]);
});

it("a note is made for its image, and grows by what the image takes", () => {
  expect(noteFor({ width: 400, height: 200 })).toEqual({ w: 320, h: 174 });
  expect(noteFor({ width: 10, height: 4000 })).toEqual({ w: 320, h: 480 });
  expect(noteFor({ width: 4000, height: 10 })).toEqual({ w: 320, h: 100 });
  const wide = { width: 400, height: 200 };
  expect(withImage({ w: 228, h: 148 }, 120, wide)).toBe(256);
  expect(withImage({ w: 228, h: 400 }, 20, wide)).toBe(400);
  expect(withImage({ w: 1200, h: 1190 }, 900, wide)).toBe(1200);
});
it("an image has the lengths that Office lets in", () => {
  const { image, imageAlt, images, imageAt, imageSize, imageFit, imageFocus } =
    extension.apps[0]!.elements.note.properties;
  expect(images.maxItems).toBe(LIMIT.images - 1);
  expect(images.items.properties.alt.maxLength).toBe(LIMIT.alt);
  expect(images.items.additionalProperties).toBe(false);
  expect(imageAt.enum).toEqual(["", ...IMAGE_SIDES]);
  expect(imageSize.enum).toEqual(["", ...IMAGE_SIZES]);
  expect(imageFit.enum).toEqual(["", ...IMAGE_FITS]);
  expect(imageFocus).toMatchObject({
    ...{ minItems: 2, maxItems: 2 },
    items: { type: "integer", minimum: 0, maximum: 100 },
  });
  expect(image.maxLength).toBe(36);
  expect(imageAlt.maxLength).toBe(LIMIT.alt);
  expect(extension.apps[0]!.elements.note.required).not.toContain("image");
});
it("Office lets in stories with the limits that the page says", () => {
  const { name, steps } = extension.apps[0]!.elements.story.properties;
  expect(name.maxLength).toBe(LIMIT.name);
  expect(steps.maxItems).toBe(LIMIT.steps);
});
it("Office takes the id of a theme on a map, or none", () => {
  const { map } = extension.apps[0]!.elements;
  expect(map.properties.theme.maxLength).toBe(64);
  expect(map.required).not.toContain("theme");
});

it("Office lets in the themes that the page makes", () => {
  const { properties, required } = extension.apps[0]!.elements.theme;
  expect(properties.name.maxLength).toBe(LIMIT.name);
  expect(properties.notes.enum).toEqual([...NOTES]);
  expect(properties.font.enum).toEqual([...FONT_KEYS]);
  expect(properties.size.enum).toEqual([...WORD_SIZES]);
  for (const [, color] of BACKGROUNDS)
    expect(color).toMatch(new RegExp(properties.background.pattern));
  expect(required).toEqual(["type", ...Object.keys(partsOfTheme(PAPER))]);
});

it("a theme of the team is no thing of a map", () => {
  const { maps, themes, of } = sorted(
    { t2: { type: "theme", name: "B" }, t1: { type: "theme", name: "A" } },
    "en",
  );
  expect(themes.map((t) => t.name)).toEqual(["A", "B"]);
  expect([maps.length, of.size]).toEqual([0, 0]);
});

it("the images of a note are the first, then the others", () => {
  const note = { type: "note", image: "a", imageAlt: "A" } as NoteEl;
  const [a, b] = [
    { image: "a", alt: "A" },
    { image: "b", alt: "" },
  ];
  expect(picturesOf(note)).toEqual([a]);
  expect(picturesOf({ ...note, image: "", images: [b!] })).toEqual([b]);
  expect(withPictures(note, [a!])).toEqual({ image: "a", imageAlt: "A" });
  expect(withPictures(note, [b!, a!])).toEqual({
    ...{ image: "b", imageAlt: "" },
    images: [a],
  });
  const held = { ...note, images: [b!], imageFocus: [10, 20] } as NoteEl;
  expect(withPictures(held, [a!])).toEqual({
    ...{ image: "a", imageAlt: "A" },
    images: [],
  });
  expect(withPictures(held, [b!])).toMatchObject({ imageFocus: [50, 50] });
  expect(withPictures(held, [])).toMatchObject({ image: "", images: [] });
});
