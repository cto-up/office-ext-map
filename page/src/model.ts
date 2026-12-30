/** What a map holds, where its things are, and how its arrows go. Plain
 * functions: nothing here knows Office or the screen. */
import type { AppElement } from "office-ext-sdk";
import type { Layout } from "./layouts";
import type { Theme } from "./themes";

export const COLORS = [
  "yellow",
  "orange",
  "pink",
  "purple",
  "blue",
  "green",
] as const;
export type Color = (typeof COLORS)[number];

/** What a note or a group may be marked with, by theme; noteIcons.ts has the drawings. */
export const ICON_THEMES = {
  ideas: [
    "idea",
    "question",
    "decision",
    "goal",
    "star",
    "key",
    "brain",
    "puzzle",
    "compass",
    "route",
    "balance",
    "eye",
    "search",
    "magic",
    "quote",
  ],
  signs: [
    "risk",
    "done",
    "blocked",
    "failed",
    "info",
    "urgent",
    "reminder",
    "flag",
    "pin",
    "like",
    "dislike",
    "secret",
    "safe",
    "bug",
    "fast",
  ],
  people: [
    "person",
    "team",
    "talk",
    "call",
    "deal",
    "heart",
    "happy",
    "neutral",
    "sad",
    "hand",
    "voice",
    "listen",
    "announce",
    "party",
    "baby",
    "crown",
  ],
  work: [
    "build",
    "tools",
    "launch",
    "test",
    "job",
    "book",
    "mail",
    "document",
    "folder",
    "tasks",
    "write",
    "file",
    "show",
    "learn",
    "study",
    "archive",
    "law",
  ],
  money: [
    "money",
    "chart",
    "growth",
    "fall",
    "share",
    "percent",
    "price",
    "cart",
    "pay",
    "invoice",
    "bank",
    "savings",
    "sums",
    "gift",
    "trophy",
    "medal",
    "parcel",
    "shop",
  ],
  time: [
    "date",
    "time",
    "alarm",
    "wait",
    "stopwatch",
    "past",
    "repeat",
    "forever",
  ],
  places: [
    "place",
    "world",
    "home",
    "office",
    "factory",
    "school",
    "hospital",
    "door",
    "car",
    "truck",
    "train",
    "plane",
    "ship",
    "bike",
    "luggage",
    "mountain",
    "tent",
    "anchor",
  ],
  nature: [
    "sun",
    "moon",
    "cloud",
    "rain",
    "storm",
    "snow",
    "umbrella",
    "fire",
    "water",
    "waves",
    "seed",
    "leaf",
    "flower",
    "tree",
    "recycle",
    "dog",
    "cat",
    "bird",
    "fish",
  ],
  leisure: [
    "coffee",
    "meal",
    "apple",
    "pizza",
    "cake",
    "wine",
    "music",
    "film",
    "photo",
    "picture",
    "art",
    "game",
    "dice",
    "ticket",
    "clothes",
  ],
  tech: [
    "computer",
    "mobile",
    "screen",
    "server",
    "data",
    "code",
    "robot",
    "chip",
    "wifi",
    "plug",
    "battery",
    "satellite",
    "settings",
    "headphones",
    "network",
    "scan",
  ],
  health: [
    "health",
    "doctor",
    "medicine",
    "vaccine",
    "ambulance",
    "injury",
    "fever",
    "dna",
    "sport",
    "sleep",
    "glasses",
    "access",
    "danger",
  ],
} as const;
export type IconTheme = keyof typeof ICON_THEMES;
export type NoteIcon = (typeof ICON_THEMES)[IconTheme][number];
export const NOTE_ICONS: NoteIcon[] = Object.values(ICON_THEMES).flat();

export interface MapEl {
  id: string;
  type: "map";
  name: string;
  order: number;
  notebook?: string;
  parent?: string;
  /** The id of its theme. Left out, or not known: Paper. */
  theme?: string;
}
interface Placed {
  id: string;
  map: string;
  x: number;
  y: number;
  w: number;
}
export interface RefEl extends Placed {
  type: "page" | "card";
  /** The id in Office. No title: Office gives it when the map is looked at. */
  ref: string;
}
/** Another map of the team, shown on this one. */
export interface SubmapEl extends Placed {
  type: "submap";
  /** The id of that map. */
  ref: string;
}
export const IMAGE_SIDES = ["left", "right", "top", "bottom"] as const;
export type ImageSide = (typeof IMAGE_SIDES)[number];
export const IMAGE_SIZES = ["third", "half", "most"] as const;
export type ImageSize = (typeof IMAGE_SIZES)[number];
export const IMAGE_FITS = ["fill", "whole"] as const;
export type ImageFit = (typeof IMAGE_FITS)[number];
/** An image that Office keeps, and what it shows. */
export interface Picture {
  image: string;
  alt: string;
}
export type Arranged = Pick<
  NoteEl,
  "imageAt" | "imageSize" | "imageFit" | "imageFocus"
>;
export interface NoteEl extends Placed {
  type: "note";
  h: number;
  /** Markdown. */
  text: string;
  color: Color;
  /** Left out, or empty: none. */
  icon?: NoteIcon | "";
  /** The id Office gave it. Left out, or empty: none. */
  image?: string;
  /** What it shows, for who cannot see it. */
  imageAlt?: string;
  /** Those after it. */
  images?: Picture[];
  /** Where the first is once the note is open. Left out, or empty: where the layout
   * puts it. */
  imageAt?: ImageSide | "";
  /** How much of the slide it takes there. Left out, or empty: half. */
  imageSize?: ImageSize | "";
  /** Left out, or empty: it fills its place when little of it is cut off. */
  imageFit?: ImageFit | "";
  /** What is never cut off, in percent from its top left. */
  imageFocus?: [number, number];
  /** How it looks once open. Left out, or empty: as written. */
  layout?: Layout | "";
}
/** How a note or a group looks; empty: none. */
export interface Look {
  color?: Color | "";
  icon?: NoteIcon | "";
}
export interface GroupEl extends Placed, Look {
  type: "group";
  h: number;
  title: string;
  /** How it is when the map is opened. */
  folded?: boolean;
}
export interface ArrowEl {
  id: string;
  map: string;
  type: "arrow";
  from: string;
  to: string;
  label: string;
}
/** A story that was kept: its things, in the order they are shown. */
export interface StoryEl {
  id: string;
  map: string;
  type: "story";
  name: string;
  steps: string[];
}
export type Thing = RefEl | SubmapEl | NoteEl | GroupEl;
/** Kept elsewhere, and only shown here: taken off, it is not deleted. */
export const isShown = (t: Thing): t is RefEl | SubmapEl => "ref" in t;
/** A theme that the team made, for all its maps. */
export interface ThemeEl extends Theme {
  type: "theme";
}
export type El = MapEl | Thing | ArrowEl | StoryEl | ThemeEl;
/** What a map holds. */
export interface Held {
  things: Thing[];
  arrows: ArrowEl[];
  stories: StoryEl[];
}

export const LIMIT = {
  /** Of all the maps of a team together: Office's own for one page. */
  elements: 5_000,
  bytes: 2 * 1024 * 1024,
  maps: 40,
  things: 300,
  arrows: 500,
  stories: 10,
  /** Of a team, beside ours. */
  themes: 10,
  steps: 100,
  note: 2_000,
  name: 80,
  alt: 200,
  /** Of a note, the first one counted. */
  images: 12,
  /** From here on, the list of maps says what is left. */
  warn: 0.8,
} as const;

export const PAGE_W = 240;
export const SUBMAP_W = 300;
const REF_H = { page: 148, card: 132 };
export const NOTE = { w: 232, h: 148 };
export const GROUP = { w: 480, h: 320 };

/** All the images of a note, in order. */
export const picturesOf = ({ image, imageAlt, images }: NoteEl): Picture[] => [
  ...(image ? [{ image, alt: imageAlt ?? "" }] : []),
  ...(images ?? []),
];
/** The fields of a note that has these images. Another first one has nothing
 * of it that must stay in view. */
export function withPictures(note: NoteEl, [first, ...images]: Picture[]) {
  const other = note.imageFocus && first?.image !== note.image;
  return {
    ...{ image: first?.image ?? "", imageAlt: first?.alt ?? "" },
    ...((images.length || note.images) && { images }),
    ...(other && { imageFocus: [50, 50] as [number, number] }),
  };
}

/** Around what a note holds. */
export const NOTE_EDGE = 28;
/** The size of a note that holds an image and no words. */
export function noteFor(image: { width: number; height: number }) {
  const w = 320;
  const high = ((w - NOTE_EDGE) * image.height) / image.width;
  return { w, h: Math.round(clamp(high + NOTE_EDGE, 100, 480)) };
}
/** The height of a note whose words, that high, now have an image above them. */
export function withImage(
  note: { w: number; h: number },
  words: number,
  image: { width: number; height: number },
) {
  const high = ((note.w - NOTE_EDGE) * image.height) / image.width;
  const all = NOTE_EDGE + 8 + Math.min(320, high) + words;
  return Math.round(clamp(all, note.h, 1200));
}
/** Between a group's edge and what it is drawn around; its title is above. */
const PAD = 24;
export const GROUP_HEAD = 56;

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}
export const boxOf = (t: Thing): Box => ({
  x: t.x,
  y: t.y,
  w: t.w,
  h: "h" in t ? t.h : t.type === "submap" ? submapH(t.w) : REF_H[t.type],
});
/** Under the picture of a map: its name, and what it holds. */
const SUBMAP_FOOT = 64;
const submapH = (w: number) => Math.round(w * 0.6) + SUBMAP_FOOT;
/** Where the picture is, on the card of a map. */
export const pictureOf = (b: Box): Box => ({
  x: b.x + 12,
  y: b.y + 12,
  w: b.w - 24,
  h: b.h - 12 - SUBMAP_FOOT,
});
export const middle = (b: Box) => ({ x: b.x + b.w / 2, y: b.y + b.h / 2 });
export const holds = (b: Box, { x, y }: { x: number; y: number }) =>
  x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h;
const touch = (a: Box, b: Box) =>
  a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

export const chars = (text: string) => [...text].length;
export const cut = (text: string, to: number) => {
  const all = [...text];
  return all.length > to ? `${all.slice(0, to).join("")}…` : text;
};

/** The time is in it, so that what a lost import left behind has an age. */
export const newId = (kind: string, now = Date.now()): string =>
  `${kind[0]}${now.toString(36)}-${Math.random().toString(36).slice(2, 10).padEnd(8, "0")}`;
export const timeOf = (id: string): number =>
  parseInt(id.slice(1).split("-")[0]!, 36) || 0;

/** The elements of the page's state, by what they are and the map they name. */
export function sorted(elements: Record<string, AppElement>, locale: string) {
  const maps: MapEl[] = [];
  const themes: ThemeEl[] = [];
  const of = new Map<string, Held>();
  for (const [id, raw] of Object.entries(elements)) {
    const el = { ...raw, id } as unknown as El;
    if (el.type === "map") {
      maps.push(el);
      continue;
    }
    if (el.type === "theme") {
      themes.push(el);
      continue;
    }
    let at = of.get(el.map);
    if (!at) of.set(el.map, (at = { things: [], arrows: [], stories: [] }));
    if (el.type === "arrow") at.arrows.push(el);
    else if (el.type === "story") at.stories.push(el);
    else at.things.push(el);
  }
  maps.sort(
    (a, b) => a.order - b.order || a.name.localeCompare(b.name, locale),
  );
  for (const { stories } of of.values())
    stories.sort((a, b) => a.name.localeCompare(b.name, locale));
  themes.sort((a, b) => a.name.localeCompare(b.name, locale));
  return { maps, themes, of };
}

/** The group each thing is in: the smallest that holds its middle. */
export function groupsOf(things: Thing[]): Map<string, string> {
  const groups = things
    .filter((t) => t.type === "group")
    .sort((a, b) => a.w * a.h - b.w * b.h);
  const inside = new Map<string, string>();
  for (const t of things) {
    const at = middle(boxOf(t));
    const g = groups.find(
      (g) =>
        g.id !== t.id && g.w * g.h > boxOf(t).w * boxOf(t).h && holds(g, at),
    );
    if (g) inside.set(t.id, g.id);
  }
  return inside;
}

/** The groups a thing is in, from the smallest. */
export function upFrom(
  inside: ReadonlyMap<string, string>,
  id: string,
): string[] {
  const out: string[] = [];
  for (let g = inside.get(id); g; g = inside.get(g)) out.push(g);
  return out;
}

/** What is out of sight, and the largest folded group that it is in. */
export function hiddenIn(
  inside: ReadonlyMap<string, string>,
  folded: ReadonlySet<string>,
): Map<string, string> {
  const out = new Map<string, string>();
  if (!folded.size) return out;
  for (const id of inside.keys()) {
    const g = upFrom(inside, id)
      .filter((g) => folded.has(g))
      .at(-1);
    if (g) out.set(id, g);
  }
  return out;
}

const FOLDED = { w: 360, h: 144 };
/** A folded group, in the middle of its place. */
export function foldedBox(b: Box): Box {
  const [w, h] = [Math.min(FOLDED.w, b.w), Math.min(FOLDED.h, b.h)];
  return { x: b.x + (b.w - w) / 2, y: b.y + (b.h - h) / 2, w, h };
}
/** On the way from one box to another. */
export const between = (a: Box, b: Box, p: number): Box => ({
  x: a.x + (b.x - a.x) * p,
  y: a.y + (b.y - a.y) * p,
  w: a.w + (b.w - a.w) * p,
  h: a.h + (b.h - a.h) * p,
});

/** ids, and all that is in those that are groups: what moves with them. */
export function withInside(
  ids: Iterable<string>,
  things: Thing[],
): Set<string> {
  const inside = groupsOf(things);
  const out = new Set(ids);
  for (const t of things)
    if (upFrom(inside, t.id).some((g) => out.has(g))) out.add(t.id);
  return out;
}

/** As one reads a map: from the top, then from the left, by rows. */
export const inReadingOrder = <T extends Thing>(things: T[]): T[] =>
  [...things].sort(
    (a, b) =>
      Math.round(a.y / 80) - Math.round(b.y / 80) || a.x - b.x || a.y - b.y,
  );

const SIDE_X = 24;
/** A place near `at` for something of this size, on nothing else. A group is
 * no obstacle. */
export function freeSpot(
  things: Thing[],
  size: { w: number; h: number },
  at: { x: number; y: number },
): { x: number; y: number } {
  const taken = things.filter((t) => t.type !== "group").map(boxOf);
  const start = {
    x: Math.round(at.x - size.w / 2),
    y: Math.round(at.y - size.h / 2),
  };
  const [dx, dy] = [size.w + SIDE_X, size.h + SIDE_X];
  for (let ring = 0; ring < 40; ring++)
    for (let row = -ring; row <= ring; row++)
      for (let col = -ring; col <= ring; col++) {
        if (Math.max(Math.abs(row), Math.abs(col)) !== ring) continue;
        const b = { ...size, x: start.x + col * dx, y: start.y + row * dy };
        if (!taken.some((t) => touch(b, t))) return { x: b.x, y: b.y };
      }
  return start;
}

export const SIDES = ["top", "right", "bottom", "left"] as const;
export type Side = (typeof SIDES)[number];
const OUT: Record<Side, [number, number]> = {
  top: [0, -1],
  right: [1, 0],
  bottom: [0, 1],
  left: [-1, 0],
};
/** How far from a thing the next one goes: room for an arrow and its words. */
export const APART = 96;
/** The middle of a side of a box. */
export function sideOf(b: Box, side: Side): { x: number; y: number } {
  const [x, y] = OUT[side];
  const m = middle(b);
  return { x: m.x + (x * b.w) / 2, y: m.y + (y * b.h) / 2 };
}
/** The side of a box that faces a point: where an arrow to it leaves. */
export function facing(b: Box, p: { x: number; y: number }): Side {
  const m = middle(b);
  const gapX = Math.max(p.x - (b.x + b.w), b.x - p.x);
  const gapY = Math.max(p.y - (b.y + b.h), b.y - p.y);
  if (gapX >= gapY) return p.x >= m.x ? "right" : "left";
  return p.y >= m.y ? "bottom" : "top";
}
/** The middle of a thing of this size that an arrow from `side` reaches at
 * `end`; left out, a little further than the box. */
export function beyond(
  b: Box,
  side: Side,
  size: { w: number; h: number },
  end?: { x: number; y: number },
): { x: number; y: number } {
  const [x, y] = OUT[side];
  const from = sideOf(b, side);
  const at = end ?? { x: from.x + x * APART, y: from.y + y * APART };
  return { x: at.x + (x * size.w) / 2, y: at.y + (y * size.h) / 2 };
}

/** The box around things, with room for a title. */
export function around(things: Thing[]): Box {
  const all = unionOf(things.map(boxOf));
  return {
    x: all.x - PAD,
    y: all.y - GROUP_HEAD,
    w: Math.max(GROUP.w / 2, all.w + 2 * PAD),
    h: Math.max(GROUP.h / 2, all.h + GROUP_HEAD + PAD),
  };
}
export function unionOf(boxes: Box[]): Box {
  if (!boxes.length) return { x: 0, y: 0, w: 0, h: 0 };
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  return {
    x,
    y,
    w: Math.max(...boxes.map((b) => b.x + b.w)) - x,
    h: Math.max(...boxes.map((b) => b.y + b.h)) - y,
  };
}

// ---- Arrows: from the side of one thing to that of the other

type Point = [number, number];
/** A step this small is drawn straight. */
const ALMOST = 12;
/** Its head stops this short of the thing. */
const SHORT = 4;
/** What a folded group shows of itself below its box. */
export const PILE = 10;
type End = Box & { pile?: number };
/** The four points of the curve between two boxes, and where its words go. */
export function wayOf(from: End, to: End): { points: Point[]; label: Point } {
  const [a, b] = [middle(from), middle(to)];
  const gapX = Math.max(to.x - (from.x + from.w), from.x - (to.x + to.w));
  const gapY = Math.max(to.y - (from.y + from.h), from.y - (to.y + to.h));
  const short = (start: number, end: number) =>
    end - Math.sign(end - start) * Math.min(SHORT, Math.abs(end - start) / 2);
  if (gapX >= gapY) {
    const right = b.x >= a.x;
    const x1 = right ? from.x + from.w : from.x;
    const x2 = short(x1, right ? to.x : to.x + to.w);
    const mid = Math.round((x1 + x2) / 2);
    const straight = Math.abs(a.y - b.y) < ALMOST;
    const y2 = straight ? a.y : b.y;
    return {
      points: [
        [x1, a.y],
        [mid, a.y],
        [mid, y2],
        [x2, y2],
      ],
      label: [mid, straight ? a.y - 14 : Math.round((a.y + b.y) / 2)],
    };
  }
  const down = b.y >= a.y;
  const y1 = down ? from.y + from.h + (from.pile ?? 0) : from.y;
  const y2 = short(y1, down ? to.y : to.y + to.h + (to.pile ?? 0));
  const mid = Math.round((y1 + y2) / 2);
  const x2 = Math.abs(a.x - b.x) < ALMOST ? a.x : b.x;
  return {
    points: [
      [a.x, y1],
      [a.x, mid],
      [x2, mid],
      [x2, y2],
    ],
    label: [Math.round((a.x + x2) / 2), mid],
  };
}
/**
 * What is seen of an arrow that goes behind these boxes, and where its words
 * go: in the middle of its longest part when their own place is behind one. A
 * box with an end of the arrow in it hides nothing. A curve of wayOf never
 * turns back, so it is behind a box once at most.
 */
export function behind(
  { points, label }: { points: Point[]; label: Point },
  boxes: Box[],
): { parts: Point[][]; label: Point } {
  const [a, b, c, d] = points as [Point, Point, Point, Point];
  /** When the curve is between two places of an axis; nothing if it is not. */
  const during = (i: 0 | 1, lo: number, hi: number): Point | null => {
    const [start, end] = [a[i], d[i]];
    if (Math.max(start, end) <= lo || Math.min(start, end) >= hi) return null;
    const when = (v: number) => {
      const up = end >= start;
      if (up ? v <= start : v >= start) return 0;
      if (up ? v >= end : v <= end) return 1;
      let [t0, t1] = [0, 1];
      for (let n = 0; n < 16; n++) {
        const t = (t0 + t1) / 2;
        if (bezier(a[i], b[i], c[i], d[i], t) < v === up) t0 = t;
        else t1 = t;
      }
      return (t0 + t1) / 2;
    };
    return end >= start ? [when(lo), when(hi)] : [when(hi), when(lo)];
  };
  const cuts = boxes
    .flatMap((box): Point[] => {
      const across = during(0, box.x, box.x + box.w);
      const along = across && during(1, box.y, box.y + box.h);
      if (!along) return [];
      const from = Math.max(across[0], along[0]);
      const to = Math.min(across[1], along[1]);
      return from > 0 && to < 1 && from < to ? [[from, to]] : [];
    })
    .sort((p, q) => p[0] - q[0]);
  if (!cuts.length) return { parts: [points], label };
  const seen: Point[] = [];
  let at = 0;
  for (const [from, to] of cuts) {
    if (from > at) seen.push([at, from]);
    at = Math.max(at, to);
  }
  seen.push([at, 1]);
  const parts = seen.map(([from, to]) => partOf(points, from, to));
  if (!cuts.some(([from, to]) => from < 0.5 && to > 0.5))
    return { parts, label };
  const long = (p: Point[]) =>
    Math.hypot(p[3]![0] - p[0]![0], p[3]![1] - p[0]![1]);
  const longest = parts.reduce((m, p) => (long(p) > long(m) ? p : m));
  // As far from the line as its own place is.
  const [was, now] = [points, longest].map((p) =>
    ([0, 1] as const).map((i) =>
      bezier(p[0]![i], p[1]![i], p[2]![i], p[3]![i], 0.5),
    ),
  ) as [Point, Point];
  return {
    parts,
    label: [
      Math.round(now[0] + label[0] - was[0]),
      Math.round(now[1] + label[1] - was[1]),
    ],
  };
}
const bezier = (a: number, b: number, c: number, d: number, t: number) =>
  (1 - t) ** 3 * a +
  3 * (1 - t) ** 2 * t * b +
  3 * (1 - t) * t ** 2 * c +
  t ** 3 * d;
/** The four points of a part of a curve, from one time to another. */
function partOf(points: Point[], from: number, to: number): Point[] {
  const mix = (p: Point, q: Point, t: number): Point => [
    p[0] + (q[0] - p[0]) * t,
    p[1] + (q[1] - p[1]) * t,
  ];
  /** The curve's point where each of its three steps is at its own time. */
  const at = (...times: [number, number, number]) => {
    let now = points;
    for (const t of times) now = now.slice(1).map((p, i) => mix(now[i]!, p, t));
    const [x, y] = now[0]!;
    return [Math.round(x * 10) / 10, Math.round(y * 10) / 10] as Point;
  };
  return [
    at(from, from, from),
    at(from, from, to),
    at(from, to, to),
    at(to, to, to),
  ];
}
/** The place this far along a curve; none on one shorter than three times it. */
export function insideOf(points: Point[], far: number) {
  const [a, b, c, d] = points as [Point, Point, Point, Point];
  const at = (t: number, i: 0 | 1) => bezier(a[i], b[i], c[i], d[i], t);
  let [x, y, long] = [a[0], a[1], 0];
  let place: { x: number; y: number } | null = null;
  for (let i = 1; i <= 48; i++) {
    const next = { x: at(i / 48, 0), y: at(i / 48, 1) };
    long += Math.hypot(next.x - x, next.y - y);
    ({ x, y } = next);
    if (!place && long >= far) place = next;
  }
  return long < 3 * far ? null : place;
}
/** The two strokes of an arrow's head, at the end of its curve. Not an SVG
 * marker: Safari gives a marker no colour from its line. */
export function headOf(points: Point[]): string {
  const [[px, py], [x, y]] = [points.at(-2)!, points.at(-1)!];
  const [dx, dy] = [Math.sign(x - px) * 5, Math.sign(y - py) * 5];
  const wing = (side: number) =>
    `${x - dx + side * dy * 0.8} ${y - dy + side * dx * 0.8}`;
  return `M${wing(1)}L${x} ${y}L${wing(-1)}`;
}
export const pathOf = ([start, ...rest]: Point[]) =>
  `M${start!.join(" ")}C${rest.map((p) => p.join(" ")).join(" ")}`;

// ---- The view

export interface View {
  tx: number;
  ty: number;
  zoom: number;
}
export const ZOOM = { min: 0.1, max: 2 };
export const clamp = (n: number, lo: number, hi: number) =>
  Math.min(hi, Math.max(lo, n));
export const toMap = (v: View, x: number, y: number) => ({
  x: (x - v.tx) / v.zoom,
  y: (y - v.ty) / v.zoom,
});
/** Zooms and keeps what is under (x, y) of the screen there. */
export function zoomAt(v: View, x: number, y: number, zoom: number): View {
  const z = clamp(zoom, ZOOM.min, ZOOM.max);
  const p = toMap(v, x, y);
  return { zoom: z, tx: x - p.x * z, ty: y - p.y * z };
}
/** Left around what is shown whole. */
const EDGE = 24;
/** The tools at the bottom corners, with a little around them. */
const TOOLS = { w: 244, h: 84 };
/** The whole map, never larger than life, and under no tool: as large as it
 * can be above them, or between them. */
export function fit(
  box: Box,
  width: number,
  height: number,
  largest = 1,
): View {
  if (!box.w || !box.h) return { tx: width / 2, ty: height / 2, zoom: 1 };
  const within = (side: number, bottom: number) => {
    const w = Math.max(80, width - 2 * side);
    const h = Math.max(80, height - EDGE - bottom);
    const zoom = clamp(Math.min(w / box.w, h / box.h), ZOOM.min, largest);
    const top = (EDGE + height - bottom - box.h * zoom) / 2;
    return { zoom, top, low: top + box.h * zoom };
  };
  const whole = within(EDGE, EDGE);
  const between = within(TOOLS.w, EDGE);
  const above = within(EDGE, TOOLS.h);
  const { zoom, top } =
    whole.low <= height - TOOLS.h
      ? whole
      : between.zoom >= above.zoom
        ? between
        : above;
  return {
    zoom,
    tx: Math.round((width - box.w * zoom) / 2 - box.x * zoom),
    ty: Math.round(top - box.y * zoom),
  };
}

// ---- Lining up while moving (Diagram's way)

const PULL = 6;
const lines = (at: number, size: number) => [at, at + size / 2, at + size];
/** How far to nudge a moving box so that an edge or its middle lines up. */
export function snap(moving: Box, others: Box[], zoom: number) {
  const pull = (axis: "x" | "y", size: "w" | "h") => {
    let best = 0;
    let far = PULL / zoom + 0.001;
    for (const o of others)
      for (const at of lines(o[axis], o[size]))
        for (const mine of lines(moving[axis], moving[size]))
          if (Math.abs(at - mine) < far) {
            far = Math.abs(at - mine);
            best = at - mine;
          }
    return best;
  };
  return { dx: pull("x", "w"), dy: pull("y", "h") };
}
